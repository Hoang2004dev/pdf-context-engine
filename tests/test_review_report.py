import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

import pymupdf

from cli_engine import DEFAULT, Runner
from page_locked import output_files
from review_report import MISSING_DATA, REPORT_NAME, Review, assess_review, upsert_review


def row(page, **fields):
    return {
        'page': page, 'status': 'read', 'number': '', 'date': '', 'author': '',
        'summary': f'Trang {page}', 'folio': '', 'notes': '', 'codes': '', **fields,
    }


def make_pdf(path, pages):
    path.parent.mkdir(parents=True, exist_ok=True)
    with pymupdf.open() as doc:
        for text in pages:
            page = doc.new_page(width=200, height=200)
            if text:
                page.insert_text((32, 40), text)
        doc.save(path)


class ReviewReportTests(unittest.TestCase):
    def test_levels_for_typed_and_handwritten_civil_status(self):
        typed = row(1, document_type='Khai sinh', review_level='none')
        self.assertIsNone(assess_review({1: typed}, 'tu-phap'))
        low = row(1, notes='Mép scan lệch nhẹ.', review_level='low')
        self.assertEqual(assess_review({1: low}, 'tu-phap').level, 'Thấp')
        handwritten = row(1, document_type='Khai sinh', notes='D (họ tên) viết tay khó đọc.')
        review = assess_review({1: handwritten}, 'tu-phap')
        self.assertEqual((review.document_type, review.level, review.pages), ('Khai sinh', 'Cao', (1,)))
        unclear = {1: row(1, number='[không rõ]', date='[không rõ]'), 2: row(2, folio='[không rõ]')}
        self.assertEqual(assess_review(unclear, 'van-ban-di').level, 'Cao')

    def test_detailed_signs_use_observations_and_matching_document_fields(self):
        slots = {
            1: row(1, number='12/CV-UBND', date='05/02/2022', author='UBND',
                   summary='Công văn về việc cấp giấy mời'),
            2: row(2, date='01/02/2021', summary='Thông báo về việc họp',
                   notes='F (tờ số) bị xén mép.'),
            3: row(3, number='12/CV-UBND', date='05-02-2022', author='UBND',
                   summary='Công văn về việc lấy ý kiến',
                   notes='F (tờ số) bị xén mép. F (tờ số) chữ số cuối sửa đè.'),
            4: row(4, date='20/02/2022', summary='Công văn về việc tổng hợp'),
            5: row(5, date='01/01/2023', summary='Thông báo về việc chuyển trụ sở'),
            6: row(6, number='12/CV-UBND', date='05/02/2022', author='Cơ quan khác',
                   summary='Công văn về việc triệu tập'),
        }
        review = assess_review(slots, 'van-ban-di')
        self.assertEqual((review.document_type, review.pages, review.level),
                         ('Công văn đi', (1, 2, 3, 5), 'Trung bình'))
        self.assertIn('Trang 2–3: tờ số bị xén', review.signs)
        self.assertEqual(review.signs.count('bị xén'), 1)
        self.assertIn('Trang 2: năm 2021 xen năm 2022', review.signs)
        self.assertIn('Trang 3: tờ số sửa đè', review.signs)
        self.assertIn('Trang 5: năm 2023 xen năm 2022', review.signs)
        self.assertIn('Trang 1, 3: trích yếu không khớp', review.signs)

        tail_only = {page: item for page, item in slots.items() if page != 6}
        review = assess_review(tail_only, 'van-ban-di')
        self.assertEqual(review.pages, (1, 2, 3))
        self.assertNotIn('năm 2023', review.signs)
        fallback = assess_review({1: row(1, number='[không rõ]', date='[không rõ]')}, 'van-ban-di')
        self.assertIn('Trang 1: số/ký hiệu không rõ, ngày không rõ', fallback.signs)

    def test_groups_short_conditions_and_old_details_by_exact_pages(self):
        slots = {
            1: row(1, notes='Quá mờ'),
            2: row(2, notes='quá mờ / scan khuyết'),
            8: row(8, notes='Mờ', review_detail='Trang scan rất mờ, khó nhìn văn bản.'),
            9: row(9, notes='scan khuyết'),
        }
        review = assess_review(slots, 'van-ban-di')
        self.assertEqual(review.signs.splitlines(), ['Trang 1–2, 8: quá mờ', 'Trang 2, 9: scan khuyết'])
        self.assertEqual(review.pages, (1, 2, 8, 9))

    def test_markdown_upsert_preserves_other_rows_and_manual_notes(self):
        with TemporaryDirectory() as tmp:
            folder = Path(tmp)
            filename = '37-119-[1]|ban.pdf'
            review = Review('Xử phạt VPHC', 'Số/ngày sửa đè', (5, 24, 25, 96, 100), 'Trung bình')
            self.assertEqual(upsert_review(folder, filename, review), 'added')
            report = folder / REPORT_NAME
            before = report.read_text(encoding='utf-8')
            self.assertIn('Trang PDF 5, 24–25, 96, 100', before)
            self.assertIn('37-119-&#91;1&#93;&#124;ban.pdf', before)
            other = '| manual.pdf | Khác | Ghi tay | Trang PDF 4 | Thấp |'
            trailing = '\n## Ghi chú\nĐã báo cho phường.\n'
            report.write_text(before + other + '\n' + trailing, encoding='utf-8')
            updated = Review('Xử phạt VPHC', 'Tờ số sửa đè', (24, 25), 'Cao')
            self.assertEqual(upsert_review(folder, filename, updated), 'updated')
            self.assertIsNone(upsert_review(folder, filename, updated))
            after = report.read_text(encoding='utf-8')
            self.assertEqual(after.count('37-119-'), 1)
            self.assertIn('| Tờ số sửa đè | Trang PDF 24–25 | Cao |', after)
            self.assertTrue(after.endswith(other + '\n' + trailing))

    def test_runner_reports_page_positions_and_finishes_pdf(self):
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            inp, out = root / 'input', root / 'output'
            relative = Path('dot-1') / 'phuong-a'
            pdf = inp / relative / '37-119-1.pdf'
            make_pdf(pdf, ['One', 'Repeated page', None, 'Four', 'Repeated page'])
            clean = inp / 'phuong-b' / 'clean.pdf'
            make_pdf(clean, ['Different, clearly printed page'])
            rows = {
                1: row(1, number='12/QD-XPVPHC', author='UBND', folio='005'),
                2: row(2, number='11/QD-XPVPHC', author='UBND', folio='008', review_level='medium',
                       notes='C (ngày) có nét sửa đè ở chữ số cuối.', document_type='Xử phạt VPHC'),
                3: row(3, status='blank', summary=''),
                4: row(4, folio='009'),
                5: row(5, folio='009'),
            }
            config = {**DEFAULT, 'input_root': str(inp), 'output_root': str(out),
                      'route': 'van-ban-di', 'batch_pages': 2, 'workers': 2}

            def fake(tag, images, prompt, schema, validator):
                ids = [int(image.name.split('_')[2]) for image in images]
                data = [rows[p] if pdf.name in tag else row(p) for p in ids]
                return validator({'rows': data})

            runner = Runner(config, base=root / 'state')
            with patch('cli_engine.executable'), patch.object(runner, 'retry', side_effect=fake):
                result = runner.run([pdf, clean])
            self.assertEqual((result['completed'], result['failures']), (2, 0))
            report = out / relative / REPORT_NAME
            content = report.read_text(encoding='utf-8')
            self.assertIn('| 37-119-1.pdf | Xử phạt VPHC |', content)
            for sign in ('Trang 2: ngày sửa đè', 'tờ số nhảy', 'tờ số lùi/trùng',
                         'số văn bản giảm', 'scan trùng', '<br>'):
                self.assertIn(sign, content)
            self.assertIn('| Trang PDF 1–2, 4–5 | Trung bình |', content)
            self.assertTrue((out / relative / 'Tong.xlsx').is_file())
            self.assertFalse((out / 'phuong-b' / REPORT_NAME).exists())
            files = output_files(out / relative, pdf.stem)
            self.assertIn('\tngày sửa đè\t', files.tsv.read_text(encoding='utf-8'))
            self.assertNotIn('ở chữ số cuối', files.tsv.read_text(encoding='utf-8'))
            self.assertEqual(json.loads(files.marker.read_text(encoding='utf-8'))['review_pages'], [1, 2, 4, 5])
            log = root / 'state' / 'run_log.txt'
            self.assertIn(f'Đã thêm vào báo cáo rà soát — {relative / pdf.name}', log.read_text(encoding='utf-8'))
            resume = Runner(config, base=root / 'state')
            with patch('cli_engine.executable'), patch.object(resume, 'retry') as retry:
                self.assertEqual(resume.run([pdf])['skipped'], 1)
                retry.assert_not_called()
            self.assertEqual(report.read_text(encoding='utf-8'), content)
            self.assertEqual(log.read_text(encoding='utf-8').count('Đã thêm vào báo cáo rà soát'), 1)

    def test_missing_page_warning_is_resolved_when_resumed(self):
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            inp, out = root / 'input', root / 'output'
            pdf = inp / 'a.pdf'
            make_pdf(pdf, ['One', 'Two'])
            config = {**DEFAULT, 'input_root': str(inp), 'output_root': str(out), 'route': 'tu-phap'}
            first = Runner(config, base=root / 'state')
            with patch('cli_engine.executable'), patch.object(first, 'retry', return_value={1: row(1)}), \
                    patch.object(first, 'recover', return_value={}):
                self.assertEqual(first.run([pdf])['failures'], 1)
            self.assertFalse(output_files(out, pdf.stem).marker.exists())
            report = out / REPORT_NAME
            self.assertIn(f'Trang 2: {MISSING_DATA} | Trang PDF 2', report.read_text(encoding='utf-8'))
            resumed = Runner(config, base=root / 'state')
            with patch('cli_engine.executable'), patch.object(resumed, 'retry', return_value={2: row(2)}):
                self.assertEqual(resumed.run([pdf])['completed'], 1)
            self.assertNotIn('a.pdf', report.read_text(encoding='utf-8'))
            self.assertTrue(output_files(out, pdf.stem).marker.is_file())
