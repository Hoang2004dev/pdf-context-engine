import tempfile
import unittest
from pathlib import Path

import pymupdf
from openpyxl import load_workbook

import page_locked as pl
from excel_output import KEYWORD, RED, TONG, has_error_fill
from scripts.chat_pipeline import commit_rows, prepare_pdf, status_pdf


def _make_pdf(path: Path, pages: int) -> str:
    """Create a minimal synthetic multi-page PDF and return its SHA-256."""
    path.parent.mkdir(parents=True, exist_ok=True)
    doc = pymupdf.open()
    try:
        for i in range(1, pages + 1):
            page = doc.new_page(width=595, height=842)
            page.insert_text((72, 72), f'Test Page {i}')
        doc.save(path)
    finally:
        doc.close()
    return pl.digest(path)


class ChatPipelineTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        root = Path(tmp.name)
        self.input_root = root / 'input'
        self.output_root = root / 'output'
        self.state_root = root / 'state'

    def test_prepare_partial_commit_and_publish_van_ban_di(self):
        pdf = self.input_root / 'batch' / 'ho-so-1.pdf'
        before_sha = _make_pdf(pdf, 5)

        prep1 = prepare_pdf(
            pdf,
            route='van-ban-di',
            pages_per_sheet=4,
            input_root=self.input_root,
            output_root=self.output_root,
            state_root=self.state_root,
        )
        self.assertEqual(prep1['status'], 'PENDING_EXTRACTION')
        self.assertEqual(prep1['pages'], 5)
        self.assertEqual(len(prep1['batches']), 2)
        self.assertEqual(prep1['batches'][0]['pages'], [1, 2, 3, 4])
        self.assertEqual(prep1['batches'][1]['pages'], [5])
        self.assertTrue(all(Path(b['image']).is_file() for b in prep1['batches']))

        # Partial commit of pages 1..4 must not publish Excel or marker.
        part1 = [
            {
                'page': p,
                'status': 'read',
                'number': f'0{p}/KH-UBND',
                'date': f'0{p}/01/2024',
                'summary': f'Kế hoạch số {p}',
                'author': 'UBND phường',
                'folio': str(p * 2 - 1) if p in (1, 2) else str(p + 2),
            }
            for p in range(1, 5)
        ]
        res1 = commit_rows(
            pdf,
            part1,
            route='van-ban-di',
            input_root=self.input_root,
            output_root=self.output_root,
            state_root=self.state_root,
        )
        self.assertEqual(res1['status'], 'PARTIAL')
        self.assertEqual(res1['committed'], 4)
        self.assertEqual(res1['missing'], [5])

        # Re-preparing only renders the remaining missing page 5.
        prep2 = prepare_pdf(
            pdf,
            route='van-ban-di',
            pages_per_sheet=4,
            input_root=self.input_root,
            output_root=self.output_root,
            state_root=self.state_root,
        )
        self.assertEqual(prep2['missing'], [5])
        self.assertEqual([b['pages'] for b in prep2['batches']], [[5]])

        # Commit final blank page 5 -> publishes MAU.xlsx workbook, marker, stats, Tong.xlsx.
        res2 = commit_rows(
            pdf,
            [{'page': 5, 'status': 'blank', 'number': '', 'date': '', 'summary': '', 'author': '', 'folio': ''}],
            route='van-ban-di',
            input_root=self.input_root,
            output_root=self.output_root,
            state_root=self.state_root,
        )
        self.assertEqual(res2['status'], 'DONE')
        self.assertEqual(res2['rows'], 5)
        self.assertEqual(pl.digest(pdf), before_sha)

        excel_path = Path(res2['excel'])
        marker_path = Path(res2['marker'])
        self.assertTrue(excel_path.is_file())
        self.assertTrue(marker_path.is_file())
        self.assertTrue((excel_path.parent.parent / TONG).is_file())
        self.assertEqual(
            Path(res2['stats']).read_text(encoding='utf-8').splitlines(),
            ['ho-so-1: 5', '1 file, 5 dòng'],
        )

        wb = load_workbook(excel_path)
        try:
            ws = wb.active
            self.assertEqual(ws['A2'].value, 'Số hồ sơ: ho-so-1')
            self.assertEqual(ws['A3'].value, 'Năm: 2024')
            self.assertEqual(ws['H4'].value, 'Mã kèm theo')
            self.assertEqual(ws['F5'].value, '1-2')
            self.assertEqual(ws['F9'].value, KEYWORD)
            self.assertEqual(ws.max_row, 9)
        finally:
            wb.close()

        pl.verify_publication(pl.OutputFiles(excel_path, marker_path), source_folder=pdf.parent)
        self.assertTrue(
            status_pdf(
                pdf,
                route='van-ban-di',
                input_root=self.input_root,
                output_root=self.output_root,
                state_root=self.state_root,
            )['published_verified']
        )
        self.assertEqual(
            prepare_pdf(
                pdf,
                route='van-ban-di',
                input_root=self.input_root,
                output_root=self.output_root,
                state_root=self.state_root,
            )['status'],
            'ALREADY_DONE',
        )

    def test_tu_phap_codes_and_unreadable(self):
        pdf = self.input_root / 'tp' / 'tu-phap-1.pdf'
        _make_pdf(pdf, 2)
        rows = [
            {
                'page': 1,
                'status': 'read',
                'number': '01/2025',
                'date': '05/02/2025',
                'summary': 'Về việc đăng ký khai sinh cho Nguyễn Văn A',
                'author': 'UBND xã',
                'folio': '001',
                'codes': '1,Đơn xin,2',
            },
            {
                'page': 2,
                'status': 'unreadable',
                'number': KEYWORD,
                'date': KEYWORD,
                'summary': KEYWORD,
                'author': KEYWORD,
                'folio': KEYWORD,
                'codes': '',
            },
        ]
        res = commit_rows(
            pdf,
            {'rows': rows},
            route='tu-phap',
            input_root=self.input_root,
            output_root=self.output_root,
            state_root=self.state_root,
        )
        self.assertEqual(res['status'], 'DONE')
        wb = load_workbook(res['excel'])
        try:
            ws = wb.active
            self.assertEqual(ws['H5'].value, '1,Đơn xin,2')
            self.assertEqual(ws['B6'].value, KEYWORD)
        finally:
            wb.close()

    def test_body_mode_packs_six_pages_per_sheet(self):
        pdf = self.input_root / 'vb' / 'body-check.pdf'
        _make_pdf(pdf, 7)
        prep = prepare_pdf(
            pdf,
            route='van-ban-di',
            mode='body',
            pages='1-7',
            input_root=self.input_root,
            output_root=self.output_root,
            state_root=self.state_root,
        )
        self.assertEqual([b['pages'] for b in prep['batches']], [[1, 2, 3, 4, 5, 6], [7]])
        self.assertTrue(all(Path(b['image']).is_file() for b in prep['batches']))

    def test_tu_phap_prepare_renders_full_page_including_lower_date_band(self):
        from PIL import Image

        pdf = self.input_root / 'tp' / 'tu-phap-full.pdf'
        pdf.parent.mkdir(parents=True, exist_ok=True)
        doc = pymupdf.open()
        try:
            page = doc.new_page(width=595, height=842)
            # Dark marker at ~75% height inside the lower registration-date zone.
            page.draw_rect(pymupdf.Rect(100, 620, 400, 650), color=(0, 0, 0), fill=(0, 0, 0))
            doc.save(pdf)
        finally:
            doc.close()

        prep = prepare_pdf(
            pdf,
            route='tu-phap',
            input_root=self.input_root,
            output_root=self.output_root,
            state_root=self.state_root,
        )
        # Even if a caller passes a crop/body mode, tu-phap always scans the full page without cropping.
        prep_body = prepare_pdf(
            pdf,
            route='tu-phap',
            mode='body',
            force=True,
            input_root=self.input_root,
            output_root=self.output_root,
            state_root=self.state_root,
        )
        self.assertEqual(prep['batches'][0]['image'], prep_body['batches'][0]['image'])
        self.assertEqual(len(prep['batches']), 1)
        img_path = Path(prep['batches'][0]['image'])
        self.assertTrue(img_path.is_file())
        with Image.open(img_path) as im:
            # Must be full 150-DPI height (> 1700px) and show the black bar around y=75%.
            self.assertGreater(im.height, 1700)
            y_sample = int(im.height * 0.75)
            pixel = im.getpixel((im.width // 2, y_sample))
            self.assertLess(max(pixel), 40)

        res = commit_rows(
            pdf,
            [{'page': 1, 'status': 'read', 'number': '01', 'date': '05/04/2006',
              'summary': 'Về việc đăng ký khai sinh cho Nguyễn Văn A',
              'author': 'Ủy ban nhân dân phường Quyết Thắng', 'folio': '1', 'codes': '1,2'}],
            route='tu-phap',
            input_root=self.input_root,
            output_root=self.output_root,
            state_root=self.state_root,
        )
        self.assertEqual(res['status'], 'DONE')
        import json
        marker = json.loads(Path(res['marker']).read_text(encoding='utf-8'))
        self.assertEqual(marker['source_mode'], 'chat-full')

    def test_rejects_unknown_keys_missing_fields_and_empty_read_summary(self):
        pdf = self.input_root / 'tp' / 'validate.pdf'
        _make_pdf(pdf, 2)
        base_tp = {
            'page': 1,
            'status': 'read',
            'number': '01/2025',
            'date': '01/01/2025',
            'summary': 'Về việc đăng ký khai sinh cho A',
            'author': 'UBND xã',
            'folio': '1',
            'codes': '1,2',
        }
        with self.assertRaisesRegex(ValueError, 'key JSON không hợp lệ'):
            commit_rows(
                pdf,
                [{**base_tp, 'doc_number': '01', 'title': 'Sai', 'companion_code': '1'}],
                route='tu-phap',
                input_root=self.input_root,
                output_root=self.output_root,
                state_root=self.state_root,
            )
        with self.assertRaisesRegex(ValueError, 'thiếu key JSON bắt buộc'):
            commit_rows(
                pdf,
                [{k: v for k, v in base_tp.items() if k != 'codes'}],
                route='tu-phap',
                input_root=self.input_root,
                output_root=self.output_root,
                state_root=self.state_root,
            )
        with self.assertRaisesRegex(ValueError, '"summary"'):
            commit_rows(
                pdf,
                [{**base_tp, 'summary': '   '}],
                route='tu-phap',
                input_root=self.input_root,
                output_root=self.output_root,
                state_root=self.state_root,
            )
        base_vbd = {k: v for k, v in base_tp.items() if k != 'codes'}
        for bad_summary in ('Về việc đề nghị trợ cấp', 'V/v: Điều chỉnh quy hoạch', 'V/v hỗ trợ kinh phí'):
            with self.assertRaisesRegex(ValueError, 'Công văn về việc'):
                commit_rows(
                    pdf,
                    [{**base_vbd, 'summary': bad_summary}],
                    route='van-ban-di',
                    input_root=self.input_root,
                    output_root=self.output_root,
                    state_root=self.state_root,
                )
        with self.assertRaisesRegex(ValueError, 'Trùng số trang'):
            commit_rows(
                pdf,
                [base_tp, base_tp],
                route='tu-phap',
                input_root=self.input_root,
                output_root=self.output_root,
                state_root=self.state_root,
            )
        with self.assertRaisesRegex(ValueError, 'ngoài phạm vi'):
            commit_rows(
                pdf,
                [{**base_tp, 'page': 3}],
                route='tu-phap',
                input_root=self.input_root,
                output_root=self.output_root,
                state_root=self.state_root,
            )

    def test_empty_cells_highlighted_red_by_route_and_blank_rows_skipped(self):
        pdf_vbd = self.input_root / 'mix' / 'vbd.pdf'
        pdf_tp = self.input_root / 'mix' / 'tp.pdf'
        _make_pdf(pdf_vbd, 2)
        _make_pdf(pdf_tp, 2)

        res_vbd = commit_rows(
            pdf_vbd,
            [
                {
                    'page': 1,
                    'status': 'read',
                    'number': '',
                    'date': '',
                    'summary': 'Công văn vắng số và ngày',
                    'author': '',
                    'folio': '',
                },
                {'page': 2, 'status': 'blank'},
            ],
            route='van-ban-di',
            input_root=self.input_root,
            output_root=self.output_root,
            state_root=self.state_root,
        )
        res_tp = commit_rows(
            pdf_tp,
            [
                {
                    'page': 1,
                    'status': 'read',
                    'number': '01/2025',
                    'date': '',
                    'summary': 'Về việc đăng ký khai sinh cho Nguyễn Văn A',
                    'author': 'UBND phường',
                    'folio': '1',
                    'codes': '',
                },
                {'page': 2, 'status': 'blank'},
            ],
            route='tu-phap',
            input_root=self.input_root,
            output_root=self.output_root,
            state_root=self.state_root,
        )
        self.assertEqual(res_vbd['status'], 'DONE')
        self.assertEqual(res_tp['status'], 'DONE')

        tong_path = Path(res_tp['excel']).parent.parent / TONG
        for path in (res_vbd['excel'], tong_path):
            wb = load_workbook(path)
            try:
                ws = wb['vbd'] if path == tong_path else wb.active
                self.assertIsNone(ws.sheet_properties.tabColor)
                # Row 5 (page 1): B, C, F empty -> red; E empty -> not red; H empty on van-ban-di -> not red.
                self.assertTrue(has_error_fill(ws['B5']))
                self.assertTrue(has_error_fill(ws['C5']))
                self.assertTrue(has_error_fill(ws['F5']))
                self.assertFalse(has_error_fill(ws['D5']))
                self.assertFalse(has_error_fill(ws['E5']))
                self.assertFalse(has_error_fill(ws['H5']))
                # Row 6 (blank page 2): B, C, D, H must NOT be marked red.
                for col in ('B6', 'C6', 'D6', 'E6', 'H6'):
                    self.assertFalse(has_error_fill(ws[col]), f'{col} on blank row must not be red')
            finally:
                wb.close()

        for path in (res_tp['excel'], tong_path):
            wb = load_workbook(path)
            try:
                ws = wb['tp'] if path == tong_path else wb.active
                self.assertIsNone(ws.sheet_properties.tabColor)
                # Row 5 (page 1): C and H empty on tu-phap -> red; B, D, E, F filled -> not red.
                self.assertFalse(has_error_fill(ws['B5']))
                self.assertTrue(has_error_fill(ws['C5']))
                self.assertFalse(has_error_fill(ws['D5']))
                self.assertFalse(has_error_fill(ws['E5']))
                self.assertFalse(has_error_fill(ws['F5']))
                self.assertTrue(has_error_fill(ws['H5']))
                # Row 6 (blank page 2): B, C, D, H skipped.
                for col in ('B6', 'C6', 'D6', 'E6', 'H6'):
                    self.assertFalse(has_error_fill(ws[col]), f'{col} on blank row must not be red')
            finally:
                wb.close()

    def test_non_consecutive_folio_detected_through_commit_and_verify(self):
        pdf = self.input_root / 'tp' / 'folio-seq.pdf'
        _make_pdf(pdf, 4)
        rows = [
            {'page': 1, 'status': 'read', 'number': '01', 'date': '01/01/2025',
             'summary': 'Về việc đăng ký khai sinh cho A', 'author': 'UBND', 'folio': '1', 'codes': '1'},
            {'page': 2, 'status': 'read', 'number': '03', 'date': '02/01/2025',
             'summary': 'Về việc đăng ký khai sinh cho B', 'author': 'UBND', 'folio': '21', 'codes': '1'},
            {'page': 3, 'status': 'read', 'number': '02', 'date': '03/01/2025',
             'summary': 'Về việc đăng ký khai sinh cho C', 'author': 'UBND', 'folio': '5', 'codes': '1'},
            {'page': 4, 'status': 'read', 'number': '03', 'date': '04/01/2025',
             'summary': 'Về việc đăng ký khai sinh cho D', 'author': 'UBND', 'folio': '8-10', 'codes': '1'},
        ]
        res = commit_rows(
            pdf,
            rows,
            route='tu-phap',
            input_root=self.input_root,
            output_root=self.output_root,
            state_root=self.state_root,
        )
        self.assertEqual(res['status'], 'DONE')
        wb = load_workbook(res['excel'])
        try:
            ws = wb.active
            self.assertFalse(has_error_fill(ws['F5']))
            self.assertTrue(has_error_fill(ws['F6']))
            self.assertTrue(has_error_fill(ws['F7']))
            self.assertFalse(has_error_fill(ws['F8']))
            self.assertTrue(has_error_fill(ws['B5']))
            self.assertTrue(has_error_fill(ws['B6']))
            self.assertTrue(has_error_fill(ws['B7']))
            self.assertFalse(has_error_fill(ws['B8']))
            self.assertFalse(has_error_fill(ws['G6']))
            self.assertFalse(has_error_fill(ws['G7']))
            self.assertEqual(ws['G6'].value, 'Số ký hiệu nhảy cóc từ 1 -> 3')
            self.assertEqual(ws['G7'].value, 'Số ký hiệu trước lớn hơn sau: 3 -> 2')
            self.assertIsNone(ws['G8'].value)
        finally:
            wb.close()

    def test_image_byte_cap_and_subagent_group_partitioning(self):
        from scripts.chat_pipeline import _group_batches_for_subagents

        pdf = self.input_root / 'vb' / 'heavy.pdf'
        _make_pdf(pdf, 5)
        cap = 15_000
        prep = prepare_pdf(
            pdf,
            route='van-ban-di',
            pages_per_sheet=2,
            max_image_bytes=cap,
            input_root=self.input_root,
            output_root=self.output_root,
            state_root=self.state_root,
        )
        self.assertEqual(len(prep['batches']), 3)
        for batch in prep['batches']:
            self.assertEqual(batch['bytes'], Path(batch['image']).stat().st_size)
            self.assertLessEqual(batch['bytes'], cap)

        # Partitioning respects both max_sheets and max_bytes.
        fake_batches = [
            {'pages': [1, 2], 'image': 'a.jpg', 'bytes': 7_000_000},
            {'pages': [3, 4], 'image': 'b.jpg', 'bytes': 7_000_000},
            {'pages': [5, 6], 'image': 'c.jpg', 'bytes': 3_000_000},
            {'pages': [7, 8], 'image': 'd.jpg', 'bytes': 3_000_000},
        ]
        groups = _group_batches_for_subagents(fake_batches, max_sheets=4, max_bytes=12 * 1024 * 1024)
        self.assertEqual([g['pages'] for g in groups], [[1, 2], [3, 4, 5, 6], [7, 8]])
        self.assertEqual([g['total_bytes'] for g in groups], [7_000_000, 10_000_000, 3_000_000])

    def test_corners_mode_crops_top_left_and_right_at_high_dpi(self):
        from PIL import Image

        pdf = self.input_root / 'tp' / 'corners.pdf'
        pdf.parent.mkdir(parents=True, exist_ok=True)
        doc = pymupdf.open()
        try:
            for i in range(1, 8):
                page = doc.new_page(width=595, height=842)
                page.draw_rect(pymupdf.Rect(20, 20, 80, 60), color=(0, 0, 0), fill=(0, 0, 0))
                page.draw_rect(pymupdf.Rect(515, 20, 575, 60), color=(0, 0, 0), fill=(0, 0, 0))
            doc.save(pdf)
        finally:
            doc.close()

        prep = prepare_pdf(
            pdf,
            route='tu-phap',
            mode='corners',
            input_root=self.input_root,
            output_root=self.output_root,
            state_root=self.state_root,
        )
        self.assertEqual([b['pages'] for b in prep['batches']], [[1, 2, 3, 4, 5, 6], [7]])
        img_path = Path(prep['batches'][0]['image'])
        self.assertEqual(img_path.parent.name, 'chat_batches_corners')
        with Image.open(img_path) as im:
            # 200 DPI card height for 6 pages in 2x3 grid (~660px per card row, ~1989px total height).
            self.assertGreater(im.width, 2800)
            self.assertGreater(im.height, 1800)
            self.assertLess(im.height, 2500)

    def test_van_ban_di_default_full_dpi_max_sheets_and_compact_cli(self):
        import json
        import subprocess
        import sys
        from PIL import Image

        pdf = self.input_root / 'vb' / 'opt.pdf'
        _make_pdf(pdf, 1)
        prep = prepare_pdf(
            pdf,
            route='van-ban-di',
            input_root=self.input_root,
            output_root=self.output_root,
            state_root=self.state_root,
        )
        img_path = Path(prep['batches'][0]['image'])
        self.assertEqual(img_path.parent.name, 'chat_batches_full')
        with Image.open(img_path) as im:
            # van-ban-di full mode uses 115 DPI (~1345px tall), saving ~41% pixels vs 150 DPI (>1700px).
            self.assertLess(im.height, 1500)
            self.assertGreater(im.height, 1250)

        out = subprocess.check_output(
            [
                sys.executable,
                'scripts/chat_pipeline.py',
                'prepare',
                str(pdf),
                '--route',
                'van-ban-di',
                '--compact',
                '--input-root',
                str(self.input_root),
                '--output-root',
                str(self.output_root),
                '--state-root',
                str(self.state_root),
            ],
            text=True,
            encoding='utf-8',
        )
        compact = json.loads(out)
        self.assertIn('subagent_groups', compact)
        self.assertNotIn('batches', compact)
        self.assertEqual(compact['missing_count'], 1)
