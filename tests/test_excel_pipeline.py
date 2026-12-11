import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
import pymupdf
from openpyxl import load_workbook
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT/'scripts'))
import pdf_engine as e
import tsv_to_excel as x

class ExcelPipelineTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.base = Path(self.tmp.name)
        self.inp, self.out, self.scratch = (self.base/n for n in ('input','output','scratch'))
    def tearDown(self): self.tmp.cleanup()
    def complete(self, name, kind='tu-phap', **flags):
        p = self.inp/name
        p.parent.mkdir(parents=True, exist_ok=True)
        with pymupdf.open() as doc:
            doc.new_page(); doc.save(p)
        plan = e.advance(p,self.scratch,self.inp,self.out,kind)
        rows = [['','001/2025','06/01/2025','Về việc đăng ký khai sinh cho [không rõ]','UBND','001','must vanish','1,Đơn xin,3']]
        e.atomic_write(Path(plan['tasks'][0]['output_tsv']),e.rows_to_tsv_bytes(rows))
        return p,e.advance(p,self.scratch,self.inp,self.out,**flags)
    def test_auto_export_and_merge(self):
        _,a=self.complete('An Hòa/51-218.pdf')
        _,b=self.complete('An Hòa/51-219.pdf',kind='van-ban-di')
        _,c=self.complete('An Hòa/child/51-220.pdf')
        with self.assertRaises(FileNotFoundError):
            load_workbook(self.out/'Tong.xlsx')
        w=load_workbook(a['excel']); s=w.active
        self.assertEqual(s['B5'].value,'001/2025')
        self.assertEqual(s['F5'].value,'001')
        self.assertIsNone(s['G5'].value)
        self.assertEqual(s['H5'].value,'1,Đơn xin,3')
        self.assertEqual(s['D5'].fill.fgColor.rgb,'FFFF0000')
        self.assertEqual(s.sheet_properties.tabColor.rgb,'FFFF0000');w.close()
        w=load_workbook(b['tong']);self.assertEqual(w.sheetnames,['51-218','51-219'])
        self.assertIsNone(w['51-219']['H5'].value)
        self.assertEqual(w['51-218']['H5'].value,'1,Đơn xin,3');w.close()
        w=load_workbook(c['tong']);self.assertEqual(w.sheetnames,['51-220']);w.close()
    def test_existing_excel_untouched_and_bulk(self):
        p,a=self.complete('A/1-2.pdf'); dest=Path(a['excel'])
        initial=dest.read_bytes()
        _,b=self.complete('A/1-3.pdf',no_excel=True)
        self.assertNotIn('excel',b)
        self.assertEqual(x.run(self.out)['converted'],1)
        self.assertEqual(dest.read_bytes(),initial)
        self.assertEqual(x.run(self.out)['converted'],0)
        w=load_workbook(self.out/'A/Tong.xlsx'); self.assertEqual(w.sheetnames,['1-2','1-3']);w.close()
    def test_merge_failure_keeps_tsv_and_excel(self):
        with patch('tsv_to_excel.combine',side_effect=PermissionError('Tong is open')):
            p,a=self.complete('A/1-2.pdf')
        self.assertEqual(a['state'],'DONE');self.assertIn('excel_error',a)
        self.assertTrue(Path(a['output']).is_file())
        self.assertTrue(Path(a['output']).with_suffix('.xlsx').is_file())
        fixed=e.advance(p,self.scratch,self.inp,self.out)
        self.assertNotIn('excel_error',fixed);self.assertTrue(Path(fixed['tong']).is_file())
    def test_no_merge(self):
        _,a=self.complete('A/1-2.pdf',no_merge=True)
        self.assertTrue(Path(a['excel']).is_file());self.assertNotIn('tong',a)
        self.assertFalse((self.out/'A/Tong.xlsx').exists())
    def test_legacy_seven_columns(self):
        self.out.mkdir()
        p=self.out/'2-3.tsv';p.write_text('\t'.join(x.HEADERS[:7])+'\n1\t01\t\tVề việc đăng ký khai sinh cho con bà A\t\t\tghi chú cũ\n',encoding='utf-8')
        self.assertEqual(x.run(self.out)['converted'],1)
        w=load_workbook(p.with_suffix('.xlsx'));self.assertEqual(w.active.max_column,8)
        self.assertIsNone(w.active['G5'].value);self.assertIsNone(w.active['H5'].value);w.close()

    def test_folio_ranges_and_black_unknowns(self):
        self.out.mkdir()
        source = self.out / 'folios.tsv'
        dest = source.with_suffix('.xlsx')
        folios = ['1', '4', '7', '8', '10', '', '012', x.KEYWORD,
                  '020', '025-026', '03', '03', '02', '02/2025', '31']
        expected = ['1-3', '4-6', '7', '8-9', '10', x.KEYWORD, '012', x.KEYWORD,
                    '020-024', '025-026', '03', '03', '02', '02/2025', '31']
        data = e.rows_to_tsv_bytes([[str(i), '', '', x.KEYWORD, '', folio, '', '']
                                    for i, folio in enumerate(folios, 1)])
        source.write_bytes(data)
        x.convert(source, dest)
        x.combine(self.out, [dest])
        self.assertEqual(source.read_bytes(), data)
        for path in (dest, self.out / x.TONG):
            wb = load_workbook(path)
            try:
                sheet = wb.active
                self.assertEqual([sheet.cell(r, 6).value for r in range(5, 5 + len(folios))], expected)
                self.assertEqual(sheet['F10'].font.color.rgb, 'FF000000')
                self.assertEqual(sheet['F12'].font.color.rgb, 'FF000000')
                self.assertEqual(sheet['D10'].font.color.rgb, 'FFFFFFFF')
                self.assertTrue(all(sheet.cell(r, 7).value is None for r in range(5, 5 + len(folios))))
            finally:
                wb.close()

    def test_mau_layout_and_no_freeze(self):
        _,a=self.complete('A/1-2.pdf')
        template=load_workbook(x.TEMPLATE)
        t=template.active
        try:
            for target in (a['excel'], a['tong']):
                w=load_workbook(target); s=w.active
                try:
                    self.assertIsNone(s.freeze_panes)
                    self.assertIsNone(s.sheet_view.pane)
                    self.assertEqual(s['A1'].value,t['A1'].value)
                    self.assertEqual(s['A2'].value,'Số hồ sơ: 1-2')
                    self.assertEqual(s['A3'].value,'Năm: 2025')
                    self.assertEqual(s['A4'].value,'Số thứ tự')
                    self.assertEqual(s['C4'].value,'Ngày, tháng, năm văn bản')
                    self.assertEqual(s['H4'].value,'Mã kèm theo')
                    self.assertEqual(s['B5'].font.sz,18)
                    self.assertEqual(s['D4'].font.sz,20)
                    self.assertEqual(s['D5'].font.name,'Times New Roman')
                    for attr in ('horizontal','vertical','wrap_text'):
                        self.assertEqual(getattr(s['D5'].alignment,attr),getattr(t['D5'].alignment,attr))
                    for side in ('left','right','top','bottom'):
                        self.assertEqual(getattr(s['B5'].border,side).style,getattr(t['B5'].border,side).style)
                    for c in 'ABCDEFG':
                        self.assertEqual(s.column_dimensions[c].width,t.column_dimensions[c].width)
                    self.assertEqual(s['H5'].value,'1,Đơn xin,3')
                    self.assertIsNone(s['G5'].value)
                    self.assertEqual(set(map(str,s.merged_cells.ranges)),{'A1:H1','A2:H2','A3:H3'})
                    self.assertEqual(s.max_row,5)
                finally:
                    w.close()
        finally:
            template.close()

    def test_refresh_and_exclude_template(self):
        _,a=self.complete('A/1-2.pdf')
        from shutil import copyfile
        copyfile(x.TEMPLATE,self.out/'A/MAU.xlsx')
        dest=Path(a['excel'])
        w=load_workbook(dest);w.active.freeze_panes='A5';w.active['A1']='old';w.save(dest);w.close()
        result=x.run(self.out,refresh=True)
        self.assertEqual(result['converted'],1)
        self.assertEqual(result['failed'],0)
        for target in (dest, Path(a['tong'])):
            w=load_workbook(target)
            try:
                self.assertEqual(w.sheetnames,['1-2'])
                self.assertIsNone(w.active.freeze_panes)
                self.assertEqual(w.active['A1'].value,'MỤC LỤC VĂN BẢN')
            finally:
                w.close()
