import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from excel_output import KEYWORD, RED, TEMPLATE, TONG, combine, has_error_fill, write_excel


class ExcelPipelineTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.out = Path(temp.name)

    def test_folio_ranges_and_black_unknowns(self):
        dest = self.out / 'folios.xlsx'
        folios = ['1', '4', '7', '8', '10', '', '012', KEYWORD,
                  '020', '025-026', '03', '03', '02', '02/2025', '31']
        expected = ['1-3', '4-6', '7', '8-9', '10', KEYWORD, '012', KEYWORD,
                    '020-024', '025-026', '03', '03', '02', '02/2025', '31']
        rows = [[str(i), '', '', KEYWORD, '', folio, '', '']
                for i, folio in enumerate(folios, 1)]
        write_excel(rows, dest)
        combine(self.out, [dest])
        for path in (dest, self.out / TONG):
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
        dest = self.out / '1-2.xlsx'
        row = ['1', '001/2025', '06/01/2025', 'Về việc đăng ký khai sinh', 'UBND', '001', '', '1,Đơn xin,3']
        write_excel([row], dest)
        combine(self.out, [dest])
        template=load_workbook(TEMPLATE)
        t=template.active
        try:
            for target in (dest, self.out / TONG):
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

    def test_empty_required_columns_red_fill_and_mixed_combine(self):
        vbd = self.out / '1-vbd.xlsx'
        tp = self.out / '2-tp.xlsx'
        vbd_rows = [
            ['1', '', '01/01/2025', '', '', '1', '', ''],
        ]
        tp_rows = [
            ['1', '01', '01/01/2025', 'Về việc đăng ký khai sinh cho A', 'UBND', '1', '', ''],
        ]
        _, vbd_errors = write_excel(vbd_rows, vbd, route='van-ban-di')
        _, tp_errors = write_excel(tp_rows, tp, route='tu-phap')
        self.assertEqual(vbd_errors, 2)  # B5, D5 (E5 ignored, H5 ignored for van-ban-di)
        self.assertEqual(tp_errors, 1)   # H5
        _, total_errors = combine(self.out, [vbd, tp])
        self.assertEqual(total_errors, 3)
        wb = load_workbook(self.out / TONG)
        try:
            s_vbd = wb['1-vbd']
            self.assertTrue(has_error_fill(s_vbd['B5']))
            self.assertTrue(has_error_fill(s_vbd['D5']))
            self.assertFalse(has_error_fill(s_vbd['E5']))
            self.assertFalse(has_error_fill(s_vbd['H5']))
            s_tp = wb['2-tp']
            self.assertIsNone(s_tp.sheet_properties.tabColor)
            self.assertTrue(has_error_fill(s_tp['H5']))
        finally:
            wb.close()

    def test_non_consecutive_folio_ranges_marked_red_and_preserved(self):
        dest = self.out / 'folio-seq.xlsx'
        rows = [
            ['1', '01', '01/01/2025', 'Văn bản 1', 'UBND', '1', '', '1'],
            ['2', '02', '02/01/2025', 'Văn bản 2', 'UBND', '21', '', '1'],
            ['3', '03', '03/01/2025', 'Văn bản 3', 'UBND', '5', '', '1'],
            ['4', '04', '04/01/2025', 'Văn bản 4', 'UBND', '8-10', '', '1'],
        ]
        # format_folio_rows expands 1 -> 1-20 (before 21), keeps 21 (21 >= 5), expands 5 -> 5-7 (before 8-10).
        _, errors = write_excel(rows, dest, route='tu-phap')
        self.assertEqual(errors, 2)
        combine(self.out, [dest])
        for target in (dest, self.out / TONG):
            wb = load_workbook(target)
            try:
                ws = wb.active
                self.assertEqual([ws[f'F{r}'].value for r in range(5, 9)], ['1-20', '21', '5-7', '8-10'])
                self.assertFalse(has_error_fill(ws['F5']))
                self.assertTrue(has_error_fill(ws['F6']))
                self.assertTrue(has_error_fill(ws['F7']))
                self.assertFalse(has_error_fill(ws['F8']))
                self.assertEqual(ws['F6'].font.color.rgb, 'FF000000')
                self.assertEqual(ws['F7'].font.color.rgb, 'FF000000')
                self.assertIsNone(ws.sheet_properties.tabColor)
            finally:
                wb.close()

    def test_overlapping_and_reversed_folios_mark_all_three_red(self):
        dest = self.out / 'folio-three.xlsx'
        rows = [
            ['1', '01', '01/01/2025', 'Văn bản 1', 'UBND', '15-234', '', '1'],
            ['2', '02', '02/01/2025', 'Văn bản 2', 'UBND', '18-145', '', '1'],
            ['3', '03', '03/01/2025', 'Văn bản 3', 'UBND', '25-01', '', '1'],
        ]
        _, errors = write_excel(rows, dest, route='tu-phap')
        self.assertEqual(errors, 3)
        wb = load_workbook(dest)
        try:
            ws = wb.active
            for col_cell in ('F5', 'F6', 'F7'):
                self.assertTrue(has_error_fill(ws[col_cell]), col_cell)
        finally:
            wb.close()

    def test_tu_phap_doc_number_jumps_inversions_and_gaps_in_column_g(self):
        dest_tp = self.out / 'tp-nums.xlsx'
        dest_vbd = self.out / 'vbd-nums.xlsx'
        tp_rows = [
            ['1', '61/2015', '01/01/2015', 'Về việc A', 'UBND', '1', '', '1'],
            ['2', '67/2015', '02/01/2015', 'Về việc B', 'UBND', '2', '', '1'],
            ['3', '62/XNTTHN/2015', '03/01/2015', 'Về việc C', 'UBND', '3', '', '1'],
            ['4', '63/XNTTHN/2015', '04/01/2015', 'Về việc D', 'UBND', '4', '', '1'],
            ['5', '63/XNTTHN/2015', '05/01/2015', 'Về việc D2', 'UBND', '5', '', '1'],
            ['6', '66', '06/01/2015', 'Về việc E', 'UBND', '6', '', '1'],
            ['7', '68', '07/01/2015', 'Về việc F', 'UBND', '7', '', '1'],
            ['8', '65', '08/01/2015', 'Về việc G', 'UBND', '8', '', '1'],
            ['9', '', '09/01/2015', 'Về việc H', 'UBND', '9', '', '1'],
            ['10', '69', '10/01/2015', 'Về việc I', 'UBND', '10', '', '1'],
        ]
        vbd_rows = [
            ['1', '01/TTr-UBND', '01/01/2015', 'Tờ trình 1', 'UBND', '1', '', ''],
            ['2', '05/TTr-UBND', '02/01/2015', 'Tờ trình 5', 'UBND', '2', '', ''],
        ]
        write_excel(tp_rows, dest_tp, route='tu-phap')
        write_excel(vbd_rows, dest_vbd, route='van-ban-di')
        combine(self.out, [dest_tp, dest_vbd])
        for target in (dest_tp, self.out / TONG):
            wb = load_workbook(target)
            try:
                ws = wb['tp-nums'] if target.name == TONG else wb.active
                expected_g = [
                    None,
                    'Số ký hiệu nhảy cóc từ 61 -> 67',
                    'Số ký hiệu trước lớn hơn sau: 67 -> 62',
                    None,
                    None,
                    'Số ký hiệu nhảy cóc từ 63 -> 66',
                    'Số ký hiệu nhảy cóc từ 66 -> 68',
                    'Số ký hiệu trước lớn hơn sau: 68 -> 65',
                    None,
                    None,
                ]
                self.assertEqual([ws[f'G{r}'].value for r in range(5, 15)], expected_g)
                self.assertEqual(
                    [has_error_fill(ws[f'B{r}']) for r in range(5, 15)],
                    [True, True, True, False, True, True, True, True, True, False],
                )
                for r in range(5, 15):
                    self.assertFalse(has_error_fill(ws[f'G{r}']), f'G{r} must stay white')
                if target.name == TONG:
                    ws_vbd = wb['vbd-nums']
                    self.assertIsNone(ws_vbd['G5'].value)
                    self.assertIsNone(ws_vbd['G6'].value)
                    self.assertFalse(has_error_fill(ws_vbd['B5']))
                    self.assertFalse(has_error_fill(ws_vbd['B6']))
            finally:
                wb.close()
