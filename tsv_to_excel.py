# -*- coding: utf-8 -*-
"""Chuyen TSV/CSV muc luc sang Excel va gop tung thu muc thanh Tong.xlsx.
Mac dinh: thu muc output nam cung cap voi script. Khong doc/ghi de PDF.
Chay: python tsv_to_excel.py [--root DUONG_DAN]
Thu vien: pip install openpyxl
"""
from __future__ import annotations

import argparse
import copy
import csv
import os
import re
import sys
import tempfile
import time
import unicodedata
from pathlib import Path
from datetime import datetime
import textwrap

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HEADERS = (
    'STT', 'Số, ký hiệu văn bản', 'Ngày tháng văn bản',
    'Tên loại và trích yếu nội dung văn bản', 'Tác giả văn bản',
    'Tờ số/ Trang số', 'Ghi chú', 'Mã kèm theo',
)
KEYWORD = '[không rõ]'
RED = 'FFFF0000'
FOLIO_UNKNOWN_COLOR = 'FF000000'
ERROR_FILL = PatternFill('solid', fgColor=RED)
FOLIO_NUMBER = re.compile(r'[0-9]+')
FOLIO_NUMBER_OR_RANGE = re.compile(r'([0-9]+)(?:\s*[-–—]\s*([0-9]+))?')
INVALID = re.compile(r'[\\/*?:\[\]]')
EXCEL_EXT = {'.xlsx', '.xlsm'}
TEXT_EXT = {'.tsv', '.csv'}
TONG = 'Tong.xlsx'
TEMPLATE = Path(__file__).resolve().parent / 'MAU.xlsx'


def norm(s):
    return unicodedata.normalize('NFC', str(s)).casefold()


def header_key(s):
    return re.sub(r'\s+', '', norm(s).strip())


def generated(p):
    name = p.name.casefold()
    return (name.startswith(('~$', '.__excel_', 'tong_hop_excel_'))
            or name in {'tong.xlsx', 'tong.xlsm', 'mau.xlsx', 'mau(1).xlsx', 'mau (1).xlsx'})


def safe_title(name, used):
    base = INVALID.sub('_', name).strip().strip("'")[:31] or 'Sheet'
    out, n = base, 2
    while out.casefold() in used:
        suffix = f'_{n}'
        out = base[:31-len(suffix)] + suffix
        n += 1
    used.add(out.casefold())
    return out


def sort_key(p):
    return tuple((0, int(x)) if x.isdigit() else (1, x.casefold())
                 for x in re.split(r'(\d+)', p.name))


def read_rows(path):
    # UTF-8 BOM cua engine; ho tro ca UTF-16 Excel export.
    raw = path.read_bytes()
    encoding = 'utf-16' if raw.startswith((b'\xff\xfe', b'\xfe\xff')) else 'utf-8-sig'
    text = raw.decode(encoding)
    if path.suffix.lower() == '.tsv':
        # Engine ghi TSV thu cong, khong escape dau ngoac kep.
        rows = [line.split('\t') for line in text.splitlines() if line.strip()]
    else:
        import io
        try:
            dialect = csv.Sniffer().sniff(text[:8192], delimiters=',;\t')
        except csv.Error:
            dialect = 'excel'
        rows = [r for r in csv.reader(io.StringIO(text, newline=''), dialect)
                if any(x.strip() for x in r)]
    if not rows:
        raise ValueError('File rỗng, không có header.')
    keys = tuple(map(header_key, rows[0]))
    expected = tuple(map(header_key, HEADERS))
    if keys not in (expected, expected[:7]):
        raise ValueError('Header không đúng mẫu mục lục TSV/CSV 7 hoặc 8 cột.')
    count = len(keys)
    result = []
    for i, row in enumerate(rows[1:], 2):
        if len(row) > count:
            raise ValueError(f'Dòng dữ liệu {i}: thừa cột ({len(row)}/{count}).')
        # Chap nhan cac cot rong cuoi dong bi cat bo.
        row = list(row) + [''] * (8-len(row))
        if count == 7:
            row[6] = ''  # Mẫu 7 cột cũ không xuất ghi chú.
        result.append(row)
    return result


def format_folio_rows(rows):
    """Format column F for Excel using the immediately following source row."""
    formatted = [list(row) for row in rows]
    folios = [row[5].strip() for row in formatted]
    for index, (row, start) in enumerate(zip(formatted, folios)):
        if not start:
            row[5] = KEYWORD
            continue
        if index + 1 == len(folios) or not FOLIO_NUMBER.fullmatch(start):
            continue
        next_folio = FOLIO_NUMBER_OR_RANGE.fullmatch(folios[index + 1])
        if next_folio is None:
            continue
        next_start, next_end = next_folio.groups()
        next_start = int(next_start)
        if next_end is not None and int(next_end) < next_start:
            continue
        end = next_start - 1
        if end > int(start):
            row[5] = f'{start}-{str(end).zfill(len(start))}'
    return formatted


def mark_errors(ws):
    count = 0
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and KEYWORD in norm(cell.value):
                cell.fill = ERROR_FILL
                font = copy.copy(cell.font)
                font.color = FOLIO_UNKNOWN_COLOR if cell.column == 6 and cell.row >= 5 else 'FFFFFFFF'
                cell.font = font
                count += 1
    if count:
        ws.sheet_properties.tabColor = RED
    return count


def save_atomic(wb, dest, *, replace):
    dest.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix='.__excel_', suffix='.xlsx', dir=dest.parent)
    os.close(fd)
    try:
        wb.save(tmp)
        if not replace and dest.exists():
            raise FileExistsError(f'Excel đã tồn tại: {dest}')
        os.replace(tmp, dest)
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)


def first_year(rows):
    # Mẫu: lấy năm từ ngày đầu tiên hợp lệ ở cột C.
    for row in rows:
        value = row[2].strip()
        for fmt in ('%d/%m/%Y', '%d-%m-%Y', '%Y-%m-%d'):
            try:
                return str(datetime.strptime(value, fmt).year)
            except ValueError:
                pass
    return ''


def unfreeze(ws):
    ws.freeze_panes = None
    ws.sheet_view.pane = None  # bỏ cả split pane nếu có
    from openpyxl.worksheet.views import Selection
    ws.sheet_view.selection = [Selection(activeCell='A1', sqref='A1')]
    ws.sheet_view.topLeftCell = None


def convert(path, dest, *, replace=False, partial=False):
    rows = format_folio_rows(read_rows(path))
    # Dùng workbook mẫu thật để giữ font, viền, căn lề và kích thước A:G.
    # Mẫu được đóng gói cùng script; không sửa workbook mẫu trên đĩa.
    wb = load_workbook(TEMPLATE)
    ws = wb.active
    ws.title = safe_title(path.stem, set())
    try:
        body_styles = [copy.copy(ws.cell(5,c)._style) for c in range(1,8)]
        ws.delete_rows(5, max(0, ws.max_row-4))
        for idx in list(ws.row_dimensions):
            if idx >= 5:
                del ws.row_dimensions[idx]
        for r in (1,2,3):
            ws.unmerge_cells(f'A{r}:G{r}')
            ws.merge_cells(f'A{r}:H{r}')
        ws['A2'] = f'Số hồ sơ: {path.stem}'
        if partial:
            ws['A1'] = 'MỤC LỤC CHƯA HOÀN THÀNH — CẦN KIỂM TRA'
            ws['A1'].fill = PatternFill(fill_type='solid',fgColor='FFF2CC')
            ws.sheet_properties.tabColor = 'FFC000'
        ws['A3'] = f'Năm: {first_year(rows)}'
        ws['H4'] = HEADERS[7]
        ws['H4']._style = copy.copy(ws['G4']._style)
        ws.column_dimensions['H'].width = 23
        body_styles.append(copy.copy(body_styles[6]))
        # Chiều cao phù hợp chữ 18/20 và wrap text; không khóa hàng khi cuộn.
        ws.row_dimensions[1].height = 29
        ws.row_dimensions[2].height = 29
        ws.row_dimensions[3].height = 29
        ws.row_dimensions[4].height = 82
        for r, row in enumerate(rows, 5):
            lines = 1
            for c, value in enumerate(row, 1):
                cell = ws.cell(r,c)
                cell._style = copy.copy(body_styles[c-1])
                if value != '':
                    if c == 1 and re.fullmatch(r'[1-9]\d*', value):
                        cell.value = int(value)
                    else:
                        cell.value = value
                        cell.data_type = 's'  # giữ số 0 đầu và mã, không chạy công thức
                # 18pt Times New Roman: ước lượng số dòng hiển thị để không cắt chữ.
                width = ws.column_dimensions[get_column_letter(c)].width
                chars = max(4, int(width * 0.72))
                lines = max(lines, sum(max(1,len(textwrap.wrap(part, width=chars))) for part in value.split('\n')))
            ws.row_dimensions[r].height = min(409, max(26, 24*lines+5))
        unfreeze(ws)
        ws.page_setup.orientation = 'landscape'
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_area = f'A1:H{max(4,4+len(rows))}'
        # Không cố định hàng trên màn hình và không lặp hàng tiêu đề khi in.
        ws.print_title_rows = None
        errors = mark_errors(ws)
        save_atomic(wb,dest,replace=replace)
        return len(rows),errors
    finally:
        wb.close()


def copy_sheet(src, dst):
    # Copy cross-workbook styles by object, not style ID.
    styles = {}
    for row in src.iter_rows():
        for cell in row:
            if isinstance(cell, MergedCell):
                continue
            if cell.value is None and not cell.has_style and not cell.comment and not cell.hyperlink:
                continue
            t = dst.cell(cell.row,cell.column)
            t.value = cell.value
            t.data_type = cell.data_type
            if cell.has_style:
                k = cell.style_id
                if k not in styles:
                    styles[k] = tuple(copy.copy(getattr(cell,a)) for a in
                                      ('font','fill','border','alignment','number_format','protection'))
                t.font,t.fill,t.border,t.alignment,t.number_format,t.protection = styles[k]
            if cell.hyperlink:
                t._hyperlink = copy.copy(cell.hyperlink)
            if cell.comment:
                t.comment = copy.copy(cell.comment)
    for key, dim in src.column_dimensions.items():
        d = dst.column_dimensions[key]
        for a in ('width','hidden','outlineLevel','collapsed','min','max'):
            setattr(d,a,getattr(dim,a))
    for key, dim in src.row_dimensions.items():
        d = dst.row_dimensions[key]
        for a in ('height','hidden','outlineLevel','collapsed'):
            setattr(d,a,getattr(dim,a))
    for area in src.merged_cells.ranges:
        dst.merge_cells(str(area))
    unfreeze(dst)
    dst.sheet_format = copy.copy(src.sheet_format)
    dst.sheet_properties = copy.copy(src.sheet_properties)
    dst.sheet_view.showGridLines = src.sheet_view.showGridLines
    dst.page_margins = copy.copy(src.page_margins)
    dst.page_setup = copy.copy(src.page_setup)
    dst.print_options = copy.copy(src.print_options)
    dst.sheet_state = 'visible'
    dst.auto_filter = copy.deepcopy(src.auto_filter)
    dst.print_title_rows = src.print_title_rows
    dst.print_title_cols = src.print_title_cols
    if src.print_area:
        # print_area co the chua ten sheet cu: chi giu dia chi.
        areas = getattr(src, '_print_area', None)
        if areas is not None and hasattr(areas, 'ranges'):
            dst.print_area = [str(r) for r in areas.ranges]
        else:
            dst.print_area = src.print_area
    for region, rules in src.conditional_formatting._cf_rules.items():
        for rule in rules:
            dst.conditional_formatting.add(str(region.sqref), copy.deepcopy(rule))
    for validation in src.data_validations.dataValidation:
        dst.add_data_validation(copy.deepcopy(validation))
    return mark_errors(dst)


def combine(folder, files):
    dest = folder / TONG
    wb = Workbook()
    wb.remove(wb.active)
    used = set()
    count = errors = 0
    try:
        for p in files:
            src = load_workbook(p, data_only=False, keep_links=True)
            try:
                for i, ws in enumerate(src.worksheets):
                    name = p.stem if i == 0 else f'{p.stem}_{ws.title}'
                    out = wb.create_sheet(safe_title(name,used))
                    errors += copy_sheet(ws,out)
                    count += 1
            finally:
                src.close()
        if not count:
            raise ValueError('Không có worksheet để gộp.')
        # Neu mot file loi, khong thay Tong cu bang ban thieu sheet.
        save_atomic(wb,dest,replace=True)
        return count,errors
    finally:
        wb.close()



def export_completed(path, *, refresh=False, merge=True):
    """Export a completed TSV only; aggregate Excel siblings, never child folders."""
    path = Path(path).resolve()
    dest = path.with_suffix('.xlsx')
    if not dest.exists() or refresh:
        convert(path, dest, replace=refresh)
    result = {'excel': str(dest)}
    if merge:
        siblings = sorted((p for p in dest.parent.iterdir()
                           if p.is_file() and p.suffix.lower() in EXCEL_EXT
                           and not generated(p)), key=sort_key)
        combine(dest.parent, siblings)
        result['tong'] = str(dest.parent / TONG)
    return result


def run(root, *, refresh=False):
    totals = dict(converted=0, skipped=0, merged=0, errors=0, failed=0)
    for current, dirs, names in os.walk(root):
        dirs[:] = sorted(d for d in dirs if not d.startswith('.'))
        folder = Path(current)
        entries = sorted((folder/n for n in names if not generated(folder/n)), key=sort_key)
        text_files = [p for p in entries if p.suffix.lower() in TEXT_EXT]
        excel_files = [p for p in entries if p.suffix.lower() in EXCEL_EXT]
        existing = {p.stem.casefold():p for p in excel_files}
        failed_here = False
        for p in text_files:
            old = existing.get(p.stem.casefold())
            if old is not None and (not refresh or old.suffix.lower() != '.xlsx'):
                totals['skipped'] += 1
                continue
            dest = old if old is not None else p.with_suffix('.xlsx')
            try:
                rows,errors = convert(p,dest,replace=refresh)
                existing[p.stem.casefold()] = dest
                if dest not in excel_files:
                    excel_files.append(dest)
                totals['converted'] += 1
                print(f'  OK {p.relative_to(root)} -> {dest.name} | {rows} dòng | {errors} ô đỏ',flush=True)
            except Exception as e:
                failed_here = True
                totals['failed'] += 1
                print(f'  LỖI {p.relative_to(root)}: {e}',flush=True)
        # Khong gop file thu muc con vao thu muc cha.
        if excel_files:
            if failed_here:
                print(f'  BỎ QUA Tong: {folder} (còn file chuyển đổi lỗi)',flush=True)
                continue
            try:
                count,errors = combine(folder, sorted(excel_files,key=sort_key))
                totals['merged'] += 1
                totals['errors'] += errors
                print(f'  TONG {folder / TONG} | {count} sheet | {errors} ô đỏ',flush=True)
            except Exception as e:
                totals['failed'] += 1
                print(f'  LỖI gộp {folder}: {e}',flush=True)
    return totals


def main():
    for stream in (sys.stdout,sys.stderr):
        if hasattr(stream,'reconfigure'):
            stream.reconfigure(encoding='utf-8', errors='replace')
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--root',type=Path,default=Path(__file__).resolve().parent/'output')
    parser.add_argument('--refresh', action='store_true', help='Tạo lại Excel từ TSV/CSV (ghi đè .xlsx cùng tên).')
    args = parser.parse_args()
    root = args.root.resolve()
    if not root.is_dir():
        print(f'Không tìm thấy thư mục: {root}')
        return 1
    start = time.perf_counter()
    print(f'THƯ MỤC: {root}',flush=True)
    totals = run(root, refresh=args.refresh)
    print(f"\nHOÀN TẤT | {time.perf_counter()-start:.2f}s | "
          f"Excel mới: {totals['converted']} | Bỏ qua: {totals['skipped']} | "
          f"Tong: {totals['merged']} | Ô đỏ trong Tong: {totals['errors']} | Lỗi: {totals['failed']}")
    return 1 if totals['failed'] else 0


if __name__ == '__main__':
    raise SystemExit(main())
