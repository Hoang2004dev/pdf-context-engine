"""Write and combine Page Lock Excel workbooks."""
from __future__ import annotations

import copy
import os
import re
import tempfile
import unicodedata
from pathlib import Path
from datetime import datetime
import textwrap

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

KEYWORD = '[không rõ]'
RED = 'FFFF0000'
FOLIO_UNKNOWN_COLOR = 'FF000000'
ERROR_FILL = PatternFill('solid', fgColor=RED)
FOLIO_NUMBER = re.compile(r'[0-9]+')
FOLIO_NUMBER_OR_RANGE = re.compile(r'([0-9]+)(?:\s*[-–—]\s*([0-9]+))?')
LEADING_DOC_NUMBER = re.compile(r'^\s*(\d+)')
DOC_NUMBER_NOTE_PREFIXES = (
    'Số ký hiệu nhảy cóc từ ',
    'Số ký hiệu trước lớn hơn sau: ',
)
INVALID = re.compile(r'[\\/*?:\[\]]')
TONG = 'Tong.xlsx'
TEMPLATE = Path(__file__).resolve().parent / 'MAU.xlsx'


def norm(s):
    return unicodedata.normalize('NFC', str(s)).casefold()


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


EMPTY_CHECK_COLUMNS = {
    'van-ban-di': (2, 3, 4, 6),
    'tu-phap': (2, 3, 4, 6, 8),
}
ALL_EMPTY_CHECK_COLUMNS = (2, 3, 4, 6, 8)


def empty_highlight_columns(route: str | None = None) -> tuple[int, ...]:
    """Return 1-based data columns to mark red when empty (B, C, D, F, and H unless van-ban-di)."""
    return EMPTY_CHECK_COLUMNS.get(route, ALL_EMPTY_CHECK_COLUMNS)


def _is_empty(value) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())


def has_error_fill(cell) -> bool:
    """Return True if the cell already has solid red error highlighting."""
    fill = cell.fill
    return (
        fill is not None
        and fill.fill_type == 'solid'
        and fill.fgColor is not None
        and fill.fgColor.type == 'rgb'
        and fill.fgColor.rgb == RED
    )


def non_consecutive_folio_rows(row_values, *, blank_rows=frozenset()) -> set[int]:
    """Return 1-based Excel row indices whose column F breaks consecutive integer order."""
    bad_rows: set[int] = set()
    prev: tuple[int, int] | None = None
    for row_idx, val in row_values:
        if row_idx in blank_rows:
            prev = None
            continue
        text = '' if val is None else str(val).strip()
        match = FOLIO_NUMBER_OR_RANGE.fullmatch(text)
        if match is None:
            prev = None
            continue
        start_s, end_s = match.groups()
        start = int(start_s)
        end = int(end_s) if end_s is not None else start
        if prev is not None:
            prev_row, prev_end = prev
            if start != prev_end + 1:
                bad_rows.add(prev_row)
                bad_rows.add(row_idx)
        if end < start:
            bad_rows.add(row_idx)
            prev = None
            continue
        prev = (row_idx, end)
    return bad_rows


def is_doc_number_note(value) -> bool:
    """Return True if value is a Python-generated column B sequence note for column G."""
    return isinstance(value, str) and value.startswith(DOC_NUMBER_NOTE_PREFIXES)


def doc_number_anomalies(
    row_values,
    *,
    route=None,
    blank_rows=frozenset(),
) -> tuple[dict[int, str], set[int]]:
    """Return (column G notes, 1-based Excel rows to mark red in column B) for tu-phap."""
    if route != 'tu-phap':
        return {}, set()
    notes: dict[int, str] = {}
    bad_rows: set[int] = set()
    prev: tuple[int, int] | None = None
    for row_idx, val in row_values:
        if row_idx in blank_rows:
            prev = None
            continue
        text = '' if val is None else str(val).strip()
        match = LEADING_DOC_NUMBER.match(text) if text else None
        if match is None:
            prev = None
            continue
        curr_num = int(match.group(1))
        if prev is not None:
            prev_row, prev_num = prev
            if curr_num > prev_num + 1:
                notes[row_idx] = f'Số ký hiệu nhảy cóc từ {prev_num} -> {curr_num}'
                bad_rows.add(prev_row)
                bad_rows.add(row_idx)
            elif prev_num > curr_num:
                notes[row_idx] = f'Số ký hiệu trước lớn hơn sau: {prev_num} -> {curr_num}'
                bad_rows.add(prev_row)
                bad_rows.add(row_idx)
        prev = (row_idx, curr_num)
    return notes, bad_rows


def doc_number_notes(row_values, *, route=None, blank_rows=frozenset()) -> dict[int, str]:
    """Return 1-based Excel row notes in column G for tu-phap doc-number jumps or inversions."""
    return doc_number_anomalies(row_values, route=route, blank_rows=blank_rows)[0]


def mark_errors(ws, *, empty_cols=(), blank_rows=frozenset(), check_folio_order=False, route=None):
    """Highlight [không rõ], missing required cells, and broken B/F sequence cells in red."""
    count = 0
    empty_set = set(empty_cols)
    bad_folio_rows = (
        non_consecutive_folio_rows(
            ((r, ws.cell(r, 6).value) for r in range(5, ws.max_row + 1)),
            blank_rows=blank_rows,
        )
        if check_folio_order
        else set()
    )
    _, bad_doc_rows = (
        doc_number_anomalies(
            ((r, ws.cell(r, 2).value) for r in range(5, ws.max_row + 1)),
            route=route,
            blank_rows=blank_rows,
        )
        if route == 'tu-phap'
        else ({}, set())
    )
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and KEYWORD in norm(cell.value):
                cell.fill = ERROR_FILL
                font = copy.copy(cell.font)
                font.color = FOLIO_UNKNOWN_COLOR if cell.column == 6 and cell.row >= 5 else 'FFFFFFFF'
                cell.font = font
                count += 1
            elif cell.column == 6 and cell.row in bad_folio_rows:
                cell.fill = ERROR_FILL
                font = copy.copy(cell.font)
                font.color = FOLIO_UNKNOWN_COLOR
                cell.font = font
                count += 1
            elif cell.column == 2 and cell.row in bad_doc_rows:
                cell.fill = ERROR_FILL
                count += 1
            elif (
                cell.row >= 5
                and cell.row not in blank_rows
                and cell.column in empty_set
                and _is_empty(cell.value)
            ):
                cell.fill = ERROR_FILL
                count += 1
            elif cell.row >= 5 and has_error_fill(cell):
                count += 1
    tab_color = ws.sheet_properties.tabColor
    if tab_color is not None and getattr(tab_color, 'rgb', None) == RED:
        ws.sheet_properties.tabColor = None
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


def write_excel(rows, dest, *, replace=False, partial=False, route=None, blank_rows=None):
    """Write the page rows directly into a workbook based on the Excel template."""
    rows = format_folio_rows(rows)
    # Dùng workbook mẫu thật để giữ font, viền, căn lề và kích thước A:G.
    # Mẫu được đóng gói cùng script; không sửa workbook mẫu trên đĩa.
    wb = load_workbook(TEMPLATE)
    ws = wb.active
    ws.title = safe_title(dest.stem, set())
    try:
        body_styles = [copy.copy(ws.cell(5,c)._style) for c in range(1,8)]
        ws.delete_rows(5, max(0, ws.max_row-4))
        for idx in list(ws.row_dimensions):
            if idx >= 5:
                del ws.row_dimensions[idx]
        for r in (1,2,3):
            ws.unmerge_cells(f'A{r}:G{r}')
            ws.merge_cells(f'A{r}:H{r}')
        ws['A2'] = f'Số hồ sơ: {dest.stem}'
        if partial:
            ws['A1'] = 'MỤC LỤC CHƯA HOÀN THÀNH — CẦN KIỂM TRA'
            ws['A1'].fill = PatternFill(fill_type='solid',fgColor='FFF2CC')
            ws.sheet_properties.tabColor = 'FFC000'
        ws['A3'] = f'Năm: {first_year(rows)}'
        ws['H4'] = 'Mã kèm theo'
        ws['H4']._style = copy.copy(ws['G4']._style)
        ws.column_dimensions['H'].width = 23
        body_styles.append(copy.copy(body_styles[6]))
        # Chiều cao phù hợp chữ 18/20 và wrap text; không khóa hàng khi cuộn.
        ws.row_dimensions[1].height = 29
        ws.row_dimensions[2].height = 29
        ws.row_dimensions[3].height = 29
        ws.row_dimensions[4].height = 82
        blank_set = frozenset(blank_rows or ())
        col_g_notes = doc_number_notes(
            ((r, row[1]) for r, row in enumerate(rows, 5)),
            route=route,
            blank_rows=blank_set,
        )
        for r, row in enumerate(rows, 5):
            lines = 1
            for c, value in enumerate(row, 1):
                cell = ws.cell(r,c)
                cell._style = copy.copy(body_styles[c-1])
                if c == 7:
                    value = col_g_notes.get(r, '')
                if value != '':
                    if c == 1 and re.fullmatch(r'[1-9]\d*', value):
                        cell.value = int(value)
                    else:
                        cell.value = value
                        cell.data_type = 's'  # giữ số 0 đầu và mã, không chạy công thức
                if value != '':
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
        errors = mark_errors(
            ws,
            empty_cols=empty_highlight_columns(route),
            blank_rows=blank_set,
            check_folio_order=True,
            route=route,
        )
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
            body_note = cell.column == 7 and cell.row >= 5 and not is_doc_number_note(cell.value)
            if not body_note:
                t.value = cell.value
                t.data_type = cell.data_type
            if cell.has_style:
                k = cell.style_id
                if k not in styles:
                    styles[k] = tuple(copy.copy(getattr(cell,a)) for a in
                                      ('font','fill','border','alignment','number_format','protection'))
                t.font,t.fill,t.border,t.alignment,t.number_format,t.protection = styles[k]
            if cell.hyperlink and not body_note:
                t._hyperlink = copy.copy(cell.hyperlink)
            if cell.comment and not body_note:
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
    return mark_errors(dst, empty_cols=())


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
