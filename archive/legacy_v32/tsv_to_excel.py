"""Legacy conversion utility kept for reference."""
from __future__ import annotations

import argparse
import csv
import os
import re
import sys
import time
from pathlib import Path

from excel_output import TONG, combine, norm, sort_key, write_excel

HEADERS = (
    'STT', 'Số, ký hiệu văn bản', 'Ngày tháng văn bản',
    'Tên loại và trích yếu nội dung văn bản', 'Tác giả văn bản',
    'Tờ số/ Trang số', 'Ghi chú', 'Mã kèm theo',
)
EXCEL_EXT = {'.xlsx', '.xlsm'}
TEXT_EXT = {'.tsv', '.csv'}


def header_key(s):
    return re.sub(r'\s+', '', norm(s).strip())


def generated(p):
    name = p.name.casefold()
    return (name.startswith(('~$', '.__excel_', 'tong_hop_excel_'))
            or name in {'tong.xlsx', 'tong.xlsm', 'mau.xlsx', 'mau(1).xlsx', 'mau (1).xlsx'})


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


def convert(path, dest, *, replace=False, partial=False):
    return write_excel(read_rows(path), dest, replace=replace, partial=partial)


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
