"""Collect per-PDF review findings and update the corresponding Markdown table."""

from codecs import BOM_UTF8
from collections import Counter
from dataclasses import dataclass
from datetime import datetime
from html import unescape
from itertools import groupby
import os
import re

from scripts.pdf_engine import atomic_write
from tsv_to_excel import FOLIO_NUMBER_OR_RANGE, KEYWORD, norm


REPORT_NAME = 'BAO-CAO-RA-SOAT.md'
LEVELS = ('none', 'low', 'medium', 'high')
LABELS = ('', 'Thấp', 'Trung bình', 'Cao')
ROUTE_LABELS = {'tu-phap': 'Tư pháp – hộ tịch', 'van-ban-di': 'Văn bản hành chính'}
HEADERS = ('Tên file', 'Loại hồ sơ', 'Dấu hiệu', 'Vị trí cần xem lại', 'Mức độ')
KEY_FIELDS = ('number', 'date', 'summary', 'folio')
FIELD_NAMES = {'number': 'số/ký hiệu', 'date': 'ngày', 'summary': 'trích yếu',
               'folio': 'tờ số', 'author': 'cơ quan', 'codes': 'mã kèm'}
DOCUMENT_NUMBER = re.compile(r'([0-9]{1,12})(\s*[-/]\s*\S.*)')
ADMIN_TYPES = {norm(label): label for label in (
    'Tờ trình', 'Quyết định', 'Kế hoạch', 'Báo cáo', 'Thông báo', 'Biên bản',
    'Giấy mời', 'Chỉ thị', 'Nghị quyết', 'Công văn đi',
)}
ADMIN_TYPES['công văn'] = 'Công văn đi'
COLUMN_LABEL = re.compile(r'\b[B-H]\s*\(([^()]+)\)', re.IGNORECASE)
NOTE_FIELD = re.compile(r'\b(?:số đăng ký|số/ký hiệu|số ký hiệu|ký hiệu|số văn bản|ngày|họ tên|tên người|'
                        r'trích yếu|tờ số|số tờ|mã kèm|cơ quan)\b')
NOTE_CONDITIONS = tuple((re.compile(pattern), specific, general) for pattern, specific, general in (
    (r'sửa đè', 'sửa đè', 'sửa đè'),
    (r'gạch sửa|sửa lại', 'sửa', 'có nét sửa'),
    (r'\bxén\b|\bkhuyết\b|cắt mất|mất mép', 'bị xén', 'scan khuyết'),
    (r'\bscan trùng\b|\bảnh(?: trang)? trùng\b', 'scan trùng', 'scan trùng'),
    (r'không thống nhất|không trùng|không khớp|mâu thuẫn|khác (với|nhau)', 'không khớp', 'thông tin không khớp'),
    (r'quá mờ|rất mờ', 'quá mờ', 'quá mờ'),
    (r'\bmờ\b|\bnhòe\b', 'mờ', 'scan mờ'),
    (r'lật ngược|xoay ngược|úp ngược', 'xoay ngược', 'scan xoay ngược'),
    (r'\blệch\b', 'lệch', 'scan lệch'),
    (r'(?:không|ko) rõ|không .*? rõ|khó đọc|khó phân biệt|dễ (đọc )?nhầm|chồng nét|nét dính|hoa văn|nét viền',
     'không rõ', 'không rõ'),
    (r'thiếu|bỏ trống', 'thiếu', 'thiếu thông tin'),
))
MISSING_DATA = 'thiếu dữ liệu'
LEGACY_MISSING_DATA = 'Chưa trích xuất được dữ liệu trang PDF'


@dataclass(frozen=True)
class Review:
    document_type: str
    signs: str
    pages: tuple[int, ...]
    level: str


def folio_bounds(value):
    match = FOLIO_NUMBER_OR_RANGE.fullmatch(value.strip())
    if match and len(match[1]) <= 12 and (not match[2] or len(match[2]) <= 12):
        return int(match[1]), int(match[2] or match[1])
    return None


def document_number(row):
    author = norm(row['author']).strip()
    match = DOCUMENT_NUMBER.fullmatch(norm(row['number']).strip())
    if author and KEYWORD not in author and match and KEYWORD not in match[2]:
        suffix = re.sub(r'\s+', '', match[2])
        return (author, suffix), int(match[1])
    return None


def dated_document(value):
    value = value.strip()
    if not re.fullmatch(r'[0-9/-]{8,10}', value):
        return None
    for pattern in ('%d/%m/%Y', '%d-%m-%Y', '%Y-%m-%d'):
        try:
            return datetime.strptime(value, pattern).date()
        except ValueError:
            continue
    return None


def type_label(row, route):
    label = ' '.join(row.get('document_type', '').split())
    if route != 'van-ban-di':
        return label
    if not label or norm(label) == norm(ROUTE_LABELS[route]):
        summary = ' '.join(norm(row['summary']).split())
        heading, separator, _ = summary.partition(' về việc ')
        return ADMIN_TYPES.get(heading, '') if separator else ''
    return ADMIN_TYPES.get(norm(label), label)


def short_notes(text):
    """Use brief conditions for both current notes and older checkpoints."""
    text = COLUMN_LABEL.sub(r'\1', ' '.join(text.split()))
    conditions = {}
    for clause in re.split(r'[.;]\s*|\s+/\s+|,\s+(?=(?:scan|quá mờ|không rõ)\b)', norm(text)):
        clause = clause.strip(' ,')
        if not clause:
            continue
        handwritten = 'viết tay' in clause
        many = re.search(r'nhiều (?:chữ )?viết tay', clause)
        if many:
            conditions['nhiều chữ viết tay'] = None
        field_match = NOTE_FIELD.search(clause)
        field = field_match[0] if field_match else ''
        if field in ('ký hiệu', 'số ký hiệu', 'số văn bản'):
            field = FIELD_NAMES['number']
        if field == 'số tờ':
            field = 'tờ số'
        for pattern, specific, general in NOTE_CONDITIONS:
            if pattern.search(clause):
                if field:
                    source = ' viết tay' if handwritten and specific in ('mờ', 'quá mờ', 'không rõ') else ''
                    caption = f'{field}{source} {specific}'
                else:
                    caption = general
                conditions[caption] = None
                break
        else:
            if not many:
                caption = clause if len(clause.split()) <= 6 else 'cần rà soát'
                conditions[caption] = None
    return tuple(conditions)


def assess_review(slots, route, missing=()):
    signs = {}
    types = Counter()
    type_labels = {}
    dated_pages = {}
    first_topic = {}
    highest = 0
    key_unknowns = 0
    first_image = {}
    previous_folio = previous_number = None
    previous_page = 0

    def flag(level, sign, *positions):
        nonlocal highest
        highest = max(level, highest)
        signs.setdefault(sign, set()).update(positions)

    for page, row in sorted(slots.items()):
        if row['status'] == 'blank':
            continue
        if label := type_label(row, route):
            key = norm(label)
            types[key] += 1
            type_labels.setdefault(key, label)

        note = row['notes'].strip()
        detail = row.get('review_detail', '').strip() or note
        fields = (*KEY_FIELDS, 'author', 'codes') if route == 'tu-phap' else (*KEY_FIELDS, 'author')
        unclear = [field for field in fields if KEYWORD in norm(row[field])]
        key_unknowns += sum(field in KEY_FIELDS for field in unclear)
        level = LEVELS.index(row.get('review_level', 'none'))
        if unclear or row['status'] == 'unreadable':
            level = max(level, 2)
        if detail:
            level = level or 2
            if route == 'tu-phap' and ('viết tay' in norm(note) or 'viết tay' in norm(detail)):
                level = 3
        if level:
            conditions = short_notes(detail)
            if not conditions:
                conditions = [f'{FIELD_NAMES[field]} không rõ' for field in unclear] or ['không rõ']
            for condition in conditions:
                flag(level, condition, page)

        if image := row.get('image_sha256'):
            original = first_image.setdefault(image, page)
            if page != original:
                flag(2, 'scan trùng', original, page)

        folio = folio_bounds(row['folio'])
        number = document_number(row)
        if route == 'van-ban-di' and (published := dated_document(row['date'])):
            dated_pages.setdefault(published.year, []).append(page)
            topic = ' '.join(norm(row['summary']).split()).rstrip('.')
            if number and topic and KEYWORD not in topic:
                first, original = first_topic.setdefault((number, published), (topic, page))
                if topic != first:
                    flag(2, 'trích yếu không khớp', original, page)
        if folio and folio[1] < folio[0]:
            flag(2, 'khoảng tờ số ghi lùi', page)
            folio = None
        if page == previous_page + 1:
            if folio and previous_folio:
                if folio[0] <= previous_folio[1]:
                    flag(2, 'tờ số lùi/trùng', previous_page, page)
                elif folio[0] > previous_folio[1] + 1:
                    flag(2, 'tờ số nhảy', previous_page, page)
            if number and previous_number and number[0] == previous_number[0] and number[1] < previous_number[1]:
                flag(2, 'số văn bản giảm', previous_page, page)
        previous_page, previous_folio, previous_number = page, folio, number

    if len(dated_pages) > 1:
        year, main_pages = max(dated_pages.items(), key=lambda item: len(item[1]))
        if len(main_pages) * 2 > sum(map(len, dated_pages.values())):
            for other, positions in sorted(dated_pages.items()):
                if other == year:
                    continue
                interleaved = [page for page in positions if main_pages[0] < page < main_pages[-1]]
                if interleaved:
                    flag(2, f'năm {other} xen năm {year}', *interleaved)

    if missing:
        flag(3 if len(missing) >= 3 else 2, MISSING_DATA, *missing)
    if not signs:
        return None
    document_type = ROUTE_LABELS[route]
    if types:
        primary, count = types.most_common(1)[0]
        if count * 2 > types.total():
            document_type = type_labels[primary]
    level = LABELS[max(highest, 3 if key_unknowns >= 3 else 0)]
    groups = {}
    for condition, positions in signs.items():
        groups.setdefault(tuple(sorted(positions)), []).append(condition)
    entries = [f'{page_ranges(positions, prefix="Trang ")}: {", ".join(conditions)}'
               for positions, conditions in sorted(groups.items())]
    pages = tuple(sorted(set().union(*signs.values())))
    return Review(document_type, '\n'.join(entries), pages, level)


def page_ranges(pages, *, prefix='Trang PDF '):
    ranges = []
    for _, sequence in groupby(enumerate(pages), key=lambda pair: pair[1] - pair[0]):
        run = [page for _, page in sequence]
        ranges.append(str(run[0]) if len(run) == 1 else f'{run[0]}–{run[-1]}')
    return prefix + ', '.join(ranges)


def table_cell(value):
    # Keep cell content literal even with Markdown punctuation in file names or notes.
    return ''.join(f'&#{ord(ch)};' if ch in '&<>|[]`*_~\\' else ch for ch in value.replace('\r', ' ').replace('\n', ' '))


def table_cells(line):
    cells = re.split(r'(?<!\\)\|', line.strip())
    if cells and not cells[0]:
        cells = cells[1:]
    if cells and not cells[-1]:
        cells = cells[:-1]
    return [cell.strip() for cell in cells]


def upsert_review(folder, filename, review):
    path = folder / REPORT_NAME
    original = path.read_bytes() if path.exists() else b''
    if review is None and not original:
        return None
    text = original.decode('utf-8-sig')
    newline = '\r\n' if '\r\n' in text else '\n'
    lines = text.splitlines()
    if review is not None:
        signs = '<br>'.join(map(table_cell, review.signs.splitlines()))
        cells = (table_cell(filename), table_cell(review.document_type), signs,
                 table_cell(page_ranges(review.pages)), table_cell(review.level))
        record = '| ' + ' | '.join(cells) + ' |'

    for index, line in enumerate(lines[:-1]):
        if tuple(table_cells(line)) != HEADERS:
            continue
        separator = table_cells(lines[index + 1])
        if len(separator) != len(HEADERS) or not all(re.fullmatch(r':?-{3,}:?', cell) for cell in separator):
            continue
        insert_at = index + 2
        matches = []
        while insert_at < len(lines):
            cells = table_cells(lines[insert_at])
            if len(cells) != len(HEADERS):
                break
            name = unescape(re.sub(r'\\([^\w\s])', r'\1', cells[0].removeprefix('`').removesuffix('`')))
            if os.path.normcase(name) == os.path.normcase(filename):
                matches.append(insert_at)
            insert_at += 1
        if review is None:
            # A successful resume clears the generated warning for missing data only.
            stale = []
            for i in matches:
                cells = table_cells(lines[i])
                pages = cells[3].replace('Trang PDF ', 'Trang ', 1)
                if cells[2] in (LEGACY_MISSING_DATA, f'{pages}: {MISSING_DATA}'):
                    stale.append(i)
            if not stale:
                return None
            for i in reversed(stale):
                del lines[i]
            action = 'resolved'
        elif matches:
            if len(matches) == 1 and lines[matches[0]] == record:
                return None
            lines[matches[0]] = record
            for duplicate in reversed(matches[1:]):
                del lines[duplicate]
            action = 'updated'
        else:
            lines.insert(insert_at, record)
            action = 'added'
        break
    else:
        if review is None:
            return None
        if not lines:
            lines.append('# Báo cáo rà soát hồ sơ')
        if lines[-1].strip():
            lines.append('')
        lines.extend(['| ' + ' | '.join(HEADERS) + ' |', '| --- | --- | --- | --- | --- |', record])
        action = 'added'

    data = (newline.join(lines) + newline).encode('utf-8-sig' if original.startswith(BOM_UTF8) else 'utf-8')
    atomic_write(path, data)
    return action
