"""Chat-direct Page Lock pipeline: prepare labeled batch images and commit verified outputs."""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import page_locked as pl
from excel_output import KEYWORD, norm, write_excel
from scripts import pdf_engine as pe

CHAT_VERSION = 'chat-page-lock-v1'
DEFAULT_DPI = 115
DEFAULT_FULL_DPI = 150
DEFAULT_VAN_BAN_DI_FULL_DPI = 115
DEFAULT_QUALITY = 75
DEFAULT_PAGES_PER_SHEET = 4
DEFAULT_BODY_PAGES_PER_SHEET = 6
DEFAULT_CORNERS_DPI = 200
DEFAULT_CORNERS_PAGES_PER_SHEET = 6
CORNER_HEIGHT_RATIO = 0.27
MAX_BATCH_IMAGE_BYTES = 4 * 1024 * 1024
DEFAULT_SUBAGENT_MAX_SHEETS = 6
DEFAULT_SUBAGENT_MAX_BYTES = 12 * 1024 * 1024
CROP_TOP_RATIOS = {'van-ban-di': 0.55}
CROP_BOTTOM_START = 0.85
# Civil status (tu-phap) forms place registration dates and official stamps across 58%-92%,
# right inside the middle-bottom band skipped by header/footer crops, so default extraction uses full pages.
FULL_PAGE_ROUTES = {'tu-phap'}
BODY_SPAN = (0.48, 0.88)
DEFAULT_STATE = ROOT / 'state'
DEFAULT_INPUT = ROOT / 'input'
DEFAULT_OUTPUT = ROOT / 'output'
BARE_VAN_BAN_DI_PREFIX = re.compile(r'^(?:về\s+việc|v\s*/\s*v)(?=\s*[:.\-–]|\s|$)')


def configure_utf8() -> None:
    """Ensure UTF-8 console output on Windows."""
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, 'reconfigure'):
            stream.reconfigure(encoding='utf-8', errors='backslashreplace')


def chat_signature(route: str, author: str = '') -> str:
    """Return a stable checkpoint signature for chat-direct extraction."""
    business = (ROOT / 'prompts' / pe.ROUTES[route]).read_text(encoding='utf-8-sig')
    payload = [CHAT_VERSION, route, author, business]
    if route in FULL_PAGE_ROUTES:
        payload.append('full-page-crops')
    return hashlib.sha256(json.dumps(payload, ensure_ascii=False).encode('utf-8')).hexdigest()


def load_chat_slots(cache_dir: Path, total_pages: int, route: str) -> dict[int, dict]:
    """Load and validate committed page slots from the chat checkpoint directory."""
    slots: dict[int, dict] = {}
    for page in range(1, total_pages + 1):
        slot_file = cache_dir / f'{page:06d}.json'
        if not slot_file.is_file():
            continue
        try:
            row = json.loads(slot_file.read_text(encoding='utf-8'))
            slots.update(pl.extract_valid({'rows': [row]}, {page}, route=route, from_checkpoint=True))
        except (OSError, ValueError):
            pass
    return slots


def _crop_or_full_card(page_obj, page_num: int, dpi: int, mode: str, route: str, cs_rgb):
    """Render one labeled page card (crops, body strip, corners strip, or full page)."""
    from PIL import Image, ImageDraw, ImageFont

    try:
        font = ImageFont.load_default(size=18)
    except TypeError:
        font = ImageFont.load_default()

    is_landscape = page_obj.rect.width >= page_obj.rect.height
    if mode == 'corners':
        effective_dpi = max(dpi, DEFAULT_CORNERS_DPI)
        pix = page_obj.get_pixmap(dpi=effective_dpi, colorspace=cs_rgb, alpha=False)
        img = Image.frombytes('RGB', (pix.width, pix.height), pix.samples)
        w, h = img.size
        ch = max(1, int(h * CORNER_HEIGHT_RATIO))
        top_band = img.crop((0, 0, w, ch))
        card = Image.new('RGB', (w, ch + 28), 'white')
        card.paste(top_band, (0, 26))
        draw = ImageDraw.Draw(card)
        draw.text((10, 2), f'PDF PAGE {page_num:06d} (TOP: LEFT=CODES | RIGHT=FOLIO)', fill=(0, 0, 0), font=font)
        return card

    use_full_card = mode == 'full' or is_landscape or route in FULL_PAGE_ROUTES
    if route in FULL_PAGE_ROUTES:
        effective_dpi = max(dpi, DEFAULT_FULL_DPI)
    elif use_full_card:
        effective_dpi = max(dpi, DEFAULT_VAN_BAN_DI_FULL_DPI)
    else:
        effective_dpi = dpi
    pix = page_obj.get_pixmap(dpi=effective_dpi, colorspace=cs_rgb, alpha=False)
    img = Image.frombytes('RGB', (pix.width, pix.height), pix.samples)
    w, h = img.size

    if use_full_card:
        card = Image.new('RGB', (w, h + 26), 'white')
        card.paste(img, (0, 24))
        header_label = f'PDF PAGE {page_num:06d} (FULL)'
    elif mode == 'body':
        y0, y1 = int(h * BODY_SPAN[0]), min(h, int(h * BODY_SPAN[1]))
        body = img.crop((0, y0, w, max(y0 + 1, y1)))
        card = Image.new('RGB', (w, body.height + 26), 'white')
        card.paste(body, (0, 24))
        header_label = f'PDF PAGE {page_num:06d} (BODY)'
    else:
        top_ratio = CROP_TOP_RATIOS.get(route, 0.55)
        top = img.crop((0, 0, w, max(1, int(h * top_ratio))))
        bot = img.crop((0, int(h * CROP_BOTTOM_START), w, h))
        card = Image.new('RGB', (w, top.height + bot.height + 28), 'white')
        card.paste(top, (0, 22))
        card.paste(bot, (0, 22 + top.height + 4))
        header_label = f'PDF PAGE {page_num:06d}'

    ImageDraw.Draw(card).text((10, 2), header_label, fill=(0, 0, 0), font=font)
    return card


def _encode_jpeg_under_limit(canvas, quality: int, max_bytes: int | None) -> bytes:
    """Encode a PIL Image as JPEG, stepping down quality/scale only if exceeding max_bytes."""
    from io import BytesIO
    from PIL import Image

    def _save(img, q: int) -> bytes:
        buf = BytesIO()
        img.save(buf, format='JPEG', quality=q, subsampling=0, optimize=True)
        return buf.getvalue()

    data = _save(canvas, quality)
    if max_bytes is None or max_bytes <= 0 or len(data) <= max_bytes:
        return data

    for q in (75, 65, 55):
        if q < quality:
            data = _save(canvas, q)
            if len(data) <= max_bytes:
                return data

    current = canvas
    for scale in (0.85, 0.7, 0.55, 0.4):
        new_size = (max(1, int(current.width * scale)), max(1, int(current.height * scale)))
        resized = current.resize(new_size, Image.Resampling.LANCZOS)
        data = _save(resized, 65)
        if len(data) <= max_bytes:
            return data
    return data


def _group_batches_for_subagents(
    batches: list[dict],
    *,
    max_sheets: int = DEFAULT_SUBAGENT_MAX_SHEETS,
    max_bytes: int = DEFAULT_SUBAGENT_MAX_BYTES,
) -> list[dict]:
    """Partition stitched batch images into size-bounded groups safe for one subagent call."""
    groups: list[dict] = []
    cur_pages: list[int] = []
    cur_images: list[str] = []
    cur_bytes = 0

    for batch in batches:
        b_bytes = int(batch.get('bytes', 0))
        would_exceed_sheets = len(cur_images) >= max_sheets
        would_exceed_bytes = bool(cur_images) and (cur_bytes + b_bytes > max_bytes)
        if would_exceed_sheets or would_exceed_bytes:
            groups.append({
                'group': len(groups) + 1,
                'pages': cur_pages,
                'images': cur_images,
                'total_bytes': cur_bytes,
            })
            cur_pages = []
            cur_images = []
            cur_bytes = 0
        cur_pages.extend(batch['pages'])
        cur_images.append(batch['image'])
        cur_bytes += b_bytes

    if cur_images:
        groups.append({
            'group': len(groups) + 1,
            'pages': cur_pages,
            'images': cur_images,
            'total_bytes': cur_bytes,
        })
    return groups


def _render_stitched_batches(
    pdf: Path,
    page_ids: list[int],
    batch_dir: Path,
    *,
    pages_per_sheet: int,
    dpi: int,
    quality: int,
    mode: str,
    route: str,
    max_image_bytes: int | None = MAX_BATCH_IMAGE_BYTES,
) -> list[dict]:
    """Render requested pages into stitched JPEG sheets with PDF PAGE labels."""
    from PIL import Image

    pymupdf = pe.module_pymupdf()
    pe.module_pillow()
    batch_dir.mkdir(parents=True, exist_ok=True)
    batches: list[dict] = []

    with pymupdf.open(pdf) as doc:
        for idx in range(0, len(page_ids), pages_per_sheet):
            group = page_ids[idx:idx + pages_per_sheet]
            cards = [_crop_or_full_card(doc[p - 1], p, dpi, mode, route, pymupdf.csRGB) for p in group]

            cols = 2 if len(cards) > 1 else 1
            rows_cnt = (len(cards) + cols - 1) // cols
            col_w = [
                max(cards[r * cols + c_idx].width for r in range(rows_cnt) if r * cols + c_idx < len(cards))
                for c_idx in range(cols)
            ]
            row_h = [
                max(cards[r * cols + c_idx].height for c_idx in range(cols) if r * cols + c_idx < len(cards))
                for r in range(rows_cnt)
            ]
            tot_w = sum(col_w) + 6 * (cols - 1)
            tot_h = sum(row_h) + 6 * (rows_cnt - 1)
            canvas = Image.new('RGB', (tot_w, tot_h), (230, 230, 230))
            y = 0
            for r in range(rows_cnt):
                x = 0
                for c_idx in range(cols):
                    i = r * cols + c_idx
                    if i < len(cards):
                        canvas.paste(cards[i], (x, y))
                    x += col_w[c_idx] + 6
                y += row_h[r] + 6

            tag = f'{mode}_{group[0]:04d}-{group[-1]:04d}_{dpi}dpi_q{quality}.jpg'
            out_path = batch_dir / tag
            data = _encode_jpeg_under_limit(canvas, quality, max_image_bytes)
            pe.atomic_write(out_path, data)
            batches.append({'pages': group, 'image': str(out_path), 'bytes': len(data)})
    return batches


def prepare_pdf(
    pdf_path: str | Path,
    *,
    route: str = 'van-ban-di',
    author: str = '',
    mode: str = 'full',
    pages: str | None = None,
    pages_per_sheet: int | None = None,
    dpi: int = DEFAULT_DPI,
    quality: int = DEFAULT_QUALITY,
    max_image_bytes: int | None = MAX_BATCH_IMAGE_BYTES,
    input_root: Path = DEFAULT_INPUT,
    output_root: Path = DEFAULT_OUTPUT,
    state_root: Path = DEFAULT_STATE,
    force: bool = False,
) -> dict:
    """Inspect PDF, check Page Lock checkpoint/output, and render pending batch images."""
    if route not in pe.ROUTES:
        raise ValueError(f'Route không hợp lệ: {route}')
    if pages_per_sheet is None:
        if mode == 'body':
            pages_per_sheet = DEFAULT_BODY_PAGES_PER_SHEET
        elif mode == 'corners':
            pages_per_sheet = DEFAULT_CORNERS_PAGES_PER_SHEET
        else:
            pages_per_sheet = DEFAULT_PAGES_PER_SHEET
    pdf = pe.canonical_path(pdf_path)
    folder = pe.output_folder(pdf, input_root, output_root)
    files = pl.output_files(folder, pdf.stem)
    source_sha = pl.digest(pdf)
    info = pe.inspect_pdf(pdf)
    total_pages = info['pages']

    if not force and not pages and files.marker.is_file():
        try:
            pl.verify_publication(files, source_folder=pdf.parent)
            return {
                'status': 'ALREADY_DONE',
                'pdf': str(pdf),
                'source_sha256': source_sha,
                'pages': total_pages,
                'excel': str(files.excel),
                'marker': str(files.marker),
                'batches': [],
                'subagent_groups': [],
            }
        except (OSError, ValueError):
            pass

    sig = chat_signature(route, author)
    cache_dir = state_root / 'page_locked_v33' / source_sha / sig
    cache_dir.mkdir(parents=True, exist_ok=True)
    slots = load_chat_slots(cache_dir, total_pages, route)

    if pages:
        target_pages = pe.parse_pages(pages, total_pages)
    else:
        target_pages = [p for p in range(1, total_pages + 1) if p not in slots]

    batch_mode = 'full' if (route in FULL_PAGE_ROUTES and mode != 'corners') else mode
    batch_dir = state_root / 'page_locked_v33' / source_sha / f'chat_batches_{batch_mode}'
    batches = (
        _render_stitched_batches(
            pdf,
            target_pages,
            batch_dir,
            pages_per_sheet=pages_per_sheet,
            dpi=dpi,
            quality=quality,
            mode=batch_mode,
            route=route,
            max_image_bytes=max_image_bytes,
        )
        if target_pages
        else []
    )
    return {
        'status': 'READY_TO_COMMIT' if not target_pages else 'PENDING_EXTRACTION',
        'pdf': str(pdf),
        'source_sha256': source_sha,
        'route': route,
        'pages': total_pages,
        'committed': len(slots),
        'missing': [p for p in range(1, total_pages + 1) if p not in slots],
        'target_pages': target_pages,
        'checkpoint_dir': str(cache_dir),
        'batches': batches,
        'subagent_groups': _group_batches_for_subagents(batches),
    }


def _normalize_row(raw: dict, *, route: str, default_author: str = '') -> dict:
    """Validate chat extraction keys strictly before Page Lock validation."""
    if not isinstance(raw, dict):
        raise ValueError('Mỗi phần tử trong rows phải là JSON object')
    page = raw.get('page')
    if type(page) is not int:
        raise ValueError(f'Dòng thiếu hoặc sai kiểu số trang nguyên "page": {raw}')

    allowed_keys = {'page', 'status', *pl.FIELDS}
    unknown = sorted(set(raw) - allowed_keys)
    if unknown:
        raise ValueError(
            f'Trang {page}: chứa key JSON không hợp lệ {unknown}; '
            f'chỉ cho phép {sorted(allowed_keys)}'
        )

    status = raw.get('status', 'read')
    if status not in ('read', 'blank', 'unreadable'):
        raise ValueError(f'Trang {page}: status không hợp lệ ({status!r})')

    if status != 'blank':
        required_keys = pl.FIELDS if route == 'tu-phap' else pl.FIELDS[:-1]
        missing_keys = [k for k in required_keys if k not in raw and not (k == 'author' and default_author)]
        if missing_keys:
            raise ValueError(
                f'Trang {page}: thiếu key JSON bắt buộc {missing_keys}; '
                f'schema cho {route} yêu cầu {list(required_keys)}'
            )

    item = dict(raw)
    item['status'] = status
    for key in pl.FIELDS:
        val = item.get(key)
        if val is None:
            item[key] = ''
        elif not isinstance(val, str):
            item[key] = str(val)
    if default_author and item['status'] == 'read' and not item['author'].strip():
        item['author'] = default_author
    if route != 'tu-phap':
        item['codes'] = ''

    if item['status'] == 'read' and not item['summary'].strip():
        raise ValueError(
            f'Trang {page}: status="read" nhưng "summary" (cột D) đang trống; '
            'hãy ghi trích yếu nội dung hoặc "[không rõ]"'
        )
    if (
        route == 'van-ban-di'
        and item['status'] == 'read'
        and BARE_VAN_BAN_DI_PREFIX.match(norm(item['summary']).strip())
    ):
        raise ValueError(
            f'Trang {page}: văn bản đi không được bắt đầu "summary" (cột D) bằng "Về việc"/"V/v"; '
            'hãy ghép tên loại (vd. "Quyết định về việc ...") hoặc dùng "Công văn về việc ..." nếu không có tên loại'
        )
    if item['status'] == 'blank' and any(item[k].strip() for k in pl.FIELDS):
        raise ValueError(f'Trang {page}: status="blank" không được chứa dữ liệu văn bản')
    if item['status'] == 'unreadable' and not any(KEYWORD in norm(item[k]) for k in pl.FIELDS):
        raise ValueError(f'Trang {page}: status="unreadable" phải có "{KEYWORD}" ở ít nhất một trường')
    return item


def commit_rows(
    pdf_path: str | Path,
    rows_input: list[dict] | dict,
    *,
    route: str = 'van-ban-di',
    author: str = '',
    input_root: Path = DEFAULT_INPUT,
    output_root: Path = DEFAULT_OUTPUT,
    state_root: Path = DEFAULT_STATE,
    merge: bool = True,
    replace_existing: bool = True,
    source_mode: str | None = None,
) -> dict:
    """Validate and checkpoint rows; publish MAU.xlsx workbook, marker, stats, and Tong.xlsx when complete."""
    if route not in pe.ROUTES:
        raise ValueError(f'Route không hợp lệ: {route}')
    pdf = pe.canonical_path(pdf_path)
    folder = pe.output_folder(pdf, input_root, output_root)
    files = pl.output_files(folder, pdf.stem)
    source_sha = pl.digest(pdf)
    total_pages = pe.inspect_pdf(pdf)['pages']

    raw_rows = rows_input.get('rows') if isinstance(rows_input, dict) else rows_input
    if not isinstance(raw_rows, list):
        raise ValueError('Dữ liệu đầu vào phải là danh sách rows hoặc {"rows": [...]}')

    normalized = [_normalize_row(r, route=route, default_author=author) for r in raw_rows]
    expected = set(range(1, total_pages + 1))
    seen_pages = set()
    for item in normalized:
        p = item['page']
        if p in seen_pages:
            raise ValueError(f'Trùng số trang {p} trong dữ liệu đầu vào')
        if p not in expected:
            raise ValueError(f'Trang {p} nằm ngoài phạm vi 1..{total_pages} của PDF')
        seen_pages.add(p)
    valid = pl.extract_valid({'rows': normalized}, expected, route=route)
    if len(valid) != len(normalized):
        raise ValueError('Dữ liệu sau kiểm tra Page Lock không khớp số dòng đầu vào')

    sig = chat_signature(route, author)
    cache_dir = state_root / 'page_locked_v33' / source_sha / sig
    cache_dir.mkdir(parents=True, exist_ok=True)
    for page, item in valid.items():
        pe.atomic_json(cache_dir / f'{page:06d}.json', item)

    slots = load_chat_slots(cache_dir, total_pages, route)
    missing = [p for p in range(1, total_pages + 1) if p not in slots]
    if missing:
        return {
            'status': 'PARTIAL',
            'pdf': str(pdf),
            'committed': len(slots),
            'pages': total_pages,
            'missing': missing,
        }

    if pl.digest(pdf) != source_sha:
        raise ValueError('PDF nguồn đã thay đổi trong quá trình xử lý')

    table_rows = pl.table(slots, total_pages, route)
    blank_rows = pl.blank_excel_rows(slots)
    write_excel(table_rows, files.excel, replace=replace_existing, route=route, blank_rows=blank_rows)
    pl.verify_excel(
        files.excel,
        table_rows,
        folio_ranges=True,
        route=route,
        blank_rows=blank_rows,
        check_empty_fills=True,
    )

    meta = {
        'version': pl.PUBLICATION_VERSION,
        'source_sha256': source_sha,
        'source_pdf': str(pdf),
        'signature': sig,
        'provider': 'antigravity-chat',
        'model': '',
        'route': route,
        'author': author,
        'pages': total_pages,
        'xlsx_sha256': pl.digest(files.excel),
        'excel_folio_ranges': True,
        'source_mode': source_mode or 'chat-full',
    }
    pe.atomic_json(files.marker, meta)
    stats_path = pl.write_batch_stats(folder, source_folder=pdf.parent)
    merged = pl.merge_folder(folder, source_folder=pdf.parent) if merge else None

    return {
        'status': 'DONE',
        'pdf': str(pdf),
        'pages': total_pages,
        'rows': len(table_rows),
        'excel': str(files.excel),
        'marker': str(files.marker),
        'stats': str(stats_path),
        'merged_sheets': merged[0] if merged else 0,
    }


def status_pdf(
    pdf_path: str | Path,
    *,
    route: str = 'van-ban-di',
    author: str = '',
    input_root: Path = DEFAULT_INPUT,
    output_root: Path = DEFAULT_OUTPUT,
    state_root: Path = DEFAULT_STATE,
) -> dict:
    """Report checkpoint and publication status for a PDF."""
    pdf = pe.canonical_path(pdf_path)
    folder = pe.output_folder(pdf, input_root, output_root)
    files = pl.output_files(folder, pdf.stem)
    source_sha = pl.digest(pdf)
    total_pages = pe.inspect_pdf(pdf)['pages']
    sig = chat_signature(route, author)
    cache_dir = state_root / 'page_locked_v33' / source_sha / sig
    slots = load_chat_slots(cache_dir, total_pages, route) if cache_dir.is_dir() else {}
    published = False
    if files.marker.is_file():
        try:
            pl.verify_publication(files, source_folder=pdf.parent)
            published = True
        except (OSError, ValueError):
            published = False
    return {
        'pdf': str(pdf),
        'source_sha256': source_sha,
        'pages': total_pages,
        'committed': len(slots),
        'missing': [p for p in range(1, total_pages + 1) if p not in slots],
        'published_verified': published,
        'excel': str(files.excel),
        'marker': str(files.marker),
    }


def main(argv: list[str] | None = None) -> int:
    configure_utf8()
    parser = argparse.ArgumentParser(description='Chat-direct Page Lock pipeline')
    sub = parser.add_subparsers(dest='command', required=True)

    def add_common(p):
        p.add_argument('pdf', help='Đường dẫn PDF trong input/')
        p.add_argument('--route', default='van-ban-di', choices=list(pe.ROUTES))
        p.add_argument('--author', default='')
        p.add_argument('--input-root', type=Path, default=DEFAULT_INPUT)
        p.add_argument('--output-root', type=Path, default=DEFAULT_OUTPUT)
        p.add_argument('--state-root', type=Path, default=DEFAULT_STATE)

    p_prep = sub.add_parser('prepare', help='Render ảnh ghép gắn nhãn PDF PAGE cho chat Vision')
    add_common(p_prep)
    p_prep.add_argument('--mode', default='full', choices=['crops', 'body', 'full', 'corners'])
    p_prep.add_argument('--pages', default=None, help='Ví dụ: 1-5,10')
    p_prep.add_argument('--pages-per-sheet', type=int, default=None)
    p_prep.add_argument('--dpi', type=int, default=DEFAULT_DPI)
    p_prep.add_argument('--quality', type=int, default=DEFAULT_QUALITY)
    p_prep.add_argument('--max-image-bytes', type=int, default=MAX_BATCH_IMAGE_BYTES)
    p_prep.add_argument('--force', action='store_true')
    p_prep.add_argument('--compact', action='store_true', help='Lược bỏ mảng trùng lặp khi in stdout')

    p_commit = sub.add_parser('commit', help='Lưu checkpoint và xuất Excel/JSON/Thong_ke/Tong.xlsx')
    add_common(p_commit)
    p_commit.add_argument('--rows-file', type=Path, required=True, help='File JSON chứa rows')
    p_commit.add_argument('--source-mode', default='chat-full', help='Ghi nhận chế độ ảnh nguồn vào marker')
    p_commit.add_argument('--no-merge', action='store_true', help='Không gộp Tong.xlsx')

    p_stat = sub.add_parser('status', help='Kiểm tra tiến độ checkpoint và xuất bản')
    add_common(p_stat)

    args = parser.parse_args(argv)
    if args.command == 'prepare':
        res = prepare_pdf(
            args.pdf,
            route=args.route,
            author=args.author,
            mode=args.mode,
            pages=args.pages,
            pages_per_sheet=args.pages_per_sheet,
            dpi=args.dpi,
            quality=args.quality,
            max_image_bytes=args.max_image_bytes,
            input_root=args.input_root,
            output_root=args.output_root,
            state_root=args.state_root,
            force=args.force,
        )
        if args.compact and res.get('status') == 'PENDING_EXTRACTION':
            res = {
                'status': res['status'],
                'pdf': res['pdf'],
                'route': res['route'],
                'pages': res['pages'],
                'committed': res['committed'],
                'missing_count': len(res['missing']),
                'subagent_groups': res['subagent_groups'],
            }
    elif args.command == 'commit':
        raw = json.loads(args.rows_file.read_text(encoding='utf-8-sig'))
        res = commit_rows(
            args.pdf,
            raw,
            route=args.route,
            author=args.author,
            input_root=args.input_root,
            output_root=args.output_root,
            state_root=args.state_root,
            merge=not args.no_merge,
            source_mode=args.source_mode,
        )
    else:
        res = status_pdf(
            args.pdf,
            route=args.route,
            author=args.author,
            input_root=args.input_root,
            output_root=args.output_root,
            state_root=args.state_root,
        )
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
