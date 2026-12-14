"""V3.3: physical page slots, independent checkpoints and verified publication."""
import hashlib
import json
import re
from pathlib import Path, PureWindowsPath
from typing import NamedTuple
from collections import Counter
from concurrent.futures import FIRST_COMPLETED, ThreadPoolExecutor, wait
from openpyxl.utils import get_column_letter
from excel_output import (FOLIO_UNKNOWN_COLOR, KEYWORD, combine, doc_number_anomalies,
                          empty_highlight_columns, format_folio_rows, has_error_fill,
                          non_consecutive_folio_rows, norm, sort_key, write_excel)
from scripts import antigravity, pdf_engine as pe, vision_regions as regions
from scripts.local_ocr import BATCH_CHARACTERS, CachedOCR, OCR_RULES, contains_document_number, evidence

FIELDS=('number','date','summary','author','folio','codes')
CHECKPOINT_VERSION='page-lock-v1'
PUBLICATION_VERSION='page-lock-v2'
MARKER_SUFFIX='.page-lock.json'
STATS_NAME='Thong_ke.txt'
PAGE_ID_MARGIN=52
MIN_TAGGED_WIDTH=320
CODEX_IMAGE_BUDGET=6_000_000


class OutputFiles(NamedTuple):
    excel: Path
    marker: Path


def output_files(folder,stem,*,flat=False):
    folder=Path(folder)
    excel_dir,json_dir=(folder,folder) if flat else (folder/'excel',folder/'json')
    return OutputFiles(excel_dir/f'{stem}.xlsx',json_dir/f'{stem}{MARKER_SUFFIX}')

def digest(path):
    with Path(path).open('rb') as f:
        h=hashlib.sha256()
        for block in iter(lambda:f.read(1024*1024),b''): h.update(block)
        return h.hexdigest()

def page_spec(ids):
    """Format a nonempty, increasing list of IDs without filling gaps."""
    ranges = []
    start = end = ids[0]
    for page in ids[1:]:
        if page != end + 1:
            ranges.append(str(start) if start == end else f'{start}-{end}')
            start = page
        end = page
    ranges.append(str(start) if start == end else f'{start}-{end}')
    return ','.join(ranges)


def extract_valid(payload, expected, *, route, from_checkpoint=False):
    """Discard ambiguous duplicate IDs, never assign by array position."""
    rows=payload.get('rows') if isinstance(payload,dict) else None
    if not isinstance(rows,list): raise ValueError('Thiếu rows')
    counts=Counter(r['page'] for r in rows if isinstance(r,dict) and type(r.get('page')) is int)
    source_fields=FIELDS if route=='tu-phap' else FIELDS[:-1]
    fields=FIELDS if from_checkpoint else source_fields
    valid={}
    for r in rows:
        if not isinstance(r,dict): continue
        p=r.get('page')
        if type(p) is not int or p not in expected or counts[p]!=1: continue
        if r.get('status') not in ('read','blank','unreadable'): continue
        if any(not isinstance(r.get(k),str) for k in fields): continue
        if r['status']=='blank' and any(r[k].strip() for k in fields): continue
        if r['status']=='read' and not any(r[k].strip() for k in fields): continue
        if r['status']=='unreadable' and not any(KEYWORD in norm(r[k]) for k in fields): continue
        item={k:r[k] for k in ('page','status',*fields)}
        item.setdefault('codes','')
        valid[p]=item
    return valid

def table(slots,n,route):
    out=[]
    for p in range(1,n+1):
        r=slots.get(p)
        if r is None:
            vals=[KEYWORD]*5+['', KEYWORD]
        else:
            number,date,summary,author,folio,codes=(
                ' '.join(r[k].splitlines()).replace('\t',' ').strip() for k in FIELDS)
            vals=[number,date,summary,author,folio,'',codes]
        if route!='tu-phap':
            vals[-1]=''
        out.append([str(p),*vals])
    return out

def blank_excel_rows(slots):
    """Return 1-based Excel row numbers (data starts at row 5) for blank pages."""
    return frozenset(p + 4 for p, slot in slots.items() if slot.get('status') == 'blank')


def verify_excel(path, rows=None, *, pages=None, folio_ranges=True, legacy=False,
                 route=None, blank_rows=None, check_empty_fills=False):
    from openpyxl import load_workbook
    if rows is not None:
        pages=len(rows)
        if folio_ranges:
            rows=format_folio_rows(rows)
    expected_empty_cols = empty_highlight_columns(route)
    skip_rows = blank_rows or ()
    folio_checks = []
    doc_checks = []
    wb=load_workbook(path,read_only=True,data_only=False)
    try:
        if len(wb.worksheets)!=1: raise ValueError('Excel phải có đúng một sheet')
        ws=wb.active
        if ws.max_row!=pages+4: raise ValueError('Sai số dòng Excel')
        if not legacy and ws.max_column!=8: raise ValueError('Sai số cột Excel')
        for p,cells in enumerate(ws.iter_rows(min_row=5,max_col=8),1):
            actual=tuple(cell.value for cell in cells)
            if type(actual[0]) is not int or actual[0]!=p: raise ValueError(f'STT sai trang {p}')
            if legacy:
                actual=(*actual[:6],None,actual[7])
            if rows is not None and tuple('' if x is None else str(x) for x in (*actual[:6], actual[7]))!=tuple((*rows[p-1][:6], rows[p-1][7])):
                raise ValueError(f'Excel lệch dữ liệu trang {p}')
            if folio_ranges and KEYWORD in norm(actual[5]):
                color=cells[5].font.color
                if color is None or color.type!='rgb' or color.rgb!=FOLIO_UNKNOWN_COLOR:
                    raise ValueError(f'Sai màu chữ cột số tờ tại trang {p}')
            row_num = p + 4
            if not legacy:
                doc_checks.append((row_num, actual[1], actual[6], has_error_fill(cells[1])))
            if check_empty_fills and not legacy:
                folio_checks.append((row_num, actual[5], has_error_fill(cells[5])))
                if row_num not in skip_rows:
                    for col in expected_empty_cols:
                        val = actual[col - 1]
                        if (val is None or (isinstance(val, str) and not val.strip())) and not has_error_fill(cells[col - 1]):
                            raise ValueError(f'Ô trống chưa tô đỏ tại trang {p}, cột {get_column_letter(col)}')
        if not legacy and doc_checks:
            expected_notes, bad_doc_rows = doc_number_anomalies(
                ((r, b_val) for r, b_val, _, _ in doc_checks),
                route=route,
                blank_rows=skip_rows,
            )
            for row_num, _, g_val, b_is_red in doc_checks:
                expected_g = expected_notes.get(row_num, '')
                actual_g = '' if g_val is None else str(g_val)
                if actual_g != expected_g:
                    raise ValueError(
                        f'Cột G có dữ liệu không hợp lệ tại trang {row_num - 4}'
                        if not expected_g
                        else f'Cột G thiếu hoặc sai ghi chú số ký hiệu tại trang {row_num - 4}'
                    )
                if check_empty_fills and row_num in bad_doc_rows and not b_is_red:
                    raise ValueError(f'Số ký hiệu bất thường chưa tô đỏ tại trang {row_num - 4}, cột B')
        if check_empty_fills and not legacy and folio_checks:
            bad_folio_rows = non_consecutive_folio_rows(
                ((r, val) for r, val, _ in folio_checks),
                blank_rows=skip_rows,
            )
            for row_num, _, is_red in folio_checks:
                if row_num in bad_folio_rows and not is_red:
                    raise ValueError(f'Số tờ không liên tiếp chưa tô đỏ tại trang {row_num - 4}, cột F')
    finally: wb.close()

def process(runner,pdf):
    from cli_engine import (CODEX_EXTRACTION_INSTRUCTIONS, MAX_BATCH_PAGES, Paused, ROUTE_SCHEMA,
                            RunError, obj_schema, selected_model)
    r=runner; c=r.c; pdf=Path(pdf).resolve(); r.active_pdf=pdf
    provider=c['provider']; model=selected_model(c)
    use_ocr = c['source'] == 'ocr'
    use_crops = c['source'] == 'crops'
    r.read_rules()
    pdf=pe.canonical_path(pdf)
    folder=pe.output_folder(pdf,Path(c['input_root']),Path(c['output_root']))
    live_hash=digest(pdf); n=pe.inspect_pdf(pdf)['pages']; r.file_progress=(0,n)
    files=output_files(folder,pdf.stem)
    legacy=output_files(folder,pdf.stem,flat=True)
    if not any(p.exists() for p in files):
        if legacy.marker.is_file():
            files=legacy
        elif any(p.exists() for p in legacy):
            raise RunError('Có đầu ra cấu trúc cũ thiếu xác minh; hãy lưu trữ trước khi xuất mới')
    excel,marker=files
    meta=checked_publication_marker(files) if marker.exists() else None

    source=live_hash
    if meta is not None:
        if meta.get('provider',provider)!=provider or meta.get('fallback_pages'):
            raise RunError('PDF đã có bộ kết quả từ provider khác hoặc nhiều provider; chọn thư mục output riêng')
        # Older markers can store a separate checksum for verifying the current PDF.
        source=meta.get('source_sha256','')
        if (meta.get('version') not in (CHECKPOINT_VERSION,PUBLICATION_VERSION) or meta.get('pages')!=n
                or not isinstance(source,str) or not re.fullmatch(r'[0-9a-f]{64}',source)
                or live_hash!=meta.get('source_pdf_sha256',source)):
            raise RunError('Marker cũ, không hợp lệ hoặc PDF đã thay đổi')
    cache=r.base/'page_locked_v33'/source
    cache.mkdir(parents=True,exist_ok=True)
    route=c['route']; routefile=cache/'route.json'
    if provider=='antigravity' and meta is None:
        model_key=hashlib.sha256(model.encode('utf-8')).hexdigest()
        routefile=cache/f'route-antigravity-{model_key}.json'
    if use_ocr or use_crops:
        ocr = CachedOCR(r.base/'ocr_text_v1'/live_hash/str(c['dpi']),
                        r.base/'ocr_models', c['dpi'])
    if use_ocr:
        routefile = routefile.with_stem(f'{routefile.stem}-ocr-{c["dpi"]}')
    if excel.exists() and meta is None and not any(cache.glob('*/*.json')): raise RunError('Đầu ra cũ chưa có checkpoint Page Lock; chọn output mới')
    if route=='auto':
        if meta is not None and meta.get('route') in pe.ROUTES: route=meta['route']
        elif routefile.exists(): route=json.loads(routefile.read_text(encoding='utf-8'))['route']
        else:
            def check(v):
                if v.get('route') not in (*pe.ROUTES,'unknown'): raise ValueError('Route sai')
                return v['route']
            sample_ids = sorted({1, max(1, n // 2), n})
            classification = 'route: tu-phap cho hồ sơ hộ tịch; van-ban-di cho văn bản hành chính; unknown nếu thiếu căn cứ.'
            if use_ocr:
                samples = {page: evidence(result, header_only=True)
                           for page, result in ocr.read_pages(pdf, sample_ids, r.stop)}
                if r.stop.is_set():
                    raise Paused('Đã dừng an toàn')
                classification += '\n' + json.dumps(samples, ensure_ascii=False)
                sample_images = []
            elif use_crops:
                sheets = regions.render_sheets(pdf, sample_ids, cache/regions.VERSION, 150, 90,
                                               'classification', r.stop)
                sample_images = [sheet[1] for sheet, _, _ in sheets if sheet]
                if r.stop.is_set():
                    raise Paused('Đã dừng an toàn')
            else:
                sample_images = pe.render_pages(pdf, cache/'render', page_spec(sample_ids), 150, 'full', 85)
            route = r.retry(pdf.name+' / phân loại', sample_images, classification, ROUTE_SCHEMA, check)
            if route == 'unknown' and use_crops:
                sample_images = pe.render_pages(pdf, cache/'render', page_spec(sample_ids), 150, 'full', 85)
                route = r.recover(pdf.name+' / xác nhận loại hồ sơ', sample_images, classification, ROUTE_SCHEMA, check)
            if route=='unknown': raise RunError('Chưa xác định loại; chọn route thủ công')
            pe.atomic_json(routefile,{'route':route})
    business=(Path(__file__).parent/'prompts'/pe.ROUTES[route]).read_text(encoding='utf-8-sig')
    settings=[CHECKPOINT_VERSION,route,c['author'],business]
    if route == 'van-ban-di':
        settings.extend(('render-dpi', c['dpi']))
    if provider=='antigravity': settings.extend((provider,model))
    else: settings.append(CODEX_EXTRACTION_INSTRUCTIONS)
    if use_ocr:
        settings.extend(('ocr-text-v1', OCR_RULES, provider, model, c['dpi']))
    if use_crops:
        settings.extend((regions.VERSION, regions.REGION_RULES, regions.NAME_RULES,
                         r.read_rules(), provider, model, c['dpi'], c['quality']))
    signature=hashlib.sha256(json.dumps(settings,ensure_ascii=False).encode()).hexdigest()
    if meta is not None:
        saved_signature=meta.get('signature','')
        if not isinstance(saved_signature,str) or not re.fullmatch(r'[0-9a-f]{64}',saved_signature):
            raise RunError('Marker cũ hoặc không hợp lệ; không ghi đè')
        if saved_signature!=signature:
            # Finished workbooks are verified against the checkpoint that produced them.
            # Old markers can establish their route through the automatic route cache.
            same_settings=(meta.get('route'),meta.get('author'))==(route,c['author'])
            legacy_auto=('route' not in meta and 'author' not in meta and c['route']=='auto'
                         and routefile.is_file() and not c['author'])
            if not (same_settings or legacy_auto):
                raise RunError('Cấu hình khác checkpoint; chọn output mới')
        signature=saved_signature
    def load_slots(folder):
        slots={}
        mixed=False
        for p in range(1,n+1):
            file=folder/f'{p:06}.json'
            if file.is_file():
                try:
                    row=json.loads(file.read_text(encoding='utf-8'))
                    if isinstance(row,dict) and 'extraction_backend' in row:
                        mixed=True
                        continue
                    slots.update(extract_valid({'rows':[row]}, {p}, route=route, from_checkpoint=True))
                except (ValueError,OSError):
                    pass
        return slots,mixed

    slots,mixed=load_slots(cache/signature)
    if mixed:
        if meta is not None: raise RunError('Checkpoint có dữ liệu từ nhiều provider; chọn thư mục output riêng')
        # Keep the old checkpoint intact so a previously published bundle stays verifiable.
        signature=hashlib.sha256(f'{signature}:single-provider'.encode('ascii')).hexdigest()
        slots,_=load_slots(cache/signature)
    cache=cache/signature
    if meta is None:
        cache.mkdir(parents=True,exist_ok=True)
    def update():
        r.file_progress=(len(slots),n); r.emit('file',(str(pdf),'RUNNING',len(slots),n,route)); r.emit('stats',r.snapshot())

    update()
    if meta is not None:
        if len(slots)!=n: raise RunError('Checkpoint thiếu trang; không ghi đè')
        rows=table(slots,n,route)
        verify_excel(excel,rows,folio_ranges=meta.get('excel_folio_ranges',False),
                     legacy=meta['version']==CHECKPOINT_VERSION)
        r.current_rows=n; r.completed+=1; r.skipped+=1; r.emit('file',(str(pdf),'DONE',n,n,'SKIP | Page-lock')); return excel
    # Allow recovery of interrupted publication only if existing files match exact slots.
    if excel.exists() and len(slots)!=n: raise RunError('Có đầu ra cũ không chứng minh được ánh xạ; chọn output mới')
    source_fields = FIELDS if route == 'tu-phap' else FIELDS[:-1]
    page_schema=obj_schema({
        'page':{'type':'integer'},
        'status':{'type':'string','enum':['read','blank','unreadable']},
        **{k:{'type':'string'} for k in source_fields},
    })
    schema=obj_schema({'rows':{'type':'array','items':page_schema}})
    crop_schema = obj_schema({'rows': {'type': 'array', 'items': obj_schema({
        **page_schema['properties'],
        'followup': {'type': 'string', 'enum': ['none', 'full', 'names']},
    })}})
    name_row = obj_schema({
        'page': {'type': 'integer'},
        'addition': {'type': 'string'},
        'needs_full': {'type': 'boolean'},
    })
    names_schema = obj_schema({'rows': {'type': 'array', 'items': name_row}})
    supplement_schema = obj_schema({**schema['properties'], 'names': names_schema['properties']['rows']})
    extraction = business.strip()
    if route == 'van-ban-di':
        crop_extraction = '\n'.join(
            line for line in extraction.splitlines()
            if not line.startswith(('Thân bài:', 'Thiếu tiêu đề:'))
        )
    else:
        crop_extraction = extraction
    columns = 'number=B, date=C, summary=D, author=E, folio=F'
    if route == 'tu-phap':
        columns += ', codes=H'
    agy = provider == 'antigravity'
    budget = antigravity.INLINE_IMAGE_BUDGET if agy else CODEX_IMAGE_BUDGET

    def image_size(path):
        return antigravity.inline_image_size(path) if agy else path.stat().st_size

    def tagged_images(ids):
        images=pe.render_pages(pdf,cache/'render',page_spec(ids),c['dpi'],'full',c['quality'])
        if len(images)!=len(ids): raise RunError('Render thiếu ảnh')
        # Add physical page ID in an external white margin, without covering source content.
        from PIL import Image,ImageDraw,ImageFont
        tagged=[]
        suffix='jpg' if provider=='codex' else 'png'
        for p,img in zip(ids,images):
            if not img.name.startswith(f'page_{p:04d}_'): raise RunError('Ảnh sai ID')
            out=cache/f'PDF_PAGE_{p:06}_{c["dpi"]}_{c["quality"]}.{suffix}'
            if not out.exists():
                with Image.open(img) as original:
                    try: font=ImageFont.load_default(size=28)
                    except TypeError: font=ImageFont.load_default()
                    canvas=Image.new('RGB',(max(original.width,MIN_TAGGED_WIDTH),original.height+PAGE_ID_MARGIN),'white'); canvas.paste(original,(0,PAGE_ID_MARGIN))
                    ImageDraw.Draw(canvas).text((12,8),f'PDF PAGE {p:06d}',fill='black',font=font)
                    from io import BytesIO
                    b=BytesIO()
                    if suffix=='jpg':
                        # The source render is already JPEG. Preserve resolution and avoid chroma subsampling.
                        canvas.save(b,format='JPEG',quality=max(95,c['quality']),subsampling=0,optimize=True)
                    else:
                        canvas.save(b,format='PNG')
                    pe.atomic_write(out,b.getvalue())
            tagged.append(out)
        return tagged

    def batches(pages,step):
        # Carry a partially filled request across render groups.
        batch_ids, batch_images = [], []
        used = 0
        for start in range(0,len(pages),step):
            if r.stop.is_set(): return
            ids=pages[start:start+step]
            try:
                tagged=tagged_images(ids)
            except (OSError,ValueError,RunError) as exc:
                r.log(f'{pdf.name} {ids}: lỗi tạo ảnh: {exc}')
                continue
            for page, path in zip(ids, tagged):
                size = image_size(path)
                if batch_ids and used + size > budget:
                    yield batch_ids, batch_images
                    batch_ids, batch_images = [], []
                    used = 0
                batch_ids.append(page)
                batch_images.append(path)
                used += size
                if len(batch_ids) == step or used >= budget:
                    yield batch_ids, batch_images
                    batch_ids, batch_images = [], []
                    used = 0
        if batch_ids and not r.stop.is_set():
            yield batch_ids, batch_images

    def ocr_batches(pages, step):
        texts, used = {}, 0
        for page, result in ocr.read_pages(pdf, pages, r.stop):
            data = evidence(result)
            if not data:
                row = dict.fromkeys(FIELDS, '')
                row.update(page=page, status='blank')
                if not result.blank:
                    row.update(status='unreadable', summary=KEYWORD)
                commit({page: row})
                continue
            size = len(data)
            if texts and (len(texts) >= step or used + size > BATCH_CHARACTERS):
                yield list(texts), texts
                texts, used = {}, 0
            texts[page] = data
            used += size
        if texts and not r.stop.is_set():
            yield list(texts), texts

    deferred = {}
    queued = cache / 'vision_pending'

    def defer(page, kind, row=None):
        deferred[page] = {'followup': kind, 'row': row}
        pe.atomic_json(queued / f'{page:06}.json', deferred[page])

    def crop_batches(pages, step, profile, body_spans=None):
        ids, images, used = [], [], 0
        for start in range(0, len(pages), step):
            for sheet, blanks, full in regions.render_sheets(
                    pdf, pages[start:start+step], cache / regions.VERSION, c['dpi'],
                    max(90, c['quality']), profile, r.stop, body_spans=body_spans):
                if profile != 'body':
                    for page in full:
                        defer(page, 'full')
                    if blanks:
                        commit({page: {**dict.fromkeys(FIELDS, ''), 'page': page, 'status': 'blank'}
                                for page in sorted(blanks)})
                if not sheet:
                    continue
                sheet_ids, path = sheet
                size = image_size(path)
                if images and (used + size > budget or len(ids) + len(sheet_ids) > step):
                    yield ids, images
                    ids, images, used = [], [], 0
                    if r.stop.is_set():
                        return
                ids.extend(sheet_ids)
                images.append(path)
                used += size
                if len(ids) == step or used >= budget:
                    yield ids, images
                    ids, images, used = [], [], 0
                    if r.stop.is_set():
                        return
        if ids and not r.stop.is_set():
            yield ids, images

    def record_prompt(ids, *, cropped=False):
        rules = crop_extraction if cropped else extraction
        source_id = 'ID OCR' if use_ocr else 'nhãn PDF PAGE'
        author = f'\nĐơn vị mặc định: {c["author"]}.' if c['author'] else ''
        return f'{rules}{author}\npage={source_id}; {columns}.\nID bắt buộc: {page_spec(ids)}.'

    def request(ids, evidence_by_page, recovery=False, cropped=False):
        prompt = record_prompt(ids, cropped=cropped)
        expected = set(ids)
        images = evidence_by_page
        task_name = 'page-lock'
        if cropped:
            task_name = 'Vision ảnh ghép'
            prompt += '\n' + regions.REGION_RULES
        if use_ocr:
            images = []
            task_name = 'OCR văn bản'
            prompt += '\nOCR theo ID:\n' + json.dumps(evidence_by_page, ensure_ascii=False, separators=(',', ':'))

        def check(payload):
            found = extract_valid(payload, expected, route=route)
            if use_ocr:
                # OCR yielded text for every requested ID. A blank claim cannot erase it.
                found = {page: row for page, row in found.items() if row['status'] != 'blank'}
            if cropped:
                followups = {row['page']: row.get('followup') for row in payload['rows']
                             if isinstance(row, dict) and type(row.get('page')) is int}
                for page, item in found.items():
                    kind = followups.get(page)
                    if (kind not in ('none', 'names', 'full') or item['status'] != 'read'
                            or not item['summary'].strip()):
                        kind = 'full'
                    if kind == 'names' and route != 'van-ban-di':
                        kind = 'none'
                    item['followup'] = kind
            if not found:
                raise ValueError('Không có ID trang hợp lệ trong lượt trích xuất')
            return found

        call = r.recover if recovery else r.guarded_request
        found = call(f'{pdf.name} / {task_name} {ids}', images, prompt,
                     crop_schema if cropped else schema, check)
        if use_ocr:
            for p,item in found.items():
                number = item['number'].strip()
                if number and KEYWORD not in norm(number) and not contains_document_number(evidence_by_page[p], number):
                    item['number'] = KEYWORD
        return found
    def commit(found):
        for p,item in found.items():
            if p in slots: continue
            kind = item.pop('followup', 'none')
            if kind != 'none':
                defer(p, kind, item)
                continue
            pe.atomic_json(cache/f'{p:06}.json',item); slots[p]=item; r.pages+=1
            if p in deferred:
                deferred.pop(p)
                (queued / f'{p:06}.json').unlink(missing_ok=True)
        update()

    if use_crops:
        for p in range(1, n+1):
            path = queued / f'{p:06}.json'
            if p in slots or not path.is_file():
                continue
            try:
                entry = json.loads(path.read_text(encoding='utf-8'))
                if entry['followup'] == 'full':
                    deferred[p] = entry
                elif entry['followup'] == 'names':
                    found = extract_valid({'rows': [entry['row']]}, {p}, route=route, from_checkpoint=True)
                    if p in found:
                        deferred[p] = {**entry, 'row': found[p]}
            except (KeyError, OSError, TypeError, ValueError):
                pass

    batch_source = ocr_batches if use_ocr else batches
    missing = [p for p in range(1,n+1) if p not in slots and p not in deferred]
    step = c['batch_pages']
    pending = crop_batches(missing, step, route) if use_crops else batch_source(missing, step)
    if slots and missing:
        r.log(f'{pdf.name} | checkpoint {len(slots)}/{n} trang | còn {len(missing)} trang')
    page_limit=MAX_BATCH_PAGES if provider=='codex' else step*c['workers']
    in_flight=0
    next_batch=None
    pause=None
    with ThreadPoolExecutor(max_workers=c['workers']) as pool:
        jobs={}
        while True:
            while pause is None and not r.stop.is_set() and len(jobs)<c['workers']:
                if in_flight>=page_limit: break
                if next_batch is None:
                    next_batch=next(pending,None)
                if next_batch is None: break
                ids,images=next_batch
                if in_flight+len(ids)>page_limit: break
                if r.stop.is_set(): break
                in_flight+=len(ids)
                if provider=='codex' and not use_ocr:
                    mb=sum(path.stat().st_size for path in images)/1_000_000
                    r.log(f'{pdf.name} | gửi trang {ids} | {mb:.2f} MB | {in_flight}/{page_limit} trang đang xử lý')
                jobs[pool.submit(request,*next_batch,cropped=use_crops)]=ids
                next_batch=None
            if not jobs: break
            done,_=wait(jobs,return_when=FIRST_COMPLETED)
            for f in done:
                ids=jobs.pop(f)
                in_flight-=len(ids)
                try: commit(f.result())
                except Paused as exc: pause=exc
                except Exception as exc: r.log(f'{pdf.name} {ids}: {exc}')
    if pause is not None: raise pause
    if r.stop.is_set(): raise Paused('Đã dừng an toàn')

    if use_crops and deferred:
        names = sorted(p for p, entry in deferred.items() if entry['followup'] == 'names')
        names_to_verify = dict.fromkeys(names, regions.BODY)
        if names:
            try:
                for p, result in ocr.read_pages(pdf, names, r.stop):
                    if spans := regions.name_regions(result):
                        names_to_verify[p] = spans
                    else:
                        commit({p: deferred[p]['row']})
                        names_to_verify.pop(p)
            except Exception as exc:
                r.log(f'{pdf.name} | OCR dò tên không sẵn sàng ({type(exc).__name__}); Vision sẽ đọc các thân bài còn lại')
            r.log(f'{pdf.name} | dò tên trên {len(names)} trang | Vision đọc thêm {len(names_to_verify)} thân bài')
        if r.stop.is_set():
            raise Paused('Đã dừng an toàn')

        full_ids = sorted(p for p, entry in deferred.items() if entry['followup'] == 'full')
        planned_full = iter(batches(full_ids, step))
        next_full = next(planned_full, None) if names_to_verify else None
        paired_full = set()
        for ids, images in crop_batches(sorted(names_to_verify), step, 'body', names_to_verify):
            titles = {p: deferred[p]['row']['summary'] for p in ids}

            def read_names(items):
                items = [item for item in items if isinstance(item, dict)]
                counts = Counter(item['page'] for item in items if type(item.get('page')) is int)
                found = {}
                for item in items:
                    p = item.get('page')
                    if type(p) is not int or p not in titles or counts[p] != 1:
                        continue
                    addition = item.get('addition')
                    if not isinstance(addition, str) or type(item.get('needs_full')) is not bool:
                        continue
                    row = deferred[p]['row'].copy()
                    if item['needs_full']:
                        row['followup'] = 'full'
                        found[p] = row
                        continue
                    if addition.strip():
                        row['summary'] = row['summary'].rstrip(' .') + ' ' + ' '.join(addition.split())
                    found[p] = row
                return found

            name_prompt = regions.NAME_RULES + '\nTiêu đề theo ID:\n' + json.dumps(
                titles, ensure_ascii=False, separators=(',', ':')
            )
            prompt = name_prompt
            attached = images
            response_schema = names_schema
            tag = f'{pdf.name} / Vision xác nhận tên {ids}'
            full_pages = []
            if next_full:
                pages, paths = next_full
                if len(ids) + len(pages) <= step and sum(map(image_size, images + paths)) <= budget:
                    full_pages = pages
                    paired_full.update(pages)
                    attached = paths + images
                    response_schema = supplement_schema
                    tag = f'{pdf.name} / Vision bổ sung tên {ids}, toàn trang {pages}'
                    prompt = ('Trả rows cho các ID toàn trang, names cho các ID thân bài.\n'
                              + record_prompt(pages) + '\n\n' + name_prompt)
                    next_full = next(planned_full, None)

            def verify_supplement(payload):
                if full_pages:
                    found = extract_valid(payload, set(full_pages), route=route)
                    found.update(read_names(payload['names']))
                else:
                    found = read_names(payload['rows'])
                if not found:
                    raise ValueError('Thiếu ID hợp lệ trong lượt bổ sung')
                return found

            try:
                commit(r.guarded_request(tag, attached, prompt, response_schema, verify_supplement))
            except Paused:
                raise
            except Exception as exc:
                r.log(f'{pdf.name} {ids}: {exc}')

        full = sorted(p for p, entry in deferred.items() if entry['followup'] == 'full' and p not in paired_full)
        if full:
            r.log(f'{pdf.name} | Vision đọc toàn trang bổ sung: {full}')
        for batch in batches(full, step):
            try:
                commit(request(*batch))
            except Paused:
                raise
            except Exception as exc:
                r.log(f'{pdf.name} {batch[0]}: {exc}')

    # Only missing/duplicate/invalid slots are repaired, bounded by existing recovery budgets.
    missing=[p for p in range(1,n+1) if p not in slots]
    repair_step=min(c['repair_max_pages'],step)
    for batch in batch_source(missing,repair_step):
        try: commit(request(*batch,recovery=True))
        except Paused: raise
        except Exception as exc: r.log(f'Phục hồi {batch[0]}: {exc}')
    if r.stop.is_set(): raise Paused('Đã dừng an toàn')
    missing=[p for p in range(1,n+1) if p not in slots]
    if digest(pdf)!=source: raise RunError('PDF nguồn đã thay đổi trong lúc chạy')
    rows=table(slots,n,route)
    blank_rows=blank_excel_rows(slots)
    if missing:
        if c['partial_export']:
            batch=folder.relative_to(Path(c['output_root']))
            partial=output_files(r.base/'partial_v33'/r.session/batch,pdf.stem+'_CHUA_HOAN_THANH')
            write_excel(rows,partial.excel,replace=True,partial=True,route=route,blank_rows=blank_rows)
            verify_excel(partial.excel,rows,route=route,blank_rows=blank_rows,check_empty_fills=True)
            info=partial.marker.with_name(f'{partial.excel.stem}.json')
            pe.atomic_json(info,{'status':'PARTIAL','pages':n,'missing':missing,'source_sha256':source})
            raise RunError(f'Thiếu trang {missing}; đã lưu bản PARTIAL tại {partial.excel}')
        raise RunError(f'Thiếu trang {missing}')
    folio_ranges=True
    if excel.exists():
        # A previous run may have stopped after exporting a workbook without ranges.
        try:
            verify_excel(excel,rows,route=route,blank_rows=blank_rows)
        except ValueError:
            verify_excel(excel,rows,folio_ranges=False,route=route,blank_rows=blank_rows)
            folio_ranges=False
    else:
        write_excel(rows,excel,route=route,blank_rows=blank_rows)
        verify_excel(excel,rows,route=route,blank_rows=blank_rows,check_empty_fills=True)
    meta={'version':PUBLICATION_VERSION,'source_sha256':source,'source_pdf':str(pdf),'signature':signature,'provider':provider,'model':model,'route':route,'author':c['author'],'pages':n,'xlsx_sha256':digest(excel),'excel_folio_ranges':folio_ranges}
    if use_ocr or use_crops:
        meta['source_mode'] = c['source']
    pe.atomic_json(marker,meta)
    r.completed+=1; r.current_rows=n; r.emit('file',(str(pdf),'DONE',n,n,'Page-lock verified')); r.log(f'DONE {pdf.name} | {n} trang = {n} dòng | xác minh Excel OK'); return excel


def checked_publication_marker(files):
    xlsx,marker=files
    meta=json.loads(marker.read_text(encoding='utf-8'))
    if (not isinstance(meta,dict) or meta.get('version') not in (CHECKPOINT_VERSION,PUBLICATION_VERSION)
            or meta.get('status')=='PARTIAL' or type(meta.get('pages')) is not int or meta['pages']<1
            or not xlsx.is_file() or digest(xlsx)!=meta.get('xlsx_sha256')):
        raise ValueError(f'Excel chưa xác minh hoặc đã chỉnh sửa: {xlsx.name}')
    return meta


def verify_source(meta, xlsx, source_folder):
    recorded_path=meta.get('source_pdf')
    if not isinstance(recorded_path,str) or not recorded_path:
        raise ValueError(f'Marker thiếu đường dẫn PDF nguồn: {xlsx.stem}')
    source=Path(recorded_path)
    if source_folder is not None:
        windows_source=PureWindowsPath(recorded_path)
        name=windows_source.name if windows_source.is_absolute() else source.name
        source=Path(source_folder)/name
        if source.resolve().parent!=Path(source_folder).resolve():
            raise ValueError(f'PDF nguồn nằm ngoài thư mục input tương ứng: {xlsx.stem}')
    if (source.suffix.lower()!='.pdf' or source.stem.casefold()!=xlsx.stem.casefold()
            or not source.is_file() or digest(source)!=meta.get('source_pdf_sha256',meta.get('source_sha256'))):
        raise ValueError(f'PDF nguồn đã thay đổi hoặc không còn: {xlsx.stem}')


def verify_publication(files, *, source_folder=None):
    meta=checked_publication_marker(files)
    verify_source(meta,files.excel,source_folder)
    verify_excel(files.excel,pages=meta['pages'],folio_ranges=meta.get('excel_folio_ranges',False),
                 legacy=meta['version']==CHECKPOINT_VERSION,
                 route=meta.get('route'))
    return files.excel


def publications(folder):
    folder=Path(folder)
    result={}
    for marker_dir,flat in ((folder,True),(folder/'json',False)):
        for marker in marker_dir.glob(f'*{MARKER_SUFFIX}'):
            stem=marker.name.removesuffix(MARKER_SUFFIX)
            result[stem.casefold()]=output_files(folder,stem,flat=flat)
    return result.values()


def write_batch_stats(folder, *, source_folder=None):
    folder=Path(folder)
    entries=[]
    for files in sorted(publications(folder),key=lambda files:(sort_key(files.excel),files.excel.name.casefold())):
        try:
            meta=checked_publication_marker(files)
            verify_source(meta,files.excel,source_folder)
        except (OSError,ValueError):
            continue
        entries.append((files.excel.stem,meta['pages']))
    lines=[f'{stem}: {count}' for stem,count in entries]
    lines.append(f'{len(entries)} file, {sum(count for _,count in entries)} dòng')
    data=('\n'.join(lines)+'\n').encode('utf-8')
    path=folder/STATS_NAME
    if not path.is_file() or path.read_bytes()!=data:
        pe.atomic_write(path,data)
    return path


def merge_folder(folder, *, source_folder=None):
    files=[verify_publication(record,source_folder=source_folder) for record in publications(folder)]
    return combine(Path(folder),sorted(files,key=sort_key)) if files else (0,0)

def merge_verified(root, *, input_root=None):
    root=Path(root); folders=set(); result={}
    input_root=Path(input_root).resolve() if input_root is not None else None
    for marker in root.rglob(f'*{MARKER_SUFFIX}'):
        stem=marker.name.removesuffix(MARKER_SUFFIX)
        if marker.parent!=root and marker.parent.name=='json' and not marker.with_name(f'{stem}.xlsx').is_file():
            folders.add(marker.parent.parent)
        else:
            folders.add(marker.parent)
    for folder in sorted(folders):
        source_folder=input_root/folder.relative_to(root) if input_root is not None else None
        if source_folder is not None and not source_folder.resolve().is_relative_to(input_root):
            raise ValueError(f'Thư mục PDF nguồn nằm ngoài input: {source_folder}')
        result[str(folder)]=merge_folder(folder,source_folder=source_folder)
    return result
