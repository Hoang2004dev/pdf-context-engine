"""V3.3: physical page slots, independent checkpoints and verified publication."""
import hashlib
import json
import re
from pathlib import Path, PureWindowsPath
from typing import NamedTuple
from collections import Counter
from concurrent.futures import FIRST_COMPLETED, ThreadPoolExecutor, wait
from review_report import FIELD_NAMES, LEVELS, assess_review, short_notes
from scripts import antigravity, pdf_engine as pe
from tsv_to_excel import FOLIO_UNKNOWN_COLOR, KEYWORD, convert, format_folio_rows, norm

FIELDS=('number','date','summary','author','folio','codes')
VERSION='page-lock-v1'
MARKER_SUFFIX='.page-lock.json'
STATS_NAME='Thong_ke.txt'
PAGE_ID_MARGIN=52
MIN_TAGGED_WIDTH=320
CODEX_IMAGE_BUDGET=6_000_000


class OutputFiles(NamedTuple):
    tsv: Path
    excel: Path
    marker: Path


def output_files(folder,stem,*,flat=False):
    folder=Path(folder)
    tsv_dir,excel_dir,json_dir=(folder,folder,folder) if flat else (
        folder/'tsv',folder/'excel',folder/'json')
    return OutputFiles(tsv_dir/f'{stem}.tsv',excel_dir/f'{stem}.xlsx',json_dir/f'{stem}{MARKER_SUFFIX}')

def digest(path):
    with Path(path).open('rb') as f:
        h=hashlib.sha256()
        for block in iter(lambda:f.read(1024*1024),b''): h.update(block)
        return h.hexdigest()

def extract_valid(payload, expected, *, route, from_checkpoint=False):
    """Discard ambiguous duplicate IDs, never assign by array position."""
    rows=payload.get('rows') if isinstance(payload,dict) else None
    if not isinstance(rows,list): raise ValueError('Thiếu rows')
    counts=Counter(r['page'] for r in rows if isinstance(r,dict) and type(r.get('page')) is int)
    source_fields=FIELDS if route=='tu-phap' else FIELDS[:-1]
    valid={}
    for r in rows:
        if not isinstance(r,dict): continue
        p=r.get('page')
        if type(p) is not int or p not in expected or counts[p]!=1: continue
        if r.get('status') not in ('read','blank','unreadable'): continue
        if any(not isinstance(r.get(k),str) for k in FIELDS): continue
        notes=r.get('notes','' if from_checkpoint else None)
        if not isinstance(notes,str): continue
        if r['status']=='blank' and (notes.strip() or any(r[k].strip() for k in FIELDS)): continue
        if r['status']=='read' and not any(r[k].strip() for k in FIELDS): continue
        if r['status']=='unreadable' and not any(KEYWORD in norm(r[k]) for k in FIELDS): continue
        if not from_checkpoint:
            conditions=short_notes(notes)
            if not conditions:
                conditions=[f'{FIELD_NAMES[k]} không rõ' for k in source_fields if KEYWORD in norm(r[k])]
            notes=' / '.join(conditions)
        item={**{k:r[k] for k in ('page','status',*FIELDS)},'notes':notes}
        if r['status']!='blank':
            if r.get('review_level') in LEVELS:
                item['review_level']=r['review_level']
            if isinstance(r.get('document_type'),str):
                item['document_type']=r['document_type']
            detail=r.get('review_detail')
            if from_checkpoint and isinstance(detail,str) and detail.strip():
                item['review_detail']=detail
            image=r.get('image_sha256')
            if from_checkpoint and isinstance(image,str) and re.fullmatch(r'[0-9a-f]{64}',image):
                item['image_sha256']=image
        valid[p]=item
    return valid

def table(slots,n,route):
    out=[]
    for p in range(1,n+1):
        r=slots.get(p)
        if r is None:
            vals=[KEYWORD]*5+['', KEYWORD]
        else:
            vals=[' '.join(r[k].splitlines()).replace('\t',' ').strip()
                  for k in (*FIELDS[:5],'notes','codes')]
        if route!='tu-phap':
            vals[-1]=''
        out.append([str(p),*vals])
    return out

def verify_excel(path,rows,*,folio_ranges=True):
    from openpyxl import load_workbook
    if folio_ranges:
        rows=format_folio_rows(rows)
    wb=load_workbook(path,read_only=True,data_only=False)
    try:
        if len(wb.worksheets)!=1: raise ValueError('Excel phải có đúng một sheet')
        ws=wb.active
        if ws.max_row!=len(rows)+4: raise ValueError('Sai số dòng Excel')
        for p,(cells,expected) in enumerate(zip(ws.iter_rows(min_row=5,max_col=8),rows),1):
            actual=tuple(cell.value for cell in cells)
            if type(actual[0]) is not int or actual[0]!=p: raise ValueError(f'STT sai trang {p}')
            if tuple('' if x is None else str(x) for x in actual)!=tuple(expected): raise ValueError(f'Excel lệch dữ liệu trang {p}')
            if folio_ranges and KEYWORD in norm(expected[5]):
                color=cells[5].font.color
                if color is None or color.type!='rgb' or color.rgb!=FOLIO_UNKNOWN_COLOR:
                    raise ValueError(f'Sai màu chữ cột số tờ tại trang {p}')
    finally: wb.close()

def process(runner,pdf):
    from cli_engine import MAX_BATCH_PAGES, RunError, Paused, ROUTE_SCHEMA, obj_schema, selected_model
    r=runner; c=r.c; pdf=Path(pdf).resolve(); r.active_pdf=pdf
    provider=c['provider']; model=selected_model(c)
    r.read_rules()
    if not pdf.is_file(): raise RunError(f'Không tìm thấy file: {pdf}')
    live_hash=digest(pdf); n=pe.inspect_pdf(pdf)['pages']; r.file_progress=(0,n)
    flat_target=pe.output_path(pdf,Path(c['input_root']),Path(c['output_root']))
    files=output_files(flat_target.parent,flat_target.stem)
    legacy=output_files(flat_target.parent,flat_target.stem,flat=True)
    if not any(p.exists() for p in files):
        if legacy.marker.is_file():
            files=legacy
        elif any(p.exists() for p in legacy):
            raise RunError('Có đầu ra cấu trúc cũ thiếu xác minh; hãy lưu trữ trước khi xuất mới')
    target,excel,marker=files
    meta=json.loads(marker.read_text(encoding='utf-8')) if marker.exists() else None

    source=live_hash
    if meta is not None:
        if not isinstance(meta,dict): raise RunError('Marker PDF không hợp lệ')
        if meta.get('provider',provider)!=provider or meta.get('fallback_pages'):
            raise RunError('PDF đã có bộ kết quả từ provider khác hoặc nhiều provider; chọn thư mục output riêng')
        # Older markers can store a separate checksum for verifying the current PDF.
        source=meta.get('source_sha256','')
        if (meta.get('version')!=VERSION or meta.get('pages')!=n
                or not isinstance(source,str) or not re.fullmatch(r'[0-9a-f]{64}',source)
                or live_hash!=meta.get('source_pdf_sha256',source)):
            raise RunError('Marker cũ, không hợp lệ hoặc PDF đã thay đổi')
    cache=r.base/'page_locked_v33'/source
    cache.mkdir(parents=True,exist_ok=True)
    route=c['route']; routefile=cache/'route.json'
    if provider=='antigravity' and meta is None:
        model_key=hashlib.sha256(model.encode('utf-8')).hexdigest()
        routefile=cache/f'route-antigravity-{model_key}.json'
    if (target.exists() or excel.exists()) and not marker.exists() and not any(cache.glob('*/*.json')): raise RunError('Đầu ra cũ chưa có checkpoint Page Lock; chọn output mới')
    if route=='auto':
        if meta is not None and meta.get('route') in pe.ROUTES: route=meta['route']
        elif routefile.exists(): route=json.loads(routefile.read_text(encoding='utf-8'))['route']
        else:
            def check(v):
                if v.get('route') not in (*pe.ROUTES,'unknown'): raise ValueError('Route sai')
                return v['route']
            spec=','.join(map(str,sorted({1,max(1,n//2),n})))
            route=r.retry(pdf.name+' / phân loại',pe.render_pages(pdf,cache/'render',spec,150,'full',85),'Phân loại ảnh: tu-phap cho hộ tịch, van-ban-di cho văn bản hành chính, unknown nếu không đủ căn cứ.',ROUTE_SCHEMA,check)
            if route=='unknown': raise RunError('Chưa xác định loại; chọn route thủ công')
            pe.atomic_json(routefile,{'route':route})
    business=(Path(__file__).parent/'prompts'/pe.ROUTES[route]).read_text(encoding='utf-8-sig')
    settings=[VERSION,route,c['author'],business]
    if provider=='antigravity': settings.extend((provider,model))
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
        tsv=target.read_bytes() if target.is_file() else b''
        if tsv!=pe.rows_to_tsv_bytes(rows) or meta.get('tsv_sha256')!=hashlib.sha256(tsv).hexdigest():
            raise RunError('TSV đã thay đổi')
        verify_excel(excel,rows,folio_ranges=meta.get('excel_folio_ranges',False))
        if meta.get('xlsx_sha256')!=digest(excel): raise RunError('Excel đã chỉnh sửa; không SKIP tự động')
        r.record_review(pdf,flat_target.parent,assess_review(slots,route))
        r.current_rows=n; r.completed+=1; r.skipped+=1; r.emit('file',(str(pdf),'DONE',n,n,'SKIP | Page-lock')); return target
    # Allow recovery of interrupted publication only if existing files match exact slots.
    if (target.exists() or excel.exists()) and len(slots)!=n: raise RunError('Có đầu ra cũ không chứng minh được ánh xạ; chọn output mới')
    page_schema=obj_schema({
        'page':{'type':'integer'},
        'status':{'type':'string','enum':['read','blank','unreadable']},
        **{k:{'type':'string'} for k in (*FIELDS,'notes','document_type')},
        'review_level':{'type':'string','enum':list(LEVELS)},
    })
    schema=obj_schema({'rows':{'type':'array','items':page_schema}})
    # Keep existing checkpoint signatures. RUN_RULES supplies the shared notes prompt.
    extraction='\n'.join(line for line in business.splitlines() if not line.startswith('G '))
    def tagged_images(ids):
        images=pe.render_pages(pdf,cache/'render',','.join(map(str,ids)),c['dpi'],'full',c['quality'])
        if len(images)!=len(ids): raise RunError('Render thiếu ảnh')
        # Add physical page ID in an external white margin, without covering source content.
        from PIL import Image,ImageDraw,ImageFont
        tagged=[]; hashes={}
        suffix='jpg' if provider=='codex' else 'png'
        for p,img in zip(ids,images):
            if not img.name.startswith(f'page_{p:04d}_'): raise RunError('Ảnh sai ID')
            out=cache/f'PDF_PAGE_{p:06}_{c["dpi"]}_{c["quality"]}.{suffix}'
            with Image.open(img) as original:
                # Fingerprint the source image before adding the unique page ID.
                if min(low for low,_ in original.getextrema())<250:
                    hashes[p]=digest(img)
                if not out.exists():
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
        return tagged,hashes

    def batches(pages,step):
        agy=provider=='antigravity'
        budget=antigravity.INLINE_IMAGE_BUDGET if agy else CODEX_IMAGE_BUDGET
        for start in range(0,len(pages),step):
            if r.stop.is_set(): return
            ids=pages[start:start+step]
            try:
                tagged,hashes=tagged_images(ids)
            except (OSError,ValueError,RunError) as exc:
                r.log(f'{pdf.name} {ids}: lỗi tạo ảnh: {exc}')
                continue
            first=used=0
            for i,path in enumerate(tagged):
                size=antigravity.inline_image_size(path) if agy else path.stat().st_size
                if i>first and used+size>budget:
                    yield ids[first:i],tagged[first:i],hashes
                    first=i
                    used=0
                used+=size
            yield ids[first:],tagged[first:],hashes

    def request(ids,tagged,hashes,recovery=False):
        prompt=(f'{extraction}\nĐơn vị mặc định: {c["author"] or "không chỉ định"}.\n'
                f'ID bắt buộc: {ids}. page lấy từ nhãn PDF PAGE. '
                'number=B, date=C, summary=D, author=E, folio=F, notes=G, codes=H.')
        call=r.recover if recovery else r.retry
        found=call(f'{pdf.name} / page-lock {ids}',tagged,prompt,schema,
                   lambda v:extract_valid(v,set(ids),route=route))
        for p,item in found.items():
            if p in hashes and item['status']!='blank':
                item['image_sha256']=hashes[p]
        return found
    def commit(found):
        for p,item in found.items():
            if p in slots: continue
            pe.atomic_json(cache/f'{p:06}.json',item); slots[p]=item; r.pages+=1
        update()
    missing=[p for p in range(1,n+1) if p not in slots]; step=c['batch_pages']; pending=batches(missing,step)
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
                ids,images,_=next_batch
                if in_flight+len(ids)>page_limit: break
                if r.stop.is_set(): break
                in_flight+=len(ids)
                if provider=='codex':
                    mb=sum(path.stat().st_size for path in images)/1_000_000
                    r.log(f'{pdf.name} | gửi trang {ids} | {mb:.2f} MB | {in_flight}/{page_limit} trang đang xử lý')
                jobs[pool.submit(request,*next_batch)]=ids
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
    # Only missing/duplicate/invalid slots are repaired, bounded by existing recovery budgets.
    missing=[p for p in range(1,n+1) if p not in slots]
    repair_step=min(c['repair_max_pages'],step)
    for batch in batches(missing,repair_step):
        try: commit(request(*batch,recovery=True))
        except Paused: raise
        except Exception as exc: r.log(f'Phục hồi {batch[0]}: {exc}')
    if r.stop.is_set(): raise Paused('Đã dừng an toàn')
    missing=[p for p in range(1,n+1) if p not in slots]
    if digest(pdf)!=source: raise RunError('PDF nguồn đã thay đổi trong lúc chạy')
    rows=table(slots,n,route)
    review=assess_review(slots,route,missing)
    if missing:
        r.record_review(pdf,flat_target.parent,review)
        if c['partial_export']:
            batch=flat_target.parent.relative_to(Path(c['output_root']))
            partial=output_files(r.base/'partial_v33'/r.session/batch,flat_target.stem+'_CHUA_HOAN_THANH')
            pe.atomic_write(partial.tsv,pe.rows_to_tsv_bytes(rows))
            convert(partial.tsv,partial.excel,partial=True); verify_excel(partial.excel,rows)
            info=partial.marker.with_name(f'{partial.tsv.stem}.json')
            pe.atomic_json(info,{'status':'PARTIAL','pages':n,'missing':missing,'source_sha256':source})
        raise RunError(f'Thiếu trang {missing}; giữ vị trí trong bản PARTIAL, không DONE')
    payload=pe.rows_to_tsv_bytes(rows)
    if target.exists() and target.read_bytes()!=payload: raise RunError('TSV cũ khác dữ liệu; không ghi đè')
    if not target.exists(): pe.atomic_write(target,payload,overwrite=False)
    folio_ranges=True
    if excel.exists():
        # A previous run may have stopped after exporting a workbook without ranges.
        try:
            verify_excel(excel,rows)
        except ValueError:
            verify_excel(excel,rows,folio_ranges=False)
            folio_ranges=False
    else:
        convert(target,excel)
        verify_excel(excel,rows)
    review_pages=list(review.pages) if review else []
    meta={'version':VERSION,'source_sha256':source,'source_pdf':str(pdf),'signature':signature,'provider':provider,'model':model,'route':route,'author':c['author'],'pages':n,'tsv_sha256':digest(target),'xlsx_sha256':digest(excel),'excel_folio_ranges':folio_ranges,'review_pages':review_pages}
    pe.atomic_json(marker,meta)
    r.record_review(pdf,flat_target.parent,review)
    r.completed+=1; r.current_rows=n; r.emit('file',(str(pdf),'DONE',n,n,'Page-lock verified')); r.log(f'DONE {pdf.name} | {n} trang = {n} dòng | xác minh Excel OK | cần kiểm tra nội dung: {review_pages}'); return target


def checked_publication_marker(files):
    tsv,xlsx,marker=files
    meta=json.loads(marker.read_text(encoding='utf-8'))
    if (not isinstance(meta,dict) or meta.get('version')!=VERSION or meta.get('status')=='PARTIAL'
            or type(meta.get('pages')) is not int or meta['pages']<1 or not tsv.is_file() or not xlsx.is_file()
            or digest(tsv)!=meta.get('tsv_sha256') or digest(xlsx)!=meta.get('xlsx_sha256')):
        raise ValueError(f'Đầu ra chưa xác minh: {tsv.stem}')
    return meta


def verify_publication(files, *, source_folder=None):
    from tsv_to_excel import read_rows
    tsv,xlsx,_=files
    meta=checked_publication_marker(files)
    source=Path(meta['source_pdf'])
    if source_folder is not None and not source.is_file():
        windows_source=PureWindowsPath(meta['source_pdf'])
        basename=windows_source.name if windows_source.is_absolute() else source.name
        candidate=Path(source_folder)/basename
        if (candidate.stem.casefold()==tsv.stem.casefold() and candidate.suffix.lower()=='.pdf'
                and candidate.resolve().is_relative_to(Path(source_folder).resolve())):
            source=candidate
    if not source.is_file() or digest(source)!=meta.get('source_pdf_sha256',meta['source_sha256']):
        raise ValueError(f'PDF nguồn đã thay đổi hoặc không còn: {tsv.stem}')
    rows=read_rows(tsv)
    if len(rows)!=meta['pages']: raise ValueError(f'Sai số dòng: {tsv.stem}')
    verify_excel(xlsx,rows,folio_ranges=meta.get('excel_folio_ranges',False))
    return xlsx


def publications(folder):
    folder=Path(folder)
    result={}
    for marker_dir,flat in ((folder,True),(folder/'json',False)):
        for marker in marker_dir.glob(f'*{MARKER_SUFFIX}'):
            stem=marker.name.removesuffix(MARKER_SUFFIX)
            result[stem.casefold()]=output_files(folder,stem,flat=flat)
    return result.values()


def write_batch_stats(folder):
    from tsv_to_excel import sort_key
    folder=Path(folder)
    entries=[]
    for files in sorted(publications(folder),key=lambda files:(sort_key(files.tsv),files.tsv.name.casefold())):
        try:
            meta=checked_publication_marker(files)
        except (OSError,ValueError):
            continue
        entries.append((files.tsv.stem,meta['pages']))
    lines=[f'{stem}: {count}' for stem,count in entries]
    lines.append(f'{len(entries)} file, {sum(count for _,count in entries)} dòng')
    data=('\n'.join(lines)+'\n').encode('utf-8')
    path=folder/STATS_NAME
    if not path.is_file() or path.read_bytes()!=data:
        pe.atomic_write(path,data)
    return path


def merge_folder(folder, *, source_folder=None):
    from tsv_to_excel import combine, sort_key
    files=[verify_publication(record,source_folder=source_folder) for record in publications(folder)]
    return combine(Path(folder),sorted(files,key=sort_key)) if files else (0,0)

def merge_verified(root, *, input_root=None):
    root=Path(root); folders=set(); result={}
    for marker in root.rglob(f'*{MARKER_SUFFIX}'):
        stem=marker.name.removesuffix(MARKER_SUFFIX)
        if marker.parent!=root and marker.parent.name=='json' and not marker.with_name(f'{stem}.tsv').exists():
            folders.add(marker.parent.parent)
        else:
            folders.add(marker.parent)
    for folder in sorted(folders):
        source_folder=Path(input_root)/folder.relative_to(root) if input_root is not None else None
        result[str(folder)]=merge_folder(folder,source_folder=source_folder)
    return result
