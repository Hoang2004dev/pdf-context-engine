"""Page Lock runner for Antigravity CLI and Codex CLI."""
from __future__ import annotations
import argparse, concurrent.futures as cf, datetime as dt, hashlib, json, os, queue, re, shutil, signal, subprocess, sys, tempfile, threading, time
from contextlib import contextmanager
from pathlib import Path, PureWindowsPath
from scripts import antigravity, pdf_engine as pe
from tsv_to_excel import export_completed
from page_locked import merge_verified as excel_run, write_batch_stats
from review_report import REPORT_NAME, upsert_review
if __name__ == '__main__': sys.modules['cli_engine'] = sys.modules[__name__]
ROOT = Path(__file__).resolve().parent
STATE = ROOT / 'state'
PROVIDERS = ('antigravity', 'codex')
MAX_PDFS_PER_RUN = 20
MAX_BATCH_PAGES = 20
DEFAULT = dict(provider='antigravity', agy_cli='agy', agy_model='', cli='codex', model='', effort='low', workers=1, batch_pages=20, dpi=180, quality=88,
               overlap=2, max_overlap=12, ephemeral=True, recovery_depth=1, recovery_min_pages=4,
               recovery_calls=4, recovery_tokens=150000, repair_max_pages=12, partial_export=True, retry_review=False,
               timeout=600, retries=1, quota_retries=12, quota_wait=300, route='auto', author='',
               input_root=str(ROOT/'input'), output_root=str(ROOT/'output'), merge=True)
TOKEN_KEYS = ('input_tokens','cached_input_tokens','uncached_input_tokens','output_tokens','reasoning_output_tokens','total_tokens')
def obj_schema(props):
    return {'type':'object','properties':props,'required':list(props),'additionalProperties':False}
ROUTE_SCHEMA = obj_schema({'route':{'type':'string','enum':['tu-phap','van-ban-di','unknown']}})
FIELDS = ('number','date','summary','author','folio','codes')
ROW_SCHEMA = obj_schema({'needs_before':{'type':'boolean'},'needs_after':{'type':'boolean'},'rows':{'type':'array','items':obj_schema({'start_page':{'type':'integer'},'end_page':{'type':'integer'},**{k:{'type':'string'} for k in FIELDS}})}})
class RunError(Exception): pass
class Paused(RunError): pass
class InlineImageLimit(RunError): pass
class RecoveryLimit(RunError): pass
class BoundaryUnresolved(RunError): pass
class InvalidPayload(RunError): pass
class EmptyResult(RunError): pass

def load_json(path, default):
    return json.loads(path.read_text(encoding='utf-8-sig')) if path.exists() else default

def config_values(saved):
    if not isinstance(saved,dict): raise ValueError('Cấu hình phải là JSON object')
    c={key:saved.get(key,value) for key,value in DEFAULT.items()}
    if c['provider']=='gemini':
        c['provider']='antigravity'
    return c

def config_load(): return config_values(load_json(STATE/'config.json', {}))

def validate(c):
    c=config_values(c)
    if c['provider'] not in PROVIDERS: raise ValueError('Model provider phải là antigravity hoặc codex')
    for key in ('agy_cli','agy_model','cli','model'):
        if not isinstance(c[key],str): raise ValueError(f'{key} phải là chuỗi')
        c[key]=c[key].strip()
    if not c['agy_cli']: c['agy_cli']=DEFAULT['agy_cli']
    if not c['cli']: c['cli']=DEFAULT['cli']
    for k, lo, hi in [('workers',1,16),('batch_pages',1,MAX_BATCH_PAGES),('overlap',1,8),('max_overlap',1,30),('dpi',80,400),('quality',65,100),('timeout',15,7200),('retries',0,10),('quota_retries',0,288),('quota_wait',5,3600),('recovery_depth',0,4),('recovery_min_pages',1,50),('recovery_calls',0,30),('recovery_tokens',0,2000000),('repair_max_pages',1,40)]:
        c[k] = int(c[k])
        if not lo <= c[k] <= hi: raise ValueError(f'{k}: {lo}–{hi}')
    if c['max_overlap'] < c['overlap']: raise ValueError('max_overlap phải ≥ overlap')
    if c['route'] not in ('auto',*pe.ROUTES): raise ValueError('Loại hồ sơ không hợp lệ')
    if c['effort'] not in ('','none','minimal','low','medium','high','xhigh','max'): raise ValueError('Effort không hợp lệ')
    roots=(Path(c['input_root']).expanduser(),Path(c['output_root']).expanduser())
    if os.name!='nt' and any(not root.is_absolute() and PureWindowsPath(root).is_absolute() for root in roots):
        raise ValueError('Cấu hình còn đường dẫn Windows. Đặt lại input_root và output_root cho Linux.')
    a,b = (root.resolve() for root in roots)
    if a==b or a.is_relative_to(b) or b.is_relative_to(a): raise ValueError('Input/output phải là hai thư mục độc lập')
    c.update(input_root=str(a),output_root=str(b))
    return c

def configure_utf8():
    # Windows redirection/PowerShell may use a legacy codepage even when Python supports Unicode.
    os.environ['PYTHONUTF8']='1'
    os.environ['PYTHONIOENCODING']='utf-8:backslashreplace'
    for stream in (sys.stdout,sys.stderr):
        if hasattr(stream,'reconfigure'):
            stream.reconfigure(encoding='utf-8',errors='backslashreplace',line_buffering=True)

@contextmanager
def run_lock(base):
    """OS-managed exclusive lock; released when the process exits, no stale PID deletion."""
    base=Path(base); base.mkdir(parents=True,exist_ok=True)
    with (base/'runner.lock').open('a+b') as f:
        if f.seek(0,os.SEEK_END)==0: f.write(b'0'); f.flush()
        f.seek(0)
        try:
            if os.name=='nt':
                import msvcrt
                msvcrt.locking(f.fileno(),msvcrt.LK_NBLCK,1)
            else:
                import fcntl
                fcntl.flock(f.fileno(),fcntl.LOCK_EX|fcntl.LOCK_NB)
        except OSError as exc:
            raise RunError('Đã có tiến trình xử lý trong project này. Chờ tiến trình cũ kết thúc; không chạy lại.') from exc
        try: yield
        finally:
            f.seek(0)
            if os.name=='nt': msvcrt.locking(f.fileno(),msvcrt.LK_UNLCK,1)
            else: fcntl.flock(f.fileno(),fcntl.LOCK_UN)

def planned_intervals(n,step):
    """Avoid a tiny final batch; legacy plans are never re-partitioned."""
    spans=[(a,min(n,a+step-1)) for a in range(1,n+1,step)]
    if len(spans)>1 and spans[-1][1]-spans[-1][0]+1 <= min(3,step//4) and n-spans[-2][0]+1<=50:
        spans[-2:]=[(spans[-2][0],n)]
    return spans


def natural_key(path):
    return tuple((1,int(x)) if x.isdigit() else (0,x.casefold()) for x in re.split(r'(\d+)',str(path)))

def scan_paths(c,requested=(),log=lambda s:None):
    root=Path(c['input_root']).resolve(); found=[]
    for item in requested or [root]:
        p=Path(item).expanduser().resolve()
        if not p.is_relative_to(root): raise RunError(f'Đường dẫn phải nằm trong input: {p}')
        if p.is_dir(): found.extend(x.resolve() for x in p.rglob('*') if x.is_file() and x.suffix.lower()=='.pdf' and x.resolve().is_relative_to(root))
        elif p.suffix.lower()=='.pdf':
            if not p.exists() and p.parent.is_dir() and not re.search(r'_\d+$',p.stem):
                # Exact numbered parts in the same directory only; never infer arbitrary names.
                pattern=re.compile(re.escape(p.stem)+r'_\d+\.pdf$',re.I)
                parts=sorted((x.resolve() for x in p.parent.iterdir() if x.is_file() and pattern.fullmatch(x.name) and x.resolve().is_relative_to(root)),key=natural_key)
                if parts:
                    log(f'{p.name}: không có bản gốc; tìm thấy {len(parts)} phần tách, xử lý từng phần theo thứ tự')
                    found.extend(parts); continue
            found.append(p)  # real missing files get their own error log
        else: raise RunError(f'Không tìm thấy thư mục/PDF: {p}')
    return sorted(dict.fromkeys(found),key=natural_key)


def executable(c):
    agy=c['provider']=='antigravity'
    command=c['agy_cli'] if agy else c['cli']
    exe = shutil.which(command) or (str(Path(command).expanduser().resolve()) if Path(command).expanduser().is_file() else None)
    if not exe:
        raise RunError(f'Không tìm thấy {command}. Cài Antigravity CLI (agy) và đăng nhập Google.' if agy else 'Không tìm thấy codex. Cài CLI và đăng nhập trước.')
    exe=Path(exe)
    if exe.suffix.lower() in ('.cmd','.bat','.ps1'):
        if agy: raise RunError('Chọn tệp thực thi agy.exe trong cấu hình Antigravity.')
        # Standard npm global shim: call its JS entry directly, avoiding cmd shell quoting.
        js=exe.parent/'node_modules'/'@openai'/'codex'/'bin'/'codex.js'
        node=shutil.which('node') or (str(exe.parent/'node.exe') if (exe.parent/'node.exe').is_file() else None)
        if node and js.is_file(): return [node,str(js)]
        raise RunError('Không tìm thấy npm entry. Chọn codex.exe hoặc cài Codex bằng npm chuẩn.')
    return [str(exe)]

def selected_model(c):
    return c['agy_model'] if c['provider']=='antigravity' else c['model']

def codex_state_path():
    return ROOT/'.codex_runtime'

def provider_environment(c):
    if c['provider']!='codex':
        return None
    runtime=codex_state_path()
    if runtime.is_symlink():
        raise RunError(f'Thư mục trạng thái Codex phải nằm trong dự án: {runtime}')
    try:
        runtime.mkdir(mode=0o700,exist_ok=True)
    except OSError as exc:
        raise RunError(f'{codex_state_error()} {exc}') from exc
    return {**os.environ,'CODEX_HOME':str(runtime)}

def codex_state_error():
    return f'Codex không thể ghi vào thư mục trạng thái {codex_state_path()}. Kiểm tra quyền ghi trong môi trường chạy.'

def provider_startup_error(c, detail):
    """Explain host restrictions that an extraction retry cannot resolve."""
    if c['provider']=='antigravity':
        if re.search(r'listen tcp (?:127\.0\.0\.1|\[::1\]|localhost):\d+[^\n]*(?:operation not permitted|permission denied)',detail,re.I):
            return 'Antigravity không khởi động được vì môi trường chặn socket TCP localhost. Cần môi trường cho phép provider mở cổng nội bộ.'
    else:
        detail=detail.lower()
        if ('read-only file system' in detail or 'os error 30' in detail) and (
            'failed to initialize in-process app-server client' in detail or 'failed to initialize state runtime' in detail
        ):
            return codex_state_error()
    return None

def control(c,*args):
    if c['provider']=='antigravity' and args==('login','status'):
        args=('models',)
    # Keep the project outside the CLI workspace even for informational commands.
    with tempfile.TemporaryDirectory(prefix='pdf_cli_') as work:
        try:
            p=subprocess.run([*executable(c),*args],cwd=work,env=provider_environment(c),capture_output=True,text=True,encoding='utf-8',errors='replace',timeout=60,stdin=subprocess.DEVNULL,creationflags=getattr(subprocess,'CREATE_NO_WINDOW',0))
        except subprocess.TimeoutExpired as exc:
            raise RunError('Quá thời gian kiểm tra CLI (60 giây).') from exc
    if p.returncode:
        detail=provider_startup_error(c,p.stderr+'\n'+p.stdout)
        raise RunError(detail or (p.stderr or p.stdout)[-3000:] or f'CLI kết thúc với mã {p.returncode}.')
    return (p.stdout or p.stderr).strip()

def check_connection(c):
    if c['provider']=='codex':
        path=codex_state_path()
        if path.is_dir() and not os.access(path,os.W_OK):
            raise RunError(codex_state_error())
    return control(c,'login','status')

def codex_login(c, *, device_auth=False):
    args=[*executable(c),'login']
    if device_auth: args.append('--device-auth')
    with tempfile.TemporaryDirectory(prefix='pdf_cli_login_') as work:
        return subprocess.run(args,cwd=work,env=provider_environment(c)).returncode

def models_catalog(c=None):
    if c is not None and c['provider']=='antigravity':
        return control(c,'models')
    # Read only model catalog, never auth.json. Cache may be stale or absent.
    path=codex_state_path()/'models_cache.json'
    try:
        data=load_json(path,{})
        models=data.get('models',[]) if isinstance(data,dict) else []
        ids=[m.get('slug') for m in models if isinstance(m,dict) and m.get('visibility','list')=='list' and isinstance(m.get('slug'),str)]
        return 'Catalog cache (không xác nhận quyền model):\n'+'\n'.join(dict.fromkeys(ids)) if ids else 'Không có catalog cache. Mở codex, dùng /model rồi nhập ID thủ công.'
    except Exception as exc: return f'Không đọc được catalog cache: {exc}. Nhập ID từ /model.'

def model_candidates(raw):
    ids=(line.partition('\t')[0].strip() for line in raw.splitlines())
    return list(dict.fromkeys(model for model in ids
                              if re.fullmatch(r'[a-zA-Z0-9][a-zA-Z0-9._:-]*-[a-zA-Z0-9._:-]+',model)))

def usage_of(x):
    if not isinstance(x,dict): return {}
    u={k:v for k in TOKEN_KEYS if isinstance((v:=x.get(k)),int) and not isinstance(v,bool) and v>=0}
    if 'input_tokens' in u and 'output_tokens' in u: u['total_tokens']=u['input_tokens']+u['output_tokens']
    if 'input_tokens' in u and 'cached_input_tokens' in u and u['cached_input_tokens']<=u['input_tokens']: u['uncached_input_tokens']=u['input_tokens']-u['cached_input_tokens']
    return u

def classify_error(s):
    s=s.lower()
    if re.search(r'\b429\b|resource.exhausted|quota|rate.limit|too many requests',s): return 'quota'
    if re.search(r'model_not_found|unsupported model|not supported.*model|model.*not supported|unexpected argument|invalid value|invalid model|unknown model|not recognized as a known model|invalid.*effort|unauthenticated|not logged in|sign.in|authentication|permission.*denied|capability|không hỗ trợ ảnh qua acp|\b401\b|\b403\b',s): return 'config'
    return 'error'

class Stream:
    def __init__(self): self.result=None; self.model=''; self.thread_id=''; self.u={}; self.finished=False; self.errors=[]
    def feed(self,line):
        try: obj=json.loads(line)
        except ValueError: return None
        if not isinstance(obj,dict): return None
        event=obj.get('type')
        if event=='thread.started': self.thread_id=obj.get('thread_id','')
        elif event=='turn.completed': self.u=usage_of(obj.get('usage')); self.finished=True
        elif event in ('turn.failed','error'):
            self.errors.append(str(obj.get('error') or obj.get('message') or event))
        elif event in ('item.started','item.updated','item.completed'):
            item=obj.get('item',{})
            kind=item.get('type')
            if kind=='agent_message' and event=='item.completed':
                self.result=item.get('text')
            elif kind not in ('agent_message','reasoning','error'):
                raise InvalidPayload(f'Codex phát sự kiện ngoài luồng đọc ảnh ({kind}); bỏ kết quả batch.')
        return event
    def usage(self): return self.u.copy()
    def payload(self,final=None):
        if not self.finished: raise RunError('CLI chưa báo turn.completed: '+ ' '.join(self.errors))
        raw=final if final is not None else self.result
        if not isinstance(raw,str): raise RunError('Không có final JSON')
        v=json.loads(raw)
        if not isinstance(v,dict): raise RunError('JSON phải là object')
        return v

def checked_rows(payload,a,b,lo,hi):
    if not isinstance(payload,dict) or type(payload.get('needs_before')) is not bool or type(payload.get('needs_after')) is not bool: raise RunError('Thiếu cờ ranh giới')
    rows=payload.get('rows')
    if not isinstance(rows,list): raise RunError('Thiếu rows')
    prev=0
    for r in rows:
        if not isinstance(r,dict): raise RunError('Dòng không hợp lệ')
        p,e=r.get('start_page'),r.get('end_page')
        if type(p)!=int or type(e)!=int or not a<=p<=b or not p<=e<=hi or p<prev: raise RunError('Khoảng trang sai hoặc chồng lấn trong batch')
        prev=e
        for k in FIELDS:
            if not isinstance(r.get(k),str): raise RunError(f'Thiếu trường {k}')
        if not r['summary'].strip(): raise RunError('Trích yếu rỗng')
    return payload

def checked_ordered(payload,a,b,lo,hi):
    """Sort only by observed physical page if the sorted ranges already validate."""
    try: return checked_rows(payload,a,b,lo,hi)
    except RunError:
        if not isinstance(payload,dict) or not isinstance(payload.get('rows'),list): raise
        rows=payload['rows']
        if any(not isinstance(r,dict) or type(r.get('start_page')) is not int for r in rows): raise
        ordered={**payload,'rows':sorted(rows,key=lambda r:r['start_page'])}
        return checked_rows(ordered,a,b,lo,hi)

def rows_from(payload,a,b,route):
    out=[]
    for r in payload['rows']:
        vals=[re.sub(r'[\t\r\n]+',' ',r[k]).strip() for k in FIELDS]
        out.append(['',*vals[:5],'',vals[5] if route=='tu-phap' else ''])
    return out

class Runner:
    def __init__(self,c,emit=lambda *a:None,stop=None,base=STATE):
        self.c=validate(c); self.emit=emit; self.stop=stop or threading.Event(); self.base=Path(base); self.lock=threading.Lock(); self.started=time.monotonic(); self.session=dt.datetime.now().strftime('%Y%m%d_%H%M%S_%f'); self.stats={}; self.images=0; self.context_images=0; self.pages=0; self.calls=0; self.missing=0; self.completed=0; self.failures=0; self.paused=False; self.skipped=0; self.log_lock=threading.Lock(); self.runtime_rules=None; self.business_cache={}; self.file_progress=(0,0); self.current_rows=0; self.file_tokens={}; self.repair_calls=0; self.repair_tokens=0; self.repair_missing=0; self.recovery_local=threading.local()
        self.review_changes={'added':[], 'updated':[], 'resolved':[]}
        self.review_failures=0
    def log(self,s):
        s=str(s)
        with self.log_lock:
            self.base.mkdir(parents=True,exist_ok=True)
            with (self.base/'run_log.txt').open('a',encoding='utf-8') as f:
                f.write(f'{dt.datetime.now():%Y-%m-%d %H:%M:%S} [{self.session}] {s}\n'); f.flush()
            self.emit('log',s)
    def read_rules(self):
        if self.runtime_rules is None:
            # Operational instructions are read once per local run, not by a second AI agent.
            (ROOT/'AGENTS.md').read_text(encoding='utf-8-sig')  # project policy; development instructions are not extraction prompts
            self.runtime_rules=(ROOT/'RUN_RULES.md').read_text(encoding='utf-8-sig').strip()
            self.log('Đã đọc AGENTS.md và RUN_RULES.md (UTF-8).')
        return self.runtime_rules
    def file_record(self,path,status,detail,before,started):
        after=self.snapshot(); u=dict(self.file_tokens)
        calls=after['calls']-before['calls']; missing=after['missing']-before['missing']
        done,total=self.file_progress; seconds=round(time.monotonic()-started,2)
        record=dict(time=dt.datetime.now().isoformat(timespec='seconds'),session=self.session,pdf=str(path),status=status,detail=str(detail)[:1000],pages_done=done,pages_total=total,new_pages=after['pages']-before['pages'],recovery_calls=self.repair_calls,recovery_tokens=self.repair_tokens,recovery_missing_usage=self.repair_missing,rows=self.current_rows if status in ('DONE','SKIP') else None,seconds=seconds,calls=calls,missing_usage=missing,tokens=u if calls and missing<calls else {})
        with self.log_lock:
            with (self.base/'files.jsonl').open('a',encoding='utf-8') as f: f.write(json.dumps(record,ensure_ascii=False)+'\n')
            if status in ('ERROR','PAUSED'):
                with (self.base/'errors.txt').open('a',encoding='utf-8') as f: f.write(f'{record["time"]} | {status} | {path} | {done}/{total} | {detail}\n')
        self.update_review_queue(record)
        tok=record['tokens']; total_tok=tok.get('total_tokens','N/A' if calls else '0 (không gọi AI)')
        avg=f'{seconds/record["new_pages"]:.2f}s/trang mới' if record['new_pages'] else 'N/A s/trang mới'
        self.log(f'{status} {Path(path).name} | {done}/{total} trang | {seconds:.2f}s | {avg} | token/trang mới={round(tok["total_tokens"]/record["new_pages"]) if record["new_pages"] and "total_tokens" in tok else 'N/A'} | CLI={calls} | input={tok.get("input_tokens","N/A")} cached={tok.get("cached_input_tokens","N/A")} output={tok.get("output_tokens","N/A")} total={total_tok} | phục hồi={self.repair_calls} lượt / {self.repair_tokens} token đã báo | thiếu usage={missing}')
    def update_review_queue(self,record):
        path=self.base/'review_queue.json'
        try:
            pending=load_json(path,{})
            if not isinstance(pending,dict): raise ValueError('review_queue.json không hợp lệ')
            key=record['pdf']
            if record['status'] in ('DONE','SKIP'): pending.pop(key,None)
            elif record['status'] in ('ERROR','PAUSED'):
                pending[key]={k:record[k] for k in ('time','pdf','status','detail','pages_done','pages_total','calls','tokens')}
            pe.atomic_json(path,pending)
            lines=['DANH SÁCH CẦN KIỂM TRA (V3.3; cập nhật từng PDF, không phải lịch sử lỗi)','']
            for item in sorted(pending.values(),key=lambda r:natural_key(r['pdf'])):
                lines.extend([f'{item["status"]} | {item["pages_done"]}/{item["pages_total"]} | {item["pdf"]}',f'  {item["detail"]}', ''])
            pe.atomic_write(self.base/'review_queue.txt',('\n'.join(lines)+'\n').encode('utf-8'))
        except (OSError,ValueError,KeyError,TypeError) as exc:
            self.log(f'Không cập nhật được review_queue: {exc}; xem errors.txt')
    def checkpoint(self,pdf):
        folder,meta=pe.manifest_for(pdf,self.base/'codex_cache')
        plan=folder/'context_plan.json'; signature=hashlib.sha256(b'codex-context-v1'+b''.join((ROOT/'prompts'/p).read_bytes() for p in pe.ROUTES.values())).hexdigest()
        existing=load_json(plan,None)
        if existing is None:
            existing={'batch_pages':self.c['batch_pages'],'pages':meta['pages'],'prompt_hash':signature,'author':self.c['author'],'intervals':planned_intervals(meta['pages'],self.c['batch_pages'])}; pe.atomic_json(plan,existing)
        if existing.get('author')!=self.c['author']: raise RunError('Cơ quan mặc định khác checkpoint; dùng cache/output mới')
        if existing['prompt_hash']!=signature: raise RunError('Prompt đã thay đổi; cần cache mới để xử lý lại')
        return folder,meta,existing
    def metric(self,tag,stream,seconds,status,error='',images=0,context_images=0):
        c=self.c
        u=stream.usage(); record={'time':dt.datetime.now().isoformat(timespec='seconds'),'session':self.session,'task':tag,'provider':c['provider'],'model':stream.model or selected_model(c) or '(mặc định)','effort':c['effort'] if c['provider']=='codex' else '', 'thread_id':stream.thread_id,'images':images,'context_images':context_images,'seconds':round(seconds,3),'status':status,'error':error[:500],**u}
        with self.lock:
            self.base.mkdir(parents=True,exist_ok=True)
            with (self.base/'usage.jsonl').open('a',encoding='utf-8') as f: f.write(json.dumps(record,ensure_ascii=False)+'\n')
            if getattr(self.recovery_local,'active',False):
                self.repair_tokens+=u.get('total_tokens',0); self.repair_missing+=('total_tokens' not in u and classify_error(error)!='quota')
            self.calls+=1; self.images+=images; self.context_images+=context_images; self.missing+=not bool(u)
            for k,v in u.items():
                self.stats[k]=self.stats.get(k,0)+v
                self.file_tokens[k]=self.file_tokens.get(k,0)+v
            self.emit('stats',self.snapshot())
        self.log(f'{tag} [{c["provider"]}]: {status} | {seconds:.1f}s | input={u.get("input_tokens","N/A")} cached={u.get("cached_input_tokens","N/A")} output={u.get("output_tokens","N/A")} | tokens {u.get("total_tokens","N/A")}'+(f' | {error[:300]}' if error else ''))
    def snapshot(self):
        return dict(tokens=dict(self.stats),images=self.images,context_images=self.context_images,pages=self.pages,calls=self.calls,missing=self.missing,completed=self.completed,skipped=self.skipped,failures=self.failures,review_failures=self.review_failures,paused=self.paused,elapsed=time.monotonic()-self.started)
    def record_review(self,pdf,folder,review):
        try:
            action=upsert_review(folder,pdf.name,review)
        except (OSError,ValueError) as exc:
            self.review_failures+=1
            self.log(f'Lỗi ghi báo cáo rà soát {pdf.name} tại {folder/REPORT_NAME}: {exc}')
            return
        if action:
            self.review_changes[action].append(str(pdf.relative_to(self.c['input_root'])))
    def vision_prompt(self,prompt):
        return self.read_rules()+'\n'+prompt

    def invoke(self,tag,images,prompt,schema,validator,context_images=0):
        # Isolated temporary directory: no source PDFs or project AGENTS.md in CLI cwd.
        c=self.c
        agy=c['provider']=='antigravity'
        if agy and sum(map(antigravity.inline_image_size,images))>antigravity.INLINE_IMAGE_BUDGET:
            raise InlineImageLimit('Ảnh vượt ngân sách gửi Antigravity sau khi mã hóa base64')
        stream=Stream(); start=time.monotonic(); status='ERROR'; error=''; proc=None; temp=None; readers=[]
        outgoing=queue.Queue()
        try:
            temp=tempfile.TemporaryDirectory(prefix='pdf_vision_')
            wd=Path(temp.name)
            task=self.vision_prompt(prompt)
            backend=executable(c)
            model=selected_model(c)
            if agy:
                stream=antigravity.Stream(outgoing.put,wd,model,task,schema,images)
                args=antigravity.command(backend,wd)
            else:
                names=[]
                for p in images:
                    name=p.name; shutil.copy2(p,wd/name); names.append(name)
                (wd/'schema.json').write_text(json.dumps(schema),encoding='utf-8')
                task+='\nẢnh theo thứ tự: '+', '.join(names)
                args=[
                    *backend, '--ask-for-approval', 'never', 'exec', '--json',
                    '--skip-git-repo-check', '--sandbox', 'read-only', '--ignore-user-config',
                    '--disable', 'shell_tool', '--disable', 'multi_agent', '--disable', 'multi_agent_v2',
                    '-c', 'web_search="disabled"', '-c', 'project_doc_max_bytes=0',
                    '--output-schema', 'schema.json', '--output-last-message', 'answer.json', '--color', 'never',
                ]
                if c['ephemeral']: args+=['--ephemeral']
                if model: args+=['--model',model]
                if c['effort']: args+=['-c','model_reasoning_effort='+json.dumps(c['effort'])]
                for name in names: args+=['--image',name]
                args+=['-']
            proc=subprocess.Popen(args,cwd=wd,env=provider_environment(c),stdin=subprocess.PIPE,stdout=subprocess.PIPE,stderr=subprocess.PIPE,text=True,encoding='utf-8',errors='replace',bufsize=1,creationflags=getattr(subprocess,'CREATE_NO_WINDOW',0),start_new_session=os.name!='nt')
            q=queue.Queue(); errors=[]
            def pump(pipe,kind):
                try:
                    for line in pipe: q.put((kind,line.rstrip('\r\n')))
                finally: q.put((kind,None))
            def write_requests():
                # The watchdog can still terminate the process if a large image blocks the pipe.
                try:
                    with proc.stdin as pipe:
                        while (packet:=outgoing.get()) is not None:
                            pipe.write(packet)
                            pipe.flush()
                except OSError as exc:
                    q.put(('err',str(exc)))
            for pipe,kind in [(proc.stdout,'out'),(proc.stderr,'err')]:
                th=threading.Thread(target=pump,args=(pipe,kind),daemon=True); th.start(); readers.append(th)
            writer=threading.Thread(target=write_requests,daemon=True); writer.start(); readers.append(writer)
            if agy:
                stream.start()
            else:
                outgoing.put(task); outgoing.put(None)
            ended=set(); last=0; heartbeat=start
            while len(ended)<2:
                if time.monotonic()-start>c['timeout']+15: raise RunError('Timeout CLI')
                if time.monotonic()-heartbeat>=30:
                    heartbeat=time.monotonic(); self.log(f'{tag}: đang chạy {heartbeat-start:.0f}s, chờ CLI kết thúc (không khởi động lại)')
                try: kind,line=q.get(timeout=.25)
                except queue.Empty: continue
                if line is None: ended.add(kind); continue
                if kind=='err':
                    errors.append(line); errors=errors[-30:]
                else:
                    event=stream.feed(line)
                    if agy and event=='turn.completed':
                        outgoing.put(None)
                    if event=='turn.completed' and time.monotonic()-last>1:
                        self.emit('live',(tag,stream.usage())); last=time.monotonic()
            rc=proc.wait(timeout=5)
            if rc:
                stream_error=' '.join(stream.errors)
                stderr='\n'.join(errors)
                if detail:=provider_startup_error(c,stream_error+'\n'+stderr):
                    raise Paused(detail)
                raise RunError(stream_error or stderr or f'Exit {rc}')
            if any(re.search(r'(permission|approval).*(denied|requires|cannot)|soft.denied',x,re.I) for x in errors): raise RunError('Permission denied: '+ ' '.join(errors)[-500:])
            final=(wd/'answer.json').read_text(encoding='utf-8') if not agy and (wd/'answer.json').exists() else None
            try: value=validator(stream.payload(final))
            except (RunError,ValueError,TypeError,KeyError) as exc:
                if classify_error(str(exc)) in ('quota','config'): raise RunError(str(exc)) from exc
                raise InvalidPayload(str(exc)) from exc
            status='JSON OK'; return value
        except antigravity.ToolUseError as exc:
            error=str(exc); raise InvalidPayload(error) from exc
        except Paused as exc:
            status='PAUSED'; error=str(exc); raise
        except RunError as exc:
            error=str(exc); raise
        except Exception as exc:
            error=str(exc)
            if isinstance(exc,antigravity.ProtocolError) and (detail:=provider_startup_error(c,error)):
                status='PAUSED'; error=detail
                raise Paused(detail) from exc
            raise RunError(error) from exc
        finally:
            outgoing.put(None)
            if proc and proc.poll() is None:
                # Kill only this invocation's process tree.
                try:
                    if os.name=='nt':
                        subprocess.run(['taskkill','/PID',str(proc.pid),'/T','/F'],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,timeout=10,creationflags=getattr(subprocess,'CREATE_NO_WINDOW',0))
                    else: os.killpg(proc.pid,signal.SIGKILL)
                except (OSError,subprocess.SubprocessError): pass
                if proc.poll() is None: proc.kill()
                proc.wait()
            for th in readers: th.join(timeout=1)
            if proc:
                for pipe in (proc.stdout,proc.stderr):
                    if pipe: pipe.close()
            if temp:
                try: temp.cleanup()
                except OSError as exc: self.log(f'Không dọn được thư mục tạm: {exc}')
            self.metric(tag,stream,time.monotonic()-start,status,error,len(images),context_images)
    def reserve_recovery(self):
        with self.lock:
            if self.repair_calls>=self.c['recovery_calls'] or self.repair_tokens>=self.c['recovery_tokens']:
                raise RecoveryLimit('Đạt giới hạn phục hồi PDF; giữ checkpoint, không gọi thêm AI phục hồi.')
            self.repair_calls+=1
    def recover(self,*args):
        return self.guarded_request(*args,recovery=True)
    def guarded_request(self,*args,recovery=False):
        # Stop repeating a demonstrably unsuccessful identical semantic request across restarts.
        tag,images,prompt,schema=args[:4]
        identity=[str(getattr(self,'active_pdf','')),tag,prompt,schema,
                  [(str(p),p.stat().st_size,p.stat().st_mtime_ns) for p in images],
                  {k:self.c[k] for k in ('cli','model','effort','dpi','quality','overlap','max_overlap','repair_max_pages')}]
        if self.c['provider']=='antigravity':
            identity.extend(('antigravity',self.c['agy_cli'],self.c['agy_model']))
        key=hashlib.sha256(json.dumps(identity,ensure_ascii=False,sort_keys=True).encode('utf-8')).hexdigest()
        marker=self.base/'repair_failures_v32'/f'{key}.json'
        history=load_json(marker,{})
        if history.get('failures',0)>=2 and not self.c['retry_review']:
            raise RecoveryLimit('Hai lần yêu cầu giống nhau đã thất bại; cần kiểm tra hoặc dùng --retry-review cho đúng PDF.')
        if recovery: self.reserve_recovery()
        previous=getattr(self.recovery_local,'active',False)
        self.recovery_local.active=recovery or previous
        try:
            result=self.retry(*args)
            marker.unlink(missing_ok=True)
            return result
        except (InvalidPayload,BoundaryUnresolved) as exc:
            pe.atomic_json(marker,{'task':tag,'failures':history.get('failures',0)+1,'reason':str(exc)[:500]})
            raise
        finally: self.recovery_local.active=previous
    def retry(self,*args):
        retries=quota=0; original=getattr(self.recovery_local,'active',False)
        try:
            while True:
                if self.stop.is_set(): raise Paused('Đã dừng an toàn')
                try: return self.invoke(*args)
                except RunError as exc:
                    if isinstance(exc,(InvalidPayload,Paused,InlineImageLimit)): raise
                    kind=classify_error(str(exc))
                    if kind=='config': raise Paused(str(exc)) from exc
                    if kind=='quota':
                        if quota>=self.c['quota_retries']: raise Paused('Hết lượt thử quota: '+str(exc)) from exc
                        quota+=1; self.log(f'Quota: chờ {self.c["quota_wait"]}s ({quota}/{self.c["quota_retries"]})')
                        if self.stop.wait(self.c['quota_wait']): raise Paused('Đã dừng khi chờ quota')
                        # A quota refusal without usage is not a successful recovery call.
                        # Existing quota policy stays bounded and distinct from ordinary retries.
                        if getattr(self.recovery_local,'active',False): self.reserve_recovery()
                    else:
                        if retries>=self.c['retries']: raise
                        retries+=1; self.reserve_recovery(); self.recovery_local.active=True
                        if self.stop.wait(min(2**retries,10)): raise Paused('Đã dừng an toàn')
        finally: self.recovery_local.active=original
    def process(self,pdf):
        from page_locked import process
        return process(self,pdf)
    def _process(self,pdf,allow_early_probe=True):
        self.read_rules(); pdf=Path(pdf).expanduser().resolve()
        if not pdf.is_file(): raise RunError(f'Không tìm thấy file: {pdf}. Kiểm tra tên và hậu tố _1, _2.')
        pdf=pe.canonical_path(pdf); target=pe.output_path(pdf,Path(self.c['input_root']),Path(self.c['output_root']))
        folder,meta,plan=self.checkpoint(pdf); n=meta['pages']; self.file_progress=(0,n); step=plan['batch_pages']; route_path=folder/'context_route.json'; saved=load_json(route_path,None); route=self.c['route']
        original=folder; decision_path=original/'context_route_review_v32.json'
        decision=load_json(decision_path,{})
        output_exists=target.exists() or target.with_suffix('.xlsx').exists()
        if decision.get('active_route') in pe.ROUTES:
            # Route-specific cache; old route, batch and image files remain untouched.
            chosen=decision['active_route']
            if route!='auto' and route!=chosen: raise RunError('Route khác checkpoint phục hồi; không ghi đè')
            folder=original/'context_route_retry_v32'/chosen
            route_path=folder/'context_route.json'; saved=load_json(route_path,None)
            if saved is None:
                pe.atomic_json(folder/'context_plan.json',plan)
                saved={'route':chosen}; pe.atomic_json(route_path,saved)
            plan=load_json(folder/'context_plan.json',plan)
        elif saved and not output_exists:
            spans=[tuple(x) for x in plan.get('intervals',[(a,min(n,a+step-1)) for a in range(1,n+1,step)])]
            # Reclassify after two empty batches (auto mode) or a wholly empty PDF,
            # only if no child/draft contains extracted rows. Never discard usable data.
            def empty_batch(a,b):
                v=load_json(original/'context_batches'/f'{a:05d}-{b:05d}.json',None)
                if not isinstance(v,dict) or v.get('route')!=saved['route'] or (v.get('a'),v.get('b'))!=(a,b) or not 1<=v.get('lo',0)<=a<=b<=v.get('hi',0)<=n: return False
                d=checked_rows(v['data'],a,b,v['lo'],v['hi'])
                return not d['rows'] and not d['needs_before'] and not d['needs_after']
            try:
                empty_spans=[]
                for a,b in spans:
                    try:
                        if empty_batch(a,b): empty_spans.append((a,b))
                    except (OSError,ValueError,KeyError,TypeError,RunError): pass
                has_rows=any(load_json(p,{}).get('data',{}).get('rows') for d in ('context_batches','context_drafts_v3') for p in (original/d).glob('*.json'))
                all_empty=bool(spans) and len(empty_spans)==len(spans) and not has_rows
                early_empty=(route=='auto' and len(empty_spans)>=2 and not has_rows and 'verified_route' not in decision)
            except (OSError,ValueError,KeyError,TypeError,RunError): all_empty=early_empty=False
            if all_empty or early_empty:
                empty_pages=sum(b-a+1 for a,b in empty_spans); self.file_progress=(empty_pages,n)
                old=saved['route']; self.log(f'{pdf.name}: checkpoint {empty_pages}/{n} nhưng 0 dòng; xác minh lại loại hồ sơ, không gửi lại batch cũ')
                if route!='auto':
                    chosen=route if route!=old or self.c['retry_review'] else None
                    if chosen: decision={'old_route':old,'verified_route':chosen,'source':'manual'}
                else:
                    if 'verified_route' not in decision or self.c['retry_review']:
                        spec=','.join(map(str,sorted({1,min(2,n),max(1,(n+1)//2),n})))
                        images=pe.render_pages(pdf,self.base/'codex_cache',spec,150,'full',85)
                        prompt=('XÁC MINH PHÂN LOẠI: ảnh mẫu của cùng một PDF (đầu, giữa, cuối); '+
                                'phân loại theo nội dung thực tế. tu-phap chỉ cho hồ sơ đăng ký hộ tịch (khai sinh, khai tử, kết hôn, trích lục, cải chính, giám hộ...). '+
                                'van-ban-di cho văn bản hành chính đi (công văn, quyết định, báo cáo, kế hoạch, tờ trình...). '+
                                'Nếu chỉ là trang nối tiếp hoặc không đủ căn cứ, trả unknown. Không suy ra từ tên file hoặc loại trước đó. Chỉ JSON route.')
                        def check_route(v):
                            if v.get('route') not in (*pe.ROUTES,'unknown'): raise InvalidPayload('Route không hợp lệ')
                            return v['route']
                        verified=self.recover(pdf.name+' / xác minh phân loại rỗng',images,prompt,ROUTE_SCHEMA,check_route)
                        decision={'old_route':old,'verified_route':verified,'source':'sample','pages':spec}
                        pe.atomic_json(decision_path,decision)
                    verified=decision.get('verified_route'); chosen=verified if verified in pe.ROUTES and verified!=old else None
                if not chosen:
                    if all_empty: raise RunError(f'Checkpoint {n}/{n} nhưng 0 dòng; loại cũ={old}, xác minh={decision.get("verified_route","chưa xác minh")}. Dùng --route van-ban-di hoặc --route tu-phap --retry-review cho đúng PDF sau khi kiểm tra nguồn.')
                    self.log(f'{pdf.name}: chưa có căn cứ đổi loại; tiếp tục phần chưa đọc theo loại {old}')
                else:
                    decision['active_route']=chosen; pe.atomic_json(decision_path,decision)
                    self.pages=self.pdf_pages_base
                    self.log(f'{pdf.name}: chọn lại loại {old} → {chosen}; lưu checkpoint cũ, tạo cache phục hồi riêng')
                    return self._process(pdf,allow_early_probe=False)

        if not saved and (target.exists() or target.with_suffix('.xlsx').exists()):
            raise RunError('Đã có đầu ra nhưng thiếu checkpoint phân loại; không tự chạy lại/ghi đè. Kiểm tra file cũ hoặc chọn output mới.')
        if saved:
            if route!='auto' and route!=saved['route']: raise RunError('Route khác checkpoint; dùng cache mới')
            route=saved['route']
        elif route=='auto':
            def check(v):
                if v.get('route') not in ('tu-phap','van-ban-di','unknown'): raise RunError('Route không hợp lệ')
                return v['route']
            prompt='Phân loại theo nội dung ảnh: tu-phap chỉ cho hồ sơ đăng ký/trích lục hộ tịch; van-ban-di cho văn bản hành chính đi như công văn, quyết định, báo cáo, kế hoạch, tờ trình. Không phân loại theo tên file, cơ quan hay chữ UBND. Nếu chỉ thấy trang tiếp nối và không xác định được loại, trả unknown. Trả JSON route.'
            images=pe.render_pages(pdf,self.base/'codex_cache','1',150,'full',85)
            route=self.retry(pdf.name+' / phân loại 1',images,prompt,ROUTE_SCHEMA,check)
            if route=='unknown' and n>1:
                spec=','.join(map(str,sorted({min(2,n),max(1,n//2),n})))
                images=pe.render_pages(pdf,self.base/'codex_cache',spec,150,'full',85)
                route=self.retry(pdf.name+' / phân loại bổ sung',images,prompt,ROUTE_SCHEMA,check)
            if route=='unknown': raise RunError('Không phân loại được; chọn loại thủ công')
        if not saved: pe.atomic_json(route_path,{'route':route})
        intervals=[tuple(x) for x in plan.get('intervals',[(a,min(n,a+step-1)) for a in range(1,n+1,step)])]
        if not intervals or intervals[0][0]!=1 or intervals[-1][1]!=n or any(a>b or (i and a!=intervals[i-1][1]+1) for i,(a,b) in enumerate(intervals)): raise RunError('Plan checkpoint không hợp lệ')
        def batchpath(a,b): return folder/'context_batches'/f'{a:05d}-{b:05d}.json'
        def load_batch(a,b):
            v=load_json(batchpath(a,b),None)
            if not isinstance(v,dict) or v.get('route')!=route or v.get('a')!=a or v.get('b')!=b or not b<=v.get('hi',0)<=n or not 1<=v.get('lo',0)<=a: raise RunError('Checkpoint không hợp lệ')
            data=checked_rows(v['data'],a,b,v['lo'],v['hi'])
            if data['needs_before'] or data['needs_after']: raise RunError('Checkpoint chưa hoàn thành')
            return data
        pending=[]; done=0
        for a,b in intervals:
            try: load_batch(a,b); done+=b-a+1
            except (OSError,ValueError,KeyError,TypeError,RunError): pending.append((a,b))
        self.file_progress=(done,n); self.emit('file',(str(pdf),'RUNNING',done,n,route)); self.log(f'{pdf.name}: {route}, {done}/{n} trang đã lưu, batch={step}')
        if pending and (target.exists() or target.with_suffix('.xlsx').exists()):
            raise RunError('Đầu ra cũ đã tồn tại nhưng checkpoint chưa đủ; không chạy lại/ghi đè. Kiểm tra file cũ hoặc chọn output mới.')
        if route not in self.business_cache: self.business_cache[route]=(ROOT/'prompts'/pe.ROUTES[route]).read_text(encoding='utf-8-sig')
        business=self.business_cache[route]
        def commit(a,b,lo,hi,data,**extra):
            checked_rows(data,a,b,lo,hi)
            if data['needs_before'] or data['needs_after']: raise BoundaryUnresolved('Còn ranh giới chưa xác minh')
            pe.atomic_json(batchpath(a,b),{'a':a,'b':b,'lo':lo,'hi':hi,'route':route,'data':data,'model':self.c['model'],'dpi':self.c['dpi'],'quality':self.c['quality'],**extra})
            self.log(f'{pdf.name} {a}-{b}: COMMIT | {len(data["rows"])} dòng')
            return b-a+1
        def draftpath(a,b): return folder/'context_drafts_v3'/f'{a:05d}-{b:05d}.json'
        def save_draft(a,b,lo,hi,data):
            pe.atomic_json(draftpath(a,b),{'a':a,'b':b,'lo':lo,'hi':hi,'route':route,'data':data})
        def batch_attempt(a,b,depth=0):
            ov=self.c['overlap']; cap=self.c['max_overlap']; lo=max(1,a-ov); hi=min(n,b+ov)
            def request(x,y,l,h,repair=False,context=''):
                if self.stop.is_set(): raise Paused('Đã dừng an toàn')
                images=pe.render_pages(pdf,self.base/'codex_cache',f'{l}-{h}',self.c['dpi'],'full',self.c['quality'])
                prompt=f'{business}\nĐơn vị mặc định: {self.c["author"] or "không chỉ định"}.\nBatch chính: trang PDF {x}–{y}; ảnh cung cấp {l}–{h}; tổng PDF {n} trang. Số trong tên ảnh là trang PDF, không phải tờ số. Chỉ xuất hồ sơ/văn bản BẮT ĐẦU trong batch chính; ảnh ngoài batch chỉ dùng làm chứng cứ. Mỗi dòng có start_page và end_page (trang PDF cuối thực sự thuộc hồ sơ), number=B, date=C, summary=D, author=E, folio=F, codes=H. Tất cả trường nghiệp vụ là chuỗi. Sắp theo trang bắt đầu. Nếu thật sự thiếu ảnh ở ranh giới TRƯỚC hoặc SAU thì đặt needs_before/needs_after tương ứng; cờ chỉ liên quan dòng hoặc khoảng chưa xác định ở đầu/cuối batch, không dùng cho chữ mờ hoặc khoảng trống giữa hồ sơ. Ví dụ nếu văn bản bắt đầu ở trang y, kết thúc đã thấy trong ảnh và không có chứng cứ nó còn tiếp tục, needs_after=false; không yêu cầu xem văn bản kế tiếp chỉ để đoán tờ số. Không đòi trang ngoài 1..{n}. Nếu đã tới cuối PDF, kết thúc phạm vi vật lý tại trang {n}; không suy ra tờ số không thấy. Nếu là trang tiếp nối hồ sơ bắt đầu trước batch, không tạo dòng mới. Nếu không có hồ sơ bắt đầu trong batch, rows=[] là hợp lệ. Chữ không đọc được ghi [không rõ].\n'+context
                call=self.recover if repair or depth else self.guarded_request
                def check(v):
                    v=checked_ordered(v,x,y,l,h)
                    if repair and (v['needs_before'] or v['needs_after']): raise BoundaryUnresolved('Vá vẫn thiếu ngữ cảnh; giữ draft')
                    return v
                return call(f'{pdf.name} {x}-{y} [ảnh {l}-{h}]'+(' / vá ranh giới' if repair else ''),images,prompt,ROW_SCHEMA,check,max(0,len(images)-(y-x+1)))
            draft=load_json(draftpath(a,b),None)
            if draft is not None:
                if draft.get('a')!=a or draft.get('b')!=b or draft.get('route')!=route or not 1<=draft.get('lo',0)<=a<=b<=draft.get('hi',0)<=n: raise BoundaryUnresolved('Draft không hợp lệ; cần kiểm tra')
                lo,hi=draft['lo'],draft['hi']; data=checked_rows(draft['data'],a,b,lo,hi)
                self.log(f'{pdf.name} {a}-{b}: dùng draft V3, không gửi lại batch chính')
            else:
                data=request(a,b,lo,hi)
                if data['needs_before'] or data['needs_after']: save_draft(a,b,lo,hi,data)
            # Re-extract only the uncertain edge ownership range; all other rows remain provisional
            # until the complete merged payload passes validation. Never blindly clear flags.
            for side in ('before','after'):
                key='needs_'+side
                if not data[key]: continue
                rows=data['rows']; first=rows[0] if rows else None; last=rows[-1] if rows else None
                x,y=(a,first['start_page'] if first else b) if side=='before' else (last['start_page'] if last else a,b)
                keep=[r for r in rows if not x<=r['start_page']<=y]
                affected=[r for r in rows if x<=r['start_page']<=y]
                # Do not assume that a large uncertain edge can be reduced safely.
                if y-x+1>self.c['repair_max_pages']: raise BoundaryUnresolved(f'Vùng ranh giới {x}-{y} quá lớn; giữ draft để kiểm tra')
                l=max(1,x-ov); h=min(n,y+ov)
                if side=='before': l=max(1,a-cap,min(l,lo-ov))
                else: h=min(n,b+cap,max(h,hi+ov))
                if affected: h=max(h,max(r['end_page'] for r in affected))
                # Bounded image window, including contextual pages. A long record needs manual review.
                if h-l+1>self.c['repair_max_pages']+2*ov+min(cap,ov*2): raise BoundaryUnresolved(f'Ảnh vá {l}-{h} quá nhiều; giữ draft')
                ctx={'uncertain_side':side,'previous_candidate_rows':affected,'adjacent_retained_rows':([keep[0]] if side=='before' and keep else [keep[-1]] if keep else [])}
                # Supply nearby committed evidence, not the full earlier PDF or chat.
                for ca,cb in intervals:
                    if cb==a-1 or ca==b+1:
                        try:
                            neighbor=load_batch(ca,cb)['rows']
                            if neighbor: ctx['previous_committed' if cb==a-1 else 'next_committed']=neighbor[-1] if cb==a-1 else neighbor[0]
                        except (OSError,ValueError,KeyError,TypeError,RunError): pass
                self.log(f'{pdf.name} {a}-{b}: vá {side} | vùng {x}-{y} | ảnh {l}-{h} | giữ {len(keep)} dòng tạm')
                patch=request(x,y,l,h,True,'VÁ RANH GIỚI: xác minh độc lập từ ảnh. JSON sau chỉ là kết quả tạm/tham chiếu, không phải nguồn thay cho ảnh. Trả lại toàn bộ dòng BẮT ĐẦU trong vùng vá, không trả dòng giữ lại. Nếu đã tới đầu/cuối PDF, không yêu cầu thêm trang ngoài PDF. Nếu không đủ chứng cứ, giữ cờ thiếu context; không tự tắt cờ. '+json.dumps(ctx,ensure_ascii=False))
                if patch['needs_before'] or patch['needs_after']: raise BoundaryUnresolved(f'Vá {side} vẫn thiếu ngữ cảnh; không lặp lại toàn batch. Giữ draft.')
                merged={'rows':sorted(keep+patch['rows'],key=lambda r:r['start_page']),'needs_before':data['needs_before'],'needs_after':data['needs_after']}
                merged[key]=False
                newlo,newhi=min(lo,l),max(hi,h)
                checked_rows(merged,a,b,newlo,newhi)
                data=merged; lo,hi=newlo,newhi; save_draft(a,b,lo,hi,data)
            return commit(a,b,lo,hi,data,smart_recovery=bool(draft or draftpath(a,b).exists()))
        def batch(a,b,depth=0):
            # Preserve successful V1 checkpoints. A failed parent is replaced only after
            # all smaller ranges validate, with child checkpoints reusable on resume.
            try:
                load_batch(a,b); return b-a+1
            except (OSError,ValueError,KeyError,TypeError,RunError): pass
            marker=folder/'context_recovery'/f'{a:05d}-{b:05d}.json'
            split=load_json(marker,None)
            if split is None:
                try: return batch_attempt(a,b,depth)
                except (Paused,RecoveryLimit,BoundaryUnresolved): raise
                except RunError as exc:
                    if draftpath(a,b).exists(): raise BoundaryUnresolved('Vá không hợp lệ; giữ draft, không chia lại toàn batch: '+str(exc)) from exc
                    if depth>=self.c['recovery_depth'] or b-a+1<2*self.c['recovery_min_pages']: raise
                    mid=(a+b)//2; split={'a':a,'b':b,'mid':mid,'reason':str(exc)[:500]}
                    pe.atomic_json(marker,split)
            else:
                # Existing split plan stays stable even when config changes.
                mid=split.get('mid')
                if type(mid)!=int or not a<=mid<b or split.get('a')!=a or split.get('b')!=b: raise RunError('Recovery checkpoint không hợp lệ')
            self.log(f'{pdf.name} {a}-{b}: phục hồi batch nhỏ {a}-{mid}, {mid+1}-{b}')
            errors=[]
            for x,y in ((a,mid),(mid+1,b)):
                try: batch(x,y,depth+1)
                except Paused: raise
                except Exception as exc: errors.append(f'{x}-{y}: {exc}'); self.log(f'{pdf.name} recovery {errors[-1]}')
            if errors: raise RunError('Recovery chưa đủ: '+'; '.join(errors))
            parts=[load_json(batchpath(x,y),None) for x,y in ((a,mid),(mid+1,b))]
            rows=[]; prev_end=0
            for part in parts:
                child=load_batch(part['a'],part['b'])
                for i,r in enumerate(child['rows']):
                    if r['start_page']<prev_end or (i==0 and rows and r['start_page']==prev_end):
                        raise RunError(f'Xung đột recovery {a}-{b} tại trang {r["start_page"]}; giữ checkpoint để kiểm tra')
                    rows.append(r); prev_end=r['end_page']
            data={'rows':rows,'needs_before':False,'needs_after':False}; lo=min(p['lo'] for p in parts); hi=max(p['hi'] for p in parts)
            return commit(a,b,lo,hi,data,recovery=True,children=[[a,mid],[mid+1,b]])
        batch_errors=[]
        with cf.ThreadPoolExecutor(max_workers=self.c['workers']) as pool:
            for i in range(0,len(pending),self.c['workers']):
                if self.stop.is_set(): raise Paused('Đã dừng an toàn')
                futures={pool.submit(batch,a,b):(a,b) for a,b in pending[i:i+self.c['workers']]}; errors=[]
                for f in cf.as_completed(futures):
                    try:
                        count=f.result(); done+=count; self.pages+=count; self.file_progress=(done,n); self.emit('file',(str(pdf),'RUNNING',done,n,route)); self.emit('stats',self.snapshot())
                    except Exception as exc:
                        errors.append(exc); detail=f'{futures[f]}: {exc}'; batch_errors.append(detail); self.log(f'{pdf.name} {detail}')
                if any(isinstance(e,Paused) for e in errors): raise next(e for e in errors if isinstance(e,Paused))
                if errors: self.log('Batch lỗi chưa commit; tiếp tục các batch khác')
                if (allow_early_probe and self.c['route']=='auto' and folder==original and not decision.get('verified_route') and done<n and not batch_errors):
                    valid=[]
                    for ca,cb in intervals:
                        try: valid.append(load_batch(ca,cb))
                        except (OSError,ValueError,KeyError,TypeError,RunError): pass
                    if len(valid)>=2 and all(not d['rows'] for d in valid):
                        # The entire current wave has finished; stop before rendering the next one.
                        return self._process(pdf,allow_early_probe=False)
        if done!=n:
            if self.c['partial_export']:
                # Export only fully committed intervals, not ambiguous drafts. Keep outside output/Tong.
                try:
                    partial=[]; gaps=[]; prev_end=0
                    for a,b in intervals:
                        try:
                            chunk=load_batch(a,b)
                            if chunk['rows'] and chunk['rows'][0]['start_page']<=prev_end: raise RunError('Xung đột với checkpoint trước')
                            partial+=rows_from(chunk,a,b,route)
                            if chunk['rows']: prev_end=chunk['rows'][-1]['end_page']
                        except (OSError,ValueError,KeyError,TypeError,RunError): gaps.append([a,b])
                    if partial:
                        review=self.base/'partial'/self.session/target.relative_to(Path(self.c['output_root'])).with_name(target.stem+'_CHUA_HOAN_THANH.tsv')
                        pe.atomic_write(review,pe.rows_to_tsv_bytes(partial),overwrite=False)
                        from tsv_to_excel import convert
                        convert(review,review.with_suffix('.xlsx'),partial=True)
                        pe.atomic_json(review.with_suffix('.json'),{'status':'PARTIAL','pdf':str(pdf),'pages_done':done,'pages_total':n,'missing_ranges':gaps,'errors':batch_errors,'warning':'Không phải mục lục hoàn chỉnh. Không đưa vào Tong.xlsx.'})
                        self.log(f'PARTIAL (không DONE): {review.with_suffix(".xlsx")} | thiếu {gaps}')
                except Exception as exc: self.log(f'Lỗi xuất PARTIAL: {exc}')
            raise RunError(f'Chưa đủ batch: {done}/{n}; giữ checkpoint. Lỗi: '+ '; '.join(batch_errors))
        # Reconcile only the conflicting physical page ranges across committed batches.
        # Never overwrite original checkpoints: cache a separately validated correction.
        entries=[(r,(a,b)) for a,b in intervals for r in load_batch(a,b)['rows']]
        def conflict(left,right):
            p,g=left; q,h=right
            return q['start_page']<p['end_page'] or (g!=h and q['start_page']==p['end_page'])
        while True:
            j=next((i for i in range(1,len(entries)) if conflict(entries[i-1],entries[i])),None)
            if j is None: break
            msg=f'Xung đột ranh giới: trang {entries[j][0]["start_page"]}, trước kết thúc {entries[j-1][0]["end_page"]}'
            # Expand to encompass all intersecting candidate records, not arbitrary full batches.
            i=j-1; k=j+1
            x=entries[i][0]['start_page']; y=max(e[0]['end_page'] for e in entries[i:k])
            while True:
                old=(i,k,x,y)
                while i>0 and entries[i-1][0]['end_page']>=x:
                    i-=1; x=min(x,entries[i][0]['start_page']); y=max(y,entries[i][0]['end_page'])
                while k<len(entries) and entries[k][0]['start_page']<=y:
                    y=max(y,entries[k][0]['end_page']); k+=1
                if old==(i,k,x,y): break
            if y-x+1>self.c['repair_max_pages']: raise RunError(msg+'; vùng xung đột quá lớn, giữ checkpoint')
            ov=self.c['overlap']; l=max(1,x-ov); h=min(n,y+ov)
            affected=[r for r,_ in entries[i:k]]
            before=entries[i-1][0] if i else None; after=entries[k][0] if k<len(entries) else None
            ctx={'route':route,'range':[x,y],'images':[l,h],'candidates':affected,'previous':before,'next':after}
            key=hashlib.sha256(json.dumps({k:v for k,v in ctx.items() if k!='images'},ensure_ascii=False,sort_keys=True).encode('utf-8')).hexdigest()
            patchfile=folder/'context_cross_repairs_v31'/f'{x:05d}-{y:05d}-{key}.json'
            group=('cross-repair',key)
            def check_patch(v):
                v=checked_ordered(v,x,y,l,h)
                if v['needs_before'] or v['needs_after'] or not v['rows']: raise RunError(msg+'; vá còn thiếu chứng cứ')
                # Every previously claimed record start must still be accounted for by evidence.
                # A merge is allowed only if the new record actually spans the old start.
                if any(not any(r['start_page']<=q['start_page']<=r['end_page'] for r in v['rows']) for q in affected):
                    raise RunError(msg+'; vá bỏ mất vị trí hồ sơ cũ, cần kiểm tra')
                if any(r['end_page']>y for r in v['rows']): raise RunError(msg+'; vá vượt phạm vi, cần kiểm tra')
                candidate=[(r,group) for r in v['rows']]
                if (i and conflict(entries[i-1],candidate[0])) or (k<len(entries) and conflict(candidate[-1],entries[k])):
                    raise RunError(msg+'; vá vẫn chồng lấn với dữ liệu giữ lại')
                return v
            saved_patch=load_json(patchfile,None)
            if saved_patch is not None:
                patch=check_patch(saved_patch['data']); self.log(f'{pdf.name}: dùng bản vá ranh giới đã lưu {x}-{y}')
            else:
                if target.exists() or target.with_suffix('.xlsx').exists(): raise RunError(msg+'; đầu ra đã tồn tại, không tự sửa')
                self.log(f'{pdf.name}: {msg}; xác minh chọn lọc vùng {x}-{y}, ảnh {l}-{h}, giữ nguyên checkpoint gốc')
                images=pe.render_pages(pdf,self.base/'codex_cache',f'{l}-{h}',self.c['dpi'],'full',self.c['quality'])
                prompt=f'{business}\nĐơn vị mặc định: {self.c["author"] or "không chỉ định"}.\nVÁ XUNG ĐỘT HAI BATCH. Tổng PDF {n} trang. Batch chính: trang PDF {x}–{y}; ảnh cung cấp {l}–{h}. Ảnh theo thứ tự trang vật lý, không phải số tờ. Đối chiếu ảnh nguồn để xác định chính xác văn bản bắt đầu/kết thúc. Chỉ xuất tất cả văn bản bắt đầu trong {x}–{y}; có thể hai văn bản khác nhau trên cùng một trang nếu ảnh chứng minh. Không mặc định rằng hai dòng trùng nhau. Không tự sửa số tờ bằng số trang PDF. JSON cũ chỉ là ứng viên, không phải chứng cứ. Nếu không đủ chứng cứ, đặt needs_before/needs_after tương ứng, không suy đoán. Không xuất văn bản ngoài vùng vá. Các trường number=B,date=C,summary=D,author=E,folio=F,codes=H, start_page/end_page là trang PDF.\n'+json.dumps(ctx,ensure_ascii=False)
                patch=self.recover(f'{pdf.name} {x}-{y} [ảnh {l}-{h}] / vá xung đột hai batch',images,prompt,ROW_SCHEMA,check_patch,max(0,len(images)-(y-x+1)))
                patch=check_patch(patch)
                pe.atomic_json(patchfile,{'source':ctx,'data':patch})
                self.log(f'{pdf.name}: COMMIT bản vá {x}-{y} | {len(patch["rows"])} dòng; checkpoint gốc không đổi')
            entries[i:k]=[(r,group) for r in patch['rows']]
        rows=rows_from({'rows':[r for r,_ in entries]},1,n,route)
        if not rows: raise EmptyResult('Toàn bộ PDF không có dòng; kiểm tra ảnh/model')
        payload=pe.rows_to_tsv_bytes(rows)
        already_done=not pending and target.is_file() and target.with_suffix('.xlsx').is_file()
        if target.exists() and target.read_bytes()!=payload: raise RunError(f'TSV đã tồn tại khác dữ liệu: {target}; không ghi đè')
        if not target.exists(): pe.atomic_write(target,payload,overwrite=False)
        export_completed(target,merge=False)
        self.completed+=1; self.current_rows=len(rows); self.skipped+=bool(already_done); self.emit('file',(str(pdf),'DONE',n,n,f'{route} | {len(rows)} dòng'+(' | SKIP' if already_done else ''))); self.log(f'{"SKIP" if already_done else "DONE"} {target} | {len(rows)} dòng'); return target
    def run(self,paths):
        with run_lock(self.base):
            return self.run_locked(paths)
    def run_locked(self,paths):
        self.read_rules(); executable(self.c); dirs={}
        requested=paths() if callable(paths) else list(paths)
        paths=scan_paths(self.c,requested,log=self.log) if requested else []
        if len(paths)>MAX_PDFS_PER_RUN:
            raise RunError(f'Đã chọn {len(paths)} PDF. Mỗi lần chạy tối đa {MAX_PDFS_PER_RUN} PDF.')
        # No AI sees the queue. Only the current PDF is sent, one batch at a time per worker.
        self.log(f'BẮT ĐẦU | {len(paths)} PDF | provider={self.c["provider"]} | model={selected_model(self.c) or "default"} | workers={self.c["workers"]} | batch={self.c["batch_pages"]} | DPI={self.c["dpi"]} | route={self.c["route"]}')
        self.log(f'V3.3 Page Lock | giới hạn phục hồi/PDF: {self.c["recovery_calls"]} lượt, {self.c["recovery_tokens"]} token báo cáo (ngưỡng mềm), vùng vá tối đa {self.c["repair_max_pages"]} trang chính')
        for path in paths:
            if self.stop.is_set(): self.paused=True; break
            before=self.snapshot(); started=time.monotonic(); self.file_progress=(0,0); self.current_rows=0; self.file_tokens={}; self.repair_calls=0; self.repair_tokens=0; self.repair_missing=0
            self.log(f'Xử lý {path.name}')
            status='ERROR'; detail=''
            try:
                self.process(path)
                status='SKIP' if self.skipped>before['skipped'] else 'DONE'
                folder=pe.output_path(path,Path(self.c['input_root']),Path(self.c['output_root'])).parent
                if status=='DONE' or folder not in dirs:
                    try:
                        write_batch_stats(folder)
                    except OSError as exc:
                        self.log(f'Lỗi ghi thống kê {folder}: {exc}')
                dirs[folder]=path.parent
            except Paused as exc:
                status='PAUSED'; detail=str(exc); self.emit('status',f'PAUSED: {exc}'); self.emit('file',(str(path),'PAUSED',*self.file_progress,str(exc))); self.log(exc); self.paused=True
            except Exception as exc:
                detail=str(exc); self.failures+=1; self.emit('file',(str(path),'ERROR',*self.file_progress,detail)); self.log(f'ERROR {path.name}: {detail}'); self.log('Giữ checkpoint; chuyển PDF tiếp theo.')
            finally: self.file_record(path,status,detail,before,started)
            if self.paused: break
        if self.c['merge']:
            from page_locked import merge_folder
            for d,source_folder in sorted(dirs.items()):
                try:
                    merge_folder(d,source_folder=source_folder)
                except Exception as exc: self.log(f'Lỗi gộp {d}: {exc}')
        result=self.snapshot(); self.log(f'KẾT THÚC | DONE={self.completed-self.skipped} | SKIP={self.skipped} | ERROR={self.failures} | PAUSED={self.paused} | trang mới={self.pages} | thời gian={result["elapsed"]:.2f}s | lượt AI={self.calls} | tokens={self.stats.get("total_tokens","N/A" if self.calls else 0)} | thiếu usage={self.missing}')
        for action,description in [
            ('added','Đã thêm vào báo cáo rà soát'),
            ('updated','Đã cập nhật trong báo cáo rà soát'),
            ('resolved','Đã bỏ cảnh báo thiếu dữ liệu khỏi báo cáo rà soát'),
        ]:
            if files:=self.review_changes[action]:
                self.log(f'{description} — {", ".join(files)}')
        self.emit('stats',result); return result

def main():
    configure_utf8()
    p=argparse.ArgumentParser(); p.add_argument('command',choices=['run','models','doctor','excel','login']); p.add_argument('pdf',nargs='*'); p.add_argument('--config',type=Path,default=STATE/'config.json'); p.add_argument('--route',choices=['auto',*pe.ROUTES]); p.add_argument('--retry-review',action='store_true')
    p.add_argument('--provider',choices=PROVIDERS); p.add_argument('--model',help='Model ID cho provider đã chọn')
    p.add_argument('--output-root',help='Thư mục kết quả cho lần chạy này')
    p.add_argument('--workers',type=int,help='Số lượt gọi model đồng thời cho lần chạy này')
    p.add_argument('--batch-pages',type=int,help='Số trang tối đa trong một lượt gọi model')
    p.add_argument('--device-auth',action='store_true',help='Dùng mã thiết bị khi đăng nhập Codex')
    a=p.parse_intermixed_args()
    if a.device_auth and a.command!='login': p.error('--device-auth chỉ dùng với login')
    try:
        c=config_values(load_json(a.config,{}))
        c['retry_review']=a.retry_review
        if a.route: c['route']=a.route
        if a.provider: c['provider']=a.provider
        if a.model is not None: c['agy_model' if c['provider']=='antigravity' else 'model']=a.model
        if a.output_root is not None: c['output_root']=a.output_root
        if a.workers is not None: c['workers']=a.workers
        if a.batch_pages is not None: c['batch_pages']=a.batch_pages
        c=validate(c)
    except (OSError,ValueError,TypeError) as exc: print(f'ERROR: {exc}',file=sys.stderr,flush=True); return 2
    try:
        if a.command=='login':
            if c['provider']!='codex': raise RunError('Dùng login --provider codex. Với Antigravity, đăng nhập trong agy.')
            return codex_login(c,device_auth=a.device_auth)
        if a.command=='models': print(models_catalog(c)); return
        if a.command=='doctor':
            pe.doctor()
            print(control(c,'--version'))
            if c['provider']=='antigravity': control(c,'acp','--help')
            try:
                connection=check_connection(c)
            except RunError as exc:
                if c['provider']=='codex' and 'not logged in' in str(exc).lower():
                    raise RunError(f'Codex chưa đăng nhập tại {codex_state_path()}. Chạy RUN_CLI login --provider codex.') from exc
                raise
            print(f'Kiểm tra {c["provider"]} thành công.')
            if c['provider']=='codex': print(connection)
            return
        if a.command=='excel':
            with run_lock(STATE): print(excel_run(Path(c['output_root']),input_root=Path(c['input_root'])))
            return
    except (RunError,OSError,ValueError) as exc: print(f'ERROR: {exc}',file=sys.stderr,flush=True); return 2
    runner=Runner(c,lambda k,v:print(v,flush=True) if k=='log' else None)
    try: result=runner.run(lambda: scan_paths(c,a.pdf,log=runner.log))
    except RunError as exc: print(f'ERROR: {exc}',file=sys.stderr,flush=True); return 2
    except KeyboardInterrupt: print('Đã nhận Ctrl+C. Checkpoint đã lưu được giữ nguyên.',flush=True); return 130
    print('Log: '+str(STATE/'run_log.txt'),flush=True)
    return 2 if result['paused'] else (1 if result['failures'] or result['review_failures'] else 0)
if __name__=='__main__': raise SystemExit(main())
