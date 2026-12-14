"""Codex PDF Context Engine desktop UI (Tkinter)."""
import json, os, queue, subprocess, sys, threading, time
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from cli_engine import ROOT, STATE, DEFAULT, PROVIDERS, SOURCES, TOKEN_KEYS, Runner, config_load, validate, check_connection, model_candidates, models_catalog, load_json, excel_run, run_lock, configure_utf8, scan_paths
from scripts.pdf_engine import atomic_json, stage_pdf

class App(tk.Tk):
    def __init__(self):
        super().__init__(); self.title('Codex PDF Context Engine V3.3 Page-Locked'); self.geometry('1250x780'); self.minsize(980,640)
        self.events=queue.Queue(); self.stop=threading.Event(); self.busy=False; self.control_busy=False; self.runner=None; self.paths={}; self.vars={}; self.last={}; self.live={}; self.status=tk.StringVar(value='Sẵn sàng • chọn PDF hoặc quét input'); self.started=0
        try: c=config_load()
        except Exception as exc: c=DEFAULT; messagebox.showwarning('Config',str(exc))
        for k,v in c.items(): self.vars[k]=tk.BooleanVar(value=v) if isinstance(v,bool) else tk.StringVar(value=str(v))
        style=ttk.Style(self); style.theme_use('clam'); style.configure('TButton',padding=7); style.configure('Treeview',rowheight=27); style.configure('Hero.TLabel',font=('Segoe UI',19,'bold')); style.configure('Value.TLabel',font=('Segoe UI',16,'bold'),foreground='#174b75')
        self.configure(bg='#f5f7fa'); outer=ttk.Frame(self,padding=14); outer.pack(fill='both',expand=True)
        ttk.Label(outer,text='PDF CONTEXT ENGINE',style='Hero.TLabel').pack(anchor='w',pady=(0,12))
        cards=ttk.Frame(outer); cards.pack(fill='x',pady=(0,10)); self.kpis={}
        for i,(k,label) in enumerate([('files','PDF hoàn thành'),('pages','Trang mới'),('tokens','Token báo cáo'),('elapsed','Thời gian chạy'),('speed','Giây/trang'),('calls','Lượt AI')]):
            f=ttk.LabelFrame(cards,text=label,padding=8); f.grid(row=0,column=i,sticky='nsew',padx=3); cards.columnconfigure(i,weight=1); self.kpis[k]=tk.StringVar(value='—'); ttk.Label(f,textvariable=self.kpis[k],style='Value.TLabel').pack(anchor='w')
        self.nb=ttk.Notebook(outer); self.nb.pack(fill='both',expand=True); self.main=ttk.Frame(self.nb,padding=10); self.settings=ttk.Frame(self.nb,padding=12); self.logtab=ttk.Frame(self.nb,padding=8); self.history=ttk.Frame(self.nb,padding=8)
        for f,title in [(self.main,'Hàng đợi'),(self.settings,'Cấu hình / Model'),(self.logtab,'Log realtime'),(self.history,'Thống kê token')]: self.nb.add(f,text=title)
        bar=ttk.Frame(self.main); bar.pack(fill='x',pady=(0,8)); self.buttons=[]
        for title,fn in [('Thêm PDF',self.add_files),('Thêm thư mục',self.add_dir),('Quét input',self.scan),('Xóa khỏi hàng đợi',self.remove),('Mở output',self.open_output),('Gộp Excel',self.excel)]:
            b=ttk.Button(bar,text=title,command=fn); b.pack(side='left',padx=(0,5)); self.buttons.append(b)
        cols=('file','status','progress','detail'); self.tree=ttk.Treeview(self.main,columns=cols,show='headings',selectmode='extended'); self.tree.pack(fill='both',expand=True,side='left'); sb=ttk.Scrollbar(self.main,orient='vertical',command=self.tree.yview); sb.pack(side='right',fill='y'); self.tree.configure(yscrollcommand=sb.set)
        for k,t,w in [('file','PDF / Đường dẫn',400),('status','Trạng thái',100),('progress','Trang',100),('detail','Chi tiết',440)]: self.tree.heading(k,text=t); self.tree.column(k,width=w,minwidth=70,stretch=k in ('file','detail'))
        for tag,color in [('DONE','#237547'),('ERROR','#b72b32'),('RUNNING','#174b75'),('PAUSED','#a65d06')]: self.tree.tag_configure(tag,foreground=color)
        self.config_controls=[]; self.model_combos={}
        def field(r,col,k,label,opts=None,browse=False):
            f=ttk.Frame(self.settings); f.grid(row=r,column=col,sticky='ew',padx=6,pady=5); ttk.Label(f,text=label).pack(anchor='w'); line=ttk.Frame(f); line.pack(fill='x'); w=ttk.Combobox(line,textvariable=self.vars[k],values=opts) if opts is not None else ttk.Entry(line,textvariable=self.vars[k]); w.pack(side='left',fill='x',expand=True); self.config_controls.append(w)
            if k in ('model','agy_model'): self.model_combos[k]=w
            if browse:
                b=ttk.Button(line,text='…',width=3,command=lambda:self.browse(k)); b.pack(side='left'); self.config_controls.append(b)
        for i in range(3): self.settings.columnconfigure(i,weight=1)
        field(0,0,'provider','Trình chạy model',PROVIDERS); field(0,1,'agy_model','Antigravity Model ID (trống = mặc định)',[]); field(0,2,'model','Codex Model ID (trống = mặc định)',[])
        field(1,0,'workers','Lượt gọi model đồng thời',[1,2,4,6,8,10,16]); field(1,1,'batch_pages','Số trang tối đa mỗi lượt gọi',[1,3,4,8,10,20]); field(1,2,'route','Loại hồ sơ',['auto','tu-phap','van-ban-di'])
        field(2,0,'dpi','DPI',[120,150,180,200,250,300]); field(2,1,'quality','JPEG quality',[75,85,88,92,95]); field(2,2,'timeout','Timeout / lượt (giây)')
        field(3,0,'retries','Retry lỗi thông thường'); field(3,1,'quota_retries','Số lần thử lại quota'); field(3,2,'quota_wait','Khoảng chờ quota (giây)')
        field(4,0,'input_root','Thư mục input',browse=True); field(4,1,'output_root','Thư mục output',browse=True); field(4,2,'author','Cơ quan mặc định (không bắt buộc)')
        e=ttk.Checkbutton(self.settings,text='Ephemeral (không lưu phiên CLI)',variable=self.vars['ephemeral']); e.grid(row=5,column=2,sticky='w',padx=6); self.config_controls.append(e)
        field(6,0,'recovery_calls','Lượt phục hồi / PDF'); field(6,1,'recovery_tokens','Token phục hồi (ngưỡng mềm)'); field(6,2,'repair_max_pages','Vùng vá tối đa (trang)')
        field(7,0,'agy_cli','Lệnh hoặc đường dẫn Antigravity CLI',browse=True); field(7,1,'cli','Lệnh hoặc đường dẫn Codex CLI',browse=True); field(7,2,'effort','Reasoning effort (Codex)',['','none','minimal','low','medium','high','xhigh','max'])
        f=ttk.Frame(self.settings); f.grid(row=8,column=0,columnspan=3,sticky='ew',pady=6); self.config_controls.append(ttk.Checkbutton(f,text='Gộp Tong.xlsx cuối đợt',variable=self.vars['merge'])); self.config_controls[-1].pack(side='left')
        field(5,0,'source','Nguồn trích xuất',SOURCES)
        for title,fn in [('Lưu cấu hình',self.save),('Tải model',lambda:self.query('models')),('Kiểm tra kết nối',lambda:self.query('login'))]:
            b=ttk.Button(f,text=title,command=fn); b.pack(side='left',padx=5); self.config_controls.append(b)
        ttk.Label(self.settings,text='Danh sách model / kết quả kết nối').grid(row=9,column=0,columnspan=3,sticky='w'); self.raw=tk.Text(self.settings,height=7,wrap='word',font=('Consolas',10)); self.raw.grid(row=10,column=0,columnspan=3,sticky='nsew'); self.settings.rowconfigure(10,weight=1)
        self.logs=tk.Text(self.logtab,wrap='word',font=('Consolas',10),state='disabled'); self.logs.pack(fill='both',expand=True); self.hist=tk.Text(self.history,wrap='word',font=('Consolas',11),state='disabled'); self.hist.pack(fill='both',expand=True); ttk.Button(self.history,text='Mở lịch sử usage.jsonl',command=lambda:self.open_path(STATE/'usage.jsonl')).pack(anchor='w',pady=5); ttk.Button(self.history,text='Mở run_log.txt',command=lambda:self.open_path(STATE/'run_log.txt')).pack(anchor='w',pady=5)
        bottom=ttk.Frame(outer); bottom.pack(fill='x',pady=(10,0)); self.startbtn=ttk.Button(bottom,text='▶  Chạy / Resume',command=self.start_run); self.startbtn.pack(side='left'); self.pausebtn=ttk.Button(bottom,text='Dừng an toàn',command=self.pause,state='disabled'); self.pausebtn.pack(side='left',padx=7); ttk.Label(bottom,textvariable=self.status,wraplength=700).pack(side='left',padx=7,fill='x',expand=True)
        self.protocol('WM_DELETE_WINDOW',self.close); self.restore(); self.after(150,self.tick)
    def c(self): return validate({k:v.get() for k,v in self.vars.items()})
    def save(self,quiet=False):
        try: c=self.c(); atomic_json(STATE/'config.json',c); self.save_queue(); return c
        except Exception as e:
            if not quiet: messagebox.showerror('Cấu hình',str(e)); return None
            raise
    def browse(self,k):
        p=filedialog.askopenfilename(title='Chọn tệp thực thi CLI') if k in ('agy_cli','cli') else filedialog.askdirectory();
        if p: self.vars[k].set(p)
    def save_queue(self): atomic_json(STATE/'queue.json',{'paths':list(self.paths)})
    def restore(self):
        try:
            for p in load_json(STATE/'queue.json',{}).get('paths',[]): self.insert(Path(p))
        except Exception as exc: self.log(str(exc))
    def insert(self,p):
        p=str(p.resolve());
        if p not in self.paths: self.paths[p]=self.tree.insert('','end',values=(p,'QUEUED','—',''))
    def stage(self,files,base=None):
        try:
            root=Path(self.c()['input_root']); root.mkdir(parents=True,exist_ok=True)
            for f in files:
                p=Path(f).resolve()
                try:
                    if not p.is_relative_to(root): p,_=stage_pdf(p,root,str(p.parent.relative_to(base)) if base else '')
                    self.insert(p)
                except Exception as exc: self.log(str(exc))
            self.save_queue()
        except Exception as exc: messagebox.showerror('Thêm PDF',str(exc))
    def add_files(self): self.stage(filedialog.askopenfilenames(filetypes=[('PDF','*.pdf')]))
    def add_dir(self):
        p=filedialog.askdirectory();
        if p: self.stage(sorted(x for x in Path(p).rglob('*') if x.is_file() and x.suffix.lower()=='.pdf'),Path(p).resolve().parent)
    def scan(self):
        try: self.stage(sorted(x for x in Path(self.c()['input_root']).rglob('*') if x.is_file() and x.suffix.lower()=='.pdf'))
        except Exception as exc: messagebox.showerror('Input',str(exc))
    def remove(self):
        for item in self.tree.selection():
            p=self.tree.item(item,'values')[0]; self.tree.delete(item); self.paths.pop(p,None)
        self.save_queue()
    def open_path(self,p):
        try:
            if not Path(p).exists(): raise FileNotFoundError(p)
            if os.name=='nt': os.startfile(str(p))
            else: subprocess.Popen(['xdg-open',str(p)])
        except Exception as exc: messagebox.showerror('Mở file',str(exc))
    def open_output(self):
        try: p=Path(self.c()['output_root']); p.mkdir(parents=True,exist_ok=True); self.open_path(p)
        except Exception as exc: messagebox.showerror('Output',str(exc))
    def log(self,s):
        self.logs.config(state='normal'); self.logs.insert('end',time.strftime('%H:%M:%S')+'  '+str(s)+'\n'); self.logs.see('end'); self.logs.config(state='disabled')
        STATE.mkdir(parents=True,exist_ok=True)
        with (STATE/'app.log').open('a',encoding='utf-8') as f: f.write(time.strftime('%Y-%m-%d %H:%M:%S')+' '+str(s)+'\n')
    def query(self,what):
        if self.busy or self.control_busy: return
        c=self.save();
        if not c: return
        self.control_busy=True; self.status.set('Đang kết nối…')
        model_field='agy_model' if c['provider']=='antigravity' else 'model'
        def work():
            try:
                result=models_catalog(c) if what=='models' else check_connection(c)
                self.events.put(('raw',(what,model_field,result)))
            except Exception as exc: self.events.put(('raw',(what,model_field,'ERROR: '+str(exc))))
        threading.Thread(target=work,daemon=True).start()
    def set_busy(self,b):
        self.busy=b
        for w in self.buttons+self.config_controls+[self.startbtn]: w.config(state='disabled' if b else 'normal')
        self.pausebtn.config(state='normal' if b else 'disabled')
    def start_run(self):
        if self.busy or self.control_busy: return
        c=self.save();
        if not c: return
        if not self.paths: self.scan()
        if not self.paths: messagebox.showinfo('Hàng đợi','Chưa có PDF.'); return
        try:
            resolved=scan_paths(c,list(self.paths),log=self.log)
            keep={str(p) for p in resolved}
            for old in list(self.paths):
                if old not in keep: self.tree.delete(self.paths.pop(old))
            for p in resolved: self.insert(p)
            self.save_queue()
        except Exception as exc: messagebox.showerror('Hàng đợi',str(exc)); return
        self.stop.clear(); self.set_busy(True); self.started=time.monotonic(); self.last={}; self.live={}; self.status.set('Đang xử lý…'); self.runner=Runner(c,lambda k,v:self.events.put((k,v)),self.stop)
        paths=list(self.paths)
        def work():
            try: self.runner.run(paths)
            except Exception as exc: self.events.put(('status','ERROR: '+str(exc))); self.events.put(('log',str(exc)))
            finally: self.events.put(('finished',None))
        threading.Thread(target=work,daemon=True).start()
    def pause(self): self.stop.set(); self.status.set('Đang dừng: chờ batch hiện tại kết thúc…'); self.pausebtn.config(state='disabled')
    def excel(self):
        if self.busy or self.control_busy: return
        c=self.save();
        if not c: return
        self.set_busy(True); self.status.set('Đang gộp Excel…'); self.pausebtn.config(state='disabled')
        def work():
            try:
                with run_lock(STATE):
                    result=excel_run(Path(c['output_root']),input_root=Path(c['input_root']))
                self.events.put(('status',str(result)))
            except Exception as exc: self.events.put(('status','ERROR: '+str(exc)))
            finally: self.events.put(('finished',None))
        threading.Thread(target=work,daemon=True).start()
    def tick(self):
        for _ in range(300):
            try: k,v=self.events.get_nowait()
            except queue.Empty: break
            if k=='log': self.log(v)
            elif k=='stats': self.last=v
            elif k=='live': self.live[v[0]]=v[1]
            elif k=='file':
                p,s,d,n,detail=v; item=self.paths.get(p)
                if item: self.tree.item(item,values=(p,s,f'{d}/{n}' if n else '—',detail),tags=(s,))
            elif k=='status': self.status.set(v)
            elif k=='raw':
                what,model_field,text=v; self.raw.delete('1.0','end'); self.raw.insert('end',text); self.control_busy=False
                failed=text.startswith('ERROR:')
                self.status.set('Kiểm tra kết nối thất bại' if failed else 'Đã nhận kết quả kết nối')
                if what=='models' and not failed: self.model_combos[model_field].config(values=['',*model_candidates(text)])
            elif k=='finished':
                self.set_busy(False); self.live={};
                if self.status.get()=='Đang xử lý…': self.status.set('Kết thúc • xem trạng thái từng PDF')
                elif self.stop.is_set(): self.status.set('Đã dừng • nhấn Chạy / Resume để tiếp tục')
        s=self.last; tok=s.get('tokens',{}); elapsed=(time.monotonic()-self.started if self.busy and self.started else s.get('elapsed',0)); pages=s.get('pages',0)
        if s or self.busy:
            for k,v in {'files':f'{s.get("completed",0)} / {len(self.paths)}','pages':str(pages),'tokens':f'{tok["total_tokens"]:,}' if 'total_tokens' in tok else 'N/A','elapsed':time.strftime('%H:%M:%S',time.gmtime(elapsed)),'speed':f'{elapsed/pages:.2f}' if pages else '—','calls':str(s.get('calls',0))}.items(): self.kpis[k].set(v)
            text='PHIÊN HIỆN TẠI — token báo cáo, gồm phân loại + retry + batch\n\n'+'\n'.join(f'{k:22s}: {tok[k]:,}' if k in tok else f'{k:22s}: N/A' for k in TOKEN_KEYS)+f'\n\nLượt không có usage: {s.get("missing",0)} | PDF lỗi: {s.get("failures",0)}\nẢnh gửi (kể cả retry): {s.get("images",0)} | Ảnh context: {s.get("context_images",0)}\n\nCập nhật stream gần nhất (không cộng lại vào tổng):\n'+'\n'.join(f'{k}: {v}' for k,v in list(self.live.items())[-8:])+'\n\nLịch sử từng lượt: state/usage.jsonl'
            if pages and not s.get('missing', 0) and 'total_tokens' in tok:
                text += f'\nToken báo cáo / trang mới (gồm retry): {tok["total_tokens"]/pages:,.1f}'
            self.hist.config(state='normal'); self.hist.delete('1.0','end'); self.hist.insert('end',text); self.hist.config(state='disabled')
        self.after(150,self.tick)
    def close(self):
        if self.busy or self.control_busy: messagebox.showinfo('Đang chạy','Dừng an toàn và đợi tác vụ hiện tại kết thúc trước khi đóng.'); return
        self.save(); self.destroy()
if __name__=='__main__':
    configure_utf8()
    try:
        app=App()
    except tk.TclError as exc:
        print(f'Không mở được giao diện Tk: {exc}',file=sys.stderr)
        raise SystemExit(1) from None
    app.mainloop()
