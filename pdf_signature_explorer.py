"""PDFQuickSign R20: on-demand, read-only folder/signature explorer.

The table does not mistake a visual signature image or an empty signature field
for a cryptographic signature. Presence is not a certificate trust verdict.
"""
from __future__ import annotations

import csv
import json
import datetime as dt
import os
import zipfile
from xml.etree.ElementTree import ParseError
from pathlib import Path
import sys
import queue
import re
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Any
from PIL import ImageTk
from pdfquick_icons import draw_icon, bind_tooltip

PDF_TYPES = {'.pdf'}
OFFICE_TYPES = {'.doc', '.docx', '.ppt', '.pptx', '.xls', '.xlsx', '.md', '.txt'}
ALLOWED_TYPES = PDF_TYPES | OFFICE_TYPES
MAX_SCAN = 3000
MAX_PDF_BYTES = 200 * 1024 * 1024


def _pdf_date(value: Any) -> str:
    """Display PDF /M dates without pretending to verify their time source."""
    if value is None:
        return '—'
    t = str(value).strip().strip('()')
    if t.startswith('D:'):
        t = t[2:]
    if len(t) >= 8 and t[:8].isdigit():
        y, mo, day = t[:4], t[4:6], t[6:8]
        h = t[8:10] if len(t) >= 10 else '00'
        minute = t[10:12] if len(t) >= 12 else '00'
        tz = t[14:] if len(t) >= 14 else ''
        tz = tz.replace("'",'')
        return f'{y}-{mo}-{day} {h}:{minute}' + (f' {tz}' if tz else '')
    return t[:48] or '—'


def _cert_name(cert: Any) -> str:
    if cert is None:
        return ''
    try:
        data = cert.subject.native
        return str(data.get('common_name') or data.get('organization_name') or data.get('email_address') or '').strip()
    except (AttributeError, ValueError, TypeError):
        return ''


def _signature_fields_pymupdf(path: Path) -> list[dict]:
    """Fallback when pyHanko is not available; only detect signed dictionaries.

    PDF /Sig dictionaries require a ByteRange AND a nonempty Contents. Empty
    signature widgets, a pasted signature PNG, or plain '/Sig' text do not count.
    """
    import pymupdf
    found = []
    with pymupdf.open(str(path)) as doc:
        if doc.needs_pass:
            raise PermissionError('PDF 已加密，需要密碼')
        if not doc.is_pdf:
            raise ValueError('不是 PDF 文件')
        for xref in range(1, doc.xref_length()):
            try:
                bt, br = doc.xref_get_key(xref, 'ByteRange')
                ct, contents = doc.xref_get_key(xref, 'Contents')
                if bt not in ('array',) or ct in ('null', 'none') or not contents:
                    continue
                values = [int(s) for s in re.findall(r'\b\d+\b', br)]
                if len(values) != 4 or values[0] != 0 or values[1] <= 0 or values[3] <= 0:
                    continue
                if ct == 'string' and not contents.strip():
                    continue
                _, raw_name = doc.xref_get_key(xref, 'Name')
                _, date = doc.xref_get_key(xref, 'M')
                found.append({'name': raw_name.strip('()') if raw_name and raw_name != 'null' else '',
                              'date': _pdf_date(date) if date and date != 'null' else '—',
                              'field': f'簽章物件 {xref}'})
            except (ValueError, RuntimeError, KeyError):
                continue
    return found


def _signature_fields_pyhanko(path: Path) -> list[dict]:
    # Keep the GUI executable independent from the pyHanko dependency tree.
    # The signing worker returns read-only metadata, never a trust verdict.
    if bool(getattr(sys, 'frozen', False)):
        from signing_gateway import inspect_pdf_signatures
        return inspect_pdf_signatures(str(path))
    return _signature_fields_pyhanko_local(path)


def _signature_fields_pyhanko_local(path: Path) -> list[dict]:
    from signature_metadata import inspect_signature_metadata
    return inspect_signature_metadata(path)


def inspect_file(path: str | Path) -> dict:
    """Read metadata without changing the file or relying on its filename.

    No 'valid signature' verdict is claimed: cryptographic chain/revocation
    verification must be done separately using a trusted validation policy.
    """
    path = Path(path)
    try:
        st = path.stat()
        base = {'path': str(path), 'name': path.name, 'kind': path.suffix.lower(),
                'size': st.st_size, 'modified': dt.datetime.fromtimestamp(st.st_mtime).strftime('%Y-%m-%d %H:%M'),
                'status': '尚未檢查', 'signers': '—', 'signed_at': '—', 'count': 0,
                'verification': '未執行', 'details': []}
        if not path.is_file():
            return dict(base, status='不是檔案')
        if path.suffix.lower() in ('.docx', '.xlsx', '.pptx'):
            from office_native import inspect_office_package
            fields = inspect_office_package(path)
            if not fields:
                return dict(base, status='未簽署', verification='不適用')
            names = list(dict.fromkeys(f['name'] for f in fields if f.get('name')))
            dates = [f['date'] for f in fields if f.get('date') not in ('', '—')]
            return dict(base, status='已簽署（未驗證）',
                        signers='、'.join(names) if names else '未取得簽署人',
                        signed_at=dates[-1] if dates else '—', count=len(fields),
                        verification='Office 原生簽章（尚未驗證信任鏈）',
                        details=fields, source='Office Open XML')
        if path.suffix.lower() != '.pdf':
            return dict(base, status='需轉成新格式', verification='不適用')
        if st.st_size > MAX_PDF_BYTES:
            return dict(base, status='超過掃描限制', verification='未檢查')
        # An available pyHanko provides better signer certificate identification.
        try:
            fields = _signature_fields_pyhanko(path)
            source = 'pyHanko'
        except ImportError:
            fields = _signature_fields_pymupdf(path)
            source = 'PyMuPDF（無憑證解析）'
        except PermissionError:
            raise
        except Exception:
            # Corrupt/unsupported PDFs may be detected by the fallback parser.
            fields = _signature_fields_pymupdf(path)
            source = 'PDF 簽章字典（未解析 CMS）'
        if not fields:
            return dict(base, status='未簽署', verification='不適用')
        names = list(dict.fromkeys(f['name'] for f in fields if f.get('name')))
        dates = [f['date'] for f in fields if f.get('date') not in ('', '—')]
        return dict(base, status='已簽署（未驗證）' if source == 'pyHanko' else '含簽章資料（待驗證）',
                    signers='、'.join(names) if names else '未取得簽署人',
                    signed_at=dates[-1] if dates else '—', count=len(fields),
                    verification='未驗證（請用 Adobe／簽章查驗）', details=fields,
                    source=source)
    except PermissionError:
        return dict(path=str(path), name=path.name, kind=path.suffix.lower(),size=0,modified='—',
                    status='已加密／無權限', signers='—', signed_at='—', count=0,
                    verification='無法檢查', details=[])
    except (OSError, RuntimeError, ValueError, TypeError, zipfile.BadZipFile, ParseError) as e:
        return dict(path=str(path), name=path.name, kind=path.suffix.lower(),size=0,modified='—',
                    status='讀取異常',signers='—', signed_at='—',count=0,
                    verification='無法檢查',details=[], error=f'{type(e).__name__}: {e}'[:160])


def _csv_cell(value):
    # Protect against CSV/Excel formula injection from attacker-controlled PDFs.
    text = str(value)
    return "'" + text if text.lstrip().startswith(('=', '+', '-', '@')) else text


def write_csv(path, rows):
    columns = [('name','檔名'),('path','完整路徑'),('status','簽署狀態'),
               ('signers','簽署人'),('signed_at','簽署時間'),('count','簽章數量'),
               ('verification','驗證狀態'),('modified','檔案修改時間'),('size','檔案大小（bytes）')]
    with open(path, 'w', newline='', encoding='utf-8-sig') as f:
        writer = csv.writer(f)
        writer.writerow([label for _, label in columns])
        for item in rows:
            if item.get('is_dir'):
                continue
            writer.writerow([_csv_cell(item.get(key,'')) for key,_ in columns])


class SignatureExplorer:
    """Native lightweight file-explorer view, started only when requested."""
    COLUMNS = ('name','kind','status','signers','signed_at','count','verification','modified')
    HEADERS = {'name':'檔案名稱','kind':'類型','status':'簽署狀態','signers':'簽署人',
               'signed_at':'簽署時間','count':'筆數','verification':'驗證狀態',
               'modified':'檔案修改時間'}

    def __init__(self, parent, start_dir=None, open_pdf=None, sign_file=None, theme=None):
        self.parent=parent
        self.palette=theme or {}
        self.open_pdf=open_pdf
        self.sign_file=sign_file
        self.win=tk.Toplevel(parent)
        self.win.title('PDFQuickSign · 文件總覽／簽署狀態')
        from window_placement import center_child_window
        center_child_window(self.win,parent,1200,680)
        self.win.minsize(820,460)
        self.state_file=Path(os.environ.get('APPDATA') or Path.home())/'PDFQuickSign'/'signature_explorer.json'
        try:
            previous=json.loads(self.state_file.read_text(encoding='utf-8'))
            remembered=previous.get('folder')
            if not remembered or not Path(remembered).is_dir():remembered=None
        except (OSError,ValueError,TypeError):
            remembered=None
        self.path_var=tk.StringVar(value=str(Path(remembered or start_dir or Path.home()).expanduser()))
        self.search_var=tk.StringVar()
        self.filter_var=tk.StringVar(value='全部')
        self.recursive=tk.BooleanVar(value=False)
        self.status_var=tk.StringVar(value='選擇資料夾，即可一次查看所有 PDF 的簽章資訊（不會修改檔案）')
        self._queue=queue.Queue()
        self._generation=0
        self._stop=threading.Event()
        self._cache={}
        self._rows={}
        self._visible=[]
        self._sort_key='name'
        self._descending=False
        self._closed=False
        self._images=[]
        self._tips=[]
        self._action_buttons={}
        self._build()
        self.apply_palette(self.palette)
        self.win.protocol('WM_DELETE_WINDOW',self.close)
        self._poll_after=self.win.after(100,self._poll)
        self._refresh_after=self.win.after(120,self.refresh)

    def _icon_action(self, host, name, icon, description, action, side='left'):
        photo=ImageTk.PhotoImage(draw_icon(icon,20),master=self.win)
        self._images.append(photo)
        # Native Windows ttk Vista buttons can ignore a themed background and
        # remain WHITE. Explicit tk.Button colors are honored on every Windows
        # theme; the icon and tooltip retain the same accessible commands.
        button=tk.Button(host,image=photo,command=action,takefocus=True,
                         relief='flat',borderwidth=0,highlightthickness=1,
                         cursor='hand2',padx=7,pady=6)
        button.pack(side=side,padx=2)
        button.bind('<Enter>',lambda event,b=button:self._action_hover(b,True))
        button.bind('<Leave>',lambda event,b=button:self._action_hover(b,False))
        self._tips.append(bind_tooltip(button,description))
        self._action_buttons[name]=button
        return button

    def _build(self):
        bar=ttk.Frame(self.win,padding=8);bar.pack(fill='x')
        ttk.Label(bar,text='資料夾').pack(side='left')
        entry=ttk.Entry(bar,textvariable=self.path_var)
        entry.pack(side='left',fill='x',expand=True,padx=(5,4))
        entry.bind('<Return>',lambda e:self.refresh())
        self._icon_action(bar,'up','up','回到上一層資料夾（Alt+Up）',self.go_up)
        self._icon_action(bar,'browse','folder','瀏覽選擇資料夾（Ctrl+O）',self.choose)
        self._icon_action(bar,'refresh','redo','重新掃描目前資料夾（F5）',lambda:self.refresh(force=True))
        filters=ttk.Frame(self.win,padding=(8,0,8,5));filters.pack(fill='x')
        ttk.Label(filters,text='搜尋').pack(side='left')
        self.search_entry=ttk.Entry(filters,textvariable=self.search_var,width=25)
        self.search_entry.pack(side='left',padx=(5,10))
        ttk.Label(filters,text='狀態').pack(side='left')
        ttk.Combobox(filters,textvariable=self.filter_var,state='readonly',width=12,
                     values=('全部','已簽署','未簽署','需檢查')).pack(side='left',padx=(4,12))
        ttk.Checkbutton(filters,text='包含子資料夾',variable=self.recursive,
                        command=self.refresh).pack(side='left')
        # Main action is on the right; secondary actions are icons with tooltips.
        self._icon_action(filters,'sign','save-all',
            '簽署選取文件（PDF 或 Office；執行前仍會要求憑證確認）',self.sign_selected,side='right')
        self._icon_action(filters,'open','eye','開啟選取文件（Enter）',self.open_selected,side='right')
        self._icon_action(filters,'export','save','匯出目前篩選結果為 CSV',self.export_csv,side='right')
        body=ttk.Frame(self.win,padding=(8,0,8,4));body.pack(fill='both',expand=True)
        self.tree=ttk.Treeview(body,columns=self.COLUMNS,show='headings',selectmode='browse',
                               style='PDFQuickSign.Explorer.Treeview')
        widths={'name':310,'kind':65,'status':130,'signers':230,'signed_at':145,'count':52,
                'verification':185,'modified':130}
        for name in self.COLUMNS:
            self.tree.heading(name,text=self.HEADERS[name],command=lambda n=name:self.sort(n))
            self.tree.column(name,width=widths[name],minwidth=48,stretch=name in ('name','signers','verification'),
                             anchor='center' if name=='count' else 'w')
        self.tree.tag_configure('signed',foreground='#12774F')
        self.tree.tag_configure('warning',foreground='#B26312')
        self.tree.tag_configure('folder',foreground='#2E649C')
        scroll=ttk.Scrollbar(body,orient='vertical',command=self.tree.yview)
        horizontal=ttk.Scrollbar(body,orient='horizontal',command=self.tree.xview)
        self.tree.configure(yscrollcommand=scroll.set,xscrollcommand=horizontal.set)
        self.tree.grid(row=0,column=0,sticky='nsew');scroll.grid(row=0,column=1,sticky='ns')
        horizontal.grid(row=1,column=0,sticky='ew');body.rowconfigure(0,weight=1);body.columnconfigure(0,weight=1)
        self.tree.bind('<Double-1>',self._open_row)
        self.tree.bind('<<TreeviewSelect>>',self._select)
        self.tree.bind('<Return>',lambda e:self.open_selected())
        self.win.bind('<F5>',lambda e:self.refresh(force=True))
        self.win.bind('<Control-o>',lambda e:self.choose())
        self.win.bind('<Alt-Up>',lambda e:self.go_up())
        self.win.bind('<Control-f>',lambda e:self.search_entry.focus_set())
        ttk.Label(self.win,textvariable=self.status_var,padding=(9,5)).pack(fill='x')
        self.details=tk.Text(self.win,height=4,wrap='word',state='disabled',bg='#F7F9FC',
                             font=('Microsoft JhengHei UI',9))
        self.details.pack(fill='x',padx=8,pady=(0,6))
        self.search_var.trace_add('write',lambda *_:self._render())
        self.filter_var.trace_add('write',lambda *_:self._render())

    def _action_hover(self,button,enter):
        if not button.winfo_exists():return
        self._hover_actions[button]=bool(enter)
        button.configure(bg=self._button_hover if enter else self._button_bg)

    def apply_palette(self,palette):
        """Refresh all six explorer actions and detail rows with main theme."""
        p=palette if isinstance(palette,dict) else {}
        self.palette=p
        surface=p.get('panel','#304965')
        text=p.get('text','#F5F8FF')
        button=p.get('button','#456384')
        hover=p.get('hover','#6083AA')
        edge=p.get('edge','#6080A6')
        selected=p.get('selected','#4774AA')
        self._button_bg=button
        self._button_hover=hover
        self._hover_actions=getattr(self,'_hover_actions',{})
        for icon_button in self._action_buttons.values():
            icon_button.configure(bg=(hover if self._hover_actions.get(icon_button) else button),
                                  fg=text,activebackground=hover,activeforeground=text,
                                  highlightbackground=edge,highlightcolor=edge)
        style=ttk.Style(self.win)
        style.configure('PDFQuickSign.ExplorerAction.TButton',
                        background=button,foreground='#FFFFFF',bordercolor=edge,
                        padding=(7,7),relief='solid')
        style.map('PDFQuickSign.ExplorerAction.TButton',
                  background=[('active',hover),('pressed',selected)],
                  foreground=[('active','#FFFFFF'),('disabled',text)])
        style.configure('PDFQuickSign.Explorer.Treeview',background=surface,
                        fieldbackground=surface,foreground=text,rowheight=27,bordercolor=edge)
        style.map('PDFQuickSign.Explorer.Treeview',
                  background=[('selected',selected)],foreground=[('selected','#FFFFFF')])
        style.configure('PDFQuickSign.Explorer.Treeview.Heading',
                        background=p.get('toolbar','#2B415F'),foreground=text,
                        padding=(5,6),font=('Microsoft JhengHei UI',9,'bold'))
        style.map('PDFQuickSign.Explorer.Treeview.Heading',
                  background=[('active',hover)])
        self.tree.tag_configure('signed',foreground=p.get('success_fg','#B4FFDA'))
        self.tree.tag_configure('warning',foreground=p.get('accent','#9CC7FF'))
        self.tree.tag_configure('folder',foreground=p.get('text','#F5F8FF'))
        self.details.configure(bg=surface,fg=text,insertbackground=text)

    def choose(self):
        chosen=filedialog.askdirectory(parent=self.win,initialdir=self.path_var.get())
        if chosen:self.path_var.set(chosen);self.refresh()

    def go_up(self):
        p=Path(self.path_var.get()).expanduser()
        self.path_var.set(str(p.parent));self.refresh()

    def refresh(self, force=False):
        scheduled=getattr(self,'_refresh_after',None)
        self._refresh_after=None
        if scheduled is not None:
            try:self.win.after_cancel(scheduled)
            except tk.TclError:pass
        if self._closed:return
        try:
            folder=Path(self.path_var.get()).expanduser().resolve(strict=True)
            if not folder.is_dir():raise ValueError('不是資料夾')
        except (OSError,ValueError) as exc:
            messagebox.showerror('無法開啟目錄',str(exc),parent=self.win);return
        self._stop.set()
        self._stop=threading.Event()
        self._generation+=1
        generation=self._generation
        self._rows={};self._visible=[]
        self.tree.delete(*self.tree.get_children())
        self.status_var.set('掃描中…')
        try:
            self.state_file.parent.mkdir(parents=True,exist_ok=True)
            state=self.state_file.with_suffix('.tmp')
            state.write_text(json.dumps({'folder':str(folder)},ensure_ascii=False),encoding='utf-8')
            os.replace(state,self.state_file)
        except OSError:
            pass  # Remembering the last folder must never block document browsing.
        t=threading.Thread(target=self._scan,args=(folder,generation,self._stop,force,self.recursive.get()),daemon=True)
        t.start()

    def _scan(self, folder, generation, stop, force, recursive):
        seen=0; trunc=False
        try:
            directories=[folder]
            while directories and not stop.is_set():
                current=directories.pop(0)
                try:
                    with os.scandir(current) as it:
                        entries=sorted(it,key=lambda e:e.name.casefold())
                except (OSError,PermissionError):
                    continue
                for entry in entries:
                    if stop.is_set():break
                    if entry.is_symlink():continue
                    path=Path(entry.path)
                    try:
                        is_dir=entry.is_dir(follow_symlinks=False)
                    except OSError:continue
                    if is_dir:
                        if recursive:directories.append(path)
                        if not recursive:
                            self._queue.put((generation, 'item', {'path':str(path),'name':'[資料夾] '+path.name,'kind':'資料夾',
                                'is_dir':True,'status':'資料夾','signers':'—','signed_at':'—',
                                'count':'','verification':'','modified':'','size':0}))
                        continue
                    if path.suffix.lower() not in ALLOWED_TYPES:continue
                    seen+=1
                    if seen>MAX_SCAN:
                        trunc=True;break
                    try:
                        st=entry.stat(follow_symlinks=False)
                        key=(str(path),st.st_size,st.st_mtime_ns)
                        info=self._cache.get(key) if not force else None
                        if info is None:
                            info=inspect_file(path)
                            self._cache[key]=info
                    except (OSError,ValueError) as exc:
                        info={'path':str(path),'name':path.name,'status':'讀取異常','signers':'—','signed_at':'—',
                              'count':0,'verification':'無法檢查','modified':'—','size':0,'details':[],'error':str(exc)}
                    self._queue.put((generation,'item',info))
                if trunc:break
            self._queue.put((generation,'done',{'count':min(seen,MAX_SCAN),'truncated':trunc}))
        except Exception as exc:
            self._queue.put((generation,'error',str(exc)[:250]))

    def _poll(self):
        scheduled=getattr(self,'_poll_after',None)
        self._poll_after=None
        if scheduled is not None:
            try:self.win.after_cancel(scheduled)
            except tk.TclError:pass
        if self._closed:return
        changed=False;finished=None
        for _ in range(250):
            try:gen,kind,data=self._queue.get_nowait()
            except queue.Empty:break
            if gen!=self._generation:continue
            if kind=='item':self._rows[data['path']]=data;changed=True
            else:finished=(kind,data)
        if changed:self._render()
        if finished:
            kind,data=finished
            if kind=='done':
                suffix='（超過上限，只顯示前 3000 筆）' if data['truncated'] else ''
                docs=[x for x in self._rows.values() if not x.get('is_dir')]
                signed=sum(bool(x.get('count',0)) for x in docs)
                unsigned=sum(x.get('status')=='未簽署' for x in docs)
                needs_review=sum(x.get('status') not in ('已簽署（未驗證）','未簽署') for x in docs)
                self.status_var.set(f'完成：{len(docs)} 份｜已簽 {signed}｜未簽 {unsigned}｜需檢查 {needs_review}｜顯示 {len(self._visible)} 筆'+suffix)
            else:self.status_var.set('掃描發生錯誤：'+str(data))
        elif changed:self.status_var.set(f'正在掃描：目前 {len(self._rows)} 筆…')
        self._poll_after=self.win.after(100,self._poll)

    def _filter(self,item):
        txt=self.search_var.get().strip().casefold()
        if txt and not any(txt in str(item.get(field,'')).casefold() for field in ('name','signers','status')):
            return False
        mode=self.filter_var.get();st=item.get('status','')
        if mode=='已簽署':return bool(item.get('count',0))
        if mode=='未簽署':return st=='未簽署'
        if mode=='需檢查':return st not in ('未簽署','資料夾','已簽署（未驗證）')
        return True

    def _render(self):
        if self._closed:return
        selected=self.tree.selection()
        prior=self._visible[int(selected[0])] if selected and selected[0].isdigit() and int(selected[0])<len(self._visible) else None
        rows=[row for row in self._rows.values() if self._filter(row)]
        key=self._sort_key
        rows.sort(key=lambda x:(not x.get('is_dir',False),str(x.get(key,'')).casefold()),reverse=self._descending)
        self._visible=rows
        self.tree.delete(*self.tree.get_children())
        for i,row in enumerate(rows):
            st=row.get('status','')
            tag=('folder',) if row.get('is_dir') else (('signed',) if st=='已簽署（未驗證）' else (('warning',) if st!='未簽署' else ()))
            self.tree.insert('', 'end', iid=str(i), values=tuple(row.get(c,'') for c in self.COLUMNS),tags=tag)
            if row is prior:self.tree.selection_set(str(i))

    def sort(self,key):
        if self._sort_key==key:self._descending=not self._descending
        else:self._sort_key=key;self._descending=False
        self._render()

    def _get_selected(self):
        selection=self.tree.selection()
        if not selection:return None
        index=int(selection[0]);return self._visible[index] if index<len(self._visible) else None

    def _select(self,event=None):
        item=self._get_selected()
        if not item:text='單擊文件可查看全部簽署人及簽章時間；雙擊 PDF 可開啟。'
        elif item.get('is_dir'):text='雙擊進入資料夾：'+item['path']
        elif item.get('details'):
            text='\n'.join(f'{j}. {v.get("name") or "簽署人未取得"}｜{v.get("date") or "時間未取得"}｜{v.get("field") or ""}'
                           for j,v in enumerate(item['details'],1))
            text+='\n注意：簽章存在不代表憑證已受信任或文件通過密碼學驗證。'
        else:
            text=f'{item.get("path","")}\n{item.get("status","")}｜{item.get("verification","")}'
            if item.get('error'):text+='\n'+item['error']
        self.details.configure(state='normal');self.details.delete('1.0','end');self.details.insert('1.0',text)
        self.details.configure(state='disabled')

    def _open_row(self,event=None):
        item=self._get_selected()
        if item and item.get('is_dir'):
            self.path_var.set(item['path']);self.refresh()
        else:self.open_selected()

    def sign_selected(self):
        item=self._get_selected()
        if not item or item.get('is_dir'):
            return
        path=item['path']
        if Path(path).suffix.lower() not in ('.pdf','.docx','.xlsx','.pptx'):
            messagebox.showinfo('格式未支援', '舊 DOC、XLS、PPT 需先轉換成新版 Office 格式；TXT／Markdown 請先轉 PDF。', parent=self.win)
            return
        if not self.sign_file:
            messagebox.showwarning('無法簽署', '主視窗沒有簽署服務。', parent=self.win)
            return
        self.sign_file(path)

    def open_selected(self):
        item=self._get_selected()
        if not item or item.get('is_dir'):return
        if Path(item['path']).suffix.lower() in ('.pdf','.docx','.xlsx','.pptx') and self.open_pdf:
            self.open_pdf(item['path'])
            self.parent.lift()
        elif os.name == 'nt':
            try: os.startfile(item['path'])
            except OSError as exc: messagebox.showerror('開啟檔案失敗',str(exc),parent=self.win)
        else:
            messagebox.showinfo('文件',item['path'],parent=self.win)

    def export_csv(self):
        if not self._rows:
            messagebox.showinfo('沒有資料','請先選擇資料夾並完成掃描。',parent=self.win);return
        destination=filedialog.asksaveasfilename(parent=self.win,defaultextension='.csv',
                filetypes=[('Excel CSV','*.csv')],initialfile='PDF簽署清單.csv')
        if not destination:return
        try:
            write_csv(destination,self._visible)
            messagebox.showinfo('匯出完成',f'已匯出 {sum(not x.get("is_dir") for x in self._visible)} 筆。\n注意：簽章存在不等於憑證驗證通過。',parent=self.win)
        except OSError as exc:
            messagebox.showerror('匯出失敗',str(exc),parent=self.win)

    def close(self):
        if self._closed:return
        self._closed=True
        self._stop.set()
        for scheduled in (getattr(self,'_poll_after',None),
                          getattr(self,'_refresh_after',None)):
            if scheduled is not None:
                try:self.win.after_cancel(scheduled)
                except tk.TclError:pass
        self.win.destroy()


def open_explorer(root, initial_directory=None, on_open_pdf=None, on_sign=None, theme=None):
    return SignatureExplorer(root,initial_directory,on_open_pdf,on_sign,theme=theme)
