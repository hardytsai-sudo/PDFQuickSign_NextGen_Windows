"""R19 optional document workspace; isolated from the PDF signing engine.

Bound to loopback, token-protected, launched only when the user requests it.
External services are contacted ONLY after an explicit user interaction.
No operation edits a source document or claims to apply a digital signature.
"""
from __future__ import annotations

import contextlib
import copy
import io
import ipaddress
import json
import os
from pathlib import Path
import secrets
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
import zipfile
import xml.etree.ElementTree as ET
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

SUPPORTED={'.pdf','.doc','.docx','.ppt','.pptx','.xls','.xlsx'}
MAX_INPUT=25*1024*1024
MAX_RESPONSE=75*1024*1024

class IntegrationError(RuntimeError):
    pass


def _settings_path():
    root=Path(os.environ.get('APPDATA') or (Path.home()/'.config'))/'PDFQuickSign'
    return root/'integrations.json'


def _validate_url(url):
    url=str(url or '').strip().rstrip('/')
    if not url:
        return ''
    parsed=urllib.parse.urlsplit(url)
    if parsed.scheme not in ('http','https') or not parsed.hostname or parsed.username or parsed.password or parsed.path not in ('','/','/v1','/v1/') or parsed.query or parsed.fragment:
        raise IntegrationError('服務位址需為 http(s)://主機:埠，不可包含帳密、路徑或參數')
    # Plain HTTP is allowed solely for user-selected private LAN or loopback hosts.
    # Never transmit company documents to arbitrary public HTTP services.
    if parsed.scheme=='http':
        host=parsed.hostname.lower().strip('[]')
        try:
            ip=ipaddress.ip_address(host)
            ok=ip.is_private or ip.is_loopback or ip in ipaddress.ip_network('100.64.0.0/10')
        except ValueError:
            ok='.' not in host or host.endswith(('.local','.internal','.lan','.tailnet'))
        if not ok:
            raise IntegrationError('一般 HTTP 只允許本機／內部網路；外部服務請使用 HTTPS')
    return url


def _validate_site_url(url):
    """Validate a real website URL, optionally with a same-site UI route."""
    url=str(url or '').strip().rstrip('/')
    if not url:return ''
    parsed=urllib.parse.urlsplit(url)
    origin=f'{parsed.scheme}://{parsed.netloc}'
    _validate_url(origin)  # Enforces HTTPS for public sites and no embedded user credentials.
    if parsed.query or parsed.username or parsed.password or len(parsed.path)>250 or len(parsed.fragment)>120:
        raise IntegrationError('完整網站網址不得包含帳密或查詢參數')
    path=urllib.parse.unquote(parsed.path)
    if (path.startswith('//') or '\\' in path or any(segment in ('.','..') for segment in path.split('/'))
            or any(ord(char)<32 for char in path)):
        raise IntegrationError('不安全的完整網站路徑')
    if path.strip('/')=='v1':
        raise IntegrationError('完整網頁 URL 不能填 /v1 API，請使用網站首頁的主機與埠')
    return url



class _NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, request, fp, code, msg, headers, newurl):
        raise IntegrationError('為保護文件，服務跨站重新導向已被拒絕')


def _http(method, url, body=None, headers=None, timeout=30, max_bytes=MAX_RESPONSE):
    req=urllib.request.Request(url, data=body, method=method, headers=headers or {})
    opener=urllib.request.build_opener(_NoRedirect,urllib.request.ProxyHandler({}))
    try:
        with opener.open(req,timeout=timeout) as res:
            length=int(res.headers.get('Content-Length','0') or 0)
            if length>max_bytes:
                raise IntegrationError('服務回傳檔案過大')
            data=res.read(max_bytes+1)
            if len(data)>max_bytes:
                raise IntegrationError('服務回傳資料超過限制')
            return data, res.headers.get('Content-Type',''), dict(res.headers)
    except urllib.error.HTTPError as exc:
        detail=exc.read(700).decode('utf-8','replace')
        raise IntegrationError(f'服務回覆 HTTP {exc.code}：{detail}') from exc
    except urllib.error.URLError as exc:
        raise IntegrationError(f'無法連線服務：{exc.reason}') from exc


def _json(method,url,data=None,timeout=30,headers=None):
    body=None if data is None else json.dumps(data,ensure_ascii=False).encode('utf-8')
    headers=dict(headers or {})
    if body:headers['Content-Type']='application/json'
    raw,_,_=_http(method,url,body,headers,timeout,2_000_000)
    try:return json.loads(raw)
    except (ValueError,UnicodeError) as e:raise IntegrationError('服務回覆不是 JSON') from e


def _multipart(fields,filename,blob):
    boundary='----PQS'+secrets.token_hex(16)
    parts=[]
    for key,value in fields.items():
        value=str(value).encode('utf-8')
        parts.extend([f'--{boundary}\r\nContent-Disposition: form-data; name="{key}"\r\n\r\n'.encode(), value,b'\r\n'])
    # Only the trusted *basename* is sent to the remote service.
    filename=Path(filename).name.replace('"','_').replace('\r','_').replace('\n','_')
    parts.extend([f'--{boundary}\r\nContent-Disposition: form-data; name="files"; filename="document.bin"\r\nContent-Type: application/octet-stream\r\n\r\n'.encode(),blob,b'\r\n', f'--{boundary}--\r\n'.encode()])
    return b''.join(parts),f'multipart/form-data; boundary={boundary}'


class Workspace:
    def __init__(self, source=None, handoff=None, settings_file=None):
        self.temp=tempfile.TemporaryDirectory(prefix='PDFQuickSign_workspace_')
        self.root=Path(self.temp.name)
        self.settings_file=Path(settings_file) if settings_file else _settings_path()
        self.settings={'translation_url':'','mermaid_url':'','ai_url':'http://192.168.12.63:8000/v1', 'ai_model':'local-auto',
                       'ocr_web_url':'','chat_web_url':'', 'ocr_engine':'local'}
        self._read_settings()
        self.current=None
        self.context_version=0
        self.original=None
        self.page=0
        self.revisions=[]
        self.artifacts={}
        self.translation_job=None
        self.text_translation_job=None
        self.text_translation_result=None
        self.chat_preview=None
        self.mermaid_preview=None
        # Long AI/translation calls run without holding the workspace write lock.
        # Per-operation tickets reject stale results after a document change.
        self._chat_ticket=0
        self._mermaid_ticket=0
        self._translation_ticket=0
        self._text_translation_ticket=0
        self.handoff=Path(handoff).resolve() if handoff else None
        if source:
            self.load_source(Path(source))

    def _read_settings(self):
        try:
            raw=json.loads(self.settings_file.read_text(encoding='utf-8'))
            for key in self.settings:
                if key in raw and isinstance(raw[key],str):self.settings[key]=raw[key][:500]
        except (OSError,ValueError):pass

    def update_settings(self,values):
        # Validate all inputs before modifying live settings or the persisted file.
        # A single bad site URL must not partially change the other services.
        candidate=self.settings.copy()
        for field in ('translation_url','mermaid_url','ai_url'):
            if field in values:candidate[field]=_validate_url(values[field])
        for field in ('ocr_web_url','chat_web_url'):
            if field in values:candidate[field]=_validate_site_url(values[field])
        if 'ai_model' in values:
            model=str(values['ai_model']).strip()
            if not model or len(model)>120:raise IntegrationError('AI 模型名稱無效')
            candidate['ai_model']=model
        if 'ocr_engine' in values:
            if values['ocr_engine'] not in ('local', 'mineru', 'paddle'):
                raise IntegrationError('不支援的 OCR 引擎')
            candidate['ocr_engine'] = values['ocr_engine']
        self.settings_file.parent.mkdir(parents=True,exist_ok=True)
        temp=self.settings_file.with_name(self.settings_file.name+'.tmp')
        temp.write_text(json.dumps(candidate,ensure_ascii=False,indent=2),encoding='utf-8')
        os.replace(temp,self.settings_file)
        self.settings=candidate
        return candidate.copy()

    def site_url(self,service):
        """Only allow user-configured, reviewed service IDs; never arbitrary URL opens."""
        if service not in ('translation','ocr','mermaid','chat'):
            raise IntegrationError('不支援的完整服務頁面')
        key={'translation':'translation_url','mermaid':'mermaid_url',
             'ocr':'ocr_web_url','chat':'chat_web_url'}[service]
        # Only the OCR workspace may reuse the document platform. Its web UI
        # has not been verified to provide a standalone document AI Chat page.
        value=self.settings.get(key) or (self.settings.get('translation_url') if service=='ocr' else '')
        return _validate_site_url(value)

    def full_sites(self):
        return {name: {'url':self.site_url(name),
                       'shared':bool(name=='ocr' and not self.settings.get('ocr_web_url')),
                       'api_fallback':bool(name=='chat' and not self.settings.get('chat_web_url'))}
                for name in ('translation','ocr','mermaid','chat')}

    def check_integrations(self):
        """Explicit, bounded read-only preflight; never uploads or signs a document.

        A health response does NOT prove the full editor, model inference,
        conversion accuracy or certificate signing are functional.
        """
        checks={}
        def check(name, url, suffix, expected=None, headers=None):
            if not url:
                checks[name]={'status':'unconfigured','detail':'尚未設定服務網址'}
                return
            try:
                data=_json('GET',url+suffix,timeout=4,headers=headers)
                if not isinstance(data,dict):raise IntegrationError('服務回應格式不是物件')
                if expected is not None and not expected(data):
                    raise IntegrationError('回應格式未符合預期')
                checks[name]={'status':'reachable','detail':'基本 API 連通；尚未完成實際文件操作驗收'}
                return data
            except (IntegrationError,OSError,ValueError) as exc:
                checks[name]={'status':'error','detail':str(exc)[:220]}
        translator=_validate_url(self.settings['translation_url'])
        diagram=_validate_url(self.settings['mermaid_url'])
        ai=_validate_url(self.settings['ai_url'])
        check('translation',translator,'/health',lambda d:d.get('status')=='ok')
        check('mermaid',diagram,'/api/render/options',lambda d:bool(d))
        models=check('ai',ai,'/models',lambda d:isinstance(d.get('data'),list),
                     headers={'Authorization':'Bearer '+os.environ.get('PDFQUICKSIGN_AI_API_KEY','local')})
        if models and checks['ai']['status']=='reachable':
            ids=[m.get('id') for m in models.get('data',[]) if isinstance(m,dict)]
            chosen=self.settings['ai_model']
            if chosen not in ids:
                checks['ai']={'status':'warning','detail':f'模型 {chosen} 未出現在模型清單，請用一份測試文件驗證路由'}
            else:
                checks['ai']['detail']=f'模型 {chosen} 可在清單中找到；尚未執行生成測試'
        checks['chat_site']={'status':'configured' if self.site_url('chat') else 'api_fallback',
            'detail':'已設定專用 Chat 網站（內容功能仍需驗收）' if self.site_url('chat') else
                     '未設定專用完整 Chat 網站；文件問答使用 PDFQuickSign 內的 AI API 介面'}
        ocr_site=self.site_url('ocr')
        checks['ocr_site']={'status':'configured' if ocr_site else 'unconfigured',
             'detail':'已設定 OCR 網站（功能仍需驗收）' if ocr_site else '尚未設定 OCR 網站'}
        checks['ocr_local']={'status':'installed' if shutil.which('tesseract') else 'unverified',
             'detail':'發現 Tesseract 指令；請另驗證語言包' if shutil.which('tesseract') else
                      '未在 PATH 發現 Tesseract；Windows 打包路徑與語言包仍待驗證'}
        return {'checks':checks,'notice':'僅做無檔案傳送的連線與能力初檢；不代表完整 AI／OCR／翻譯功能已通過驗收'}

    def _reset_derived_context(self):
        self._chat_ticket+=1
        self._mermaid_ticket+=1
        self._translation_ticket+=1
        self._text_translation_ticket+=1
        self.translation_job=None
        self.text_translation_job=None
        self.text_translation_result=None
        self.chat_preview=None
        self.mermaid_preview=None

    def import_external_pdf(self,blob):
        """Explicitly accept an externally edited unsigned PDF, never overwrite original."""
        if not self.current:raise IntegrationError('請先在工作區開啟原始文件')
        if not blob or len(blob)>MAX_INPUT:raise IntegrationError('PDF 檔案不可為空白或超過 25 MB')
        if not blob.startswith(b'%PDF-'):raise IntegrationError('匯入的文件不是 PDF')
        if self.current.suffix.lower()=='.pdf':
            self._require_pdf(editable=True)
        import pymupdf
        try:
            with pymupdf.open(stream=blob,filetype='pdf') as doc:
                if doc.needs_pass or doc.page_count==0:
                    raise IntegrationError('無法讀取加密或空白 PDF')
        except IntegrationError:raise
        except Exception as exc:raise IntegrationError('PDF 格式損毀或無法讀取') from exc
        # Reuse existing fail-closed cryptographic-signature detection. A blank
        # /Sig field is not equivalent to an actually signed document.
        from pdf_editor_core import assert_unsigned
        candidate=self.root/('external_check_'+secrets.token_hex(6)+'.pdf')
        try:
            candidate.write_bytes(blob)
            try:assert_unsigned(str(candidate))
            except Exception as exc:raise IntegrationError('匯入文件不符合未簽署編輯條件：'+str(exc)) from exc
        finally:
            candidate.unlink(missing_ok=True)
        return self._new_revision(blob,reason='外部完整網頁處理結果已匯入工作副本（仍未簽署）')

    def load_source(self,path,upload_name=None):
        path=Path(path)
        ext=path.suffix.lower()
        if ext not in SUPPORTED:raise IntegrationError('僅接受 PDF、DOC/DOCX、PPTX、XLS/XLSX')
        if not path.is_file() or not 0<path.stat().st_size<=MAX_INPUT:raise IntegrationError('找不到檔案、空白檔或單檔超過 25MB')
        name=(upload_name or path.name)[:140]
        target=self.root/('source_'+secrets.token_hex(6)+ext)
        shutil.copyfile(path,target)
        # The local work area is a per-document staging directory. Previous
        # sources/revisions/artifacts are not accessible after switching files;
        # release them immediately instead of accumulating 25-75 MB per file.
        for stale in self.root.iterdir():
            if stale!=target and stale.is_file():
                try:stale.unlink()
                except OSError:pass
        self.current=target
        self.context_version+=1
        self.original=target
        self.display_name=name
        self.page=0
        self.revisions=[]
        self.artifacts={}
        self._reset_derived_context()
        return self.info()

    def restore_original(self):
        """Revert the in-session working copy; NEVER modify the source file."""
        if not self.original or not self.original.is_file():
            raise IntegrationError('工作區沒有原始文件')
        self.current=self.original
        self.revisions=[]
        self.artifacts={}
        self.page=0
        self.context_version+=1
        self._reset_derived_context()
        return self.info()

    def _require_pdf(self,editable=False):
        if not self.current or self.current.suffix.lower()!='.pdf':
            raise IntegrationError('此功能需要 PDF；Office 原檔翻譯請使用「翻譯」')
        if editable:
            # This function is intentionally imported only on editing operations.
            from pdf_editor_core import assert_unsigned
            assert_unsigned(str(self.current))
        return self.current

    def _page_info(self):
        if not self.current or self.current.suffix.lower()!='.pdf':return 0
        import pymupdf
        with pymupdf.open(self.current) as doc:return len(doc)

    def info(self):
        return {'file':self.display_name if self.current else '',
                'type':self.current.suffix.lower() if self.current else '',
                'pages':self._page_info(), 'page':self.page+1,'revision':self.context_version,
                'has_output':bool(self.revisions), 'settings':self.settings.copy(),
                'signed_policy':'已簽文件不得原文覆寫；所有修改先產生未簽署副本'}

    def page_text(self,page=None):
        current=self._require_pdf()
        import pymupdf
        with pymupdf.open(current) as doc:
            n=self.page if page is None else int(page)
            if not 0<=n<len(doc):raise IntegrationError('頁碼超出範圍')
            self.page=n
            return doc[n].get_text(sort=True)[:80_000]

    def _office_parts(self):
        if not self.current:raise IntegrationError('請先開啟文件')
        ext=self.current.suffix.lower()
        if ext not in ('.docx','.pptx','.xlsx'):
            raise IntegrationError('Office AI 閱讀支援 DOCX／PPTX／XLSX；舊 DOC/XLS 請先轉換')
        import re
        def numeric_key(s):
            return [int(x) if x.isdigit() else x for x in re.split(r'(\d+)',s)]
        try:
            with zipfile.ZipFile(self.current) as z:
                # OOXML ZIP metadata exposes uncompressed sizes without unpacking.
                # Large sharedStrings.xml and many moderate XML parts can otherwise
                # exhaust RAM even though the uploaded ZIP is under 25 MB.
                xml_entries=[i for i in z.infolist() if i.filename.lower().endswith('.xml')]
                if len(xml_entries)>2000 or sum(i.file_size for i in xml_entries)>40_000_000:
                    raise IntegrationError('Office XML 展開後超過安全上限（40 MB）')
                if any(i.file_size>12_000_000 for i in xml_entries):
                    raise IntegrationError('Office 單一 XML 區塊超過安全上限（12 MB）')
                if ext=='.docx':
                    names=[n for n in z.namelist() if n=='word/document.xml']
                elif ext=='.pptx':
                    names=sorted((n for n in z.namelist() if re.fullmatch(r'ppt/slides/slide\d+\.xml',n)),key=numeric_key)
                else:
                    names=sorted((n for n in z.namelist() if re.fullmatch(r'xl/worksheets/sheet\d+\.xml',n)),key=numeric_key)
                if len(names)>200:raise IntegrationError('文件頁數過多')
                shared=[]
                if ext=='.xlsx' and 'xl/sharedStrings.xml' in z.namelist():
                    root=ET.fromstring(z.read('xl/sharedStrings.xml'))
                    shared=[''.join(n.text or '' for n in el.iter() if n.tag.endswith('}t'))
                            for el in root if el.tag.endswith('}si')]
                out=[]
                for name in names:
                    if z.getinfo(name).file_size>12_000_000:raise IntegrationError('XML 區塊過大')
                    root=ET.fromstring(z.read(name))
                    if ext=='.xlsx':
                        cells=[]
                        for c in root.iter():
                            if c.tag.endswith('}c'):
                                value=next((v.text for v in c.iter() if v.tag.endswith('}v')),None)
                                if value is None:
                                    value=''.join(v.text or '' for v in c.iter() if v.tag.endswith('}t'))
                                elif c.attrib.get('t')=='s':
                                    idx=int(value)
                                    value=shared[idx] if 0<=idx<len(shared) else ''
                                if value:cells.append(str(value))
                        text='  '.join(cells)
                    else:
                        text=' '.join(n.text or '' for n in root.iter() if n.tag.endswith('}t'))
                    out.append((name,text[:50000]))
                return out
        except zipfile.BadZipFile as exc:
            raise IntegrationError('Office 文件損毀或格式不正確') from exc

    def document_text(self,max_chars=20_000):
        if self.current and self.current.suffix.lower()!='.pdf':
            parts=[];total=0
            for name,text in self._office_parts():
                piece=f'{name}\n{text}'
                parts.append(piece[:max(0,max_chars-total)])
                total+=len(piece)+2
                if total>=max_chars:break
            return '\n\n'.join(parts)[:max_chars]
        current=self._require_pdf()
        import pymupdf
        parts=[];total=0
        with pymupdf.open(current) as doc:
            for i in range(min(len(doc),200)):
                piece=doc[i].get_text(sort=True)
                parts.append(piece[:max(0,max_chars-total)])
                total+=len(piece)+2
                if total>=max_chars:break
        return '\n\n'.join(parts)[:max_chars]

    def page_png(self,page=None):
        current=self._require_pdf()
        import pymupdf
        with pymupdf.open(current) as doc:
            n=self.page if page is None else int(page)
            if not 0<=n<len(doc):raise IntegrationError('頁碼超出範圍')
            self.page=n
            width,height=doc[n].rect.width,doc[n].rect.height
            if not 0<width<100_000 or not 0<height<100_000:
                raise IntegrationError('PDF 頁面尺寸不合理，拒絕產生過大的預覽')
            scale=min(1.2,(12_000_000/(width*height))**.5)
            pix=doc[n].get_pixmap(matrix=pymupdf.Matrix(scale,scale),alpha=False)
            return pix.tobytes('png')

    def _new_revision(self,data,suffix='.pdf',reason=''):
        if len(data)>MAX_RESPONSE:raise IntegrationError('輸出檔過大')
        path=self.root/(f'revision_{len(self.revisions)+1}_{secrets.token_hex(5)}'+suffix)
        with path.open('xb') as fh:fh.write(data)
        self.revisions.append((path,reason))
        self.current=path
        self.context_version+=1
        self.page=0
        self._reset_derived_context()
        return {'file':path.name, 'reason':reason,'download':f'/api/download?name={path.name}',**self.info()}

    def undo(self):
        if not self.revisions:raise IntegrationError('沒有可復原的工作區修改')
        self.revisions.pop()
        self.current=self.revisions[-1][0] if self.revisions else self.original
        self.context_version+=1
        self.page=0
        self._reset_derived_context()
        return self.info()

    def start_translation(self,language='英文',source='auto',mode='semantic',bilingual=False):
        if not self.current:raise IntegrationError('請先選擇文件')
        base=_validate_url(self.settings['translation_url'])
        if not base:raise IntegrationError('請先在設定填入翻譯服務位址')
        if source not in ('auto','英文','繁體中文','簡體中文','日文','法文') or language not in ('英文','繁體中文','簡體中文','日文','法文'):
            raise IntegrationError('不支援的翻譯語言')
        if mode not in ('layout','semantic','balanced'):raise IntegrationError('不支援的版面模式')
        # Failed retries must never leave an earlier translation available to apply.
        self.translation_job=None
        self._translation_ticket+=1
        ticket,revision=self._translation_ticket,self.context_version
        # Prefer the original Office format. Never convert PPTX/DOCX to PDF first.
        raw=self.current.read_bytes()
        from plugin_library import load_provider
        service=load_provider('translation-provider','service')
        job=service.submit(raw,self.display_name,source,language,mode,bilingual,base,
                           _multipart,_http,IntegrationError)
        if revision!=self.context_version or ticket!=self._translation_ticket:
            raise IntegrationError('文件或翻譯工作已變更，已忽略較舊的工作結果')
        self.translation_job=job
        return {'job':job,'status':'queued'}

    def start_text_translation(self,scope='selection',selection='',source='auto',target='英文'):
        base=_validate_url(self.settings['translation_url'])
        if not base:raise IntegrationError('請先在設定填入翻譯服務位址')
        if scope not in ('selection','page'):raise IntegrationError('僅支援選取文字或本頁')
        if source not in ('auto','英文','繁體中文','簡體中文','日文','法文') or target not in ('英文','繁體中文','簡體中文','日文','法文'):
            raise IntegrationError('不支援的語言')
        text=str(selection).strip() if scope=='selection' else self.page_text()
        if not text:raise IntegrationError('沒有可翻譯的文字；掃描文件請先 OCR')
        if len(text)>200000:raise IntegrationError('文字長度超過翻譯平台限制')
        self.text_translation_job=None
        self.text_translation_result=None
        self._text_translation_ticket+=1
        ticket,revision=self._text_translation_ticket,self.context_version
        result=_json('POST',base+'/markdown/jobs',{'text':text,'source':source,'target':target,
                           'bilingual':False,'order':'original_first'},timeout=35)
        job=result.get('id')
        if not isinstance(job,str) or not job.isalnum() or len(job)>100:
            raise IntegrationError('翻譯平台沒有提供有效文字工作 ID')
        if revision!=self.context_version or ticket!=self._text_translation_ticket:
            raise IntegrationError('文件或文字翻譯已變更，已忽略較舊的工作結果')
        self.text_translation_job=job
        self.text_translation_result=None
        return {'job':job,'status':'queued'}

    def text_translation_status(self):
        if not self.text_translation_job:raise IntegrationError('此文件沒有文字翻譯工作；切換文件或修改內容後需重新翻譯')
        base=_validate_url(self.settings['translation_url'])
        job,revision=self.text_translation_job,self.context_version
        result=_json('GET',base+'/markdown/jobs/'+job,timeout=20)
        if revision!=self.context_version or job!=self.text_translation_job:
            raise IntegrationError('目前文件已變更，文字翻譯結果失效')
        if result.get('status')=='completed':
            answer=result.get('result','')
            if isinstance(answer,str) and answer.strip():
                self.text_translation_result=answer[:12000]
        return result

    def apply_translated_note(self,page=1):
        if not self.text_translation_result:raise IntegrationError('翻譯未完成，尚無可套用譯文')
        self.chat_preview=self.text_translation_result
        return self.chat_apply_note(page)

    def translation_status(self):
        if not self.translation_job:raise IntegrationError('此文件沒有翻譯工作；切換文件或修改內容後需重新翻譯')
        base=_validate_url(self.settings['translation_url'])
        job,revision=self.translation_job,self.context_version
        result=_json('GET',base+'/jobs/'+job,timeout=15)
        if revision!=self.context_version or job!=self.translation_job:
            raise IntegrationError('目前文件已變更，翻譯結果失效')
        return result

    def translation_preview(self,page=0):
        if not self.translation_job:raise IntegrationError('沒有翻譯工作')
        base=_validate_url(self.settings['translation_url'])
        query=urllib.parse.urlencode({'page':int(page),'stage':'result'})
        data,mime,_=_http('GET',base+'/jobs/'+self.translation_job+'/preview?'+query,timeout=45,max_bytes=15_000_000)
        if not data.startswith(b'\x89PNG') or 'image/png' not in mime:raise IntegrationError('翻譯預覽未回傳 PNG')
        return data

    def download_translation(self):
        state=self.translation_status()
        if state.get('status')!='completed':raise IntegrationError('翻譯尚未完成')
        base=_validate_url(self.settings['translation_url'])
        data,mime,headers=_http('GET',base+'/jobs/'+self.translation_job+'/download',timeout=90)
        original_ext=self.original.suffix.lower()
        suffix='.docx' if original_ext=='.doc' else original_ext
        if suffix=='.pdf':
            if not data.startswith(b'%PDF-'):raise IntegrationError('翻譯結果不是 PDF')
            import pymupdf
            try:
                with pymupdf.open(stream=data,filetype='pdf') as doc:
                    if doc.needs_pass or doc.page_count<1:raise IntegrationError('翻譯 PDF 無可讀頁面或已加密')
            except IntegrationError:raise
            except Exception as exc:raise IntegrationError('翻譯 PDF 已損毀') from exc
        if suffix in ('.pptx','.docx','.xlsx'):
            if not zipfile.is_zipfile(io.BytesIO(data)):
                raise IntegrationError('翻譯結果不是有效 Office ZIP 文件')
            with zipfile.ZipFile(io.BytesIO(data)) as archive:
                expected={'.pptx':'ppt/','.docx':'word/','.xlsx':'xl/'}[suffix]
                if not any(name.startswith(expected) and name.endswith('.xml') for name in archive.namelist()):
                    raise IntegrationError('翻譯結果缺少對應 Office 結構')
        # A translated document is a NEW document. Never claim original signature is preserved.
        label='翻譯副本_未簽署' if suffix=='.pdf' else '保留原格式翻譯版本'
        if suffix=='.pdf':return self._new_revision(data,suffix,label)
        filename=self.root/('translated_'+secrets.token_hex(5)+suffix)
        filename.write_bytes(data)
        self.artifacts[filename.name]=filename
        return {'file':filename.name,'download':f'/api/download?name={filename.name}','reason':label,
                'type':suffix,'office':True}

    def mermaid_render(self,text,kind='request'):
        base=_validate_url(self.settings['mermaid_url'])
        if not base:raise IntegrationError('請先在設定填入 Mermaid Studio 位址')
        text=str(text).strip()
        if not 1<=len(text)<=12000:raise IntegrationError('圖表需求文字需在 1～12000 字內')
        if kind not in ('request','code'):raise IntegrationError('圖表來源無效')
        self.mermaid_preview=None
        self._mermaid_ticket+=1
        ticket,revision=self._mermaid_ticket,self.context_version
        body={'format':'png','width':1000,'scale':2,'backgroundColor':'#ffffff',kind:text}
        data,mime,_=_http('POST',base+'/api/render',json.dumps(body,ensure_ascii=False).encode(),
                   {'Content-Type':'application/json'},timeout=110,max_bytes=20_000_000)
        if 'image/png' not in mime or not data.startswith(b'\x89PNG\r\n\x1a\n'):
            raise IntegrationError('Mermaid Studio 未回傳有效 PNG 圖片')
        if revision!=self.context_version or ticket!=self._mermaid_ticket:
            raise IntegrationError('文件或圖表工作已變更，已忽略較舊的渲染結果')
        name='mermaid_'+secrets.token_hex(5)+'.png'
        path=self.root/name;path.write_bytes(data)
        self.mermaid_preview=path
        self.artifacts[name]=path
        return {'preview':'/api/download?name='+name,'file':name,'reason':'預覽生成圖；尚未套用 PDF'}

    def mermaid_insert(self,page=1,width=270,x=65,y=90):
        source=self._require_pdf(editable=True)
        if not self.mermaid_preview:raise IntegrationError('請先產生 Mermaid 圖表並預覽')
        import pymupdf
        with pymupdf.open(source) as doc:
            n=int(page)-1
            if n<0 or n>=len(doc):raise IntegrationError('頁碼超出範圍')
            picture=pymupdf.Pixmap(str(self.mermaid_preview))
            w=float(width);h=w*picture.height/picture.width
            rect=pymupdf.Rect(float(x),float(y),float(x)+w,float(y)+h)
            if w<=20 or w>2000 or not doc[n].rect.contains(rect):
                raise IntegrationError('圖表位置或尺寸超出頁面範圍')
            doc[n].insert_image(rect,filename=str(self.mermaid_preview),overlay=True)
            data=doc.tobytes(garbage=3,deflate=True)
        return self._new_revision(data,reason='插入 Mermaid 圖表（未簽署）')

    def ocr(self,language='eng',engine='local'):
        source=self._require_pdf(editable=True)
        if not language or len(language)>40 or not all(c.isascii() and (c.isalpha() or c in '+-_') for c in language):
            raise IntegrationError('OCR 語言代碼無效')
        # Reuse R18 OCR engine; only selected scanned pages are re-rendered.
        from pdf_editor_core import PdfEditSession
        from pdf_editor_advanced import AdvancedPdfTools
        layout = None
        if engine != 'local':
            from ai_ocr_gateway import analyze
            layout = analyze(source, self.settings['ai_url'], engine)
        session=PdfEditSession(str(source))
        try:
            count=AdvancedPdfTools(session).ocr_scanned_pages(language=language)
            if not count and not layout:return {'pages_recognized':0,'reason':'未辨識到可新增的文字'}
            if not count and layout and not any(page.get_text().strip() for page in session.doc):
                return {'pages_recognized':0,'reason':'AI 解析了版面，但沒有可用的文字層'}
            if layout:
                attachment = 'pdfqs_ocr_layout.json'
                if attachment in session.doc.embfile_names():
                    try: previous=json.loads(session.doc.embfile_get(attachment))
                    except (ValueError, UnicodeError): previous={}
                    if not isinstance(previous, dict) or previous.get('schema') != 'pdfqs-ocr-layout-v1':
                        raise IntegrationError('PDF 已有同名附件，為保護資料不覆寫。')
                    session.doc.embfile_del(attachment)
                session.doc.embfile_add(attachment, json.dumps(layout, ensure_ascii=False).encode('utf-8'),
                                        desc='PDFQuickSign OCR layout regions')
            buf=session.doc.tobytes(garbage=3,deflate=True)
        finally:
            session.close()
        return {'pages_recognized':count, 'engine':engine,
                'layout_regions':sum(len(p['regions']) for p in layout['pages']) if layout else 0,
                **self._new_revision(buf,reason='OCR 文字層副本（未簽署）')}

    def chat(self,question,selection='',scope='page'):
        self.chat_preview=None
        self._chat_ticket+=1
        ticket,revision=self._chat_ticket,self.context_version
        if not self.current:raise IntegrationError('請先在文件工作區開啟文件')
        base=_validate_url(self.settings['ai_url'])
        if not base:raise IntegrationError('請先設定 AI PC 的 OpenAI-compatible API 位址')
        if not question or len(question)>5000:raise IntegrationError('問題不可空白或超過 5000 字')
        if scope=='selection' and not str(selection).strip():raise IntegrationError('請先在文件文字中選取一段文字')
        if scope not in ('selection','page','document'):raise IntegrationError('AI Chat 文件範圍無效')
        source_text=(str(selection) if scope=='selection' else
                     self.page_text() if scope=='page' and self.current.suffix.lower()=='.pdf' else
                     self.document_text(max_chars=20001))
        truncated=len(source_text)>20000
        text=source_text[:20000]
        if not text.strip():raise IntegrationError('文件沒有可讀取文字；掃描 PDF 請先執行 OCR')
        from plugin_library import load_provider
        service=load_provider('chat-provider','service')
        answer=service.ask(base,self.settings['ai_model'],question,text,truncated,_json,IntegrationError)
        if revision!=self.context_version or ticket!=self._chat_ticket:
            raise IntegrationError('文件或 AI 問題已變更，較舊的回答不再套用')
        self.chat_preview=answer[:12000]
        return {'answer':self.chat_preview,'applied':False,'truncated':truncated,
                'notice':'AI 回答僅供預覽，未修改文件'+('；本次僅讀取前 20,000 字' if truncated else '')}

    def chat_apply_note(self,page=1):
        source=self._require_pdf(editable=True)
        if not self.chat_preview:raise IntegrationError('尚未產生可套用的 AI 結果')
        import pymupdf
        with pymupdf.open(source) as doc:
            n=int(page)-1
            if not 0<=n<len(doc):raise IntegrationError('頁碼超出範圍')
            # Note is deliberately a PDF annotation, never an unsafe in-place rewrite.
            note=doc[n].add_text_annot(pymupdf.Point(32,32),self.chat_preview)
            note.set_info(title='PDFQuickSign AI Chat',content=self.chat_preview)
            note.update()
            data=doc.tobytes(garbage=3,deflate=True)
        return self._new_revision(data,reason='人工確認加入 AI 註解（未簽署，可復原）')

    def file_bytes(self,name):
        path=self.root/Path(name).name
        if (not name or Path(name).name!=name or path.resolve().parent!=self.root.resolve()
            or not path.is_file() or path!=self.current and path not in self.artifacts.values()):
            raise IntegrationError('下載檔案不屬於目前工作區')
        return path.read_bytes(),path.suffix.lower()

    def handoff_pdf(self):
        source=self._require_pdf()
        if not self.handoff:raise IntegrationError('此視窗未連結 PDFQuickSign 主視窗；請下載副本')
        if source==self.original and not self.revisions:
            raise IntegrationError('尚無新編輯結果，無須送回簽署')
        target=self.handoff
        if target.exists() or target.with_suffix('.ready').exists():raise IntegrationError('主程式尚未接收上一份文件')
        target.parent.mkdir(parents=True,exist_ok=True)
        with target.open('xb') as fh:
            with source.open('rb') as src:shutil.copyfileobj(src,fh)
        target.with_suffix('.ready').write_text('ready',encoding='ascii')
        return {'success':True,'reason':'已送回主視窗，仍須本人使用憑證正式簽署'}

    def close(self):
        self.temp.cleanup()


class WorkspaceServer(ThreadingHTTPServer):
    daemon_threads=True
    allow_reuse_address=False
    def __init__(self,workspace):
        super().__init__(('127.0.0.1',0), WorkspaceHandler)
        self.workspace=workspace
        self.token=secrets.token_urlsafe(24)
        self.busy=threading.Lock()


class WorkspaceHandler(BaseHTTPRequestHandler):
    server:WorkspaceServer
    def log_message(self,*args):pass
    def _allowed(self):
        req_host=self.headers.get('Host','').split(':')[0].lower()
        parsed=urllib.parse.urlsplit(self.path)
        qs=urllib.parse.parse_qs(parsed.query)
        return (req_host in ('127.0.0.1','localhost') and
                (self.headers.get('X-Workspace-Token')==self.server.token or
                qs.get('token',[''])[0]==self.server.token))

    def _send(self,raw,mime='application/json',code=200,name=None):
        self.send_response(code)
        self.send_header('Content-Type',mime)
        self.send_header('Content-Length',str(len(raw)))
        self.send_header('Cache-Control','no-store')
        self.send_header('X-Content-Type-Options','nosniff')
        self.send_header('X-Frame-Options','DENY')
        self.send_header('Referrer-Policy','no-referrer')
        if name:self.send_header('Content-Disposition',f'attachment; filename="{name}"')
        self.end_headers()
        self.wfile.write(raw)

    def _reply(self,result,code=200):
        self._send(json.dumps(result,ensure_ascii=False).encode('utf-8'),code=code)

    def _body(self,max_size=100_000):
        length=int(self.headers.get('Content-Length','-1'))
        if length<0 or length>max_size:raise IntegrationError('請求資料超過限制')
        return self.rfile.read(length)

    def do_GET(self):
        try:
            if not self._allowed():return self._reply({'error':'無權限'},403)
            route=urllib.parse.urlsplit(self.path).path
            qs=urllib.parse.parse_qs(urllib.parse.urlsplit(self.path).query)
            w=self.server.workspace
            if route=='/':
                from document_workspace_ui import HTML
                return self._send(HTML.encode('utf-8'),'text/html; charset=utf-8')
            if route=='/api/info':return self._reply(w.info())
            if route=='/api/sites':return self._reply({'sites':w.full_sites()})
            if route=='/api/current/download':
                if not w.current:raise IntegrationError('目前沒有已開啟文件')
                ext=w.current.suffix.lower()
                mime={'.pdf':'application/pdf','.docx':'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                      '.pptx':'application/vnd.openxmlformats-officedocument.presentationml.presentation',
                      '.xlsx':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}.get(ext,'application/octet-stream')
                return self._send(w.current.read_bytes(),mime,name='workspace_document'+ext)
            if route=='/api/page-text':return self._reply({'text':w.page_text(int(qs.get('page',['1'])[0])-1) if w.current and w.current.suffix.lower()=='.pdf' else w.document_text()})
            if route=='/api/page':return self._send(w.page_png(int(qs.get('page',['1'])[0])-1),'image/png')
            if route=='/api/translate/status':return self._reply(w.translation_status())
            if route=='/api/translate/text/status':return self._reply(w.text_translation_status())
            if route=='/api/translate/preview':return self._send(w.translation_preview(int(qs.get('page',['0'])[0])),'image/png')
            if route=='/api/download':
                raw,ext=w.file_bytes(qs.get('name',[''])[0]);mime={'.pdf':'application/pdf','.png':'image/png',
                  '.pptx':'application/vnd.openxmlformats-officedocument.presentationml.presentation',
                  '.docx':'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                  '.xlsx':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}.get(ext,'application/octet-stream')
                return self._send(raw,mime,name=qs.get('name',[''])[0])
            return self._reply({'error':'找不到功能'},404)
        except Exception as exc:return self._reply({'error':str(exc)},422)

    def do_POST(self):
        if not self._allowed():return self._reply({'error':'無權限'},403)
        route=urllib.parse.urlsplit(self.path).path
        try:
            if route=='/api/integrations/check':
                # Read-only service preflight should not block document changes.
                return self._reply(self.server.workspace.check_integrations())
            # Network-bound AI, Mermaid, translation calls must not hold the
            # write lock for 35-110 seconds; users must be able to switch files.
            # Each operation verifies its document revision before committing.
            if route in ('/api/chat','/api/mermaid/render',
                         '/api/translate/start','/api/translate/text/start'):
                value=json.loads(self._body())
                if not isinstance(value,dict):raise IntegrationError('參數格式錯誤')
                w=self.server.workspace
                if route=='/api/chat':result=w.chat(value.get('question',''),value.get('selection',''),value.get('scope','page'))
                elif route=='/api/mermaid/render':result=w.mermaid_render(value.get('text',''),value.get('kind','request'))
                elif route=='/api/translate/start':result=w.start_translation(value.get('target','英文'),value.get('source','auto'),value.get('mode','semantic'),value.get('bilingual',False))
                else:result=w.start_text_translation(value.get('scope','selection'),value.get('selection',''),value.get('source','auto'),value.get('target','英文'))
                return self._reply(result)
            # Serialize operations that mutate workspace current/revisions/job.
            if not self.server.busy.acquire(timeout=1):return self._reply({'error':'上一項操作仍在進行'},409)
            try:
                w=self.server.workspace
                if route=='/api/external/import':
                    return self._reply(w.import_external_pdf(self._body(MAX_INPUT)))
                if route=='/api/external/open':
                    value=json.loads(self._body())
                    if not isinstance(value,dict):raise IntegrationError('參數格式錯誤')
                    return self._reply(_open_full_site_browser(w,value.get('service')))
                if route=='/api/upload':
                    name=urllib.parse.unquote(self.headers.get('X-File-Name','')).strip()
                    if not name or Path(name).name!=name or Path(name).suffix.lower() not in SUPPORTED:
                        raise IntegrationError('檔案名稱或格式不支援')
                    blob=self._body(MAX_INPUT)
                    if not blob:raise IntegrationError('檔案不可為空白')
                    path=w.root/('upload_'+secrets.token_hex(4)+Path(name).suffix.lower())
                    path.write_bytes(blob)
                    return self._reply(w.load_source(path,name))
                value=json.loads(self._body())
                if not isinstance(value,dict):raise IntegrationError('參數格式錯誤')
                if route=='/api/settings':result=w.update_settings(value)
                elif route=='/api/translate/start':result=w.start_translation(value.get('target','英文'),value.get('source','auto'),value.get('mode','semantic'),value.get('bilingual',False))
                elif route=='/api/translate/download':result=w.download_translation()
                elif route=='/api/translate/text/start':result=w.start_text_translation(value.get('scope','selection'),value.get('selection',''),value.get('source','auto'),value.get('target','英文'))
                elif route=='/api/translate/text/apply':result=w.apply_translated_note(value.get('page',1))
                elif route=='/api/mermaid/render':result=w.mermaid_render(value.get('text',''),value.get('kind','request'))
                elif route=='/api/mermaid/insert':result=w.mermaid_insert(value.get('page',1),value.get('width',270),value.get('x',65),value.get('y',90))
                elif route=='/api/ocr':result=w.ocr(value.get('language','eng'))
                elif route=='/api/chat':result=w.chat(value.get('question',''),value.get('selection',''),value.get('scope','page'))
                elif route=='/api/chat/apply':result=w.chat_apply_note(value.get('page',1))
                elif route=='/api/restore-original':result=w.restore_original()
                elif route=='/api/undo':result=w.undo()
                elif route=='/api/handoff':result=w.handoff_pdf()
                else:return self._reply({'error':'找不到功能'},404)
                return self._reply(result)
            finally:self.server.busy.release()
        except Exception as exc:return self._reply({'error':str(exc)},422)


def _open_full_site_browser(workspace,service):
    """Fallback only: trusted user click opens a full Edge app window, not an API proxy."""
    url=workspace.site_url(service)
    if not url:raise IntegrationError('請先在服務設定中填入完整網站網址')
    edge=None
    if os.name=='nt':
        for root in (os.environ.get('PROGRAMFILES(X86)'),os.environ.get('PROGRAMFILES')):
            if root:
                candidate=Path(root)/'Microsoft'/'Edge'/'Application'/'msedge.exe'
                if candidate.is_file():edge=str(candidate);break
    if edge:
        subprocess.Popen([edge,'--app='+url],close_fds=True)
    else:
        import webbrowser
        if not webbrowser.open_new(url):raise IntegrationError('無法開啟完整網站視窗')
    return {'opened':True,'mode':'external-browser'}


class FullSiteBridge:
    """Privileged only in the local workspace shell; never attached to remote pages."""
    def __init__(self,workspace,webview_module):
        self.workspace=workspace
        self.webview=webview_module

    def close_workspace(self):
        """Return to the still-running parent Tk window in embedded WebView2."""
        try:
            windows=self.webview.windows
            if windows:windows[0].destroy()
            return {'closed':True}
        except Exception as exc:
            return {'closed':False,'reason':str(exc)[:150]}

    def open_site(self,service):
        url=self.workspace.site_url(service)
        if not url:raise IntegrationError('請先在服務設定中填入完整網站網址')
        title={'translation':'完整翻譯平台','ocr':'完整 OCR 平台',
               'mermaid':'Mermaid Studio','chat':'完整 AI Chat 平台'}[service]
        self.webview.create_window('PDFQuickSign｜'+title,url,width=1440,height=900,
                                   min_size=(1024,650))
        return {'opened':True,'mode':'webview2'}


def main_cli(source=None,handoff=None,settings_file=None,open_ui=True):
    # Always run as a separate optional process: main Tk app RAM stays small.
    workspace=Workspace(source,handoff,settings_file)
    server=WorkspaceServer(workspace)
    thread=threading.Thread(target=server.serve_forever,daemon=True)
    thread.start()
    url=f'http://127.0.0.1:{server.server_port}/?token='+urllib.parse.quote(server.token)
    try:
        if not open_ui:
            return server,workspace,url
        try:
            import webview
        except ImportError:
            webview=None
        launched=False
        if webview is not None:
            webview.create_window('PDFQuickSign｜文件工作區',url,width=1440,height=920,min_size=(960,600),
                                  js_api=FullSiteBridge(workspace,webview))
            try:
                webview.start(gui='edgechromium' if os.name=='nt' else None)
                launched=True
            except Exception:
                launched=False
        if not launched:
            # Windows fallback: an Edge 'app' window without extra toolbars.
            # True embedded WebView2 requires optional pywebview at build time.
            edge=None
            if os.name=='nt':
                for root in (os.environ.get('PROGRAMFILES(X86)'),os.environ.get('PROGRAMFILES')):
                    if root:
                        candidate=Path(root)/'Microsoft'/'Edge'/'Application'/'msedge.exe'
                        if candidate.is_file():
                            edge=str(candidate)
                            break
            if edge:
                subprocess.Popen([edge,'--app='+url],close_fds=True)
            else:
                import webbrowser
                webbrowser.open(url)
            # The browser is independent of Tk. Keep the local bridge alive
            # long enough to receive explicit actions; no background polling.
            threading.Event().wait(1800)
    finally:
        server.shutdown()
        server.server_close()
        workspace.close()


if __name__=='__main__':
    import argparse
    parser=argparse.ArgumentParser()
    parser.add_argument('--source')
    parser.add_argument('--handoff')
    args=parser.parse_args()
    main_cli(args.source,args.handoff)
