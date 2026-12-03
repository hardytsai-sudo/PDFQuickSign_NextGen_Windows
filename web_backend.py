"""PDFQuickSign NextGen — Complete Feature-Parity Local Backend API Server."""
from __future__ import annotations

import base64
import csv
import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import io
import json
import logging
import mimetypes
import os
from pathlib import Path
import platform
import shutil
import subprocess
import tempfile
import threading
import urllib.error
import urllib.parse
import urllib.request
import uuid

from PIL import Image, ImageDraw, ImageFont

def _pymupdf():
    import pymupdf
    return pymupdf

APP_ROOT = Path(__file__).resolve().parent
WEB_UI_DIR = APP_ROOT / 'web_ui'
PLUGINS_DIR = APP_ROOT / 'plugins'
IS_WINDOWS = (os.name == 'nt')
OFFICE_EXTS = {'.docx', '.xlsx', '.pptx'}

CONFIG_DIR = Path(os.getenv('APPDATA') or os.path.expanduser('~')) / 'PDFQuickSign_NextGen'
CONFIG_FILE = CONFIG_DIR / 'settings.json'


def default_settings() -> dict:
    return {
        'output_dir': str(Path.home() / 'Documents' / '已簽名PDF'),
        'export_dpi': 300,
        'autosave_enabled': True,
        'theme': 'light',
        'active_profile': '橫簽',
        'profiles': {
            '橫簽': {'signature_png_b64': '', 'rotation': 0, 'width_pct': 22, 'date_dx': 0, 'date_dy': 4, 'date_enabled': True},
            '直簽': {'signature_png_b64': '', 'rotation': 90, 'width_pct': 12, 'date_dx': 0, 'date_dy': 4, 'date_enabled': True},
        },
        'signature_png_b64': '',
        'date_enabled': True,
        'date_auto': True,
        'date_value': datetime.date.today().strftime('%Y/%m/%d'),
        'ai_url': '',
        'ai_model': 'local-auto',
        'ocr_engine': 'local',
        'mermaid_url': 'http://127.0.0.1:5380',
        'mermaid_scale': 3,
        'default_zoom': 1.25,
        'ui_scale': 100,
        'stamp_sizes': {
            'image': {'w': 0.22, 'h': 0.08},
            'round': {'w': 0.14, 'h': 0.10},
            'round_date': {'w': 0.15, 'h': 0.11},
            'rect': {'w': 0.20, 'h': 0.08},
            'text': {'w': 0.18, 'h': 0.06},
            'check': {'w': 0.06, 'h': 0.05},
            'cross': {'w': 0.06, 'h': 0.05},
        },
        'stamp_presets': {
            'image': {'text': '', 'color': '#202020', 'date_enabled': True, 'date_dx': 0, 'date_dy': 4},
            'round': {'text': '核准', 'color': '#B3262D', 'date_enabled': False, 'date_dx': 0, 'date_dy': 4},
            'round_date': {'text': '簽署確認', 'color': '#B3262D', 'date_enabled': True, 'date_dx': 0, 'date_dy': 0},
            'rect': {'text': '核准章', 'color': '#B3262D', 'date_enabled': True, 'date_dx': 0, 'date_dy': 4},
            'text': {'text': '已審閱', 'color': '#172B46', 'date_enabled': True, 'date_dx': 0, 'date_dy': 4},
            'check': {'text': '', 'color': '#167A4B', 'date_enabled': False, 'date_dx': 0, 'date_dy': 4},
            'cross': {'text': '', 'color': '#B3262D', 'date_enabled': False, 'date_dx': 0, 'date_dy': 4},
        },
    }


class AppState:
    def __init__(self):
        self.lock = threading.RLock()
        self.tempdir = tempfile.TemporaryDirectory(prefix='pdfqs_nextgen_')
        self.docs: dict[str, dict] = {}
        self.editor_sessions: dict[str, object] = {}  # doc_id -> PdfEditSession
        self.outlook_session: dict | None = None
        self.settings = self._load_settings()

    def _load_settings(self) -> dict:
        base = default_settings()
        if CONFIG_FILE.is_file():
            try:
                saved = json.loads(CONFIG_FILE.read_text(encoding='utf-8'))
                if isinstance(saved, dict):
                    base.update(saved)
            except (OSError, ValueError):
                pass
        if not isinstance(base.get('profiles'), dict) or not base['profiles']:
            base['profiles'] = default_settings()['profiles']
        return base

    def save_settings(self, updates: dict) -> dict:
        with self.lock:
            for k, v in (updates or {}).items():
                if k in self.settings:
                    self.settings[k] = v
            CONFIG_DIR.mkdir(parents=True, exist_ok=True)
            tmp = CONFIG_FILE.with_suffix('.tmp')
            tmp.write_text(json.dumps(self.settings, ensure_ascii=False, indent=2), encoding='utf-8')
            os.replace(tmp, CONFIG_FILE)
            return dict(self.settings)

    # ------------------------------------------------------------------ Documents (PDF & Office)

    def open_file_bytes(self, filename: str, raw_bytes: bytes, origin_path: str | None = None) -> dict:
        safe_name = Path(filename or 'document.pdf').name
        ext = Path(safe_name).suffix.lower()
        doc_id = uuid.uuid4().hex[:12]
        local_path = Path(self.tempdir.name) / f'{doc_id}_{safe_name}'
        local_path.write_bytes(raw_bytes)

        if ext in OFFICE_EXTS:
            with self.lock:
                self.docs[doc_id] = {
                    'id': doc_id, 'kind': 'office', 'name': safe_name,
                    'path': str(local_path), 'origin_path': origin_path or str(local_path),
                    'doc': None, 'stamps': {}, 'saved_path': None,
                }
                return self.doc_summary(doc_id)

        if ext != '.pdf':
            safe_name += '.pdf'
            local_path = Path(self.tempdir.name) / f'{doc_id}_{safe_name}'
            local_path.write_bytes(raw_bytes)

        pdf = _pymupdf().open(str(local_path))
        if pdf.needs_pass:
            pdf.close()
            raise ValueError('PDF 已加密，請先解除密碼。')
        if len(pdf) == 0:
            pdf.close()
            raise ValueError('PDF 沒有頁面。')
        with self.lock:
            self.docs[doc_id] = {
                'id': doc_id, 'kind': 'pdf', 'name': safe_name,
                'path': str(local_path), 'origin_path': origin_path or str(local_path),
                'doc': pdf, 'stamps': {}, 'saved_path': None,
            }
            return self.doc_summary(doc_id)

    def open_file_path(self, path: str) -> dict:
        src = Path(path).expanduser().resolve()
        if not src.is_file():
            raise FileNotFoundError(f'找不到檔案：{src}')
        return self.open_file_bytes(src.name, src.read_bytes(), origin_path=str(src))

    def new_blank_pdf(self, name: str = '未命名.pdf') -> dict:
        doc = _pymupdf().open()
        try:
            doc.new_page(width=595, height=842)
            raw = doc.tobytes(garbage=3, deflate=True)
        finally:
            doc.close()
        return self.open_file_bytes(name, raw)

    def doc_summary(self, doc_id: str) -> dict:
        item = self.docs[doc_id]
        if item['kind'] == 'office':
            return {
                'id': doc_id, 'kind': 'office', 'name': item['name'],
                'path': item['origin_path'], 'page_count': 0, 'pages': [],
                'stamps': {}, 'saved_path': item['saved_path'],
            }
        pdf = item['doc']
        pages = [
            {'index': i, 'width': round(pdf[i].rect.width, 1),
             'height': round(pdf[i].rect.height, 1), 'rotation': pdf[i].rotation}
            for i in range(len(pdf))
        ]
        return {
            'id': doc_id, 'kind': 'pdf', 'name': item['name'],
            'path': item['origin_path'], 'page_count': len(pdf), 'pages': pages,
            'stamps': {str(k): v for k, v in item['stamps'].items()},
            'saved_path': item['saved_path'],
        }

    def close_doc(self, doc_id: str) -> None:
        with self.lock:
            sess = self.editor_sessions.pop(doc_id, None)
            if sess is not None:
                try:
                    sess.close()
                except Exception:
                    pass
            item = self.docs.pop(doc_id, None)
            if item and item['doc'] is not None:
                try:
                    item['doc'].close()
                except Exception:
                    pass

    def _reload_doc_from_bytes(self, doc_id: str, raw: bytes) -> dict:
        item = self.docs[doc_id]
        new_path = Path(self.tempdir.name) / f'{doc_id}_{uuid.uuid4().hex[:6]}.pdf'
        new_path.write_bytes(raw)
        new_pdf = _pymupdf().open(str(new_path))
        old_pdf = item['doc']
        item['doc'] = new_pdf
        item['path'] = str(new_path)
        item['stamps'] = {}
        if old_pdf is not None:
            try:
                old_pdf.close()
            except Exception:
                pass
        return self.doc_summary(doc_id)

    # ------------------------------------------------------------------ Page Operations & Organizer

    def rotate_page(self, doc_id: str, page_idx: int, degrees: int) -> dict:
        with self.lock:
            item = self.docs[doc_id]
            page = item['doc'][page_idx]
            page.set_rotation((page.rotation + int(degrees)) % 360)
            return self.doc_summary(doc_id)

    def move_page(self, doc_id: str, from_idx: int, to_idx: int) -> dict:
        with self.lock:
            item = self.docs[doc_id]
            pdf = item['doc']
            n = len(pdf)
            if not (0 <= from_idx < n and 0 <= to_idx < n):
                raise ValueError('頁碼超出範圍')
            if from_idx == to_idx:
                return self.doc_summary(doc_id)
            order = list(range(n))
            moved = order.pop(from_idx)
            order.insert(to_idx, moved)
            pdf.select(order)
            return self._reload_doc_from_bytes(doc_id, pdf.tobytes(garbage=3, deflate=True))

    def transfer_page(self, src_id: str, dst_id: str, src_page: int, dst_index: int, cut: bool = False) -> dict:
        with self.lock:
            src_item = self.docs[src_id]
            dst_item = self.docs[dst_id]
            spdf, dpdf = src_item['doc'], dst_item['doc']
            if not 0 <= src_page < len(spdf):
                raise ValueError('來源頁碼無效')
            if cut and len(spdf) <= 1:
                raise ValueError('來源 PDF 至少需保留一頁')
            pos = max(0, min(int(dst_index), len(dpdf)))
            dpdf.insert_pdf(spdf, from_page=src_page, to_page=src_page, start_at=pos)
            dst_summary = self._reload_doc_from_bytes(dst_id, dpdf.tobytes(garbage=3, deflate=True))
            if cut:
                spdf.delete_page(src_page)
                src_summary = self._reload_doc_from_bytes(src_id, spdf.tobytes(garbage=3, deflate=True))
            else:
                src_summary = self.doc_summary(src_id)
            return {'ok': True, 'src_doc': src_summary, 'dst_doc': dst_summary}

    def insert_blank_page(self, doc_id: str, index: int) -> dict:
        with self.lock:
            pdf = self.docs[doc_id]['doc']
            ref = pdf[min(max(0, index), len(pdf) - 1)].rect
            pdf.new_page(pno=max(0, min(int(index), len(pdf))), width=ref.width, height=ref.height)
            return self._reload_doc_from_bytes(doc_id, pdf.tobytes(garbage=3, deflate=True))

    def delete_page(self, doc_id: str, page_idx: int) -> dict:
        with self.lock:
            pdf = self.docs[doc_id]['doc']
            if len(pdf) <= 1:
                raise ValueError('不可刪除最後一頁')
            pdf.delete_page(int(page_idx))
            return self._reload_doc_from_bytes(doc_id, pdf.tobytes(garbage=3, deflate=True))

    def merge_pdf_bytes(self, doc_id: str, other_bytes: bytes) -> dict:
        with self.lock:
            pdf = self.docs[doc_id]['doc']
            with _pymupdf().open(stream=other_bytes, filetype='pdf') as other:
                pdf.insert_pdf(other)
            return self._reload_doc_from_bytes(doc_id, pdf.tobytes(garbage=3, deflate=True))

    def extract_pages(self, doc_id: str, start_page: int, end_page: int) -> dict:
        with self.lock:
            item = self.docs[doc_id]
            pdf = item['doc']
            s, e = int(start_page), int(end_page)
            if not (0 <= s <= e < len(pdf)):
                raise ValueError('擷取頁碼範圍無效')
            out = _pymupdf().open()
            try:
                out.insert_pdf(pdf, from_page=s, to_page=e)
                raw = out.tobytes(garbage=3, deflate=True)
            finally:
                out.close()
        name = f"{Path(item['name']).stem}_p{s+1}-{e+1}.pdf"
        return self.open_file_bytes(name, raw)

    def export_pages_png(self, doc_id: str, dpi: int = 150) -> dict:
        with self.lock:
            item = self.docs[doc_id]
            pdf = item['doc']
            folder = Path(self.settings.get('output_dir') or (Path.home() / 'Documents' / '已簽名PDF')).expanduser()
            out_dir = folder / f"{Path(item['name']).stem}_PNG_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}"
            out_dir.mkdir(parents=True, exist_ok=True)
            scale = max(72, min(300, int(dpi))) / 72.0
            files = []
            for i in range(len(pdf)):
                pix = pdf[i].get_pixmap(matrix=_pymupdf().Matrix(scale, scale), alpha=False)
                fp = out_dir / f'page_{i+1:03d}.png'
                pix.save(str(fp))
                files.append(str(fp))
            return {'ok': True, 'folder': str(out_dir), 'count': len(files)}

    def optimize_pdf(self, doc_id: str) -> dict:
        with self.lock:
            item = self.docs[doc_id]
            folder = Path(self.settings.get('output_dir') or (Path.home() / 'Documents' / '已簽名PDF')).expanduser()
            folder.mkdir(parents=True, exist_ok=True)
            out = folder / f"{Path(item['name']).stem}_最佳化_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
            item['doc'].save(str(out), garbage=4, deflate=True, deflate_images=True, deflate_fonts=True)
            return {'ok': True, 'path': str(out)}

    def encrypt_pdf(self, doc_id: str, user_pw: str, owner_pw: str) -> dict:
        if not user_pw or not owner_pw:
            raise ValueError('請輸入開啟密碼與擁有者密碼')
        with self.lock:
            item = self.docs[doc_id]
            folder = Path(self.settings.get('output_dir') or (Path.home() / 'Documents' / '已簽名PDF')).expanduser()
            folder.mkdir(parents=True, exist_ok=True)
            out = folder / f"{Path(item['name']).stem}_加密_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
            p = _pymupdf()
            item['doc'].save(
                str(out), garbage=3, deflate=True,
                encryption=p.PDF_ENCRYPT_AES_256, user_pw=user_pw, owner_pw=owner_pw,
                permissions=p.PDF_PERM_PRINT,
            )
            return {'ok': True, 'path': str(out)}

    # ------------------------------------------------------------------ PDF Editor (pdf_editor_core / advanced)

    def _get_editor(self, doc_id: str):
        if doc_id not in self.editor_sessions:
            from pdf_editor_core import PdfEditSession
            self.editor_sessions[doc_id] = PdfEditSession(self.docs[doc_id]['path'])
        return self.editor_sessions[doc_id]

    def _sync_from_editor(self, doc_id: str) -> dict:
        sess = self._get_editor(doc_id)
        return self._reload_doc_from_bytes(doc_id, sess.doc.tobytes(garbage=3, deflate=True))

    def editor_objects(self, doc_id: str, page_idx: int) -> dict:
        with self.lock:
            sess = self._get_editor(doc_id)
            objs = sess.editable_objects(int(page_idx))
            return {'ok': True, 'objects': objs}

    def editor_replace_text(self, doc_id: str, page_idx: int, span: dict, new_text: str,
                            fontsize: float | None = None, color: str | None = None,
                            bold: bool = False, italic: bool = False) -> dict:
        with self.lock:
            sess = self._get_editor(doc_id)
            sess.replace_span(int(page_idx), span, new_text, fontsize=fontsize, color=color, bold=bold, italic=italic)
            return {'ok': True, 'doc': self._sync_from_editor(doc_id)}

    def editor_add_text(self, doc_id: str, page_idx: int, x: float, y: float, text: str,
                        fontsize: float = 13, color: str = '#172B46', bold: bool = False, italic: bool = False) -> dict:
        with self.lock:
            sess = self._get_editor(doc_id)
            sess.insert_text(int(page_idx), x, y, text, fontsize=fontsize, color=color, bold=bold, italic=italic)
            return {'ok': True, 'doc': self._sync_from_editor(doc_id)}

    def editor_annotate(self, doc_id: str, page_idx: int, kind: str, rect: list, color: str = '#FFDF55', text: str = '') -> dict:
        with self.lock:
            sess = self._get_editor(doc_id)
            from pdf_editor_advanced import AdvancedPdfTools
            tools = AdvancedPdfTools(sess)
            if kind == 'note':
                tools.add_note(int(page_idx), float(rect[0]), float(rect[1]), text or '註解')
            elif kind in ('rect', 'circle', 'line', 'arrow'):
                tools.shape(int(page_idx), tuple(float(v) for v in rect), kind=kind, color=color)
            else:
                tools.annotate_text(int(page_idx), [{'kind': 'text', 'rect': tuple(float(v) for v in rect)}], kind=kind, color=color)
            return {'ok': True, 'doc': self._sync_from_editor(doc_id)}

    def editor_find_replace(self, doc_id: str, search: str, replacement: str) -> dict:
        with self.lock:
            sess = self._get_editor(doc_id)
            from pdf_editor_advanced import AdvancedPdfTools
            count = AdvancedPdfTools(sess).replace_all(search, replacement)
            return {'ok': True, 'count': count, 'doc': self._sync_from_editor(doc_id)}

    def editor_transform(self, doc_id: str, page_idx: int, selections: list, dx: float = 0, dy: float = 0, scale: float = 1.0) -> dict:
        with self.lock:
            sess = self._get_editor(doc_id)
            sess.transform_objects(int(page_idx), selections, dx=float(dx), dy=float(dy), scale=float(scale))
            return {'ok': True, 'doc': self._sync_from_editor(doc_id)}

    def editor_delete(self, doc_id: str, page_idx: int, selections: list) -> dict:
        with self.lock:
            sess = self._get_editor(doc_id)
            sess.delete_objects(int(page_idx), selections)
            return {'ok': True, 'doc': self._sync_from_editor(doc_id)}

    def editor_reformat(self, doc_id: str, page_idx: int, spans: list, color: str | None = None,
                        bold: bool = False, italic: bool = False, fontsize: float | None = None) -> dict:
        with self.lock:
            sess = self._get_editor(doc_id)
            sess.reformat_spans(int(page_idx), spans, color=color, bold=bool(bold), italic=bool(italic), fontsize=fontsize)
            return {'ok': True, 'doc': self._sync_from_editor(doc_id)}

    def editor_crop_region(self, doc_id: str, page_idx: int, rect: list, dpi: int = 220) -> dict:
        with self.lock:
            page = self.docs[doc_id]['doc'][int(page_idx)]
            p = _pymupdf()
            r = p.Rect(float(rect[0]), float(rect[1]), float(rect[2]), float(rect[3]))
            if r.width < 4 or r.height < 4:
                raise ValueError('框選範圍太小，請重新拖曳選取。')
            scale = max(1.0, min(4.0, float(dpi) / 72.0))
            pix = page.get_pixmap(matrix=p.Matrix(scale, scale), clip=r, colorspace=p.csRGB, alpha=False)
            b64 = base64.b64encode(pix.tobytes('png')).decode('ascii')
            return {'ok': True, 'data_b64': b64, 'width_pt': round(r.width, 1), 'height_pt': round(r.height, 1)}

    def editor_insert_image(self, doc_id: str, page_idx: int, x: float, y: float, width: float, data_b64: str) -> dict:
        with self.lock:
            sess = self._get_editor(doc_id)
            tmp_img = Path(self.tempdir.name) / f'ed_img_{uuid.uuid4().hex[:8]}.png'
            tmp_img.write_bytes(base64.b64decode(data_b64))
            try:
                sess.insert_image(int(page_idx), float(x), float(y), str(tmp_img), width=float(width))
            finally:
                tmp_img.unlink(missing_ok=True)
            return {'ok': True, 'doc': self._sync_from_editor(doc_id)}

    def editor_undo_redo(self, doc_id: str, redo: bool = False) -> dict:
        with self.lock:
            sess = self._get_editor(doc_id)
            ok = sess.redo() if redo else sess.undo()
            return {'ok': True, 'changed': ok, 'doc': self._sync_from_editor(doc_id)}

    # ------------------------------------------------------------------ Signing, Stamps, Audit

    def set_stamps(self, doc_id: str, page_idx: int, stamps: list) -> dict:
        with self.lock:
            self.docs[doc_id]['stamps'][int(page_idx)] = list(stamps or [])
            return self.doc_summary(doc_id)

    def render_page_png(self, doc_id: str, page_idx: int, scale: float = 1.5) -> bytes:
        with self.lock:
            page = self.docs[doc_id]['doc'][page_idx]
            scale = max(0.3, min(3.5, float(scale)))
            pix = page.get_pixmap(matrix=_pymupdf().Matrix(scale, scale), colorspace=_pymupdf().csRGB, alpha=False)
            return pix.tobytes('png')

    def _font(self, size: int):
        candidates = (
            ['C:/Windows/Fonts/msjh.ttc', 'C:/Windows/Fonts/msyh.ttc', 'C:/Windows/Fonts/arial.ttf']
            if IS_WINDOWS else
            ['/System/Library/Fonts/PingFang.ttc', '/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc',
             '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf']
        )
        for path in candidates:
            try:
                return ImageFont.truetype(path, max(8, int(size)))
            except OSError:
                pass
        return ImageFont.load_default()

    def _make_stamp_rgba(self, stamp: dict, target_w: int, target_h: int) -> Image.Image:
        kind = stamp.get('kind', 'image')
        color = str(stamp.get('color') or '#B3262D')
        text = str(stamp.get('text') or '').strip()
        if kind == 'image':
            prof_name = stamp.get('profile') or self.settings.get('active_profile', '橫簽')
            prof = (self.settings.get('profiles') or {}).get(prof_name, {})
            b64 = str(stamp.get('image_b64') or prof.get('signature_png_b64') or self.settings.get('signature_png_b64') or '')
            if ',' in b64:
                b64 = b64.split(',', 1)[1]
            if b64:
                raw = base64.b64decode(b64)
                with Image.open(io.BytesIO(raw)) as src:
                    im = src.convert('RGBA')
                    rot = int(stamp.get('rotation', prof.get('rotation', 0)))
                    if rot:
                        im = im.rotate(-rot, expand=True)
                    return im.resize((target_w, target_h), Image.Resampling.LANCZOS)
        canvas = Image.new('RGBA', (max(20, target_w), max(20, target_h)), (0, 0, 0, 0))
        d = ImageDraw.Draw(canvas)
        w, h = canvas.size
        lw = max(2, round(min(w, h) * 0.04))
        if kind in ('round', 'round_date'):
            d.ellipse((lw, lw, w - lw, h - lw), outline=color, width=lw)
            d.ellipse((lw * 2, lw * 2, w - lw * 2, h - lw * 2), outline=color, width=max(1, lw // 2))
            font = self._font(max(10, round(h * 0.22)))
            lbl = text or '簽署確認'
            if kind == 'round_date':
                d.line((w * 0.14, h * 0.4, w * 0.86, h * 0.4), fill=color, width=max(1, lw // 2))
                d.line((w * 0.14, h * 0.64, w * 0.86, h * 0.64), fill=color, width=max(1, lw // 2))
                d.text((w * 0.5, h * 0.25), lbl, fill=color, font=font, anchor='mm')
                dt_txt = str(stamp.get('date_text') or datetime.date.today().strftime('%Y/%m/%d'))
                d.text((w * 0.5, h * 0.52), dt_txt, fill=color, font=self._font(max(9, round(h * 0.16))), anchor='mm')
            else:
                d.text((w * 0.5, h * 0.5), lbl, fill=color, font=font, anchor='mm')
        elif kind == 'rect':
            d.rounded_rectangle((lw, lw, w - lw, h - lw), radius=max(4, lw * 2), outline=color, width=lw)
            d.text((w * 0.5, h * 0.5), text or '核准章', fill=color, font=self._font(max(10, round(h * 0.36))), anchor='mm')
        elif kind == 'check':
            d.line([(w * 0.15, h * 0.52), (w * 0.40, h * 0.78), (w * 0.85, h * 0.22)],
                   fill=color or '#167A4B', width=max(4, round(min(w, h) * 0.12)), joint='curve')
        elif kind == 'cross':
            cw = max(4, round(min(w, h) * 0.12))
            d.line([(w * 0.2, h * 0.2), (w * 0.8, h * 0.8)], fill=color, width=cw)
            d.line([(w * 0.8, h * 0.2), (w * 0.2, h * 0.8)], fill=color, width=cw)
        else:
            d.text((w * 0.5, h * 0.5), text or '簽署', fill=color, font=self._font(max(11, round(h * 0.45))), anchor='mm')
        return canvas

    def save_flattened_pdf(self, doc_id: str, output_dir: str | None = None) -> Path:
        with self.lock:
            item = self.docs[doc_id]
            src_pdf = item['doc']
            dpi = int(self.settings.get('export_dpi') or 300)
            scale = dpi / 72.0
            folder = Path(output_dir or self.settings.get('output_dir') or (Path.home() / 'Documents' / '已簽名PDF')).expanduser()
            folder.mkdir(parents=True, exist_ok=True)
            stem = Path(item['name']).stem
            stamp_str = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
            has_stamps = any(item['stamps'].values())
            out_path = folder / f"{stem}_{'已簽名' if has_stamps else '已編輯'}_{stamp_str}.pdf"

            result = _pymupdf().open()
            try:
                for i in range(len(src_pdf)):
                    page = src_pdf[i]
                    page_stamps = item['stamps'].get(i) or []
                    if not page_stamps:
                        result.insert_pdf(src_pdf, from_page=i, to_page=i)
                    else:
                        pix = page.get_pixmap(matrix=_pymupdf().Matrix(scale, scale), colorspace=_pymupdf().csRGB, alpha=False)
                        img = Image.frombytes('RGB', (pix.width, pix.height), pix.samples)
                        draw = ImageDraw.Draw(img)
                        for st in page_stamps:
                            sx = float(st.get('x', 0.1)) * img.width
                            sy = float(st.get('y', 0.1)) * img.height
                            sw = max(20, round(float(st.get('w', 0.2)) * img.width))
                            sh = max(20, round(float(st.get('h', 0.08)) * img.height))
                            overlay = self._make_stamp_rgba(st, sw, sh)
                            img.paste(overlay, (round(sx), round(sy)), overlay)
                            if st.get('date_enabled') and st.get('kind') != 'round_date':
                                dt_txt = str(st.get('date_text') or datetime.date.today().strftime('%Y/%m/%d'))
                                dfont = self._font(max(10, round(sh * 0.28)))
                                dx = float(st.get('date_dx', 0)) * (scale / 1.5)
                                dy = float(st.get('date_dy', 4)) * (scale / 1.5)
                                draw.text((round(sx + dx), round(sy + sh + dy)), dt_txt,
                                          fill=str(st.get('color') or '#202020'), font=dfont)
                        buf = io.BytesIO()
                        img.save(buf, format='PNG')
                        new_p = result.new_page(width=page.rect.width, height=page.rect.height)
                        new_p.insert_image(new_p.rect, stream=buf.getvalue())
                result.save(str(out_path), garbage=4, deflate=True)
            finally:
                result.close()
            item['saved_path'] = str(out_path)
            return out_path

    def stage_signoff(self, doc_id: str, action: str = '已審閱並確認簽名') -> dict:
        if not IS_WINDOWS:
            raise RuntimeError('階段簽署留證（Windows 身分權杖）僅支援 Windows。')
        saved = self.save_flattened_pdf(doc_id)
        from audit_evidence import windows_logon_identity
        from signoff_v2 import create_signed_pdf
        identity = windows_logon_identity()
        orig = self.docs[doc_id]['path']
        out_path, method = create_signed_pdf(str(saved), orig, str(saved.parent), identity=identity, action=action)
        new_doc = self.open_file_path(out_path)
        return {'ok': True, 'path': out_path, 'method': method, 'doc': new_doc}

    def seal_with_windows_ca(self, doc_id: str, reason: str = 'PDFQuickSign 數位簽章') -> dict:
        if not IS_WINDOWS:
            raise RuntimeError('Windows 個人 CA 數位簽章僅支援 Windows 系統。')
        helper = APP_ROOT / 'signing' / 'PDFQuickSign.CertificateCms.exe'
        if not helper.is_file():
            ps1 = APP_ROOT / 'Build_Windows_Helper.ps1'
            if ps1.is_file():
                subprocess.run(['powershell.exe', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(ps1)], check=False)
        if not helper.is_file():
            raise RuntimeError('缺少 Windows 憑證簽章元件 (signing\PDFQuickSign.CertificateCms.exe)，請先執行 Build_Windows_Helper.ps1。')
        saved = self.save_flattened_pdf(doc_id)
        from adobe_signature import count_adobe_signatures, seal_for_adobe
        from audit_evidence import windows_logon_identity
        from certificate_gateway import WindowsCertificateBackend
        identity = windows_logon_identity()
        backend = WindowsCertificateBackend()
        out_path = seal_for_adobe(str(saved), str(saved.parent), identity=identity, action=reason, ca_backend=backend)
        sig_count = count_adobe_signatures(str(out_path))
        new_doc = self.open_file_path(str(out_path))
        return {'ok': True, 'path': str(out_path), 'sig_count': sig_count, 'doc': new_doc}

    def verify_audit_evidence(self, doc_id: str) -> dict:
        path = self.docs[doc_id]['path']
        from signoff_v2 import has_v2_evidence, verify_evidence_pdf
        from adobe_signature import count_adobe_signatures, inspect_adobe_signature
        from parallel_merge import is_parallel, inspect_parallel
        res = {'ok': True, 'adobe_signatures': count_adobe_signatures(path)}
        if is_parallel(path):
            res['parallel'] = inspect_parallel(path)
        if has_v2_evidence(path):
            res['v2'] = verify_evidence_pdf(path)
        if res['adobe_signatures']:
            res['adobe'] = inspect_adobe_signature(path)
        return res

    def merge_parallel_signoffs(self, paths: list[str]) -> dict:
        from parallel_merge import merge_parallel
        out_dir = self.settings.get('output_dir') or str(Path.home() / 'Documents' / '已簽名PDF')
        merged = merge_parallel(paths, out_dir)
        return {'ok': True, 'path': merged, 'doc': self.open_file_path(merged)}

    def ca_status(self) -> dict:
        if not IS_WINDOWS:
            return {'ok': True, 'supported': False, 'eligibility': {'status': 'unsupported', 'message': '僅支援 Windows'}}
        from certificate_gateway import WindowsCertificateBackend
        backend = WindowsCertificateBackend()
        elig = backend.eligibility()
        try:
            summary = backend.diagnostic_summary()
        except Exception as exc:
            summary = str(exc)
        return {'ok': True, 'supported': True, 'eligibility': elig, 'summary': summary}

    def ca_enroll(self, template: str | None = None) -> dict:
        if not IS_WINDOWS:
            raise RuntimeError('AD CS 憑證申請僅支援 Windows 系統。')
        from certificate_gateway import WindowsCertificateBackend
        return {'ok': True, 'result': WindowsCertificateBackend().enroll_current_user(template=template or None)}

    # ------------------------------------------------------------------ OCR, AI Chat, Folder Audit

    def run_ocr(self, doc_id: str, engine: str = 'local', language: str = 'chi_tra+eng') -> dict:
        with self.lock:
            item = self.docs[doc_id]
            src_path, name = item['path'], item['name']
        from pdf_editor_advanced import bundled_tessdata
        tess = bundled_tessdata()
        if tess is None and engine == 'local':
            raise RuntimeError('找不到隨程式附帶的繁中／英文 OCR 語言包 (assets\\tessdata)，請確認已完整解壓縮。')
        from document_workspace import Workspace
        ws = Workspace(src_path)
        try:
            if self.settings.get('ai_url'):
                ws.update_settings({'ai_url': self.settings['ai_url'], 'ocr_engine': engine})
            res = ws.ocr(language=language, engine=engine)
            if not res.get('pages_recognized') and not res.get('layout_regions'):
                return {'ok': True, 'doc': None, 'pages_recognized': 0, 'engine': engine,
                        'message': res.get('reason') or '未辨識到可新增的文字（文件可能已有文字層）。'}
            new_doc = self.open_file_bytes(f"{Path(name).stem}_OCR.pdf", Path(ws.current).read_bytes())
            return {'ok': True, 'doc': new_doc, 'pages_recognized': res.get('pages_recognized', 0), 'engine': engine}
        finally:
            ws.close()

    def ask_ai_chat(self, doc_id: str | None, question: str, selection: str = '') -> dict:
        base = str(self.settings.get('ai_url') or '').strip().rstrip('/')
        if not base:
            raise ValueError('請先至「系統設定」填入外部 AI API 位址。')
        context = selection.strip()
        if not context and doc_id and doc_id in self.docs and self.docs[doc_id]['doc'] is not None:
            pdf = self.docs[doc_id]['doc']
            context = '\n\n'.join(pdf[i].get_text('text') for i in range(min(len(pdf), 15)))[:18000]
        payload = {
            'model': self.settings.get('ai_model') or 'local-auto',
            'messages': [
                {'role': 'system', 'content': '你是專業的文件助理，請依據提供的文件內容以繁體中文簡明回答問題。'},
                {'role': 'user', 'content': f'文件內容：\n{context}\n\n問題：{question}'},
            ],
            'temperature': 0.2, 'stream': False,
        }
        req = urllib.request.Request(
            base + ('/chat/completions' if base.endswith('/v1') else '/v1/chat/completions'),
            data=json.dumps(payload, ensure_ascii=False).encode('utf-8'),
            headers={'Content-Type': 'application/json',
                     'Authorization': 'Bearer ' + os.environ.get('PDFQUICKSIGN_AI_API_KEY', 'local')},
            method='POST',
        )
        with urllib.request.urlopen(req, timeout=120) as resp:
            data = json.loads(resp.read().decode('utf-8'))
        answer = data['choices'][0]['message']['content']
        return {'ok': True, 'answer': answer}

    def scan_audit_folder(self, folder: str, recursive: bool = False) -> dict:
        target = Path(folder).expanduser().resolve()
        if not target.is_dir():
            raise ValueError(f'找不到資料夾：{folder}')
        from pdf_signature_explorer import inspect_file, ALLOWED_TYPES
        rows = []
        dirs = [target]
        while dirs and len(rows) < 1000:
            cur = dirs.pop(0)
            try:
                entries = sorted(os.scandir(cur), key=lambda e: e.name.lower())
            except OSError:
                continue
            for entry in entries:
                if entry.is_symlink():
                    continue
                p = Path(entry.path)
                if entry.is_dir(follow_symlinks=False):
                    if recursive:
                        dirs.append(p)
                    continue
                if p.suffix.lower() in ALLOWED_TYPES:
                    rows.append(inspect_file(p))
        return {'ok': True, 'folder': str(target), 'count': len(rows), 'rows': rows}

    def export_audit_csv(self, rows: list[dict]) -> bytes:
        from pdf_signature_explorer import _csv_cell
        buf = io.StringIO()
        cols = [('name', '檔名'), ('path', '完整路徑'), ('status', '簽署狀態'),
                ('signers', '簽署人'), ('signed_at', '簽署時間'), ('count', '簽章數量'),
                ('verification', '驗證狀態'), ('modified', '檔案修改時間')]
        w = csv.writer(buf)
        w.writerow([lbl for _, lbl in cols])
        for r in rows:
            w.writerow([_csv_cell(r.get(k, '')) for k, _ in cols])
        return ('\ufeff' + buf.getvalue()).encode('utf-8')

    # ------------------------------------------------------------------ Office & Outlook

    def open_office_native(self, doc_id: str) -> dict:
        path = self.docs[doc_id]['origin_path']
        if IS_WINDOWS:
            os.startfile(path)
        else:
            subprocess.Popen(['open' if platform.system() == 'Darwin' else 'xdg-open', path])
        return {'ok': True, 'path': path}

    def sign_office_native(self, doc_id: str) -> dict:
        if not IS_WINDOWS:
            raise RuntimeError('Office 原生數位簽章僅支援 Windows。')
        from office_native import sign_office_file
        src = self.docs[doc_id]['origin_path']
        out_dir = self.settings.get('output_dir') or str(Path(src).parent)
        res = sign_office_file(src, out_dir)
        new_doc = self.open_file_path(res['path'])
        return {'ok': True, 'result': res, 'doc': new_doc}

    def import_outlook_job_file(self, job_file: str) -> dict:
        if not IS_WINDOWS:
            raise RuntimeError('Outlook 工作匯入僅支援 Windows。')
        from outlook_bridge import read_outlook_job, get_mail, save_mail_documents
        entry_id, store_id = read_outlook_job(job_file)
        mail = get_mail(entry_id, store_id)
        paths = save_mail_documents(mail, self.tempdir.name)
        opened = [self.open_file_path(p) for p in paths]
        self.outlook_session = {'entry_id': entry_id, 'store_id': store_id, 'originals': paths}
        return {'ok': True, 'docs': opened}

    def outlook_import_selected(self) -> dict:
        if not IS_WINDOWS:
            raise RuntimeError('傳統 Outlook 匯入僅支援 Windows 系統。')
        from outlook_import import get_selected_mail
        from outlook_bridge import save_mail_documents
        mail = get_selected_mail()
        entry_id, store_id = str(mail.EntryID), str(mail.Parent.StoreID)
        paths = save_mail_documents(mail, self.tempdir.name)
        opened = [self.open_file_path(p) for p in paths]
        if not opened:
            raise RuntimeError('選取的 Outlook 郵件中沒有 PDF 或 Office 附件。')
        self.outlook_session = {'entry_id': entry_id, 'store_id': store_id, 'originals': paths}
        return {'ok': True, 'docs': opened}

    def outlook_reply(self, doc_ids: list[str], reply_all: bool = False, unsigned_original: bool = False) -> dict:
        if not IS_WINDOWS or not self.outlook_session:
            raise RuntimeError('尚未從傳統 Outlook 匯入郵件，無法建立回覆草稿。')
        from outlook_bridge import create_reply_draft
        if unsigned_original:
            attachments = [p for p in self.outlook_session['originals'] if os.path.isfile(p)]
        else:
            attachments = []
            for did in doc_ids:
                item = self.docs.get(did)
                if item:
                    attachments.append(item['saved_path'] or item['path'])
        create_reply_draft(self.outlook_session['entry_id'], self.outlook_session['store_id'],
                           attachments, reply_all=reply_all)
        return {'ok': True, 'count': len(attachments)}

    def outlook_addin_action(self, action: str) -> dict:
        if not IS_WINDOWS:
            return {'ok': True, 'message': '傳統 Outlook 增益集僅支援 Windows。'}
        import outlook_integration as oi
        if action == 'status':
            return {'ok': True, 'message': oi.status()}
        if action == 'enable':
            return {'ok': True, 'message': oi.enable()}
        if action == 'disable':
            return {'ok': True, 'message': oi.disable()}
        if action == 'diagnostic':
            return {'ok': True, 'message': oi.read_diagnostic(2600)}
        raise ValueError('未知的 Outlook 增益集操作')

    # ------------------------------------------------------------------ Plugin Manager

    def list_plugins(self) -> dict:
        PLUGINS_DIR.mkdir(parents=True, exist_ok=True)
        from plugin_host import discover_plugins, disabled_plugins
        specs, errors = discover_plugins(PLUGINS_DIR)
        try:
            disabled = disabled_plugins()
        except Exception:
            disabled = frozenset()
        items = [
            {'id': s.id, 'name': s.name, 'version': s.version,
             'enabled': s.id not in disabled, 'mode': getattr(s.runtime, 'mode', 'host')}
            for s in specs
        ]
        return {'ok': True, 'root': str(PLUGINS_DIR), 'plugins': items, 'errors': errors}

    def install_plugin_zip_b64(self, filename: str, data_b64: str) -> dict:
        PLUGINS_DIR.mkdir(parents=True, exist_ok=True)
        from plugin_host import install_plugin
        tmp_zip = Path(self.tempdir.name) / f'plugin_{uuid.uuid4().hex[:8]}.zip'
        tmp_zip.write_bytes(base64.b64decode(data_b64))
        try:
            dest = install_plugin(tmp_zip, PLUGINS_DIR, confirm=lambda _info: True)
            return {'ok': True, 'installed': str(dest)}
        finally:
            tmp_zip.unlink(missing_ok=True)

    def toggle_plugin(self, plugin_id: str, enabled: bool) -> dict:
        from plugin_host import set_plugin_enabled
        set_plugin_enabled(plugin_id, bool(enabled))
        return self.list_plugins()

    def remove_plugin_by_id(self, plugin_id: str) -> dict:
        from plugin_host import remove_plugin
        res = remove_plugin(PLUGINS_DIR, plugin_id, confirm=lambda _info: True)
        return {'ok': True, 'removed': res['id'], 'backup': str(res['backup'])}

    def open_plugins_folder(self) -> dict:
        PLUGINS_DIR.mkdir(parents=True, exist_ok=True)
        if IS_WINDOWS:
            os.startfile(str(PLUGINS_DIR))
        return {'ok': True, 'path': str(PLUGINS_DIR)}

    def cleanup(self):
        with self.lock:
            for s in self.editor_sessions.values():
                try:
                    s.close()
                except Exception:
                    pass
            self.editor_sessions.clear()
            for item in self.docs.values():
                if item['doc'] is not None:
                    try:
                        item['doc'].close()
                    except Exception:
                        pass
            self.docs.clear()
        try:
            self.tempdir.cleanup()
        except OSError:
            pass


def start_backend_server(state: AppState, host: str = '127.0.0.1', port: int = 0) -> tuple[ThreadingHTTPServer, str]:
    class Handler(BaseHTTPRequestHandler):
        def log_message(self, fmt, *args):
            return

        def _send_json(self, code: int, obj: dict):
            raw = json.dumps(obj, ensure_ascii=False).encode('utf-8')
            self.send_response(code)
            self.send_header('Content-Type', 'application/json; charset=utf-8')
            self.send_header('Content-Length', str(len(raw)))
            self.end_headers()
            self.wfile.write(raw)

        def _read_json(self) -> dict:
            length = int(self.headers.get('Content-Length', '0') or '0')
            if length <= 0:
                return {}
            return json.loads(self.rfile.read(min(length, 80 * 1024 * 1024)).decode('utf-8'))

        def do_GET(self):
            parsed = urllib.parse.urlsplit(self.path)
            path, qs = parsed.path, urllib.parse.parse_qs(parsed.query)
            if path == '/api/health':
                return self._send_json(200, {'ok': True, 'platform': platform.system(), 'is_windows': IS_WINDOWS})
            if path == '/api/settings':
                return self._send_json(200, {'ok': True, 'settings': state.settings})
            if path == '/api/docs':
                with state.lock:
                    return self._send_json(200, {'ok': True, 'docs': [state.doc_summary(d) for d in state.docs]})
            if path == '/api/plugins':
                return self._send_json(200, state.list_plugins())
            if path == '/api/ca/status':
                try:
                    return self._send_json(200, state.ca_status())
                except Exception as exc:
                    return self._send_json(500, {'ok': False, 'error': str(exc)})
            if path == '/api/outlook/addin/status':
                return self._send_json(200, state.outlook_addin_action('status'))
            if path.startswith('/api/doc/') and '/page/' in path:
                parts = path.strip('/').split('/')
                if len(parts) == 5:
                    try:
                        png = state.render_page_png(parts[2], int(parts[4]), float(qs.get('scale', ['1.5'])[0]))
                        self.send_response(200)
                        self.send_header('Content-Type', 'image/png')
                        self.send_header('Cache-Control', 'no-store')
                        self.send_header('Content-Length', str(len(png)))
                        self.end_headers()
                        self.wfile.write(png)
                        return
                    except Exception as exc:
                        return self._send_json(404, {'ok': False, 'error': str(exc)})

            rel = 'index.html' if path in ('/', '') else path.lstrip('/')
            target = (WEB_UI_DIR / rel).resolve()
            if not target.is_relative_to(WEB_UI_DIR.resolve()) or not target.is_file():
                self.send_error(404)
                return
            ctype = mimetypes.guess_type(str(target))[0] or 'application/octet-stream'
            if ctype.startswith('text/') or ctype == 'application/javascript':
                ctype += '; charset=utf-8'
            data = target.read_bytes()
            self.send_response(200)
            self.send_header('Content-Type', ctype)
            self.send_header('Content-Length', str(len(data)))
            self.end_headers()
            self.wfile.write(data)

        def do_POST(self):
            path = urllib.parse.urlsplit(self.path).path
            try:
                body = self._read_json()
                if path == '/api/settings':
                    return self._send_json(200, {'ok': True, 'settings': state.save_settings(body)})
                if path == '/api/doc/upload':
                    return self._send_json(200, {'ok': True, 'doc': state.open_file_bytes(body.get('filename', 'doc.pdf'), base64.b64decode(body['data_b64']))})
                if path == '/api/doc/open_path':
                    return self._send_json(200, {'ok': True, 'doc': state.open_file_path(body['path'])})
                if path == '/api/doc/new_blank':
                    return self._send_json(200, {'ok': True, 'doc': state.new_blank_pdf(body.get('name', '未命名.pdf'))})
                if path == '/api/doc/transfer_page':
                    return self._send_json(200, state.transfer_page(body['src_id'], body['dst_id'], int(body['src_page']), int(body['dst_index']), bool(body.get('cut'))))
                if path == '/api/doc/from_image':
                    raw = base64.b64decode(body['data_b64'])
                    with Image.open(io.BytesIO(raw)) as im:
                        w_px, h_px = im.size
                        buf = io.BytesIO()
                        im.convert('RGB').save(buf, format='PNG')
                        png_bytes = buf.getvalue()
                    ratio = w_px / max(1, h_px)
                    pw, ph = (842.0, 595.0) if ratio >= 1.15 else (595.0, 842.0)
                    doc = _pymupdf().open()
                    try:
                        pg = doc.new_page(width=pw, height=ph)
                        pg.insert_image(_pymupdf().Rect(28, 28, pw - 28, ph - 28), stream=png_bytes, keep_proportion=True)
                        pdf_bytes = doc.tobytes(garbage=3, deflate=True)
                    finally:
                        doc.close()
                    return self._send_json(200, {'ok': True, 'doc': state.open_file_bytes(body.get('filename', 'diagram.pdf'), pdf_bytes)})
                if path == '/api/mermaid/render_to_pdf':
                    code = str(body.get('code') or '').strip()
                    req_txt = str(body.get('request') or '').strip()
                    base = str(body.get('studio_url') or state.settings.get('mermaid_url') or '').strip().rstrip('/')
                    if not base:
                        raise ValueError('尚未設定 Mermaid Studio 服務網址。')
                    payload = {'format': 'png', 'scale': int(state.settings.get('mermaid_scale') or 3), 'backgroundColor': '#ffffff'}
                    payload['code' if code else 'request'] = code or req_txt
                    req = urllib.request.Request(base + '/api/render', data=json.dumps(payload, ensure_ascii=False).encode('utf-8'),
                                                 headers={'Content-Type': 'application/json'}, method='POST')
                    with urllib.request.urlopen(req, timeout=90) as resp:
                        png_bytes = resp.read()
                    with Image.open(io.BytesIO(png_bytes)) as im:
                        w_px, h_px = im.size
                    ratio = w_px / max(1, h_px)
                    pw, ph = (842.0, 595.0) if ratio >= 1.15 else (595.0, 842.0)
                    doc = _pymupdf().open()
                    try:
                        pg = doc.new_page(width=pw, height=ph)
                        pg.insert_image(_pymupdf().Rect(28, 28, pw - 28, ph - 28), stream=png_bytes, keep_proportion=True)
                        pdf_bytes = doc.tobytes(garbage=3, deflate=True)
                    finally:
                        doc.close()
                    return self._send_json(200, {'ok': True, 'doc': state.open_file_bytes('MermaidStudio.pdf', pdf_bytes)})
                if path == '/api/audit/scan':
                    return self._send_json(200, state.scan_audit_folder(str(body.get('folder') or ''), bool(body.get('recursive'))))
                if path == '/api/audit/csv':
                    csv_bytes = state.export_audit_csv(body.get('rows') or [])
                    self.send_response(200)
                    self.send_header('Content-Type', 'text/csv; charset=utf-8')
                    self.send_header('Content-Disposition', 'attachment; filename="signature_audit.csv"')
                    self.send_header('Content-Length', str(len(csv_bytes)))
                    self.end_headers()
                    self.wfile.write(csv_bytes)
                    return
                if path == '/api/ca/enroll':
                    return self._send_json(200, state.ca_enroll(body.get('template')))
                if path == '/api/parallel/merge':
                    return self._send_json(200, state.merge_parallel_signoffs(body.get('paths') or []))
                if path == '/api/ai/chat':
                    return self._send_json(200, state.ask_ai_chat(body.get('doc_id'), str(body.get('question') or ''), str(body.get('selection') or '')))
                if path == '/api/outlook/import':
                    return self._send_json(200, state.outlook_import_selected())
                if path == '/api/outlook/reply':
                    return self._send_json(200, state.outlook_reply(body.get('doc_ids') or [], bool(body.get('reply_all')), bool(body.get('unsigned_original'))))
                if path.startswith('/api/outlook/addin/'):
                    return self._send_json(200, state.outlook_addin_action(path.rsplit('/', 1)[-1]))
                if path == '/api/plugins/install_zip':
                    return self._send_json(200, state.install_plugin_zip_b64(body.get('filename', 'plugin.zip'), body['data_b64']))
                if path == '/api/plugins/toggle':
                    return self._send_json(200, state.toggle_plugin(body['id'], bool(body['enabled'])))
                if path == '/api/plugins/remove':
                    return self._send_json(200, state.remove_plugin_by_id(body['id']))
                if path == '/api/plugins/open_folder':
                    return self._send_json(200, state.open_plugins_folder())

                parts = path.strip('/').split('/')
                if len(parts) >= 4 and parts[0] == 'api' and parts[1] == 'doc':
                    doc_id, action = parts[2], parts[3]
                    if action == 'rotate':
                        return self._send_json(200, {'ok': True, 'doc': state.rotate_page(doc_id, int(body.get('page', 0)), int(body.get('degrees', 90)))})
                    if action == 'move_page':
                        return self._send_json(200, {'ok': True, 'doc': state.move_page(doc_id, int(body['from_idx']), int(body['to_idx']))})
                    if action == 'insert_blank':
                        return self._send_json(200, {'ok': True, 'doc': state.insert_blank_page(doc_id, int(body.get('index', 0)))})
                    if action == 'delete_page':
                        return self._send_json(200, {'ok': True, 'doc': state.delete_page(doc_id, int(body['page']))})
                    if action == 'merge':
                        return self._send_json(200, {'ok': True, 'doc': state.merge_pdf_bytes(doc_id, base64.b64decode(body['data_b64']))})
                    if action == 'extract':
                        return self._send_json(200, {'ok': True, 'doc': state.extract_pages(doc_id, int(body['start']), int(body['end']))})
                    if action == 'export_pngs':
                        return self._send_json(200, state.export_pages_png(doc_id, int(body.get('dpi', 150))))
                    if action == 'optimize':
                        return self._send_json(200, state.optimize_pdf(doc_id))
                    if action == 'encrypt':
                        return self._send_json(200, state.encrypt_pdf(doc_id, body.get('user_pw', ''), body.get('owner_pw', '')))
                    if action == 'stamps':
                        return self._send_json(200, {'ok': True, 'doc': state.set_stamps(doc_id, int(body.get('page', 0)), body.get('stamps', []))})
                    if action == 'save':
                        return self._send_json(200, {'ok': True, 'path': str(state.save_flattened_pdf(doc_id, body.get('output_dir')))})
                    if action == 'stage_signoff':
                        return self._send_json(200, state.stage_signoff(doc_id, str(body.get('action') or '已審閱並確認簽名')))
                    if action == 'seal':
                        return self._send_json(200, state.seal_with_windows_ca(doc_id, str(body.get('reason') or 'PDFQuickSign 數位簽章')))
                    if action == 'verify_audit':
                        return self._send_json(200, state.verify_audit_evidence(doc_id))
                    if action == 'ocr':
                        return self._send_json(200, state.run_ocr(doc_id, str(body.get('engine') or 'local'), str(body.get('language') or 'chi_tra+eng')))
                    if action == 'office_open':
                        return self._send_json(200, state.open_office_native(doc_id))
                    if action == 'office_sign':
                        return self._send_json(200, state.sign_office_native(doc_id))
                    if action == 'close':
                        state.close_doc(doc_id)
                        return self._send_json(200, {'ok': True})
                    if action == 'editor' and len(parts) == 5:
                        sub = parts[4]
                        if sub == 'objects':
                            return self._send_json(200, state.editor_objects(doc_id, int(body.get('page', 0))))
                        if sub == 'replace_text':
                            return self._send_json(200, state.editor_replace_text(doc_id, int(body['page']), body['span'], body['new_text'], body.get('fontsize'), body.get('color'), bool(body.get('bold')), bool(body.get('italic'))))
                        if sub == 'add_text':
                            return self._send_json(200, state.editor_add_text(doc_id, int(body['page']), float(body['x']), float(body['y']), body['text'], float(body.get('fontsize', 13)), body.get('color', '#172B46'), bool(body.get('bold')), bool(body.get('italic'))))
                        if sub == 'annotate':
                            return self._send_json(200, state.editor_annotate(doc_id, int(body['page']), body['kind'], body['rect'], body.get('color', '#FFDF55'), body.get('text', '')))
                        if sub == 'find_replace':
                            return self._send_json(200, state.editor_find_replace(doc_id, body['search'], body['replacement']))
                        if sub == 'transform':
                            return self._send_json(200, state.editor_transform(doc_id, int(body['page']), body['selections'], float(body.get('dx', 0)), float(body.get('dy', 0)), float(body.get('scale', 1.0))))
                        if sub == 'delete':
                            return self._send_json(200, state.editor_delete(doc_id, int(body['page']), body['selections']))
                        if sub == 'reformat':
                            return self._send_json(200, state.editor_reformat(doc_id, int(body['page']), body['spans'], body.get('color'), bool(body.get('bold')), bool(body.get('italic')), body.get('fontsize')))
                        if sub == 'crop_region':
                            return self._send_json(200, state.editor_crop_region(doc_id, int(body['page']), body['rect'], int(body.get('dpi', 220))))
                        if sub == 'insert_image':
                            return self._send_json(200, state.editor_insert_image(doc_id, int(body['page']), float(body['x']), float(body['y']), float(body.get('width', 160)), body['data_b64']))
                        if sub == 'undo':
                            return self._send_json(200, state.editor_undo_redo(doc_id, redo=False))
                        if sub == 'redo':
                            return self._send_json(200, state.editor_undo_redo(doc_id, redo=True))

                return self._send_json(404, {'ok': False, 'error': 'Unknown endpoint'})
            except Exception as exc:
                logging.exception('API error on %s', path)
                return self._send_json(500, {'ok': False, 'error': str(exc)})

    server = ThreadingHTTPServer((host, port), Handler)
    port_num = server.server_address[1]
    threading.Thread(target=server.serve_forever, daemon=True).start()
    return server, f'http://{host}:{port_num}/'
