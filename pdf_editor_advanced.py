"""On-demand PDF editing tools for PDFQuickSign R18.

Never signs PDFs. Operations call PdfEditSession._edit for undo and leave
original documents unchanged. Optional third-party programs are loaded/started
only by the corresponding user command.
"""
from __future__ import annotations

import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path


def bundled_tessdata():
    base = Path(sys.executable if getattr(sys, 'frozen', False) else __file__).resolve().parent
    path = base / 'assets' / 'tessdata'
    return str(path) if all((path / (name + '.traineddata')).is_file()
                            for name in ('chi_tra', 'chi_tra_vert', 'eng')) else None


def _p():
    import pymupdf
    return pymupdf


def rgb(hex_color):
    """Hex CSS color -> normalized PDF RGB."""
    if isinstance(hex_color, (tuple, list)):
        c = tuple(float(n) for n in hex_color)
        if len(c) != 3 or any(not 0 <= n <= 1 for n in c):
            raise ValueError('RGB 顏色格式不正確')
        return c
    color = str(hex_color).lstrip('#')
    if not re.fullmatch(r'[0-9a-fA-F]{6}', color):
        raise ValueError('請選擇有效的六位數色碼')
    return tuple(int(color[i:i+2], 16) / 255 for i in (0, 2, 4))


def _box(page, rect):
    p = _p()
    r = p.Rect(rect)
    if r.is_infinite or r.is_empty or r.width < 2 or r.height < 2:
        raise ValueError('選取區域太小')
    if r.x0 < 0 or r.y0 < 0 or r.x1 > page.rect.width or r.y1 > page.rect.height:
        raise ValueError('物件超出頁面')
    return r


class AdvancedPdfTools:
    def __init__(self, session):
        self.s = session

    def _page(self, page_index):
        return self.s._page_for_content(page_index)

    @staticmethod
    def _annot_by_xref(page, xref):
        for annotation in page.annots() or ():
            if annotation.xref == int(xref):
                return annotation
        raise ValueError('註解已變更，請重新選取')

    def annotate_text(self, page_index, spans, kind='highlight', color='#FFDF55'):
        """Editable native PDF text markup annotations; no page flattening."""
        if kind not in {'highlight', 'underline', 'strikeout', 'squiggly'}:
            raise ValueError('不支援此文字註記')
        if not spans:
            raise ValueError('請先選取 PDF 文字')
        p = _p()
        rects = [p.Rect(sp['rect']) for sp in spans if sp.get('kind', 'text') == 'text']
        if not rects:
            raise ValueError('請先選取 PDF 文字')
        def perform():
            page = self._page(page_index)
            for rect in rects:
                target = _box(page, rect)
                if kind == 'highlight': ann = page.add_highlight_annot(target)
                elif kind == 'underline': ann = page.add_underline_annot(target)
                elif kind == 'strikeout': ann = page.add_strikeout_annot(target)
                else: ann = page.add_squiggly_annot(target)
                ann.set_colors(stroke=rgb(color))
                ann.set_opacity(.48 if kind == 'highlight' else 1)
                ann.update()
        self.s._edit(perform)

    def add_note(self, page_index, x, y, content, author='PDFQuickSign'):
        if not content or not content.strip(): raise ValueError('請輸入註解')
        def perform():
            page = self._page(page_index)
            if not page.rect.contains(_p().Point(x, y)): raise ValueError('註解超出頁面')
            ann = page.add_text_annot((x, y), content)
            ann.set_info(title=author)
            ann.update()
        self.s._edit(perform)

    def add_freetext(self, page_index, rect, content, color='#2255AA',
                     size=16, style='regular', align='left', border=False):
        """Typeable editable FreeText annotation (not a cryptographic signature)."""
        if not content or not content.strip(): raise ValueError('請輸入文字')
        fonts = {'regular':'Helv', 'bold':'HeBo', 'italic':'HeOb', 'bolditalic':'HeBI',
                 'signature':'TiRo'}
        align_map = {'left':0, 'center':1, 'right':2}
        font = fonts.get(style, 'Helv')
        size = float(size)
        if not 5 <= size <= 96: raise ValueError('字級範圍為 5～96')
        def perform():
            page = self._page(page_index)
            box = _box(page, rect)
            ann = page.add_freetext_annot(box, content, fontsize=size,
                           fontname=font, text_color=rgb(color),
                           fill_color=None,
                           border_color=None,
                           align=align_map.get(align, 0))
            ann.set_info(subject='PDFQuickSign 文字簽名' if style == 'signature'
                         else 'PDFQuickSign 自由文字')
            ann.update()
            if border:
                frame=page.add_rect_annot(box)
                frame.set_colors(stroke=rgb(color))
                frame.set_border(width=2)
                frame.update()
        self.s._edit(perform)

    def shape(self, page_index, rect, kind='rect', color='#2D72C2', width=2):
        kind = str(kind)
        if kind not in {'rect','circle','line','arrow'}: raise ValueError('無效形狀')
        if not 0.5 <= float(width) <= 16: raise ValueError('線條粗細範圍為 0.5～16')
        def perform():
            page = self._page(page_index)
            box = _box(page, rect)
            if kind == 'rect': ann = page.add_rect_annot(box)
            elif kind == 'circle': ann = page.add_circle_annot(box)
            else:
                ann = page.add_line_annot(box.tl, box.br)
                if kind == 'arrow':
                    ann.set_line_ends(_p().PDF_ANNOT_LE_NONE, _p().PDF_ANNOT_LE_CLOSED_ARROW)
            ann.set_colors(stroke=rgb(color))
            ann.set_border(width=float(width))
            ann.update()
        self.s._edit(perform)

    def stamp(self, page_index, rect, text='已核准', color='#207B46'):
        if not text or len(text) > 40: raise ValueError('圖章文字需在 1～40 字內')
        self.add_freetext(page_index,rect,text,color=color,size=18,
                          style='bold',align='center',border=True)

    def set_annotation_style(self,page_index,xrefs,color='#D03746', opacity=1.0):
        if not xrefs: raise ValueError('請先選取註解或圖章')
        def perform():
            page=self._page(page_index)
            for xref in set(int(v) for v in xrefs):
                ann=self._annot_by_xref(page,xref)
                existing=ann.colors or {}
                if ann.type[1] in ('FreeText',):
                    # FreeText does not permit the generic set_colors API.
                    ann.update(text_color=rgb(color))
                else:
                    ann.set_colors(stroke=rgb(color),fill=existing.get('fill'))
                    ann.set_opacity(float(opacity))
                    ann.update()
        self.s._edit(perform)

    def update_note(self,page_index,xref,text):
        if not text.strip():raise ValueError('註解不可為空')
        def perform():
            page=self._page(page_index)  # keep page bound while updating ann
            ann=self._annot_by_xref(page,xref)
            ann.set_info(content=text)
            ann.update()
        self.s._edit(perform)

    def find(self, query, max_results=400):
        if not query.strip():return []
        result=[]
        for n in range(len(self.s.doc)):
            page=self.s.doc[n]
            for rect in page.search_for(query):
                result.append((n,tuple(rect)))
                if len(result)>=max_results: return result
        return result

    def replace_all(self, search, replacement, max_results=250):
        """Explicitly confirmed find-and-replace for simple PDF text.

        Redaction is destructive by definition; conservative bounding boxes and
        rollback prevent accidental changes to unreadable layouts.
        """
        if not search.strip() or not replacement.strip():
            raise ValueError('尋找與取代文字不可為空')
        matches=self.find(search,max_results+1)
        if len(matches)>max_results:raise ValueError('符合項目過多，請縮小搜尋範圍')
        if not matches:return 0
        p=_p()
        per_page={}
        for n,rect in matches:per_page.setdefault(n,[]).append(p.Rect(rect))
        def perform():
            for n,rects in per_page.items():
                page=self._page(n)
                for rect in rects:
                    if rect.width<8 or rect.height<6:raise ValueError('文字區塊太小，無法安全取代')
                    page.add_redact_annot(rect, text=replacement,
                             fontname='helv' if all(ord(c)<128 for c in replacement) else 'china-t',
                             fontsize=max(6,min(12,rect.height*.75)),
                             fill=False, text_color=(0,0,0), cross_out=False)
                page.apply_redactions(images=p.PDF_REDACT_IMAGE_NONE,
                         graphics=p.PDF_REDACT_LINE_ART_NONE,
                         text=p.PDF_REDACT_TEXT_REMOVE)
                if len(page.search_for(replacement)) < len(rects):
                    raise ValueError('替換文字無法完整放入原位置，已復原；請改用文字框編輯')
        self.s._edit(perform)
        return len(matches)

    def list_forms(self, page_index=None):
        results=[]
        pages=range(len(self.s.doc)) if page_index is None else [page_index]
        for n in pages:
            for w in self.s.doc[n].widgets() or ():
                results.append({'page':n,'xref':w.xref,'name':w.field_name,
                     'value':w.field_value,'type':w.field_type_string,'rect':tuple(w.rect)})
        return results

    def fill_form(self,page_index,field_name,value):
        def perform():
            page=self._page(page_index)
            widgets=[w for w in page.widgets() or () if w.field_name==field_name]
            if len(widgets)!=1:raise ValueError('欄位名稱不存在或不唯一')
            widget=widgets[0]
            if widget.field_type_string in ('CheckBox',):
                widget.field_value=widget.on_state() if value else 'Off'
            else:widget.field_value=str(value)
            widget.update()
        self.s._edit(perform)

    def update_form_widget(self,page_index,xref,value):
        """Update one visible text-like form field by its stable object id."""
        def perform():
            page=self._page(page_index)
            widget=next((entry for entry in (page.widgets() or ())
                         if int(entry.xref)==int(xref)),None)
            if widget is None:
                raise ValueError('表單欄位已不存在，請重新選取')
            if widget.field_type_string not in ('Text','ComboBox','ListBox'):
                raise ValueError('這個表單欄位不支援直接輸入文字')
            widget.field_value=str(value)
            widget.update()
        self.s._edit(perform)

    def create_form(self,page_index,rect,name,kind='text'):
        if kind not in ('text','checkbox'):raise ValueError('只支援文字欄位與核取方塊')
        if not name.strip():raise ValueError('請輸入欄位名稱')
        if any(w['name']==name for w in self.list_forms()):
            raise ValueError('欄位名稱已存在')
        p=_p()
        def perform():
            page=self._page(page_index)
            box=_box(page,rect)
            w=p.Widget()
            w.field_name=name.strip()
            w.rect=box
            w.field_type=p.PDF_WIDGET_TYPE_CHECKBOX if kind=='checkbox' else p.PDF_WIDGET_TYPE_TEXT
            w.field_value='Off' if kind=='checkbox' else ''
            w.text_font='Helv';w.text_fontsize=11
            w.border_color=(.2,.4,.6)
            w.border_width=1
            page.add_widget(w)
        self.s._edit(perform)

    def merge_multiple(self, paths):
        """Atomic batch merge, with digital-signature checks on each import."""
        from pdf_editor_core import assert_unsigned
        paths=[os.path.abspath(str(p)) for p in paths]
        if not paths:raise ValueError('請選擇至少一份 PDF')
        for entry in paths:
            if not os.path.isfile(entry):raise FileNotFoundError(entry)
            if os.path.normcase(entry)==os.path.normcase(self.s.source):
                raise ValueError('不可重複加入正在編輯的原稿')
            assert_unsigned(entry)
        def perform():
            for entry in paths:
                with _p().open(entry) as doc:
                    if len(self.s.doc)+len(doc)>10000:
                        raise ValueError('合併頁數超過上限')
                    self.s.doc.insert_pdf(doc)
        self.s._edit(perform)
        return len(paths)

    def save_optimized(self,destination):
        """Safe unsigned optimized export, never replacing the source file."""
        destination=os.path.abspath(destination)
        if os.path.exists(destination) or os.path.normcase(destination)==os.path.normcase(self.s.source):
            raise FileExistsError('不可覆蓋既有 PDF 或原稿')
        if not os.path.isdir(os.path.dirname(destination)):
            raise ValueError('輸出資料夾不存在')
        fd,tmp=tempfile.mkstemp(prefix='.pdfquick_opt_',suffix='.pdf',dir=os.path.dirname(destination))
        os.close(fd)
        try:
            self.s.doc.save(tmp,garbage=4,deflate=True,deflate_images=True,deflate_fonts=True)
            with open(tmp,'rb') as src,open(destination,'xb') as dst:
                shutil.copyfileobj(src,dst)
            return destination
        finally:
            if os.path.isfile(tmp):os.unlink(tmp)

    def export_pages_png(self,directory,dpi=150):
        """Per-page render; peak RAM bounded to one rasterized page."""
        directory=os.path.abspath(directory)
        dpi=int(dpi)
        if not 72<=dpi<=300:raise ValueError('解析度範圍為 72～300 DPI')
        if not os.path.isdir(directory):raise ValueError('選擇的資料夾不存在')
        prefix=Path(self.s.source).stem
        target=[os.path.join(directory,f'{prefix}_page_{i+1:03d}.png') for i in range(len(self.s.doc))]
        if any(os.path.exists(name) for name in target):
            raise FileExistsError('有同名頁面圖片，為避免覆寫請選擇其他資料夾')
        created=[]
        try:
            for i,filename in enumerate(target):
                pix=self.s.doc[i].get_pixmap(matrix=_p().Matrix(dpi/72,dpi/72),alpha=False)
                pix.save(filename)
                created.append(filename)
            return created
        except Exception:
            for file in created:
                try:os.unlink(file)
                except OSError:pass
            raise

    def save_encrypted(self, destination, user_password, owner_password, allow_print=True):
        """AES-256 encrypted unsigned export; source and signature untouched."""
        p=_p()
        destination=os.path.abspath(destination)
        if not user_password or not owner_password:
            raise ValueError('請輸入開啟密碼和擁有者密碼')
        if not os.path.isdir(os.path.dirname(destination)):
            raise ValueError('輸出資料夾不存在')
        if os.path.exists(destination) or os.path.normcase(destination)==os.path.normcase(self.s.source):
            raise FileExistsError('不可覆蓋原始 PDF 或已有檔案')
        tmp=None
        try:
            fd,tmp=tempfile.mkstemp(prefix='.pdfquick_encrypted_',suffix='.pdf',dir=os.path.dirname(destination))
            os.close(fd)
            perms=p.PDF_PERM_PRINT if allow_print else 0
            self.s.doc.save(tmp,garbage=3,deflate=True,
                     encryption=p.PDF_ENCRYPT_AES_256,user_pw=user_password,
                     owner_pw=owner_password,permissions=perms)
            fd=os.open(destination,os.O_CREAT|os.O_EXCL|os.O_WRONLY,0o600)
            with os.fdopen(fd,'wb') as dst,open(tmp,'rb') as src:
                shutil.copyfileobj(src,dst)
            return destination
        finally:
            if tmp and os.path.exists(tmp):os.unlink(tmp)

    def ocr_scanned_pages(self, pages=None,language='eng',dpi=200):
        """Optional Tesseract-backed OCR for image-only pages.

        Explicitly rasterizes *only* pages without selectable text. Does not
        touch the original PDF. No OCR dependency is loaded at startup.
        """
        p=_p()
        pages=list(range(len(self.s.doc))) if pages is None else list(pages)
        if not pages:return 0
        if not 96<=int(dpi)<=300:raise ValueError('OCR DPI 範圍為 96～300')
        targets=[]
        for n in pages:
            # OCR is explicitly requested. Even a page with existing text and
            # no bitmap can contain text drawn as vector outlines, so inspect
            # all requested pages and suppress overlaps with existing words.
            self._page(n)
            targets.append(n)
        if not targets:return 0
        recognized = [0]
        def perform():
            for n in targets:
                page=self._page(n)
                original_rect=page.rect
                existing_words = [p.Rect(word[:4]) for word in page.get_text('words')]
                zoom=float(dpi)/72
                pix=page.get_pixmap(matrix=p.Matrix(zoom,zoom),alpha=False)
                tessdata = bundled_tessdata()
                if tessdata is None and os.name == 'nt':
                    for base in (os.environ.get('ProgramFiles'),
                                 os.environ.get('ProgramFiles(x86)'),
                                 os.environ.get('LOCALAPPDATA')):
                        if base:
                            candidate=os.path.join(base,'Tesseract-OCR','tessdata')
                            if os.path.isdir(candidate):
                                tessdata=candidate
                                break
                data=pix.pdfocr_tobytes(language=language,tessdata=tessdata)
                with p.open(stream=data,filetype='pdf') as ocr:
                    # Refuse silent 'OCR successful' when recognition is empty.
                    if not ocr[0].get_text().strip() and existing_words:
                        continue
                    if not ocr[0].get_text().strip():
                        raise RuntimeError(f'第 {n+1} 頁沒有辨識到文字；已取消 OCR 並保留原稿')
                    if not page.rotation:
                        # Keep the original page and its original-resolution image.
                        # Only add an invisible, searchable text layer over it.
                        scale_x = original_rect.width / ocr[0].rect.width
                        scale_y = original_rect.height / ocr[0].rect.height
                        added = 0
                        # Collect all non-duplicate characters across the ENTIRE page first,
                        # then cluster by visual row (y-center) so Tesseract block/line splits
                        # never break a single sentence into fragments.
                        all_chars = []
                        for block in ocr[0].get_text('rawdict')['blocks']:
                            for line in block.get('lines', ()):
                                for span in line.get('spans', ()):
                                    for char in span.get('chars', ()):
                                        c_txt = char.get('c', '')
                                        if not c_txt:
                                            continue
                                        box = char.get('bbox')
                                        if not box or len(box) != 4:
                                            continue
                                        area = p.Rect(original_rect.x0 + box[0] * scale_x,
                                                      original_rect.y0 + box[1] * scale_y,
                                                      original_rect.x0 + box[2] * scale_x,
                                                      original_rect.y0 + box[3] * scale_y)
                                        if area.is_empty or area.is_infinite or area.height < 3.5:
                                            continue
                                        duplicate = any((area & word).get_area() > .5 * area.get_area()
                                                        for word in existing_words if not word.is_empty and area.get_area() > 0)
                                        if not duplicate:
                                            all_chars.append((c_txt, area))
                        # Deduplicate overlapping ghost/noise chars emitted by Tesseract
                        # without ever dropping adjacent real CJK characters.
                        deduped = []
                        for c_txt, area in sorted(all_chars, key=lambda item: (any(ord(ch) > 127 for ch in item[0]), item[1].get_area()), reverse=True):
                            is_cjk = any(ord(ch) > 127 for ch in c_txt)
                            a_area = max(1e-6, area.get_area())
                            skip = False
                            for prev_txt, prev_a in deduped:
                                inter = (area & prev_a).get_area()
                                if inter <= 0:
                                    continue
                                prev_cjk = any(ord(ch) > 127 for ch in prev_txt)
                                min_a = max(1e-6, min(a_area, prev_a.get_area()))
                                if not is_cjk and prev_cjk:
                                    # Drop ASCII ghost/noise overlapping a CJK glyph
                                    if inter > 0.20 * min_a:
                                        skip = True
                                        break
                                else:
                                    # Only drop true duplicates (same-position overlap > 72%)
                                    if inter > 0.72 * min_a:
                                        skip = True
                                        break
                            if not skip:
                                deduped.append((c_txt, area))
                        # Cluster characters into visual rows using vertical overlap
                        visual_rows = []
                        for c_txt, area in sorted(deduped, key=lambda item: ((item[1].y0 + item[1].y1) * 0.5, item[1].x0)):
                            cy = (area.y0 + area.y1) * 0.5
                            def _same_row(r):
                                v_ov = min(r['y1'], area.y1) - max(r['y0'], area.y0)
                                min_h = max(1.0, min(r['h'], area.height))
                                return (v_ov >= 0.35 * min_h or abs(r['cy'] - cy) <= max(3.5, min_h * 0.65)) and max(r['h'], area.height) <= min_h * 2.3
                            row = next((r for r in visual_rows if _same_row(r)), None)
                            if row is None:
                                row = {'cy': cy, 'h': area.height, 'y0': area.y0, 'y1': area.y1, 'chars': []}
                                visual_rows.append(row)
                            row['chars'].append((c_txt, area))
                            n_c = len(row['chars'])
                            row['cy'] = (row['cy'] * (n_c - 1) + cy) / n_c
                            row['h'] = (row['h'] * (n_c - 1) + area.height) / n_c
                            row['y0'] = min(row['y0'], area.y0)
                            row['y1'] = max(row['y1'], area.y1)
                        for row in visual_rows:
                            line_chars = sorted(row['chars'], key=lambda item: item[1].x0)
                            phrases, cur = [], []
                            for c_txt, area in line_chars:
                                if cur:
                                    prev_txt, prev_area = cur[-1]
                                    gap = area.x0 - prev_area.x1
                                    avg_h = max(6.0, (area.height + prev_area.height) * 0.5)
                                    if gap > max(9.0, avg_h * 1.8):
                                        phrases.append(cur)
                                        cur = []
                                    elif (gap > avg_h * 0.25 and not prev_txt.isspace()
                                          and not c_txt.isspace() and prev_txt.isascii() and c_txt.isascii()):
                                        cur.append((' ', p.Rect(prev_area.x1, area.y0, area.x0, area.y1)))
                                cur.append((c_txt, area))
                            if cur:
                                phrases.append(cur)
                            for phrase in phrases:
                                value = ''.join(ch for ch, _ in phrase).strip()
                                if not value:
                                    continue
                                boxes = [r for ch, r in phrase if not ch.isspace()]
                                if not boxes:
                                    continue
                                rect = p.Rect(min(r.x0 for r in boxes), min(r.y0 for r in boxes),
                                              max(r.x1 for r in boxes), max(r.y1 for r in boxes))
                                fontname = 'china-t' if any(ord(c) > 127 for c in value) else 'helv'
                                # Calibrate fontsize to match actual visual size (CJK bboxes are tight)
                                fs = max(5.0, min(72.0, rect.height * 0.92))
                                try:
                                    w10 = p.get_text_length(value, fontname=fontname, fontsize=10.0)
                                    if w10 > 0 and rect.width > 2.0:
                                        fs = min(fs, max(5.0, 10.0 * rect.width / w10 * 1.04))
                                except Exception:
                                    pass
                                baseline_y = min(original_rect.y1 - 1.0, rect.y1 - max(0.8, fs * 0.14))
                                page.insert_text((rect.x0, baseline_y),
                                    value, fontsize=fs, fontname=fontname,
                                    render_mode=3, overlay=True)
                                added += 1
                        if not page.get_text().strip():
                            raise RuntimeError('OCR 文字層未成功保存，已回復原檔')
                        if added:
                            recognized[0] += 1
                    else:
                        if existing_words:
                            # Do not flatten an already-searchable rotated page.
                            raise RuntimeError(f'第 {n+1} 頁同時有旋轉、原有文字與圖片；目前無法安全補入 OCR，已保留原稿。')
                        # Preserve the previously supported rotated-page path.
                        with p.open() as sized:
                            newpage=sized.new_page(width=original_rect.width,height=original_rect.height)
                            newpage.show_pdf_page(newpage.rect,ocr,0)
                            self.s.doc.delete_page(n)
                            self.s.doc.insert_pdf(sized,from_page=0,to_page=0,start_at=n)
                            if not self.s.doc[n].get_text().strip():
                                raise RuntimeError('OCR 文字層未成功保存，已回復原檔')
                            recognized[0] += 1
        self.s._edit(perform)
        return recognized[0]

    @staticmethod
    def office_to_pdf(source,destination,soffice=None):
        """Optional isolated LibreOffice conversion; never runs on startup."""
        source=os.path.abspath(source);destination=os.path.abspath(destination)
        if not os.path.isfile(source):raise FileNotFoundError(source)
        if os.path.exists(destination):raise FileExistsError('目標 PDF 已存在')
        executable=soffice or shutil.which('soffice') or shutil.which('libreoffice')
        if not executable and os.name=='nt':
            for base in (os.environ.get('ProgramFiles'),os.environ.get('ProgramFiles(x86)')):
                if base and os.path.isfile(os.path.join(base,'LibreOffice','program','soffice.exe')):
                    executable=os.path.join(base,'LibreOffice','program','soffice.exe')
                    break
        if not executable:raise RuntimeError('未安裝 LibreOffice，或無法找到 soffice.exe；此工具為選用模組')
        if Path(source).suffix.lower() not in {'.doc','.docx','.ppt','.pptx','.xls','.xlsx','.odt','.odp','.ods'}:
            raise ValueError('此格式不支援 Office 轉 PDF')
        with tempfile.TemporaryDirectory(prefix='PDFQuickSign_Office_') as folder:
            profile=Path(folder)/'lo_profile'
            output=Path(folder)/'out';output.mkdir()
            cmd=[str(executable),'-env:UserInstallation='+profile.as_uri(),
                 '--headless','--convert-to','pdf','--outdir',str(output),source]
            proc=subprocess.run(cmd,capture_output=True,text=True,timeout=120)
            result=output/(Path(source).stem+'.pdf')
            if proc.returncode!=0 or not result.exists():
                raise RuntimeError('Office 轉 PDF 失敗：'+(proc.stderr or proc.stdout)[-300:])
            with open(result,'rb') as f:
                if f.read(5)!=b'%PDF-':raise RuntimeError('輸出檔不是有效的 PDF')
            with open(result,'rb') as src,open(destination,'xb') as dst:
                shutil.copyfileobj(src,dst)
        return destination

    def export_text_docx(self,destination):
        """Text-first DOCX; pure Python fallback avoids a mandatory runtime dependency.

        This export is deliberately not described as layout-preserving.
        """
        destination=os.path.abspath(destination)
        if os.path.exists(destination):raise FileExistsError('目標 DOCX 已存在')
        pages=[]
        for page in self.s.doc:
            lines=[]
            for block in page.get_text('blocks'):
                if len(block)>4 and isinstance(block[4],str):
                    lines.extend(line for line in block[4].splitlines() if line.strip())
            pages.append(lines)
        try:
            from docx import Document
        except ImportError:
            # Minimal valid OOXML document for offline deployments.
            from zipfile import ZipFile, ZIP_DEFLATED
            from xml.sax.saxutils import escape
            w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
            content=[]
            for i, lines in enumerate(pages):
                if i:
                    content.append('<w:p><w:r><w:br w:type="page"/></w:r></w:p>')
                for line in lines:
                    content.append('<w:p><w:r><w:t xml:space="preserve">'+escape(line)+'</w:t></w:r></w:p>')
            document='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+ \
               f'<w:document xmlns:w="{w}"><w:body>'+''.join(content)+ \
               '<w:sectPr/></w:body></w:document>'
            types=('<?xml version="1.0" encoding="UTF-8"?>'
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
                '</Types>')
            rels=('<?xml version="1.0" encoding="UTF-8"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
                '</Relationships>')
            with ZipFile(destination,'x',ZIP_DEFLATED) as z:
                z.writestr('[Content_Types].xml',types)
                z.writestr('_rels/.rels',rels)
                z.writestr('word/document.xml',document)
        else:
            doc=Document()
            for i, lines in enumerate(pages):
                if i:doc.add_page_break()
                for line in lines:doc.add_paragraph(line)
            doc.save(destination)
        return destination
