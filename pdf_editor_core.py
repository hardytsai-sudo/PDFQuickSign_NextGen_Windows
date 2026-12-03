"""Isolated non-signing PDF editor for PDFQuickSign R7.

This module does not create certificates or claim to sign PDFs. It refuses to
modify already signed inputs, retains the source file unchanged, and writes
unsigned edited copies. Undo checkpoints live on disk, not in main-window RAM.
"""
from __future__ import annotations

import os
import json
from pathlib import Path
import re
import shutil
import tempfile
import uuid


def pdf():
    import pymupdf
    return pymupdf


class SignedDocumentError(ValueError):
    pass


def assert_unsigned(path: str):
    """Fail closed on cryptographically signed/DocMDP PDFs, including imports."""
    p = pdf()
    with p.open(path) as doc:
        if doc.needs_pass:
            raise ValueError('此 PDF 有開啟密碼保護，PDFQuickSign 不會繞過密碼。請先在 PDF 軟體中輸入密碼並另存為未加密副本，再進行編輯。')
        if len(doc) < 1:
            raise ValueError('PDF 沒有頁面')
        # /SigFlags can be set before an actual signature. Check fields below.
        try:
            from pypdf import PdfReader
        except ImportError as exc:
            raise RuntimeError('缺少 pypdf，無法驗證原檔是否已有憑證簽章；已拒絕編輯') from exc
        try:
            reader = PdfReader(str(path), strict=False)
            if reader.is_encrypted:
                raise ValueError('此 PDF 含加密或編輯權限保護，PDFQuickSign 不會繞過保護。請使用原密碼在 PDF 軟體中另存為未加密副本後再編輯。')
            root = reader.trailer['/Root']
            perms = root.get('/Perms')
            if perms:
                perms = perms.get_object()
                if perms.get('/DocMDP'):
                    raise SignedDocumentError('這份 PDF 已有認證簽章，不允許編輯原文或重組頁面')
            for field in (reader.get_fields() or {}).values():
                if str(field.get('/FT')) == '/Sig' and field.get('/V') is not None:
                    raise SignedDocumentError('這份 PDF 已有數位簽章；請從未簽署原稿編輯，避免破壞原簽章')
        except (SignedDocumentError, ValueError):
            raise
        except Exception as exc:
            raise RuntimeError(f'無法確認 PDF 簽章安全狀態，已拒絕編輯：{exc}') from exc
        # Catch malformed/nonstandard signed files whose form fields are hidden.
        # Scan bounded chunks rather than loading the whole PDF into RAM.
        marker = re.compile(rb'/ByteRange\s*\[\s*\d+\s+\d+\s+\d+\s+\d+\s*\]')
        with open(path, 'rb') as stream:
            tail = b''
            while True:
                block = stream.read(1024 * 1024)
                if not block: break
                if marker.search(tail+block):
                    raise SignedDocumentError('PDF 存在 ByteRange 數位簽章，禁止編輯既有內容')
                tail = block[-2048:]


def _font_for(text: str):
    return 'china-t' if any(ord(c) > 127 for c in text) else 'helv'


def _font_style(text, bold=False, italic=False, font_family=None):
    if any(ord(c) > 127 for c in text):
        # Built-in CJK fallback keeps Chinese text searchable.
        return 'china-t'
    fam = str(font_family or '').lower()
    if 'times' in fam or '襯線' in fam:
        return ('tibi' if bold and italic else 'tibo' if bold else
                'tiit' if italic else 'tiro')
    if 'courier' in fam or '等寬' in fam:
        return ('cobi' if bold and italic else 'cobo' if bold else
                'coit' if italic else 'cour')
    return ('hebi' if bold and italic else 'hebo' if bold else
            'heit' if italic else 'helv')


def _rgb(color):
    if isinstance(color, str) and color.startswith('#') and len(color)==7:
        try:return tuple(int(color[i:i+2],16)/255 for i in (1,3,5))
        except ValueError:raise ValueError('無效的顏色')
    if isinstance(color, int):
        return ((color >> 16 & 255)/255, (color >> 8 & 255)/255, (color & 255)/255)
    if isinstance(color, (tuple, list)) and len(color) >= 3:
        return tuple(float(x) for x in color[:3])
    return (0, 0, 0)


class PdfEditSession:
    """Standalone, disk-checkpointed editing session; does not touch source."""
    def __init__(self, path, max_undo=8):
        self.source = os.path.abspath(path)
        assert_unsigned(self.source)
        self.doc = pdf().open(self.source)
        self.tempdir = tempfile.TemporaryDirectory(prefix='PDFQuickSign_editor_')
        self.undo_stack = []
        self.redo_stack = []
        self.max_undo = max(1, int(max_undo))
        # The active PyMuPDF document must never point at an undo checkpoint.
        # Windows denies deletion of a PDF that is still open by the renderer.
        self._working_copy = None
        self._pending_removals = set()
        self.dirty = False
        self.last_saved = None

    def close(self):
        try:
            self.doc.close()
        finally:
            # PyMuPDF handles are closed before any temporary files are removed.
            # A third-party scanner may still briefly lock one on Windows.
            self._working_copy = None
            self._retry_removals()
            self.tempdir.cleanup()

    @property
    def page_count(self):
        return len(self.doc)

    def _snapshot(self):
        filename = os.path.join(self.tempdir.name, uuid.uuid4().hex+'.pdf')
        self.doc.save(filename, garbage=0, deflate=True)
        return filename

    def _remove_file(self, filename):
        try:
            os.unlink(filename)
            self._pending_removals.discard(filename)
        except FileNotFoundError:
            self._pending_removals.discard(filename)
        except PermissionError:
            # Not a failed undo: keep a cleanup candidate for when the handle
            # is released.  The session's temporary directory is isolated.
            self._pending_removals.add(filename)

    def _retry_removals(self):
        for filename in tuple(self._pending_removals):
            self._remove_file(filename)

    def _discard(self, stack):
        for name in stack:
            self._remove_file(name)
        stack.clear()

    def _load(self, path):
        """Open an independent working copy, never the checkpoint itself.

        On Windows, opening a checkpoint and then unlinking the checkpoint
        causes WinError 32. Copy it first and keep the opened copy until the
        next restore/close. No full-document in-memory duplication is needed.
        """
        working = os.path.join(self.tempdir.name, 'work_' + uuid.uuid4().hex + '.pdf')
        shutil.copyfile(path, working)
        try:
            new_doc = pdf().open(working)
        except Exception:
            self._remove_file(working)
            raise
        old_doc = self.doc
        old_working = self._working_copy
        try:
            old_doc.close()
        except Exception:
            new_doc.close()
            self._remove_file(working)
            raise
        self.doc = new_doc
        self._working_copy = working
        if old_working:
            self._remove_file(old_working)
        self._retry_removals()

    def _edit(self, action):
        before = self._snapshot()
        try:
            result = action()
        except Exception:
            try:
                self._load(before)
            finally:
                self._remove_file(before)
            raise
        self.undo_stack.append(before)
        while len(self.undo_stack) > self.max_undo:
            self._remove_file(self.undo_stack.pop(0))
        self._discard(self.redo_stack)
        self.dirty = True
        return result

    def _group_ocr_spans(self, page, result):
        # Searchable OCR overlays are commonly emitted as one tiny span per
        # glyph. Group nearby invisible spans for page selection without
        # changing the original PDF or merging ordinary editable text.
        try:
            regions = []
            doc = page.parent
            attachment = 'pdfqs_ocr_layout.json'
            if attachment in doc.embfile_names() and doc.embfile_info(attachment)['size'] <= 2_000_000:
                try:
                    metadata = json.loads(doc.embfile_get(attachment))
                    pages = metadata.get('pages', []) if isinstance(metadata, dict) and metadata.get('schema') == 'pdfqs-ocr-layout-v1' else []
                    if page.number < len(pages):
                        for index, item in enumerate(pages[page.number].get('regions', [])[:5000]):
                            box = item.get('bbox')
                            if isinstance(box, list) and len(box) == 4 and all(isinstance(v, (int,float)) and 0 <= v <= 1 for v in box):
                                region = pdf().Rect(box[0]*page.rect.width, box[1]*page.rect.height,
                                                    box[2]*page.rect.width, box[3]*page.rect.height)
                                if not region.is_empty: regions.append((region.get_area(), index, region))
                except (ValueError, TypeError, KeyError, AttributeError, IndexError):
                    pass
            traces = page.get_texttrace()
            hidden = [pdf().Rect(t['bbox']) for t in traces if t.get('type') == 3]
            visible = [pdf().Rect(t['bbox']) for t in traces if t.get('type') != 3]
            def buckets(rectangles):
                result = {}
                for box in rectangles:
                    if box.is_empty: continue
                    for band in range(int(box.y0 // 16), int(box.y1 // 16) + 1):
                        result.setdefault(band, []).append(box)
                return result
            hidden_bands, visible_bands = buckets(hidden), buckets(visible)
            def overlap(rect, bands):
                return any(rect.intersects(other) and
                    (rect & other).get_area() > .35 * min(rect.get_area(), other.get_area())
                    for band in range(int(rect.y0 // 16), int(rect.y1 // 16) + 1)
                    for other in bands.get(band, ()))
            normal, ocr = [], []
            for item in result:
                rect = pdf().Rect(item['source_rect'])
                if not rect.is_empty and overlap(rect, hidden_bands) and not overlap(rect, visible_bands):
                    point = (rect.tl + rect.br) * .5
                    hits = [(area, index) for area, index, bounds in regions if bounds.contains(point)]
                    item['ocr_region'] = min(hits)[1] if hits else None
                    ocr.append(item)
                else:
                    normal.append(item)
            rows = []
            for item in sorted(ocr, key=lambda v: ((v['source_rect'][1]+v['source_rect'][3])/2, v['source_rect'][0])):
                rect = pdf().Rect(item['source_rect'])
                cy = (rect.y0 + rect.y1) / 2
                def _same_ocr_row(r):
                    if r['region'] != item.get('ocr_region'):
                        return False
                    v_ov = min(r['y1'], rect.y1) - max(r['y0'], rect.y0)
                    min_h = max(1.0, min(r['height'], rect.height))
                    return (v_ov >= 0.35 * min_h or abs(r['cy'] - cy) <= max(4.0, min_h * 0.65)) and max(r['height'], rect.height) <= min_h * 2.5
                row = next((r for r in rows if _same_ocr_row(r)), None)
                if row is None:
                    row = {'cy': cy, 'height': rect.height, 'y0': rect.y0, 'y1': rect.y1,
                           'region': item.get('ocr_region'), 'items': []}
                    rows.append(row)
                row['items'].append(item)
                n_r = len(row['items'])
                row['cy'] = (row['cy'] * (n_r - 1) + cy) / n_r
                row['height'] = (row['height'] * (n_r - 1) + rect.height) / n_r
                row['y0'] = min(row['y0'], rect.y0)
                row['y1'] = max(row['y1'], rect.y1)
            groups = []
            for row in rows:
                current = []
                for item in sorted(row['items'], key=lambda v:v['source_rect'][0]):
                    rect = pdf().Rect(item['source_rect'])
                    if current:
                        last = pdf().Rect(current[-1]['source_rect'])
                        gap = rect.x0 - last.x1
                        if gap > max(8.0, min(rect.height, last.height)*1.8):
                            groups.append(current); current = []
                    current.append(item)
                if current: groups.append(current)
            drawings = page.get_drawings() if groups else []
            for group in groups:
                boxes = [pdf().Rect(v['source_rect']) for v in group]
                rect = pdf().Rect(min(b.x0 for b in boxes), min(b.y0 for b in boxes),
                                  max(b.x1 for b in boxes), max(b.y1 for b in boxes))
                joined_parts = []
                for idx_g, v_g in enumerate(group):
                    if idx_g > 0:
                        prev_g = group[idx_g - 1]
                        g_gap = float(v_g['source_rect'][0]) - float(prev_g['source_rect'][2])
                        g_h = max(6.0, float(v_g['source_rect'][3]) - float(v_g['source_rect'][1]))
                        if g_gap > g_h * 0.25 and prev_g['text'][-1:].isascii() and v_g['text'][:1].isascii():
                            joined_parts.append(' ')
                    joined_parts.append(v_g['text'])
                entry = dict(group[0], text=''.join(joined_parts),
                             source_rect=tuple(rect), rect=tuple(self._display_rect(page, rect)),
                             ocr_text=True, ocr_parts=len(group))
                # OCR font metrics often overstate glyph height and shift the
                # box away from vector outlines. Prefer the actual glyph bounds
                # only when the geometry can be matched safely.
                try:
                    masks = self._ocr_vector_masks(page, entry, drawings=drawings)
                    ink = pdf().Rect(min(r.x0 for r in masks), min(r.y0 for r in masks),
                                     max(r.x1 for r in masks), max(r.y1 for r in masks))
                    entry.update(source_rect=tuple(ink), rect=tuple(self._display_rect(page, ink)),
                                 origin=(ink.x0, ink.y1), fontsize=max(4, ink.height * 1.06),
                                 ocr_ink=True)
                except (ValueError, TypeError, KeyError):
                    # Raster/image-based PDF (e.g. Office->PDF or scan): Tesseract
                    # invisible font metrics often inflate fontsize far beyond the
                    # actual line height. Derive a realistic fontsize from rect.
                    est_fs = max(5.0, min(72.0, rect.height * 0.92))
                    orig_txt = entry.get('text', '')
                    if orig_txt.strip() and rect.width > 2.0:
                        try:
                            w10 = pdf().get_text_length(orig_txt, fontname=_font_for(orig_txt), fontsize=10.0)
                            if w10 > 0:
                                est_fs = min(est_fs, max(5.0, 10.0 * rect.width / w10 * 1.04))
                        except Exception:
                            pass
                    entry.update(fontsize=est_fs, origin=(rect.x0, rect.y1))
                normal.append(entry)
            # Merge adjacent, confidently matched glyph runs on the same line.
            # Keep a table's vertical rule as a hard boundary.
            precise = sorted((v for v in normal if v.get('ocr_ink')),
                             key=lambda v:(v['source_rect'][1], v['source_rect'][0]))
            rules = [pdf().Rect(d['rect']) for d in drawings
                     if pdf().Rect(d['rect']).height > max(4, pdf().Rect(d['rect']).width * 4)]
            removed = set()
            for i, first in enumerate(precise):
                if id(first) in removed: continue
                a = pdf().Rect(first['source_rect'])
                while True:
                    choices = []
                    for later in precise[i+1:]:
                        if id(later) in removed: continue
                        if first.get('ocr_region') != later.get('ocr_region'): continue
                        b = pdf().Rect(later['source_rect'])
                        gap = b.x0 - a.x1
                        if gap < -.1 or gap > max(2, min(a.height, b.height)*.55): continue
                        if abs(a.y1-b.y1) > max(2, min(a.height,b.height)*.3): continue
                        midpoint = (max(a.y0,b.y0)+min(a.y1,b.y1))/2
                        if any(a.x1 <= r.x0 <= b.x0 and r.y0 <= midpoint <= r.y1 for r in rules): continue
                        choices.append((gap,later,b))
                    if not choices: break
                    _, later, b = min(choices, key=lambda v:v[0])
                    space = ' ' if (later['text'][:1].isascii() and first['text'][-1:].isascii()
                                    and b.x0-a.x1 > min(a.height,b.height)*.25) else ''
                    first['text'] += space + later['text']
                    first['ocr_parts'] += later['ocr_parts']
                    a |= b
                    first['source_rect'] = tuple(a)
                    first['rect'] = tuple(self._display_rect(page, a))
                    first['fontsize'] = max(4, a.height * 1.06)
                    removed.add(id(later))
            if removed:
                normal = [v for v in normal if id(v) not in removed]
            result = normal
        except (AttributeError, KeyError, TypeError, ValueError):
            pass
        return result

    def undo(self):
        if not self.undo_stack:
            return False
        now = self._snapshot()
        previous = self.undo_stack[-1]
        try:
            self._load(previous)
        except Exception:
            self._remove_file(now)
            raise
        self.undo_stack.pop()
        self._remove_file(previous)
        self.redo_stack.append(now)
        self.dirty = True
        return True

    def redo(self):
        if not self.redo_stack:
            return False
        now = self._snapshot()
        following = self.redo_stack[-1]
        try:
            self._load(following)
        except Exception:
            self._remove_file(now)
            raise
        self.redo_stack.pop()
        self._remove_file(following)
        self.undo_stack.append(now)
        self.dirty = True
        return True

    def _page(self, index):
        if not 0 <= int(index) < len(self.doc):
            raise ValueError('頁碼超出範圍')
        return self.doc[int(index)]

    def _page_for_content(self, index):
        return self._page(index)

    @staticmethod
    def _display_rect(page, rect):
        """Map unrotated PDF content coordinates to the rendered page."""
        value=pdf().Rect(rect)
        return value*page.rotation_matrix if page.rotation else value

    @staticmethod
    def _content_rect(page, rect):
        """Map rendered page coordinates back to PDF content coordinates."""
        value=pdf().Rect(rect)
        return value*page.derotation_matrix if page.rotation else value

    def text_spans(self, page_index):
        """Return precise editable words and individual CJK characters.

        Raw character bounds allow selecting a word instead of a whole text
        block. Latin letters and digits are grouped into words; CJK characters
        and punctuation remain individually selectable. Whitespace is never a
        destructive redaction target.
        """
        result=[]
        page=self._page_for_content(page_index)
        # FreeText annotations have their own selectable and editable object.
        # Exclude duplicate rendered glyph spans from content selection so
        # marquee selection doesn't try to redact annotation appearance.
        freetext=[]
        for ann in page.annots() or ():
            if ann.type[1]=='FreeText':
                freetext.append((pdf().Rect(ann.rect), (ann.info or {}).get('content','')))
        def is_cjk(value):
            # Some generators expose a ligature or a malformed multi-codepoint
            # glyph in one raw character record.  Never let one such glyph make
            # the entire page appear to have no editable text.
            for character in str(value):
                code=ord(character)
                if (0x2E80<=code<=0x9FFF or 0xAC00<=code<=0xD7AF or
                        0x3040<=code<=0x30FF or 0xF900<=code<=0xFAFF):
                    return True
            return False

        for block_no, block in enumerate(page.get_text('rawdict')['blocks']):
            if 'lines' not in block: continue
            for line_no,line in enumerate(block['lines']):
                for span_no,span in enumerate(line.get('spans',())):
                    pending=[]
                    pending_kind=None

                    def append_token(chars):
                        if not chars:return
                        while chars and (not chars[0].get('c','') or chars[0].get('c','').isspace()):
                            chars = chars[1:]
                        while chars and (not chars[-1].get('c','') or chars[-1].get('c','').isspace()):
                            chars = chars[:-1]
                        if not chars:return
                        value=''.join(ch.get('c','') for ch in chars)
                        if not value.strip():return
                        boxes=[]
                        for ch in chars:
                            if not ch.get('c','') or ch.get('c','').isspace():
                                continue
                            try:
                                box=pdf().Rect(ch['bbox'])
                                if not box.is_empty and not box.is_infinite:
                                    boxes.append(box)
                            except (KeyError, TypeError, ValueError):
                                continue
                        if not boxes:return
                        source_rect=pdf().Rect(min(r.x0 for r in boxes),min(r.y0 for r in boxes),
                                        max(r.x1 for r in boxes),max(r.y1 for r in boxes))
                        if any(value in content and
                               (a & source_rect).get_area()>.2*max(1,source_rect.get_area())
                               for a,content in freetext):
                            return
                        first=chars[0]
                        display_rect=self._display_rect(page,source_rect)
                        result.append({'text':value,'rect':tuple(display_rect),
                           'source_rect':tuple(source_rect),
                           'fontsize':span.get('size',11),'color':span.get('color',0),
                           'origin':tuple(first.get('origin',(source_rect.x0,source_rect.y1))),
                           'block_no':block_no,'line_no':line_no,'span_no':span_no,
                           'char_count':len(chars)})

                    # Keep each PDF text span intact as a single fixed object
                    # (never split on spaces, punctuation, or CJK/Latin switches
                    # after enlarging/reformatting). Only split on wide column gaps.
                    span_size = max(6.0, float(span.get('size', 11) or 11))
                    last_x1 = None
                    for char in span.get('chars',()):
                        value = char.get('c', '')
                        if not value:
                            continue
                        if not value.isspace():
                            try:
                                cbox = pdf().Rect(char['bbox'])
                                if last_x1 is not None and (cbox.x0 - last_x1) > max(12.0, span_size * 1.8):
                                    append_token(pending)
                                    pending = []
                                last_x1 = cbox.x1
                            except (KeyError, TypeError, ValueError):
                                pass
                        pending.append(char)
                    append_token(pending)
        # Broken font encodings occasionally provide usable word extraction but
        # incomplete raw character records. Add only non-overlapping word boxes
        # so valid raw spans retain their original font size / color metadata.
        try:
            words=page.get_text('words',sort=False)
        except Exception:
            words=()
        for word in words:
            if len(word)<5 or not str(word[4]).strip():
                continue
            try:
                source_rect=pdf().Rect(word[:4])
            except (TypeError,ValueError):
                continue
            if source_rect.is_empty or source_rect.is_infinite:
                continue
            rect=self._display_rect(page,source_rect)
            duplicate=False
            for item in result:
                existing=pdf().Rect(item['rect'])
                overlap=(existing & rect).get_area()
                if overlap>.70*max(1,min(existing.get_area(),rect.get_area())):
                    duplicate=True
                    break
            if duplicate:
                continue
            value=str(word[4])
            if any(value in content and
                   (a & source_rect).get_area()>.2*max(1,source_rect.get_area())
                   for a,content in freetext):
                continue
            result.append({'text':value,'rect':tuple(rect),
                'source_rect':tuple(source_rect),
                'fontsize':max(4.0,min(96.0,source_rect.height*.78)),'color':0,
                'origin':(source_rect.x0,source_rect.y1),
                'block_no':int(word[5]) if len(word)>5 else -1,
                'line_no':int(word[6]) if len(word)>6 else -1,
                'span_no':-1,'char_count':len(value),'fallback_word':True})
        return self._group_ocr_spans(page, result)

    def pick_text(self, page_index, x, y):
        point=pdf().Point(x,y)
        matches=[]
        for s in self.text_spans(page_index):
            rect=pdf().Rect(s['rect'])
            if rect.contains(point): matches.append((rect.get_area(),s))
        return min(matches,key=lambda pair:pair[0])[1] if matches else None

    def inline_text_run(self, page_index, token):
        """Join the original same-style PDF span for inline editing only.

        Keep mixed-style spans separate to avoid erasing neighbouring formatting.
        Multi-line/vertical text remains separate because PDF is not a word processor.
        """
        if token.get('kind','text') != 'text' or token.get('fallback_word') or token.get('ocr_text'):
            return token
        page = self._page_for_content(page_index)
        try:
            block = page.get_text('rawdict')['blocks'][token['block_no']]
            line = block['lines'][token['line_no']]
            if tuple(line.get('dir', (1, 0))) != (1, 0): return token
            span = line['spans'][token['span_no']]
            chars = span['chars']
            text = ''.join(ch.get('c', '') for ch in chars)
            boxes = [pdf().Rect(ch['bbox']) for ch in chars if ch.get('bbox')]
            boxes = [box for box in boxes if not box.is_empty and not box.is_infinite]
            if not text.strip() or not boxes: return token
            rect = pdf().Rect(min(b.x0 for b in boxes), min(b.y0 for b in boxes),
                              max(b.x1 for b in boxes), max(b.y1 for b in boxes))
            run = dict(token)
            run.update(text=text, source_rect=tuple(rect), rect=tuple(self._display_rect(page, rect)),
                       origin=tuple(chars[0].get('origin', (rect.x0, rect.y1))))
            return run
        except (IndexError, KeyError, TypeError, ValueError):
            return token

    def replace_span(self, page_index, span, new_text, fontsize=None, box_width=None,
                     color=None, bold=False, italic=False, align='left', font_family=None):
        """Replace a PDF text run from an on-page text editor, atomically.

        Replacement is bounded to one extracted word / character object.
        """
        if not new_text or not new_text.strip():
            raise ValueError('新文字不可為空；要刪除請使用刪除選取')
        if span.get('ocr_text'):
            return self._edit_ocr_vector(page_index, [span], replacement=new_text.rstrip('\n'), fontsize=fontsize, color=color)
        p = pdf()
        original = p.Rect(span.get('source_rect',span['rect']))
        font_size = max(4.0, min(float(fontsize or span['fontsize']), 96.0))
        text = new_text.rstrip('\n')
        def perform():
            page = self._page_for_content(page_index)
            page.add_redact_annot(original, fill=False, cross_out=False)
            page.apply_redactions(images=p.PDF_REDACT_IMAGE_NONE,
                                  graphics=p.PDF_REDACT_LINE_ART_NONE,
                                  text=p.PDF_REDACT_TEXT_REMOVE)
            if '\n' in text:
                raise ValueError('字詞編輯不支援新增換行；請使用文字工具新增文字框')
            origin=span.get('origin') or (original.x0,original.y1)
            page.insert_text(origin,text,fontsize=font_size,
                fontname=_font_style(text,bold,italic,font_family=font_family),
                color=_rgb(span['color'] if color is None else color),overlay=True)
        self._edit(perform)

    def remove_span(self, page_index, span):
        if span.get('ocr_text'):
            return self._edit_ocr_vector(page_index, [span])
        p=pdf()
        def perform():
            page=self._page_for_content(page_index)
            page.add_redact_annot(p.Rect(span.get('source_rect',span['rect'])),fill=False,cross_out=False)
            page.apply_redactions(images=p.PDF_REDACT_IMAGE_NONE,
                                  graphics=p.PDF_REDACT_LINE_ART_NONE,
                                  text=p.PDF_REDACT_TEXT_REMOVE)
        self._edit(perform)

    def _ocr_vector_masks(self, page, span, drawings=None):
        """Find individual filled vector glyphs without covering table rules."""
        p = pdf()
        selected = p.Rect(span.get('source_rect', span['rect']))
        wanted = sum(not ch.isspace() for ch in span.get('text', ''))
        if not wanted or wanted > 120:
            raise ValueError('無法判定這段 OCR 文字的字形範圍，請改用較短的選取範圍。')
        candidates = []
        for drawing in drawings if drawings is not None else page.get_drawings():
            if 'f' not in drawing.get('type', ''):
                continue
            rect = p.Rect(drawing['rect'])
            if rect.is_empty or rect.width < 2 or rect.height < 2:
                continue
            if rect.width > rect.height * 2.0 or rect.height > selected.height * 1.5:
                continue
            cx, cy = (rect.x0 + rect.x1) / 2, (rect.y0 + rect.y1) / 2
            if not (selected.x0 - 3 <= cx <= selected.x1 + 2 and selected.y0 <= cy <= selected.y1):
                continue
            candidates.append(rect)
        candidates.sort(key=lambda r: r.x0)
        # A single neighbouring glyph may overlap an imprecise OCR box; do
        # not guess if the vector geometry is more ambiguous than that.
        if len(candidates) < wanted or len(candidates) > wanted + 1:
            raise ValueError('無法準確區分 OCR 文字與附近圖形，已保留原稿；請改選較短的文字。')
        return candidates[:wanted]

    @staticmethod
    def _sample_raster_colors(page, rect):
        """Sample background and foreground ink RGB (0..1) from a raster text box."""
        p = pdf()
        bg_rgb = (1.0, 1.0, 1.0)
        fg_rgb = (0.0, 0.0, 0.0)
        try:
            clip = p.Rect(max(0, rect.x0 - 2), max(0, rect.y0 - 2),
                          min(page.rect.width, rect.x1 + 2),
                          min(page.rect.height, rect.y1 + 2))
            pix = page.get_pixmap(clip=clip, alpha=False)
            w, h = pix.width, pix.height
            if w > 0 and h > 0:
                border = []
                for x in range(0, w, max(1, w // 8)):
                    border.append(pix.pixel(x, 0))
                    border.append(pix.pixel(x, h - 1))
                for y in range(0, h, max(1, h // 4)):
                    border.append(pix.pixel(0, y))
                    border.append(pix.pixel(w - 1, y))
                bg = tuple(sorted(c[ch] for c in border)[len(border) // 2] for ch in range(3))
                bg_rgb = tuple(v / 255.0 for v in bg)
                # Sample interior pixels farthest from background as foreground ink
                ink = []
                step_x = max(1, w // 40)
                step_y = max(1, h // 16)
                for y in range(1, max(2, h - 1), step_y):
                    for x in range(1, max(2, w - 1), step_x):
                        px = pix.pixel(x, y)
                        dist = abs(px[0] - bg[0]) + abs(px[1] - bg[1]) + abs(px[2] - bg[2])
                        if dist > 60:
                            ink.append((dist, px))
                if ink:
                    ink.sort(key=lambda t: t[0], reverse=True)
                    top = [px for _, px in ink[:max(5, len(ink) // 3)]]
                    fg = tuple(sorted(c[ch] for c in top)[len(top) // 2] for ch in range(3))
                    fg_rgb = tuple(v / 255.0 for v in fg)
        except Exception:
            pass
        return bg_rgb, fg_rgb

    def _edit_ocr_vector(self, page_index, spans, replacement=None, fontsize=None, color=None):
        p = pdf()
        if replacement is not None and ('\n' in replacement or not replacement.strip()):
            raise ValueError('請輸入單行文字。')
        page = self._page_for_content(page_index)
        masks = []
        vector_mode = True
        try:
            for span in spans:
                masks.extend(self._ocr_vector_masks(page, span))
        except (ValueError, TypeError, KeyError):
            vector_mode = False
            masks = [p.Rect(span.get('source_rect', span['rect'])) for span in spans]
            if not masks:
                raise ValueError('找不到可編輯的 OCR 文字區域。')
        if not vector_mode:
            if replacement is not None and len(spans) != 1:
                raise ValueError('一次只能修改一段 OCR 文字。')
            rect = masks[0]
            bg_rgb, sampled_fg = self._sample_raster_colors(page, rect)
            fg_rgb = _rgb(color) if color is not None else sampled_fg
            est_size = max(5.0, min(72.0, rect.height * 0.92))
            orig_txt = spans[0].get('text', '')
            if orig_txt.strip() and rect.width > 2.0:
                try:
                    w10 = p.get_text_length(orig_txt, fontname=_font_for(orig_txt), fontsize=10.0)
                    if w10 > 0:
                        est_size = min(est_size, max(5.0, 10.0 * rect.width / w10 * 1.04))
                except Exception:
                    pass
            if fontsize and spans[0].get('fontsize') and abs(float(fontsize) - float(spans[0]['fontsize'])) >= 0.6:
                glyph_size = max(5.0, min(72.0, float(fontsize)))
            else:
                glyph_size = est_size
            per_mask_bg = [bg_rgb if i == 0 else self._sample_raster_colors(page, r)[0]
                           for i, r in enumerate(masks)]
            def perform_raster():
                pg = self._page_for_content(page_index)
                for r, m_bg in zip(masks, per_mask_bg):
                    # Pad mask slightly so upper/lower anti-aliased strokes of the
                    # original raster text are completely erased without ghosting.
                    pad_r = p.Rect(
                        max(0.0, r.x0 - 1.5),
                        max(0.0, r.y0 - max(2.5, r.height * 0.22)),
                        min(pg.rect.width, r.x1 + 2.0),
                        min(pg.rect.height, r.y1 + max(1.5, r.height * 0.14)),
                    )
                    pg.add_redact_annot(pad_r, fill=m_bg, cross_out=False)
                pg.apply_redactions(
                    images=p.PDF_REDACT_IMAGE_PIXELS,
                    graphics=p.PDF_REDACT_LINE_ART_NONE,
                    text=p.PDF_REDACT_TEXT_REMOVE)
                if replacement:
                    fontname = _font_for(replacement)
                    # Center replacement text vertically on the original visual line
                    baseline_y = min(pg.rect.height - 2.0,
                                     rect.y0 + max(glyph_size * 0.78, (rect.height + glyph_size * 0.72) * 0.5))
                    pg.insert_text((rect.x0, baseline_y), replacement,
                                   fontsize=glyph_size, fontname=fontname,
                                   color=fg_rgb, overlay=True)
            self._edit(perform_raster)
            return
        if replacement is not None and len(spans) != 1:
            raise ValueError('一次只能修改一段 OCR 文字。')
        left, right = min(r.x0 for r in masks), max(r.x1 for r in masks)
        top, bottom = min(r.y0 for r in masks), max(r.y1 for r in masks)
        next_glyph = None
        for drawing in page.get_drawings():
            if 'f' not in drawing.get('type', ''):
                continue
            box = p.Rect(drawing['rect'])
            if box.width < 2 or box.height < 2 or box.width > box.height * 2:
                continue
            if box.x0 >= right + .1 and min(bottom, box.y1) - max(top, box.y0) > min(bottom-top, box.height) * .5:
                next_glyph = min(next_glyph, box.x0) if next_glyph is not None else box.x0
        glyph_size = max(4, min(72, (bottom - top) * 1.06))
        if fontsize and spans[0].get('fontsize'):
            glyph_size *= max(.5, min(2, float(fontsize) / float(spans[0]['fontsize'])))
        def perform():
            page = self._page_for_content(page_index)
            for rect in masks:
                # Small tolerance ensures the original glyph paths are fully
                # covered; long rules remain because only covered paths go.
                expanded = p.Rect(rect.x0-.15, rect.y0-.15, rect.x1+.15, rect.y1+.15)
                page.add_redact_annot(expanded, fill=False, cross_out=False)
            page.apply_redactions(images=p.PDF_REDACT_IMAGE_NONE,
                graphics=p.PDF_REDACT_LINE_ART_REMOVE_IF_COVERED,
                text=p.PDF_REDACT_TEXT_REMOVE)
            if replacement:
                fontname = _font_for(replacement)
                length = p.get_text_length(replacement, fontname=fontname, fontsize=glyph_size)
                # Do not silently overlap unrelated text when replacement grows.
                allowed = max(right - left + glyph_size * .8, float(spans[0].get('rect')[2]) - left)
                if next_glyph is not None:
                    allowed = min(allowed, max(1, next_glyph - left - .8))
                if length > allowed and allowed > 0:
                    glyph_size_adjusted = glyph_size * allowed / length
                    if glyph_size_adjusted < 4:
                        raise ValueError('新文字太長，無法放入原位置；已保留原稿。')
                else:
                    glyph_size_adjusted = glyph_size
                vec_fg = _rgb(color) if color is not None else self._sample_raster_colors(page, p.Rect(left, top, right, bottom))[1]
                page.insert_text((left, bottom-.4), replacement, fontname=fontname,
                                 fontsize=glyph_size_adjusted, color=vec_fg, overlay=True)
        self._edit(perform)
        return True

    def insert_text(self, page_index, x, y, text, fontsize=12, width=230, height=100,
                    color='#000000', bold=False, italic=False, align='left', font_family=None):
        if not text or not text.strip(): raise ValueError('請輸入文字')
        p=pdf()
        def perform():
            page=self._page_for_content(page_index)
            display_rect=p.Rect(float(x),float(y),min(page.rect.width-3,float(x)+float(width)),
                        min(page.rect.height-3,float(y)+float(height)))
            rect=self._content_rect(page,display_rect)
            if rect.width<30 or rect.height<15: raise ValueError('頁面剩餘空間不足')
            leftover=page.insert_textbox(rect,text,fontname=_font_style(text,bold,italic,font_family=font_family),
                         fontsize=float(fontsize),color=_rgb(color),
                         align={'left':0,'center':1,'right':2}.get(align,0),lineheight=1.2)
            if leftover<0: raise ValueError('文字超出框線，已取消新增')
        self._edit(perform)

    def reformat_spans(self,page_index,spans,color=None,bold=False,italic=False,align='left',fontsize=None,font_family=None):
        if not spans:return False
        if any(item.get('ocr_text') for item in spans):
            p = pdf()
            page_ref = self._page_for_content(page_index)
            ocr_entries = []
            for item in spans:
                if item.get('kind', 'text') != 'text' or not item.get('text', '').strip():
                    continue
                r = p.Rect(item.get('source_rect', item['rect']))
                bg_rgb, sampled_fg = self._sample_raster_colors(page_ref, r)
                fg_rgb = _rgb(color) if color is not None else sampled_fg
                size = float(fontsize) if fontsize is not None else float(item.get('fontsize', r.height * 0.92))
                if not 4 <= size <= 96:
                    raise ValueError('字級需在 4～96 範圍內')
                ocr_entries.append((item, r, bg_rgb, fg_rgb, size))
            if not ocr_entries:
                return False
            def perform_ocr_reformat():
                pg = self._page_for_content(page_index)
                for item, r, bg_rgb, _fg, _sz in ocr_entries:
                    if item.get('ocr_text'):
                        pad_r = p.Rect(
                            max(0.0, r.x0 - 1.5),
                            max(0.0, r.y0 - max(2.5, r.height * 0.22)),
                            min(pg.rect.width, r.x1 + 2.0),
                            min(pg.rect.height, r.y1 + max(1.5, r.height * 0.14)),
                        )
                        pg.add_redact_annot(pad_r, fill=bg_rgb, cross_out=False)
                    else:
                        pg.add_redact_annot(r, fill=False, cross_out=False)
                pg.apply_redactions(
                    images=p.PDF_REDACT_IMAGE_PIXELS,
                    graphics=p.PDF_REDACT_LINE_ART_NONE,
                    text=p.PDF_REDACT_TEXT_REMOVE)
                for item, r, _bg, fg_rgb, size in ocr_entries:
                    txt = item['text']
                    baseline_y = min(pg.rect.height - 2.0,
                                     r.y0 + max(size * 0.78, (r.height + size * 0.72) * 0.5))
                    pg.insert_text((r.x0, baseline_y), txt, fontsize=size,
                                   fontname=_font_style(txt, bold, italic, font_family=font_family),
                                   color=fg_rgb, overlay=True)
            self._edit(perform_ocr_reformat)
            return True
        p=pdf()
        boxlist=[]
        for item in spans:
            if item.get('kind','text') != 'text':raise ValueError('只支援文字格式')
            if not item.get('text','').strip():continue
            boxlist.append((p.Rect(item.get('source_rect',item['rect'])),item))
        if not boxlist:return False
        def perform():
            page=self._page_for_content(page_index)
            for rect,item in boxlist:
                page.add_redact_annot(rect,fill=False,cross_out=False)
            page.apply_redactions(images=p.PDF_REDACT_IMAGE_NONE,
                   graphics=p.PDF_REDACT_LINE_ART_NONE,
                   text=p.PDF_REDACT_TEXT_REMOVE)
            for rect,item in boxlist:
                text=item['text']
                size=float(fontsize) if fontsize is not None else float(item['fontsize'])
                if not 4<=size<=96:raise ValueError('字級需在 4～96 範圍內')
                origin=item.get('origin') or (rect.x0,rect.y1)
                page.insert_text(origin,text,fontsize=size,
                     fontname=_font_style(text,bold,italic,font_family=font_family),
                     color=_rgb(item['color'] if color is None else color),overlay=True)
        self._edit(perform)
        return True

    def insert_image(self, page_index, x, y, image_path, width=180, height=None):
        image_path=os.path.abspath(image_path)
        if not os.path.isfile(image_path): raise FileNotFoundError(image_path)
        p=pdf()
        def perform():
            page=self._page_for_content(page_index)
            pix=p.Pixmap(image_path)
            if pix.width<1 or pix.height<1: raise ValueError('圖片尺寸異常')
            desired_height=float(height) if height else float(width)*pix.height/pix.width
            rect=p.Rect(x,y,min(x+float(width),page.rect.width-2),
                        min(y+desired_height,page.rect.height-2))
            if rect.width<5 or rect.height<5: raise ValueError('圖片放置區域太小')
            page.insert_image(rect,filename=image_path,keep_proportion=True,overlay=True)
        self._edit(perform)

    def image_blocks(self, page_index, include_bytes=True):
        """Images with displayed bounds; do not retain bytes until editing."""
        page=self._page_for_content(page_index)
        result=[]
        for block in page.get_text('dict')['blocks']:
            if block.get('type') != 1 or not block.get('image'):
                continue
            source_rect=pdf().Rect(block['bbox'])
            entry = {'rect':tuple(self._display_rect(page,source_rect)),
                     'source_rect':tuple(source_rect),'ext':block.get('ext','png')}
            if include_bytes:
                entry['image'] = block['image']
            result.append(entry)
        return result

    def pick_image(self, page_index, x, y):
        p=pdf().Point(float(x),float(y))
        matching=[]
        for image in self.image_blocks(page_index):
            rect=pdf().Rect(image['rect'])
            if rect.contains(p):matching.append((rect.get_area(),image))
        return min(matching,key=lambda pair:pair[0])[1] if matching else None

    def edit_image(self, page_index, image, replacement=None,
                   x=None,y=None,width=None):
        """Delete, replace, move or resize a selected displayed image.

        The original page image area is cleared without removing nearby text
        or line-art. In rare overlapping-content layouts, warn users to check
        the visual result before saving the edited copy.
        """
        p=pdf()
        old_display_rect=p.Rect(image['rect'])
        old_rect=p.Rect(image.get('source_rect',image['rect']))
        # A redaction affects every raster object crossing the rectangle. For
        # safety, refuse an ambiguous layer stack rather than remove a second
        # nearby image while moving / replacing the selected picture.
        matched_selected=False
        for other in self.image_blocks(page_index,include_bytes=False):
            other_rect=p.Rect(other['rect'])
            same=(max(abs(other_rect[k]-old_display_rect[k]) for k in range(4)) < .2)
            if same and not matched_selected:
                matched_selected=True
                continue
            intersect=other_rect & old_display_rect
            if (not intersect.is_empty and intersect.get_area() >
                    min(other_rect.get_area(),old_rect.get_area())*.09):
                raise ValueError('圖片互相重疊，無法安全分別修改；請先確認圖片層次。')
        if not matched_selected:
            raise ValueError('圖片已更新，請重新選取。')
        if x is None:x=old_display_rect.x0
        if y is None:y=old_display_rect.y0
        if width is None:width=old_display_rect.width
        if replacement:
            replacement=os.path.abspath(replacement)
            if not os.path.isfile(replacement):raise FileNotFoundError(replacement)
            img_data=Path(replacement).read_bytes()
            img_pix=p.Pixmap(img_data)
            ratio=img_pix.height/img_pix.width
        else:
            img_data=image['image']
            ratio=old_display_rect.height/old_display_rect.width
        def perform():
            page=self._page_for_content(page_index)
            page.add_redact_annot(old_rect,fill=False,cross_out=False)
            # Remove the old image rather than pixel-masking its old rectangle.
            # Keep underlaid text and graphics unchanged (especially for stamps).
            page.apply_redactions(images=p.PDF_REDACT_IMAGE_REMOVE,
                                  graphics=p.PDF_REDACT_LINE_ART_NONE,
                                  text=p.PDF_REDACT_TEXT_NONE)
            # replacement=None + width=0 intentionally means delete.
            if float(width)>0:
                display_rect=p.Rect(float(x),float(y),float(x)+float(width),
                            float(y)+float(width)*ratio)
                if (display_rect.x0<0 or display_rect.y0<0 or display_rect.x1>page.rect.width
                        or display_rect.y1>page.rect.height or display_rect.is_empty):
                    raise ValueError('新的圖片位置或大小超出頁面')
                rect=self._content_rect(page,display_rect)
                page.insert_image(rect,stream=img_data,overlay=True,
                                  keep_proportion=True)
        self._edit(perform)

    def delete_image(self,page_index,image):
        self.edit_image(page_index,image,width=0)

    def editable_objects(self, page_index):
        """On-page selectable text runs and images, with stable per-render ids."""
        items = []
        for n, span in enumerate(self.text_spans(page_index)):
            items.append(dict(span, kind='text', index=n))
        for n, im in enumerate(self.image_blocks(page_index, include_bytes=False)):
            items.append(dict(im, kind='image', index=n))
        # Native annotations remain editable after PDF save/reopen. Their xref
        # is a persistent identifier (unlike transient text/image indexes).
        for ann in self._page(page_index).annots() or ():
            if ann.type[1] not in ('Popup', 'Widget'):
                items.append({'kind':'annotation', 'index':int(ann.xref),
                              'xref':int(ann.xref), 'rect':tuple(ann.rect),
                              'annot_type':ann.type[1],
                              'text':(ann.info or {}).get('content','')})
        # AcroForm values are not normal page-content text and therefore do not
        # appear in get_text().  Expose text-like fields as directly editable
        # objects instead of making visible field values impossible to select.
        for widget in self._page(page_index).widgets() or ():
            if widget.field_type_string in ('Text','ComboBox','ListBox'):
                items.append({'kind':'form','index':int(widget.xref),
                              'xref':int(widget.xref),'rect':tuple(widget.rect),
                              'field_name':widget.field_name or '',
                              'field_type':widget.field_type_string,
                              'text':str(widget.field_value or ''),
                              'fontsize':float(widget.text_fontsize or 11)})
        return items

    def _resolve_objects(self, page_index, selections):
        all_items = self.editable_objects(page_index)
        keys = {(entry['kind'], int(entry['index'])) for entry in selections}
        if len(keys) != len(selections):
            raise ValueError('選取物件重複，請重新選取')
        lookup = {(entry['kind'], entry['index']): entry for entry in all_items}
        selected = []
        image_bytes = None
        for entry in selections:
            key = (entry['kind'], int(entry['index']))
            if key not in lookup:
                raise ValueError('頁面內容已更新，請重新選取物件')
            current = lookup[key]
            before = pdf().Rect(entry['rect'])
            if abs(before.x0-current['rect'][0]) > .2 or abs(before.y0-current['rect'][1]) > .2:
                raise ValueError('物件位置已改變，請重新選取')
            if current['kind'] == 'image':
                if image_bytes is None:
                    image_bytes = self.image_blocks(page_index, include_bytes=True)
                if current['index'] >= len(image_bytes):
                    raise ValueError('圖片索引已失效，請重新選取')
                current = dict(current, image=image_bytes[current['index']]['image'])
            selected.append(current)
        return all_items, selected, keys

    def _check_separate_objects(self, all_items, selected_keys, selected):
        """Avoid redacting unrelated overlapping content, rather than damaging it."""
        image_only = bool(selected) and all(item['kind'] == 'image' for item in selected)
        text_only = bool(selected) and all(item['kind'] == 'text' for item in selected)
        for candidate in all_items:
            if (candidate['kind'], candidate['index']) in selected_keys:
                continue
            # Raster pictures are a separate PDF content category. Moving or
            # deleting an image must NOT redact underlying text or annotations.
            # Likewise, moving/deleting visible text placed over a slide/scan
            # background image uses PDF_REDACT_IMAGE_NONE and must not be blocked.
            if image_only and candidate['kind'] != 'image':
                continue
            if text_only and candidate['kind'] == 'image':
                continue
            rect = pdf().Rect(candidate['rect'])
            for item in selected:
                original = pdf().Rect(item['rect'])
                intersection = rect & original
                if not intersection.is_empty and intersection.get_area() > min(rect.get_area(), original.get_area()) * .09:
                    raise ValueError('所選物件和其他內容重疊。為保護原版面，請改用單獨編輯或選取相關內容一起處理。')

    def transform_objects(self, page_index, selections, dx=0, dy=0,
                          scale=1.0, anchor=None):
        """Move or uniformly resize selected text/images as one undoable edit.

        No whole-page flattening is performed. Existing PDF text remains text.
        """
        if not selections:
            return False
        if all(entry.get('kind') == 'annotation' for entry in selections):
            scale=float(scale);dx=float(dx);dy=float(dy)
            if not .25 <= scale <= 5:
                raise ValueError('縮放範圍為 25%～500%')
            page=self._page_for_content(page_index)
            all_ann={a.xref:a for a in (page.annots() or ())}
            original=[(all_ann[int(v['xref'])].xref,
                       pdf().Rect(all_ann[int(v['xref'])].rect)) for v in selections]
            left=min(r.x0 for _,r in original);top=min(r.y0 for _,r in original)
            ax,ay=tuple(anchor) if anchor is not None else (left,top)
            placements=[]
            for xref,rect in original:
                target=pdf().Rect(ax+(rect.x0-ax)*scale+dx,ay+(rect.y0-ay)*scale+dy,
                      ax+(rect.x1-ax)*scale+dx,ay+(rect.y1-ay)*scale+dy)
                if not page.rect.contains(target) or target.width<2 or target.height<2:
                    raise ValueError('移動／縮放超出頁面範圍')
                placements.append((xref,target))
            def perform():
                page=self._page_for_content(page_index)
                for xref,target in placements:
                    for ann in page.annots() or ():
                        if ann.xref==xref:
                            ann.set_rect(target)
                            ann.update()
                            break
                    else:raise ValueError('註解已不存在')
            self._edit(perform)
            return True
        p = pdf()
        all_items, selected, keys = self._resolve_objects(page_index, selections)
        if all(item.get('ocr_text') for item in selected):
            scale = float(scale)
            dx, dy = float(dx), float(dy)
            if not .25 <= scale <= 5:
                raise ValueError('縮放範圍為 25%～500%')
            if abs(dx) < .01 and abs(dy) < .01 and abs(scale - 1) < .001:
                return False
            page_ref = self._page_for_content(page_index)
            page_rect = page_ref.rect
            rects = [p.Rect(item['rect']) for item in selected]
            box = p.Rect(min(r.x0 for r in rects), min(r.y0 for r in rects),
                         max(r.x1 for r in rects), max(r.y1 for r in rects))
            ax, ay = tuple(anchor) if anchor is not None else (box.x0, box.y0)
            ocr_moves = []
            for item, original in zip(selected, rects):
                target = p.Rect(ax + (original.x0 - ax) * scale + dx,
                                ay + (original.y0 - ay) * scale + dy,
                                ax + (original.x1 - ax) * scale + dx,
                                ay + (original.y1 - ay) * scale + dy)
                if (target.x0 < 0 or target.y0 < 0 or target.x1 > page_rect.width
                        or target.y1 > page_rect.height or target.width < 1 or target.height < 1):
                    raise ValueError('移動／縮放會超出 PDF 頁面範圍，已取消')
                src_r = p.Rect(item.get('source_rect', original))
                bg_rgb, fg_rgb = self._sample_raster_colors(page_ref, src_r)
                new_fs = max(5.0, min(96.0, float(item.get('fontsize', src_r.height * 0.92)) * scale))
                ocr_moves.append((item, src_r, target, bg_rgb, fg_rgb, new_fs))
            def perform_ocr_move():
                pg = self._page_for_content(page_index)
                for _item, src_r, _target, bg_rgb, _fg_rgb, _fs in ocr_moves:
                    pad_r = p.Rect(
                        max(0.0, src_r.x0 - 1.5),
                        max(0.0, src_r.y0 - max(2.5, src_r.height * 0.22)),
                        min(pg.rect.width, src_r.x1 + 2.0),
                        min(pg.rect.height, src_r.y1 + max(1.5, src_r.height * 0.14)),
                    )
                    pg.add_redact_annot(pad_r, fill=bg_rgb, cross_out=False)
                pg.apply_redactions(
                    images=p.PDF_REDACT_IMAGE_PIXELS,
                    graphics=p.PDF_REDACT_LINE_ART_NONE,
                    text=p.PDF_REDACT_TEXT_REMOVE)
                for item, _src_r, target, _bg_rgb, fg_rgb, new_fs in ocr_moves:
                    txt = item.get('text', '')
                    if not txt.strip():
                        continue
                    src_target = self._content_rect(pg, target)
                    fontname = _font_for(txt)
                    baseline_y = min(pg.rect.height - 2.0,
                                     src_target.y0 + max(new_fs * 0.78, (src_target.height + new_fs * 0.72) * 0.5))
                    pg.insert_text((src_target.x0, baseline_y), txt,
                                   fontsize=new_fs, fontname=fontname,
                                   color=fg_rgb, overlay=True)
            self._edit(perform_ocr_move)
            return True
        if any(item.get('ocr_text') for item in selected):
            raise ValueError('請單獨移動 OCR 文字，勿與一般物件混合選取。')
        self._check_separate_objects(all_items, keys, selected)
        scale = float(scale)
        dx, dy = float(dx), float(dy)
        if not .25 <= scale <= 5:
            raise ValueError('縮放範圍為 25%～500%')
        if abs(dx) < .01 and abs(dy) < .01 and abs(scale-1) < .001:
            return False
        rects = [p.Rect(item['rect']) for item in selected]
        box = p.Rect(min(r.x0 for r in rects), min(r.y0 for r in rects),
                     max(r.x1 for r in rects), max(r.y1 for r in rects))
        ax, ay = tuple(anchor) if anchor is not None else (box.x0, box.y0)
        page_rect = self._page_for_content(page_index).rect
        placements=[]
        for item, original in zip(selected,rects):
            target = p.Rect(ax+(original.x0-ax)*scale+dx,
                            ay+(original.y0-ay)*scale+dy,
                            ax+(original.x1-ax)*scale+dx,
                            ay+(original.y1-ay)*scale+dy)
            if (target.x0 < 0 or target.y0 < 0 or target.x1 > page_rect.width
                    or target.y1 > page_rect.height or target.width < 1 or target.height < 1):
                raise ValueError('移動／縮放會超出 PDF 頁面範圍，已取消')
            if item['kind'] == 'text' and not 4 <= float(item['fontsize'])*scale <= 96:
                raise ValueError('調整後文字大小超出可編輯範圍')
            placements.append((item,original,target))

        def perform():
            page = self._page_for_content(page_index)
            for item, original, target in placements:
                if item['kind'] != 'annotation':
                    source_original=p.Rect(item.get('source_rect',
                        tuple(self._content_rect(page,original))))
                    page.add_redact_annot(source_original, fill=False, cross_out=False)
            if any(item['kind'] != 'annotation' for item,_,_ in placements):
                image_only = all(item['kind'] == 'image' for item,_,_ in placements)
                text_only = all(item['kind'] == 'text' for item,_,_ in placements)
                page.apply_redactions(
                    images=(p.PDF_REDACT_IMAGE_REMOVE if image_only
                            else p.PDF_REDACT_IMAGE_NONE if text_only
                            else p.PDF_REDACT_IMAGE_PIXELS),
                    graphics=p.PDF_REDACT_LINE_ART_NONE,
                    text=(p.PDF_REDACT_TEXT_NONE if image_only
                          else p.PDF_REDACT_TEXT_REMOVE))
            for item, original, target in placements:
                if item['kind'] == 'annotation':
                    found=False
                    for ann in page.annots() or ():
                        if ann.xref==int(item['xref']):
                            ann.set_rect(target)
                            ann.update()
                            found=True
                            break
                    if not found:raise ValueError('註解未能保留，已回復原稿')
                elif item['kind'] == 'image':
                    page.insert_image(self._content_rect(page,target),
                                      stream=item['image'], overlay=True,
                                      keep_proportion=True)
                else:
                    source_original=p.Rect(item.get('source_rect',
                        tuple(self._content_rect(page,original))))
                    source_target=self._content_rect(page,target)
                    origin = item.get('origin') or (source_original.x0,source_original.y1)
                    baseline_offset = float(origin[1])-source_original.y0
                    baseline = source_target.y0 + baseline_offset*scale
                    baseline = min(max(source_target.y0 + 1, baseline), page.mediabox.height - 1)
                    page.insert_text((source_target.x0,baseline), item['text'],
                                     fontname=_font_for(item['text']),
                                     fontsize=float(item['fontsize'])*scale,
                                     color=_rgb(item['color']), overlay=True)
        self._edit(perform)
        return True

    def delete_objects(self, page_index, selections):
        if not selections:
            return False
        if all(entry.get('ocr_text') for entry in selections):
            _, selected, _ = self._resolve_objects(page_index, selections)
            return self._edit_ocr_vector(page_index, selected)
        if all(entry.get('kind') == 'annotation' for entry in selections):
            xrefs={int(v['xref']) for v in selections}
            def perform():
                page=self._page_for_content(page_index)
                for ann in list(page.annots() or ()): 
                    if ann.xref in xrefs: page.delete_annot(ann)
            self._edit(perform)
            return True
        p = pdf()
        all_items, selected, keys = self._resolve_objects(page_index, selections)
        if any(item.get('ocr_text') for item in selected):
            raise ValueError('OCR 搜尋文字覆蓋在原始圖形上，無法安全刪除原圖文字。')
        self._check_separate_objects(all_items, keys, selected)
        def perform():
            page = self._page_for_content(page_index)
            xrefs={int(entry['xref']) for entry in selected if entry['kind']=='annotation'}
            for ann in list(page.annots() or ()):
                if ann.xref in xrefs:page.delete_annot(ann)
            for entry in selected:
                if entry['kind'] != 'annotation':
                    page.add_redact_annot(p.Rect(entry.get('source_rect',
                        tuple(self._content_rect(page,entry['rect'])))),
                        fill=False, cross_out=False)
            if any(entry['kind'] != 'annotation' for entry in selected):
                image_only = all(entry['kind'] == 'image' for entry in selected)
                text_only = all(entry['kind'] == 'text' for entry in selected)
                page.apply_redactions(
                    images=(p.PDF_REDACT_IMAGE_REMOVE if image_only
                            else p.PDF_REDACT_IMAGE_NONE if text_only
                            else p.PDF_REDACT_IMAGE_PIXELS),
                    graphics=p.PDF_REDACT_LINE_ART_NONE,
                    text=(p.PDF_REDACT_TEXT_NONE if image_only
                          else p.PDF_REDACT_TEXT_REMOVE))
        self._edit(perform)
        return True

    def insert_blank_page(self, index, width=None, height=None):
        def perform():
            ref=self._page(min(index,max(0,len(self.doc)-1))).rect
            self.doc.new_page(pno=max(0,min(int(index),len(self.doc))),
                              width=float(width or ref.width),height=float(height or ref.height))
        self._edit(perform)

    def delete_page(self, index):
        if len(self.doc)<=1: raise ValueError('不可刪除 PDF 最後一頁')
        self._edit(lambda:self.doc.delete_page(int(index)))

    def move_page(self, index, new_index):
        index=int(index);new_index=int(new_index)
        self._page(index);self._page(new_index)
        if index==new_index:return
        def perform():
            order=list(range(len(self.doc)))
            entry=order.pop(index)
            order.insert(new_index,entry)
            self.doc.select(order)
        self._edit(perform)

    def rotate_page(self,index,degrees):
        def perform():
            page=self._page(index)
            page.set_rotation((page.rotation+int(degrees))%360)
        self._edit(perform)

    def merge_pdf(self, path, at=None):
        other=os.path.abspath(path)
        if other==self.source: raise ValueError('不能重複匯入目前的原始 PDF')
        assert_unsigned(other)
        def perform():
            with pdf().open(other) as src:
                if len(src)+len(self.doc)>10000:
                    raise ValueError('合併後頁數過多')
                self.doc.insert_pdf(src,start_at=len(self.doc) if at is None else int(at))
        self._edit(perform)

    def save_as(self, path):
        path=os.path.abspath(path)
        if os.path.normcase(path)==os.path.normcase(self.source):
            raise ValueError('編輯器不覆寫原稿；請另存為新 PDF')
        if os.path.exists(path):
            raise FileExistsError('輸出檔案已存在，請改用新名稱以保留原版本')
        os.makedirs(os.path.dirname(path),exist_ok=True)
        handle,temp_path=tempfile.mkstemp(prefix='.PDFQuickSign_Edit_',suffix='.pdf',
                                           dir=os.path.dirname(path))
        os.close(handle)
        try:
            self.doc.save(temp_path,garbage=3,deflate=True)
            # Exclusive creation ensures that a concurrently-created or signed
            # destination is never silently replaced.
            fd=os.open(path,os.O_CREAT|os.O_EXCL|os.O_WRONLY,0o600)
            try:
                with open(temp_path,'rb') as infile, os.fdopen(fd,'wb') as outfile:
                    import shutil
                    shutil.copyfileobj(infile,outfile)
            except Exception:
                try: os.unlink(path)
                except OSError: pass
                raise
            self.last_saved=path
            self.dirty=False
            return path
        finally:
            try:os.unlink(temp_path)
            except FileNotFoundError:pass

    def extract_pages(self, first, last, destination):
        first=int(first);last=int(last)
        if first<0 or last>=len(self.doc) or last<first:
            raise ValueError('分割頁碼超出範圍')
        destination=os.path.abspath(destination)
        if os.path.exists(destination) or os.path.normcase(destination)==os.path.normcase(self.source):
            raise ValueError('分割輸出不得覆蓋既有檔案或原稿')
        os.makedirs(os.path.dirname(destination),exist_ok=True)
        with pdf().open() as out:
            out.insert_pdf(self.doc,from_page=first,to_page=last)
            out.save(destination,garbage=3,deflate=True)
        return destination
