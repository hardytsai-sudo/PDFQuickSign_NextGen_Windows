"""Optional AI-PC layout parsing; the local OCR engine supplies text boxes."""
from __future__ import annotations

import base64
import io
import json
import math
import secrets
import urllib.parse
import zipfile


def _origin(ai_url):
    from document_workspace import _validate_url, IntegrationError
    url = _validate_url(ai_url)
    parsed = urllib.parse.urlsplit(url)
    if not url or parsed.path not in ('', '/v1'):
        raise IntegrationError('AI API 位址須為 Gateway 主機或其 /v1 路徑。')
    return urllib.parse.urlunsplit((parsed.scheme, parsed.netloc, '', '', ''))


def _rasterize(source):
    import pymupdf
    from document_workspace import IntegrationError
    with pymupdf.open(source) as original, pymupdf.open() as raster:
        if not 1 <= len(original) <= 100:
            raise IntegrationError('AI 版面解析支援 1 至 100 頁。')
        for page in original:
            scale = min(2.0, (5_000_000 / max(1, page.rect.width * page.rect.height)) ** .5)
            pix = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale), alpha=False)
            out = raster.new_page(width=page.rect.width, height=page.rect.height)
            out.insert_image(out.rect, stream=pix.tobytes('png'))
        data = raster.tobytes(garbage=3, deflate=True)
    if len(data) > 25 * 1024 * 1024:
        raise IntegrationError('AI 版面解析影像超過 25 MB，請減少頁數後重試。')
    return data


def _regions(pages, page_count, engine):
    from document_workspace import IntegrationError
    if not isinstance(pages, list) or len(pages) != page_count:
        raise IntegrationError('AI 版面解析頁數與原稿不一致，已停止處理。')
    output = []
    for index, page in enumerate(pages):
        if not isinstance(page, dict) or page.get('page_idx', index) != index:
            raise IntegrationError('AI 版面解析頁面順序無效。')
        blocks = page.get('blocks')
        if not isinstance(blocks, list) or len(blocks) > 5000:
            raise IntegrationError('AI 版面區塊資料無效。')
        regions = []
        for block in blocks:
            if not isinstance(block, dict): continue
            box = block.get('bbox')
            if not isinstance(box, (list, tuple)) or len(box) != 4: continue
            try: x0, y0, x1, y1 = (float(x) for x in box)
            except (ValueError, TypeError): continue
            if not all(math.isfinite(v) for v in (x0, y0, x1, y1)): continue
            if not (0 <= x0 < x1 <= 1 and 0 <= y0 < y1 <= 1): continue
            regions.append({'bbox':[x0,y0,x1,y1], 'type':str(block.get('type','text'))[:40]})
        output.append({'page_idx':index, 'regions':regions})
    if not any(p['regions'] for p in output):
        raise IntegrationError('AI 服務未提供有效的版面座標，無法使用。')
    return {'schema':'pdfqs-ocr-layout-v1', 'engine':engine, 'pages':output}


def analyze(source, ai_url, engine):
    from document_workspace import _http, IntegrationError
    import pymupdf
    if engine not in ('mineru', 'paddle'):
        raise IntegrationError('不支援的 AI OCR 服務。')
    with pymupdf.open(source) as doc: page_count = len(doc)
    data = _rasterize(source)
    base = _origin(ai_url)
    if engine == 'mineru':
        boundary = '----PDFQS' + secrets.token_hex(16)
        body = (f'--{boundary}\r\nContent-Disposition: form-data; name="file"; filename="document.pdf"\r\n'
                'Content-Type: application/pdf\r\n\r\n').encode() + data + f'\r\n--{boundary}--\r\n'.encode()
        raw, mime, _ = _http('POST', base+'/v1/document/parse', body,
                             {'Content-Type':f'multipart/form-data; boundary={boundary}'}, timeout=180,
                             max_bytes=40*1024*1024)
        try:
            with zipfile.ZipFile(io.BytesIO(raw)) as archive:
                entry = archive.getinfo('structured_content.json')
                if entry.file_size > 10*1024*1024: raise ValueError('result too large')
                obj = json.loads(archive.read(entry))
        except (ValueError, KeyError, zipfile.BadZipFile, UnicodeError) as exc:
            raise IntegrationError('MinerU 未回傳有效的結構化版面資料。') from exc
        return _regions(obj.get('pages'), page_count, engine)
    payload = json.dumps({'file':base64.b64encode(data).decode('ascii'), 'fileType':0}).encode()
    raw, mime, _ = _http('POST', base+'/paddleocr/v1/layout-parsing', payload,
                         {'Content-Type':'application/json'}, timeout=180, max_bytes=40*1024*1024)
    try:
        obj = json.loads(raw)
        pages = obj['result']['layoutParsingResults']
        normalized = []
        for i, item in enumerate(pages):
            result = item['prunedResult']
            width, height = float(result['width']), float(result['height'])
            if width <= 0 or height <= 0: raise ValueError('bad page size')
            blocks = []
            for block in result['parsing_res_list']:
                box = block['block_bbox']
                if len(box) == 4 and all(isinstance(v, (int,float)) for v in box):
                    x0,y0,x1,y1 = box
                else:
                    x0=min(v[0] for v in box);y0=min(v[1] for v in box)
                    x1=max(v[0] for v in box);y1=max(v[1] for v in box)
                blocks.append({'bbox':[x0/width,y0/height,x1/width,y1/height], 'type':block.get('block_label','text')})
            normalized.append({'page_idx':i,'blocks':blocks})
    except (ValueError, TypeError, KeyError, IndexError, ZeroDivisionError, UnicodeError) as exc:
        raise IntegrationError('PaddleOCR 回傳格式與預期不符；請確認 Gateway 的文件解析 API。') from exc
    return _regions(normalized, page_count, engine)
