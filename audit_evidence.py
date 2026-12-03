"""Small ISO document-signoff *pilot*: invisible page-level audit evidence.

Evidence is attached to the PDF, not drawn on its pages. This is an audit
record of a Windows session and a confirmation click, NOT a qualified digital
signature or independent non-repudiation proof. Document and attached record
can both be forged by someone able to rewrite the PDF; use external trusted
signatures or independent retention for stronger assurance.
"""
from __future__ import annotations

import datetime as dt
import hashlib
import json
import os
from pathlib import Path
import re
import subprocess
import tempfile
import uuid

EVIDENCE_NAME = 'PDFQuickSign.audit.v1.json'
SCHEMA = 'pdfquicksign.audit.v1'
MAX_PAGES = 300
MAX_PROOF_BYTES = 128 * 1024


def _sha256(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def _sha256_file(path: str | os.PathLike) -> str:
    h = hashlib.sha256()
    with open(path, 'rb') as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b''):
            h.update(chunk)
    return h.hexdigest()


def _canonical_json(value: dict) -> bytes:
    return json.dumps(value, ensure_ascii=False, sort_keys=True,
                      separators=(',', ':')).encode('utf-8')


def windows_logon_identity() -> dict:
    """Read the current PROCESS TOKEN (not a user-typed display name)."""
    if os.name != 'nt':
        raise RuntimeError('AD／Windows 身分記錄只支援 Windows，不能用模擬帳號簽署')
    try:
        import win32api
        import win32con
        import win32security
        token = win32security.OpenProcessToken(win32api.GetCurrentProcess(),
                                                win32con.TOKEN_QUERY)
        sid = win32security.GetTokenInformation(token, win32security.TokenUser)[0]
        name, domain, _ = win32security.LookupAccountSid(None, sid)
        sid_text = win32security.ConvertSidToStringSid(sid)
        machine = os.environ.get('COMPUTERNAME', '')
        if not name or not domain or not sid_text:
            raise RuntimeError('Windows 工作階段身分不完整')
        # NameUserPrincipal (8) is obtained from the current Windows logon,
        # never from an editable textbox or environment variable.
        upn = ''
        try:
            import ctypes
            length = ctypes.c_ulong(512)
            buffer = ctypes.create_unicode_buffer(512)
            if ctypes.windll.secur32.GetUserNameExW(8, buffer, ctypes.byref(length)):
                upn = buffer.value
        except (OSError, AttributeError, ValueError):
            pass
        return {
            'upn': upn,
            'source': 'windows_process_token',
            'account': f'{domain}\\{name}',
            'domain': domain,
            'sid': sid_text,
            'account_scope': ('local_or_unknown' if domain.casefold() == machine.casefold()
                              else 'domain_account_candidate'),
            'computer': machine,
            'assurance': 'Windows 已登入帳號；尚未進行獨立再次身分驗證',
        }
    except Exception as exc:
        raise RuntimeError('無法由 Windows 登入權杖取得簽署者身分；已停止封存證據') from exc


def _page_fingerprints(pdf) -> list[dict]:
    """Stable rendering+extractable-text fingerprints across PDF serialization.

    Only protects the visual/text view as checked here. It does not cover every
    hidden PDF object, annotation state, email routing, or all metadata.
    """
    import pymupdf
    if not 1 <= len(pdf) <= MAX_PAGES:
        raise ValueError('證據封存支援 1–300 頁 PDF')
    pages = []
    for page in pdf:
        pix = page.get_pixmap(matrix=pymupdf.Matrix(1.5, 1.5),
                              colorspace=pymupdf.csRGB, alpha=False)
        # Include render parameters and dimensions in the digest input.
        render_hash = _sha256(f'{pix.width}x{pix.height}:rgb:108dpi\n'.encode('ascii') + pix.samples)
        text_hash = _sha256(page.get_text('text').encode('utf-8'))
        pages.append({'page': page.number + 1, 'render_sha256': render_hash,
                      'text_sha256': text_hash,
                      'width_pt': round(page.rect.width, 3),
                      'height_pt': round(page.rect.height, 3),
                      'rotation': page.rotation})
    return pages


def _hash_pages(pages: list[dict]) -> str:
    return _sha256(_canonical_json({'pages': pages}))


def _audit_from_pdf(pdf) -> dict:
    names = pdf.embfile_names()
    if EVIDENCE_NAME not in names:
        raise ValueError('這份 PDF 沒有 PDFQuickSign 的內嵌簽署證據')
    payload = pdf.embfile_get(EVIDENCE_NAME)
    if len(payload) > MAX_PROOF_BYTES:
        raise ValueError('PDF 稽核資料超過安全大小限制')
    try:
        record = json.loads(payload.decode('utf-8'))
    except (UnicodeError, ValueError) as exc:
        raise ValueError('內嵌稽核資料格式損毀') from exc
    if not isinstance(record, dict) or record.get('schema') != SCHEMA:
        raise ValueError('PDF 稽核資料版本無效')
    return record


def prepare_evidence(unsigned_or_draft_pdf: str, original_pdf: str, identity: dict,
                     mail: dict | None = None, purpose='已審閱並確認簽名') -> dict:
    import pymupdf
    if not identity.get('sid') or not identity.get('account'):
        raise ValueError('沒有可核對的 Windows 登入權杖，不產生簽署證據')
    source_hash = _sha256_file(original_pdf)
    with pymupdf.open(unsigned_or_draft_pdf) as doc:
        if doc.is_encrypted:
            raise ValueError('加密 PDF 不支援試行版證據封存')
        if EVIDENCE_NAME in doc.embfile_names():
            raise ValueError('此 PDF 已有本版稽核證據，請改由原始文件再次確認')
        pages = _page_fingerprints(doc)
    now = dt.datetime.now(dt.timezone.utc)
    record = {
        'schema': SCHEMA,
        'record_id': str(uuid.uuid4()),
        'confirmed_at_utc': now.isoformat(timespec='seconds'),
        'local_offset': dt.datetime.now().astimezone().strftime('%z'),
        'confirmation': {'action': purpose, 'method': 'explicit_button_and_confirmation_dialog',
                         'session_reauthentication': False},
        'windows_identity': identity,
        'document': {'original_filename': Path(original_pdf).name,
                     'original_sha256': source_hash,
                     'page_count': len(pages),
                     'rendering': 'PyMuPDF RGB, 108 dpi, no alpha',
                     'pages': pages,
                     'visible_content_sha256': _hash_pages(pages)},
        'outlook_source': mail or None,
        'limitations': '內嵌紀錄可被具 PDF 編輯權限者重寫；Windows 登入權杖不等於本人再次認證。未使用憑證式數位簽章或獨立可信時間戳。',
    }
    # Self-check detects unintended corruption, not a deliberate forgery of both fields.
    record['record_sha256'] = _sha256(_canonical_json(record))
    return record


def create_evidence_pdf(draft_pdf: str, original_pdf: str, destination_dir: str,
                        identity: dict, mail: dict | None = None,
                        purpose: str = '已審閱並確認簽名') -> str:
    """Create a *separate*, never-overwritten PDF with an attached audit JSON."""
    import pymupdf
    record = prepare_evidence(draft_pdf, original_pdf, identity, mail, purpose)
    folder = Path(destination_dir).expanduser().resolve()
    folder.mkdir(parents=True, exist_ok=True)
    stem = Path(original_pdf).stem
    stamp = dt.datetime.now().strftime('%Y%m%d_%H%M%S')
    # Avoid overwrite even if two instances seal documents at the same second.
    target = None
    for i in range(1, 1000):
        candidate = folder / f'{stem}_簽署確認_{stamp}{"_" + str(i) if i > 1 else ""}.pdf'
        try:
            fd = os.open(str(candidate), os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
            os.close(fd)
            target = candidate
            break
        except FileExistsError:
            continue
    if target is None:
        raise RuntimeError('無法取得不會覆蓋舊檔的簽署輸出檔名')
    tmp = None
    try:
        with pymupdf.open(draft_pdf) as pdf:
            pdf.embfile_add(EVIDENCE_NAME, _canonical_json(record),
                            filename=EVIDENCE_NAME, ufilename=EVIDENCE_NAME,
                            desc='PDFQuickSign internal audit event (not visible on document pages)')
            fd, tmp = tempfile.mkstemp(prefix='.PDFQuickSign_audit_', suffix='.pdf', dir=folder)
            os.close(fd)
            pdf.save(tmp, garbage=4, deflate=True)
        verified = verify_evidence_pdf(tmp)
        if not verified['valid']:
            raise RuntimeError('封存後完整性驗證失敗：' + verified['message'])
        os.replace(tmp, target)
        tmp = None
        return str(target)
    except Exception:
        try:
            target.unlink(missing_ok=True)
        except OSError:
            pass
        raise
    finally:
        if tmp:
            try: os.unlink(tmp)
            except OSError: pass


def verify_evidence_pdf(path: str) -> dict:
    """Read the evidence on demand; does NOT certify who operated the PC."""
    import pymupdf
    with pymupdf.open(path) as doc:
        record = _audit_from_pdf(doc)
        recorded_checksum = record.get('record_sha256', '')
        without_checksum = {k:v for k,v in record.items() if k != 'record_sha256'}
        checksum_ok = recorded_checksum == _sha256(_canonical_json(without_checksum))
        expected = record.get('document') or {}
        current_pages = _page_fingerprints(doc)
        pages_ok = current_pages == expected.get('pages')
        hash_ok = _hash_pages(current_pages) == expected.get('visible_content_sha256')
        valid = checksum_ok and pages_ok and hash_ok
        return {
            'valid': valid,
            'message': ('內嵌資料與可見 PDF 內容一致（非獨立可信數位簽章）' if valid
                        else '內嵌資料與目前 PDF 不一致；可能修改或損毀'),
            'record': record,
            'checks': {'record_format_checksum': checksum_ok,
                       'page_render_and_text': pages_ok,
                       'visible_content_fingerprint': hash_ok},
        }


def export_evidence_report(pdf_path: str, report_path: str) -> dict:
    result = verify_evidence_pdf(pdf_path)
    report = {'verification_at_utc': dt.datetime.now(dt.timezone.utc).isoformat(timespec='seconds'),
              'examined_pdf_filename': Path(pdf_path).name,
              'examined_pdf_sha256': _sha256_file(pdf_path),
              **result,
              'warning': '本報告為單一 PDF 的一致性與操作紀錄，不具有獨立身分認證、不可否認性或可信時間戳保證。'}
    Path(report_path).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
    return report
