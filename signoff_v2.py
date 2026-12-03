"""PDFQuickSign v2: local multi-person sequential ISO signoff evidence.

Each signoff attests to a common source PDF SHA-256, the previous event, and the
visible revision the signer approved. CA events contain a detached CMS signature
from the current Windows user's certificate; AD events are explicitly lower
assurance and have no independent cryptographic signer proof.

Not PDF PAdES (/Sig /ByteRange); Adobe's signature panel will not recognize the
embedded CMS receipts. This distinction is intentional and is shown in UI.
"""
from __future__ import annotations

import base64
import datetime as dt
import hashlib
import json
import os
import re
from pathlib import Path
import tempfile
import uuid

from audit_evidence import (_canonical_json, _hash_pages, _page_fingerprints,
                            _sha256_file, EVIDENCE_NAME as LEGACY_NAME)

SCHEMA = 'pdfquicksign.signoff.v2'
EMBEDDED_NAME = 'PDFQuickSign.signoff.v2.json'
ORIGINAL_NAME = 'PDFQuickSign.original.v2.pdf'
MAX_MANIFEST = 16 * 1024 * 1024
MAX_ORIGINAL = 50 * 1024 * 1024
MAX_EVENTS = 100


def digest(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def _new_output(source: str, target_dir: str) -> Path:
    dest = Path(target_dir).expanduser().resolve()
    dest.mkdir(parents=True, exist_ok=True)
    stem = Path(source).stem
    # Keep filenames short even for repeated sequential signing.
    # Avoid filenames growing on each sequential round.
    stem = re.sub(r'(?:_簽署確認_\d{8}_\d{6}(?:_\d+)?)+$', '', stem)
    stem = re.sub(r'_已簽名_\d{8}_\d{4}$', '', stem)
    timestamp = dt.datetime.now().strftime('%Y%m%d_%H%M%S')
    for num in range(1, 1000):
        tail = '' if num == 1 else f'_{num}'
        candidate = dest / f'{stem}_簽署確認_{timestamp}{tail}.pdf'
        try:
            fd = os.open(candidate, os.O_CREAT | os.O_EXCL | os.O_WRONLY, 0o600)
            os.close(fd)
            return candidate
        except FileExistsError:
            continue
    raise RuntimeError('簽署輸出檔名重複次數過多')


def _load(doc):
    names = doc.embfile_names()
    if EMBEDDED_NAME not in names:
        return None
    raw = doc.embfile_get(EMBEDDED_NAME)
    if len(raw) > MAX_MANIFEST:
        raise ValueError('內嵌簽署證據超出大小限制')
    try:
        manifest = json.loads(raw.decode('utf-8'))
    except (UnicodeError, ValueError) as exc:
        raise ValueError('簽署證據損毀') from exc
    if not isinstance(manifest, dict) or manifest.get('schema') != SCHEMA:
        raise ValueError('簽署證據格式不正確')
    if not isinstance(manifest.get('events'), list) or not manifest['events']:
        raise ValueError('簽署證據沒有簽署事件')
    return manifest


def has_v2_evidence(path: str) -> bool:
    import pymupdf
    with pymupdf.open(path) as pdf:
        return EMBEDDED_NAME in pdf.embfile_names()


def _validate_manifest_shape(manifest):
    if set(manifest) != {'schema', 'base_sha256', 'base_file', 'events'}:
        raise ValueError('簽署證據欄位缺失或不符合格式')
    if len(manifest['events']) > MAX_EVENTS:
        raise ValueError('簽署筆數超過安全限制')
    if len(manifest['base_sha256']) != 64:
        raise ValueError('共同原稿 SHA-256 格式錯誤')
    for event in manifest['events']:
        if not isinstance(event, dict) or set(event) != {'statement', 'proof'}:
            raise ValueError('簽署事件內容不完整')


def verify_evidence_pdf(path: str, ca_backend=None) -> dict:
    """Independently validate all CMS attestations and the latest PDF appearance.

    Does not infer real identity from unsigned AD event attributes.
    """
    import pymupdf
    with pymupdf.open(path) as pdf:
        record = _load(pdf)
        if record is None:
            raise ValueError('找不到 PDFQuickSign v2 多人簽署證據')
        _validate_manifest_shape(record)
        if LEGACY_NAME in pdf.embfile_names():
            raise ValueError('偵測到舊版試行證據混存；請重新簽署')
        if ORIGINAL_NAME not in pdf.embfile_names():
            raise ValueError('缺少可獨立核對的共同原始 PDF')
        original = pdf.embfile_get(ORIGINAL_NAME)
        original_ok = digest(original) == record['base_sha256']
        current_pages = _page_fingerprints(pdf)
        current_hash = _hash_pages(current_pages)
        events = []
        previous = ''
        all_valid = original_ok
        any_ca = False
        for seq, event in enumerate(record['events'], 1):
            stmt = event['statement']
            proof = event['proof']
            issues = []
            if not isinstance(stmt, dict) or not isinstance(proof, dict):
                issues.append('簽署事件格式錯誤')
                events.append({'sequence': seq, 'valid': False, 'errors': issues})
                all_valid = False
                continue
            if stmt.get('schema') != SCHEMA or stmt.get('sequence') != seq:
                issues.append('簽署序號或版本不正確')
            if stmt.get('base_sha256') != record['base_sha256']:
                issues.append('共同原始文件指紋不一致')
            if stmt.get('previous_event_sha256') != previous:
                issues.append('上一筆證據鏈斷裂')
            if not isinstance(stmt.get('visible_content_sha256'), str) or len(stmt['visible_content_sha256']) != 64:
                issues.append('缺少該次簽署的可見內容指紋')
            if not isinstance(stmt.get('windows_identity'), dict) or not stmt['windows_identity'].get('sid'):
                issues.append('缺少 Windows 登入 SID')
            if not stmt.get('confirmed_at_utc') or not stmt.get('confirmation'):
                issues.append('簽署時間或意圖不完整')
            payload = _canonical_json(stmt)
            mode = proof.get('method')
            trust = 'AD 會話紀錄（不可獨立證明本人）'
            if mode == 'windows_ca_cms':
                any_ca = True
                trust = 'CA 密碼學簽章'
                try:
                    cms = base64.b64decode(proof['cms_der_base64'], validate=True)
                    if not cms or len(cms) > 200000:
                        raise ValueError('CMS 長度不正確')
                    if ca_backend is None:
                        from certificate_gateway import WindowsCertificateBackend
                        ca_backend = WindowsCertificateBackend()
                    result = ca_backend.verify(payload, cms)
                    if not result['valid']:
                        issues.append('個人 CA 數位簽章無效或憑證信任／撤銷檢查未通過：' + result.get('message', ''))
                    elif (result.get('thumbprint', '').casefold() != proof.get('thumbprint', '').casefold()
                          or result.get('upn', '').casefold() != stmt.get('windows_identity', {}).get('upn', '').casefold()):
                        issues.append('簽署憑證與證據記載的身分不一致')
                except Exception as exc:
                    issues.append('CA 簽章驗證失敗：' + str(exc)[:240])
            elif mode == 'windows_ad_session':
                if proof.get('event_checksum') != digest(payload):
                    issues.append('AD 紀錄檢查碼不一致')
            else:
                issues.append('不支援的簽署證明方式')
            # The latest content hash must agree with the final output. Earlier
            # signers approved previous revisions, so their pixel hashes need
            # not equal the final multi-signature PDF.
            if seq == len(record['events']) and stmt.get('visible_content_sha256') != current_hash:
                issues.append('最新簽署後 PDF 頁面已被修改')
            event_valid = not issues
            all_valid &= event_valid
            events.append({'sequence': seq, 'valid': event_valid,
                           'account': (stmt.get('windows_identity') or {}).get('account', ''),
                           'confirmed_at_utc': stmt.get('confirmed_at_utc', ''),
                           'action': stmt.get('confirmation', ''),
                           'method': mode, 'trust_label': trust,
                           'errors': issues})
            previous = digest(_canonical_json(event))
        return {'valid': bool(all_valid), 'base_original_valid': original_ok,
                'current_visible_content_valid':
                    record['events'][-1]['statement'].get('visible_content_sha256') == current_hash,
                'has_ca_evidence': any_ca, 'all_events_ca': all(e.get('method') == 'windows_ca_cms' for e in events),
                'events': events, 'record': record,
                'message': ('證據與目前 PDF 一致；簽署強度請逐筆查看' if all_valid
                            else '簽章、原始文件或證據鏈有不一致；禁止繼續簽署')}


def _check_other_signatures(pdf):
    """Do not accidentally invalidate third-party PDF signature fields."""
    try:
        if pdf.get_sigflags() > 0:
            raise ValueError('此 PDF 含標準數位簽名欄位；目前無法安全追加，避免破壞原簽章')
    except (AttributeError, TypeError):
        pass


def create_signed_pdf(draft_pdf: str, original_pdf: str, destination_dir: str,
                      identity: dict, action: str, mail=None, ca_backend=None,
                      allow_ad_fallback=True) -> tuple[str, str]:
    """Commit one visible revision and an independently checkable evidence event.

    `draft_pdf` is rendered/approved at this stage. `original_pdf` is the
    previous sealed version (or first unsigned source). Output is never the
    same path and is never overwritten.
    """
    import pymupdf
    if not identity.get('account') or not identity.get('sid'):
        raise ValueError('必須由 Windows 安全權杖取得簽署帳號和 SID')
    if not action or len(action) > 128:
        raise ValueError('簽署意圖不可空白且最多 128 個字元')
    if os.path.samefile(draft_pdf, original_pdf):
        raise ValueError('來源 PDF 與待封存 PDF 不可共用同一路徑')
    with pymupdf.open(original_pdf) as source:
        _check_other_signatures(source)
        prior = _load(source)
        if prior is None:
            if LEGACY_NAME in source.embfile_names():
                raise ValueError('舊版單人證據無法直接追加多人簽章；請從未封存原稿開始')
            size = Path(original_pdf).stat().st_size
            if size > MAX_ORIGINAL:
                raise ValueError(f'原稿超過 {MAX_ORIGINAL//1024//1024}MB，試行版無法內嵌共同原稿')
            base_bytes = Path(original_pdf).read_bytes()
            root_hash = digest(base_bytes)
            previous = ''
            events = []
        else:
            check = verify_evidence_pdf(original_pdf, ca_backend=ca_backend)
            if not check['valid']:
                raise ValueError('前一位簽署的證據驗證未通過，禁止追加簽署：' + check['message'])
            base_bytes = source.embfile_get(ORIGINAL_NAME)
            root_hash = prior['base_sha256']
            events = list(prior['events'])
            previous = digest(_canonical_json(events[-1]))
        if len(events) >= MAX_EVENTS:
            raise ValueError('已達多人簽署筆數上限')
    with pymupdf.open(draft_pdf) as pdf:
        _check_other_signatures(pdf)
        if prior is not None:
            draft_manifest = _load(pdf)
            # An editor that silently dropped or changed the old manifest is
            # not a valid prior-stage transformation.
            if draft_manifest != prior:
                raise ValueError('追加簽署草稿遺失或改寫前一位簽署的證據，已拒絕封存')
        elif EMBEDDED_NAME in pdf.embfile_names():
            raise ValueError('首次簽署草稿不應已有多人簽署證據')
        pages = _page_fingerprints(pdf)
        now = dt.datetime.now(dt.timezone.utc).isoformat(timespec='seconds')
        statement = {'schema': SCHEMA, 'event_id': str(uuid.uuid4()),
                     'sequence': len(events) + 1, 'base_sha256': root_hash,
                     'previous_event_sha256': previous,
                     'previous_pdf_sha256': _sha256_file(original_pdf),
                     'confirmed_at_utc': now,
                     'confirmation': action,
                     'windows_identity': identity,
                     'visible_content_sha256': _hash_pages(pages),
                     'page_count': len(pages),
                     'outlook_source': mail or None}
        payload = _canonical_json(statement)
        if ca_backend is None and os.name == 'nt':
            from certificate_gateway import WindowsCertificateBackend
            ca_backend = WindowsCertificateBackend()
        if ca_backend is None:
            raise RuntimeError('僅允許在 Windows 正式簽署；測試環境需明確注入測試簽章後端')
        eligibility = ca_backend.eligibility()
        if eligibility['status'] == 'ready':
            proof_result = ca_backend.sign(payload)
            cert = proof_result['certificate']
            if not proof_result.get('cms') or not cert.get('thumbprint'):
                raise RuntimeError('CA 簽章未返回有效憑證資訊，禁止保存')
            if cert.get('upn', '').casefold() != identity.get('upn', '').casefold():
                raise RuntimeError('個人 CA 憑證與 Windows 登入者 UPN 不符')
            # Verify right away; any error prevents a misleading CA claim.
            validated = ca_backend.verify(payload, proof_result['cms'])
            if not validated['valid'] or validated.get('thumbprint', '').casefold() != cert['thumbprint'].casefold():
                raise RuntimeError('CA 簽章產生後立即驗證失敗，文件未封存')
            proof = {'method': 'windows_ca_cms', 'cms_der_base64': base64.b64encode(proof_result['cms']).decode('ascii'),
                     'thumbprint': cert['thumbprint'], 'certificate_upn': cert.get('upn', '')}
            method = 'CA 個人憑證數位簽章'
        elif eligibility['status'] == 'no_certificate' and allow_ad_fallback:
            proof = {'method': 'windows_ad_session', 'event_checksum': digest(payload)}
            method = 'AD／Windows 登入紀錄（非憑證簽章）'
        else:
            raise RuntimeError('個人憑證檢查異常或政策禁止降級，簽署停止：' + eligibility.get('message', ''))
        event = {'statement': statement, 'proof': proof}
        manifest = {'schema': SCHEMA, 'base_sha256': root_hash,
                    'base_file': Path(original_pdf).name if prior is None else prior['base_file'],
                    'events': events + [event]}
        encoded = _canonical_json(manifest)
        if len(encoded) > MAX_MANIFEST:
            raise ValueError('多人簽署證據過大')
        # Update only this application's own embedded files, never remove
        # unrelated attachments in the PDF.
        # Cache embedded streams *before* altering the name tree. On current
        # PyMuPDF versions, embfile_del() can unexpectedly change an adjacent
        # embedded stream, and embfile_upd() fails for byte buffers. Rebuild
        # all embedded streams from the cached, verified pre-edit bytes.
        existing = []
        for name in pdf.embfile_names():
            if name in (EMBEDDED_NAME, ORIGINAL_NAME):
                continue
            info = pdf.embfile_info(name)
            existing.append((name, pdf.embfile_get(name),
                             info.get('filename', name), info.get('ufilename', name),
                             info.get('desc', '')))
        for name in reversed(pdf.embfile_names()):
            pdf.embfile_del(name)
        for name, contents, filename, ufilename, description in existing:
            pdf.embfile_add(name, contents, filename=filename,
                            ufilename=ufilename, desc=description)
        pdf.embfile_add(ORIGINAL_NAME, base_bytes, filename=ORIGINAL_NAME,
                        ufilename=ORIGINAL_NAME,
                        desc='PDFQuickSign common-source PDF for multi-party verification')
        pdf.embfile_add(EMBEDDED_NAME, encoded, filename=EMBEDDED_NAME,
                        ufilename=EMBEDDED_NAME,
                        desc='PDFQuickSign signed multi-person evidence; not a PAdES signature')
        if digest(pdf.embfile_get(ORIGINAL_NAME)) != root_hash:
            raise RuntimeError('PDF 引擎改動共同原稿附件，已停止產生不可信證據')
        target = _new_output(original_pdf, destination_dir)
        tmp = None
        try:
            fd, tmp = tempfile.mkstemp(prefix='.PDFQuickSign_v2_', suffix='.pdf', dir=target.parent)
            os.close(fd)
            pdf.save(tmp, garbage=4, deflate=True)
            verified = verify_evidence_pdf(tmp, ca_backend=ca_backend)
            if not verified['valid']:
                raise RuntimeError('封存後驗證失敗：' + verified['message'])
            os.replace(tmp, target)
            tmp = None
            return str(target), method
        except Exception:
            target.unlink(missing_ok=True)
            raise
        finally:
            if tmp:
                try: os.unlink(tmp)
                except OSError: pass


def export_evidence_report(pdf_path: str, report_path: str, ca_backend=None) -> dict:
    report = verify_evidence_pdf(pdf_path, ca_backend=ca_backend)
    report = {'verified_at_utc': dt.datetime.now(dt.timezone.utc).isoformat(timespec='seconds'),
              'pdf_sha256': _sha256_file(pdf_path),
              **report,
              'notes': ('CA 事件是以 CMS 簽署各簽署者所確認的文件指紋與證據鏈；'
                        '這不是 Adobe/PAdES PDF 簽名欄位。AD 事件沒有獨立簽章能力。'
                        '簽署時間由工作站提供，尚無外部可信時間戳。')}
    Path(report_path).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
    return report
