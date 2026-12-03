"""PDFQuickSign parallel approvals: preserve independently signed PDF branches.

Parallel PDF /Sig ByteRanges cannot be transplanted into one native Acrobat
signature list. This creates a *portfolio PDF*: original visible pages plus
byte-identical signed branch PDF attachments and a verifiable merge manifest.
Each branch remains independently checkable in Acrobat when opened as an
attachment. Optionally add a separate CA seal to the portfolio using
adobe_signature.seal_for_adobe (only that final seal is in its main /Sig list).

Do not advertise an AD session checksum as a cryptographic signature.
"""
from __future__ import annotations

import datetime as dt
from collections import Counter
import hashlib
from io import BytesIO
import json
import os
from pathlib import Path
import tempfile
import uuid

import pymupdf
from pypdf import PdfReader

from adobe_signature import _verify_structure, count_adobe_signatures
from audit_evidence import _canonical_json, _hash_pages, _page_fingerprints
from signoff_v2 import (EMBEDDED_NAME, ORIGINAL_NAME, digest,
                        has_v2_evidence, verify_evidence_pdf)

SCHEMA = 'pdfquicksign.parallel.v1'
MANIFEST_NAME = 'PDFQuickSign.parallel.v1.json'
MAX_BRANCHES = 24
MAX_BRANCH_BYTES = 60 * 1024 * 1024
MAX_MERGED_BYTES = 300 * 1024 * 1024
MAX_MANIFEST = 1024 * 1024


def _sha(data):
    return hashlib.sha256(data).hexdigest()


def _base_is_unsigned(base: bytes):
    """Reject preexisting cryptographic signatures rather than rewriting them."""
    reader = PdfReader(BytesIO(base), strict=False)
    if reader.is_encrypted:
        raise ValueError('共同原稿有密碼保護，不支援平行合併')
    if not reader.pages:
        raise ValueError('共同原稿沒有頁面')
    if count_fields(reader):
        raise ValueError('共同原稿已有 PDF 簽章欄位，不能重建成合併檔')


def count_fields(reader):
    return sum(1 for f in (reader.get_fields() or {}).values() if str(f.get('/FT', '')) == '/Sig')


def _validate_retained_source_content(original: bytes, signed_pdf_path: Path):
    """Reject obvious changes/deletions to the document body in each branch.

    Added signature images / date labels are allowed, but the base words,
    locations, page dimensions and rotations must remain present. This is an
    additional guard, *not* proof that extra image overlays cannot conceal
    content. Keep original byte-for-byte embedded for independent audit.
    """
    with (pymupdf.open(stream=original, filetype='pdf') as baseline,
          pymupdf.open(str(signed_pdf_path)) as signed):
        if len(baseline) != len(signed):
            raise ValueError('分支 PDF 頁數與共同原稿不同，拒絕平行合併')
        for page_index, (a, b) in enumerate(zip(baseline, signed), 1):
            if (tuple(round(v, 2) for v in a.rect) !=
                    tuple(round(v, 2) for v in b.rect) or a.rotation != b.rotation):
                raise ValueError(f'第 {page_index} 頁尺寸或旋轉與原稿不同')
            def words(page):
                return Counter((word[4], *(round(float(x), 1) for x in word[:4]))
                               for word in page.get_text('words'))
            left, right = words(a), words(b)
            if left - right:
                raise ValueError(f'第 {page_index} 頁共同原稿正文文字遺失、修改或移位')


def _branch(path: str | Path, ca_backend):
    path = Path(path).resolve()
    if not path.is_file() or path.stat().st_size > MAX_BRANCH_BYTES or path.stat().st_size < 100:
        raise ValueError(f'分支 PDF 遺失或超過 {MAX_BRANCH_BYTES // 1024 // 1024} MB：{path.name}')
    # Validate full manifest before trusting any signer names, claimed times,
    # source hashes, or attached originals.
    if not has_v2_evidence(str(path)):
        raise ValueError(f'{path.name} 缺少 PDFQuickSign 正式簽署證據，不允許當作會簽結果')
    checked = verify_evidence_pdf(str(path), ca_backend=ca_backend)
    if not checked.get('valid'):
        raise ValueError(f'{path.name} 簽署證據驗證未通過：{checked.get("message", "")}')
    record = checked['record']
    if len(record['events']) != 1:
        raise ValueError(f'{path.name} 必須是從共同原稿獨立簽署的一筆平行分支；循序簽署不可當作分支合併')
    event = record['events'][0]
    stmt, proof = event['statement'], event['proof']
    account = stmt['windows_identity']['account']
    sid = stmt['windows_identity']['sid']
    if not account or not sid:
        raise ValueError(f'{path.name} 缺少簽署者身分')
    with pymupdf.open(str(path)) as pdf:
        original = pdf.embfile_get(ORIGINAL_NAME)
    if not original or digest(original) != record['base_sha256']:
        raise ValueError(f'{path.name} 共同原稿附件與 SHA-256 不相符')
    _validate_retained_source_content(original, path)
    native_count = count_adobe_signatures(str(path))
    if native_count:
        if native_count != 1:
            raise ValueError(f'{path.name} 含 {native_count} 個標準 PDF 簽章；平行分支每份僅接受一人一次簽署')
        native = _verify_structure(path.read_bytes(), ca_backend=ca_backend)
        native_name = native['signatures'][0]['name']
        if native_name.casefold() != account.casefold():
            raise ValueError(f'{path.name} Adobe 簽署者與簽署紀錄 AD 帳號不一致')
    if proof.get('method') not in ('windows_ad_session', 'windows_ca_cms'):
        raise ValueError(f'{path.name} 不支援的身分驗證方式')
    # Explicitly retain assurance level. AD-only records are merely local
    # self-assertions; a merged document must never promote them to CA proof.
    has_crypto = bool(native_count or proof['method'] == 'windows_ca_cms')
    if native_count and proof['method'] == 'windows_ad_session':
        # A native CA signer cannot silently elevate an AD-only evidence event;
        # mark separate, and ensure the operator can see the distinction.
        assurance = 'adobe_pdf_ca_plus_ad_session'
    elif native_count:
        assurance = 'adobe_pdf_ca'
    elif has_crypto:
        assurance = 'detached_ca_cms_only'
    else:
        assurance = 'ad_session_only_not_cryptographic'
    return {
        'path': path, 'original': original,
        'result': {
            'event_id': stmt['event_id'], 'account': account, 'sid': sid,
            'action': stmt['confirmation'], 'confirmed_at_utc': stmt['confirmed_at_utc'],
            'base_sha256': record['base_sha256'],
            'base_text_retained': True,
            'branch_pdf_sha256': _sha(path.read_bytes()),
            'branch_pdf_size': path.stat().st_size,
            'source_filename': path.name,
            'proof_method': proof['method'],
            'assurance': assurance,
            'adobe_signature_count': native_count,
        },
    }


def _candidate_output(base_filename, directory):
    directory = Path(directory).expanduser().resolve()
    directory.mkdir(parents=True, exist_ok=True)
    stem = Path(base_filename).stem[:80] or 'ISO'
    for number in range(1, 1000):
        candidate = directory / (stem + '_平行會簽合併' + (f'_{number}' if number > 1 else '') + '.pdf')
        try:
            fd = os.open(candidate, os.O_CREAT | os.O_EXCL | os.O_WRONLY, 0o600)
            os.close(fd)
            return candidate
        except FileExistsError:
            continue
    raise RuntimeError('無法取得不覆蓋其他文件的合併檔名')


def merge_parallel(branch_paths, output_dir, ca_backend=None):
    """Produce a visual-unchanged original PDF with all signed branches inside.

    CA signature verification uses the injected verifier (Windows on real PC).
    Returns the resulting PDF path, never overwrites a branch.
    """
    paths = [Path(x).resolve() for x in branch_paths]
    if len(paths) < 2 or len(paths) > MAX_BRANCHES:
        raise ValueError(f'平行會簽需選擇 2～{MAX_BRANCHES} 份回傳 PDF')
    if len(set(paths)) != len(paths):
        raise ValueError('選取了同一份檔案兩次')
    if ca_backend is None:
        from certificate_gateway import WindowsCertificateBackend
        ca_backend = WindowsCertificateBackend()
    checks = [_branch(p, ca_backend) for p in paths]
    first = checks[0]
    original = first['original']
    base_hash = first['result']['base_sha256']
    _base_is_unsigned(original)
    accounts = set()
    event_ids = set()
    for check in checks:
        event = check['result']
        if (event['base_sha256'] != base_hash or check['original'] != original):
            raise ValueError('不同分支的共同原稿位元組不一致，拒絕合併')
        # One account / SID represents one approval; reject duplicate signer
        # rather than silently deleting conflicting signed branches.
        key = event['sid'].casefold()
        if key in accounts or event['event_id'] in event_ids:
            raise ValueError('發現同一簽署者或相同事件重複回傳，請選擇正確版本')
        accounts.add(key)
        event_ids.add(event['event_id'])
    if len(original) + sum(p.stat().st_size for p in paths) > MAX_MERGED_BYTES:
        raise ValueError('合併文件總大小超過 300MB 限制')

    parts = []
    for i, check in enumerate(checks, 1):
        filename = f'PDFQuickSign.branch.{i:03d}.pdf'
        parts.append({**check['result'], 'attachment_name': filename})
    manifest = {
        'schema': SCHEMA,
        'merge_id': str(uuid.uuid4()),
        'created_at_utc': dt.datetime.now(dt.timezone.utc).isoformat(timespec='seconds'),
        'base_sha256': base_hash,
        'branch_count': len(parts),
        'branches': parts,
        'note': ('共同原稿位元組一致，並檢查原稿正文文字仍在相同位置；此檢查不是全面的視覺差異證明。'
                 '平行分支 PDF 各自保留 Adobe 簽章。合併檔主文件不能直接宣稱擁有每個分支的 /Sig；'
                 'Adobe 應分別開啟內嵌 PDF 驗證。AD-only 紀錄不等於 CA 數位簽章。'),
    }
    raw_manifest = _canonical_json(manifest)
    if len(raw_manifest) > MAX_MANIFEST:
        raise ValueError('合併清單過大')

    output = _candidate_output(checks[0]['result']['source_filename'], output_dir)
    tmp = None
    try:
        with pymupdf.open(stream=original, filetype='pdf') as doc:
            if doc.is_encrypted:
                raise ValueError('原稿受保護')
            # Preserve original PDF attachments, appending only names under
            # PDFQuickSign's reserved namespace. Never alter document pages.
            existing = set(doc.embfile_names())
            reserved = [MANIFEST_NAME] + [p['attachment_name'] for p in parts]
            if any(name in existing for name in reserved):
                raise ValueError('共同原稿已有 PDFQuickSign 平行合併檔名，拒絕覆蓋原始附件')
            for part, check in zip(parts, checks):
                contents = check['path'].read_bytes()
                doc.embfile_add(part['attachment_name'], contents,
                                filename=part['attachment_name'],
                                ufilename=part['attachment_name'],
                                desc='Original separately signed PDF; open in Acrobat to inspect /Sig')
            doc.embfile_add(MANIFEST_NAME, raw_manifest,
                            filename=MANIFEST_NAME, ufilename=MANIFEST_NAME,
                            desc='Parallel approvals verification manifest (not a PDF signature)')
            fd, tmp = tempfile.mkstemp(prefix='.pdfqs_parallel_', suffix='.pdf', dir=output.parent)
            os.close(fd)
            doc.save(tmp, garbage=4, deflate=True)
        result = inspect_parallel(tmp, ca_backend=ca_backend)
        if not result['valid'] or result['branch_count'] != len(paths):
            raise RuntimeError('合併後再次驗證失敗：' + '; '.join(result['errors']))
        os.replace(tmp, output)
        tmp = None
        return str(output)
    except Exception:
        output.unlink(missing_ok=True)
        raise
    finally:
        if tmp:
            Path(tmp).unlink(missing_ok=True)


def is_parallel(pdf_path):
    try:
        with pymupdf.open(pdf_path) as pdf:
            return MANIFEST_NAME in pdf.embfile_names()
    except (OSError, RuntimeError, ValueError):
        return False


def inspect_parallel(pdf_path, ca_backend=None):
    """Check all branch originals, CA signatures, base pages, and manifest.

    `valid` means evidence consistency/cryptographic checks succeeded; it does
    not imply Adobe recognizes individual branches as main-PDF signatures.
    """
    if ca_backend is None:
        from certificate_gateway import WindowsCertificateBackend
        ca_backend = WindowsCertificateBackend()
    errors = []
    result = {'valid': False, 'errors': errors, 'branches': [], 'branch_count': 0,
              'container_ca_sealed': False, 'all_branches_ca': False}
    path = Path(pdf_path).resolve()
    with pymupdf.open(str(path)) as doc:
        names = doc.embfile_names()
        if MANIFEST_NAME not in names:
            raise ValueError('找不到平行會簽合併紀錄')
        raw = doc.embfile_get(MANIFEST_NAME)
        if len(raw) > MAX_MANIFEST:
            raise ValueError('合併清單超出大小限制')
        manifest = json.loads(raw.decode('utf-8'))
        if (manifest.get('schema') != SCHEMA or not isinstance(manifest.get('branches'), list)
                or not 2 <= len(manifest['branches']) <= MAX_BRANCHES):
            raise ValueError('平行會簽證據格式錯誤')
        branches = manifest['branches']
        result['branch_count'] = len(branches)
        if manifest.get('branch_count') != len(branches):
            errors.append('合併清單筆數錯誤')
        seen = set()
        base = None
        for expected in branches:
            attachment = expected.get('attachment_name', '')
            if not isinstance(attachment, str) or not attachment.startswith('PDFQuickSign.branch.') or not attachment.endswith('.pdf'):
                errors.append('合併清單附件名稱不安全')
                continue
            if attachment in seen or attachment not in names:
                errors.append('有重複或遺失的簽署分支 PDF')
                continue
            seen.add(attachment)
            contents = doc.embfile_get(attachment)
            if len(contents) > MAX_BRANCH_BYTES or _sha(contents) != expected.get('branch_pdf_sha256'):
                errors.append(f'{attachment} 簽署分支雜湊不一致')
                continue
            with tempfile.TemporaryDirectory(prefix='pdfqs_check_') as tmp:
                branch_file = Path(tmp) / 'branch.pdf'
                branch_file.write_bytes(contents)
                try:
                    checked = _branch(branch_file, ca_backend=ca_backend)
                    # PDF filename is intentionally not a signed statement.
                    actual = checked['result']
                    for key in ('base_sha256', 'base_text_retained', 'event_id', 'account', 'sid', 'action',
                                'confirmed_at_utc', 'branch_pdf_sha256', 'branch_pdf_size',
                                'proof_method', 'assurance', 'adobe_signature_count'):
                        if actual[key] != expected.get(key):
                            raise ValueError('合併清單與已簽分支證據不一致：' + key)
                    if base is None:
                        base = checked['original']
                    elif checked['original'] != base:
                        raise ValueError('不同分支引用了不同的共同原稿')
                    result['branches'].append({**actual, 'attachment_name': attachment})
                except Exception as exc:
                    errors.append(f'{attachment} 驗證失敗：{exc}')
        if not base or _sha(base) != manifest.get('base_sha256'):
            errors.append('無法驗證合併後的共同原稿')
        else:
            # All original visible pages remain unchanged, even with the
            # additional hidden signed-PDF attachments.
            with pymupdf.open(stream=base, filetype='pdf') as original_pdf:
                if _hash_pages(_page_fingerprints(doc)) != _hash_pages(_page_fingerprints(original_pdf)):
                    errors.append('合併 PDF 主文件可見內容與原稿不同')
        if len(seen) != len(branches):
            errors.append('簽署分支附件不齊全')
    result['all_branches_ca'] = bool(result['branches']) and all(
        x['assurance'] in ('adobe_pdf_ca', 'detached_ca_cms_only') for x in result['branches'])
    native = count_adobe_signatures(str(path))
    if native:
        try:
            seals = _verify_structure(path.read_bytes(), ca_backend=ca_backend)
            result['container_ca_sealed'] = seals['count'] == 1
            if seals['count'] != 1:
                errors.append('合併文件只能由合併者封存一筆 CA 簽章')
        except Exception as exc:
            errors.append('合併文件最終 CA 數位簽章失敗：' + str(exc))
    result['valid'] = not errors and len(result['branches']) == len(branches)
    result['fully_ca_protected'] = bool(result['valid'] and result['all_branches_ca']
                                         and result['container_ca_sealed'])
    result['message'] = ('全部會簽分支驗證通過' if result['valid'] else '；'.join(errors))
    return result


def export_parallel_report(pdf_path, output_path, ca_backend=None):
    report = inspect_parallel(pdf_path, ca_backend=ca_backend)
    report['pdf_sha256'] = _sha(Path(pdf_path).read_bytes())
    report['verified_at_utc'] = dt.datetime.now(dt.timezone.utc).isoformat(timespec='seconds')
    report['note'] = ('必須在 Adobe Reader 開啟內嵌的各分支 PDF 才能逐人查看 /Sig；'
                      '合併主文件只會顯示最後封存者的數位簽章（如有）。'
                      'AD 會話紀錄無法獨立證明實際簽署者。')
    Path(output_path).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
    return report
