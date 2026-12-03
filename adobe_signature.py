"""Adobe-readable PDF approval signature using the user's Windows CA certificate.

Appends one standard, invisible AcroForm /Sig field per CA signer using PDF
incremental updates, preserving all prior revisions and verifying ALL prior
CMS ByteRanges before allowing another signature. Signer certificates are
Windows CurrentUser signing keys; each signer signs the whole new revision.

This is PDF /adbe.pkcs7.detached, not PAdES-B-LT/LTA or trusted timestamping.
AD-only evidence is not represented as a certificate signature.
"""
from __future__ import annotations

import datetime as dt
import os
from pathlib import Path
import re
import uuid
from io import BytesIO

from pypdf import PdfReader, PdfWriter
from pypdf.generic import (
    ArrayObject, ByteStringObject, DictionaryObject, IndirectObject,
    NameObject, NumberObject, create_string_object,
)

# ByteRange placeholder values MUST be uniquely identifiable and equal width.
_RANGE_MARKERS = (b'1111111111', b'2222222222', b'3333333333', b'4444444444')
MAX_PDF_BYTES = 120 * 1024 * 1024
MAX_SIG_BYTES = 32768
MAX_SIGNATURES = 64


def _valid_pdf_time():
    now = dt.datetime.now().astimezone()
    offset = now.strftime('%z')
    suffix = f"{offset[:3]}'{offset[3:]}'" if offset else 'Z'
    return now.strftime('D:%Y%m%d%H%M%S') + suffix


def _get_object(value):
    return value.get_object() if isinstance(value, IndirectObject) else value


def _signed_pdf_fields(reader):
    fields = reader.get_fields() or {}
    return [field for field in fields.values()
            if str(field.get('/FT', '')) == '/Sig' and field.get('/V') is not None]


def _reserve_signature_field(input_pdf: Path, purpose: str, signer_name: str,
                             reserve_bytes: int) -> bytes:
    reader = PdfReader(str(input_pdf), strict=False)
    if reader.is_encrypted:
        raise ValueError('加密 PDF 不支援 Adobe CA 數位簽章')
    if not reader.pages:
        raise ValueError('PDF 沒有頁面')
    if len(_signed_pdf_fields(reader)) >= MAX_SIGNATURES:
        raise ValueError('Adobe PDF 簽章筆數超過安全上限')
    # Certification signatures can restrict later changes; we must not imply
    # that an incremental approval will preserve their DocMDP permissions.
    if _get_object(reader.trailer['/Root']).get('/Perms'):
        perms = _get_object(_get_object(reader.trailer['/Root'])['/Perms'])
        if perms.get('/DocMDP'):
            raise ValueError('此 PDF 受認證簽章 DocMDP 保護，無法安全追加簽章')
    writer = PdfWriter(reader, incremental=True)
    root = writer.root_object

    signature = DictionaryObject({
        NameObject('/Type'): NameObject('/Sig'),
        NameObject('/Filter'): NameObject('/Adobe.PPKLite'),
        NameObject('/SubFilter'): NameObject('/adbe.pkcs7.detached'),
        NameObject('/ByteRange'): ArrayObject([NumberObject(int(x)) for x in _RANGE_MARKERS]),
        NameObject('/Contents'): ByteStringObject(bytes(reserve_bytes)),
        NameObject('/M'): create_string_object(_valid_pdf_time()),
        NameObject('/Name'): create_string_object(signer_name[:150]),
        NameObject('/Reason'): create_string_object(purpose[:250]),
    })
    signature_ref = writer._add_object(signature)
    first_page = writer.pages[0]
    widget = DictionaryObject({
        NameObject('/Type'): NameObject('/Annot'),
        NameObject('/Subtype'): NameObject('/Widget'),
        NameObject('/FT'): NameObject('/Sig'),
        NameObject('/T'): create_string_object('PDFQuickSign.CA.' + uuid.uuid4().hex),
        NameObject('/V'): signature_ref,
        NameObject('/Rect'): ArrayObject([NumberObject(0)] * 4),
        NameObject('/F'): NumberObject(2),  # Hidden; do not alter printed/visible pages.
        NameObject('/P'): first_page.indirect_reference,
    })
    widget_ref = writer._add_object(widget)
    annots = first_page.get('/Annots')
    if annots is None:
        first_page[NameObject('/Annots')] = ArrayObject([widget_ref])
    else:
        annots_obj = _get_object(annots)
        if not isinstance(annots_obj, ArrayObject):
            raise ValueError('PDF 註解結構異常；無法安全加上數位簽章')
        annots_obj.append(widget_ref)

    acro = root.get('/AcroForm')
    if acro is None:
        acro = DictionaryObject({NameObject('/Fields'): ArrayObject()})
        root[NameObject('/AcroForm')] = writer._add_object(acro)
    else:
        acro = _get_object(acro)
    fields = _get_object(acro.get('/Fields'))
    if not isinstance(fields, ArrayObject):
        raise ValueError('PDF 簽名欄位結構異常')
    fields.append(widget_ref)
    acro[NameObject('/SigFlags')] = NumberObject(int(acro.get('/SigFlags', 0)) | 3)
    out = BytesIO()
    writer.write(out)
    return out.getvalue()


def _prepare_byte_range(data: bytes, reserve_bytes: int) -> tuple[bytes, tuple[int,int,int,int]]:
    # Inspect only our new placeholder (never touch existing signature bytes).
    sig_hex = b'0' * (reserve_bytes * 2)
    expression = rb'/Contents\s*<(' + sig_hex + rb')>'
    matches = list(re.finditer(expression, data))
    if len(matches) != 1:
        raise ValueError('無法唯一定位新 PDF 數位簽章預留區')
    marker = matches[0]
    open_bracket = marker.start(1) - 1
    next_byte = marker.end(1) + 1
    byte_range = (0, open_bracket, next_byte, len(data) - next_byte)
    if byte_range[1] <= 0 or byte_range[3] < 0:
        raise ValueError('PDF 數位簽章範圍錯誤')
    for original, value in zip(_RANGE_MARKERS, byte_range):
        count = data.count(original)
        if count != 1 or value >= 10 ** len(original):
            raise ValueError('PDF ByteRange 欄位無法安全填入')
        data = data.replace(original, f'{value:0{len(original)}d}'.encode('ascii'), 1)
    return data, byte_range


def _extract_padded_cms(data: bytes, br: tuple[int,int,int,int]) -> bytes:
    start = br[1] + 1
    stop = br[2] - 1
    raw = bytes.fromhex(data[start:stop].decode('ascii'))
    # DER length is authoritative; strip only explicitly reserved trailing zeros.
    from asn1crypto import cms
    obj = cms.ContentInfo.load(raw, strict=False)
    encoded = obj.dump()
    if raw[:len(encoded)] != encoded or any(raw[len(encoded):]):
        raise ValueError('PDF CMS 附件含有非填充資料')
    return encoded


def _verify_structure(data: bytes, ca_backend=None, require_complete=True):
    """Validate EVERY native signature independently, including old revisions.

    Prior signatures sign only their historical revision, NOT the bytes appended
    later. No previous signature byte, object, or ByteRange may be regenerated.
    This checks CMS and revision boundaries; Adobe's DocMDP/FieldMDP and trust
    presentation remain subject to Acrobat validation on the target workstation.
    """
    reader = PdfReader(BytesIO(data), strict=False)
    signatures = _signed_pdf_fields(reader)
    if not signatures:
        raise ValueError('找不到 Adobe PDF 標準 /Sig 簽章欄位')
    if len(signatures) > MAX_SIGNATURES:
        raise ValueError('Adobe 數位簽章筆數超過安全上限')
    results = []
    previous_end = 0
    for index, field in enumerate(signatures, 1):
        sig = _get_object(field.get('/V'))
        if str(sig.get('/Type')) != '/Sig' or str(sig.get('/SubFilter')) != '/adbe.pkcs7.detached':
            raise ValueError(f'第 {index} 筆 PDF 簽章格式不支援')
        br = tuple(map(int, sig['/ByteRange']))
        if len(br) != 4:
            raise ValueError(f'第 {index} 筆 PDF ByteRange 格式錯誤')
        signed_end = br[2] + br[3]
        if (br[0] != 0 or not 0 < br[1] < br[2] <= signed_end
                or br[3] <= 0 or signed_end > len(data)
                or signed_end <= previous_end or (previous_end and br[1] < previous_end)):
            raise ValueError(f'第 {index} 筆 PDF ByteRange 與增量版本不符')
        # All fields must also exist in the corresponding historical revision.
        # A later writer cannot falsely add fields to an old revision without
        # altering the bytes protected by the old signature.
        revision_reader = PdfReader(BytesIO(data[:signed_end]), strict=False)
        historical_fields = _signed_pdf_fields(revision_reader)
        if len(historical_fields) != index:
            raise ValueError(f'第 {index} 筆簽署版本與 PDF 欄位不一致')
        cms_data = _extract_padded_cms(data, br)
        payload = data[:br[1]] + data[br[2]:signed_end]
        if ca_backend is not None:
            report = ca_backend.verify(payload, cms_data)
            if not report.get('valid'):
                raise ValueError(f'第 {index} 筆 PDF ByteRange 憑證簽章未通過驗證：' + str(report.get('message', ''))[:200])
        results.append({'sequence': index, 'name': str(sig.get('/Name', '')),
                        'reason': str(sig.get('/Reason', '')),
                        'byte_range': br, 'signed_revision_size': signed_end,
                        'cms': cms_data, 'payload': payload})
        previous_end = signed_end
    if require_complete and previous_end != len(data):
        raise ValueError('最後一筆數位簽章後存在未經簽署的 PDF 修改，禁止繼續追加')
    return {'signatures': results, 'count': len(results),
            'byte_range': results[-1]['byte_range'],
            'cms': results[-1]['cms'], 'payload': results[-1]['payload']}


def count_adobe_signatures(pdf_path: str) -> int:
    """Count native signatures; caller must still verify them before signing."""
    reader = PdfReader(pdf_path, strict=False)
    return len(_signed_pdf_fields(reader))


def seal_for_adobe(source_pdf: str, target_dir: str, identity: dict, action: str,
                   ca_backend=None, reserve_bytes: int = MAX_SIG_BYTES) -> str:
    """Append one Adobe-readable CA signature, never overwriting the source.

    For an existing signed PDF, validate every prior signer and append only
    incremental objects. An existing embedded V2 ledger is independently
    verified, but is optional for new native-CA-only signing flows.
    """
    from signoff_v2 import has_v2_evidence, verify_evidence_pdf
    source = Path(source_pdf).resolve()
    if not source.is_file() or not 100 < source.stat().st_size <= MAX_PDF_BYTES:
        raise ValueError('找不到 PDF 或超過可簽署大小限制')
    if has_v2_evidence(str(source)):
        if not verify_evidence_pdf(str(source), ca_backend=ca_backend)['valid']:
            raise ValueError('原有多人稽核證據驗證不通過，已停止 Adobe 簽署')
    if not identity.get('account') or not identity.get('sid'):
        raise ValueError('無法確認目前 Windows 登入身分')
    if ca_backend is None:
        from certificate_gateway import WindowsCertificateBackend
        ca_backend = WindowsCertificateBackend()
    eligible = ca_backend.eligibility()
    if eligible['status'] != 'ready':
        raise RuntimeError('Adobe CA 數位簽章需要個人憑證，不能用 AD 紀錄取代：' + eligible.get('message', ''))
    if not 4096 <= reserve_bytes <= MAX_SIG_BYTES:
        raise ValueError('CMS 預留大小必須介於 4096–32768 bytes')
    original = source.read_bytes()
    prior_count = count_adobe_signatures(str(source))
    if prior_count:
        # This also rejects unapproved revisions, invalid CMS, damaged old
        # signatures and unsupported signature types BEFORE we touch the PDF.
        _verify_structure(original, ca_backend=ca_backend)
    blank = _reserve_signature_field(source, action, identity['account'], reserve_bytes)
    if not blank.startswith(original):
        raise RuntimeError('PDF 增量更新改動了先前簽署的位元組')
    content, br = _prepare_byte_range(blank, reserve_bytes)
    payload = content[:br[1]] + content[br[2]:]
    signed = ca_backend.sign(payload)
    cms = signed.get('cms')
    cert = signed.get('certificate') or {}
    if not cms or not cert.get('thumbprint'):
        raise RuntimeError('CA 沒有傳回有效的憑證簽章')
    if cert.get('upn', '').casefold() != identity.get('upn', '').casefold():
        raise RuntimeError('CA 憑證身分不符 Windows 登入者，已停止 Adobe 封存')
    if len(cms) > reserve_bytes:
        raise RuntimeError(f'CMS 憑證簽章長度 {len(cms)} 超過保留容量 {reserve_bytes}，不可截斷')
    hex_content = cms.hex().encode('ascii').ljust(reserve_bytes * 2, b'0')
    content = content[:br[1] + 1] + hex_content + content[br[2] - 1:]
    if len(content) != len(blank):
        raise RuntimeError('PDF 簽章置入後長度改變，已停止')
    verified = _verify_structure(content, ca_backend=ca_backend)
    if verified['count'] != prior_count + 1:
        raise RuntimeError('Adobe 簽章數量與預期不符；禁止輸出')
    folder = Path(target_dir).expanduser().resolve()
    folder.mkdir(parents=True, exist_ok=True)
    output = None
    for idx in range(1, 1000):
        suffix = '' if idx == 1 else f'_{idx}'
        candidate = folder / (source.stem + '_Adobe_CA' + suffix + '.pdf')
        try:
            fd = os.open(candidate, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
            os.close(fd)
            output = candidate
            break
        except FileExistsError:
            continue
    if output is None:
        raise RuntimeError('輸出檔名無法取得')
    try:
        output.write_bytes(content)
        _verify_structure(output.read_bytes(), ca_backend=ca_backend)
        # Each signature must preserve all earlier revisions exactly.
        if not content.startswith(original):
            raise RuntimeError('PDF 增量更新改動了原始位元組')
        return str(output)
    except Exception:
        output.unlink(missing_ok=True)
        raise


def inspect_adobe_signature(pdf_path: str, ca_backend=None) -> dict:
    try:
        file_data = Path(pdf_path).read_bytes()
        info = _verify_structure(file_data, ca_backend=ca_backend)
        return {'present': True, 'valid': ca_backend is not None,
                'count': info['count'],
                'signatures': [{'sequence': x['sequence'], 'name': x['name'],
                                'reason': x['reason'], 'signed_revision_size': x['signed_revision_size']}
                               for x in info['signatures']],
                'message': f'PDF 共 {info["count"]} 筆標準簽章，結構正確' +
                           ('且各筆 CA 驗證通過' if ca_backend else '；未執行憑證信任驗證'),
                'byte_range': info['byte_range']}
    except Exception as exc:
        return {'present': False, 'valid': False, 'message': str(exc)}
