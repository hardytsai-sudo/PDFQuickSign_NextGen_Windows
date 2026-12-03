"""Offline, fail-closed cryptographic verification for PDFQuickSign PDF approvals.

Cryptographic integrity (CMS + ByteRange) is distinct from Adobe's trust,
revocation, policy or timestamp decisions. No CA trust is inferred here.
"""
from __future__ import annotations

import os
from pathlib import Path


def verify_pdf_crypto(pdf_path: str, expected_min_signatures: int = 1) -> dict:
    """Raise if any embedded Adobe PDF signature fails cryptographic validation.

    pyHanko reads PDF /Sig and checks actual CMS signatures and signed ranges.
    Network fetching is intentionally disabled here; Adobe/IT separately
    determines corporate CA trust and online revocation status.
    """
    from pyhanko.pdf_utils.reader import PdfFileReader
    from pyhanko.sign.validation import validate_pdf_signature
    from pyhanko_certvalidator import ValidationContext

    path = Path(pdf_path)
    if not path.is_file() or path.stat().st_size < 100:
        raise ValueError('找不到有效的 PDF 簽章檔案')
    with path.open('rb') as stream:
        reader = PdfFileReader(stream)
        signatures = reader.embedded_signatures
        if len(signatures) < expected_min_signatures:
            raise ValueError('PDF 缺少預期的 Adobe 數位簽章欄位')
        if not signatures:
            raise ValueError('PDF 沒有任何可驗證的憑證數位簽章')
        checked = []
        for index, embedded in enumerate(signatures, 1):
            # A signature must cover its complete historical revision. The last
            # signature must end at the final byte of the delivered PDF.
            byte_range = tuple(int(v) for v in embedded.sig_object['/ByteRange'])
            size = path.stat().st_size
            if (len(byte_range) != 4 or byte_range[0] != 0
                    or byte_range[1] <= 0 or byte_range[2] <= byte_range[1]
                    or byte_range[3] <= 0
                    or byte_range[2] + byte_range[3] > size):
                raise ValueError(f'第 {index} 筆簽章 ByteRange 不合法')
            if index == len(signatures) and byte_range[2] + byte_range[3] != size:
                raise ValueError('最後一筆簽章未涵蓋完整 PDF')
            # The result's intact/valid fields are independent from CA trust.
            # skip_diff only avoids conflating permitted incremental updates
            # with actual signature-byte integrity verification.
            status = validate_pdf_signature(
                embedded,
                signer_validation_context=ValidationContext(allow_fetching=False),
                skip_diff=True,
            )
            if not status.intact or not status.valid:
                raise ValueError(f'第 {index} 筆 PDF 的密碼學簽章驗證失敗')
            checked.append({'index': index, 'intact': True, 'valid': True,
                            'ca_trust_verified': False})
        return {'valid': True, 'count': len(checked), 'signatures': checked,
                'ca_trust_verified': False}
