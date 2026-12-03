"""pyHanko bridge for a non-exportable Windows CurrentUser certificate key.

Python receives only the public certificate chain. Raw CMS signed attributes
are sent to the bundled .NET helper, which calls the certificate's CNG/CAPI
provider; no PFX, private-key bytes, or password are used or accepted.
"""
from __future__ import annotations

import asyncio
import os
from pathlib import Path
import tempfile
import uuid

from asn1crypto import algos, x509 as asn1_x509
from cryptography import x509 as crypto_x509
from pyhanko.pdf_utils.incremental_writer import IncrementalPdfFileWriter
from pyhanko.sign import signers
from pyhanko.sign.fields import SigFieldSpec
from pyhanko_certvalidator.registry import SimpleCertificateStore


class WindowsCngSigner(signers.Signer):
    """RSA/SHA-256 signer backed by the current user's protected key."""

    def __init__(self, backend):
        self._backend = backend
        material = backend.certificate_material()
        if material.get('algorithm') != 'RSA':
            raise RuntimeError('目前僅支援 RSA 個人文件簽署憑證；請向 IT 申請 RSA 範本')
        self.certificate_info = material['certificate']
        cert = asn1_x509.Certificate.load(material['certificate_der'])
        chain = [asn1_x509.Certificate.load(item) for item in material['chain_der']]
        registry = SimpleCertificateStore.from_certs(chain)
        self._signature_size = crypto_x509.load_der_x509_certificate(
            material['certificate_der']
        ).public_key().key_size // 8
        super().__init__(
            signing_cert=cert,
            cert_registry=registry,
            signature_mechanism=algos.SignedDigestAlgorithm({'algorithm': 'sha256_rsa'}),
            embed_roots=False,
        )

    async def async_sign_raw(self, data: bytes, digest_algorithm: str, dry_run=False) -> bytes:
        if digest_algorithm.lower() != 'sha256':
            raise RuntimeError('Windows CA 簽署器僅允許 SHA-256')
        if dry_run:
            return bytes(self._signature_size)
        return await asyncio.to_thread(self._backend.sign_prehash_attributes, data)


def sign_pdf_with_windows_certificate(source_pdf: str, destination_pdf: str, identity: dict,
                                      reason: str, field_name: str | None = None) -> dict:
    """Append a standard pyHanko PDF approval signature atomically.

    ``source_pdf`` is never modified. Any error removes the temporary output;
    callers must finish PyMuPDF edits before invoking this function.
    """
    from windows_ca import WindowsCertificateBackend

    source = Path(source_pdf).resolve()
    destination = Path(destination_pdf).resolve()
    if not source.is_file() or source.suffix.lower() != '.pdf':
        raise ValueError('找不到要進行數位簽章的 PDF')
    if destination == source:
        raise ValueError('數位簽章不可覆寫原始 PDF')
    if destination.exists():
        raise FileExistsError('輸出檔案已存在，不允許覆寫已簽署文件')
    backend = WindowsCertificateBackend()
    signer = WindowsCngSigner(backend)
    expected_upn = str(identity.get('upn') or '').casefold()
    actual_upn = str(signer.certificate_info.get('upn') or '').casefold()
    if not expected_upn or actual_upn != expected_upn:
        raise RuntimeError('個人憑證 UPN 與目前 Windows 登入身分不符，已停止簽署')
    destination.parent.mkdir(parents=True, exist_ok=True)
    fd, temporary_name = tempfile.mkstemp(prefix='.pdfqs_pyhanko_', suffix='.pdf', dir=destination.parent)
    os.close(fd)
    temporary = Path(temporary_name)
    try:
        metadata = signers.PdfSignatureMetadata(
            field_name=field_name or ('PDFQuickSign_' + uuid.uuid4().hex),
            md_algorithm='sha256',
            reason=(reason or 'PDF document approval')[:250],
            name=str(identity.get('account') or signer.certificate_info.get('subject') or '')[:150],
        )
        field_spec = SigFieldSpec(sig_field_name=metadata.field_name, on_page=0, box=(0, 0, 0, 0))
        with source.open('rb') as source_handle, temporary.open('wb') as destination_handle:
            writer = IncrementalPdfFileWriter(source_handle)
            signers.PdfSigner(metadata, signer, new_field_spec=field_spec).sign_pdf(
                writer, output=destination_handle
            )
        if temporary.stat().st_size <= source.stat().st_size:
            raise RuntimeError('pyHanko 未產生有效的增量簽署版本')
        from signature_verification import verify_pdf_crypto
        # Validate the actual cryptographic CMS signature *before* publishing.
        # Even a perfectly shaped /Sig widget may carry an invalid signature.
        verify_pdf_crypto(str(temporary))
        if destination.exists():
            raise FileExistsError('簽章期間輸出檔案被其他程序建立，已停止覆寫')
        os.rename(temporary, destination)
        return {'path': str(destination), 'certificate': signer.certificate_info,
                'field_name': metadata.field_name, 'engine': 'pyHanko + Windows CNG/CryptoAPI'}
    except Exception:
        temporary.unlink(missing_ok=True)
        raise
