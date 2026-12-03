"""Isolated Windows PDF CMS signer. Runs only while signing/verifying a PDF.

No network/PFX/private key transfer. Uses Windows CurrentUser key provider.
Protocol: one JSON request on stdin; one JSON response on stdout.
"""
from __future__ import annotations
import json
from pathlib import Path
import sys


def execute(data):
    if not isinstance(data, dict):
        raise ValueError('簽署要求格式錯誤')
    op = data.get('operation')
    # Certificate operations stay in the isolated signing process.  The GUI
    # never opens private keys or launches the native CMS helper itself.
    if op in ('ca_eligibility', 'ca_list', 'ca_enroll', 'ca_sign', 'ca_verify'):
        import base64
        from windows_ca import WindowsCertificateBackend
        backend = WindowsCertificateBackend()
        if op == 'ca_eligibility':
            return backend.eligibility()
        if op == 'ca_list':
            return backend.list_certificates()
        if op == 'ca_enroll':
            template = data.get('template')
            if template is not None and (not isinstance(template, str) or len(template) > 128):
                raise ValueError('AD CS 憑證範本格式不正確')
            return backend.enroll_current_user(template)
        def decode_bytes(field, maximum):
            raw = data.get(field)
            if not isinstance(raw, str) or len(raw) > ((maximum + 2) // 3) * 4 + 8:
                raise ValueError('CMS 資料格式或長度不正確')
            value = base64.b64decode(raw, validate=True)
            if len(value) > maximum:
                raise ValueError('CMS 資料超過長度限制')
            return value
        payload = decode_bytes('payload_b64', 512 * 1024)
        if op == 'ca_sign':
            signed = backend.sign(payload)
            return {'cms_b64': base64.b64encode(signed['cms']).decode('ascii'),
                    'certificate': signed['certificate']}
        cms = decode_bytes('cms_b64', 200000)
        return backend.verify(payload, cms)
    if op == 'inspect':
        source = Path(str(data.get('source') or ''))
        if not source.is_file() or source.suffix.lower() != '.pdf':
            raise ValueError('簽章檢視需要有效 PDF 原稿')
        from signature_metadata import inspect_signature_metadata
        return inspect_signature_metadata(source)
    if op == 'verify':
        from signature_verification import verify_pdf_crypto
        return verify_pdf_crypto(str(data['source']), int(data.get('expected_min_signatures', 1)))
    if op == 'sign':
        source, dest = Path(data['source']), Path(data['destination'])
        if not source.is_file() or source.suffix.lower() != '.pdf' or dest.suffix.lower() != '.pdf':
            raise ValueError('正式簽署要求必須提供有效 PDF 輸入及輸出')
        if not isinstance(data.get('identity'), dict):
            raise ValueError('正式簽署要求缺少 Windows 使用者身分')
        from windows_cng_signer import sign_pdf_with_windows_certificate
        signed = sign_pdf_with_windows_certificate(str(source), str(dest), data['identity'],
                                                   str(data.get('reason') or ''), data.get('field_name'))
        # One worker process both signs and checks all historical revisions.
        from signature_verification import verify_pdf_crypto
        try:
            signed['verification'] = verify_pdf_crypto(
                signed['path'], int(data.get('expected_min_signatures', 1)))
        except Exception:
            Path(signed['path']).unlink(missing_ok=True)
            raise
        return signed
    raise ValueError('不支援的數位簽章操作')


def _self_test():
    import pyhanko
    import pyhanko_certvalidator
    import pymupdf
    from signature_verification import verify_pdf_crypto
    from windows_cng_signer import sign_pdf_with_windows_certificate
    from windows_ca import WindowsCertificateBackend
    # Verification of file availability only; signing needs actual Windows CA.
    if not (WindowsCertificateBackend._source(None).parent / 'PDFQuickSign.CertificateCms.exe').is_file():
        raise FileNotFoundError('數位簽章元件缺少 PDFQuickSign.CertificateCms.exe')
    return {'module': 'signing', 'ready': True, 'certificate_tested': False}


def _flag_value(flag: str) -> str | None:
    """Read a single, explicitly passed IPC pathname from argv."""
    if flag not in sys.argv:
        return None
    index = sys.argv.index(flag) + 1
    if index >= len(sys.argv) or sys.argv[index].startswith('--'):
        raise ValueError(f'參數 {flag} 缺少檔案路徑')
    return sys.argv[index]


def main():
    """Run one signing request; never load the PDF editor or Outlook UI.

    PyInstaller --windowed executables have no reliable stdout/stdin handles on
    Windows.  Frozen workers therefore exchange UTF-8 JSON files in a unique
    per-user temporary directory created by the parent, not through a pipe.
    """
    response_file = None
    try:
        response_file = _flag_value('--response-file')
        if '--self-test' in sys.argv:
            result = _self_test()
        elif '--request-file' in sys.argv:
            request_file = Path(_flag_value('--request-file'))
            if request_file.stat().st_size > 1024 * 1024:
                raise ValueError('簽署要求資料過大')
            result = execute(json.loads(request_file.read_text(encoding='utf-8')))
        elif '--request' in sys.argv:
            raw = sys.stdin.buffer.read(1024 * 1024 + 1)
            if len(raw) > 1024 * 1024:
                raise ValueError('簽署要求資料過大')
            result = execute(json.loads(raw.decode('utf-8')))
        else:
            raise ValueError('請由 PDFQuickSign 主程式呼叫簽章元件')
        reply = {'ok': True, 'result': result}
        code = 0
    except Exception as exc:
        reply = {'ok': False, 'error': str(exc)}
        code = 2
    payload = (json.dumps(reply, ensure_ascii=True) + '\n').encode('ascii')
    if response_file:
        try:
            # Exclusive creation prevents silently replacing an unrelated file.
            with Path(response_file).open('xb') as handle:
                handle.write(payload)
        except Exception:
            return 2
    else:
        stream = getattr(sys.stdout, 'buffer', None)
        if stream is None:
            return 2
        stream.write(payload)
        stream.flush()
    return code


if __name__ == '__main__':
    raise SystemExit(main())
