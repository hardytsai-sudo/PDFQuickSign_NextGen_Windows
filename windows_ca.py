"""Windows Certificate Store adapter for PDFQuickSign detached CMS evidence."""
from __future__ import annotations
import os
import subprocess
import sys
from pathlib import Path
import tempfile


class WindowsCertificateBackend:
    def __init__(self):
        if os.name != 'nt':
            raise RuntimeError('個人 CA 簽章僅支援 Windows 電腦')
        self._exe = None
        self._selected_thumbprint = None
        self._selected_cert_der = None

    def _source(self):
        base = Path(getattr(sys, '_MEIPASS', Path(__file__).resolve().parent))
        return base / 'signing' / 'CertificateCms.cs'

    def _helper(self):
        """Use only the helper compiled at packaging time; never create runtime EXEs."""
        if self._exe is not None and self._exe.is_file():
            return self._exe
        base = Path(getattr(sys, '_MEIPASS', Path(__file__).resolve().parent))
        shipped = base / 'signing' / 'PDFQuickSign.CertificateCms.exe'
        if not shipped.is_file():
            raise RuntimeError('發行包缺少預先編譯的 Windows 原生憑證簽署元件，請重新執行 BUILD_EXE.bat')
        self._exe = shipped
        return shipped

    def _call(self, argv, timeout=90):
        result = subprocess.run([str(self._helper())] + argv,
                                capture_output=True, text=True, errors='replace', timeout=timeout,
                                creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        values = {}
        for line in (result.stdout or '').splitlines():
            if '=' in line:
                k, v = line.split('=', 1)
                values[k.strip()] = v.strip()
        return result, values

    def certificate_material(self):
        """Return public certificate material for pyHanko, never a private key.

        The C# helper resolves the CurrentUser\\My key and validates identity,
        validity and online chain status before exposing these public DER blobs.
        """
        result, values = self._call(['/info'])
        if result.returncode or 'CERT_READY' not in result.stdout:
            raise RuntimeError('無法讀取可用個人憑證：' + (result.stderr or result.stdout)[-1400:])
        import base64
        cert = values.get('CERT_DER_BASE64', '')
        chain = [line.split('=', 1)[1].strip() for line in (result.stdout or '').splitlines()
                 if line.startswith('CHAIN_DER_BASE64=')]
        if not cert:
            raise RuntimeError('憑證服務未傳回公開憑證資料')
        self._selected_thumbprint = values.get('THUMBPRINT', '')
        cert_der = base64.b64decode(cert, validate=True)
        self._selected_cert_der = cert_der
        return {
            'certificate_der': cert_der,
            'chain_der': [base64.b64decode(item, validate=True) for item in chain],
            'algorithm': values.get('KEY_ALGORITHM', ''),
            'certificate': {'upn': values.get('CERT_UPN', ''),
                            'thumbprint': values.get('THUMBPRINT', ''),
                            'subject': values.get('SUBJECT', ''),
                            'issuer': values.get('ISSUER', ''),
                            'expires_utc': values.get('EXPIRES_UTC', '')},
        }

    def list_certificates(self) -> list[dict]:
        """Show all local certificates and rejection reasons (read only).

        Signing still uses /find and enforces the original strict eligibility rules.
        """
        # Native helper advertises /list, not /diagnose.
        result, _ = self._call(['/diagnose'], timeout=180)
        if result.returncode:
            raise RuntimeError('無法列出 Windows 個人憑證：' + (result.stderr or result.stdout)[-1400:])
        records, current = [], None
        for line in (result.stdout or '').splitlines():
            line = line.strip()
            if line == 'CERT_BEGIN':
                current = {}
            elif line == 'CERT_END':
                if current is not None:
                    records.append(current)
                current = None
            elif current is not None and '=' in line:
                key, value = line.split('=', 1)
                current[key.lower()] = value.strip()
        return records

    def diagnostic_summary(self, limit: int = 6) -> str:
        """Brief explanation for GUI: whether certs exist and why none is eligible."""
        records = self.list_certificates()
        if not records:
            return 'Windows 目前使用者憑證庫（CurrentUser\\My）沒有任何憑證。'
        ready = [r for r in records if r.get('status') == 'ready']
        if ready:
            return f'Windows 憑證庫共有 {len(records)} 張憑證，其中 {len(ready)} 張符合文件簽署條件。'
        rows = [f'找到 {len(records)} 張個人憑證，但沒有符合目前使用者文件簽署條件的憑證。']
        for r in records[:limit]:
            name = r.get('subject', '未知憑證')
            reason = r.get('reason', '未提供原因')
            rows.append(f'• {name[:90]}：{reason[:150]}')
        if len(records) > limit:
            rows.append(f'其餘 {len(records) - limit} 張可透過 Windows 憑證管理員查看。')
        return '\n'.join(rows)

    def sign_prehash_attributes(self, signed_attributes: bytes) -> bytes:
        """Sign pyHanko CMS signed attributes through Windows CNG/CryptoAPI.

        The private key stays in its Windows key provider. This method is RSA
        SHA-256 / PKCS#1 v1.5 only; unsupported certificate algorithms fail
        closed instead of silently falling back to a different signing path.
        """
        if not signed_attributes or len(signed_attributes) > 1024 * 1024:
            raise ValueError('CMS 待簽屬性長度不正確')
        with tempfile.TemporaryDirectory(prefix='pdfqs_cng_') as tmp:
            source, signature = Path(tmp) / 'signed-attributes.der', Path(tmp) / 'signature.bin'
            source.write_bytes(signed_attributes)
            # Contract printed by the native helper:
            #   /rawsign <signed-attrs> <signature>
            # Passing an extra thumbprint previously caused it to print Usage
            # instead of creating a signature.
            result, values = self._call(['/rawsign', str(source), str(signature)])
            if result.returncode or 'RAW_SIGNATURE_CREATED' not in (result.stdout or '') or not signature.is_file():
                output = (result.stderr or result.stdout or '')[-1400:]
                if 'Usage:' in output:
                    raise RuntimeError('Windows 簽章元件參數格式不符（/rawsign）：' + output)
                raise RuntimeError('Windows CNG/CryptoAPI 簽署失敗：' + output)
            signed_bytes = signature.read_bytes()
            # /rawsign has no certificate-selection argument. Verify its result
            # against the exact public certificate obtained from /info before
            # allowing pyHanko to embed it; a changed/mismatched cert fails closed.
            if not self._selected_cert_der or not self._selected_thumbprint:
                raise RuntimeError('簽署前尚未鎖定個人憑證；請重新讀取憑證後簽署')
            from cryptography import x509
            from cryptography.exceptions import InvalidSignature
            from cryptography.hazmat.primitives import hashes
            from cryptography.hazmat.primitives.asymmetric import padding
            signer_cert = x509.load_der_x509_certificate(self._selected_cert_der)
            try:
                signer_cert.public_key().verify(
                    signed_bytes, signed_attributes, padding.PKCS1v15(), hashes.SHA256())
            except (InvalidSignature, ValueError, TypeError) as exc:
                raise RuntimeError('簽章不是由先前選定的個人憑證產生；為防止簽錯身分，已停止簽署') from exc
            return signed_bytes

    def eligibility(self):
        try:
            result, values = self._call(['/find'])
            if result.returncode == 0 and 'CERT_READY' in result.stdout:
                return {'status': 'ready', 'message': '已有可用的個人文件簽署憑證（離線不檢查撤銷狀態）',
                        'certificate': {'upn': values.get('CERT_UPN', ''),
                                        'thumbprint': values.get('THUMBPRINT', ''),
                                        'subject': values.get('SUBJECT', '')}}
            if result.returncode == 20 and 'NO_CERT' in result.stdout:
                return {'status': 'no_certificate', 'message': values.get('DETAIL', '無可用個人憑證')}
            return {'status': 'error', 'message': (result.stderr or result.stdout)[-1000:]}
        except Exception as exc:
            return {'status': 'error', 'message': str(exc)}

    def enroll_current_user(self, template: str | None = None) -> dict:
        """Request an AD CS certificate through Windows native enrollment.

        A template name is deliberately required from the approved deployment
        configuration (or ``PDFQUICKSIGN_ADCS_TEMPLATE``). This code neither
        changes CA configuration nor creates a certificate request with an
        unknown template. ``certreq`` runs as the logged-in user, so template
        ACLs and key-export policy remain controlled by AD CS.
        """
        if os.name != 'nt':
            return {'status': 'error', 'message': 'AD CS 憑證申請僅支援 Windows'}
        template = (template or os.environ.get('PDFQUICKSIGN_ADCS_TEMPLATE') or 'UserSignature').strip()
        if not template:
            return {'status': 'needs_template',
                    'message': '尚未設定公司核准的 AD CS 憑證範本（PDFQUICKSIGN_ADCS_TEMPLATE）'}
        certreq = Path(os.environ.get('WINDIR', r'C:\Windows')) / 'System32' / 'certreq.exe'
        if not certreq.is_file():
            return {'status': 'error', 'message': '此 Windows 找不到 certreq.exe'}
        try:
            result = subprocess.run([str(certreq), '-user', '-q', '-enroll', template],
                                    capture_output=True, text=True, errors='replace', timeout=180,
                                    creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        except subprocess.TimeoutExpired:
            return {'status': 'error', 'message': 'AD CS 憑證申請逾時；請確認網域、VPN 與 CA 可連線'}
        output = ((result.stdout or '') + '\n' + (result.stderr or '')).strip()
        if result.returncode:
            return {'status': 'error', 'message': 'AD CS 申請失敗：' + output[-1800:]}
        ready = self.eligibility()
        if ready.get('status') != 'ready':
            return {'status': 'pending_or_unusable',
                    'message': 'Windows 已送出憑證申請，但尚未取得符合 PDFQuickSign 條件的憑證：'
                               + ready.get('message', ''), 'details': output[-1800:]}
        return {'status': 'ready', 'message': 'AD CS 個人憑證已安裝到 CurrentUser\\My',
                'certificate': ready.get('certificate'), 'details': output[-1800:]}

    def sign(self, payload: bytes):
        with tempfile.TemporaryDirectory(prefix='pdfqs_cms_') as tmp:
            p, sig = Path(tmp) / 'payload', Path(tmp) / 'signed.cms'
            p.write_bytes(payload)
            # Native /sign accepts only payload and cms paths. The certificate
            # thumbprint is checked in the response, not added as an argument.
            result, values = self._call(['/sign', str(p), str(sig)], timeout=150)
            if result.returncode or not sig.is_file() or 'CMS_SIGNED' not in (result.stdout or ''):
                output = (result.stderr or result.stdout or '')[-1400:]
                if 'Usage:' in output:
                    raise RuntimeError('Windows 簽章元件參數格式不符（/sign）：' + output)
                raise RuntimeError('Windows CA 個人憑證簽署失敗：' + output)
            if (self._selected_thumbprint and
                    values.get('THUMBPRINT', '').casefold() != self._selected_thumbprint.casefold()):
                raise RuntimeError('憑證簽署身分與先前選取憑證不一致，已停止輸出')
            return {'cms': sig.read_bytes(), 'certificate': {
                'upn': values.get('CERT_UPN', ''),
                'thumbprint': values.get('THUMBPRINT', ''),
                'subject': values.get('SUBJECT', ''),
                'issuer': values.get('ISSUER', ''),
                'expires_utc': values.get('EXPIRES_UTC', '')}}

    def verify(self, payload: bytes, cms: bytes):
        with tempfile.TemporaryDirectory(prefix='pdfqs_cms_') as tmp:
            p, sig = Path(tmp) / 'payload', Path(tmp) / 'signed.cms'
            p.write_bytes(payload)
            sig.write_bytes(cms)
            result, values = self._call(['/verify', str(p), str(sig)])
            return {'valid': bool(result.returncode == 0 and 'CMS_VERIFIED' in result.stdout),
                    'thumbprint': values.get('THUMBPRINT', ''),
                    'upn': values.get('CERT_UPN', ''),
                    'message': (result.stderr or result.stdout)[-1200:]}
