"""User-interface adapter for native CA operations.

The GUI and the Outlook worker use this narrow IPC client.  Certificate
selection, native CMS generation and verification run inside the signing
component. Private keys never leave Windows CurrentUser key storage.
"""
from __future__ import annotations
import base64
import os
from component_gateway import run_component

class WindowsCertificateBackend:
    def __init__(self):
        if os.name != 'nt':
            raise RuntimeError('個人 CA 簽章僅支援 Windows 電腦')

    def eligibility(self):
        return run_component('signing', 'ca_eligibility')

    def list_certificates(self):
        return run_component('signing', 'ca_list')

    def diagnostic_summary(self, limit: int = 6):
        records = self.list_certificates()
        if not records:
            return 'Windows 目前使用者憑證庫（CurrentUser\\My）沒有任何憑證。'
        ready = [r for r in records if r.get('status') == 'ready']
        if ready:
            return f'Windows 憑證庫共有 {len(records)} 張憑證，其中 {len(ready)} 張符合文件簽署條件。'
        rows = [f'找到 {len(records)} 張個人憑證，但沒有符合文件簽署條件的憑證。']
        for r in records[:limit]:
            rows.append(f"• {r.get('subject', '未知憑證')[:90]}：{r.get('reason', '未提供原因')[:150]}")
        return '\n'.join(rows)

    def enroll_current_user(self, template: str | None = None):
        return run_component('signing', 'ca_enroll', template=template)

    @staticmethod
    def _encode(payload: bytes, maximum: int) -> str:
        if not isinstance(payload, bytes) or not payload or len(payload) > maximum:
            raise ValueError('CMS 資料格式或長度不正確')
        return base64.b64encode(payload).decode('ascii')

    def sign(self, payload: bytes):
        result = run_component('signing', 'ca_sign', payload_b64=self._encode(payload, 512 * 1024))
        raw = base64.b64decode(result['cms_b64'], validate=True)
        if not raw or len(raw) > 200000:
            raise RuntimeError('簽署元件回傳的 CMS 簽章長度不正確')
        return {'cms': raw, 'certificate': result['certificate']}

    def verify(self, payload: bytes, cms: bytes):
        return run_component('signing', 'ca_verify',
            payload_b64=self._encode(payload, 512 * 1024),
            cms_b64=self._encode(cms, 200000))
