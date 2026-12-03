# -*- coding: utf-8 -*-
"""On-launch Windows CurrentUser DocumentSigning enrollment.

Runs in a worker thread, never imports pyHanko/Outlook, never accesses Tk.
Only the existing approved AD CS template/permissions control issuance.
"""


def ensure_user_certificate(backend_factory=None):
    """Check eligibility; if missing, submit a single AD CS request.

    No prompt, certificate-store mutation, or downgrade to an image-only
    signature happens in this function. The Windows backend uses the current
    logged-in user, and rechecks eligibility after certreq returns.
    """
    if backend_factory is None:
        from windows_ca import WindowsCertificateBackend
        backend_factory = WindowsCertificateBackend
    backend = backend_factory()
    before = backend.eligibility()
    state = before.get('status')
    if state == 'ready':
        return {
            'status': 'ready', 'attempted': False,
            'certificate': before.get('certificate') or {},
            'message': before.get('message', '已有可使用的個人簽署憑證'),
        }
    if state != 'no_certificate':
        # Do not ask AD CS for a fresh key when the local helper cannot
        # reliably determine the user's existing signing certificate state.
        return {
            'status': 'error', 'attempted': False,
            'message': before.get('message') or '無法可靠地檢查 Windows 個人憑證',
        }
    outcome = backend.enroll_current_user()
    return {
        'status': outcome.get('status', 'error'),
        'attempted': True,
        'certificate': outcome.get('certificate') or {},
        'message': outcome.get('message') or '公司 AD CS 未傳回憑證申請結果',
        'details': outcome.get('details', ''),
    }
