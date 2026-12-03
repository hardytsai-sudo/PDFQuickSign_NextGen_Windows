"""Isolated Classic Outlook COM integration, never loaded by the main GUI."""
from __future__ import annotations
import json
import os
from pathlib import Path
import sys


def execute(data):
    if not isinstance(data, dict):
        raise ValueError('Outlook 操作格式錯誤')
    op = data.get('operation')
    if op in ('status', 'diagnostic', 'enable', 'disable', 'available'):
        import outlook_integration as addon
        if op == 'status':
            return {'message': addon.status()}
        if op == 'diagnostic':
            return {'message': addon.read_diagnostic(2600)}
        if op == 'available':
            return {'available': addon.outlook_available()}
        if op == 'enable':
            return {'message': addon.enable()}
        if op == 'disable':
            return {'message': addon.disable()}
    if op in ('selected', 'job'):
        from outlook_bridge import save_mail_pdfs, get_mail
        if op == 'selected':
            from outlook_import import get_selected_mail
            mail = get_selected_mail()
            entry_id, store_id = str(mail.EntryID), str(mail.Parent.StoreID)
        else:
            entry_id, store_id = str(data['entry_id']), str(data['store_id'])
            mail = get_mail(entry_id, store_id)
        folder = Path(data['folder']).resolve()
        if not folder.is_dir():
            raise ValueError('找不到主程式附件暫存資料夾')
        return {'entry_id': entry_id, 'store_id': store_id,
                'paths': save_mail_pdfs(mail, str(folder))}
    if op == 'reply':
        from outlook_bridge import create_reply_draft
        paths = data.get('paths')
        if not isinstance(paths, list) or not paths:
            raise ValueError('回覆郵件沒有已簽署附件')
        # Do not trust caller-supplied labels; require PDF cryptographic proof.
        from signing_gateway import verify_pdf_crypto
        for path in paths:
            verify_pdf_crypto(str(path))
        create_reply_draft(str(data['entry_id']), str(data['store_id']),
                           paths, reply_all=bool(data.get('reply_all', False)))
        return {'draft_displayed': True, 'attachments': len(paths)}
    raise ValueError('不支援的 Outlook 操作')


def _self_test():
    import win32com.client
    import outlook_integration as addon
    if not addon.source_path().is_file() or not addon.probe_source_path().is_file():
        raise FileNotFoundError('Outlook 增益集安裝來源檔案不完整')
    return {'module': 'outlook', 'ready': True, 'outlook_login_tested': False}


def main():
    try:
        if '--self-test' in sys.argv:
            result = _self_test()
        elif '--request' in sys.argv:
            raw = sys.stdin.buffer.read(1024 * 1024 + 1)
            if len(raw) > 1024 * 1024:
                raise ValueError('Outlook 要求資料過大')
            result = execute(json.loads(raw.decode('utf-8')))
        else:
            raise ValueError('請從 PDFQuickSign 主程式呼叫 Outlook 元件')
        sys.stdout.buffer.write((json.dumps({'ok': True, 'result': result}, ensure_ascii=True) + '\n').encode('ascii'))
        sys.stdout.buffer.flush()
        return 0
    except Exception as exc:
        sys.stdout.buffer.write((json.dumps({'ok': False, 'error': str(exc)}, ensure_ascii=True) + '\n').encode('ascii'))
        sys.stdout.buffer.flush()
        return 2


if __name__ == '__main__':
    raise SystemExit(main())
