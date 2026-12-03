"""Small on-demand IPC adapter. No PDF signer, Outlook COM or cryptography imports.

The main GUI never loads optional component libraries.  Each standalone component
runs for one user action, returns a small JSON result, then exits to release RAM.
"""
from __future__ import annotations

import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile

_COMPONENTS = {
    'signing': ('PDFQuickSign.Signing.exe', 'signing_worker.py'),
    'outlook': ('PDFQuickSign.Outlook.exe', 'outlook_worker.py'),
}


def _command(component: str) -> list[str]:
    if component not in _COMPONENTS:
        raise ValueError('未知的 PDFQuickSign 元件')
    exe, pyfile = _COMPONENTS[component]
    frozen = bool(getattr(sys, 'frozen', False))
    root = Path(sys.executable if frozen else __file__).resolve().parent
    # Optional workers are siblings in Release/PDFQuickSign/components/.
    if frozen and root.parent.name.lower() == 'components' and root.name.lower() in _COMPONENTS:
        root = root.parent.parent
    if frozen:
        # PyInstaller releases used isolated component folders.  cx_Freeze
        # shares one dependency directory, so its worker executables are kept
        # beside the main executable.  Accept both layouts during migration.
        candidates = (
            root / 'components' / component / exe,
            root / exe,
        )
        for child in candidates:
            if child.is_file():
                return [str(child), '--request']
        raise RuntimeError(
            f'找不到選用元件 {component}：' + ' / '.join(str(p) for p in candidates)
            + '。請重新封裝並複製完整 Release 資料夾。')
    child = root / pyfile
    if not child.is_file():
        raise RuntimeError(f'找不到元件原始碼：{child}')
    return [sys.executable, str(child), '--request']


def _decode_reply(component: str, proc, response_text: str) -> dict:
    try:
        reply = json.loads(response_text)
    except (ValueError, TypeError) as exc:
        raise RuntimeError(f'{component} 元件沒有傳回有效結果（exit {proc.returncode}）：'
                           + (proc.stderr or response_text or '')[-1200:]) from exc
    if not isinstance(reply, dict) or reply.get('ok') is not True or proc.returncode:
        message = str(reply.get('error', '未知失敗')) if isinstance(reply, dict) else '格式錯誤'
        raise RuntimeError(f'{component} 操作失敗：{message[:1800]}')
    return reply['result']


def run_component(component: str, operation: str, *, timeout: int = 250, **params) -> dict:
    """Execute one isolated operation.  No unsigned/in-process fallback."""
    if not operation or not isinstance(operation, str):
        raise ValueError('元件操作名稱不正確')
    request = {'operation': operation, **params}
    cmd = _command(component)
    # The signing worker is compiled with --windowed. In that mode a child invocation
    # cannot reliably use stdio: isolated UTF-8 request/response files replace
    # pipes. The files contain paths and public certificate identity, never keys.
    if component == 'signing' and bool(getattr(sys, 'frozen', False)):
        with tempfile.TemporaryDirectory(prefix='pdfqs_sign_ipc_') as folder:
            base = Path(folder)
            req_path = base / 'request.json'
            result_path = base / 'response.json'
            req_path.write_text(json.dumps(request, ensure_ascii=False), encoding='utf-8')
            proc = subprocess.run(
                [*cmd, '--request-file', str(req_path), '--response-file', str(result_path)],
                text=True, capture_output=True, encoding='utf-8', errors='replace',
                timeout=timeout, creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0),
                check=False,
            )
            output = result_path.read_text(encoding='utf-8') if result_path.is_file() else ''
            return _decode_reply(component, proc, output)
    proc = subprocess.run(
        [*cmd, '--request'], input=json.dumps(request, ensure_ascii=False),
        text=True, capture_output=True, encoding='utf-8', errors='replace',
        timeout=timeout, creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0),
        check=False,
    )
    return _decode_reply(component, proc, proc.stdout)
