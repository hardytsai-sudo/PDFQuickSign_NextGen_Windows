"""PDFQuickSign NextGen (Windows WebView2 Edition) — Desktop Launcher.

Starts the local Python backend on 127.0.0.1 and opens the modern Web UI inside:
1. Windows native Edge WebView2 via pywebview (gui='edgechromium')
2. Fallback: Microsoft Edge App window (--app=...) or default browser.
"""
from __future__ import annotations

import ctypes
import os
from pathlib import Path
import shutil
import subprocess
import sys
import time
import webbrowser

from web_backend import AppState, start_backend_server


def _enable_windows_dpi_awareness() -> None:
    if os.name != 'nt':
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)  # Per-Monitor DPI Aware
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def _register_install_path() -> None:
    """Record InstallPath and ExePath in HKCU\\Software\\PDFQuickSign for Outlook add-in."""
    if os.name != 'nt':
        return
    try:
        import winreg
        frozen = bool(getattr(sys, 'frozen', False))
        root_dir = Path(sys.executable if frozen else __file__).resolve().parent
        exe_path = str(Path(sys.executable).resolve()) if frozen else ''
        with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, r'Software\PDFQuickSign', 0, winreg.KEY_WRITE) as k:
            winreg.SetValueEx(k, 'InstallPath', 0, winreg.REG_SZ, str(root_dir))
            winreg.SetValueEx(k, 'ExePath', 0, winreg.REG_SZ, exe_path)
    except Exception:
        pass


def _find_edge() -> str | None:
    if os.name != 'nt':
        return None
    for cand in (
        shutil.which('msedge'),
        os.path.join(os.environ.get('PROGRAMFILES(X86)', r'C:\Program Files (x86)'), 'Microsoft', 'Edge', 'Application', 'msedge.exe'),
        os.path.join(os.environ.get('PROGRAMFILES', r'C:\Program Files'), 'Microsoft', 'Edge', 'Application', 'msedge.exe'),
        os.path.join(os.environ.get('LOCALAPPDATA', ''), 'Microsoft', 'Edge', 'Application', 'msedge.exe'),
    ):
        if cand and os.path.isfile(cand):
            return cand
    return None


def _parse_outlook_job_arg() -> str | None:
    argv = sys.argv[1:]
    for i, arg in enumerate(argv):
        if arg == '--outlook-job' and i + 1 < len(argv):
            return argv[i + 1]
    return None


def main():
    _enable_windows_dpi_awareness()
    _register_install_path()
    state = AppState()
    outlook_job = _parse_outlook_job_arg()
    if outlook_job:
        try:
            state.import_outlook_job_file(outlook_job)
        except Exception as exc:
            print(f'無法匯入 Outlook 工作檔：{exc}')
    server, url = start_backend_server(state, host='127.0.0.1', port=0)
    print(f'PDFQuickSign NextGen (Windows) running at {url}')
    try:
        try:
            import webview
            webview.create_window(
                'PDFQuickSign NextGen｜Windows 原生 WebView2 簽署工作區',
                url=url,
                width=1360,
                height=860,
                min_size=(960, 640),
            )
            webview.start(gui='edgechromium' if os.name == 'nt' else None)
            return
        except Exception as exc:
            print(f'pywebview WebView2 未啟用 ({exc})，改用 Edge App 模式啟動…')

        edge = _find_edge()
        if edge:
            proc = subprocess.Popen([edge, f'--app={url}', '--window-size=1360,860'])
            proc.wait()
        else:
            webbrowser.open(url)
            print('已在瀏覽器開啟；按 Ctrl+C 結束本機服務。')
            while True:
                time.sleep(1)
    except KeyboardInterrupt:
        pass
    finally:
        server.shutdown()
        server.server_close()
        state.cleanup()


if __name__ == '__main__':
    main()
