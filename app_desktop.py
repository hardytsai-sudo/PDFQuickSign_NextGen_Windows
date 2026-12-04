"""Desktop Launcher (Windows WebView2 Edition).

Starts the local Python backend on 127.0.0.1 and opens the Web UI inside:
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


def _resolve_ico_path() -> Path | None:
    candidates = [
        Path(getattr(sys, '_MEIPASS', Path(__file__).resolve().parent)) / 'PDFQuickSign.ico',
        Path(__file__).resolve().parent / 'PDFQuickSign.ico',
        Path(sys.executable).resolve().parent / 'PDFQuickSign.ico',
    ]
    for p in candidates:
        if p.is_file():
            return p
    return None


def _enable_windows_dpi_and_appid() -> None:
    if os.name != 'nt':
        return
    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID('PDFQuickSign.NextGen.Desktop')
    except Exception:
        pass
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)  # Per-Monitor DPI Aware
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def _apply_native_window_icon(win) -> None:
    """Restore PDFQuickSign.ico on Windows titlebar & taskbar while keeping caption text blank."""
    try:
        win.set_title(' ')
    except Exception:
        pass
    if os.name != 'nt':
        return
    ico = _resolve_ico_path()
    try:
        native = getattr(win, 'native', None)
        if native is not None:
            import System.Drawing  # type: ignore
            if ico is not None:
                native.Icon = System.Drawing.Icon(str(ico))
            elif getattr(sys, 'frozen', False):
                native.Icon = System.Drawing.Icon.ExtractAssociatedIcon(sys.executable)
            native.ShowIcon = True
    except Exception:
        pass
    if ico is not None:
        try:
            native = getattr(win, 'native', None)
            hwnd = int(native.Handle.ToInt64()) if (native is not None and hasattr(native, 'Handle')) else 0
            if hwnd:
                user32 = ctypes.windll.user32
                IMAGE_ICON = 1
                LR_LOADFROMFILE = 0x0010
                WM_SETICON = 0x0080
                hicon_sm = user32.LoadImageW(None, str(ico), IMAGE_ICON, 16, 16, LR_LOADFROMFILE)
                hicon_lg = user32.LoadImageW(None, str(ico), IMAGE_ICON, 32, 32, LR_LOADFROMFILE)
                if hicon_sm:
                    user32.SendMessageW(hwnd, WM_SETICON, 0, hicon_sm)
                if hicon_lg:
                    user32.SendMessageW(hwnd, WM_SETICON, 1, hicon_lg)
        except Exception:
            pass


def _register_install_path() -> None:
    """Record InstallPath and ExePath in HKCU\Software\PDFQuickSign for Outlook add-in."""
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
    _enable_windows_dpi_and_appid()
    _register_install_path()
    state = AppState()
    outlook_job = _parse_outlook_job_arg()
    if outlook_job:
        try:
            state.import_outlook_job_file(outlook_job)
        except Exception as exc:
            print(f'無法匯入 Outlook 工作檔：{exc}')
    server, url = start_backend_server(state, host='127.0.0.1', port=0)
    ico = _resolve_ico_path()
    try:
        try:
            import webview
            try:
                webview.settings['ALLOW_DOWNLOADS'] = True
            except Exception:
                pass
            win = webview.create_window(
                ' ',
                url=url,
                width=1360,
                height=860,
                min_size=(960, 640),
            )
            def _on_win_ready():
                _apply_native_window_icon(win)
            try:
                win.events.shown += _on_win_ready
                win.events.loaded += _on_win_ready
            except Exception:
                pass
            start_kwargs = {'gui': 'edgechromium' if os.name == 'nt' else None}
            if ico is not None and os.name != 'nt':
                start_kwargs['icon'] = str(ico)
            webview.start(**start_kwargs)
            return
        except Exception as exc:
            print(f'pywebview 未啟用 ({exc})，改用瀏覽器視窗模式啟動…')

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
