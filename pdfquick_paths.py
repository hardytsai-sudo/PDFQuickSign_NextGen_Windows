"""User-scoped configurable paths, including redirected Windows Documents.

No global drive, administrator username or deployment path is baked into
output folders. A caller can also use %USERPROFILE%, ~ or {Documents} in
settings.json's output_dir.
"""
from __future__ import annotations
import os
from pathlib import Path


def user_documents() -> Path:
    if os.name == 'nt':
        # Explorer/OneDrive folder redirection is stored per *current user*.
        try:
            import winreg
            key=r'Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders'
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER,key) as k:
                raw=winreg.QueryValueEx(k,'Personal')[0]
            if isinstance(raw,str) and raw.strip():
                result=Path(os.path.expandvars(raw)).expanduser()
                if result.is_absolute():return result
        except (ImportError,OSError,ValueError):
            pass
    return Path.home()/'Documents'


def default_output_folder() -> Path:
    return user_documents()/'已簽名PDF'


def expand_user_path(value: str) -> Path:
    text=str(value or '').strip()
    if not text:return default_output_folder()
    text=text.replace('{Documents}',str(user_documents()))
    text=os.path.expandvars(os.path.expanduser(text))
    path=Path(text)
    # Reject relative output dirs: a cwd-relative folder changes under Outlook
    # or PyInstaller and can silently put sensitive signed PDFs elsewhere.
    if not path.is_absolute():
        raise ValueError('輸出資料夾必須是絕對路徑；可使用 {Documents} 或 %USERPROFILE%')
    return path
