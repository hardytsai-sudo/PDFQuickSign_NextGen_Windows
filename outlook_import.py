"""Import PDF attachments from only the selected/open classic Outlook mail.

Never searches the mailbox and never modifies or deletes attachments in Outlook.
Requires Windows desktop Classic Outlook and pywin32, not New Outlook.
"""
from pathlib import Path
import ntpath
import re

SUPPORTED_DOCUMENT_EXTENSIONS = frozenset({'.pdf', '.docx', '.xlsx', '.pptx'})


def _safe_name(original):
    name = ntpath.basename(str(original)).strip()
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', name).strip(' .')
    return name or '附件'


def get_selected_mail(outlook=None):
    """Return one selected or opened Classic Outlook mail for reply correlation."""
    if outlook is None:
        try:
            import win32com.client
            outlook = win32com.client.GetActiveObject('Outlook.Application')
        except Exception as exc:
            raise RuntimeError('找不到正在執行的傳統 Outlook') from exc
    try:
        inspector = outlook.ActiveInspector()
        if inspector is not None and inspector.CurrentItem is not None:
            if int(inspector.CurrentItem.Class) == 43:
                return inspector.CurrentItem
    except Exception:
        pass
    try:
        explorer = outlook.ActiveExplorer()
        if explorer is not None and explorer.Selection.Count == 1:
            selected = explorer.Selection.Item(1)
            if int(selected.Class) == 43:
                return selected
    except Exception:
        pass
    raise RuntimeError('請先在 Outlook 選取一封含 PDF 或 Office 附件的郵件')


def save_selected_mail_documents(folder, outlook=None):
    folder = Path(folder)
    folder.mkdir(parents=True, exist_ok=True)
    if outlook is None:
        try:
            import win32com.client
        except ImportError as exc:
            raise RuntimeError('尚未安裝 pywin32，無法讀取傳統 Outlook 郵件') from exc
        try:
            outlook = win32com.client.GetActiveObject('Outlook.Application')
        except Exception as exc:
            raise RuntimeError('找不到執行中的傳統 Outlook；新版 Outlook 不支援此方式') from exc

    selected = []
    try:
        explorer = outlook.ActiveExplorer()
        if explorer is not None:
            selection = explorer.Selection
            selected = [selection.Item(i) for i in range(1, selection.Count + 1)]
    except Exception:
        selected = []
    if not selected:
        try:
            inspector = outlook.ActiveInspector()
            if inspector is not None and inspector.CurrentItem is not None:
                selected = [inspector.CurrentItem]
        except Exception:
            selected = []
    if not selected:
        raise RuntimeError('請先在 Outlook 選取一封含 PDF 或 Office 附件的郵件')

    results = []
    errors = []
    for mail in selected:
        try:
            attachments = mail.Attachments
            count = attachments.Count
        except Exception:
            continue
        for index in range(1, count + 1):
            try:
                attachment = attachments.Item(index)
                filename = _safe_name(attachment.FileName)
                ext = Path(filename).suffix.lower()
                if ext not in SUPPORTED_DOCUMENT_EXTENSIONS:
                    continue
                stem = Path(filename).stem
                dest = folder / filename
                suffix = 2
                while dest.exists():
                    dest = folder / f'{stem}_{suffix}{ext}'
                    suffix += 1
                attachment.SaveAsFile(str(dest))
                if dest.stat().st_size == 0:
                    dest.unlink(missing_ok=True)
                    raise ValueError('收到空白附件')
                results.append(str(dest))
            except Exception as exc:
                errors.append(f'附件 {index}：{exc}')
    if errors and not results:
        raise RuntimeError('；'.join(errors[:3]))
    return results


def save_selected_mail_pdfs(folder, outlook=None):
    """Backward-compatible entry point; accepts PDF and modern Office files."""
    return save_selected_mail_documents(folder, outlook=outlook)
