# -*- coding: utf-8 -*-
"""Classic Outlook email -> PDFQuickSign -> Outlook draft bridge.
No sending, deleting messages, or modifying the received email.
"""
import os
from pathlib import Path

from outlook_import import _safe_name

SUPPORTED_DOCUMENT_EXTENSIONS = frozenset({'.pdf', '.docx', '.xlsx', '.pptx'})


def read_outlook_job(job_file):
    """Read one-time VBA handoff; remove the plain-text ID file immediately."""
    path = Path(job_file)
    try:
        if path.stat().st_size > 40000:
            raise ValueError('Outlook 工作資訊過大')
        content = path.read_text(encoding='utf-8-sig').splitlines()
    finally:
        path.unlink(missing_ok=True)
    if len(content) != 2 or not all(content):
        raise ValueError('Outlook 郵件識別資訊不完整')
    if any(len(value) > 16000 or any(ord(c) < 33 or ord(c) > 126 for c in value)
           for value in content):
        raise ValueError('Outlook 郵件識別資訊格式不正確')
    return tuple(content)


def get_classic_outlook(outlook=None):
    if outlook is not None:
        return outlook
    if os.name != 'nt':
        raise RuntimeError('此功能只支援 Windows 傳統版 Outlook')
    try:
        import win32com.client
        return win32com.client.GetActiveObject('Outlook.Application')
    except Exception as exc:
        raise RuntimeError('無法連接執行中的傳統版 Outlook，請確認已開啟 Outlook') from exc


def get_mail(entry_id, store_id, outlook=None):
    app = get_classic_outlook(outlook)
    try:
        mail = app.GetNamespace('MAPI').GetItemFromID(entry_id, store_id)
        if int(mail.Class) != 43:  # olMail
            raise ValueError('選取的項目不是郵件')
        return mail
    except Exception as exc:
        raise RuntimeError('無法取得當初選取的 Outlook 郵件（可能已移動或刪除）') from exc


def save_mail_documents(mail, folder):
    """Export supported PDF/OOXML attachments of the explicitly selected mail."""
    dest_dir = Path(folder)
    dest_dir.mkdir(parents=True, exist_ok=True)
    paths = []
    for index in range(1, mail.Attachments.Count + 1):
        item = mail.Attachments.Item(index)
        name = _safe_name(item.FileName)
        extension = Path(name).suffix.casefold()
        if extension not in SUPPORTED_DOCUMENT_EXTENSIONS:
            continue
        name_stem = Path(name).stem
        path = dest_dir / name
        counter = 2
        while path.exists():
            path = dest_dir / f'{name_stem}_{counter}{extension}'
            counter += 1
        item.SaveAsFile(str(path))
        if not path.is_file() or path.stat().st_size == 0:
            path.unlink(missing_ok=True)
            raise RuntimeError(f'{name}：附件內容為空')
        paths.append(str(path))
    return paths


def save_mail_pdfs(mail, folder):
    """Backward-compatible name; now imports supported PDF and Office files."""
    return save_mail_documents(mail, folder)


def create_reply_draft(entry_id, store_id, signed_paths, reply_all=False, outlook=None):
    """Prepare a reply with signed PDF/Office attachments; NEVER Send()."""
    if not signed_paths:
        raise ValueError('沒有任何已完成簽署的文件，無法建立回覆草稿')
    paths = []
    for original in signed_paths:
        path = Path(original).resolve()
        if (path.suffix.lower() not in SUPPORTED_DOCUMENT_EXTENSIONS or
                not path.is_file() or path.stat().st_size == 0):
            raise ValueError(f'已簽署文件不存在或不是支援的檔案：{path}')
        paths.append(path)
    mail = get_mail(entry_id, store_id, outlook=outlook)
    draft = mail.ReplyAll() if reply_all else mail.Reply()
    for path in paths:
        draft.Attachments.Add(str(path))
    draft.Display()  # user must press Send in Outlook
    return draft
