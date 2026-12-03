"""Read-only metadata parser for PDF signatures. No Tk/GUI imports in signer."""
from __future__ import annotations
from pathlib import Path
from typing import Any


def _pdf_date(value: Any) -> str:
    if value is None:
        return '—'
    t = str(value).strip().strip('()')
    if t.startswith('D:'):
        t = t[2:]
    if len(t) >= 8 and t[:8].isdigit():
        y, mo, day = t[:4], t[4:6], t[6:8]
        h = t[8:10] if len(t) >= 10 else '00'
        minute = t[10:12] if len(t) >= 12 else '00'
        tz = t[14:] if len(t) >= 14 else ''
        tz = tz.replace("'", '')
        return f'{y}-{mo}-{day} {h}:{minute}' + (f' {tz}' if tz else '')
    return t[:48] or '—'


def _cert_name(cert: Any) -> str:
    if cert is None:
        return ''
    try:
        data = cert.subject.native
        return str(data.get('common_name') or data.get('organization_name') or data.get('email_address') or '').strip()
    except (AttributeError, ValueError, TypeError):
        return ''


def inspect_signature_metadata(path: Path) -> list[dict]:
    from pyhanko.pdf_utils.reader import PdfFileReader
    with path.open('rb') as stream:
        reader = PdfFileReader(stream, strict=False)
        found = []
        for sig in reader.embedded_signatures:
            cert = getattr(sig, 'signer_cert', None)
            name = _cert_name(cert)
            obj = sig.sig_object
            pdfname = str(obj.get('/Name', '')).strip()
            date = obj.get('/M')
            found.append({'name': name or pdfname, 'date': _pdf_date(date),
                          'field': str(sig.field_name) if hasattr(sig, 'field_name') else '數位簽章'})
        return found
