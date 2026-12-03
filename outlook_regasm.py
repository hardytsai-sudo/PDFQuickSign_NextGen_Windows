# -*- coding: utf-8 -*-
"""Build safe per-user COM registration from the .NET Framework RegAsm output.

RegAsm /regfile does not modify the registry.  We copy only the add-in's class
and ProgID entries into HKCU, rejecting every unrelated key.  In particular,
we never write to HKLM or Office's Trust Center.
"""
from __future__ import annotations

import codecs
import re
from pathlib import Path


def decode_regfile(source):
    raw = source.read_bytes() if isinstance(source, Path) else source
    if raw.startswith(codecs.BOM_UTF16_LE) or raw.startswith(codecs.BOM_UTF16_BE):
        return raw.decode('utf-16')
    if raw.startswith(codecs.BOM_UTF8):
        return raw.decode('utf-8-sig')
    # RegAsm can emit Windows Registry Editor 5.00 in UTF-16 without BOM.
    if b'\x00' in raw[:60]:
        return raw.decode('utf-16-le')
    try:
        return raw.decode('utf-8')
    except UnicodeDecodeError:
        return raw.decode('cp1252')


def per_user_registry_file(regasm_regfile, destination, clsid, progid):
    """Rewrite only the expected RegAsm class and ProgID entries to HKCU.

    The parsed input is generated locally by RegAsm, never sourced from mail.
    Every section is whitelisted; unexpected COM classes are excluded.
    """
    source = decode_regfile(Path(regasm_regfile))
    expected_guid = clsid.upper()
    valid_roots = (f'CLSID\\{expected_guid}', progid.upper())
    sections = []
    selected = False
    found = set()
    for line in source.splitlines():
        match = re.fullmatch(r'\s*\[\s*HKEY_CLASSES_ROOT\\([^\]]+)\s*\]\s*', line, flags=re.I)
        if match:
            relative = match.group(1).strip()
            # Some 32-bit tools write Wow6432Node explicitly. The /reg:32
            # importer selects that view; retaining the node would double it.
            if relative.upper().startswith('WOW6432NODE\\'):
                relative = relative[len('Wow6432Node\\'):]
            uppercase = relative.upper()
            selected = any(uppercase == root or uppercase.startswith(root+'\\')
                           for root in valid_roots)
            if selected:
                found.add('clsid' if uppercase.startswith('CLSID\\') else 'progid')
                sections.append([f'[HKEY_CURRENT_USER\\Software\\Classes\\{relative}]'])
        elif re.match(r'^\s*\[', line):
            selected = False
        elif selected:
            # Keep RegAsm-generated values unchanged (including versioned
            # CodeBase and Assembly identity) instead of reimplementing them.
            sections[-1].append(line)
    if found != {'clsid', 'progid'}:
        raise RuntimeError('RegAsm 未產生 PDFQuickSign 的完整 CLSID／ProgID 登錄資料')
    result = '\n\n'.join('\n'.join(section) for section in sections)
    if ('InprocServer32' not in result or
            not re.search(r'(?im)^\"CodeBase\"\s*=', result) or
            'file:' not in result):
        raise RuntimeError('RegAsm 登錄內容缺少 InprocServer32／CodeBase，拒絕不完整的 COM 註冊')
    destination = Path(destination)
    destination.write_bytes(codecs.BOM_UTF16_LE + (
        'Windows Registry Editor Version 5.00\r\n\r\n' + result + '\r\n').encode('utf-16-le'))
    return len(sections)
