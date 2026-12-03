"""Optional Windows desktop-Office native (OOXML) signing bridge.

No Office processes, pywin32 or PowerShell processes start during PDFQuickSign
startup. A selected user must confirm and choose a certificate in Office.
An Office signature is NEVER simulated by a pasted picture or custom metadata.
"""
from __future__ import annotations

import base64
import datetime as dt
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
import uuid
import zipfile
import xml.etree.ElementTree as ET

SUPPORTED = frozenset({'.docx', '.xlsx', '.pptx'})
DOCUMENT_SIGNING_EKU = '1.3.6.1.4.1.311.10.3.12'
XMLDSIG_NS = 'http://www.w3.org/2000/09/xmldsig#'
MAX_OFFICE_FILE = 200 * 1024 * 1024
MAX_SIGNATURE_XML = 2 * 1024 * 1024


class OfficeSignError(RuntimeError):
    pass


# Stored as source inside the Python module, so frozen PyInstaller installations
# do not require --add-data or a second Windows executable.
_PS = r'''param(
  [ValidateSet('Check','Sign','Verify')][string]$Action,
  [string]$InputPath,
  [Parameter(Mandatory=$true)][string]$ResultPath
)
$ErrorActionPreference='Stop'
$docEku='1.3.6.1.4.1.311.10.3.12'
function Result($obj) {
  $json=ConvertTo-Json -InputObject $obj -Depth 6 -Compress
  [System.IO.File]::WriteAllText($ResultPath,$json,(New-Object System.Text.UTF8Encoding($false)))
}
function AvailableCerts {
  $now=Get-Date
  $found=@()
  foreach($cert in @(Get-ChildItem Cert:\CurrentUser\My -ErrorAction Stop)) {
    if(-not $cert.HasPrivateKey -or $cert.NotBefore -gt $now -or $cert.NotAfter -le $now) {continue}
    $ekuPresent=$false; $documentAllowed=$false; $digitalAllowed=$false; $kuPresent=$false
    foreach($ext in @($cert.Extensions)) {
      if($ext.Oid.Value -eq '2.5.29.37') {
        $ekuPresent=$true
        try {
          $eku=[System.Security.Cryptography.X509Certificates.X509EnhancedKeyUsageExtension]::new($ext,$ext.Critical)
          foreach($v in @($eku.EnhancedKeyUsages)) {if($v.Value -eq $docEku) {$documentAllowed=$true}}
        } catch {continue}
      } elseif($ext.Oid.Value -eq '2.5.29.15') {
        $kuPresent=$true
        try {
          $ku=[System.Security.Cryptography.X509Certificates.X509KeyUsageExtension]::new($ext,$ext.Critical)
          $digitalAllowed=(($ku.KeyUsages -band [System.Security.Cryptography.X509Certificates.X509KeyUsageFlags]::DigitalSignature) -ne 0)
        } catch {continue}
      }
    }
    # Fail closed for certificates with no explicit document-signing EKU/KU.
    if($ekuPresent -and $documentAllowed -and $kuPresent -and $digitalAllowed) {
      $found+=@{subject=$cert.Subject;thumbprint=$cert.Thumbprint.ToUpperInvariant();expires=$cert.NotAfter.ToString('s')}
    }
  }
  return $found
}
function OfficeDocument($path,$readOnly) {
  $extension=[System.IO.Path]::GetExtension($path).ToLowerInvariant()
  if($extension -eq '.docx') {
    $app=New-Object -ComObject Word.Application
    $app.Visible=$true
    $app.AutomationSecurity=3
    try {$doc=$app.Documents.Open($path,$false,$readOnly,$false)} catch {try {$app.Quit()} catch {}; throw}
  } elseif($extension -eq '.xlsx') {
    $app=New-Object -ComObject Excel.Application
    $app.Visible=$true
    $app.AutomationSecurity=3
    $app.AskToUpdateLinks=$false
    try {$doc=$app.Workbooks.Open($path,0,$readOnly)} catch {try {$app.Quit()} catch {}; throw}
  } elseif($extension -eq '.pptx') {
    $app=New-Object -ComObject PowerPoint.Application
    $app.Visible=-1
    $app.AutomationSecurity=3
    try {$doc=$app.Presentations.Open($path,0,0,-1)} catch {try {$app.Quit()} catch {}; throw}
  } else {throw 'Unsupported Office extension'}
  return @{app=$app;doc=$doc}
}
function SignaturesInfo($doc) {
  $count=[int]$doc.Signatures.Count
  $details=@()
  for($i=1;$i -le $count;$i++) {
    $sig=$doc.Signatures.Item($i)
    $valid=[bool]$sig.IsValid
    $expired=[bool]$sig.IsCertificateExpired
    $revoked=[bool]$sig.IsCertificateRevoked
    $details+=@{signer=[string]$sig.Signer;valid=$valid;expired=$expired;revoked=$revoked}
  }
  return @{count=$count;details=@($details)}
}
$session=$null
try {
  if($Action -eq 'Check') {
    $certs=@(AvailableCerts)
    Result @{ok=$true;certificates=$certs;count=$certs.Count}
    exit 0
  }
  if(-not [System.IO.File]::Exists($InputPath)) {throw 'Office file not found'}
  $session=OfficeDocument $InputPath ($Action -eq 'Verify')
  $doc=$session.doc
  if($Action -eq 'Sign') {
    $candidates=@(AvailableCerts)
    if($candidates.Count -eq 0) {throw 'No eligible document-signing personal certificate'}
    $previous=[int]$doc.Signatures.Count
    # Microsoft Office opens its own certificate-selection dialog here.
    # A cancelled or failed dialog must never be treated as a signed file.
    $sig=$doc.Signatures.Add()
    if($null -eq $sig) {throw 'Office signing dialog did not return a signature'}
    if(-not [bool]$sig.IsValid -or [bool]$sig.IsCertificateExpired -or [bool]$sig.IsCertificateRevoked) {
      $sig.Delete()
      throw 'Office rejected the selected certificate/signature'
    }
    $doc.Signatures.Commit()
    if([int]$doc.Signatures.Count -le $previous) {throw 'Office signature count did not increase'}
  }
  $info=SignaturesInfo $doc
  if($info.count -eq 0) {throw 'No native Office digital signature found'}
  foreach($s in $info.details) {
    if(-not $s.valid -or $s.expired -or $s.revoked) {throw 'Office document has an invalid or untrusted signature'}
  }
  Result @{ok=$true;count=$info.count;details=$info.details}
  exit 0
} catch {
  Result @{ok=$false;error=[string]$_.Exception.Message}
  exit 1
} finally {
  if($null -ne $session) {
    try { if([System.IO.Path]::GetExtension($InputPath).ToLowerInvariant() -eq '.pptx') {$session.doc.Close()} else {$session.doc.Close($false)} } catch {}
    try { $session.app.Quit() } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($session.doc) } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($session.app) } catch {}
  }
}
'''


def _local_tag(tag: str) -> str:
    return tag.split('}', 1)[-1]


def inspect_office_package(path: str | Path) -> list[dict]:
    """Read *unverified* native Office XMLDSIG metadata from DOCX/XLSX/PPTX.

    This parser cannot establish signature validity. Treat data as untrusted
    for display, and call Microsoft Office for cryptographic verification.
    """
    path = Path(path)
    if path.suffix.lower() not in SUPPORTED:
        raise ValueError('不是支援的 Office 原生文件格式')
    if path.stat().st_size > MAX_OFFICE_FILE:
        raise ValueError('Office 文件超過安全掃描上限')
    entries = []
    with zipfile.ZipFile(path, 'r') as archive:
        names = archive.namelist()
        if '[Content_Types].xml' not in names:
            raise ValueError('不是有效的 Office Open XML 套件')
        sigs = sorted(n for n in names if
                      re.fullmatch(r'_xmlsignatures/(?:sig[^/]*|signature[^/]*)\.xml', n, re.I))
        if len(sigs) > 100:
            raise ValueError('簽章數量超出掃描上限')
        for name in sigs:
            info = archive.getinfo(name)
            if info.file_size > MAX_SIGNATURE_XML:
                raise ValueError('簽章 XML 超過掃描上限')
            root = ET.fromstring(archive.read(name))
            if root.tag != '{'+XMLDSIG_NS+'}Signature':
                continue
            signature_value = root.find('{'+XMLDSIG_NS+'}SignatureValue')
            signed_info = root.find('{'+XMLDSIG_NS+'}SignedInfo')
            if signature_value is None or signed_info is None or not (signature_value.text or '').strip():
                continue
            result = {'name': '', 'date': '—', 'field': name, 'thumbprint': ''}
            for node in root.findall('.//{'+XMLDSIG_NS+'}X509Certificate')[:4]:
                try:
                    from cryptography import x509
                    from cryptography.hazmat.primitives import hashes
                    from cryptography.x509.oid import NameOID
                    cert = x509.load_der_x509_certificate(base64.b64decode(''.join((node.text or '').split()), validate=True))
                    names = cert.subject.get_attributes_for_oid(NameOID.COMMON_NAME)
                    result['name'] = names[0].value if names else cert.subject.rfc4514_string()
                    result['thumbprint'] = cert.fingerprint(hashes.SHA1()).hex().upper()
                    break
                except (ImportError, ValueError, TypeError):
                    pass
            for node in root.iter():
                if _local_tag(node.tag) in ('SignatureTime', 'SigningTime'):
                    for sub in node.iter():
                        if _local_tag(sub.tag) in ('Value', 'DateTime', 'SigningTime') and sub.text and sub.text.strip():
                            result['date'] = sub.text.strip()[:48]
                            break
                    if result['date'] != '—':
                        break
            entries.append(result)
    return entries


def _invoke_office(action: str, path: str | None = None, *, timeout: int = 900) -> dict:
    if os.name != 'nt':
        raise OfficeSignError('Office 原生憑證簽署需要 Windows 桌面環境')
    with tempfile.TemporaryDirectory(prefix='PDFQuickSign_Office_') as tmp:
        script = Path(tmp)/'office_signing.ps1'
        result = Path(tmp)/'result.json'
        # Windows PowerShell 5.1 reads non-ASCII script as UTF-8 with BOM.
        script.write_text(_PS, encoding='utf-8-sig')
        cmd = ['powershell.exe', '-NoProfile', '-STA', '-ExecutionPolicy', 'Bypass',
               '-File', str(script), '-Action', action, '-ResultPath', str(result)]
        if path is not None:
            cmd.extend(['-InputPath', str(path)])
        try:
            proc = subprocess.run(cmd, capture_output=True, timeout=timeout, check=False)
        except subprocess.TimeoutExpired as exc:
            raise OfficeSignError('Office 簽署逾時；尚未產出正式簽署檔') from exc
        except OSError as exc:
            raise OfficeSignError('無法啟動 Windows PowerShell：'+str(exc)) from exc
        if not result.exists():
            raise OfficeSignError('Office 簽章元件沒有回報結果；請確認桌面 Office 已安裝')
        try:
            response = json.loads(result.read_text(encoding='utf-8-sig'))
        except (ValueError, OSError) as exc:
            raise OfficeSignError('Office 簽章結果格式無法解析') from exc
        if proc.returncode != 0 or not response.get('ok'):
            raise OfficeSignError(str(response.get('error') or 'Office 未完成憑證簽署')[:300])
        return response


def eligible_office_certificates() -> list[dict]:
    """Require a private key, DigitalSignature KU and document-signing EKU."""
    response = _invoke_office('Check', timeout=25)
    return response.get('certificates') or []


def verify_office_with_app(path: str | Path) -> dict:
    """Microsoft Office itself verifies all native signatures, incl. existing."""
    return _invoke_office('Verify', str(Path(path).resolve()), timeout=90)


def sign_office_file(source: str | Path, target_directory: str | Path) -> dict:
    """Sign an *unmodified copy* and atomically publish only after verification.

    Office's interactive certificate chooser is mandatory. A newly produced
    signature must match an eligible local Document Signing personal cert.
    """
    src = Path(source).resolve(strict=True)
    if src.suffix.lower() not in SUPPORTED:
        raise OfficeSignError('Office 原生簽署僅支援 DOCX、XLSX、PPTX；舊 DOC/XLS/PPT 請先轉換')
    if not src.is_file() or src.stat().st_size > MAX_OFFICE_FILE:
        raise OfficeSignError('來源不存在或超過 200 MB 上限')
    dest_dir = Path(target_directory).expanduser().resolve()
    dest_dir.mkdir(parents=True, exist_ok=True)
    candidates = eligible_office_certificates()
    eligible = {re.sub(r'[^A-Fa-f0-9]', '', str(c.get('thumbprint', ''))).upper() for c in candidates}
    if not eligible:
        raise OfficeSignError('沒有可用的 Document Signing 個人憑證（需 Digital Signature 金鑰用途及文件簽署 EKU）')
    previous = inspect_office_package(src)
    # Protect existing signatures; never use an uncertified ZIP rewrite on input.
    with tempfile.TemporaryDirectory(prefix='PDFQuickSign_OfficeSign_') as tmp:
        stage = Path(tmp)/src.name
        shutil.copy2(src, stage)
        _invoke_office('Sign', str(stage), timeout=900)
        report = verify_office_with_app(stage)
        after = inspect_office_package(stage)
        if len(after) <= len(previous) or int(report.get('count', 0)) < len(after):
            raise OfficeSignError('Office 簽署後未偵測到新增的有效原生簽章，拒絕輸出')
        existing_fields = {x.get('field') for x in previous}
        new = [x for x in after if x.get('field') not in existing_fields]
        if not new or not all(x.get('thumbprint') and x['thumbprint'].upper() in eligible for x in new):
            raise OfficeSignError('無法確認所選憑證是本機具有文件簽署用途的個人憑證，拒絕輸出')
        stamp = dt.datetime.now().strftime('%Y%m%d_%H%M%S')
        base = f'{src.stem}_Office數位簽章_{stamp}'
        final = dest_dir / (base + src.suffix)
        for i in range(2, 1000):
            if not final.exists():
                break
            final = dest_dir / f'{base}_{i}{src.suffix}'
        else:
            raise OfficeSignError('無法分配不重複的輸出檔名')
        # Atomic publication: only a verified, completely signed file appears.
        publish_tmp = dest_dir / ('.pdfqs_' + uuid.uuid4().hex + src.suffix)
        try:
            shutil.copyfile(stage, publish_tmp)
            if final.exists():
                raise OfficeSignError('輸出檔名已存在，不覆蓋既有文件')
            os.rename(publish_tmp, final)
        finally:
            if publish_tmp.exists():
                publish_tmp.unlink()
        return {'path': str(final), 'count': len(after), 'signatures': after,
                'certificate': new[-1].get('name') or 'Office 選取之文件簽署憑證',
                'verification': 'Microsoft Office 原生簽章完整性檢查通過；憑證信任鏈需在公司環境確認'}
