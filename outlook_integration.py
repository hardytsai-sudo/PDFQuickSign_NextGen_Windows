# -*- coding: utf-8 -*-
"""Per-user Classic Outlook COM add-in installer; no VBA project manipulation.

Uses the Windows .NET Framework C# compiler already present on most Windows PCs.
The add-in DLL lives outside PyInstaller's onefile temporary directory.
"""
from __future__ import annotations
import logging
import datetime
import os
import sys
from pathlib import Path
import platform
import subprocess
import re

PROGID = 'PDFQuickSign.OutlookAddin.Connect'
CLSID = '{9BF4B814-5C3D-4A65-8FB9-7C14EA986FE2}'
ADDIN_KEY = rf'Software\Microsoft\Office\Outlook\Addins\{PROGID}'
COM_ROOT = rf'Software\Classes\CLSID\{CLSID}'
PROG_ROOT = rf'Software\Classes\{PROGID}'
DLL_NAME = 'PDFQuickSign.OutlookAddin.dll'
DIAGNOSTIC_NAME = 'activation_diagnostic.txt'
# The signed assembly identity comes from the compiled DLL, never a constant.
_STRONG_IDENTITY = re.compile(r'^PDFQuickSign\.OutlookAddin, Version=\d+\.\d+\.\d+\.\d+, Culture=neutral, PublicKeyToken=[0-9a-fA-F]{16}$', re.I)
STORAGE = Path(os.getenv('LOCALAPPDATA') or Path.home()) / 'PDFQuickSign' / 'OutlookAddin'


def _resource_root():
    """Locate bundled add-in sources under source, cx_Freeze or PyInstaller."""
    candidates = []
    if getattr(sys, 'frozen', False):
        # cx_Freeze keeps include_files beside the executable. _MEIPASS, when
        # present for another freezer, can instead point at a library folder.
        candidates.append(Path(sys.executable).resolve().parent)
    meipass = getattr(sys, '_MEIPASS', None)
    if meipass:
        candidates.append(Path(meipass).resolve())
    candidates.append(Path(__file__).resolve().parent)
    for base in candidates:
        if (base / 'outlook_addin' / 'Connect.cs').is_file():
            return base
    return candidates[0]


def source_path():
    return _resource_root() / 'outlook_addin' / 'Connect.cs'


def probe_source_path():
    return source_path().with_name('Probe.cs')


def strong_name_key_path():
    return source_path().with_name('PDFQuickSign.snk')


def diagnostic_path():
    return STORAGE / DIAGNOSTIC_NAME


def outlook_available():
    if os.name != 'nt':
        return False
    import winreg
    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r'Outlook.Application'):
            return True
    except OSError:
        return False


def _live_outlook_loaded():
    """Only attach to an already running Outlook; never start it or send mail."""
    try:
        import win32com.client
        application = win32com.client.GetActiveObject('Outlook.Application')
        addin = application.COMAddIns.Item(PROGID)
        return bool(addin.Connect)
    except Exception:
        return None


def status():
    if os.name != 'nt':
        return '只能在 Windows 傳統版 Outlook 使用'
    import winreg
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, ADDIN_KEY) as k:
            value = int(winreg.QueryValueEx(k, 'LoadBehavior')[0])
    except (OSError, ValueError, TypeError):
        return '尚未安裝'
    if not (STORAGE / DLL_NAME).is_file():
        return '已註冊，但 COM DLL 遺失；請先關閉 Outlook，再按「啟用／修復整合」'
    if value != 3:
        return f'已註冊，但 Outlook 未設定啟用（LoadBehavior={value}）；請修復'
    connected = _live_outlook_loaded()
    if connected is True:
        return 'Outlook 已實際載入 PDFQuickSign 增益集'
    if connected is False:
        return '已註冊，但 Outlook 正在執行且未載入；請關閉 Outlook 後修復'
    return 'COM 已註冊（尚未驗證 Outlook 實際載入）；關閉 Outlook 後可執行修復'


def _log_diagnostic(lines):
    STORAGE.mkdir(parents=True, exist_ok=True)
    with diagnostic_path().open('a', encoding='utf-8') as f:
        f.write('\n' + datetime.datetime.now().isoformat(timespec='seconds') + '\n')
        for line in lines:
            f.write(str(line).rstrip() + '\n')


def read_diagnostic(max_chars=5000):
    paths = [diagnostic_path(), STORAGE / 'addin_load.log']
    parts = []
    for path in paths:
        if path.is_file():
            try:
                parts.append(f'[{path.name}]\n' + path.read_text(encoding='utf-8-sig', errors='replace')[-max_chars:])
            except OSError:
                pass
    return '\n\n'.join(parts) or '尚無載入診斷記錄。若 Outlook 沒有呼叫 OnConnection，請先關閉 Outlook 後重新啟用整合。'


def _outlook_is_running():
    if os.name != 'nt':
        return False
    try:
        result = subprocess.run(['tasklist', '/FI', 'IMAGENAME eq OUTLOOK.EXE',
                                 '/FO', 'CSV', '/NH'], capture_output=True,
                                text=True, errors='replace', timeout=8,
                                creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        return result.returncode == 0 and 'OUTLOOK.EXE' in result.stdout.upper()
    except (OSError, subprocess.TimeoutExpired):
        return False


def _is_admin():
    try:
        import ctypes
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except (AttributeError, OSError):
        return False


def _compiled_assembly_identity(csc, probe_source, assembly_path, architecture):
    """Read the actual post-compilation AssemblyName, rejecting unsigned DLLs.

    A tiny .NET Framework probe can read the real public key token without
    requiring PowerShell policy changes, Outlook, admin rights, or GAC access.
    """
    executable = STORAGE / ('PDFQuickSign.IdentityProbe.' + architecture + '.exe')
    executable.unlink(missing_ok=True)  # Do not accept a stale prior probe.
    cmd = [str(csc), '/nologo', '/target:exe', '/platform:' + architecture,
           '/r:System.dll', '/out:' + str(executable), str(probe_source)]
    compiled = subprocess.run(cmd, capture_output=True, text=True,
                              errors='replace', timeout=120,
                              creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
    if compiled.returncode or not executable.is_file():
        raise RuntimeError('Outlook 組件身分驗證程式編譯失敗：' +
                           (compiled.stderr or compiled.stdout)[-1600:])
    ran = subprocess.run([str(executable), '/identity', str(assembly_path)],
                         capture_output=True, text=True, errors='replace',
                         timeout=30,
                         creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
    detail = (ran.stdout or '') + '\n' + (ran.stderr or '')
    _log_diagnostic([f'{architecture} signed assembly identity probe exit={ran.returncode}', detail[-2800:]])
    found = re.search(r'^ASSEMBLY_IDENTITY=(.+)$', ran.stdout or '', re.M)
    identity = found.group(1).strip() if found else ''
    if ran.returncode or not _STRONG_IDENTITY.fullmatch(identity):
        raise RuntimeError('Outlook COM DLL 沒有有效的 strong-name 身分（PublicKeyToken 不可為 null）：' +
                           detail[-1600:])
    _log_diagnostic([f'{architecture} verified signed identity={identity}'])
    return identity


def _verify_com_activation(csc, source, architectures, assembly_path):
    """Separate DLL binding and COM activation; never mask one with another.

    Running /managed and /com in separate processes is essential: loading the
    DLL manually before COM would make a broken registry appear to work.
    """
    errors = []
    name_warnings = []  # Name-based probing is diagnostic; COM is authoritative.
    details = []
    for arch in architectures:
        executable = STORAGE / ('PDFQuickSign.ComProbe.' + arch + '.exe')
        executable.unlink(missing_ok=True)
        compile_cmd = [str(csc), '/nologo', '/target:exe', '/platform:' + arch,
                       '/r:System.dll', '/out:' + str(executable), str(source)]
        try:
            compiled = subprocess.run(compile_cmd, capture_output=True, text=True,
                                      errors='replace', timeout=120,
                                      creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
            if compiled.returncode or not executable.is_file():
                errors.append(arch + ' probe compile failed: ' +
                              (compiled.stderr or compiled.stdout)[-1600:])
                continue
            # Independent processes: loading the DLL by file first can conceal
            # an otherwise broken name-based binding path in the COM process.
            for label, arguments in (('MANAGED', ['/managed', str(assembly_path)]),
                                     ('NAME', ['/name', str(assembly_path)]),
                                     ('COM', ['/com'])):
                ran = subprocess.run([str(executable)] + arguments, capture_output=True,
                                     text=True, errors='replace', timeout=30,
                                     creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
                note = (arch + ' ' + label + ' probe exit=' + str(ran.returncode) + '\n' +
                        (ran.stdout or '')[-2500:] + (ran.stderr or '')[-4500:])
                details.append(note)
                if ran.returncode == 0 and label == 'COM' and 'COM_ACTIVATION_OK' not in (ran.stdout or ''):
                    errors.append(arch + ' COM probe exited without COM_ACTIVATION_OK')
                if ran.returncode:
                    if label == 'NAME':
                        # A COM codebase may legitimately resolve an assembly
                        # when ordinary Assembly.Load(name) does not.
                        name_warnings.append(note)
                    else:
                        errors.append(note)
                    if label == 'MANAGED':
                        break
        except (OSError, subprocess.TimeoutExpired) as exc:
            errors.append(arch + ' probe could not run: ' + str(exc))
    _log_diagnostic(details + [e for e in errors if e not in details])
    if errors:
        important = ('MISSING_ASSEMBLY=', 'MANAGED_LOAD_FAILED',
                     'BINDING_BY_NAME_FAILED', 'BINDING_LOADED_FROM=',
                     'FUSION_REQUEST=', 'COM_ACTIVATION_FAILED',
                     'EFFECTIVE_REG_CODEBASE=', 'EFFECTIVE_REG_ASSEMBLY=')
        seen = set()
        significant = []
        for error in name_warnings + errors:
            for line in error.splitlines():
                line = line.strip()
                if any(token in line for token in important) and line not in seen:
                    seen.add(line)
                    significant.append(line)
        summary = '\n'.join(significant[:12]) or errors[0][-1000:]
        raise RuntimeError('Outlook COM 啟動檢查未通過；已分別驗證直接 DLL、組件名稱與 COM 啟動。\n' +
                           summary + '\n完整診斷檔：' + str(diagnostic_path()))
    return details

def _framework_compiler():
    root = Path(os.environ.get('WINDIR', r'C:\Windows')) / 'Microsoft.NET'
    candidates = [root / 'Framework64' / 'v4.0.30319' / 'csc.exe',
                  root / 'Framework' / 'v4.0.30319' / 'csc.exe']
    # AnyCPU DLL is usable by 32/64-bit Outlook, but registry views need both.
    return next((p for p in candidates if p.is_file()), None)


def _outlook_architecture():
    """Read the actual installed Outlook bitness, never guess from Windows/Python."""
    if os.name != 'nt':
        return None
    import winreg
    views = [winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY] if platform.machine().endswith('64') else [0]
    # Prefer the active Click-to-Run installation over stale older-version
    # Outlook keys, which may have a different bitness.
    sources = [(r'SOFTWARE\Microsoft\Office\ClickToRun\Configuration', 'Platform')]
    for ver in ('16.0', '15.0', '14.0'):
        sources.append((rf'SOFTWARE\Microsoft\Office\{ver}\Outlook', 'Bitness'))
    for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        for path, value in sources:
            for view in views:
                try:
                    with winreg.OpenKey(root, path, 0, winreg.KEY_READ | view) as k:
                        bitness = str(winreg.QueryValueEx(k, value)[0]).lower()
                    if bitness in ('x86', 'x64'):
                        return bitness
                except (OSError, ValueError):
                    continue
    return None


def _regasm_tool(architecture):
    root = Path(os.environ.get('WINDIR', r'C:\Windows')) / 'Microsoft.NET'
    framework = 'Framework64' if architecture == 'x64' else 'Framework'
    executable = root / framework / 'v4.0.30319' / 'RegAsm.exe'
    return executable if executable.is_file() else None


def _install_regasm_registration(assembly_path, architectures, identity):
    r"""Register with RegAsm in the machine COM view.

    On this Windows installation, CLR COM activation does not honor managed
    server metadata imported under HKCU\Software\Classes: even a minimal
    signed class fails before its CodeBase is opened.  Native RegAsm machine
    registration is therefore required and is verified below with a real COM
    activation probe.
    """
    details = []
    for arch in architectures:
        regasm = _regasm_tool(arch)
        if regasm is None:
            raise RuntimeError(f'找不到 {arch} .NET Framework RegAsm.exe，請確認 .NET Framework 4.x')
        # Remove a prior version first so stale versioned subkeys and exported
        # interface entries cannot shadow the DLL being installed now.
        subprocess.run([str(regasm), '/nologo', '/unregister', str(assembly_path)],
                       capture_output=True, text=True, errors='replace', timeout=60,
                       creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        cmd = [str(regasm), '/nologo', '/codebase', str(assembly_path)]
        call = subprocess.run(cmd, capture_output=True, text=True, errors='replace',
                              timeout=60, creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        if call.returncode:
            message = (call.stderr or call.stdout)[-1600:]
            raise RuntimeError(f'{arch} 系統層 RegAsm 註冊失敗；請以系統管理員身分執行 PDFQuickSign：' + message)
        details.append(f'{arch} RegAsm machine registration complete; '
                       f'DLL exists={assembly_path.is_file()}; Assembly={identity}')
    _log_diagnostic(details)


def _validate_registration_view(architecture, assembly_path, identity):
    """Verify both HKCU registration and the effective merged HKCR COM view."""
    import winreg
    view = (winreg.KEY_WOW64_64KEY if architecture == 'x64'
            else winreg.KEY_WOW64_32KEY) if platform.machine().endswith('64') else 0
    if not _STRONG_IDENTITY.fullmatch(identity):
        raise RuntimeError('組件未正確 strong-name 簽署，不能檢查或接受 COM 登錄')
    expected_uri = assembly_path.resolve().as_uri()
    version = re.search(r'Version=([0-9.]+)', identity).group(1)
    machine_path = rf'Software\Classes\CLSID\{CLSID}\InprocServer32'
    effective_path = rf'CLSID\{CLSID}\InprocServer32'
    # CLR COM binding may consult the assembly-version-specific key. Checking
    # only the root keys allowed a stale/broken versioned CodeBase to pass.
    for hive, path, label in ((winreg.HKEY_LOCAL_MACHINE, machine_path, 'HKLM'),
                              (winreg.HKEY_CLASSES_ROOT, effective_path, 'HKCR')):
        for subkey in ('', '\\' + version):
            try:
                with winreg.OpenKey(hive, path + subkey, 0, winreg.KEY_READ | view) as key:
                    values = {name: str(winreg.QueryValueEx(key, name)[0])
                              for name in ('CodeBase', 'Assembly', 'Class', 'RuntimeVersion')}
            except OSError as exc:
                raise RuntimeError(f'{architecture} {label}{subkey} COM 登錄資料不完整：{exc}') from exc
            if values['CodeBase'].lower() != expected_uri.lower():
                raise RuntimeError(f'{architecture} {label}{subkey} CodeBase 指向錯誤 DLL：' + values['CodeBase'])
            if values['Assembly'].casefold() != identity.casefold():
                raise RuntimeError(f'{architecture} {label}{subkey} Assembly 身分錯誤：' + values['Assembly'])
            if values['Class'] != 'PDFQuickSign.OutlookAddin.Connect':
                raise RuntimeError(f'{architecture} {label}{subkey} Class 對應錯誤：' + values['Class'])
            if not values['RuntimeVersion'].lower().startswith('v4.'):
                raise RuntimeError(f'{architecture} {label}{subkey} .NET 執行階段錯誤：' + values['RuntimeVersion'])
            _log_diagnostic([f'{architecture} {label}{subkey or " (root)"} registry valid; '
                             f'CodeBase={values["CodeBase"]}'])


def _delete_tree(winreg, path, view):
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path, 0, winreg.KEY_READ | view) as k:
            children = []
            idx = 0
            while True:
                try:
                    children.append(winreg.EnumKey(k, idx))
                    idx += 1
                except OSError:
                    break
        for child in children:
            _delete_tree(winreg, path + '\\' + child, view)
        winreg.DeleteKeyEx(winreg.HKEY_CURRENT_USER, path, access=view)
    except FileNotFoundError:
        pass


def _views(winreg):
    # HKCU\Software\Classes can have separate 32/64 COM registration views.
    return [winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY] if platform.machine().endswith('64') else [0]


def enable():
    if os.name != 'nt':
        raise RuntimeError('只支援 Windows 傳統版 Outlook')
    if not outlook_available():
        raise RuntimeError('找不到傳統 Outlook；新版 Outlook 需使用 Office 網頁增益集，不能用此方式安裝')
    if _outlook_is_running():
        raise RuntimeError('請先完全關閉傳統 Outlook（包含背景 OUTLOOK.EXE），再執行「啟用／修復整合」。程式不會強制關閉 Outlook。')
    if not _is_admin():
        raise RuntimeError('此電腦的 .NET COM 必須使用系統層 RegAsm 註冊。請關閉程式，按右鍵選擇「以系統管理員身分執行」，再啟用 Outlook 整合。')
    src = source_path()
    if not src.is_file():
        raise RuntimeError('更新包缺少 Outlook 增益集程式碼 Connect.cs')
    probe_src = probe_source_path()
    if not probe_src.is_file():
        raise RuntimeError('更新包缺少 Outlook COM 實際啟動驗證程式 Probe.cs')
    key = strong_name_key_path()
    if not key.is_file() or key.stat().st_size < 256:
        raise RuntimeError('更新包缺少固定的 PDFQuickSign.snk strong-name 金鑰')
    csc = _framework_compiler()
    if csc is None:
        raise RuntimeError('找不到 .NET Framework C# 編譯器（csc.exe），無法安裝 Outlook 增益集')
    import winreg
    STORAGE.mkdir(parents=True, exist_ok=True)
    # A previous failed/partial install must not remain visible as enabled.
    _delete_tree(winreg, ADDIN_KEY, 0)
    output = STORAGE / DLL_NAME
    staging = STORAGE / '_staging'
    staging.mkdir(parents=True, exist_ok=True)
    temporary = staging / DLL_NAME  # Assembly identity must match registry name.
    # The same fixed SNK is bundled with the source; do not regenerate a key
    # each repair or the COM identity will change between installations.
    cmd = [str(csc), '/nologo', '/target:library', '/platform:anycpu',
           '/keyfile:' + str(key),
           '/r:System.Windows.Forms.dll', '/r:System.dll',
           '/out:' + str(temporary), str(src)]
    result = subprocess.run(cmd, capture_output=True, text=True, errors='replace',
                            timeout=120, creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
    if result.returncode or not temporary.is_file() or temporary.stat().st_size < 1000:
        temporary.unlink(missing_ok=True)
        raise RuntimeError('Outlook 增益集編譯失敗：' + (result.stderr or result.stdout)[-1600:])
    # No Outlook-using DLL can be replaced while loaded; require a restart.
    try:
        os.replace(temporary, output)
    except PermissionError:
        temporary.unlink(missing_ok=True)
        raise RuntimeError('Outlook 正在使用增益集，請先關閉 Outlook，再重新啟用')
    try:
        # Drop only PDFQuickSign's prior COM entries before regenerating
        # registration. Stale versioned InprocServer32 entries could otherwise
        # shadow the newly generated Assembly/CodeBase values.
        for view in _views(winreg):
            _delete_tree(winreg, PROG_ROOT, view)
            _delete_tree(winreg, COM_ROOT, view)
        detected = _outlook_architecture()
        # If bitness is unknown, verify both; never silently assume x64 from
        # a 64-bit Windows installation.
        architectures = (detected,) if detected else (
            ('x86', 'x64') if platform.machine().endswith('64') else ('x86',))
        _log_diagnostic([f'Outlook bitness={detected or "unknown"}; required={architectures}',
                         f'COM DLL: {output.resolve()}, exists={output.is_file()}'])
        # Read identity from the actual compiled signed DLL before RegAsm.
        # Never write Outlook Addins until signed metadata and COM pass.
        identity = _compiled_assembly_identity(csc, probe_src, output.resolve(), architectures[0])
        _install_regasm_registration(output.resolve(), architectures, identity)
        for arch in architectures:
            _validate_registration_view(arch, output.resolve(), identity)
        _verify_com_activation(csc, probe_src, architectures, output.resolve())
        with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, ADDIN_KEY, 0, winreg.KEY_WRITE) as k:
            winreg.SetValueEx(k, 'FriendlyName', 0, winreg.REG_SZ, 'PDFQuickSign 簽署 PDF')
            winreg.SetValueEx(k, 'Description', 0, winreg.REG_SZ, '從選取郵件開啟 PDFQuickSign；不自動寄信')
            winreg.SetValueEx(k, 'LoadBehavior', 0, winreg.REG_DWORD, 3)
        return 'Outlook 所需架構的 COM 啟動檢查通過。請重新啟動傳統 Outlook；確認實際載入後才會顯示「PDF 簽名」頁籤。'
    except Exception:
        # Do not leave a half-installed add-in visible in Outlook.
        try: disable()
        except Exception: logging.exception('COM registration rollback failed')
        raise


def disable():
    if os.name != 'nt':
        raise RuntimeError('只能在 Windows 移除整合')
    import winreg
    _delete_tree(winreg, ADDIN_KEY, 0)
    for view in _views(winreg):
        _delete_tree(winreg, PROG_ROOT, view)
        _delete_tree(winreg, COM_ROOT, view)
    assembly = STORAGE / DLL_NAME
    failures = []
    if assembly.is_file():
        architectures = ('x86', 'x64') if platform.machine().endswith('64') else ('x86',)
        for arch in architectures:
            regasm = _regasm_tool(arch)
            if regasm is None:
                continue
            call = subprocess.run([str(regasm), '/nologo', '/unregister', str(assembly.resolve())],
                                  capture_output=True, text=True, errors='replace', timeout=60,
                                  creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
            if call.returncode:
                failures.append(f'{arch}: ' + (call.stderr or call.stdout)[-500:])
    if failures:
        raise RuntimeError('系統層 COM 解除註冊失敗；請以系統管理員身分重試：\n' + '\n'.join(failures))
    # Do not delete DLL while Outlook may be running; next enable will replace it.
    return '已移除 Outlook 增益集登錄。重新啟動 Outlook 後按鈕會消失。'
