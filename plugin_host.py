"""Trusted, local, explicitly opened native plugins for PDFQuickSign.

Plugins run in the host process with the user's permissions; this is not a
sandbox. Discovery reads manifests only and never imports plugin code.
"""
from __future__ import annotations

import importlib.util
import ast
import hashlib
import json
import re
import os
import shutil
import stat
import sys
import tempfile
import tokenize
import zipfile
import uuid
from dataclasses import dataclass
from contextlib import contextmanager
from pathlib import Path

# A bundled runtime must stay byte-identical to its integrity manifest across
# every load.  CPython would otherwise write __pycache__/*.pyc into the plugin
# folder during the first import, which the strict manifest scan rejects on the
# second load.  The host process therefore never writes bytecode caches.
sys.dont_write_bytecode = True

API_VERSION = 1
_ID = re.compile(r'^[a-z][a-z0-9_-]{0,47}$')

# The signing host has no mandatory feature plug-ins.  Providers may be
# installed, disabled, upgraded or removed independently.
CORE_PROVIDERS = frozenset()
_ACTIVE_RUNTIME_PATHS = set()
_ACTIVE_DLL_HANDLES = []


class PluginError(RuntimeError):
    pass


def _valid_toolbar_preferences(prefs):
    return (isinstance(prefs, dict) and len(prefs) <= 2000 and
            all(isinstance(key, str) and re.fullmatch(
                r'[a-z][a-z0-9_-]{0,47}:[a-z][a-z0-9_-]{0,47}', key) and
                type(value) is bool for key, value in prefs.items()))


def plugin_toolbar_preferences():
    from plugin_services import PluginServices
    service = PluginServices(None, '__host_plugin_toolbar')
    try:
        prefs = service.read_settings().get('commands', {})
        if not _valid_toolbar_preferences(prefs):
            raise ValueError('外掛工具列設定格式錯誤')
        return dict(prefs)
    finally:
        service.close()


def set_plugin_toolbar_preference(plugin_id, command_id, visible, group_keys=()):
    from plugin_services import PluginServices
    if (not isinstance(plugin_id, str) or not _ID.fullmatch(plugin_id) or
            not isinstance(command_id, str) or not _ID.fullmatch(command_id) or type(visible) is not bool):
        raise ValueError('外掛工具列選擇無效')
    service = PluginServices(None, '__host_plugin_toolbar')
    try:
        with service._settings_lock():
            data = service.read_settings()
            prefs = data.get('commands', {})
            if not _valid_toolbar_preferences(prefs):
                raise ValueError('外掛工具列設定格式錯誤')
            prefs = dict(prefs)
            key = plugin_id + ':' + command_id
            if visible and sum(1 for member in set(group_keys) if member != key and prefs.get(member) is True) >= 2:
                raise ValueError('此工具群組最多固定兩個外掛命令，請先取消另一個。')
            prefs[key] = visible
            if len(prefs) > 2000: raise ValueError('外掛工具列選擇超過上限')
            data['commands'] = prefs
            service._write_settings_unlocked(data)
    finally:
        service.close()


def disabled_plugins():
    """Read host-owned activation state; malformed state must not silently enable plugins."""
    from plugin_services import PluginServices
    service = PluginServices(None, '__host_plugin_control')
    try:
        data = service.read_settings()
        disabled = data.get('disabled', [])
        if (not isinstance(disabled, list) or len(disabled) > 2000 or
                any(not isinstance(item, str) or not _ID.fullmatch(item) for item in disabled)):
            raise ValueError('外掛啟用狀態格式錯誤')
        return frozenset(disabled) - CORE_PROVIDERS
    finally:
        service.close()


def set_plugin_enabled(plugin_id, enabled):
    """Persist activation without deleting plugin code or plugin settings."""
    from plugin_services import PluginServices
    if not isinstance(plugin_id, str) or not _ID.fullmatch(plugin_id) or type(enabled) is not bool:
        raise ValueError('外掛啟用狀態無效')
    if plugin_id in CORE_PROVIDERS and not enabled:
        raise ValueError('此提供者仍由主程式核心使用，目前不可停用。')
    service = PluginServices(None, '__host_plugin_control')
    try:
        with service._settings_lock():
            data = service.read_settings()
            disabled = data.get('disabled', [])
            if (not isinstance(disabled, list) or len(disabled) > 2000 or
                    any(not isinstance(item, str) or not _ID.fullmatch(item) for item in disabled)):
                raise ValueError('外掛啟用狀態格式錯誤')
            disabled = set(disabled)
            if enabled: disabled.discard(plugin_id)
            else: disabled.add(plugin_id)
            if len(disabled) > 2000:
                raise ValueError('停用外掛數量超過限制。')
            data['disabled'] = sorted(disabled)
            service._write_settings_unlocked(data)
    finally:
        service.close()


@dataclass(frozen=True)
class PluginSpec:
    id: str
    name: str
    version: str
    entry: Path
    folder: Path
    commands: tuple = ()
    settings: tuple = ()
    required_modules: tuple = ()
    settings_category: str = 'plugins'
    runtime: object = None


@dataclass(frozen=True)
class PluginRuntime:
    mode: str = 'host'
    python_paths: tuple = ()
    dll_paths: tuple = ()
    worker: str | None = None
    integrity: str | None = None


@dataclass(frozen=True)
class PluginCommand:
    id: str
    label: str
    group: str
    surfaces: tuple = ('menu',)
    icon: str = 'page'
    requires: str = 'none'
    mode: str = 'action'
    prominence: str = 'common'
    requires_selection: bool = False
    required_services: tuple = ()


@dataclass(frozen=True)
class PluginSetting:
    key: str
    label: str
    kind: str
    default: object
    options: tuple = ()
    minimum: int = 0
    maximum: int = 100000
    category: str = 'plugins'


def validate_setting_value(setting, value):
    if setting.kind == 'boolean' and type(value) is bool:
        return value
    if setting.kind == 'text' and isinstance(value, str) and len(value) <= 256:
        return value
    if setting.kind == 'choice' and isinstance(value, str) and value in setting.options:
        return value
    if setting.kind == 'integer' and type(value) is int and setting.minimum <= value <= setting.maximum:
        return value
    raise ValueError(f'{setting.label} 的值不符合設定範圍')


def missing_plugin_modules(spec):
    """Check host-level top-level modules without importing plugin code."""
    missing = []
    for name in spec.required_modules:
        try:
            if importlib.util.find_spec(name) is None: missing.append(name)
        except (ImportError, AttributeError, ValueError):
            missing.append(name)
    return tuple(missing)


def plugin_entry_diagnostics(spec):
    """Inspect the entry only; never import or execute external plugin code."""
    try:
        if spec.entry.stat().st_size > 1024 * 1024:
            return ('入口檔超過 1 MiB，未進行靜態匯入檢查。',)
        with tokenize.open(spec.entry) as source:
            tree = ast.parse(source.read(), filename=spec.entry.name)
    except (OSError, SyntaxError, UnicodeError, ValueError, RecursionError):
        return ('入口檔無法解析，請檢查 Python 語法與編碼。',)
    local = set()
    for node in ast.walk(tree):
        names = []
        if isinstance(node, ast.Import):
            names = [item.name.split('.', 1)[0] for item in node.names]
        elif isinstance(node, ast.ImportFrom) and node.level == 0 and node.module:
            names = [node.module.split('.', 1)[0]]
        for name in names:
            if ((spec.folder / name).is_dir() or
                    ((spec.folder / (name + '.py')).is_file() and name + '.py' != spec.entry.name)):
                local.add(name)
    names = sorted(local)
    messages = ['入口可能將外掛內的「' + name + '」當作全域套件匯入；請開發者檢查相對匯入。'
                for name in names[:20]]
    if len(names) > 20:
        messages.append('其他可能有衝突的匯入未全部顯示。')
    return tuple(messages)


def plugin_folders_without_manifest(root: Path):
    """List visible top-level folders that cannot be discovered as plugins."""
    root = Path(root)
    if not root.is_dir(): return ()
    result = []
    for directory in sorted(root.iterdir()):
        if directory.name.startswith(('.', '__')): continue
        try:
            if directory.is_dir() and not directory.is_symlink() and not (directory / 'plugin.json').is_file():
                result.append(directory.name)
        except OSError:
            continue  # discover_plugins reports unreadable folders separately.
    return tuple(result)


def _safe_package_path(value, label):
    if (not isinstance(value, str) or not value or len(value) > 240 or '\\' in value
            or value.startswith('/') or ':' in value or
            any(part in ('', '.', '..') for part in value.split('/'))):
        raise ValueError('invalid ' + label)
    return value


def _parse_runtime(data, folder):
    declaration = data.get('runtime', {'mode':'host'})
    if not isinstance(declaration, dict) or len(declaration) > 8:
        raise ValueError('runtime must be an object')
    mode = declaration.get('mode', 'host')
    if mode not in ('host', 'bundled', 'worker'):
        raise ValueError('unsupported runtime mode')
    capabilities = set(data.get('requires_capabilities', []))
    required_capabilities = ({'runtime.integrity', 'runtime.bundled'} if mode == 'bundled' else
                             {'runtime.integrity', 'runtime.worker_package'} if mode == 'worker' else set())
    if not required_capabilities.issubset(capabilities):
        raise ValueError('runtime mode must declare capabilities: ' + ', '.join(sorted(required_capabilities)))
    allowed = ({'mode'} if mode == 'host' else
               {'mode', 'python_paths', 'dll_paths', 'integrity'} if mode == 'bundled' else
               {'mode', 'worker', 'integrity'})
    if set(declaration) - allowed:
        raise ValueError('unsupported runtime field')
    if mode == 'host':
        return PluginRuntime()
    integrity = _safe_package_path(declaration.get('integrity'), 'runtime integrity path')
    if mode == 'worker':
        worker = _safe_package_path(declaration.get('worker'), 'worker path')
        if not (folder / worker).is_file() or not (folder / integrity).is_file():
            raise ValueError('worker runtime file or integrity list is missing')
        return PluginRuntime(mode, worker=worker, integrity=integrity)
    python_paths = declaration.get('python_paths', [])
    dll_paths = declaration.get('dll_paths', [])
    if (not isinstance(python_paths, list) or not isinstance(dll_paths, list)
            or len(python_paths) > 8 or len(dll_paths) > 8 or not python_paths
            or len(set(python_paths + dll_paths)) != len(python_paths) + len(dll_paths)):
        raise ValueError('invalid bundled runtime paths')
    python_paths = tuple(_safe_package_path(value, 'Python runtime path') for value in python_paths)
    dll_paths = tuple(_safe_package_path(value, 'DLL runtime path') for value in dll_paths)
    for value in python_paths + dll_paths:
        path = folder / value
        if not path.is_dir() or path.is_symlink():
            raise ValueError('bundled runtime path is missing or unsafe')
    if not (folder / integrity).is_file():
        raise ValueError('runtime integrity list is missing')
    return PluginRuntime(mode, python_paths, dll_paths, integrity=integrity)


def _sha256_file(path):
    digest = hashlib.sha256()
    with Path(path).open('rb') as source:
        for block in iter(lambda: source.read(1024 * 1024), b''):
            digest.update(block)
    return digest.hexdigest()


def verify_plugin_runtime(spec):
    """Verify every private runtime file before installation and first execution."""
    runtime = spec.runtime or PluginRuntime()
    if runtime.mode == 'host':
        return {'mode':'host', 'files':0, 'bytes':0}
    integrity_file = spec.folder / runtime.integrity
    if integrity_file.stat().st_size > 4 * 1024 * 1024:
        raise PluginError('外掛 runtime 完整性清單過大。')
    expected = {}
    try:
        for line in integrity_file.read_text(encoding='utf-8-sig').splitlines():
            if not line or line.startswith('#'):
                continue
            match = re.fullmatch(r'([0-9a-fA-F]{64})  (.+)', line)
            if not match:
                raise ValueError('invalid integrity line')
            relative = _safe_package_path(match.group(2), 'runtime integrity file path')
            if relative in expected:
                raise ValueError('duplicate integrity path')
            expected[relative] = match.group(1).lower()
    except (OSError, UnicodeError, ValueError) as exc:
        raise PluginError('外掛 runtime 完整性清單無效。') from exc
    actual = set()
    if runtime.mode == 'worker':
        worker_root = (spec.folder / runtime.worker).parent
        for item in worker_root.rglob('*'):
            if item.is_symlink():
                raise PluginError('外掛 runtime 不可包含符號連結。')
            if item.is_file():
                actual.add(item.relative_to(spec.folder).as_posix())
    else:
        for relative_root in runtime.python_paths + runtime.dll_paths:
            root = spec.folder / relative_root
            for item in root.rglob('*'):
                if item.is_symlink():
                    raise PluginError('外掛 runtime 不可包含符號連結。')
                if item.is_file():
                    actual.add(item.relative_to(spec.folder).as_posix())
    if not actual or actual != set(expected):
        raise PluginError('外掛 runtime 清單與實際檔案不一致。')
    total = 0
    for relative in sorted(actual):
        path = (spec.folder / relative).resolve()
        if not path.is_relative_to(spec.folder) or not path.is_file():
            raise PluginError('外掛 runtime 路徑無效。')
        total += path.stat().st_size
        if _sha256_file(path) != expected[relative]:
            raise PluginError('外掛 runtime 檔案雜湊不符：' + relative)
    return {'mode':runtime.mode, 'files':len(actual), 'bytes':total}


def _activate_bundled_runtime(spec):
    runtime = spec.runtime or PluginRuntime()
    if runtime.mode != 'bundled':
        return
    for relative in runtime.python_paths:
        path = str((spec.folder / relative).resolve())
        if path not in _ACTIVE_RUNTIME_PATHS:
            # Append so a private bundle cannot silently replace host modules.
            sys.path.append(path)
            _ACTIVE_RUNTIME_PATHS.add(path)
    if os.name == 'nt' and hasattr(os, 'add_dll_directory'):
        for relative in runtime.dll_paths:
            path = str((spec.folder / relative).resolve())
            if path not in _ACTIVE_RUNTIME_PATHS:
                _ACTIVE_DLL_HANDLES.append(os.add_dll_directory(path))
                _ACTIVE_RUNTIME_PATHS.add(path)


def discover_plugins(root: Path):
    """Return valid specs and diagnostics without executing any external code."""
    root = Path(root)
    specs, errors, seen = [], [], set()
    if not root.is_dir():
        return specs, errors
    for directory in sorted(root.iterdir()):
        try:
            if not directory.is_dir() or directory.is_symlink():
                continue
            manifest = directory / 'plugin.json'
            if not manifest.is_file():
                continue
            if manifest.stat().st_size > 65536:
                raise ValueError('manifest is too large')
            data = json.loads(manifest.read_text(encoding='utf-8-sig'))
            if not isinstance(data, dict):
                raise ValueError('manifest must be an object')
            pid, name, version = (data.get(key) for key in ('id', 'name', 'version'))
            if not isinstance(pid, str) or not _ID.fullmatch(pid):
                raise ValueError('invalid plugin id')
            if pid in seen:
                raise ValueError('duplicate plugin id（外掛 ID 重複：' + pid + '；請移走重複資料夾）')
            if not isinstance(name, str) or not name.strip() or len(name) > 80:
                raise ValueError('invalid plugin name')
            if not isinstance(version, str) or not version.strip() or len(version) > 40:
                raise ValueError('invalid plugin version')
            if type(data.get('api_version')) is not int or data['api_version'] != API_VERSION:
                raise ValueError('unsupported plugin API version')
            capabilities = data.get('requires_capabilities', [])
            if (not isinstance(capabilities, list) or len(capabilities) > 40 or
                    any(not isinstance(capability, str) or not re.fullmatch(
                        r'[a-z][a-z0-9_]*(?:\.[a-z][a-z0-9_]*)*', capability)
                        or len(capability) > 100 for capability in capabilities) or
                    len(set(capabilities)) != len(capabilities)):
                raise ValueError('invalid required capabilities')
            from plugin_services import PluginServices
            unsupported = sorted(set(capabilities) - set(PluginServices.capabilities))
            if unsupported:
                raise ValueError('主程式缺少外掛所需能力：' + '、'.join(unsupported))
            modules = data.get('requires_modules', [])
            if (not isinstance(modules, list) or len(modules) > 20 or
                    any(not isinstance(name, str) or not re.fullmatch(r'[A-Za-z_][A-Za-z0-9_]{0,79}', name)
                        for name in modules) or len(set(modules)) != len(modules)):
                raise ValueError('invalid required modules')
            contributions = data.get('commands', [])
            if not isinstance(contributions, list) or len(contributions) > 30:
                raise ValueError('commands must be a list of at most 30 commands')
            commands, command_ids = [], set()
            for command in contributions:
                if not isinstance(command, dict):
                    raise ValueError('invalid command declaration')
                cid, label, group = command.get('id'), command.get('label'), command.get('group')
                if not isinstance(cid, str) or not _ID.fullmatch(cid) or cid in command_ids:
                    raise ValueError('invalid or duplicate command id')
                if not isinstance(label, str) or not label.strip() or len(label) > 80:
                    raise ValueError('invalid command label')
                if group not in ('document', 'sign', 'translation', 'preview'):
                    raise ValueError('unsupported command group')
                surfaces = command.get('surfaces', ['menu'])
                if (not isinstance(surfaces, list) or not surfaces or len(surfaces) > 3
                        or any(surface not in ('menu', 'toolbar', 'context', 'external') for surface in surfaces)
                        or len(set(surfaces)) != len(surfaces)):
                    raise ValueError('invalid command surfaces')
                icon = command.get('icon', 'page')
                _builtin_icons = (
                    'page', 'editor', 'seal', 'pen', 'chat', 'fit', 'save',
                    'translate', 'pdf', 'folder', 'folder-audit', 'settings',
                    'zoom-in', 'zoom-out', 'pointer', 'mail', 'prev', 'next',
                )
                if icon not in _builtin_icons:
                    if not (isinstance(icon, str) and len(icon) <= 90000 and
                            icon.startswith(('data:image/png;base64,',
                                             'data:image/x-icon;base64,',
                                             'data:image/vnd.microsoft.icon;base64,'))):
                        raise ValueError('unsupported command icon')
                    try:
                        import base64 as _b64
                        _raw_icon = _b64.b64decode(icon.split(',', 1)[1], validate=True)
                        if not (8 <= len(_raw_icon) <= 65536):
                            raise ValueError('icon size out of range')
                    except Exception as _icon_exc:
                        raise ValueError('unsupported command icon') from _icon_exc
                requires = command.get('requires', 'none')
                if requires not in ('none', 'document', 'pdf', 'office'):
                    raise ValueError('unsupported document requirement')
                mode = command.get('mode', 'action')
                if mode not in ('action', 'workspace'):
                    raise ValueError('unsupported command mode')
                prominence = command.get('prominence', 'common')
                if prominence not in ('common', 'more'):
                    raise ValueError('unsupported command prominence')
                requires_selection = command.get('requires_selection', False)
                if (type(requires_selection) is not bool or
                        (requires_selection and ('context' not in surfaces or requires not in ('pdf', 'document')))):
                    raise ValueError('invalid selection requirement')
                services = command.get('requires_services', [])
                if not isinstance(services, list) or len(services) > 8:
                    raise ValueError('invalid service requirements')
                required_services = []
                for dependency in services:
                    if not isinstance(dependency, dict):
                        raise ValueError('invalid service requirement')
                    service_name, provider = dependency.get('name'), dependency.get('provider')
                    if (not isinstance(service_name, str) or len(service_name) > 120 or
                            not re.fullmatch(r'[a-z][a-z0-9_]*(?:\.[a-z][a-z0-9_]*)+', service_name) or
                            not isinstance(provider, str) or not _ID.fullmatch(provider) or
                            (service_name, provider) in required_services):
                        raise ValueError('invalid or duplicate service requirement')
                    required_services.append((service_name, provider))
                command_ids.add(cid)
                commands.append(PluginCommand(cid, label.strip(), group, tuple(surfaces), icon, requires, mode, prominence, requires_selection, tuple(required_services)))
            declarations = data.get('settings', [])
            settings_category = data.get('settings_category', 'plugins')
            if settings_category not in ('plugins', 'signature', 'date', 'output', 'appearance', 'ai', 'outlook'):
                raise ValueError('unsupported settings category')
            if not isinstance(declarations, list) or len(declarations) > 20:
                raise ValueError('settings must be a list of at most 20 fields')
            settings, setting_keys = [], set()
            for field in declarations:
                if not isinstance(field, dict): raise ValueError('invalid setting declaration')
                key, label, kind = field.get('key'), field.get('label'), field.get('type')
                if not isinstance(key, str) or not _ID.fullmatch(key) or key in setting_keys:
                    raise ValueError('invalid or duplicate setting key')
                if not isinstance(label, str) or not label.strip() or len(label) > 80:
                    raise ValueError('invalid setting label')
                if kind not in ('boolean', 'text', 'choice', 'integer', 'secret'):
                    raise ValueError('unsupported setting type')
                if kind == 'secret' and any(key in field for key in ('default', 'options', 'min', 'max')):
                    raise ValueError('secret settings cannot have defaults or options')
                options = field.get('options', [])
                if (not isinstance(options, list) or len(options) > 30 or
                        any(not isinstance(v, str) or not v or len(v) > 80 for v in options) or
                        len(set(options)) != len(options) or (kind == 'choice' and not options)):
                    raise ValueError('invalid setting options')
                minimum, maximum = field.get('min', 0), field.get('max', 100000)
                if type(minimum) is not int or type(maximum) is not int or minimum > maximum:
                    raise ValueError('invalid setting bounds')
                category = field.get('category', settings_category)
                if category not in ('plugins', 'signature', 'date', 'output', 'appearance', 'ai', 'outlook'):
                    raise ValueError('unsupported setting field category')
                setting = PluginSetting(key, label.strip(), kind, field.get('default'),
                                        tuple(options), minimum, maximum, category)
                if kind != 'secret': validate_setting_value(setting, setting.default)
                setting_keys.add(key)
                settings.append(setting)
            entry_name = data.get('entry')
            if not isinstance(entry_name, str) or not re.fullmatch(r'[A-Za-z0-9_-]+\.py', entry_name):
                raise ValueError('entry must be a Python file directly in the plugin folder')
            folder = directory.resolve()
            entry = (directory / entry_name).resolve()
            if entry.parent != folder or not entry.is_file():
                raise ValueError('plugin entry is missing or outside its folder')
            runtime = _parse_runtime(data, folder)
            seen.add(pid)
            specs.append(PluginSpec(pid, name.strip(), version.strip(), entry, folder,
                                    tuple(commands), tuple(settings), tuple(modules),
                                    settings_category, runtime))
        except (OSError, ValueError, TypeError, RecursionError) as exc:
            errors.append(f'{directory.name}: {exc}')
    return specs, errors


def load_plugin(spec: PluginSpec, host, parent):
    """Load only on explicit user action; return a plugin instance."""
    from plugin_lifecycle import retain_runtime_lock
    retain_runtime_lock(spec.folder.parent, spec.id)
    current, _ = discover_plugins(spec.folder.parent)
    if not any(item == spec for item in current):
        raise PluginError('外掛描述檔已變更，請重新整理後再開啟。')
    verify_plugin_runtime(spec)
    _activate_bundled_runtime(spec)
    # Encoding the complete ID avoids collisions between IDs such as a-b and a_b.
    module_name = '_pdfqs_plugin_' + hashlib.sha256(spec.id.encode('ascii')).hexdigest()
    try:
        module_spec = importlib.util.spec_from_file_location(
            module_name, spec.entry, submodule_search_locations=[str(spec.folder)])
        if module_spec is None or module_spec.loader is None:
            raise PluginError('無法載入外掛入口')
        module = importlib.util.module_from_spec(module_spec)
        sys.modules[module_name] = module
        module_spec.loader.exec_module(module)
        create = getattr(module, 'create_plugin', None)
        if not callable(create):
            raise PluginError('外掛缺少 create_plugin(host, parent)')
        instance = create(host, parent)
        if instance is None:
            raise PluginError('外掛未回傳實例')
        return instance
    except Exception as exc:
        # A failed import may have already loaded private subpackages. Remove
        # the whole namespace so a corrected plugin can be retried cleanly.
        for loaded_name in tuple(sys.modules):
            if loaded_name == module_name or loaded_name.startswith(module_name + '.'):
                sys.modules.pop(loaded_name, None)
        if isinstance(exc, PluginError):
            raise
        raise PluginError(f'外掛載入失敗：{exc}') from exc


def install_plugin(source, root, confirm=None):
    """Install one local manifest-based plugin without executing its code."""
    source, root = Path(source).resolve(), Path(root).resolve()
    if not source.exists():
        raise PluginError('找不到外掛資料夾或 ZIP 檔案')
    root.mkdir(parents=True, exist_ok=True)
    if source == root or root.is_relative_to(source):
        raise PluginError('來源不可包含外掛安裝目錄')
    # Offline models and private worker executables may be substantially larger
    # than a UI-only plug-in. Limits still prevent unbounded archive expansion.
    max_bytes, max_files = 2 * 1024 * 1024 * 1024, 20000
    with tempfile.TemporaryDirectory(prefix='.install-', dir=root) as temporary:
        stage = Path(temporary) / 'package'
        stage.mkdir()
        if source.is_dir():
            total = count = 0
            for item in source.rglob('*'):
                if item.is_symlink():
                    raise PluginError('外掛資料夾不可包含符號連結')
                if item.is_file():
                    count += 1; total += item.stat().st_size
                    if count > max_files or total > max_bytes:
                        raise PluginError('外掛檔案數量或大小超過限制')
            shutil.copytree(source, stage, dirs_exist_ok=True,
                            ignore=shutil.ignore_patterns('__pycache__', '*.pyc', '.pytest_cache'))
        elif source.is_file() and zipfile.is_zipfile(source):
            with zipfile.ZipFile(source) as archive:
                infos = archive.infolist()
                if len(infos) > max_files or sum(i.file_size for i in infos) > max_bytes:
                    raise PluginError('外掛檔案數量或大小超過限制')
                for info in infos:
                    name = info.filename
                    if '\\' in name or ':' in name or name.startswith('/'):
                        raise PluginError('ZIP 含有不安全路徑')
                    target = (stage / name).resolve()
                    if not target.is_relative_to(stage.resolve()):
                        raise PluginError('ZIP 含有不安全路徑')
                    if stat.S_ISLNK(info.external_attr >> 16):
                        raise PluginError('ZIP 不可包含符號連結')
                    if info.is_dir():
                        target.mkdir(parents=True, exist_ok=True)
                    else:
                        target.parent.mkdir(parents=True, exist_ok=True)
                        with archive.open(info) as src, target.open('xb') as out:
                            shutil.copyfileobj(src, out)
        else:
            raise PluginError('請選擇外掛資料夾或 ZIP 檔案')
        package = stage
        if not (package / 'plugin.json').is_file():
            children = list(package.iterdir())
            if len(children) == 1 and children[0].is_dir(): package = children[0]
        if not (package / 'plugin.json').is_file():
            raise PluginError('缺少 plugin.json；開發中專案須先加入外掛描述檔及入口。')
        validation_root = Path(temporary) / 'validation'
        validation_root.mkdir()
        candidate = validation_root / 'candidate'
        shutil.move(str(package), str(candidate))
        specs, errors = discover_plugins(validation_root)
        if errors or len(specs) != 1:
            raise PluginError('外掛描述檔無效：' + '; '.join(errors))
        spec = specs[0]
        runtime = verify_plugin_runtime(spec)
        existing, _ = discover_plugins(root)
        if any(item.id == spec.id for item in existing):
            raise PluginError(f'外掛 {spec.id} 已安裝；請先備份並移除舊版，避免覆寫使用者資料。')
        destination = root / spec.id
        if destination.exists():
            raise PluginError('安裝位置已存在，未覆寫：' + str(destination))
        if confirm is not None and not confirm({'id': spec.id, 'name': spec.name,
                'version': spec.version, 'missing_modules': missing_plugin_modules(spec),
                'diagnostics': plugin_entry_diagnostics(spec), 'runtime':runtime}):
            return None
        os.rename(candidate, destination)
        return destination


def _installed_plugin(root, plugin_id):
    specs, errors = discover_plugins(root)
    if any('duplicate plugin id' in error and ('：' + plugin_id + '；') in error for error in errors):
        raise PluginError('外掛識別碼重複，請先處理重複的外掛資料夾。')
    matches = [item for item in specs if item.id == plugin_id]
    if len(matches) != 1:
        raise PluginError('找不到有效的已安裝外掛。')
    if plugin_id in CORE_PROVIDERS:
        raise PluginError('主程式依賴此核心提供者，請隨主程式更新。')
    return matches[0]


def _backup_destination(root, plugin_id):
    folder = root / '.plugin-backups' / plugin_id / uuid.uuid4().hex
    folder.mkdir(parents=True, exist_ok=False)
    return folder / 'plugin'


def _file_sha256(path):
    return _sha256_file(path)


def remove_plugin(root, plugin_id, confirm=None, expected=None):
    """Move an installed plugin to a retained backup, without deleting settings."""
    from plugin_lifecycle import PluginLifecycleLock
    if not isinstance(plugin_id, str) or not _ID.fullmatch(plugin_id):
        raise PluginError('無效的外掛識別碼。')
    root = Path(root).resolve()
    with PluginLifecycleLock(root, plugin_id, exclusive=True):
        current = _installed_plugin(root, plugin_id)
        if expected is not None and (current.folder.name != expected.get('folder') or
                _file_sha256(current.folder / 'plugin.json') != expected.get('manifest') or
                _file_sha256(current.entry) != expected.get('entry')):
            raise PluginError('外掛描述檔或入口已變更，未移除，請重新確認。')
        if confirm is not None and not confirm({'id': current.id, 'name': current.name,
                                                'version': current.version}):
            return None
        backup = _backup_destination(root, plugin_id)
        os.rename(current.folder, backup)
        return {'id': current.id, 'name': current.name, 'version': current.version,
                'backup': backup}


def schedule_plugin_removal(root, plugin_id):
    """Record a user-approved removal for a later host start, with identity checks."""
    from plugin_services import PluginServices
    root = Path(root).resolve()
    spec = _installed_plugin(root, plugin_id)
    manifest = spec.folder / 'plugin.json'
    record = {'root':str(root), 'folder':spec.folder.name,
              'manifest':_file_sha256(manifest), 'entry':_file_sha256(spec.entry)}
    service = PluginServices(None, '__host_plugin_pending')
    try:
        with service._settings_lock():
            data = service.read_settings()
            pending = data.get('removals', {})
            if not isinstance(pending, dict) or len(pending) > 2000:
                raise PluginError('待移除清單格式錯誤，請先檢查設定。')
            pending = dict(pending); pending[plugin_id] = record
            data['removals'] = pending
            service._write_settings_unlocked(data)
    finally:
        service.close()


def process_pending_plugin_removals(root):
    """Attempt previously approved removals without touching changed plugins."""
    from plugin_services import PluginServices
    root = Path(root).resolve()
    service = PluginServices(None, '__host_plugin_pending')
    removed, messages = [], []
    try:
        if not service.settings_path().exists(): return removed, messages
        with service._settings_lock():
            data = service.read_settings(); pending = data.get('removals', {})
            if not isinstance(pending, dict) or len(pending) > 2000:
                raise PluginError('待移除清單格式錯誤，請先檢查設定。')
            pending = dict(pending)
            for plugin_id, record in list(pending.items()):
                if not isinstance(record, dict) or record.get('root') != str(root): continue
                try:
                    if not isinstance(plugin_id, str) or not _ID.fullmatch(plugin_id): raise ValueError('識別碼無效')
                    result = remove_plugin(root, plugin_id, expected=record)
                    removed.append(result); del pending[plugin_id]
                except Exception as exc:
                    messages.append(plugin_id + '：' + str(exc))
            data['removals'] = pending
            service._write_settings_unlocked(data)
    finally:
        service.close()
    return removed, messages


@contextmanager
def _compatible_settings(spec):
    """Check declared fields and hold the cooperative settings lock during swap."""
    from plugin_services import PluginServices
    service = PluginServices(None, spec.id)
    try:
        with service._settings_lock():
            try:
                values = service.read_settings()
            except (OSError, ValueError, TypeError):
                raise PluginError('無法讀取外掛設定；原版與設定均未變更，請先備份並檢查設定檔。') from None
            for field in spec.settings:
                if field.key not in values:
                    continue
                if field.kind == 'secret':
                    raise PluginError(f'外掛設定與目標版本不相容：「{field.label}」仍存在一般設定檔；原版與設定均未變更。')
                try:
                    validate_setting_value(field, values[field.key])
                except ValueError:
                    raise PluginError(f'外掛設定與目標版本不相容：「{field.label}」的值不符合範圍；原版與設定均未變更。') from None
            yield
    finally:
        service.close()


def _swap_with_backup(current, candidate, backup, plugin_id):
    """Preserve old files first; never remove a backup after a failed swap."""
    journal = backup.parent / 'recovery.json'
    with journal.open('x', encoding='utf-8') as stream:
        json.dump({'format': 1, 'id': plugin_id, 'destination': current.name}, stream)
        stream.flush()
        os.fsync(stream.fileno())
    os.rename(current, backup)
    try:
        os.rename(candidate, current)
    except BaseException as exc:
        try:
            os.rename(backup, current)
        except BaseException as restore_error:
            raise PluginError(f'更新中斷，原版保留於 {backup}；請手動還原。還原錯誤：{restore_error}') from exc
        journal.unlink()
        raise
    journal.unlink()


def update_plugin(source, root, confirm=None):
    """Stage a trusted package and retain the installed version for recovery."""
    from plugin_lifecycle import PluginLifecycleLock
    root = Path(root).resolve()
    root.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix='.update-', dir=root) as temporary:
        staging_root = Path(temporary) / 'staging'
        candidate = install_plugin(source, staging_root)
        specs, errors = discover_plugins(staging_root)
        if errors or len(specs) != 1:
            raise PluginError('更新套件無效。')
        new = specs[0]
        with PluginLifecycleLock(root, new.id, exclusive=True):
            current = _installed_plugin(root, new.id)
            with _compatible_settings(new):
                if confirm is not None and not confirm({'id': new.id, 'name': new.name,
                        'old_version': current.version, 'new_version': new.version,
                        'missing_modules': missing_plugin_modules(new),
                        'diagnostics': plugin_entry_diagnostics(new),
                        'runtime':verify_plugin_runtime(new)}):
                    return None
                backup = _backup_destination(root, new.id)
                _swap_with_backup(current.folder, candidate, backup, new.id)
            return {'id': new.id, 'old_version': current.version, 'new_version': new.version,
                    'backup': backup, 'destination': current.folder}


def rollback_plugin(root, plugin_id, backup_directory):
    """Restore one explicitly selected backup and preserve the replaced version."""
    from plugin_lifecycle import PluginLifecycleLock
    root = Path(root).resolve()
    if not isinstance(plugin_id, str) or not _ID.fullmatch(plugin_id):
        raise PluginError('無效的外掛識別碼。')
    backup_directory = Path(backup_directory).resolve()
    base = (root / '.plugin-backups' / plugin_id).resolve()
    if (backup_directory.parent != base or not re.fullmatch(r'[0-9a-f]{32}', backup_directory.name)
            or not (backup_directory / 'plugin').is_dir()):
        raise PluginError('請選擇此安裝位置中有效的外掛備份資料夾。')
    with PluginLifecycleLock(root, plugin_id, exclusive=True):
        previous, errors = discover_plugins(backup_directory)
        if errors or len(previous) != 1 or previous[0].id != plugin_id:
            raise PluginError('備份無效或外掛識別碼不符。')
        current = _installed_plugin(root, plugin_id)
        with _compatible_settings(previous[0]):
            saved = _backup_destination(root, plugin_id)
            _swap_with_backup(current.folder, previous[0].folder, saved, plugin_id)
        return {'id': plugin_id, 'old_version': current.version,
                'new_version': previous[0].version, 'backup': saved,
                'destination': current.folder}


def recover_plugin_updates(root):
    """Recover interrupted swaps conservatively; never overwrite an existing folder.

    Returns (recovered IDs, diagnostics). Only same-user cooperating processes
    are covered by the lifecycle lock; this is not a power-loss guarantee.
    """
    from plugin_lifecycle import PluginLifecycleLock
    root = Path(root).resolve()
    backup_root = root / '.plugin-backups'
    recovered, diagnostics = [], []
    if not backup_root.is_dir():
        return recovered, diagnostics
    for id_dir in backup_root.iterdir():
        if id_dir.is_symlink() or not id_dir.is_dir() or not _ID.fullmatch(id_dir.name):
            continue
        for folder in id_dir.iterdir():
            if folder.is_symlink() or not folder.is_dir() or not re.fullmatch(r'[0-9a-f]{32}', folder.name):
                continue
            journal = folder / 'recovery.json'
            if not journal.is_file() or journal.is_symlink():
                continue
            try:
                with PluginLifecycleLock(root, id_dir.name, exclusive=True):
                    if journal.stat().st_size > 4096:
                        raise ValueError('復原紀錄過大')
                    data = json.loads(journal.read_text(encoding='utf-8'))
                    destination = data.get('destination') if isinstance(data, dict) else None
                    if (not isinstance(data, dict) or data.get('format') != 1 or data.get('id') != id_dir.name
                            or not isinstance(destination, str) or not destination
                            or destination in ('.', '..') or Path(destination).name != destination
                            or '/' in destination or '\\' in destination or ':' in destination):
                        raise ValueError('復原紀錄格式無效')
                    target = root / destination
                    if target.exists() or target.is_symlink():
                        specs, _ = discover_plugins(root)
                        if not any(spec.id == id_dir.name and spec.folder == target for spec in specs):
                            raise ValueError('安裝位置已有其他或無效資料，不自動覆寫')
                        journal.unlink()
                        continue
                    specs, errors = discover_plugins(folder)
                    if errors or len(specs) != 1 or specs[0].id != id_dir.name or specs[0].folder != folder / 'plugin':
                        raise ValueError('原版備份無效，無法自動還原')
                    installed, _ = discover_plugins(root)
                    if any(spec.id == id_dir.name for spec in installed):
                        raise ValueError('相同外掛已在其他位置安裝，不自動覆寫')
                    os.rename(specs[0].folder, target)
                    journal.unlink()
                    recovered.append(id_dir.name)
            except Exception as exc:
                diagnostics.append(f'{id_dir.name}：{exc}（{folder}）')
    return recovered, diagnostics
