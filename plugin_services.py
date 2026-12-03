"""Lightweight plugin settings & capability service for NextGen host."""
from __future__ import annotations
from contextlib import contextmanager
import json
import os
from pathlib import Path
import threading

_LOCK = threading.RLock()

class PluginServices:
    capabilities = (
        'document.read', 'document.open', 'document.write_result',
        'ui.workspace', 'ui.theme', 'settings.read', 'settings.write',
        'jobs.background', 'ai.chat', 'runtime.integrity',
        'runtime.bundled', 'runtime.worker_package',
    )

    def __init__(self, app, plugin_id: str, invocation_context=None):
        self.app = app
        self.plugin_id = plugin_id
        self.invocation_context = invocation_context
        self.closed = False
        self._jobs = {}
        self._base = Path(os.getenv('APPDATA') or Path.home()) / 'PDFQuickSign_NextGen' / 'plugin_settings'
        self._base.mkdir(parents=True, exist_ok=True)

    def settings_path(self) -> Path:
        return self._base / f'{self.plugin_id}.json'

    @contextmanager
    def _settings_lock(self):
        with _LOCK:
            yield

    def read_settings(self) -> dict:
        p = self.settings_path()
        if not p.is_file():
            return {}
        return json.loads(p.read_text(encoding='utf-8'))

    def _write_settings_unlocked(self, data: dict) -> None:
        p = self.settings_path()
        tmp = p.with_suffix('.tmp')
        tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')
        os.replace(tmp, p)

    def write_settings(self, data: dict) -> None:
        with self._settings_lock():
            self._write_settings_unlocked(data)

    def close(self) -> None:
        self.closed = True
