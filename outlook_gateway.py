"""Optional Classic Outlook bridge: requests go to a short-lived COM worker."""
from __future__ import annotations
from component_gateway import run_component


def outlook_call(operation, **data):
    return run_component('outlook', operation, timeout=240, **data)
