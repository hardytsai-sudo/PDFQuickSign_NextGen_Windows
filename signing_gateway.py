"""Lightweight digital-signing adapter used from the Tk GUI (no pyHanko imports)."""
from __future__ import annotations
from component_gateway import run_component


def sign_pdf_with_windows_certificate(source_pdf, destination_pdf, identity, reason, field_name=None, expected_min_signatures=1):
    return run_component('signing', 'sign', source=str(source_pdf), destination=str(destination_pdf),
                         identity=identity, reason=reason, field_name=field_name,
                         expected_min_signatures=int(expected_min_signatures))


def verify_pdf_crypto(pdf_path, expected_min_signatures=1):
    return run_component('signing', 'verify', source=str(pdf_path),
                         expected_min_signatures=int(expected_min_signatures))


def inspect_pdf_signatures(pdf_path):
    """Read signer metadata in the isolated worker (not cryptographic validity)."""
    return run_component('signing', 'inspect', source=str(pdf_path))
