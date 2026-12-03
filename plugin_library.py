"""Compatibility provider loader."""
def load_provider(plugin_id: str, module_name: str):
    if plugin_id == 'signature-audit' and module_name == 'explorer':
        import pdf_signature_explorer
        return pdf_signature_explorer
    if plugin_id == 'ocr-provider' and module_name == 'gateway':
        import ai_ocr_gateway
        return ai_ocr_gateway
    raise RuntimeError(f'Provider {plugin_id}/{module_name} is not installed.')
