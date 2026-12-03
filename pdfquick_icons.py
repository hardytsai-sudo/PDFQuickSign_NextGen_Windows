"""Minimal icon/tooltip helper for compatibility with pdf_signature_explorer."""
from __future__ import annotations
from PIL import Image, ImageDraw

def draw_icon(name: str, size: int = 20) -> Image.Image:
    img = Image.new('RGBA', (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((2, 2, size - 3, size - 3), radius=3, outline=(240, 245, 255, 255), width=2)
    return img

def bind_tooltip(widget, text: str):
    return None
