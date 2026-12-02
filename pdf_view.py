"""Render a PDF page as PNG with the supporting quote highlighted."""

from __future__ import annotations

import re

import pymupdf

ELLIPSIS = re.compile(r"\.\s*\.\s*\.|…|\[\s*\.\.\.\s*\]")


def _search_parts(quote: str) -> list[str]:
    """Pieces of the quote to look for: each part between ellipses, then shorter fallbacks."""
    parts = [p.strip(" \"“”'") for p in ELLIPSIS.split(quote or "")]
    parts = [re.sub(r"\s+", " ", p) for p in parts if len(p.strip()) >= 6]
    out = list(parts)
    for p in parts:  # fallbacks for text that wraps differently in the PDF
        words = p.split()
        if len(words) > 8:
            out += [" ".join(words[:8]), " ".join(words[-8:])]
    return out


def render_page(doc: pymupdf.Document, page_no: int, quote: str = "", zoom: float = 1.6,
                clip_to_quote: bool = False) -> bytes | None:
    """PNG bytes of page `page_no` (1-based) with the quote highlighted in yellow."""
    if not 1 <= page_no <= len(doc):
        return None
    page = doc[page_no - 1]
    rects = []
    for part in _search_parts(quote):
        found = page.search_for(part)
        if found:
            rects += found
            if part == quote:
                break
    for r in rects:
        annot = page.add_highlight_annot(r)
        annot.set_colors(stroke=(1, 0.85, 0.1))
        annot.update()
    clip = None
    if clip_to_quote:
        # Crop away empty margins: keep the text column, and the area around the quote.
        blocks = [pymupdf.Rect(b[:4]) for b in page.get_text("blocks") if b[4].strip()]
        x0 = max(min((b.x0 for b in blocks), default=0) - 15, 0)
        x1 = min(max((b.x1 for b in blocks), default=page.rect.width) + 15, page.rect.width)
        if rects:
            top = max(min(r.y0 for r in rects) - 160, 0)
            bottom = min(max(r.y1 for r in rects) + 160, page.rect.height)
        else:
            top = max(min((b.y0 for b in blocks), default=0) - 15, 0)
            bottom = min(top + 400, page.rect.height)
        clip = pymupdf.Rect(x0, top, x1, bottom)
    png = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=clip).tobytes("png")
    for a in list(page.annots() or []):  # leave the document unchanged
        page.delete_annot(a)
    return png
