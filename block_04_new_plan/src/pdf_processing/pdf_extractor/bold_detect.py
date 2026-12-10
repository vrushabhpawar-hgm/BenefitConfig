"""
Bold-span detection, isolated so it can be unit tested against a single
span dict without spinning up the whole pipeline.
"""

BOLD_FLAG_BIT = 16  # PyMuPDF span["flags"] bit 4 = bold


def is_bold(span: dict) -> bool:
    """
    Detect whether a text span is bold.

    PyMuPDF's span["flags"] is a bitfield:
        bit 0 (1)  = superscript
        bit 1 (2)  = italic
        bit 2 (4)  = serifed
        bit 3 (8)  = monospaced
        bit 4 (16) = bold

    A previous version of this check tested `flags & 2` (the ITALIC
    bit) instead of `flags & 16` (the BOLD bit), so bold detection
    silently fell back to the font-name substring check alone. Headings
    using an embedded font subset without "bold" in its PostScript name
    (e.g. "CIDFont+F3") were therefore never flagged as bold, even
    though they render visibly bold in the source PDF.
    """
    font_name = span.get("font", "").lower()
    flags = span.get("flags", 0)
    return bool(flags & BOLD_FLAG_BIT) or "bold" in font_name or "black" in font_name


def debug_bold(span: dict) -> dict:
    """Return a small dict explaining WHY a span was/wasn't flagged
    bold -- handy when a heading isn't coming out bolded and you need
    to know which check should have caught it."""
    font_name = span.get("font", "").lower()
    flags = span.get("flags", 0)
    return {
        "text": span.get("text", ""),
        "font": span.get("font", ""),
        "flags": flags,
        "flag_bit_set": bool(flags & BOLD_FLAG_BIT),
        "font_name_has_bold": "bold" in font_name,
        "font_name_has_black": "black" in font_name,
        "result": is_bold(span),
    }
