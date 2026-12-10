"""
Reads a single PDF page with PyMuPDF and enriches each span with the
extra fields the rest of the pipeline depends on (is_bold, raw_text,
y0). Isolated here so a PyMuPDF version quirk or extraction glitch is
easy to trace to one file.
"""

from .bold_detect import is_bold


def extract_page_spans(page, page_num: int) -> list[dict]:
    """page_num is 1-indexed for the output 'page' column."""
    page_dict = page.get_text("dict")
    page_spans = []

    for block in page_dict.get("blocks", []):
        if "lines" not in block:
            continue
        for line in block["lines"]:
            for span in line["spans"]:
                text = span.get("text", "").strip()
                if not text:
                    continue

                span["page"] = page_num
                bold_flag = is_bold(span)
                span["is_bold"] = bold_flag
                # Use "__" (not "**") for our own bold markup so it can
                # never collide with or be confused for a literal "*"
                # printed in the source (e.g. footnote markers).
                span["formatted_text"] = f"__{text}__" if bold_flag else text
                span["raw_text"] = text
                span["y0"] = span["bbox"][1]

                page_spans.append(span)

    return page_spans
