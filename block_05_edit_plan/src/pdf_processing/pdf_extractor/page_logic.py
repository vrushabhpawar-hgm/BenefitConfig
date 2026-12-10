"""
Per-page decision logic: given all spans on a page, decide whether it's
a real table page or a narrative page, and if it's a table page, split
it into left/right column spans.

This module composes header_detect + column_split but adds no new
detection logic of its own -- if something's wrong here, the bug is
almost certainly in one of those two modules, not this one.
"""

from .config import CHROME_RE, NARRATIVE_TOP_CUTOFF_Y, PAGE_BOTTOM_CUTOFF_Y
from .header_detect import find_header_bottom_y
from .column_split import infer_split_x, split_spans


def strip_chrome(page_spans: list) -> list:
    """Drop running page chrome (title bar, page number) regardless of
    page type."""
    return [
        s for s in page_spans
        if not CHROME_RE.match(s.get("text", "").strip())
        and s["bbox"][1] < PAGE_BOTTOM_CUTOFF_Y
    ]


def process_page(page_spans: list, carry_split_x: float | None):
    """
    Returns (left_spans, right_spans, split_x_used, is_table_page).

    1. Strip chrome.
    2. Look for a real header row -> if none, this is a narrative page:
       no column split, everything is "left" text.
    3. If it IS a table page, infer the column split from THIS page's
       own content (falling back to the carried-over split from the
       most recent page where one was successfully inferred).
    """
    body_spans = strip_chrome(page_spans)

    header_bottom_y = find_header_bottom_y(body_spans)

    if header_bottom_y is None:
        narrative_spans = [s for s in body_spans if s["bbox"][1] > NARRATIVE_TOP_CUTOFF_Y]
        return narrative_spans, [], carry_split_x, False

    table_spans = [s for s in body_spans if s["bbox"][1] > header_bottom_y]

    split_x = infer_split_x(table_spans)
    if split_x is None:
        split_x = infer_split_x(body_spans)  # try including the header row itself
    if split_x is None:
        split_x = carry_split_x  # last resort: reuse the most recently inferred split

    if split_x is None:
        # No gutter found anywhere, and nothing to carry over yet.
        # Keep everything as one column rather than guessing a
        # coordinate out of thin air.
        return table_spans, [], carry_split_x, True

    left_spans, right_spans = split_spans(table_spans, split_x)
    return left_spans, right_spans, split_x, True
