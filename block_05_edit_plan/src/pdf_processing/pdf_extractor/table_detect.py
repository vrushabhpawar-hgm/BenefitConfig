"""
Intelligent benefits chart page detection.

Strategy (two-pass):
  1. PyMuPDF structural table detection (fast, works when PDF has tagged tables).
  2. Text-scan fallback: if structural detection finds nothing, scan every page's
     raw text for the known two-column header pattern. This handles text-based
     PDFs that use aligned columns WITHOUT embedded table tags.
"""

import fitz
import re

from .config import LEFT_HEADER_RE, RIGHT_HEADER_RE


def _normalize(text):
    if text is None:
        return ""
    return re.sub(r"\s+", " ", str(text)).strip().lower()


def _row_matches_header(row):
    """
    Returns True if a table row looks like:
        Service | What You Pay
    or one of the other known header-wording variants.
    Extra columns are ignored.
    """
    if not row:
        return False
    cells = [_normalize(c) for c in row if c]
    if not cells:
        return False
    service = any(LEFT_HEADER_RE.match(c) for c in cells)
    cost = any(RIGHT_HEADER_RE.match(c) for c in cells)
    return service and cost


def _text_has_benefits_header(page_text: str) -> bool:
    """
    Fallback: scan raw page text for the benefits chart header pattern.
    Works for text-layer PDFs that have no PyMuPDF-detected tables.
    Looks for the left-column and right-column header words appearing
    within the same text block (within 300 characters of each other).
    """
    normalized = re.sub(r"\s+", " ", page_text).strip().lower()
    # Find any left-header occurrence
    left_matches = [m.start() for m in LEFT_HEADER_RE.finditer(normalized)]
    right_matches = [m.start() for m in RIGHT_HEADER_RE.finditer(normalized)]
    for lpos in left_matches:
        for rpos in right_matches:
            if abs(lpos - rpos) < 400:
                return True
    return False


def detect_benefits_chart_pages(pdf_path: str, fill_gaps: bool = True):
    """
    Detect pages containing the Benefits Chart.

    Returns a list like: [55, 56, ..., 85]

    Two-pass strategy:
      Pass 1: PyMuPDF structural table detection (fast and precise).
      Pass 2: Text-scan fallback for text-based PDFs with no table tags.
    """
    doc = fitz.open(pdf_path)
    matched_pages = []

    # ── PASS 1: Structural table detection ────────────────────────────────────
    for page_number, page in enumerate(doc, start=1):
        try:
            tables = page.find_tables().tables
        except Exception:
            continue

        for table in tables:
            try:
                rows = table.extract()
            except Exception:
                continue

            if not rows:
                continue

            for row in rows[:3]:  # check up to first 3 rows (some tables have sub-headers)
                if _row_matches_header(row):
                    matched_pages.append(page_number)
                    break

    # ── PASS 2: Text-scan fallback ────────────────────────────────────────────
    if not matched_pages:
        print("  [TableDetect] Structural table scan found nothing. Falling back to text-scan...")
        for page_number, page in enumerate(doc, start=1):
            try:
                page_text = page.get_text()
                if _text_has_benefits_header(page_text):
                    matched_pages.append(page_number)
            except Exception:
                continue
        if matched_pages:
            print(f"  [TableDetect] Text-scan found benefits chart on pages: {matched_pages}")

    doc.close()

    matched_pages = sorted(set(matched_pages))

    if not matched_pages:
        return []

    if fill_gaps:
        return list(range(matched_pages[0], matched_pages[-1] + 1))

    return matched_pages