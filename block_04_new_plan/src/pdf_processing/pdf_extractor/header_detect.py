"""
Detects whether a page contains the real table header row ("Covered
Service" / "What you pay", or wording variants of it), and if so, where
it ends vertically.

This module's ONLY job is telling the caller "table starts below Y=___
on this page" or "no table header here, treat as narrative". It does
NOT decide the left/right column split -- see column_split.py for that.
Keeping these separate means a bug in one never masquerades as a bug in
the other while debugging.
"""

from .config import CHROME_RE, LEFT_HEADER_RE, RIGHT_HEADER_RE

# Spans within this many points of each other's y0 sit on the same
# visual text line.
LINE_Y_TOLERANCE = 2.0

# A horizontal gap at least this wide between two spans on the same
# line means they're in different columns/cells, not just word-spaced.
CELL_X_GAP = 25.0

# Two cells on consecutive lines are considered the same wrapped header
# (e.g. "What you must pay when" / "you get these services") if their
# x-ranges overlap by at least this fraction of the narrower cell's
# width, and the vertical gap between them is no more than this many
# points (roughly 1.5 lines at typical body/header font sizes).
WRAP_X_OVERLAP_MIN_FRACTION = 0.3
WRAP_Y_GAP_MAX = 20.0
WRAP_Y_GAP_MIN = -6.0  # wrapped lines' bboxes can slightly overlap (ascenders/descenders)
MAX_CHAIN_LINES = 4    # safety cap so chaining can't run on indefinitely


def _x_overlap_fraction(a: tuple, b: tuple) -> float:
    """Fraction of the narrower box's width that overlaps the other,
    for two (x0, y0, x1, y1) bboxes."""
    overlap = min(a[2], b[2]) - max(a[0], b[0])
    if overlap <= 0:
        return 0.0
    narrower_width = min(a[2] - a[0], b[2] - b[0])
    if narrower_width <= 0:
        return 0.0
    return overlap / narrower_width


def _build_cell(span_list: list) -> dict:
    text = " ".join(s.get("text", "").strip() for s in span_list).strip()
    text = " ".join(text.split())
    x0 = min(s["bbox"][0] for s in span_list)
    y0 = min(s["bbox"][1] for s in span_list)
    x1 = max(s["bbox"][2] for s in span_list)
    y1 = max(s["bbox"][3] for s in span_list)
    return {"text": text, "bbox": (x0, y0, x1, y1)}


def _group_into_cells(spans: list) -> list[dict]:
    """
    Groups spans into 2D "cells": first bucket into visual lines by
    y0, then split each line into separate cells wherever there's a
    big horizontal gap (so two headers sitting on the same row, like
    "Services that are covered for you" ... "What you pay", don't get
    concatenated into one string). Finally, chain cells across
    consecutive lines when they vertically stack in the same column,
    so a header that WRAPS onto a second line (e.g. "What you must pay
    when" / "you get these services") gets reassembled into one cell
    instead of being read as two unrelated fragments.

    This exists because header_detect previously required a SINGLE
    span's text to exactly equal the header phrase. Some PDFs wrap a
    header phrase like "What you must pay when you get these services"
    across two lines, so no single line's text ever matched -- silently
    making every page look non-tabular. table_detect.py never had this
    problem because find_tables() hands back whole assembled cell text,
    not raw spans/lines.
    """
    non_empty = [s for s in spans if s.get("text", "").strip()]
    sorted_spans = sorted(non_empty, key=lambda s: (s["bbox"][1], s["bbox"][0]))

    # Step 1: bucket into lines by y0 proximity.
    lines = []
    current = []
    current_y0 = None
    for span in sorted_spans:
        y0 = span["bbox"][1]
        if current and abs(y0 - current_y0) > LINE_Y_TOLERANCE:
            lines.append(current)
            current = []
            current_y0 = None
        current.append(span)
        current_y0 = y0 if current_y0 is None else current_y0
    if current:
        lines.append(current)

    # Step 2: split each line into cells at big x-gaps.
    line_cells = []  # list of lists-of-cells, one list per line, top to bottom
    for line_spans in lines:
        line_spans_sorted = sorted(line_spans, key=lambda s: s["bbox"][0])
        cells = []
        cell_spans = [line_spans_sorted[0]]
        for prev, nxt in zip(line_spans_sorted, line_spans_sorted[1:]):
            gap = nxt["bbox"][0] - prev["bbox"][2]
            if gap > CELL_X_GAP:
                cells.append(cell_spans)
                cell_spans = []
            cell_spans.append(nxt)
        cells.append(cell_spans)
        line_cells.append([_build_cell(c) for c in cells])

    # Step 3: chain cells across consecutive lines when they stack in
    # the same column (vertically close + x-overlapping).
    merged_flags = [[False] * len(cells) for cells in line_cells]
    regions = []
    for li, cells in enumerate(line_cells):
        for ci, cell in enumerate(cells):
            if merged_flags[li][ci]:
                continue
            chain_text = [cell["text"]]
            bbox = list(cell["bbox"])
            cur_bbox = cell["bbox"]
            for lj in range(li + 1, min(li + MAX_CHAIN_LINES, len(line_cells))):
                joined_so_far = " ".join(chain_text)
                if LEFT_HEADER_RE.match(joined_so_far) or RIGHT_HEADER_RE.match(joined_so_far):
                    break  # already a complete header match; don't consume more lines
                found = None
                for cj, cand in enumerate(line_cells[lj]):
                    if merged_flags[lj][cj]:
                        continue
                    y_gap = cand["bbox"][1] - cur_bbox[3]
                    if y_gap < WRAP_Y_GAP_MIN or y_gap > WRAP_Y_GAP_MAX:
                        continue
                    if _x_overlap_fraction(cur_bbox, cand["bbox"]) < WRAP_X_OVERLAP_MIN_FRACTION:
                        continue
                    found = (cj, cand)
                    break
                if found is None:
                    break
                cj, cand = found
                merged_flags[lj][cj] = True
                chain_text.append(cand["text"])
                bbox[0] = min(bbox[0], cand["bbox"][0])
                bbox[1] = min(bbox[1], cand["bbox"][1])
                bbox[2] = max(bbox[2], cand["bbox"][2])
                bbox[3] = max(bbox[3], cand["bbox"][3])
                cur_bbox = cand["bbox"]
            regions.append({"text": " ".join(chain_text), "bbox": tuple(bbox)})

    return regions


def find_header_bottom_y(page_spans: list) -> float | None:
    """Return the bottom Y of the real table header row, or None if this
    page doesn't have one (e.g. a narrative/intro page)."""
    left_bbox = None
    right_bbox = None

    for region in _group_into_cells(page_spans):
        text = region["text"]
        if not text or CHROME_RE.match(text):
            continue
        if LEFT_HEADER_RE.match(text):
            left_bbox = region["bbox"]
        elif RIGHT_HEADER_RE.match(text):
            right_bbox = region["bbox"]

    if left_bbox is None or right_bbox is None:
        return None
    return max(left_bbox[3], right_bbox[3])


def debug_header_search(page_spans: list) -> dict:
    """Diagnostic: shows every candidate region considered (spans
    clustered into cells and chained across wrapped lines), and which
    (if any) matched the left/right header regexes. Use this when a
    page that SHOULD have a header isn't being detected as a table
    page."""
    candidates = []
    left_bbox = None
    right_bbox = None

    for region in _group_into_cells(page_spans):
        text = region["text"]
        if not text:
            continue
        is_chrome = bool(CHROME_RE.match(text))
        is_left = bool(LEFT_HEADER_RE.match(text)) if not is_chrome else False
        is_right = bool(RIGHT_HEADER_RE.match(text)) if not is_chrome else False
        if is_left:
            left_bbox = region["bbox"]
        if is_right:
            right_bbox = region["bbox"]
        candidates.append({
            "text": text,
            "is_chrome": is_chrome,
            "matched_left_header": is_left,
            "matched_right_header": is_right,
            "bbox": region["bbox"],
        })

    return {
        "candidates": candidates,
        "left_bbox": left_bbox,
        "right_bbox": right_bbox,
        "header_bottom_y": (
            max(left_bbox[3], right_bbox[3])
            if left_bbox is not None and right_bbox is not None
            else None
        ),
    }