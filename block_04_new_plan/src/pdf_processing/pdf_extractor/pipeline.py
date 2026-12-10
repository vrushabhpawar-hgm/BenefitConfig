"""
Top-level orchestrator. This is the only file that needs to know about
ALL the other modules -- everything else only knows about config.py and
maybe one neighbor. If the final CSV is wrong, first figure out which
STAGE is wrong (use the per-page debug helper below), then go debug
that one module in isolation.
"""

import os

import fitz  # PyMuPDF
import pandas as pd

from .align import align_blocks_by_y_position
from .blocks import group_spans_into_blocks
from .extract_spans import extract_page_spans
from .page_logic import process_page


def process_single_page(page, page_num: int, carry_split_x: float | None):
    """Run the full pipeline for one page. Returns (page_rows, new_carry_split_x)."""
    page_spans = extract_page_spans(page, page_num)

    left_spans, right_spans, split_x, is_table_page = process_page(page_spans, carry_split_x)
    new_carry = split_x if (is_table_page and split_x is not None) else carry_split_x

    left_spans = sorted(left_spans, key=lambda s: s["y0"])
    right_spans = sorted(right_spans, key=lambda s: s["y0"])

    left_blocks = group_spans_into_blocks(left_spans)
    right_blocks = group_spans_into_blocks(right_spans)

    if is_table_page:
        page_rows = align_blocks_by_y_position(left_blocks, right_blocks)
    else:
        # Narrative / boilerplate page: keep paragraphs whole, no
        # fabricated cost column.
        page_rows = [
            {"covered_services": b["text"], "what_you_pay": ""}
            for b in left_blocks
        ]

    for row in page_rows:
        row["page"] = page_num
        row["is_table_row"] = is_table_page

    return page_rows, new_carry


def pdf_to_paired_benefits_dataframe(pdf_path: str, start_page: int = 1, end_page: int | None = None) -> pd.DataFrame:
    if not os.path.exists(pdf_path):
        raise FileNotFoundError(f"PDF file not found at: {pdf_path}")

    doc = fitz.open(pdf_path)
    total_doc_pages = len(doc)

    start_idx = max(0, start_page - 1)
    end_idx = min(total_doc_pages, end_page) if end_page is not None else total_doc_pages

    all_rows = []
    carry_split_x = None

    for page_idx in range(start_idx, end_idx):
        page_num = page_idx + 1
        page = doc[page_idx]

        page_rows, carry_split_x = process_single_page(page, page_num, carry_split_x)
        all_rows.extend(page_rows)

    if not all_rows:
        return pd.DataFrame(columns=["page", "covered_services", "what_you_pay", "is_table_row"])

    df = pd.DataFrame(all_rows)
    return df[["page", "covered_services", "what_you_pay", "is_table_row"]]


def debug_page(pdf_path: str, page_num: int) -> dict:
    """
    Run the pipeline for a SINGLE page and return every intermediate
    artifact (raw spans, header detection result, chosen split, column
    spans, blocks, final rows) so you can inspect exactly where a given
    page goes wrong without re-running the whole document.

    Usage:
        from pdf_extractor.pipeline import debug_page
        info = debug_page("plan.pdf", 52)
        info["header_debug"]        # header detection details
        info["split_debug"]         # column gutter candidates
        info["left_blocks"]         # grouped left-column paragraphs
        info["right_blocks"]        # grouped right-column paragraphs
        info["rows"]                # final aligned rows for this page
    """
    from .column_split import debug_split
    from .header_detect import debug_header_search
    from .page_logic import strip_chrome

    doc = fitz.open(pdf_path)
    page = doc[page_num - 1]
    page_spans = extract_page_spans(page, page_num)
    body_spans = strip_chrome(page_spans)

    header_debug = debug_header_search(body_spans)
    header_bottom_y = header_debug["header_bottom_y"]

    table_spans = (
        [s for s in body_spans if s["bbox"][1] > header_bottom_y]
        if header_bottom_y is not None
        else []
    )
    split_debug = debug_split(table_spans) if table_spans else None

    left_spans, right_spans, split_x, is_table_page = process_page(page_spans, None)
    left_spans = sorted(left_spans, key=lambda s: s["y0"])
    right_spans = sorted(right_spans, key=lambda s: s["y0"])
    left_blocks = group_spans_into_blocks(left_spans)
    right_blocks = group_spans_into_blocks(right_spans)
    rows = (
        align_blocks_by_y_position(left_blocks, right_blocks)
        if is_table_page
        else [{"covered_services": b["text"], "what_you_pay": ""} for b in left_blocks]
    )

    return {
        "page_num": page_num,
        "raw_span_count": len(page_spans),
        "body_span_count": len(body_spans),
        "header_debug": header_debug,
        "split_debug": split_debug,
        "chosen_split_x": split_x,
        "is_table_page": is_table_page,
        "left_span_count": len(left_spans),
        "right_span_count": len(right_spans),
        "left_blocks": left_blocks,
        "right_blocks": right_blocks,
        "rows": rows,
    }
