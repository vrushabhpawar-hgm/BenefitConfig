"""
Groups single-line spans (already split into a left or right column)
into complete text paragraphs ("blocks"), and renders each block's text
with __bold__ markup.
"""

from .config import BLOCK_START_PREFIXES, BULLET_CHARS, LINE_GAP_MULTIPLIER, MIN_BOLD_HEADING_CHARS


def _looks_like_heading_start(text: str) -> bool:
    """True if `text` has enough alphanumeric content to plausibly be
    the start of a bold heading, rather than a stray bold punctuation
    glyph (e.g. a lone "," or "®" that happened to render bold)."""
    alnum_count = sum(1 for ch in text if ch.isalnum())
    return alnum_count >= MIN_BOLD_HEADING_CHARS


def starts_new_block(span: dict, last_y0: float | None, last_size: float | None, last_bold: bool | None) -> bool:
    """
    A new block starts when:
      - the vertical gap to the previous line is large relative to font
        size (paragraph break), OR
      - the line is a bullet point (various bullet glyphs used in this
        PDF, not just plain ASCII "•"), OR
      - the line starts a new "In Network:" / "In-Network:" cost block
        or a numbered/dashed list item, OR
      - the line transitions from non-bold to bold. Service-name
        headings are bold and often sit right under the previous
        paragraph with only a normal line-height gap, so without this
        check they'd get appended onto the end of the prior row's text
        instead of starting their own row.
    """
    if last_y0 is None:
        return False

    y0 = span["y0"]
    text = span["raw_text"]
    font_size = span.get("size", 10.0)
    ref_size = last_size or font_size
    gap_threshold = ref_size * LINE_GAP_MULTIPLIER
    bold = span.get("is_bold", False)

    gap = y0 - last_y0
    if gap > gap_threshold:
        return True
    if text.startswith(BULLET_CHARS) or text.startswith(BLOCK_START_PREFIXES):
        return True
    if bold and not last_bold and _looks_like_heading_start(text):
        return True
    return False


def group_spans_into_blocks(spans: list) -> list[dict]:
    """Groups single line spans into complete text paragraphs."""
    if not spans:
        return []

    blocks = []
    current_block = []
    last_y0 = None
    last_size = None
    last_bold = None

    for span in spans:
        if starts_new_block(span, last_y0, last_size, last_bold) and current_block:
            blocks.append(build_block_data(current_block))
            current_block = []

        current_block.append(span)
        last_y0 = span["y0"]
        last_size = span.get("size", 10.0)
        last_bold = span.get("is_bold", False)

    if current_block:
        blocks.append(build_block_data(current_block))

    return blocks


def build_block_data(span_list: list) -> dict:
    """Collapse consecutive bold spans into a single __..__ run instead
    of wrapping each span on its own, so a heading made of multiple
    bold words (e.g. "Acupuncture", "for", "chronic", ...) comes out as
    one bolded phrase: "__Acupuncture for chronic__" rather than
    "__Acupuncture__ __for__ __chronic__ ..."."""
    parts = []
    bold_run = []

    def flush_bold_run():
        if bold_run:
            parts.append("__" + " ".join(bold_run) + "__")
            bold_run.clear()

    for s in span_list:
        text = s["raw_text"]
        if not text:
            continue
        if s.get("is_bold"):
            bold_run.append(text)
        else:
            flush_bold_run()
            parts.append(text)
    flush_bold_run()

    full_text = " ".join(parts)
    return {
        "text": full_text,
        "y0": span_list[0]["y0"],
        "y1": span_list[-1]["bbox"][3],
    }


def _starts_with_bold_heading(text: str) -> bool:
    """True if a block's rendered text opens with our __bold__ markup,
    i.e. it began with a service-name heading (see build_block_data)."""
    return text.lstrip().startswith("__")


def merge_blocks_by_heading(blocks: list[dict]) -> list[dict]:
    """
    Merges consecutive paragraph/bullet blocks into one block per
    service, so a whole benefit description -- heading, intro
    paragraph, and every bullet under it -- becomes a single row
    instead of one row per paragraph/bullet (most of which would
    otherwise carry an empty what_you_pay).

    A new group starts at each block whose text begins with our bold
    heading markup (__...__); every following block is appended to
    that group's text until the next bold-heading block starts a new
    one. The very first block always starts a group even if it isn't
    itself bold (e.g. a page that opens mid-paragraph, continuing a
    service from the previous page).
    """
    if not blocks:
        return []

    groups = []
    current = None

    for block in blocks:
        is_heading = _starts_with_bold_heading(block["text"])
        if is_heading or current is None:
            if current is not None:
                groups.append(current)
            current = {
                "text": block["text"],
                "y0": block["y0"],
                "y1": block["y1"],
            }
        else:
            current["text"] = current["text"] + " " + block["text"]
            current["y1"] = block["y1"]

    if current is not None:
        groups.append(current)

    return groups