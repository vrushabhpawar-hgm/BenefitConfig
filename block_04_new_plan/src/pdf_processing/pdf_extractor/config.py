"""
All tunable constants and regexes live here, in one place, so debugging
a specific stage never requires hunting through logic code to find the
knob that controls it.
"""

import re

# ----------------------------------------------------------------------
# Header cell detection ("Covered Service" / "What you pay").
# Must be EXACT matches on a whole span's text, not substring matches --
# the running chapter title on every page reads "Chapter 4 Medical
# Benefits Chart (what's covered and what you pay)" which contains the
# substring "what you pay" and would be mis-detected as the real header
# if matched loosely.
# ----------------------------------------------------------------------
LEFT_HEADER_RE = re.compile(
    r"^("
    r"covered\s+service"
    r"|services?\s+that\s+are\s+covered(\s+for\s+you)?"
    r"|services?\s+(you\s+)?(may\s+)?receive"
    r"|services?\s+covered"
    r"|covered\s+services?\s+include"
    r"|benefit"
    r"|what\s+is\s+covered"
    r")$",
    re.IGNORECASE,
)
RIGHT_HEADER_RE = re.compile(
    r"^("
    r"what\s+you\s+pay"
    r"|what\s+you\s+must\s+pay(\s+when\s+you\s+get\s+these\s+services)?"
    r"|your\s+(cost|copay|coinsurance|cost.sharing|share)"
    r"|member\s+(cost|copay|coinsurance|cost.sharing)"
    r"|cost.sharing"
    r"|your\s+costs?"
    r"|amount\s+you\s+pay"
    r")$",
    re.IGNORECASE,
)

# Running page chrome to ignore entirely (repeats on every page: title
# bar, plan/year footer, bare page numbers).
CHROME_RE = re.compile(
    r"^(chapter\s+\d+.*medical\s+benefits\s+chart|"
    r"\d{4}\s+evidence\s+of\s+coverage.*|"
    r"\d+)$",
    re.IGNORECASE,
)

# Bullet glyphs used in this PDF (not just plain ASCII "•").
BULLET_CHARS = ("•", "\uf0b7", "\uf0a7", "o ")

# Prefixes that always start a new block even without a big vertical gap.
BLOCK_START_PREFIXES = ("1.", "2.", "3.", "4.", "5.", "-", "In-Network:", "In Network:")

# Minimum width (in PDF points) a horizontal gap must have to count as a
# real column gutter, rather than just normal word/character spacing.
MIN_GUTTER_WIDTH = 6.0

# Number of spans allowed to intrude into an otherwise-empty gutter
# region before it's disqualified as a gap. A wrapped body-text line
# can occasionally run 1-2pt past its column's usual right edge (e.g.
# due to justification); without this tolerance, that single outlier
# span "bridges" the entire gutter and the true column split is missed
# for the whole page.
GUTTER_OUTLIER_TOLERANCE = 1

# Multiplier applied to a line's font size to decide whether the gap to
# the previous line is a paragraph break.
LINE_GAP_MULTIPLIER = 1.45

# Y-tolerance (points) used when aligning a left-column block to a
# right-column block on the same table row.
ROW_Y_TOLERANCE = 15.0

# Minimum number of alphanumeric characters a bold span's text must have
# to count as the start of a new heading block. Without this, a lone
# punctuation glyph (e.g. a "," after a registered-trademark symbol)
# that happens to render with the bold flag set gets treated as the
# start of a new service-name heading, splitting an ordinary sentence
# in two mid-flow.
MIN_BOLD_HEADING_CHARS = 2

# Spans below this Y are considered footer chrome and dropped outright.
PAGE_BOTTOM_CUTOFF_Y = 750.0

# Spans above this Y on a non-table (narrative) page are considered
# header chrome and dropped.
NARRATIVE_TOP_CUTOFF_Y = 55.0