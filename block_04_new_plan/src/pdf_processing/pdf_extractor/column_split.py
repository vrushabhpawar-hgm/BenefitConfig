"""
Infers where the left ("Covered Service") column ends and the right
("What you pay") column begins, using ONLY the actual positions of text
on the page -- determined dynamically from text layout coordinates.

Method: run a coverage sweep across the x-axis counting how many spans'
horizontal extent (x0 -> x1) touch each point, then find the widest
region where coverage is at or below a small outlier tolerance (not
strictly zero -- see GUTTER_OUTLIER_TOLERANCE). That region is the
column gutter; its midpoint is the split point.

An earlier version merged span intervals and required a STRICTLY empty
gap. That failed whenever a single wrapped body-text line ran 1-2pt
past its column's usual edge (common with justified text): that one
span would "bridge" the entire gutter, merging the whole page into one
interval and hiding the true split for every row on the page. Allowing
a small number of outlier spans to intrude without disqualifying the
gap fixes this while still requiring the region to be genuinely mostly
empty.
"""

from .config import GUTTER_OUTLIER_TOLERANCE, MIN_GUTTER_WIDTH


def merge_intervals(intervals: list[tuple[float, float]]) -> list[tuple[float, float]]:
    """Merge overlapping/touching (x0, x1) intervals into solid blocks.
    Kept for diagnostic use (debug_split) alongside the outlier-tolerant
    method actually used by infer_split_x."""
    merged = []
    for x0, x1 in sorted(intervals):
        if merged and x0 <= merged[-1][1]:
            merged[-1] = (merged[-1][0], max(merged[-1][1], x1))
        else:
            merged.append((x0, x1))
    return merged


def widest_gap(merged: list[tuple[float, float]]) -> tuple[float, float] | None:
    """Return (gap_width, gap_midpoint) for the widest gap between
    consecutive merged intervals, or None if there's <2 intervals."""
    if len(merged) < 2:
        return None
    best_gap = -1.0
    best_split = None
    for (_, prev_x1), (next_x0, _) in zip(merged, merged[1:]):
        gap = next_x0 - prev_x1
        if gap > best_gap:
            best_gap = gap
            best_split = (prev_x1 + next_x0) / 2.0
    return best_gap, best_split


def _coverage_segments(intervals: list[tuple[float, float]]) -> list[tuple[float, float, int]]:
    """
    Sweep across the x-axis and return a list of (seg_x0, seg_x1,
    coverage_count) segments, where coverage_count is how many input
    intervals touch that segment. Adjacent segments with equal coverage
    are merged.
    """
    if not intervals:
        return []

    boundaries = sorted(set(x for x0, x1 in intervals for x in (x0, x1)))
    if len(boundaries) < 2:
        return []

    raw_segments = []
    for seg_x0, seg_x1 in zip(boundaries, boundaries[1:]):
        mid = (seg_x0 + seg_x1) / 2.0
        count = sum(1 for x0, x1 in intervals if x0 <= mid <= x1)
        raw_segments.append((seg_x0, seg_x1, count))

    merged = []
    for seg in raw_segments:
        if merged and merged[-1][2] == seg[2]:
            merged[-1] = (merged[-1][0], seg[1], seg[2])
        else:
            merged.append(seg)
    return merged


def widest_low_coverage_gap(
    intervals: list[tuple[float, float]], outlier_tolerance: int = GUTTER_OUTLIER_TOLERANCE
) -> tuple[float, float] | None:
    """
    Return (gap_width, gap_midpoint) for the widest contiguous x-region
    whose span coverage count is <= outlier_tolerance, or None if the
    intervals span fewer than 2 boundaries.
    """
    segments = _coverage_segments(intervals)
    if not segments:
        return None

    best_width = -1.0
    best_split = None
    run_start = None
    run_end = None

    def flush_run():
        nonlocal best_width, best_split
        if run_start is None:
            return
        width = run_end - run_start
        if width > best_width:
            best_width = width
            best_split = (run_start + run_end) / 2.0

    for seg_x0, seg_x1, count in segments:
        if count <= outlier_tolerance:
            if run_start is None:
                run_start = seg_x0
            run_end = seg_x1
        else:
            flush_run()
            run_start = None
            run_end = None
    flush_run()

    if best_split is None:
        return None
    return best_width, best_split


def infer_split_x(spans: list, min_gutter_width: float = MIN_GUTTER_WIDTH) -> float | None:
    """
    Infer the column split x-coordinate from where text actually sits
    on THIS set of spans.

    Returns None if no gutter of at least `min_gutter_width` points is
    found (e.g. the page is genuinely single-column, or every span
    overlaps horizontally), so the caller can fall back to a
    previously-known split rather than guessing.
    """
    if not spans:
        return None

    intervals = [(s["bbox"][0], s["bbox"][2]) for s in spans]
    overall_x0 = min(x0 for x0, _ in intervals)
    overall_x1 = max(x1 for _, x1 in intervals)

    def valid(split_x, gap_width):
        return gap_width >= min_gutter_width and overall_x0 < split_x < overall_x1

    # 1) Prefer a genuinely empty (zero-coverage) gutter -- the normal,
    #    unambiguous case.
    strict_result = widest_gap(merge_intervals(intervals))
    if strict_result is not None:
        gap_width, split_x = strict_result
        if valid(split_x, gap_width):
            return split_x

    # 2) Fall back to an outlier-tolerant gutter (allows up to
    #    GUTTER_OUTLIER_TOLERANCE spans to intrude) ONLY if no strict
    #    gutter was usable -- e.g. one wrapped line bridged the true
    #    gutter for the whole page. Rank candidates by how few outlier
    #    spans intrude first, then by width, so a narrow-but-truly-empty
    #    region is never beaten by a wider region near the page's outer
    #    margin that merely has sparse coverage.
    segments = _coverage_segments(intervals)
    candidates = []
    run_start = run_end = run_count = None
    for seg_x0, seg_x1, count in segments:
        if count <= GUTTER_OUTLIER_TOLERANCE:
            if run_start is None:
                run_start, run_count = seg_x0, count
            else:
                run_count = max(run_count, count)
            run_end = seg_x1
        else:
            if run_start is not None:
                candidates.append((run_start, run_end, run_count))
            run_start = run_end = run_count = None
    if run_start is not None:
        candidates.append((run_start, run_end, run_count))

    candidates.sort(key=lambda c: (c[2], -(c[1] - c[0])))  # fewest outliers, then widest
    for run_start, run_end, _count in candidates:
        split_x = (run_start + run_end) / 2.0
        gap_width = run_end - run_start
        if valid(split_x, gap_width):
            return split_x

    return None


def split_spans(spans: list, split_x: float) -> tuple[list, list]:
    """Partition spans into (left, right) using the given split x."""
    left, right = [], []
    for span in spans:
        if span["bbox"][0] >= split_x:
            right.append(span)
        else:
            left.append(span)
    return left, right


def debug_split(spans: list) -> dict:
    """Diagnostic: shows the merged ink intervals (strict, no outlier
    tolerance) AND the outlier-tolerant low-coverage gaps actually used
    by infer_split_x, ranked widest-first. Use this when a page is
    splitting at the wrong point, to see what gaps were actually
    available to choose from."""
    intervals = [(s["bbox"][0], s["bbox"][2]) for s in spans]
    merged = merge_intervals(intervals)
    strict_gaps = []
    for (_, prev_x1), (next_x0, _) in zip(merged, merged[1:]):
        strict_gaps.append({"gap_width": next_x0 - prev_x1, "midpoint": (prev_x1 + next_x0) / 2.0})
    strict_gaps.sort(key=lambda g: -g["gap_width"])

    segments = _coverage_segments(intervals)
    tolerant_gaps = []
    for seg_x0, seg_x1, count in segments:
        if count <= GUTTER_OUTLIER_TOLERANCE:
            tolerant_gaps.append({
                "gap_width": seg_x1 - seg_x0,
                "midpoint": (seg_x0 + seg_x1) / 2.0,
                "outlier_span_count": count,
            })
    tolerant_gaps.sort(key=lambda g: -g["gap_width"])

    return {
        "merged_intervals": merged,
        "gaps_widest_first": tolerant_gaps or strict_gaps,
        "strict_gaps_widest_first": strict_gaps,
        "chosen_split_x": infer_split_x(spans),
    }