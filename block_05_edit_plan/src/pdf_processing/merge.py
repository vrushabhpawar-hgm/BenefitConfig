import re
import csv

# ---------------------------------------------------------------------------
# MERGING LOGIC
#
# Rule:
#   - A row starts a NEW service group when its `covered_services` cell begins
#     with bold markdown ("__...__" or "__**...__") AND the bold text does NOT
#     end with a colon ":".
#         e.g. "__Ambulance services__"                -> NEW service
#              "__**Acupuncture for chronic low back
#                 pain__ Covered services include:"     -> NEW service
#                 (the bold text itself is "Acupuncture...pain", no colon
#                  right after the bold close, so it's a new service)
#
#   - A row is a CONTINUATION of the current service (i.e. gets merged into
#     it) when either:
#       a) its covered_services cell is EMPTY, or
#       b) its covered_services cell starts with bold text that DOES end in
#          a colon just before/at the closing "__" (e.g. "__Note__:" style,
#          or a bold sub-label like "__Provider Requirements:__") -- these
#          are sub-headers *within* the same service, not a new service.
#       c) its covered_services cell has no leading bold markdown at all
#          (plain continuation text / bullet points).
#
#   - Once a new "bold, no colon" header is found, close out the previous
#     group and start a new one.
# ---------------------------------------------------------------------------

BOLD_RE = re.compile(r"^_{1,2}\*{0,2}(.+?)\*{0,2}_{1,2}")

# Generic / structural bold headers that are NOT actual services -- even
# though they're bold and have no trailing colon, they always belong to
# whatever service came immediately before them (e.g. "__Additional
# Benefits__" appearing under Vision care, or a stray "__Note__" /
# "__Important__" heading used as a callout rather than a new benefit).
NON_SERVICE_HEADERS = {
    "additional benefits",
    "note",
    "important",
    "eligible members are",
    "coverage begins",
    "prior authorization",
    "plan covers",
    "plan does not cover",
    "exceptions",
    "limitations",
    "in-network",
    "out-of-network",
    "network",
}

# Short, common connector/lead-in words. If the ENTIRE bold span is just one
# of these (case-insensitive), it's almost certainly stray/mis-applied bold
# formatting picked up during PDF extraction -- not a real service heading.
# e.g. "__and__ o The evaluation isn't related..." should merge into the
# previous service, not start a new one.
GENERIC_CONNECTOR_WORDS = {
    "and", "or", "if", "but", "so", "the", "a", "an", "to", "for",
    "note", "important", "also", "then", "when", "where",
}


def _looks_like_stray_bold(bold_text: str) -> bool:
    """
    Heuristic for bold spans that are extraction noise rather than a real
    service title: the whole bold run is a single very common word.
    Real service names are always multi-word descriptive phrases
    ("Ambulance services", "Chiropractic services", etc.), so a lone
    connector word is a strong signal this bold tag was misapplied.
    """
    words = bold_text.strip("*").strip().lower().split()
    return len(words) == 1 and words[0] in GENERIC_CONNECTOR_WORDS


def is_new_service_header(cell: str) -> bool:
    """
    Returns True if `cell` starts with bold markdown whose bold portion does
    NOT end with a colon -> signals the start of a brand-new service block.
    Generic structural headers (see NON_SERVICE_HEADERS) are excluded even
    though they match the bold/no-colon pattern -- they belong to the
    previous service instead.
    """
    cell = cell.strip()
    if not cell:
        return False

    m = BOLD_RE.match(cell)
    if not m:
        return False  # no bold at start -> continuation, not a new service

    bold_text = m.group(1).strip()

    # Bold text ending in ':' (or the char right after the closing __ is ':')
    # means it's a sub-header/note within the current service, NOT a new one.
    if bold_text.endswith(":"):
        return False

    # Also check the character immediately following the closing markdown
    # (covers cases like "__Note__:" where colon sits outside the bold run)
    after = cell[m.end():].lstrip()
    if after.startswith(":"):
        return False

    # Generic structural headers -> always fold into the previous service.
    if bold_text.strip("*").strip().lower() in NON_SERVICE_HEADERS:
        return False

    # Stray/mis-applied bold (extraction noise, e.g. "__and__") -> fold in.
    if _looks_like_stray_bold(bold_text):
        return False

    return True


def extract_bold_header(cell: str) -> str:
    """
    Returns just the bold-markup portion of a header cell as the service
    name, e.g. from
      "__**Acupuncture for chronic low back pain__ Covered services include:"
    returns
      "__**Acupuncture for chronic low back pain__"
    (trailing plain-text sentence is dropped from the name).
    """
    cell = cell.strip()
    m = BOLD_RE.match(cell)
    if not m:
        return cell
    return cell[: m.end()].strip()


CONTINUED_RE = re.compile(r"\s*\(continued\)\s*$", re.IGNORECASE)


def base_service_name(bold_text: str) -> str:
    """
    Normalizes a bold header's text for grouping purposes: strips a
    trailing "(continued)" marker so a header repeated later in the doc
    (e.g. "__Ambulance services__" ... later ...
    "__Ambulance services (continued)__") maps back to the SAME group.
    """
    name = BOLD_RE.match(bold_text.strip())
    inner = name.group(1).strip() if name else bold_text.strip()
    inner = CONTINUED_RE.sub("", inner).strip()
    return inner.lower()


def merge_rows(rows, service_col="covered_services", row_flag_col="is_table_row"):
    """
    rows: list of dicts (as read from csv.DictReader)
    Groups rows into services based on bold-header logic. A bold header
    whose base name (ignoring a trailing "(continued)") matches an
    already-seen service is merged back into that SAME group, even if
    other services' rows appeared in between.

    Returns a list of merged records, in first-seen order:
        {
          "service_name": <str>,                 # first bold header text seen for this service
          "rows": [ <original row dict>, ... ]    # all rows incl. every header occurrence
        }
    """
    groups = []                 # ordered list of group dicts
    key_to_group = {}           # base_name -> group dict, for continuation lookups
    current = None              # the group currently receiving plain/continuation rows

    for row in rows:
        cell = (row.get(service_col) or "").strip()

        if is_new_service_header(cell):
            key = base_service_name(cell)
            if key in key_to_group:
                # Same base service seen before (e.g. "... (continued)") ->
                # reopen and keep appending to that original group.
                current = key_to_group[key]
                current["rows"].append(row)
            else:
                # Brand-new service -> start a new group.
                current = {"service_name": extract_bold_header(cell), "rows": [row]}
                key_to_group[key] = current
                groups.append(current)
        else:
            # continuation (empty cell, colon-style bold sub-header, or
            # plain text) -> belongs to the currently open service
            if current is None:
                # edge case: file starts with a continuation row before any
                # header has been seen -> start an "unassigned" bucket
                current = {"service_name": "(unassigned)", "rows": [row]}
                key_to_group["(unassigned)"] = current
                groups.append(current)
            else:
                current["rows"].append(row)

    return groups


def flatten_group(group, service_col="covered_services", pay_col="what_you_pay"):
    """
    Collapses a group's rows into one merged record:
      - covered_services_full: all non-empty covered_services cells joined by newline
      - what_you_pay_full:     all non-empty what_you_pay cells joined by newline
    Using newlines instead of spaces preserves paragraph structure so the LLM
    can distinguish separate cost-sharing rules within the same service block.
    """
    svc_parts = [r.get(service_col, "").strip() for r in group["rows"] if r.get(service_col, "").strip()]
    pay_parts = [r.get(pay_col, "").strip() for r in group["rows"] if r.get(pay_col, "").strip()]
    return {
        "service_name": group["service_name"],
        "covered_services_full": "\n".join(svc_parts),
        "what_you_pay_full": "\n".join(pay_parts),
        "row_count": len(group["rows"]),
    }


def load_csv(path):
    with open(path, newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)  # comma-delimited
        return list(reader)


def main(in_path, out_path):
    rows = load_csv(in_path)
    groups = merge_rows(rows)
    flattened = [flatten_group(g) for g in groups]

    with open(out_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(
            f, fieldnames=["service_name", "covered_services_full", "what_you_pay_full", "row_count"]
        )
        writer.writeheader()
        for rec in flattened:
            writer.writerow(rec)

    print(f"Merged {len(rows)} raw rows into {len(flattened)} services -> {out_path}")


if __name__ == "__main__":
    import sys
    if len(sys.argv) > 2:
        in_path = sys.argv[1]
        out_path = sys.argv[2]
    else:
        # Fallback to defaults
        in_path = "data/intermediate/clean_chart_v2_12032025_Update_EOC-001_PY2026.pdf.csv"
        out_path = "data/intermediate/merged_servicesclean_chart_v2_12032025_Update_EOC-001_PY2026.pdf.csv"
    main(in_path, out_path)