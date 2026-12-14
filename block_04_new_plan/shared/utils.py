"""shared/utils.py - small helpers (was missing; used by processor_anoc)."""
import json
import re


def parse_json_response(text):
    """Model reply text -> dict/list. Strips ```json fences; falls back to the
    first {...} or [...] block; returns {} when nothing parses."""
    if isinstance(text, (dict, list)):
        return text
    s = str(text or "").strip()
    s = re.sub(r"^```(?:json)?\s*|\s*```$", "", s, flags=re.I).strip()
    try:
        return json.loads(s)
    except Exception:
        pass
    for pat in (r"\{.*\}", r"\[.*\]"):
        m = re.search(pat, s, flags=re.S)
        if m:
            try:
                return json.loads(m.group(0))
            except Exception:
                continue
    return {}
