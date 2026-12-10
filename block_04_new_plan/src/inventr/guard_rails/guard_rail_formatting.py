"""
guard_rail_formatting.py
========================
Sanitizes and formats guard rail strings for flow definitions and LLM prompts.
"""

import re


def format_guard_rail(text: str) -> str:
    """Normalize text into clean single-line guard rail statement."""
    if not text:
        return ""
    cleaned = " ".join(str(text).split()).strip()
    # Ensure capitalization and period termination
    if cleaned and not cleaned[0].isupper():
        cleaned = cleaned[0].upper() + cleaned[1:]
    if cleaned and not cleaned.endswith("."):
        cleaned += "."
    return cleaned
