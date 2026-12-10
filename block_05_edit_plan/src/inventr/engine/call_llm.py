"""
call_llm.py
===========
Inventr LLM caller interface for Benefit Grid Reconciliation.
Routes calls to shared.llm_caller.call_llm_agent with robust retry and error handling.
"""

import os
import sys
import json
import logging
from typing import Tuple, Optional, Any, Dict

# Ensure stdout Unicode safety on Windows
if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

from shared.llm_caller import call_llm_agent, QWEN_MODEL, r14_llm_url

__all__ = ["call_llm_agent", "QWEN_MODEL", "r14_llm_url"]
