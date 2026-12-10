"""
shared/call_llm.py  -  prompt collector / answer replay (NO inference, NO queues)

The LLM runs in the separate LLM block. This block never calls a model. Every
place in the code that used to call ``call_llm_agent(messages)`` now goes
through here and does one of two things:

  * the answer is already known (it came back from the LLM block on an earlier
    round)                      -> return it, exactly as the old call would have
  * the answer is not known yet -> remember the prompt as *pending* and return
    ``(None, None)``; main.py sends all pending prompts to the LLM block as a
    step flow and runs the block again when the answers come back

Rounds repeat until a run needs no new answer; only that final run may write to
HealthAxis (see install_write_guards). A prompt is identified by a hash of its
messages, so runs must build identical prompts - non-deterministic prompts
would never converge and the round limit turns that into an error.
"""

import functools
import hashlib
import json
import sys
import types

QWEN_MODEL = "llm-block"      # kept for legacy imports; the LLM block picks the model
DEFAULT_MODEL = QWEN_MODEL
r14_llm_url = None

# One state object even if this file is imported under several names
# (shared.call_llm, call_llm, ...).
_S = sys.modules.setdefault(
    "__llm_loop_state__",
    types.SimpleNamespace(cache={}, pending={}, final=False, guarded=False),
)


class LLMPending(Exception):
    """Final run hit a prompt without an answer: refuse to continue (nothing is written)."""


class WriteBlocked(BaseException):
    """A live write was attempted before all LLM answers were in.

    BaseException on purpose: the block's own ``except Exception`` handlers
    around live calls must not swallow it.
    """


def request_key(messages) -> str:
    norm = [[m.get("role", ""), m.get("content", "")] for m in messages]
    return hashlib.sha256(json.dumps(norm, sort_keys=True, ensure_ascii=False).encode("utf-8")).hexdigest()[:20]


def begin_pass(cache: dict, final: bool) -> None:
    _S.cache = dict(cache or {})
    _S.pending = {}
    _S.final = bool(final)


def pending() -> dict:
    return dict(_S.pending)


def _parse(raw):
    if not isinstance(raw, str):
        return raw
    import re
    text = raw.strip()
    text = re.sub(r"<think>.*?</think>", "", text, flags=re.DOTALL | re.IGNORECASE).strip()
    text = re.sub(r"<\|thought\|>.*?<\|/thought\|>", "", text, flags=re.DOTALL | re.IGNORECASE).strip()
    if text.startswith("```"):
        lines = text.splitlines()
        text = "\n".join(lines[1:-1] if lines[-1].strip() == "```" else lines[1:])
        if text.lower().startswith("json"):
            text = text[4:]
    text = text.strip()
    try:
        return json.loads(text)
    except Exception:
        m = re.search(r"(\{.*\}|\[.*\])", text, flags=re.DOTALL)
        if m:
            try:
                return json.loads(m.group(1))
            except Exception:
                pass
        return None


def call_llm_agent(messages, *args, **kwargs):
    """Same shape as the old call: returns (parsed_json_or_None, raw_text_or_None)."""
    if isinstance(messages, str):
        messages = [{"role": "user", "content": messages}]
    messages = list(messages or [])
    key = request_key(messages)
    if key in _S.cache:
        raw = _S.cache[key]
        raw = raw if isinstance(raw, str) else json.dumps(raw)
        return _parse(raw), raw
    if _S.final:
        raise LLMPending(f"no LLM answer for prompt {key} in the final run")
    _S.pending[key] = {"messages": messages, "temperature": kwargs.get("temperature", 0.0)}
    return None, None


# -- Live-write guard -------------------------------------------------------

def _guard(fn):
    @functools.wraps(fn)
    def wrapper(*a, **kw):
        if not _S.final:
            raise WriteBlocked(getattr(fn, "__qualname__", str(fn)))
        return fn(*a, **kw)
    wrapper.__wrapped_guard__ = True
    return wrapper


def install_write_guards() -> None:
    """Wrap every live HealthAxis write so it only runs in the final run."""
    if _S.guarded:
        return
    for modname in ("shared.healthaxis_gateway", "healthaxis_gateway"):
        try:
            mod = __import__(modname, fromlist=["x"])
        except Exception:
            continue
        cls = getattr(mod, "HealthAxisExecutionClient", None)
        for name in dir(cls) if cls else []:
            fn = getattr(cls, name)
            if name.startswith("execute_") and callable(fn) and not getattr(fn, "__wrapped_guard__", False):
                setattr(cls, name, _guard(fn))
    for modname in ("shared.call_api", "call_api"):
        try:
            mod = __import__(modname, fromlist=["x"])
        except Exception:
            continue
        for name in ("save_benefit_plan", "create_benefit_index_graphql"):
            fn = getattr(mod, name, None)
            if callable(fn) and not getattr(fn, "__wrapped_guard__", False):
                setattr(mod, name, _guard(fn))
    _S.guarded = True
