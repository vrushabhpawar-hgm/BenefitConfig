"""shared/llm_caller.py - legacy import path; same collector/replay as shared.call_llm."""
from shared.call_llm import call_llm_agent as _base_call_llm_agent, QWEN_MODEL, DEFAULT_MODEL, r14_llm_url  # noqa: F401

_LLM_STATS = {
    "total_calls": 0,
    "prompt_tokens": 0,
    "completion_tokens": 0,
    "total_tokens": 0,
    "total_time_sec": 0.0,
}


def call_llm_agent(messages, *args, **kwargs):
    _LLM_STATS["total_calls"] += 1
    return _base_call_llm_agent(messages, *args, **kwargs)


def get_llm_stats():
    return dict(_LLM_STATS)


def reset_llm_stats():
    for k in _LLM_STATS:
        _LLM_STATS[k] = 0.0 if isinstance(_LLM_STATS[k], float) else 0
