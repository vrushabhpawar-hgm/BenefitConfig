"""
shared/service_resilience.py
============================
Self-contained health checking, cooloff/backoff, and transient-failure
detection for external services (the single LLM block / vLLM endpoint and
HealthAxis REST/GraphQL/Identity endpoints) so tickets never drop mid-flight.
"""

from __future__ import annotations

import logging
import os
import time
from typing import Callable, Iterable, List, Optional, Sequence, Tuple

import requests
import urllib3

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

logger = logging.getLogger("shared.service_resilience")

_DEFAULT_LLM_CHAT_URL = "http://ec2-52-15-237-141.us-east-2.compute.amazonaws.com:8000/v1/chat/completions"
_DEFAULT_LLM_COOLOFFS: Tuple[float, ...] = (10.0, 20.0, 40.0)
_DEFAULT_API_COOLOFFS: Tuple[float, ...] = (5.0, 15.0, 30.0)
_TRANSIENT_HTTP_STATUSES = (429, 500, 502, 503, 504)
_HEALTH_CACHE: dict[str, Tuple[float, bool, str]] = {}


class TransientServiceUnavailable(RuntimeError):
    """Raised when LLM or HealthAxis remains unreachable after health checks and cooloff retries."""

    def __init__(self, service: str, detail: str):
        self.service = service
        self.detail = detail
        super().__init__(f"{service} temporarily unavailable: {detail}")


def _emit(log_fn: Optional[Callable[[str], None]], level: str, msg: str) -> None:
    if callable(log_fn):
        try:
            log_fn(msg)
            return
        except Exception:
            pass
    getattr(logger, level, logger.info)(msg)


def parse_cooloffs(env_name: str, default: Sequence[float]) -> Tuple[float, ...]:
    raw = (os.environ.get(env_name) or "").strip()
    if not raw:
        return tuple(float(x) for x in default)
    vals: List[float] = []
    for part in raw.split(","):
        part = part.strip()
        if not part:
            continue
        try:
            v = float(part)
            if v >= 0:
                vals.append(v)
        except ValueError:
            continue
    return tuple(vals) if vals else tuple(float(x) for x in default)


def _health_check_enabled(env_name: str = "SERVICE_HEALTH_CHECK") -> bool:
    for key in (env_name, "SERVICE_HEALTH_CHECK"):
        val = (os.environ.get(key) or "").strip().lower()
        if val in ("0", "false", "no", "off"):
            return False
    return True


def llm_health_urls(explicit_urls: Optional[Iterable[str]] = None) -> List[str]:
    """Return ordered `/v1/models` health-probe URLs derived from configured LLM URLs."""
    seen: List[str] = []
    raw_candidates: List[str] = []
    if explicit_urls:
        raw_candidates.extend(str(u).strip() for u in explicit_urls if u)
    for key in ("LLM_HEALTH_URL", "VLLM_URL", "LLM_API_URL", "DEFAULT_LLM_URL"):
        v = (os.environ.get(key) or "").strip()
        if v:
            raw_candidates.append(v)
    if not raw_candidates:
        raw_candidates.append(_DEFAULT_LLM_CHAT_URL)

    for u in raw_candidates:
        if u.endswith("/chat/completions"):
            probe = u[: -len("/chat/completions")] + "/models"
        else:
            probe = u
        if probe and probe not in seen:
            seen.append(probe)
    return seen


def probe_endpoint_health(
    url: str,
    *,
    method: str = "GET",
    timeout: float = 5.0,
    verify: bool = False,
    expect_ok_under: int = 500,
) -> Tuple[bool, str]:
    """Probe an HTTP endpoint once. Any non-5xx / non-429 status confirms server reachability."""
    if not url:
        return False, "empty_url"
    try:
        resp = requests.request(method, url, timeout=timeout, verify=verify)
        if resp.status_code == 429 or resp.status_code >= expect_ok_under:
            return False, f"HTTP {resp.status_code} from {url}"
        return True, f"HTTP {resp.status_code}"
    except requests.exceptions.RequestException as exc:
        return False, f"{type(exc).__name__}: {exc}"


def wait_for_service_health(
    service_name: str,
    urls: Sequence[str],
    *,
    cooloffs: Optional[Sequence[float]] = None,
    env_cooloffs: str = "HEALTH_COOLOFF_SECONDS",
    default_cooloffs: Sequence[float] = _DEFAULT_LLM_COOLOFFS,
    cache_ttl: float = 30.0,
    force: bool = False,
    timeout: float = 5.0,
    verify: bool = False,
    log_fn: Optional[Callable[[str], None]] = None,
) -> Tuple[bool, str]:
    """Verify service reachability immediately; on failure, sleep exponential cooloffs and re-probe."""
    clean_urls = [u for u in (urls or ()) if u]
    if not clean_urls:
        return True, "no_urls_configured"

    cache_key = f"{service_name}|{'|'.join(clean_urls)}"
    now = time.monotonic()
    if not force and cache_ttl > 0 and cache_key in _HEALTH_CACHE:
        ts, ok, detail = _HEALTH_CACHE[cache_key]
        if ok and (now - ts) < cache_ttl:
            return True, detail

    waits = tuple(cooloffs) if cooloffs is not None else parse_cooloffs(env_cooloffs, default_cooloffs)
    last_detail = "unprobed"

    for attempt in range(len(waits) + 1):
        for u in clean_urls:
            ok, detail = probe_endpoint_health(u, timeout=timeout, verify=verify)
            last_detail = detail
            if ok:
                _HEALTH_CACHE[cache_key] = (time.monotonic(), True, detail)
                if attempt > 0:
                    _emit(log_fn, "info", f"[HEALTH_CHECK][{service_name}] Recovered after cooloff ({detail})")
                return True, detail
        if attempt < len(waits):
            delay = waits[attempt]
            _emit(
                log_fn,
                "warning",
                f"[HEALTH_CHECK][{service_name}] Unavailable ({last_detail}); cooling off {delay:.1f}s "
                f"(retry {attempt + 1}/{len(waits)})...",
            )
            if delay > 0:
                time.sleep(delay)

    _HEALTH_CACHE.pop(cache_key, None)
    _emit(log_fn, "error", f"[HEALTH_CHECK][{service_name}] Still unavailable after cooloffs: {last_detail}")
    return False, last_detail


def wait_for_llm_health(
    *,
    explicit_urls: Optional[Iterable[str]] = None,
    force: bool = False,
    log_fn: Optional[Callable[[str], None]] = None,
) -> Tuple[bool, str]:
    """Check health of the single LLM server endpoint (with cooloff if unavailable)."""
    if not _health_check_enabled("LLM_HEALTH_CHECK"):
        return True, "disabled"
    return wait_for_service_health(
        "LLM",
        llm_health_urls(explicit_urls),
        env_cooloffs="LLM_COOLOFF_SECONDS",
        default_cooloffs=_DEFAULT_LLM_COOLOFFS,
        force=force,
        verify=False,
        log_fn=log_fn,
    )


def wait_for_healthaxis_health(
    urls: Sequence[str],
    *,
    force: bool = False,
    verify: bool = False,
    log_fn: Optional[Callable[[str], None]] = None,
) -> Tuple[bool, str]:
    """Check health of HealthAxis REST/GraphQL/Identity endpoints (with cooloff if down)."""
    if not _health_check_enabled("API_HEALTH_CHECK"):
        return True, "disabled"
    return wait_for_service_health(
        "HealthAxis_API",
        urls,
        env_cooloffs="API_COOLOFF_SECONDS",
        default_cooloffs=_DEFAULT_API_COOLOFFS,
        force=force,
        verify=verify,
        log_fn=log_fn,
    )


def request_with_cooloff(
    method: str,
    url: str,
    *,
    service_name: str = "HealthAxis_API",
    cooloffs: Optional[Sequence[float]] = None,
    retry_statuses: Sequence[int] = _TRANSIENT_HTTP_STATUSES,
    log_fn: Optional[Callable[[str], None]] = None,
    **kwargs,
) -> requests.Response:
    """Execute HTTP request with cooloff retries on network errors, 429, or 5xx responses."""
    waits = tuple(cooloffs) if cooloffs is not None else parse_cooloffs("API_COOLOFF_SECONDS", _DEFAULT_API_COOLOFFS)
    max_attempts = 1 + len(waits)
    last_exc: Optional[Exception] = None
    last_resp: Optional[requests.Response] = None

    for attempt in range(max_attempts):
        try:
            resp = requests.request(method, url, **kwargs)
            last_resp = resp
            if resp.status_code not in retry_statuses:
                return resp
            detail = f"HTTP {resp.status_code}: {(resp.text or '')[:200]}"
        except requests.exceptions.RequestException as exc:
            last_exc = exc
            detail = f"{type(exc).__name__}: {exc}"

        if attempt < len(waits):
            delay = waits[attempt]
            _emit(
                log_fn,
                "warning",
                f"[API_RETRY][{service_name}] {method.upper()} {url} failed ({detail}); "
                f"cooling off {delay:.1f}s (attempt {attempt + 1}/{max_attempts})...",
            )
            if delay > 0:
                time.sleep(delay)
        else:
            if last_resp is not None and last_resp.status_code in retry_statuses:
                raise TransientServiceUnavailable(service_name, f"HTTP {last_resp.status_code} at {url}")
            raise TransientServiceUnavailable(service_name, str(last_exc or detail))

    if last_resp is not None:
        return last_resp
    raise TransientServiceUnavailable(service_name, str(last_exc or "request_failed"))


def is_transient_error(exc_or_msg: object) -> bool:
    """Return True if an exception or error string looks like a transient API/LLM outage."""
    if isinstance(exc_or_msg, (TransientServiceUnavailable, requests.exceptions.ConnectionError, requests.exceptions.Timeout)):
        return True
    s = str(exc_or_msg or "").lower()
    markers = (
        "temporarily unavailable",
        "vllm error",
        "connectionerror",
        "connection refused",
        "read timed out",
        "connect timeout",
        "timed out",
        "http 429",
        "http 500",
        "http 502",
        "http 503",
        "http 504",
        "502 bad gateway",
        "503 service unavailable",
        "504 gateway",
        "remotedisconnected",
    )
    return any(m in s for m in markers)
