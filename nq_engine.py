# =============================================================================
# nq_engine.py - shared nventr Code-block engine for the intent blocks
# (04 new plan, 05 edit plan, 07 contracts, 08 determinants).
#
# Runs block_NN_*/main.py unchanged, with a small in-memory "r14" that talks to
# nqube instead of r14 queues. Same job format as the Benefits Config block, so
# an LLM block can answer the prompts.
#
# Entry files at the repo root call:  nq_engine.run("block_05_edit_plan", "Edit Plan")
#
# One run = one pass:
#   nqube.input()  -> the routed ticket record (first pass)
#                     or: previous pass output of the same block + the LLM block reply
#   block 04 runs  -> it either needs a model answer, or it is finished
#   nqube.output() <- llm_needed = "yes": a job for the next LLM block
#                                         (system/prompts/guardrails/model_config)
#                     llm_needed = "no" : the finished result (block_status)
#
# Canvas chain (no loops):  Gate -> Block #1 -> Switch(llm_needed=yes)
#   -> LLM -> Block #2 (inputs: LLM reply AND Block #1) -> ...
#
# All pending prompts of a round go to the LLM block as one batch job.
# NO LIVE WRITES: IS_PROD/IS_UAT forced off, ENABLE_PLAN_WRITE / ENABLE_CRITERION_WRITE
# forced to 0 (blocks 05/08 default them to 1), HealthAxis credentials cleared.
# =============================================================================

import json
import os
import runpy
import sys
import tempfile
import traceback
import types
import zipfile

import nqube
import att_hydrate

HERE = os.path.dirname(os.path.abspath(__file__))
BLOCK_DIR = HERE      # set by run()
LABEL = "Block"       # set by run()

# --- settings the blocks read from the environment -------------------------------
os.environ["LLM_HEALTH_CHECK"] = "0"          # no model server to probe; the LLM block answers
os.environ.setdefault("MAX_LLM_ROUNDS", "8")   # canvas has a fixed number of passes

# Safety: nothing from the canvas may write to HealthAxis.
os.environ["ENABLE_PLAN_WRITE"] = "0"
os.environ["ENABLE_CRITERION_WRITE"] = "0"
for _k in ("HEALTHAXIS_SVC_AUTH", "SAP_SVC_AUTH", "HEALTHAXIS_GRAPHQL_TOKEN",
           "HEALTHAXIS_GRAPHQL_URL", "HEALTHAXIS_REST_URL"):
    os.environ.pop(_k, None)

# Dry run: blocks 07/08 build a HealthAxis client at start-up and refuse to run without
# tenant settings. Unless real ones are supplied, point every customer at an unreachable
# local address with dummy credentials, so reads fail fast and nothing real is contacted.
DRY_RUN = False
for _c in ("HH", "PPHP", "GHP", "SAP", "QCHP", "EMP", "ASPIRUS", "STANDARD", "DEFAULT"):
    if not os.environ.get(f"{_c}_BASE_URL") and not os.environ.get(f"{_c}_REST_URL"):
        DRY_RUN = True
    os.environ.setdefault(f"{_c}_CLIENT_ID", "dry-run")
    os.environ.setdefault(f"{_c}_CLIENT_SECRET", "dry-run")
    os.environ.setdefault(f"{_c}_BASE_URL", "http://127.0.0.1:9")


def log(msg):
    print(msg, flush=True)


# --- input: find the ticket record and (later passes) the LLM block reply --------
def as_record(v):
    """dict / JSON text / switch wrapper {"text": "<json>"} -> dict, else {}."""
    if isinstance(v, (bytes, bytearray)):
        v = bytes(v).decode("utf-8", "replace")
    if isinstance(v, str):
        try:
            v = json.loads(v)
        except Exception:
            return {}
    if isinstance(v, list) and v and isinstance(v[0], dict):
        v = v[0]
    if not isinstance(v, dict):
        return {}
    if "ticket" not in v and "ticket_id" not in v and isinstance(v.get("text"), str):
        inner = as_record(v["text"])
        if inner and ("ticket" in inner or "ticket_id" in inner):
            return inner
    return v


def is_ticket(d):
    return isinstance(d, dict) and (isinstance(d.get("ticket"), dict) or "ticket_id" in d)


def read_inputs():
    data = nqube.input() or {}
    items = data.get("inputs") or []
    if isinstance(items, dict):
        items = list(items.values())
    if not isinstance(items, list):
        items = [items]
    records = [as_record(x) for x in [data.get("text")] + items]
    records = [r for r in records if r]

    state, reply = None, None
    for r in records:
        if is_ticket(r):
            # prefer the record that carries the LLM loop (a previous pass of this block)
            if state is None or ("llm_loop" in r and "llm_loop" not in state):
                state = r
        elif reply is None and ("raw" in r or "text" in r):
            reply = r
    if state is None:
        raise ValueError("no ticket record in nqube.input(); connect the Gate "
                         "(first pass) or the previous pass of this block")
    state = dict(state)
    for k in ("preview", "truncated", "text"):
        state.pop(k, None)
    att_hydrate.hydrate(state, log)          # attachments arrive as links; fetch them now
    return state, reply


def attach_reply(state, reply):
    """Put the LLM block answers where block 04 expects them: response[i].output."""
    loop = state.get("llm_loop") or {}
    if not loop:
        return state
    if reply is None:
        state["error"] = "LLM reply missing: connect the LLM block to this pass"
        return state
    if reply.get("error"):
        state["error"] = reply.get("error")
        return state
    answers = reply.get("answers")
    if not isinstance(answers, list):
        raw = reply.get("raw")
        try:
            answers = json.loads(raw).get("answers") if isinstance(raw, str) else None
        except Exception:
            answers = None
    if not isinstance(answers, list):
        answers = [reply.get("raw") or {k: v for k, v in reply.items() if k != "text"}]
    state["response"] = [{"output": a} for a in answers]
    return state


# --- in-memory r14 for block 04 ---------------------------------------------------
class Captured:
    output = None
    llm_request = None
    feedback = None
    errors = []


def _read_enqueued(path):
    path = str(path)
    if zipfile.is_zipfile(path):
        with zipfile.ZipFile(path) as zf:
            name = next(n for n in zf.namelist() if n.lower().endswith(".json"))
            return json.loads(zf.read(name).decode("utf-8"))
    with open(path, "r", encoding="utf-8") as fh:
        return json.load(fh)


class _Logger:
    def log(self, message="", **_):
        log(message)

    def warn(self, message="", **_):
        log("WARN: " + str(message))

    def error(self, message="", **_):
        Captured.errors.append(str(message))
        log("ERROR: " + str(message))


class _InPort:
    def __init__(self, item):
        self._items = [item]

    def dequeue(self):
        return self._items.pop(0) if self._items else None


class _OutPort:
    def __init__(self, slot):
        self.slot = slot

    def enqueue(self, path, *_a, **_k):
        setattr(Captured, self.slot, _read_enqueued(path))


def install_r14(item):
    ports_out = {"Output": "output", "LLM_Request": "llm_request", "Router_Feedback": "feedback"}

    class _Block:
        logger = _Logger()

        @staticmethod
        def listKeys():
            return {"inputs": ["Input"], "outputs": list(ports_out)}

        @staticmethod
        def input(name):
            return _InPort(item)

        @staticmethod
        def output(name):
            if name not in ports_out:
                raise ValueError(name)
            return _OutPort(ports_out[name])

        @staticmethod
        def option(name):
            if name in ("IS_PROD", "IS_UAT"):
                return "false"                       # never live from the canvas
            try:
                params = nqube.params() or {}
            except Exception:
                params = {}
            if name in params:
                return str(params[name])
            val = os.environ.get(name)
            if val is None:
                raise KeyError(name)
            return val

    r14 = types.ModuleType("r14")
    r14.os = types.SimpleNamespace(pipeline=types.SimpleNamespace(block=_Block()))
    r14.use_queues = lambda *_a, **_k: None
    sys.modules["r14"] = r14


# --- output -----------------------------------------------------------------------
MAX_BATCH = int(os.environ.get("PROMPTS_PER_ROUND", "8"))


def batch_job(job):
    """The LLM block gives one reply per run, so the pending prompts (up to MAX_BATCH)
    are sent as ONE job and answered as {"answers": [...]}, in order. Prompts beyond
    MAX_BATCH are asked again on the next pass (their answers aren't cached yet)."""
    reqs = job.get("requests") or []
    loop = job.get("llm_loop") or {}
    keys = loop.get("step_keys") or []
    if len(reqs) > MAX_BATCH and isinstance(keys, list):
        log(f"{LABEL}: {len(reqs)} prompts pending, sending {MAX_BATCH} now")
        reqs, keys = reqs[:MAX_BATCH], keys[:MAX_BATCH]
        loop["step_keys"] = keys
    job["requests"] = reqs
    n = len(reqs)
    parts = [f"=== REQUEST {i + 1} of {n} ===\n{(r.get('prompts') or '').strip()}"
             for i, r in enumerate(reqs)]
    job["prompts"] = (
        f"There are {n} independent requests below. Answer each one on its own, exactly as it asks.\n"
        f'Reply with ONE JSON object: {{"answers": [<answer to request 1>, ..., <answer to request {n}>]}}\n'
        f"The answers list must have exactly {n} items, in order. Use null for an item you cannot answer.\n\n"
        + "\n\n".join(parts))
    rails = []
    for r in reqs:
        for g in r.get("guardrails") or []:
            if g not in rails:
                rails.append(g)
    job["guardrails"] = rails + [f'Return exactly one JSON object with an "answers" list of {n} items.']
    job["system"] = ("You answer batches of benefit-configuration requests. "
                     "Follow 'prompts' and 'guardrails'. Reply with only JSON.")
    job["llm_batch_size"] = n
    # The LLM block's prompt can simply be {{prompt}}: the instruction travels with the job.
    job["prompt"] = (
        'The input is a JSON job from a benefits-configuration pipeline. Follow its "system" '
        'field as your instructions, obey its "guardrails" field, and answer its "prompts" '
        'field. Return ONE JSON object only, no prose and no markdown: an object with an '
        f'"answers" list of {n} items, one per request, in order (null for any you cannot answer).'
    )
    return job


def save_files(doc):
    """Hand every produced file (grid workbook, staged payloads) to nventr before the
    container goes away. Paths can sit anywhere in the result, e.g.
    block_results.new_plan.updated_benefit_grid_file."""
    found = []

    def walk(o):
        if isinstance(o, dict):
            for v in o.values():
                walk(v)
        elif isinstance(o, list):
            for v in o:
                walk(v)
        elif isinstance(o, str) and len(o) < 1024 and o.lower().endswith(
                (".xlsx", ".xls", ".csv", ".docx", ".pdf", ".json")) and os.path.isfile(o):
            if o not in found:
                found.append(o)

    walk(doc)
    saved = []
    for path in found:
        try:
            nqube.artifact(path)
            saved.append(os.path.basename(path))
        except Exception as exc:
            log(f"WARN: could not save {path}: {exc}")
    return saved


def main():
    state, reply = read_inputs()
    state = attach_reply(state, reply)
    tid = state.get("ticket_id") or (state.get("ticket") or {}).get("ticket_id")
    rnd = (state.get("llm_loop") or {}).get("round", 0)
    log(f"{LABEL}: ticket {tid}, LLM round {rnd}, reply {'yes' if reply else 'no'}")

    install_r14(state)
    sys.path.insert(0, BLOCK_DIR)
    os.chdir(BLOCK_DIR)
    runpy.run_path(os.path.join(BLOCK_DIR, "main.py"), run_name="__main__")

    if Captured.llm_request is not None:
        job = batch_job(Captured.llm_request)
        out = {"llm_needed": "yes", "block_status": "waiting_for_llm",
               "needs_review": "no", "llm_round": (job.get("llm_loop") or {}).get("round")}
    elif Captured.output is not None:
        job = Captured.output
        att_hydrate.strip(job)               # do not re-save the input attachments as artifacts
        files = save_files(job)
        fs = str(job.get("final_status") or job.get("overall_status") or "").upper().replace("-", "_")
        review = (fs.startswith("NEEDS") or bool(job.get("human_in_loop_required"))
                  or bool(job.get("missing_documents")))
        out = {"llm_needed": "no", "block_status": "done", "files": files,
               "needs_review": "yes" if review else "no"}
    else:
        job = dict(state)
        out = {"llm_needed": "no", "block_status": "failed", "needs_review": "yes",
               "error": (Captured.errors[-1] if Captured.errors else "block 04 produced no output")[:2000]}

    out["dry_run"] = "yes" if DRY_RUN else "no"
    out.update({k: v for k, v in job.items() if k not in out})
    out = json.loads(json.dumps(out, default=str))
    dropped = att_hydrate.strip(out)         # keep the stored result small
    if dropped:
        log(f"{LABEL}: attachment bodies dropped from the result: {dropped}")
    nqube.output(out)


def run(block_dir_name, label):
    """Entry used by the root files: main.py, main_05_edit_plan.py, ..."""
    global BLOCK_DIR, LABEL
    BLOCK_DIR = os.path.join(HERE, block_dir_name)
    LABEL = label
    try:
        main()
    except Exception as exc:
        log("ERROR: " + traceback.format_exc())
        nqube.output({"llm_needed": "no", "block_status": "failed", "needs_review": "yes",
                      "block": block_dir_name, "error": f"{type(exc).__name__}: {exc}"[:2000]})
