import json, os
import nqube

def as_record(v):
    if isinstance(v, str):
        try: v = json.loads(v)
        except Exception: return {}
    if not isinstance(v, dict): return {}
    if "intents" not in v and isinstance(v.get("text"), str):
        inner = as_record(v["text"])
        if inner: return inner
    return v

data = nqube.input() or {}
items = data.get("inputs") or []
if not isinstance(items, list): items = [items]
rec = {}
for it in [data.get("text")] + items:
    r = as_record(it)
    if r: rec.update(r)
for k in ("preview", "truncated", "text"): rec.pop(k, None)

here = os.path.dirname(os.path.abspath(__file__))
out = {"new_plan_status": "placeholder_from_repo",
       "repo_files": sorted(os.listdir(here)),
       "needs_review": "yes"}
out.update({k: v for k, v in rec.items() if k not in out})
nqube.output(out)
