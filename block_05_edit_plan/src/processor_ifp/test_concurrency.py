import sys
import json
import time
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor, as_completed

project_root = Path(__file__).resolve().parent.parent.parent
sys.path.insert(0, str(project_root))
sys.path.insert(0, str(project_root / "src"))

from shared.llm_caller import call_llm_agent

def run_sample_query(i):
    messages = [
        {"role": "system", "content": "You are a healthcare benefit configuration AI. Respond only in valid JSON."},
        {"role": "user", "content": f"Test ping #{i}. Return JSON: {{\"worker\": {i}, \"status\": \"ok\"}}"}
    ]
    t0 = time.time()
    resp_obj, resp_str = call_llm_agent(messages, model="Qwen/Qwen3-VL-8B-Instruct", temperature=0.0)
    dur = time.time() - t0
    return i, dur, resp_str

t0_all = time.time()
print("Testing concurrent execution with 5 workers...")
with ThreadPoolExecutor(max_workers=5) as pool:
    futures = [pool.submit(run_sample_query, i) for i in range(5)]
    for f in as_completed(futures):
        i, dur, resp = f.result()
        print(f"Task {i} completed in {dur:.2f}s")
print(f"Total batch elapsed: {time.time()-t0_all:.2f}s")
