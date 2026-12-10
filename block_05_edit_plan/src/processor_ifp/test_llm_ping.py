import sys
import time
from pathlib import Path

project_root = Path(__file__).resolve().parent.parent.parent
sys.path.insert(0, str(project_root))
sys.path.insert(0, str(project_root / "src"))

from shared.llm_caller import call_llm_agent

t0 = time.time()
messages = [
    {"role": "system", "content": "You are a healthcare benefit configuration AI. Respond only in valid JSON."},
    {"role": "user", "content": "Test ping. Return JSON: {\"status\": \"ok\", \"ping\": true}"}
]

print("Calling LLM...")
resp_obj, resp_str = call_llm_agent(messages, model="Qwen/Qwen3-VL-8B-Instruct", temperature=0.0)
print(f"Elapsed: {time.time()-t0:.2f}s")
print("Response raw:", resp_str)
