import json

trans = r'C:\Users\HP\.gemini\antigravity\brain\c2f35005-667f-4caa-b6ea-5eb777e07b38\.system_generated\logs\transcript.jsonl'
with open(trans, 'r', encoding='utf-8') as f:
    for line_idx, line in enumerate(f, 1):
        if 'Harbor_Health_Silver_6A_2027_Grid.xlsx' in line or 'Silver_6A' in line:
            obj = json.loads(line)
            print(f"Line {line_idx} | step {obj.get('step_index')} | type: {obj.get('type')}")
            # print some text
            c = str(obj.get('content') or '')[:120]
            if c: print(f"   content: {c}")
