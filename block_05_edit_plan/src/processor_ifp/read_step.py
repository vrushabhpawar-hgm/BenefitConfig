import json

trans = r'C:\Users\HP\.gemini\antigravity\brain\c2f35005-667f-4caa-b6ea-5eb777e07b38\.system_generated\logs\transcript.jsonl'
with open(trans, 'r', encoding='utf-8') as f:
    for line in f:
        obj = json.loads(line)
        if obj.get('step_index') in [15019, 15020, 15021, 15022]:
            print(f"=== STEP {obj.get('step_index')} ===")
            print(obj.get('content'))
