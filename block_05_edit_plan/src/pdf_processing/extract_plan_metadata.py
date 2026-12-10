import fitz
import json
import re
from pathlib import Path
from src.llm_extraction.call_llm import call_llm_agent

def extract_text_from_pdf(pdf_path: str, start_page: int = 1, end_page: int = 15) -> str:
    doc = fitz.open(pdf_path)
    text = ""
    total_pages = min(end_page, len(doc))
    for i in range(start_page - 1, total_pages):
        text += doc[i].get_text() + "\n"
    doc.close()
    return text

def extract_metadata(pdf_path: str, out_path: str):
    print(f"Reading first 15 pages of {pdf_path}...")
    pdf_text = extract_text_from_pdf(pdf_path)
    
    system_prompt = """You are a highly accurate data extraction agent. Extract the plan-level metadata from the following text of a Medicare Evidence of Coverage (EOC) document.

Look specifically for:
1. plan_name: The full official name of the Medicare plan (e.g. "Signature Advantage Plan (HMO I-SNP)")
2. plan_code: The plan contract/ID code (e.g. "H1234" or "KY25001")
3. effective_date: The start date the plan is effective (YYYY-MM-DD).
4. end_date: The end date the plan is effective, typically Dec 31 of the coverage year (YYYY-MM-DD).
5. moop_individual: The individual Maximum Out-of-Pocket (MOOP) dollar amount as a number only (e.g. 9350).
6. moop_family: The family Maximum Out-of-Pocket dollar amount as a number only, if present (e.g. 0 if not applicable).
7. deductible_individual: The individual plan deductible dollar amount as a number only (e.g. 257, or 0 if no deductible).
8. deductible_family: The family deductible dollar amount as a number only (e.g. 0 if not applicable).
9. areas_covered: The geographic service area covered by the plan (list of counties/states as a string).

Output ONLY valid JSON in the following format, with no markdown fences or prose:
{
  "plan_name": "full plan name",
  "plan_code": "plan code or contract ID",
  "effective_date": "YYYY-MM-DD",
  "end_date": "YYYY-MM-DD",
  "moop_individual": 9350,
  "moop_family": 0,
  "deductible_individual": 257,
  "deductible_family": 0,
  "areas_covered": "description of service area"
}"""
    
    user_prompt = f"DOCUMENT TEXT:\n{pdf_text[:30000]}"

    messages = [
        {"role": "system", "content": system_prompt},
        {"role": "user", "content": user_prompt}
    ]

    print("Sending text to LLM for metadata extraction...")
    _, response_text = call_llm_agent(messages, max_tokens=1000, temperature=0.0)
    
    if response_text:
        text = response_text.strip()
        if text.startswith("```"):
            text = re.sub(r"^```(?:json)?\s*", "", text)
            text = re.sub(r"\s*```$", "", text)
        
        try:
            metadata = json.loads(text)
            if out_path:
                out_file = Path(out_path)
                out_file.parent.mkdir(parents=True, exist_ok=True)
                out_file.write_text(json.dumps(metadata, indent=2), encoding="utf-8")
                print(f"[Metadata] Extracted: Plan={metadata.get('plan_name')} | Code={metadata.get('plan_code')} | MOOP=${metadata.get('moop_individual')} | Deductible=${metadata.get('deductible_individual')}")
                print(f"[Metadata] Saved to {out_file}")
            return metadata
        except json.JSONDecodeError as e:
            print(f"Failed to parse JSON response: {e}")
            print(f"Raw response: {response_text}")
    else:
        print("Failed to get response from LLM.")
    return {}

if __name__ == "__main__":
    import sys
    pdf = sys.argv[1] if len(sys.argv) > 1 else "data/raw_pdfs/12032025_Update_EOC-001_PY2026.pdf"
    out = sys.argv[2] if len(sys.argv) > 2 else "data/output/plan_metadata.json"
    extract_metadata(pdf, out)
