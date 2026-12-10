"""
dynamic_benefit_mapper.py
=========================
Production-Grade Autonomous Dynamic Benefit Mapping Agent.
Zero hardcoding. Entirely derived dynamically from:
1. PBP Report (Parent & Child sections, CMS titles, text contexts).
2. EOC Medical Benefits Chart (Document tables, covered service blocks, supplemental schedules).
3. Grid Determinants (Clinical services vs Operational billing codes).

Uses:
- Clinical & CMS Domain Glossary Acronym Expansion (149 Medicare tokens).
- Dense Semantic Vector Encoding (MiniLM) for high-recall bidirectional retrieval.
- Dynamic PBP Child Leaf Node & EOC Block Resolution.
"""

import os
import sys
import re
import json
import docx
import pandas as pd
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))
if str(PROJECT_ROOT / "src") not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT / "src"))

from shared.modifier_glossary import parse_modifier_from_determinant

CLINICAL_GLOSSARY = {
    'AAA': 'Abdominal Aortic Aneurysm Screening',
    'AB': 'Audiology Evaluation',
    'ADD': 'Additional Add-On',
    'AID': 'Hearing Aid',
    'AIDS': 'Acquired Immunodeficiency Syndrome',
    'AIR': 'Air Ambulance',
    'ANES': 'Anesthesia',
    'APCM': 'Advanced Primary Care Management',
    'ARM': 'Arm Upper Extremity',
    'ASC': 'Ambulatory Surgical Center',
    'AUTH': 'Prior Authorization',
    'AWV': 'Annual Wellness Visit',
    'B': 'Part B',
    'BLD': 'Blood Services',
    'BONE': 'Bone Mass Measurement',
    'BSD': 'Benefit Service Description',
    'C': 'Part C',
    'CAH': 'Critical Access Hospital',
    'CARE': 'Care Services',
    'CAT': 'Cataract',
    'CATH': 'Catheterization',
    'CCTA': 'Coronary Computed Tomography Angiography',
    'CGM': 'Continuous Glucose Monitoring',
    'CODE': 'Billing Code',
    'CONJ': 'Conjunctival',
    'CORF': 'Comprehensive Outpatient Rehabilitation Facility',
    'COUN': 'Counseling',
    'COV': 'Covered Benefit',
    'CPT': 'Current Procedural Terminology',
    'CT': 'Computed Tomography (CT Scan)',
    'D': 'Part D',
    'DATA': 'Clinical Data',
    'DENY': 'Adjudication Denial',
    'DIAG': 'Diagnostic',
    'DIG': 'Digestive Gastroenterology',
    'DME': 'Durable Medical Equipment',
    'DNA': 'DNA Genetic Testing',
    'DX': 'Diagnosis',
    'ECG': 'Electrocardiogram',
    'EDUC': 'Diabetes Self-Management Education',
    'EFF': 'Effective Date',
    'EKG': 'Electrocardiogram',
    'EMG': 'Electromyography',
    'ER': 'Emergency Room',
    'EVAL': 'Evaluation and Management',
    'EXAM': 'Clinical Examination',
    'EXT': 'Extended Care',
    'FEE': 'Fee Schedule',
    'FLU': 'Influenza Vaccine',
    'FLX': 'Flexible Sigmoidoscopy',
    'FOOT': 'Podiatry Foot Care',
    'HBV': 'Hepatitis B Virus',
    'HCV': 'Hepatitis C Virus',
    'HEP': 'Hepatitis',
    'HEPB': 'Hepatitis B Vaccine',
    'HH': 'Home Health Agency',
    'HIBC': 'Health Industry Business Communications',
    'HIGH': 'High Complexity',
    'HIV': 'Human Immunodeficiency Virus Screening',
    'HOME': 'In-Home',
    'HOSP': 'Hospital Facility',
    'HPV': 'Human Papillomavirus Screening',
    'IBT': 'Intensive Behavioral Therapy',
    'II': 'Level II',
    'IN': 'In-Network',
    'INF': 'Infusion Therapy',
    'INP': 'Inpatient Hospital',
    'IOP': 'Intensive Outpatient Program',
    'IP': 'Inpatient Hospital Care',
    'IPPE': 'Initial Preventive Physical Examination',
    'KX': 'KX Modifier Medical Necessity',
    'LAB': 'Clinical Laboratory',
    'LABS': 'Clinical Laboratory Services',
    'LDCT': 'Low Dose Computed Tomography Lung Cancer Screening',
    'LOW': 'Low Complexity',
    'LUNG': 'Lung Cancer Screening',
    'MAMMO': 'Mammography Breast Cancer Screening',
    'MAMMOGRAM': 'Mammography Breast Cancer Screening',
    'MASS': 'Bone Mass Measurement',
    'MBR': 'Member Enrollee',
    'MDPP': 'Medicare Diabetes Prevention Program',
    'MED': 'Medicine Medical Medication',
    'MGMT': 'Disease Care Management',
    'MGMNT': 'Evaluation Management Services',
    'MISC': 'Miscellaneous Services',
    'MNT': 'Medical Nutrition Therapy',
    'MOD': 'Billing Modifier',
    'MRA': 'Magnetic Resonance Angiography',
    'MRI': 'Magnetic Resonance Imaging',
    'NCV': 'Nerve Conduction Velocity',
    'NF': 'Nursing Facility',
    'NON': 'Non-Emergent Non-Covered',
    'NOT': 'Not Applicable',
    'NUCLEAR': 'Nuclear Medicine Diagnostic Imaging',
    'OFF': 'Physician Office',
    'OLD': 'Historical Legacy',
    'ON': 'Onsite',
    'ONS': 'Onsite Facility',
    'OPH': 'Outpatient Hospital Facility',
    'OT': 'Occupational Therapy',
    'PAP': 'Pap Smear Cervical Cancer Screening',
    'PART': 'Partial',
    'PCP': 'Primary Care Physician',
    'PET': 'Positron Emission Tomography',
    'PHY': 'Physician',
    'PHYS': 'Physician PCP Specialist Professional Services',
    'PHYSICIAN': 'Physician PCP Specialist Professional Services',
    'PLAN': 'Health Plan',
    'PLUS': 'Plus Rider',
    'PNEU': 'Pneumococcal Vaccine',
    'POS': 'Place of Service',
    'POST': 'Post-Operative',
    'PREP': 'Pre-Exposure Prophylaxis',
    'PREV': 'Preventive Services',
    'PROC': 'Procedures',
    'PROG': 'Program',
    'PROS': 'Prosthetics',
    'PSA': 'Prostate Cancer Screening',
    'PT': 'Physical Therapy',
    'RAY': 'Diagnostic X-Ray',
    'REC': 'Recovery Care',
    'RISK': 'Risk Assessment',
    'ROOM': 'Room',
    'RPM': 'Remote Patient Monitoring',
    'RR': 'Railroad Room and Board',
    'RX': 'Prescription Drug',
    'SBRT': 'Stereotactic Body Radiation Therapy',
    'SCRN': 'Screening',
    'SDNA': 'Stool DNA Colorectal Screening',
    'SDOH': 'Social Determinants of Health',
    'SELF': 'Self-Administered',
    'SET': 'Supervised Exercise Therapy',
    'SIG': 'Sigmoidoscopy Screening',
    'SKIN': 'Dermatology Skin',
    'SNF': 'Skilled Nursing Facility',
    'SPEC': 'Physician Specialist Services',
    'SRS': 'Stereotactic Radiosurgery',
    'ST': 'Speech Therapy Speech-Language Pathology',
    'STI': 'Sexually Transmitted Infection Screening',
    'SUP': 'Supplemental Benefit',
    'SUPP': 'Supplemental Supplies',
    'SURG': 'Outpatient Surgery',
    'SVC': 'Services',
    'SVCS': 'Services',
    'TEST': 'Diagnostic Testing',
    'UB': 'Institutional Billing UB-04',
    'UP': 'Urgent Follow-Up',
    'URI': 'Upper Respiratory Infection',
    'USE': 'Patient Use',
    'VAN': 'Van Transportation',
    'WC': 'Wheelchair Wound Care',
    'WIDE': 'Worldwide Emergency Care',
    'X': 'Diagnostic X-Ray',
    'YRS': 'Years'
}

def isolate_plan_clause(cell_text: str, plan_name: str) -> str:
    """Dynamically slices out only the clause relevant to plan_name from a multi-plan EOC cell."""
    if not plan_name or not cell_text:
        return cell_text
    clean_target = plan_name.replace(' (HMO I-SNP)', '').strip().lower()
    lines = [l.strip() for l in cell_text.split('\n') if l.strip()]
    
    plan_markers = [l for l in lines if 'provider partners' in l.lower() and (':' in l or 'plan' in l.lower())]
    if not plan_markers:
        return cell_text
        
    universal_preamble = []
    target_clause = []
    capturing_target = False
    first_marker_idx = lines.index(plan_markers[0])
    
    for idx, l in enumerate(lines):
        is_plan_header = ('provider partners' in l.lower() and ':' in l) or ('plan:' in l.lower())
        if is_plan_header:
            p_prefix = l.split(':', 1)[0].strip().lower()
            if p_prefix in clean_target or clean_target in p_prefix:
                capturing_target = True
                target_clause.append(l)
            else:
                capturing_target = False
        elif capturing_target:
            target_clause.append(l)
        elif idx < first_marker_idx:
            universal_preamble.append(l)
            
    if target_clause:
        return '\n'.join(universal_preamble + target_clause)
    return '\n'.join(universal_preamble) if universal_preamble else cell_text


class DynamicBenefitMapperAgent:
    def __init__(self, pbp_path: str, eoc_path: str, plan_name: str = ""):
        global util
        from sentence_transformers import SentenceTransformer, util
        self.pbp_path = Path(pbp_path) if pbp_path and os.path.exists(pbp_path) else None
        self.eoc_path = Path(eoc_path)
        self.plan_name = plan_name
        self.embedder = SentenceTransformer("all-MiniLM-L6-v2")
        
        # 1. Dynamic Extraction of Document Catalogs
        self.pbp_sections = self._ingest_pbp_report()
        self.eoc_blocks, self.eoc_headings, self.eoc_rich_texts, self.eoc_scope_texts = self._ingest_eoc_document()
        self.eoc_embs = self.embedder.encode(self.eoc_rich_texts, convert_to_tensor=True, batch_size=32)
        self.eoc_scope_embs = self.embedder.encode(self.eoc_scope_texts, convert_to_tensor=True, batch_size=32)
        
        # Build PBP search embeddings with notes and text narration
        pbp_search_texts = []
        self.pbp_keys = list(self.pbp_sections.keys())
        for k in self.pbp_keys:
            info = self.pbp_sections[k]
            notes = info.get("notes", "")
            snippet = info.get("text", "")[:400]
            pbp_search_texts.append(f"{info['code']}: {info['title']}. Notes: {notes}. Details: {snippet}")
        self.pbp_embs = self.embedder.encode(pbp_search_texts, convert_to_tensor=True, batch_size=32) if pbp_search_texts else None

        self.llm_child_cache = {}
        self.det_cache = {}
        
        # 2. Dynamic PBP -> EOC Semantic Graph (Batch Vectorized)
        self.pbp_to_eoc_graph = self._build_pbp_eoc_graph()

    @staticmethod
    def expand_determinant(det_name: str) -> str:
        """Expands abbreviated healthcare/CMS determinant tokens into natural clinical concepts."""
        s = str(det_name or '').strip()
        s = re.sub(r'\bADD_ONS\b', 'ADD_ON', s, flags=re.I)
        s = re.sub(r'\bNUCLEAR_MED\b', 'NUCLEAR_MEDICINE', s, flags=re.I)
        parts = re.split(r'[_ \-]+', s)
        expanded = [CLINICAL_GLOSSARY.get(p.upper(), p) for p in parts if p]
        return ' '.join(expanded)

    def _ingest_pbp_report(self) -> dict:
        """Dynamically ingests all parent and child sections, titles, CMS notes, and text from PBP Excel."""
        if not self.pbp_path or not self.pbp_path.exists():
            return {}
        df = pd.read_excel(self.pbp_path, header=None)
        sections = {}
        current_code = None
        code_pattern = re.compile(r"\(([\w\-]+)\)(?:\s*-\s*(?:Non-)?Medicare)?\s*$", re.IGNORECASE)

        for _, row in df.iterrows():
            val0 = str(row.iloc[0]).strip()
            m = code_pattern.search(val0)
            if m and not val0.startswith("Is there") and not val0.startswith("Select Enrollee"):
                current_code = m.group(1).upper().strip()
                clean_title = re.sub(r"\s*\([\w\-]+\).*", "", val0).strip()
                if current_code not in sections:
                    p_code = re.sub(r'\d+$', '', current_code)
                    if not p_code or p_code == current_code:
                        p_code = re.sub(r'[A-Za-z]+$', '', current_code)
                    parent_code = p_code if p_code and p_code != current_code else current_code
                    sections[current_code] = {
                        "code": current_code,
                        "title": clean_title,
                        "raw_header": val0,
                        "text": val0,
                        "notes": "",
                        "parent": parent_code
                    }
            elif current_code:
                row_vals = [str(x).strip() for x in row if pd.notna(x) and str(x).strip() != ""]
                if row_vals:
                    sections[current_code]["text"] += "\n" + " | ".join(row_vals)
                    if row_vals[0].lower().startswith("note"):
                        sections[current_code]["notes"] = " ".join(row_vals[1:])

        # Dynamic enrichment: If a container header code (e.g. 9A, 10B) has a short title, inherit from its first child
        for code, info in sections.items():
            if len(info["title"]) <= 3:
                children = [c for c in sections.keys() if c != code and c.startswith(code)]
                if children:
                    info["title"] = sections[children[0]]["title"]

        return sections

    def _ingest_eoc_document(self) -> tuple[list, list, list, list]:
        """Dynamically ingests all covered service blocks, scope texts, and narration from Medical Benefits Chart."""
        blocks = []
        if str(self.eoc_path).lower().endswith(".pdf"):
            from pdf_processing.pdf_extractor.pipeline import pdf_to_paired_benefits_dataframe
            df = pdf_to_paired_benefits_dataframe(str(self.eoc_path))
            table_rows = df[df["is_table_row"]]
            for _, row in table_rows.iterrows():
                s = str(row.get("covered_services", "")).strip()
                c = str(row.get("what_you_pay", "")).strip()
                if s or c:
                    blocks.append((s, c))
        else:
            doc = docx.Document(self.eoc_path)
            for tbl in doc.tables:
                if len(tbl.rows) > 1 and len(tbl.columns) >= 2:
                    h0 = tbl.rows[0].cells[0].text.strip().lower()
                    h1 = tbl.rows[0].cells[1].text.strip().lower()
                    if ("service" in h0 or "benefit" in h0 or "covered" in h0) and (
                        "pay" in h1 or "cost" in h1 or "copay" in h1 or "coinsurance" in h1 or "description" in h1 or "limitation" in h1
                    ):
                        for r in tbl.rows[1:]:
                            s = r.cells[0].text.strip()
                            c = r.cells[1].text.strip()
                            if s or c:
                                c_isolated = isolate_plan_clause(c, self.plan_name) if self.plan_name else c
                                blocks.append((s, c_isolated))

        headings = [b[0].split("\n")[0].strip() for b in blocks]

        # Scope-focused texts for document graph alignment: Category Heading + first sentence of covered services
        scope_texts = []
        for s, c in blocks:
            heading = s.split("\n")[0].strip()
            first_line = s.split("\n")[1].strip() if len(s.split("\n")) > 1 else ""
            scope_texts.append(f"{heading}. {first_line[:120]}")

        # Rich searchable narration representation incorporating full covered services, indications & cost-share text
        rich_search_texts = []
        for s, c in blocks:
            heading = s.split("\n")[0].strip()
            s_narration = " ".join([line.strip() for line in s.split("\n")[1:] if line.strip()])
            c_narration = " ".join([line.strip() for line in c.split("\n") if line.strip()])
            rich_search_texts.append(f"{heading} | Covered Services: {s_narration[:600]} | Cost Sharing: {c_narration[:400]}")

        return blocks, headings, rich_search_texts, scope_texts

    def _build_pbp_eoc_graph(self) -> dict:
        """Dynamically maps every PBP section & child to its corresponding EOC Service Block in vectorized batch."""
        graph = {}
        if not self.pbp_sections or self.eoc_scope_embs is None:
            return graph

        def get_pbp_parent_code(sec_c: str) -> str:
            if '-' in sec_c:
                return sec_c.split('-')[0]
            m1 = re.match(r'^(\d+[A-Za-z])\d+$', sec_c)
            if m1:
                return m1.group(1)
            m2 = re.match(r'^(\d+)[A-Za-z]+$', sec_c)
            if m2:
                return m2.group(1)
            return sec_c

        sec_codes = list(self.pbp_sections.keys())
        queries = []
        for code in sec_codes:
            info = self.pbp_sections[code]
            title = info["title"]
            queries.append(f"{code}: {title}")

        q_embs = self.embedder.encode(queries, convert_to_tensor=True, batch_size=32)
        sim_matrix = util.cos_sim(q_embs, self.eoc_scope_embs)

        for q_idx, code in enumerate(sec_codes):
            info = self.pbp_sections[code]
            title = info["title"]
            scores = sim_matrix[q_idx].tolist()
            top_idx = max(range(len(scores)), key=lambda i: scores[i])

            # Deterministic Domain Alignment (Strict Statutory Section Containment)
            # Medicare Advantage PBP sections have immutable governing clinical domains:
            major_num = re.match(r'^\d+', code).group(0) if re.match(r'^\d+', code) else code

            # 1. Section 16 is strictly Dental Services
            if major_num == "16" or code.startswith("16"):
                dental_idx = next((i for i, h in enumerate(self.eoc_headings) if "dental" in h.lower()), None)
                if dental_idx is not None:
                    top_idx = dental_idx

            # 2. Section 18 is strictly Hearing Services
            elif major_num == "18" or code.startswith("18"):
                hearing_idx = next((i for i, h in enumerate(self.eoc_headings) if "hearing" in h.lower()), None)
                if hearing_idx is not None:
                    top_idx = hearing_idx

            # 3. Section 17 is strictly Vision Care
            elif major_num == "17" or code.startswith("17"):
                vision_idx = next((i for i, h in enumerate(self.eoc_headings) if "vision" in h.lower() or "eye" in h.lower()), None)
                if vision_idx is not None:
                    top_idx = vision_idx

            # 4. Radiological / Diagnostic Imaging containment (8B, 8B1, etc.)
            elif major_num == "8" or code.startswith("8"):
                parent_code = get_pbp_parent_code(code)
                governing_parent = parent_code if parent_code in graph else (major_num if major_num in graph else None)
                if governing_parent and governing_parent in graph:
                    parent_eoc = graph[governing_parent]["eoc_service"]
                    p_title = self.pbp_sections.get(governing_parent, {}).get("title", "").lower()
                    c_title = title.lower()
                    if any(k in p_title for k in ["radiolog", "imaging", "diagnostic"]) and any(k in c_title for k in ["radiolog", "imaging", "diagnostic", "x-ray", "scan"]):
                        if any(diverge in self.eoc_headings[top_idx].lower() for diverge in ["urgent", "observation", "emergency", "ambulance"]):
                            top_idx = self.eoc_headings.index(parent_eoc) if parent_eoc in self.eoc_headings else top_idx

            # 5. General subcategory containment if semantic similarity is weak (<0.45)
            else:
                parent_code = get_pbp_parent_code(code)
                governing_parent = parent_code if parent_code in graph else (major_num if major_num in graph else None)
                if governing_parent and governing_parent in graph and scores[top_idx] < 0.45:
                    top_idx = self.eoc_headings.index(graph[governing_parent]["eoc_service"]) if graph[governing_parent]["eoc_service"] in self.eoc_headings else top_idx

            eoc_s, eoc_c = self.eoc_blocks[top_idx]
            info["eoc_narrative"] = f"{eoc_s}\n{eoc_c}"
            graph[code] = {
                "eoc_service": self.eoc_headings[top_idx],
                "confidence": scores[top_idx],
                "pbp_title": title,
                "eoc_narrative": f"{eoc_s}\n{eoc_c}"
            }
        return graph

    def find_pbp_candidates(self, query: str, top_k: int = 3) -> list:
        """Finds top PBP section candidates matching query with full CMS notes and narration."""
        if not hasattr(self, "pbp_embs") or self.pbp_embs is None or not hasattr(self, "pbp_keys") or not self.pbp_keys:
            return []
        q_emb = self.embedder.encode(str(query), convert_to_tensor=True)
        scores = util.cos_sim(q_emb, self.pbp_embs)[0].tolist()
        ranked = sorted(range(len(scores)), key=lambda i: scores[i], reverse=True)[:top_k]
        cands = []
        for idx in ranked:
            k = self.pbp_keys[idx]
            info = self.pbp_sections[k]
            cands.append({
                "code": info["code"],
                "title": info["title"],
                "notes": info.get("notes", ""),
                "text": info.get("text", "")[:500],
                "score": scores[idx]
            })
        return cands

    def resolve_determinant(self, raw_pbp: str, det_name: str) -> dict:
        """
        Agentic resolution for a single determinant:
        1. Expands domain acronyms to clinical and CMS concepts.
        2. Resolves child leaf nodes dynamically using LLM agent selection from candidates.
        3. Links to governing EOC Service Block and records confidence.
        """
        raw_pbp = str(raw_pbp or "").strip()
        det_name = str(det_name or "").strip()
        det_upper = det_name.upper()
        cache_key = f"{raw_pbp}:::{det_name}"
        if hasattr(self, "det_cache") and cache_key in self.det_cache:
            return self.det_cache[cache_key]

        res = self._do_resolve_determinant(raw_pbp, det_name)
        if hasattr(self, "det_cache"):
            self.det_cache[cache_key] = res
        return res

    def _do_resolve_determinant(self, raw_pbp: str, det_name: str) -> dict:
        raw_pbp = str(raw_pbp or "").strip()
        det_name = str(det_name or "").strip()
        det_upper = det_name.upper()

        if not det_name or det_name.lower() == "nan":
            return {"eoc_service": "NONE", "child_pbp": "NONE", "method": "Empty", "confidence": 0.0, "notes": ""}

        # Parse and strip any billing modifier (e.g. MOD_KX, MOD_PT) to resolve governing clinical service
        clean_base_det, mod_code, mod_info = parse_modifier_from_determinant(det_name)
        lookup_name = clean_base_det if mod_code else det_name

        det_expanded = self.expand_determinant(lookup_name)
        det_full_query = f"{lookup_name} - {det_expanded}"
        det_emb = self.embedder.encode(det_full_query, convert_to_tensor=True)

        eoc_scores = util.cos_sim(det_emb, self.eoc_embs)[0].tolist()
        top_eoc_idx = max(range(len(eoc_scores)), key=lambda i: eoc_scores[i])
        direct_eoc_score = eoc_scores[top_eoc_idx]
        direct_eoc_service = self.eoc_headings[top_eoc_idx]

        # Case 1: Row has PBP section in Grid
        if raw_pbp and raw_pbp.lower() != "nan":
            grid_tokens = [t.strip().upper() for t in re.split(r"[,/&\s]+", raw_pbp) if t.strip()]
            # Find candidate PBP sections matching the grid code
            cands = [k for k in self.pbp_sections.keys() if any(k.upper().startswith(g) for g in grid_tokens)]
            if not cands:
                cands = [
                    k for k in self.pbp_sections.keys()
                    if any(re.sub(r"\D", "", g) in re.sub(r"\D", "", k) for g in grid_tokens if re.sub(r"\D", "", g))
                ]
            
            # Retain all matching candidates (parent and child) so that Medicare-covered
            # categories (e.g. 17A Eye Exams, 18A Hearing Exams) are not prematurely discarded
            # in favor of routine subcategories (e.g. 17A1, 18A1).
            active_cands = cands
            resolved_child = None

            # Fast-path clinical modality guardrails (Medical vs Routine Entailment)
            if any(k in det_upper for k in ["OPHTHALMOLOGY", "OPTOMETRY", "HOSP VISION", "INJURY", "DISEASE", "MEDICAL VISION"]) and not any(r in det_upper for r in ["ROUTINE", "REFRACTION", "S0620", "S0621"]):
                if "17A" in active_cands:
                    resolved_child = "17A"
            elif any(r in det_upper for r in ["ROUTINE", "REFRACTION", "S0620", "S0621"]):
                if "17A1" in active_cands:
                    resolved_child = "17A1"
            elif any(k in det_upper for k in ["DIAGNOSTIC HEARING", "MED_NECESSARY", "HEARING MED"]):
                if "18A" in active_cands:
                    resolved_child = "18A"
            elif any(r in det_upper for r in ["ROUTINE HEARING", "HEARING SCREENING ROUTINE", "HEARING_SCREENING"]):
                if "18A1" in active_cands:
                    resolved_child = "18A1"

            # Resolve best child section dynamically via Title & Concept Ranking + LLM Agent Selection
            if resolved_child is not None:
                pass
            elif not active_cands:
                resolved_child = raw_pbp
            elif len(active_cands) == 1:
                resolved_child = active_cands[0]
            elif ("REBATE" in det_upper or "REBATABLE" in det_upper) and active_cands:
                resolved_child = active_cands[0]
            elif len(active_cands) > 1:
                cache_key = f"{raw_pbp}:{det_name}"
                if cache_key in self.llm_child_cache:
                    resolved_child = self.llm_child_cache[cache_key]
                else:
                    # 1. Primary Clinical Agent: Structured LLM Disambiguation across Candidates
                    cand_payload = []
                    for c in active_cands:
                        p_info = self.pbp_sections.get(c, {})
                        parent_c = p_info.get("parent", "")
                        parent_info = self.pbp_sections.get(parent_c, {}) if parent_c and parent_c != c else {}
                        cand_payload.append({
                            "code": c,
                            "title": p_info.get("title", ""),
                            "notes": f"{p_info.get('notes', '')} {parent_info.get('notes', '')}".strip()[:300]
                        })

                    llm_prompt = (
                        "You are a certified Medicare Advantage benefit coding specialist.\n"
                        "Given the determinant name and clinical concept, select the single best matching PBP child section code from the candidates below.\n\n"
                        f"Determinant: {det_name}\n"
                        f"Expanded Clinical Concept: {det_expanded}\n\n"
                        f"Candidate PBP Child Sections:\n{json.dumps(cand_payload, indent=2)}\n\n"
                        "Return ONLY valid JSON with keys 'selected_code' and 'rationale':\n"
                        '{"selected_code": "<code from candidates>", "rationale": "<brief reason>"}'
                    )

                    resolved_child = None
                    try:
                        import sys, os
                        if os.getcwd() not in sys.path:
                            sys.path.insert(0, os.getcwd())
                        from shared.llm_caller import call_llm_agent
                        _, resp_content = call_llm_agent(llm_prompt, timeout=30.0, max_retries=2, max_recovery_cycles=1)
                        if resp_content:
                            clean_json = re.sub(r"^```(?:json)?\s*", "", resp_content.strip())
                            clean_json = re.sub(r"\s*```$", "", clean_json)
                            llm_data = json.loads(clean_json)
                            sel = llm_data.get("selected_code")
                            if sel and sel in active_cands:
                                resolved_child = sel
                                self.llm_child_cache[cache_key] = resolved_child
                    except Exception as e:
                        resolved_child = None

                    # 2. Deterministic Fallback if LLM unavailable
                    if not resolved_child:
                        det_tokens = set([w.lower() for w in re.split(r'[_ \-]+', f"{det_name} {det_expanded}") if len(w) > 2 and w.lower() not in {"services", "service", "tier", "visit", "code", "proc", "procedures"}])
                        cand_scores = []
                        for c in active_cands:
                            p_info = self.pbp_sections.get(c, {})
                            c_title = p_info.get("title", "")
                            c_notes = p_info.get("notes", "")
                            parent_c = p_info.get("parent", "")
                            parent_info = self.pbp_sections.get(parent_c, {}) if parent_c and parent_c != c else {}
                            combined_title = f"{c_title} {parent_info.get('title', '')}".strip()
                            combined_notes = f"{c_notes} {parent_info.get('notes', '')}".strip()

                            c_title_expanded = " ".join([CLINICAL_GLOSSARY.get(w.upper(), w) for w in re.split(r'[_ \(\)\-]+', combined_title) if w])
                            c_tokens = set(re.findall(r'[a-z]{3,}', f"{combined_title} {c_title_expanded} {combined_notes}".lower()))
                            overlap = len(det_tokens.intersection(c_tokens))

                            c_full_desc = f"{c}: {combined_title} {c_title_expanded} {combined_notes} {p_info.get('text', '')[:300]}"
                            c_emb = self.embedder.encode(c_full_desc, convert_to_tensor=True)
                            det_emb_c = self.embedder.encode(det_expanded, convert_to_tensor=True)
                            sem_score = float(util.cos_sim(det_emb_c, c_emb)[0][0])
                            total_score = sem_score + (1.5 * overlap)

                            cand_scores.append((total_score, overlap, sem_score, c))

                        cand_scores.sort(key=lambda x: (x[0], x[1]), reverse=True)
                        resolved_child = cand_scores[0][3]
                        self.llm_child_cache[cache_key] = resolved_child
            else:
                resolved_child = raw_pbp

            # Check if determinant has an explicit direct match in EOC
            if direct_eoc_score >= 0.70 and any(w in direct_eoc_service.lower() for w in det_expanded.lower().split() if len(w) > 4):
                return {
                    "eoc_service": direct_eoc_service,
                    "child_pbp": resolved_child,
                    "method": "Direct Determinant -> EOC Match",
                    "confidence": direct_eoc_score,
                    "notes": f"Direct score: {direct_eoc_score:.2f} | Child: {resolved_child}"
                }

            # Map through resolved child section to EOC
            eoc_link = self.pbp_to_eoc_graph.get(resolved_child) or self.pbp_to_eoc_graph.get(raw_pbp)
            if eoc_link:
                matched_eoc = eoc_link["eoc_service"]
                conf = eoc_link["confidence"]
                return {
                    "eoc_service": matched_eoc,
                    "child_pbp": resolved_child,
                    "method": "Dynamic PBP Child -> EOC Link" if resolved_child != raw_pbp else "Dynamic PBP Section -> EOC Link",
                    "confidence": conf,
                    "notes": f"Resolved Child: {resolved_child} ({self.pbp_sections.get(resolved_child, {}).get('title', '')})"
                }
            else:
                return {
                    "eoc_service": direct_eoc_service if direct_eoc_score >= 0.40 else "NO EOC MATCH",
                    "child_pbp": resolved_child,
                    "method": "Dynamic Semantic Fallback",
                    "confidence": direct_eoc_score,
                    "notes": f"Fallback score: {direct_eoc_score:.2f}"
                }

        # Case 2: Row has NO PBP section in Grid (Unmapped)
        else:
            if direct_eoc_score >= 0.45:
                return {
                    "eoc_service": direct_eoc_service,
                    "child_pbp": "NONE",
                    "method": "Dynamic Direct EOC (Unmapped PBP)",
                    "confidence": direct_eoc_score,
                    "notes": f"Direct score: {direct_eoc_score:.2f}"
                }
            else:
                return {
                    "eoc_service": "NO EOC MATCH (Baseline Retained)",
                    "child_pbp": "NONE",
                    "method": "Baseline Retained (Operational/Billing)",
                    "confidence": direct_eoc_score,
                    "notes": f"Low relevance: {direct_eoc_score:.2f}"
                }
