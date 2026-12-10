"""
strategy.py
-----------
Business logic engine that determines the validation strategy 
based on the temporal availability of ANOC vs EOC documents.
"""

import logging
import re
from pathlib import Path
from .models import PlanDocuments, ValidationStrategyType, RoutingManifest

logger = logging.getLogger(__name__)

import json
import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[2]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.append(str(PROJECT_ROOT))

from shared.llm_caller import call_llm_agent

def _extract_year_from_file(filepath: Path) -> int:
    """Semantically reads the file contents via LLM to determine the contract year (no regex)."""
    if not filepath or not filepath.exists():
        return 0
    ext = filepath.suffix.lower()
    text_snippet = ""
    
    try:
        if ext in ['.xlsx', '.xls']:
            import pandas as pd
            df = pd.read_excel(filepath, header=None, nrows=10)
            text_snippet = " ".join(df.fillna("").astype(str).values.flatten())[:1200]
        elif ext == '.docx':
            import docx
            doc = docx.Document(filepath)
            text_snippet = " ".join([p.text for p in doc.paragraphs[:15]])[:1200]
        elif ext == '.pdf':
            import fitz
            doc = fitz.open(filepath)
            pages_text = [doc[i].get_text() for i in range(min(2, len(doc)))]
            text_snippet = " ".join(pages_text)[:1200]
            doc.close()
    except Exception as e:
        logger.warning(f"Failed to read preview from {filepath.name}: {e}")
        return 0

    if not text_snippet.strip():
        return 0

    prompt = f"""You are a Medicare compliance auditor.
Determine the contract year / benefit plan year (e.g. 2026, 2027) represented by this Medicare document ('{filepath.name}').

Document excerpt:
{text_snippet}

Return ONLY valid JSON:
{{"year": 202X}}
"""
    try:
        _, response = call_llm_agent([{"role": "user", "content": prompt}], temperature=0.0)
        clean_json = str(response or "").replace("```json", "").replace("```", "").strip()
        data = json.loads(clean_json)
        return int(data.get("year", 0))
    except Exception as e:
        logger.warning(f"LLM failed to extract year from {filepath.name}: {e}")
        m = re.search(r'(202[5-9])', filepath.name) or re.search(r'(202[5-9])', text_snippet)
        if m:
            return int(m.group(1))
        return 0


class RoutingStrategyEngine:
    """Evaluates plan documents against compliance hierarchy rules."""
    
    @staticmethod
    def evaluate(docs: PlanDocuments) -> RoutingManifest:
        has_anoc = docs.anoc_doc is not None
        has_eoc = docs.eoc_doc is not None
        has_baseline = docs.baseline_grid is not None
        
        if not has_baseline:
            strategy = ValidationStrategyType.NO_REFERENCE_DOCS
            action = "Cannot proceed: Missing Baseline Grid for this plan."
            logger.warning(f"[{docs.plan_id}] Critical failure: Missing Baseline Grid.")
            return RoutingManifest(docs.plan_id, docs, strategy, action)

        # Semantically verify the document years!
        grid_year = _extract_year_from_file(docs.baseline_grid)
        pbp_year = _extract_year_from_file(docs.pbp_report) if docs.pbp_report else 0
        eoc_year = _extract_year_from_file(docs.eoc_doc) if docs.eoc_doc else 0
        anoc_year = _extract_year_from_file(docs.anoc_doc) if docs.anoc_doc else 0
        
        logger.info(f"[{docs.plan_id}] Semantic Year Detection -> Grid: {grid_year}, PBP: {pbp_year}, EOC: {eoc_year}, ANOC: {anoc_year}")
        
        # --- BUSINESS RULE ENFORCEMENT ---
        # The Baseline Grid represents the CURRENT year (e.g., 2026).
        # The Reference Documents (ANOC, EOC, PBP) MUST represent the NEXT year (e.g., 2027).
        if grid_year and eoc_year and eoc_year <= grid_year:
            logger.error(f"[{docs.plan_id}] Invalid Temporal Match: Grid is {grid_year}, but EOC is {eoc_year}. Rejecting EOC.")
            has_eoc = False  # Invalidate the EOC
            docs.eoc_doc = None
            
        if grid_year and anoc_year and anoc_year <= grid_year:
            logger.error(f"[{docs.plan_id}] Invalid Temporal Match: Grid is {grid_year}, but ANOC is {anoc_year}. Rejecting ANOC.")
            has_anoc = False # Invalidate the ANOC
            docs.anoc_doc = None
            
        if not has_eoc and not has_anoc:
            strategy = ValidationStrategyType.NO_REFERENCE_DOCS
            action = "Cannot proceed: No valid future-year ANOC or EOC found for this Baseline Grid."
            logger.warning(f"[{docs.plan_id}] Critical failure: Neither valid ANOC nor EOC found.")

        elif has_eoc and has_anoc:
            strategy = ValidationStrategyType.COMPREHENSIVE_AND_DELTA
            action = (
                "1. Extract changes from ANOC.\n"
                "2. Cross-check ANOC changes against EOC master.\n"
                "3. Validate entire PAR/NONPAR grid exclusively against EOC."
            )
            logger.info(f"[{docs.plan_id}] ANOC+EOC detected. Route: Comprehensive+Delta.")
            
        elif has_anoc and not has_eoc:
            strategy = ValidationStrategyType.DELTA_ONLY_PRE_EOC
            action = (
                "1. Extract changes from ANOC.\n"
                "2. Validate specifically changed rows against ANOC.\n"
                "3. Validate ALL unchanged rows against Baseline + PBP Report."
            )
            logger.info(f"[{docs.plan_id}] ANOC only detected. Route: Delta-Only (Pre-EOC).")
            
        elif has_eoc and not has_anoc:
            strategy = ValidationStrategyType.COMPREHENSIVE_ONLY
            action = (
                "1. Ignore Baseline/PBP differences (EOC is sole master).\n"
                "2. Validate entire PAR/NONPAR grid exclusively against EOC."
            )
            logger.info(f"[{docs.plan_id}] EOC only detected. Route: Comprehensive Single Source.")
            
        else:
            strategy = ValidationStrategyType.NO_REFERENCE_DOCS
            action = "Cannot proceed with compliance validation without ANOC or EOC."
            logger.warning(f"[{docs.plan_id}] Critical failure: Neither ANOC nor EOC found.")

        return RoutingManifest(
            plan_id=docs.plan_id,
            documents=docs,
            strategy=strategy,
            execution_plan=action
        )
