"""
matching_agent.py
=================
The "Intelligent Matching Agent" for the Modular Pipeline.
Instead of guessing via filenames, it literally peeks inside the actual 
Excel and Word documents to extract the true Plan IDs and Document Types, 
and then dynamically generates the routing manifest for the orchestrator.
"""

import re
import os
import sys
import json
import zipfile
import logging
import pandas as pd
from pathlib import Path
import xml.etree.ElementTree as ET

logging.basicConfig(level=logging.INFO, format='%(asctime)s | %(name)-15s | %(levelname)-7s | %(message)s', datefmt='%H:%M:%S')
logger = logging.getLogger("MatchingAgent")

class ContentMatcher:
    def __init__(self, input_dir: Path):
        self.input_dir = input_dir
        self.plan_regex = re.compile(r'Plan\s*(\d{3})', re.IGNORECASE)
        # Matches internal plan codes and extracts the trailing 3-digit plan sequence
        self.internal_code_regex = re.compile(r'[A-Z]{2,6}\d{2}(\d{3})\b') 

    def _extract_docx_text(self, filepath: Path) -> str:
        try:
            with zipfile.ZipFile(filepath) as docx:
                xml_content = docx.read('word/document.xml')
                root = ET.fromstring(xml_content)
                text = ''.join(node.text for node in root.iter() if node.tag.endswith('t') and node.text)
                return text[:2000] # Just need the cover page
        except Exception:
            return ""

    def identify_file(self, filepath: Path):
        """Peeks inside the file to determine its type and true Plan ID."""
        ext = filepath.suffix.lower()
        
        if ext == '.xlsx':
            try:
                wb_sheets = pd.ExcelFile(filepath).sheet_names
                if 'PAR' in wb_sheets and 'NONPAR' in wb_sheets:
                    # It's a Baseline Benefit Grid!
                    # Extract plan code from PAR sheet or filename
                    df_grid = pd.read_excel(filepath, sheet_name='PAR', nrows=50)
                    for col in df_grid.columns:
                        if 'Plan Code' in str(col):
                            codes = df_grid[col].dropna().astype(str).unique()
                            for code in codes:
                                m = re.search(r'([A-Z]+)\d{2}(\d{3})', code)
                                if m:
                                    return "baseline", m.group(2)
                    # Check first 10 rows of PAR for plan code
                    text_dump_grid = " ".join(df_grid.fillna("").astype(str).values.flatten())
                    m_grid = re.search(r'([A-Z]+)\d{2}(\d{3})', text_dump_grid)
                    if m_grid:
                        return "baseline", m_grid.group(2)
                    m_fn = re.search(r'[A-Za-z]+26(\d{3})', filepath.name) or re.search(r'_(\d{3})', filepath.name)
                    if m_fn:
                        return "baseline", m_fn.group(1)
                    return "baseline", None

                # Check if it's a PBP Report
                df_pbp = pd.read_excel(filepath, sheet_name=0, header=None, nrows=15)
                text_dump = " ".join(df_pbp.fillna("").astype(str).values.flatten())
                if "PLAN BENEFIT PACKAGE" in text_dump.upper() or "PBP" in text_dump.upper() or "PBP" in filepath.name.upper():
                    m_plan = re.search(r'Plan\s+(\d{3})', text_dump, re.IGNORECASE) or re.search(r'_(\d{3})', filepath.name)
                    if m_plan:
                        return "pbp", m_plan.group(1)
                    return "pbp", None

            except Exception as e:
                logger.error(f"Failed to peek inside {filepath.name}: {e}")

        elif ext == '.docx':
            text = self._extract_docx_text(filepath)
            # ANOC Check
            if "ANNUAL NOTICE OF CHANGES" in text.upper() or "ANOC" in filepath.name.upper():
                m_plan = re.search(r'Plan\s+(\d{3})', text, re.IGNORECASE) or re.search(r'_(\d{3})', filepath.name)
                if m_plan:
                    return "anoc", m_plan.group(1)
                return "anoc", None
            # EOC Check
            elif "EVIDENCE OF COVERAGE" in text.upper() or "EOC" in filepath.name.upper():
                m_plan = re.search(r'Plan\s+(\d{3})', text, re.IGNORECASE) or re.search(r'_(\d{3})', filepath.name)
                if m_plan:
                    return "eoc", m_plan.group(1)
                return "eoc", None

        elif ext == '.pdf':
            # Skip general medicare guide
            if "MEDICARE-AND-YOU" in filepath.name.upper():
                return None, None
            m_plan = re.search(r'(\d{3})', filepath.name)
            if m_plan:
                return "eoc", m_plan.group(1)

        return None, None

    def generate_manifest(self):
        logger.info(f"Scanning directory {self.input_dir} by peeking into file contents...")
        plans = {}
        
        for filepath in self.input_dir.iterdir():
            if not filepath.is_file() or filepath.name.startswith('~'):
                continue
                
            doc_type, plan_id = self.identify_file(filepath)
            
            if plan_id:
                if plan_id not in plans:
                    plans[plan_id] = {"plan_id": plan_id, "files": {}}
                plans[plan_id]["files"][doc_type] = filepath.name
                logger.info(f" [MATCH] {filepath.name} -> {doc_type.upper()} for Plan {plan_id}")
            else:
                logger.debug(f" [SKIP] Could not identify internal plan ID for {filepath.name}")

        manifest = {
            "ticket_id": "ZD-AUTO-GENERATED",
            "plans": list(plans.values())
        }
        
        output_path = self.input_dir / "generated_ticket_manifest.json"
        with open(output_path, 'w') as f:
            json.dump(manifest, f, indent=2)
            
        logger.info(f"Generated strict matching manifest: {output_path.name}")
        return output_path

if __name__ == "__main__":
    input_directory = Path(__file__).resolve().parent.parent.parent / "data" / "input"
    matcher = ContentMatcher(input_directory)
    matcher.generate_manifest()
