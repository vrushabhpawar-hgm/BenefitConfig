"""
models.py
---------
Data models and enumerations for the Autonomous Pipeline Orchestrator.
Uses dataclasses for strict typing and clean data validation boundaries.
"""

from dataclasses import dataclass
from enum import Enum
from pathlib import Path
from typing import Optional


class ValidationStrategyType(Enum):
    """Defines the specific autonomous strategy to apply based on file presence."""
    COMPREHENSIVE_AND_DELTA = "Scenario A (Comprehensive + Delta)"
    DELTA_ONLY_PRE_EOC = "Scenario B (Delta Only, Pre-EOC Release)"
    COMPREHENSIVE_ONLY = "Scenario C (Comprehensive Single Source)"
    NO_REFERENCE_DOCS = "Scenario D (No Reference Documents)"


@dataclass
class PlanDocuments:
    """Holds strictly isolated file paths for a single Plan ID."""
    plan_id: str
    baseline_grid: Optional[Path] = None
    pbp_report: Optional[Path] = None
    anoc_doc: Optional[Path] = None
    eoc_doc: Optional[Path] = None


@dataclass
class RoutingManifest:
    """The finalized orchestrator instruction set for a single Plan ID."""
    plan_id: str
    documents: PlanDocuments
    strategy: ValidationStrategyType
    execution_plan: str
