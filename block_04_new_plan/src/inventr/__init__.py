"""
src/inventr
===========
Inventr (Nventer) Architecture Implementation for Medicare Advantage Benefit Grid Reconciliation.

Independent Block Modules:
- listener: Ingestion and manifest tracking block (benefit_grid_listener).
- microservice: Path-filtered data bundle preprocessor block (benefit_grid_microservice).
- engine: Flow-governed state machine execution block (nventer, inventr_prompt, inventr_prompt_helper).
- guard_rails: Continuous SME feedback extraction and guardrail update utilities.
"""

def get_listener():
    from .listener.benefit_grid_listener import run_listener
    return run_listener

def get_microservice():
    from .microservice.benefit_grid_microservice import run_microservice, preprocess_plan_bundle
    return run_microservice, preprocess_plan_bundle

def get_engine():
    from .engine.nventer import run_nventer_engine, execute_plan_reconciliation
    return run_nventer_engine, execute_plan_reconciliation
