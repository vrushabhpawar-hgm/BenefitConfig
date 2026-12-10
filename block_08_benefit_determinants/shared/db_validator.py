# db_validator.py
# Production integration module for validating data against the live GraphQL database.
import os
import requests
import json
import re
from datetime import datetime
from shared.call_api import get_token, search_determinants_graphql

def find_previous_determinant_for_deactivation(base_name: str, new_start_date: str, customer: Optional[str] = None) -> str:
    """
    Query HealthAxis GraphQL to find all Determinants sharing this base_name, 
    and identify the most recent one prior to the new_start_date.
    Customer is dynamically resolved per ticket/context (never hardcoded).
    """
    from shared.pipeline_config import normalize_customer
    cust = normalize_customer(customer)
    try:
        token = get_token(cust, _max_retries=1, _retry_wait=1)
        if not token:
            return None
    except Exception as e:
        print(f"Failed to get HealthAxis token for {cust}: {e}")
        return None
        
    try:
        data = search_determinants_graphql(token, cust, "DETERMINANT_ID", base_name, det_type="Benefits", page_number=1)
        results = data.get("data", {}).get("determinantSearch", {}).get("results", [])
        
        try:
            new_start = datetime.strptime(new_start_date.replace("-", ""), "%Y%m%d").date()
        except:
            try:
                new_start = datetime.strptime(new_start_date, "%m/%d/%Y").date()
            except:
                new_start = None
                
        valid_prior_bdids = []
        for r in results:
            if not r: continue
            det_id = r.get("determinantId", "")
            m = re.match(r"^.+?_(\d{6,8})_(\d{6,8})$", det_id)
            if m:
                try:
                    date_str = m.group(1)
                    if len(date_str) == 8:
                        eff = datetime.strptime(date_str, "%m%d%Y").date()
                    else:
                        eff = datetime.strptime(date_str, "%m%d%y").date()
                        
                    if new_start and eff < new_start:
                        valid_prior_bdids.append((eff, det_id))
                except:
                    pass
                    
        if valid_prior_bdids:
            valid_prior_bdids.sort(key=lambda x: x[0], reverse=True)
            return valid_prior_bdids[0][1]
            
        return None
        
    except Exception as e:
        print(f"HealthAxis GraphQL Query Failed: {e}")
        return None

# =====================================================================
# EDIT PLAN VALIDATION STUBS (Ready for production GraphQL wiring)
# =====================================================================

def check_plan_exists(plan_code: str) -> bool:
    return True

def check_determinant_exists(plan_code: str, network: str, determinant: str) -> bool:
    return True

def get_db_determinant_data(plan_code: str, network: str, determinant: str) -> dict:
    return {}

def filter_delta_against_db(plan_code: str, network: str, determinant: str, spreadsheet_data: dict) -> dict:
    if not check_determinant_exists(plan_code, network, determinant): return {}
    db_data = get_db_determinant_data(plan_code, network, determinant)
    if not db_data: return spreadsheet_data
        
    true_delta = {}
    for field, new_val in spreadsheet_data.items():
        if field not in db_data:
            true_delta[field] = new_val
        else:
            db_val_str = str(db_data[field]).strip().upper()
            new_val_str = str(new_val).strip().upper() if not isinstance(new_val, list) else str(new_val[0]).strip().upper()
            if db_val_str != new_val_str:
                true_delta[field] = new_val
    return true_delta

# =====================================================================
# EDIT CONTRACT VALIDATION STUBS
# =====================================================================

def check_contract_exists(contract_id: str) -> bool:
    return True

def get_db_contract_data(contract_id: str) -> dict:
    return {}

def filter_contract_delta(contract_id: str, spreadsheet_data: dict) -> dict:
    if not check_contract_exists(contract_id): return {}
    db_data = get_db_contract_data(contract_id)
    if not db_data: return spreadsheet_data
    
    true_delta = {}
    for field, new_val in spreadsheet_data.items():
        if field not in db_data or str(db_data[field]).strip().upper() != str(new_val).strip().upper():
            true_delta[field] = new_val
    return true_delta

# =====================================================================
# EDIT DETERMINANT VALIDATION STUBS
# =====================================================================

def check_base_determinant_exists(determinant: str) -> bool:
    return True

def get_db_determinant_attributes(determinant: str, source_table: str, subsource: str) -> list:
    return []

def filter_determinant_attributes_delta(determinant: str, source_table: str, subsource: str, spreadsheet_values: list) -> list:
    if not check_base_determinant_exists(determinant): return []
    db_values = get_db_determinant_attributes(determinant, source_table, subsource)
    if not db_values: return spreadsheet_values
    
    db_vals_upper = [str(v).strip().upper() for v in db_values]
    true_delta = [v for v in spreadsheet_values if str(v).strip().upper() not in db_vals_upper]
    return true_delta
