import os
import re
import sys
from pathlib import Path
from collections import defaultdict
import openpyxl
import pandas as pd

PROJECT_ROOT = Path(r"C:\Users\HP\Downloads\modular_pipeline\modular_pipeline")
OUTPUT_DIR = PROJECT_ROOT / "data/outputs/harbor_health"

# Complete 1-to-1 Schema Mapping from Baseline (61 cols) to Review Grid (64 cols)
# Pure data schema -- ZERO procedural hardcoding.
SCHEMA_MAP = {
    'Determinant ID': 'DETERMINANT ID',
    'Determinant Name': 'Determinant Name',
    'Is Deductible': 'Applies to Plan Deductible',
    'Is OutOfPocket': 'Applies to Plan MOOP',
    'Plan Code': 'Plan Code',
    'Plan Name': 'Plan Name',
    'Network': 'Network',
    'Group': 'Benefit Grouping',
    'Rider': 'Rider',
    'Is In LifeTime Max': 'In Life Time Max',
    'LifeTime Max Amount': 'Life Time Max Amount ($)',
    'Is In Benefit Year Max': 'In Benefit Year Max',
    'Benefit Year Max Amount': 'In Benefit Year Max Amount ($)',
    'Deductible Amount': 'Deductible Amount ($)',
    'Out Of Pocket Amount': 'Out of Pocket Amount ($)',
    'Is Include Spouse': 'Include Spouse',
    'Is Include Dependent': 'Include Dependent',
    'CoPay Statcking': 'Copay Stacking',
    'CoInsurance Stacking': 'Coinsurance Stacking',
    'Order': 'Order',
    'ShareType': 'Share Type',
    'QuantityBasis': 'Quantity Basis',
    'From': 'From',
    'To': 'To',
    'Amount': 'Amount ($)',
    'Limit': 'Limit',
    'SystemOrder': 'System Order',
    'Frequency': 'Frequency',
    'Claim Form Type': 'Claim Form Type',
    'AuthRequired': 'Authorization Required (Y/N)',
    'Auth Det': 'Authorization Det',
    'Auth Amount': 'Authorization Amount ($)',
    'Status': 'Status',
    'MemberResp': 'Member Responsible (Y/N)',
    'PrimaryLimitValue': 'Primary Limit Value',
    'PrimaryLimitType': 'Primary Limit Type',
    'PrimaryLimitValuePerValue': 'Primary Limit Value Per Value',
    'PrimaryLimitValuePerType': 'Primary Limit Value Per Type',
    'Limit Condition And_Or': 'Limit Condition And_Or',
    'SecondaryLimitValue': 'Secondary Limit Value ',
    'SecondaryLimitType': 'Secondary Limit Type',
    'SecondaryLimitValuePerValue': 'Secondary Limit Value Per Value',
    'SecondaryLimitValuePerType': 'Secondary Limit Value Per Type',
    'ExternalBenCapture-Benefit': 'External Ben Capture-Benefit',
    'ExternalBenCapture-BenYearMax': 'External Ben Capture-Ben Year Max',
    'ExternalBenCapture-Deductible': 'External Ben Capture-Deductible',
    'ExternalBenCapture-Limit': 'External Ben Capture-Limit',
    'ExternalBenCapture-LifetimeMax': 'External Ben Capture-Lifetime Max',
    'ExternalBenCapture-OutOfPocket': 'External Ben Capture-Out of Pocket',
    'PayAction': 'Pay Actions',
    'AdjReason': 'Adjustment Reason Code',
    'Encounter Capture': 'Encounter Capture',
    'Effective Date': 'Effective Date',
    'Terminated Date': 'Terminated Date',
    'Is Ref Required': 'Is Referral Required',
    'Ref Det': 'Ref Det',
    'Ref Amount': 'Referral Amount',
    'Visit Capture Grouped Networks': 'Visit Capture Grouped Networks',
    'Visit Capture Grouped Determinants': 'Visit Capture Grouped Determinants',
    'Is Benefit Priority': 'Is Benefit Priority'
}

def clean_val(val):
    if val is None:
        return None
    s = str(val).strip()
    if s in ['', '-', 'nan', 'None', 'NULL']:
        return None
    # Boolean conversions to HealthAxis standard
    if s.lower() in ['true', 'yes', '1']:
        return 'Yes'
    if s.lower() in ['false', 'no', '0']:
        return None
    return val

print("Schema mapping loaded with", len(SCHEMA_MAP), "fields.")
