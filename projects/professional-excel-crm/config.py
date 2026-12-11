"""Central configuration for the Professional Excel CRM.

Keep business defaults here so workbook builders do not hard-code them.
Client-editable workbook settings will be written to the Settings sheet later.
"""

PROJECT_NAME = "Professional Excel CRM"
PROJECT_VERSION = "0.1.0"

# Initial V1 record capacities. These are limits, not pre-created worksheet rows.
RECORD_CAPACITIES = {
    "leads": 1_000,
    "customers": 1_000,
    "deals": 2_000,
    "activities": 5_000,
    "tasks": 2_000,
    "sales_targets": 500,
    "import_staging": 1_000,
}

CAPACITY_WARNING_RATIO = 0.80

# Prefixes are permanent identifiers; sequence numbers must never be derived
# from worksheet row numbers.
ID_PREFIXES = {
    "leads": "LEAD",
    "customers": "CUST",
    "deals": "DEAL",
    "activities": "ACT",
    "tasks": "TASK",
    "sales_targets": "TGT",
}
ID_NUMBER_WIDTH = 4

DEFAULT_BUSINESS_SETTINGS = {
    "business_name": "",
    "currency_code": "USD",
    "currency_symbol": "$",
    "date_format": "dd-mmm-yyyy",
    "fiscal_year_start_month": 1,
    "default_country_region": "",
}

LEAD_SCORE_VALUES = {
    "Strong": 100,
    "Good": 70,
    "Weak": 30,
    "Unknown": None,
}
DEFAULT_LEAD_SCORE_WEIGHTS = {
    "need_fit": 0.25,
    "budget_fit": 0.25,
    "decision_authority": 0.25,
    "buying_timeline": 0.25,
}

DEAL_STAGE_PROBABILITIES = {
    "Discovery": 0.10,
    "Qualified": 0.25,
    "Proposal": 0.50,
    "Negotiation": 0.75,
    "Closed Won": 1.00,
    "Closed Lost": 0.00,
}

MONITORING_THRESHOLDS_DAYS = {
    "lead_inactivity": 14,
    "customer_inactivity": 60,
    "stale_open_deal": 30,
}

# Excel is the primary target. WPS is a secondary compatibility target.
# Native Excel/WPS testing is required before claiming full compatibility.
SUPPORTED_WORKBOOK_TARGETS = ("Microsoft Excel", "WPS Office")
