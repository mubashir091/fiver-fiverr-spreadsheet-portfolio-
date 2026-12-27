"""Central configuration for the Professional Excel CRM.

These are starting defaults for the approved Settings design. Client-editable
Settings tables and protected system metadata will be implemented separately.
"""
PROJECT_NAME = "Professional Excel CRM"
PROJECT_VERSION = "0.1.0"  # System-maintained workbook version source.

# Initial V1 record capacities. These are limits, not pre-created worksheet rows.
RECORD_CAPACITIES = {
    "leads": 1_000,
    "customers": 1_000,
    "contacts": 1_000,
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
    "contacts": "CONT",
    "deals": "DEAL",
    "activities": "ACT",
    "tasks": "TASK",
    "sales_targets": "TGT",
}
ID_NUMBER_WIDTH = 4

# These are workbook-wide display defaults, not an implemented Settings store.
# Reporting Currency Code remains authoritative; symbol is only a display aid.
DEFAULT_BUSINESS_SETTINGS = {
    "business_name": "",
    "currency_code": "USD",
    "currency_symbol": "$",
    "currency_decimal_places": 2,
    "date_format": "dd-mmm-yyyy",
    "default_report_period": "Current Month",
}

# Stable stage keys and outcome categories must survive display-label changes.
# Settings may customize Open stages/probabilities while preserving terminal
# Won/Lost meanings and their 100%/0% probabilities.
DEFAULT_DEAL_STAGES = (
    {"key": "discovery", "label": "Discovery", "probability": 0.10,
     "category": "Open", "active": True, "display_order": 1},
    {"key": "qualified", "label": "Qualified", "probability": 0.25,
     "category": "Open", "active": True, "display_order": 2},
    {"key": "proposal", "label": "Proposal", "probability": 0.50,
     "category": "Open", "active": True, "display_order": 3},
    {"key": "negotiation", "label": "Negotiation", "probability": 0.75,
     "category": "Open", "active": True, "display_order": 4},
    {"key": "closed_won", "label": "Closed Won", "probability": 1.00,
     "category": "Won", "active": True, "display_order": 5},
    {"key": "closed_lost", "label": "Closed Lost", "probability": 0.00,
     "category": "Lost", "active": True, "display_order": 6},
)

# Excel is the primary target. WPS is a secondary compatibility target.
# Native Excel/WPS testing is required before claiming full compatibility.
SUPPORTED_WORKBOOK_TARGETS = ("Microsoft Excel", "WPS Office")
