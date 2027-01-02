# ==============================================================================
# monthly_config.py
# Centralized Configuration: Spreadsheets, 3-Population Rules, & Corporate Theme
# ==============================================================================

# 1. SPREADSHEET IDs (Multi-Source Architecture)
V2_SPREADSHEET_ID = "1wHrh1783f4LRf0KxWQlu7ePrUXWwudfv0wyQoJ58li0"      # AIMS_MASTER_V2_DB (Read-Only, Never Modified)
LEGACY_SPREADSHEET_ID = "1pApEIA9BEYEojW4a6Fvwykkf-z-UqeQ8u2pmrqQc340"  # DATA TARIKAN_MASTER_ATM (Inputs, Follow-up, Logistics, Adjustments)
SLM_SPREADSHEET_ID = "1lJUV1Ghbe5Z2jCY0dJ9YCQ999pzoLO5STmrGhuuTtFY" # ATM INTEGRATED MONITORING SYSTEM (SLM Visit Log)

# 2. WORKSHEET NAMES
SHEET_V2_MASTER = "AIMS_Master_V2"
SHEET_V2_SYNC = "Sync_Log"
SHEET_V2_GARANSI = "Status Garansi"

SHEET_SLM_LOG = "SLM Visit Log"

SHEET_LEGACY_INPUT = "Data_Input_Dashboard"
SHEET_LEGACY_FOLLOWUP = "Summary_Monitoring_Cash"
SHEET_LEGACY_ADJUSTMENTS = "Manual_Adjustments"

# 3. MAIN NAVIGATION PAGES
NAV_PAGES = [
    "Home",
    "Elastic",
    "Complain",
    "DF Repeat",
    "OUT FLM",
    "Logistic",
]

# 4. STRICT CATEGORY RULES & 3-POPULATION WEEKLY MAPPING
CATEGORIES = {
    "Elastic": {
        "exact_key": "ELASTIC",
        "calc_method": "freq",
        "has_followup": True,
        "pop_key": "elastic_complain",
        "pop_label": "Non-Warranty CRO",
        "accent": "#00529B",
    },
    "Complain": {
        "exact_key": "COMPLAIN",
        "calc_method": "complain",
        "has_followup": True,
        "pop_key": "elastic_complain",
        "pop_label": "Non-Warranty CRO",
        "accent": "#F37021",
    },
    "DF Repeat": {
        "exact_key": "DF REPEAT",
        "calc_method": "freq",
        "has_followup": False,
        "pop_key": "df_repeat",
        "pop_label": "Non-Warranty CRO (Non-ECP)",
        "accent": "#0EA5E9",
    },
    "OUT FLM": {
        "exact_key": "OUT FLM",
        "calc_method": "freq",
        "has_followup": False,
        "pop_key": "out_flm",
        "pop_label": "All FLM Fleet (Warranty & Non-Warranty)",
        "accent": "#DC2626",
    },
}

# 5. FOLLOW-UP SUMMARY ACTION LABELS (100% ENGLISH)
ACTION_LABELS = [
    "PART REPLACEMENT",
    "ENVIRONMENT",
    "SPAREPART REPAIR",
    "OTHERS",
]

# 6. AUTO-TRANSLATION MAP FOR LEGACY SHEET FOLLOW-UP LABELS
FOLLOWUP_LABEL_TRANSLATIONS = {
    "belum lengkap": "Incomplete",
    "lengkap": "Complete",
    "jml tid komplain berulang": "Recurring Complaint TIDs",
    "jumlah tid komplain berulang": "Recurring Complaint TIDs",
    "df elastic atm hysoung": "DF Elastic ATM Hyosung",
    "elastic cash error (cash no taken, card jamed": "Elastic Cash Error (Cash Not Taken, Card Jammed)",
    "elastic cash error (cash no taken, card jamed)": "Elastic Cash Error (Cash Not Taken, Card Jammed)",
    "elastic cash error (error elastic jalin": "Elastic Cash Error (Jalin Elastic Error)",
    "elastic cash error (error elastic jalin)": "Elastic Cash Error (Jalin Elastic Error)",
}

# 7. VISUAL ASSETS & BRI CORPORATE PALETTE
LOCAL_LOGO_PATH = "logo_BRI.PNG"
BRI_LOGO_URL = "https://upload.wikimedia.org/wikipedia/commons/9/97/Logo_BRI.png"

COLORS = {
    "navy": "#002B5C",
    "blue": "#00529B",
    "orange": "#F37021",
    "gold": "#FBBF24",
    "red": "#DC2626",
    "green": "#059669",
    "slate": "#475569",
    "bg": "#F4F7FA",
    "border": "#E2E8F0",
}
