# ==============================================================================
# monthly_config.py
# Pusat Konfigurasi Spreadsheet, Kategori, dan Konstanta Dashboard Monthly BRI
# ==============================================================================

# 1. SPREADSHEET IDs (Arsitektur Multi-Source)
V2_SPREADSHEET_ID = "1wHrh1783f4LRf0KxWQlu7ePrUXWwudfv0wyQoJ58li0"      # AIMS_MASTER_V2_DB
LEGACY_SPREADSHEET_ID = "1pApEIA9BEYEojW4a6Fvwykkf-z-UqeQ8u2pmrqQc340"  # DATA TARIKAN_MASTER_ATM (Input, Followup, Logistic)
SLM_SPREADSHEET_ID = "1lJUV1Ghbe5Z2jCY0dJ9YCQ999pzoLO5STmrGhuuTtFY" # ATM INTEGRATED MONITORING SYSTEM (SLM Visit Log)

# 2. NAMA WORKSHEET
SHEET_V2_MASTER = "AIMS_Master_V2"
SHEET_V2_SYNC = "Sync_Log"
SHEET_V2_GARANSI = "Status Garansi"

SHEET_SLM_LOG = "SLM Visit Log"

SHEET_LEGACY_INPUT = "Data_Input_Dashboard"
SHEET_LEGACY_FOLLOWUP = "Summary_Monitoring_Cash"

# 3. MENU NAVIGASI UTAMA (MRI Project Resmi Dihapus per Des 2026)
NAV_PAGES = [
    "Home",
    "Elastic",
    "Complain",
    "DF Repeat",
    "OUT Flm",
    "Logistic",
]

# 4. DEFINISI KATEGORI KETAT (Exact Match pada kolom KATEGORI uppercase)
# Kunci ini menjamin "DF REPEAT" tidak pernah mencampur "DF REPEAT GARANSI"
CATEGORIES = {
    "Elastic": {
        "exact_key": "ELASTIC",
        "calc_method": "freq",
        "has_followup": True,
        "accent": "#00529B",
    },
    "Complain": {
        "exact_key": "COMPLAIN",
        "calc_method": "complain",
        "has_followup": True,
        "accent": "#F37021",
    },
    "DF Repeat": {
        "exact_key": "DF REPEAT",
        "calc_method": "freq",
        "has_followup": False,
        "accent": "#0EA5E9",
    },
    "OUT Flm": {
        "exact_key": "OUT FLM",
        "calc_method": "freq",
        "has_followup": False,
        "accent": "#DC2626",
    },
}

# 5. LABEL SUMMARY TINDAKLANJUT
ACTION_LABELS = [
    "PERGANTIAN PART",
    "ENVIRONMENT",
    "REPAIR SPAREPART",
    "DLL",
]

# 6. ASET VISUAL & TEMA KORPORAT BRI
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
