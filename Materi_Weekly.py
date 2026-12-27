import html
import os
import re
from datetime import datetime, timedelta, timezone
from decimal import Decimal, ROUND_HALF_UP

import gspread
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from google.oauth2.service_account import Credentials

from ui_dialogs import (
    build_problem_breakdown_html,
    show_risk_tier_dialog,
    show_tid_chronology_dialog,
)
from ui_styles import inject_corporate_css, render_fullscreen_button

# ==========================================
# 1. PAGE CONFIG, CONSTANTS & CONNECTION
# ==========================================
st.set_page_config(
    page_title="ATM Performance Monitoring",
    layout="wide",
    initial_sidebar_state="collapsed",
)

inject_corporate_css()

WIB_TZ = timezone(timedelta(hours=7))

MASTER_V2_SS_ID = "1wHrh1783f4LRf0KxWQlu7ePrUXWwudfv0wyQoJ58li0"
SUPPORT_SS_ID = "1pApEIA9BEYEojW4a6Fvwykkf-z-UqeQ8u2pmrqQc340"
SLM_SS_ID = "1lJUV1Ghbe5Z2jCY0dJ9YCQ999pzoLO5STmrGhuuTtFY"

BACKUP_FILE_V2 = "backup_AIMS_Master_V2.csv"
MRI_STATUS_VALUE = "MRI2026"
GARANSI_TARGET = "NON GARANSI - CRO"
PORTAL_JENIS_TARGET = "TID NON ECP"
PORTAL_ECH_TARGET = "ATM"

CORE_CATEGORIES = ["ELASTIC", "COMPLAIN", "DF REPEAT", "OUT FLM"]
MONITORED_SYNC_CATEGORIES = ["Elastic", "Complain", "DF Repeat", "OUT Flm"]

# Case-sensitive WebApp_Notes contract (100% synced with WeeklyPresent.gs)
NOTES_CAT_KEY_MAP = {
    "ELASTIC": "elastic",
    "COMPLAIN": "complain",
    "DF REPEAT": "dfRepeat",
    "OUT FLM": "outFlm",
}

MONTH_NAMES = [
    "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December",
]
MONTH_SHORTS = [
    "Jan", "Feb", "Mar", "Apr", "May", "Jun",
    "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
]
MONTH_MAP = {
    "january": 1, "januari": 1, "jan": 1,
    "february": 2, "februari": 2, "feb": 2,
    "march": 3, "maret": 3, "mar": 3,
    "april": 4, "apr": 4,
    "may": 5, "mei": 5,
    "june": 6, "juni": 6, "jun": 6,
    "july": 7, "juli": 7, "jul": 7,
    "august": 8, "agustus": 8, "aug": 8, "agt": 8,
    "september": 9, "sep": 9, "sept": 9,
    "october": 10, "oktober": 10, "oct": 10, "okt": 10,
    "november": 11, "nov": 11,
    "december": 12, "desember": 12, "dec": 12, "des": 12,
}


@st.cache_resource
def get_gspread_client():
    scopes = ["https://www.googleapis.com/auth/spreadsheets"]
    try:
        creds_dict = st.secrets["gcp_service_account"]
        creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
    except Exception:
        creds = Credentials.from_service_account_file("credentials.json", scopes=scopes)
    return gspread.authorize(creds)


client = get_gspread_client()

# ==========================================
# 2. HELPER FUNCTIONS (PARSING, ROUNDING, FORMATTERS)
# ==========================================
def esc(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    return html.escape(str(val), quote=True)


def js_round(val):
    """Half-up rounding identical to Math.round() in the GAS Web App."""
    try:
        return int(Decimal(str(float(val))).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    except Exception:
        return 0


def fmt_vis(val, is_visible=True):
    if not is_visible or pd.isna(val):
        return ""
    try:
        num = float(val)
        if num == 0:
            return ""
        return f"{int(num):,}" if num == int(num) else str(num)
    except Exception:
        s = str(val).strip()
        return "" if s in ("", "-", "–", "—") else esc(s)


def format_mom_badge_html(curr_val, prev_val, title_tip=""):
    if prev_val == 0 and curr_val == 0:
        txt, cls = "0.00% MoM", "neutral"
    elif prev_val == 0 and curr_val > 0:
        txt, cls = "New MoM", "bad"
    else:
        pct = ((float(curr_val) - float(prev_val)) / float(prev_val)) * 100.0
        sign = "+" if pct > 0 else ""
        txt = f"{sign}{pct:.2f}% MoM"
        cls = "bad" if pct > 0 else ("good" if pct < 0 else "neutral")
    return f"<span class='mom-badge {cls}' title='{esc(title_tip)}'>{esc(txt)}</span>"


def format_ratio_badge(hit_val, tid_count, nat_avg_ratio):
    if tid_count <= 0:
        return "<span class='ratio-badge na' title='Branch TID count not available'>-</span>"
    ratio = float(hit_val) / float(tid_count)
    tip = f"{int(hit_val)} hits ÷ {int(tid_count)} TIDs (National Avg: {nat_avg_ratio:.2f})"
    if nat_avg_ratio > 0 and ratio > nat_avg_ratio * 1.5:
        cls = "high"
    elif nat_avg_ratio > 0 and ratio > nat_avg_ratio:
        cls = "mid"
    else:
        cls = "low"
    return f"<span class='ratio-badge {cls}' title='{esc(tip)}'>{ratio:.2f}</span>"


def compute_non_overlapping_positions(y_prev_list, y_curr_list, max_y):
    pos_prev, pos_curr = [], []
    low_thresh = float(max_y) * 0.14
    for vp, vc in zip(y_prev_list, y_curr_list):
        low_val = min(float(vp), float(vc))
        if low_val > 0 and low_val < low_thresh:
            if float(vc) >= float(vp):
                pos_curr.append("top right")
                pos_prev.append("top left")
            else:
                pos_prev.append("top right")
                pos_curr.append("top left")
        else:
            if float(vc) >= float(vp):
                pos_curr.append("top center")
                pos_prev.append("bottom center")
            else:
                pos_prev.append("top center")
                pos_curr.append("bottom center")
    return pos_prev, pos_curr


def clean_display_str(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = str(val).strip()
    return "" if s in ("-", "–", "—", "nan", "None") else s


def clean_branch_name(val):
    s = clean_display_str(val)
    return re.sub(r"^KEJAR\s+", "", s, flags=re.IGNORECASE).strip().upper()


def normalize_tid(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    return re.sub(r"\.0$", "", str(val).strip()).upper()


def normalize_upper_space(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    return re.sub(r"\s+", " ", str(val).strip()).upper()


def normalize_detail_problem(val):
    s = clean_display_str(val)
    if not s:
        return ""
    norm = re.sub(r"\s+", " ", s).upper()
    if norm == "CARDREADER":
        return "CARD READER"
    return norm


def extract_time_info(val):
    """Extract (hour: int|None, hhmm: str) from WAKTU INSERT for Night Shift & TID Timeline."""
    s = clean_display_str(val)
    if not s:
        return None, ""
    m = re.search(r"(?:^|[\sT])(\d{1,2}):(\d{2})(?::\d{2})?(?:\s*(AM|PM))?", s, flags=re.IGNORECASE)
    if not m:
        return None, ""
    hr = int(m.group(1))
    mn = int(m.group(2))
    ampm = m.group(3).upper() if m.group(3) else ""
    if ampm == "PM" and hr < 12:
        hr += 12
    elif ampm == "AM" and hr == 12:
        hr = 0
    if 0 <= hr <= 23 and 0 <= mn <= 59:
        return hr, f"{hr:02d}:{mn:02d}"
    return None, ""


def normalize_week(val):
    s = re.sub(r"\s+", "", str(val or "").strip().upper())
    if s in ("W1", "WEEK1", "1"):
        return "W1"
    if s in ("W2", "WEEK2", "2"):
        return "W2"
    if s in ("W3", "WEEK3", "3"):
        return "W3"
    if s in ("W4", "WEEK4", "4"):
        return "W4"
    return s


def parse_flexible_date(val, dayfirst_fallback=False):
    s = clean_display_str(val)
    if not s:
        return None
    m_iso = re.match(r"^(\d{4})[-/](\d{1,2})[-/](\d{1,2})", s)
    if m_iso:
        try:
            return datetime(int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3)))
        except ValueError:
            return None

    m_parts = re.match(r"^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})", s)
    if m_parts:
        p1, p2, yr = int(m_parts.group(1)), int(m_parts.group(2)), int(m_parts.group(3))
        if yr < 100:
            yr += 2000
        if p1 > 12:
            day, month = p1, p2
        elif p2 > 12:
            month, day = p1, p2
        elif dayfirst_fallback:
            day, month = p1, p2
        else:
            month, day = p1, p2
        try:
            return datetime(yr, month, day)
        except ValueError:
            return None

    m_txt = re.match(r"^(\d{1,2})[\s\-]+([A-Za-z]+)[\s\-]+(\d{2,4})", s)
    if m_txt:
        mo = MONTH_MAP.get(m_txt.group(2).lower(), 0)
        if mo:
            yr = int(m_txt.group(3))
            if yr < 100:
                yr += 2000
            try:
                return datetime(yr, mo, int(m_txt.group(1)))
            except ValueError:
                return None

    dt = pd.to_datetime(s, dayfirst=dayfirst_fallback, errors="coerce")
    return dt.to_pydatetime() if pd.notna(dt) else None


def extract_period_key(raw_periode, raw_tanggal, raw_bulan):
    p_str = clean_display_str(raw_periode)
    if re.match(r"^\d{4}-\d{2}$", p_str):
        return p_str
    m_p_iso = re.match(r"^(\d{4})[-/](\d{2})[-/]\d{1,2}", p_str)
    if m_p_iso:
        return f"{m_p_iso.group(1)}-{m_p_iso.group(2)}"

    dt = parse_flexible_date(raw_tanggal, dayfirst_fallback=False)
    bulan_str = clean_display_str(raw_bulan).lower()
    month_num = MONTH_MAP.get(bulan_str, 0)
    year_num = dt.year if dt else 0
    if not month_num and dt:
        month_num = dt.month
    if not month_num or not year_num:
        return ""
    if dt and month_num == 1 and dt.month == 12 and dt.day == 31:
        year_num += 1
    return f"{year_num}-{month_num:02d}"


def parse_period_meta(period_key):
    try:
        yr_s, mo_s = str(period_key).split("-")
        yr, mo = int(yr_s), int(mo_s)
        return {
            "year": yr,
            "month": mo,
            "label": f"{MONTH_NAMES[mo - 1]} {yr}",
            "short": MONTH_SHORTS[mo - 1],
        }
    except Exception:
        return {"year": 2026, "month": 1, "label": str(period_key), "short": str(period_key)[:3]}


def get_prev_period_key(period_key):
    meta = parse_period_meta(period_key)
    if meta["month"] == 1:
        return f"{meta['year'] - 1}-12"
    return f"{meta['year']}-{meta['month'] - 1:02d}"


def format_short_sync_time(raw):
    s = clean_display_str(raw)
    if not s:
        return "-"
    m_iso = re.match(r"^(\d{4})-(\d{2})-(\d{2})[\sT]+(\d{2}):(\d{2})", s)
    if m_iso:
        return f"{m_iso.group(3)}/{m_iso.group(2)} {m_iso.group(4)}:{m_iso.group(5)}"
    m_dmy = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{2,4})\s+(\d{1,2}):(\d{2})", s)
    if m_dmy:
        return f"{int(m_dmy.group(1)):02d}/{int(m_dmy.group(2)):02d} {int(m_dmy.group(4)):02d}:{m_dmy.group(5)}"
    return s


def get_val_metric_series(df_sub, cat_upper):
    if cat_upper == "COMPLAIN" and "JUMLAH_COMPLAIN" in df_sub.columns:
        return pd.to_numeric(df_sub["JUMLAH_COMPLAIN"], errors="coerce").fillna(0)
    return pd.Series(1, index=df_sub.index)


# ==========================================
# 3. DATA LOADERS (TRIPLE-SPREADSHEET V2 + DAY_NUM & TIME_HHMM)
# ==========================================
@st.cache_data(ttl=900, show_spinner=False)
def load_data_gspread(spreadsheet_id, worksheet_name, range_name=None):
    try:
        sh = client.open_by_key(spreadsheet_id)
        ws = sh.worksheet(worksheet_name)
        data = ws.get(range_name) if range_name else ws.get_all_values()

        if not data or len(data) < 2:
            return pd.DataFrame()

        headers = [re.sub(r"\s+", " ", str(h).strip().upper()) for h in data[0]]
        max_cols = len(headers)
        rows_norm = []
        for row in data[1:]:
            if len(row) > max_cols:
                rows_norm.append(row[:max_cols])
            elif len(row) < max_cols:
                rows_norm.append(row + [""] * (max_cols - len(row)))
            else:
                rows_norm.append(row)

        df = pd.DataFrame(rows_norm, columns=headers)
        df = df.loc[:, ~df.columns.duplicated()]
        df = df.loc[:, df.columns != ""]
        if df.empty:
            return df

        if "TID" in df.columns:
            df["TID"] = df["TID"].map(normalize_tid)
        return df
    except Exception as e:
        st.error(f"Failed to load '{worksheet_name}': {e}")
        return pd.DataFrame()


def normalize_master_v2(df_raw):
    if df_raw.empty:
        return pd.DataFrame()

    df = df_raw.copy()
    for col in [
        "TANGGAL", "PERIODE", "BULAN", "WEEK", "TID",
        "LOKASI", "CABANG", "WAKTU INSERT", "KATEGORI",
        "JUMLAH_COMPLAIN", "STATUS PROJECT", "DETAIL_PROBLEM",
    ]:
        if col not in df.columns:
            if col == "STATUS PROJECT" and "STATUS_PROJECT" in df.columns:
                df["STATUS PROJECT"] = df["STATUS_PROJECT"]
            elif col == "JUMLAH_COMPLAIN" and "JUMLAH COMPLAIN" in df.columns:
                df["JUMLAH_COMPLAIN"] = df["JUMLAH COMPLAIN"]
            elif col == "DETAIL_PROBLEM" and "DETAIL PROBLEM" in df.columns:
                df["DETAIL_PROBLEM"] = df["DETAIL PROBLEM"]
            elif col == "WAKTU INSERT" and "WAKTU_INSERT" in df.columns:
                df["WAKTU INSERT"] = df["WAKTU_INSERT"]
            else:
                df[col] = ""

    df["TID"] = df["TID"].map(normalize_tid)
    df["KATEGORI"] = df["KATEGORI"].astype(str).str.strip().str.upper().str.replace(r"\s+", " ", regex=True)
    df["LOKASI"] = df["LOKASI"].map(clean_display_str)
    df["CABANG"] = df["CABANG"].map(clean_branch_name)
    df["DETAIL_PROBLEM"] = df["DETAIL_PROBLEM"].map(normalize_detail_problem)
    df["STATUS_PROJECT_NORM"] = (
        df["STATUS PROJECT"].astype(str).str.strip().str.upper().str.replace(r"\s+", "", regex=True)
    )
    df["JUMLAH_COMPLAIN"] = pd.to_numeric(df["JUMLAH_COMPLAIN"], errors="coerce").fillna(0)

    time_pairs = [extract_time_info(v) for v in df["WAKTU INSERT"]]
    df["TIME_HHMM"] = [tp[1] for tp in time_pairs]
    df["IS_NIGHT"] = [1 if (tp[0] is not None and (tp[0] >= 21 or tp[0] <= 6)) else 0 for tp in time_pairs]

    df["PERIODE_KEY"] = [
        extract_period_key(p, t, b)
        for p, t, b in zip(df["PERIODE"], df["TANGGAL"], df["BULAN"])
    ]

    day_nums = []
    weeks_clean = []
    for wk_raw, tgl_raw, ins_raw in zip(df["WEEK"], df["TANGGAL"], df["WAKTU INSERT"]):
        dt = parse_flexible_date(tgl_raw, dayfirst_fallback=False)
        if dt is None:
            dt = parse_flexible_date(ins_raw, dayfirst_fallback=False)
        d_num = dt.day if dt else 0
        day_nums.append(d_num)

        wk = normalize_week(wk_raw)
        if wk not in ("W1", "W2", "W3", "W4") and d_num > 0:
            wk = "W1" if d_num <= 7 else ("W2" if d_num <= 14 else ("W3" if d_num <= 21 else "W4"))
        weeks_clean.append(wk)

    df["DAY_NUM"] = day_nums
    df["WEEK_CLN"] = weeks_clean

    df = df[df["KATEGORI"].isin(CORE_CATEGORIES)].copy()
    df = df[df["PERIODE_KEY"] != ""].copy()
    return df


@st.cache_data(ttl=900, show_spinner=False)
def load_master_v2_with_fallback():
    df_fresh_raw = load_data_gspread(MASTER_V2_SS_ID, "AIMS_Master_V2")
    df_fresh = normalize_master_v2(df_fresh_raw)
    warnings_list = []

    if df_fresh.empty or "KATEGORI" not in df_fresh.columns:
        if os.path.exists(BACKUP_FILE_V2):
            warnings_list.append(
                "⚠️ Critical Warning: Fetch from AIMS_Master_V2 is empty/failed. Using 100% Local Backup V2."
            )
            try:
                df_bkp = pd.read_csv(BACKUP_FILE_V2, dtype=str)
                return normalize_master_v2(df_bkp), warnings_list
            except Exception as e:
                warnings_list.append(f"⚠️ Failed to read Local Backup V2: {e}")
                return df_fresh, warnings_list
        return df_fresh, ["⚠️ Warning: AIMS_Master_V2 data is empty and Local Backup V2 is not available."]

    df_final = df_fresh.copy()
    missing_cats = [cat for cat in CORE_CATEGORIES if df_fresh[df_fresh["KATEGORI"] == cat].empty]

    if missing_cats and os.path.exists(BACKUP_FILE_V2):
        try:
            df_bkp = normalize_master_v2(pd.read_csv(BACKUP_FILE_V2, dtype=str))
            for cat in missing_cats:
                df_cat_bkp = df_bkp[df_bkp["KATEGORI"] == cat]
                if not df_cat_bkp.empty:
                    df_final = pd.concat([df_final, df_cat_bkp], ignore_index=True)
                    warnings_list.append(
                        f"⚠️ Warning: Source category '{cat}' detected as EMPTY. Displaying '{cat}' data from Local Backup V2."
                    )
        except Exception:
            pass

    try:
        df_final.to_csv(BACKUP_FILE_V2, index=False)
    except Exception:
        pass

    return df_final, warnings_list


@st.cache_data(ttl=60, show_spinner=False)
def load_sync_log():
    result = {
        "available": False,
        "overall_status": "UNKNOWN",
        "portal_last_sync": "-",
        "hplus1_last_sync": "-",
        "fallback_cats": [],
    }
    try:
        sh = client.open_by_key(MASTER_V2_SS_ID)
        ws = sh.worksheet("Sync_Log")
        vals = ws.get("A2:F6")
        if not vals:
            return result

        latest_portal = ""
        latest_hplus1 = ""
        fallbacks = []
        monitored_found = 0

        for row in vals:
            row_pad = row + [""] * (6 - len(row))
            cat = clean_display_str(row_pad[0])
            status = clean_display_str(row_pad[1]).upper()
            last_success = clean_display_str(row_pad[4])
            if not cat:
                continue

            cat_lower = cat.lower()
            is_monitored = any(c.lower() == cat_lower for c in MONITORED_SYNC_CATEGORIES)
            if is_monitored:
                monitored_found += 1
                if status != "OK":
                    fallbacks.append(cat)

            if cat_lower in ("df repeat", "out flm", "cashout"):
                if last_success and (not latest_portal or last_success > latest_portal):
                    latest_portal = last_success
            elif cat_lower in ("elastic", "complain"):
                if last_success and (not latest_hplus1 or last_success > latest_hplus1):
                    latest_hplus1 = last_success

        result["available"] = monitored_found > 0
        result["fallback_cats"] = fallbacks
        result["overall_status"] = "FALLBACK" if fallbacks else ("OK" if monitored_found > 0 else "UNKNOWN")
        result["portal_last_sync"] = format_short_sync_time(latest_portal)
        result["hplus1_last_sync"] = format_short_sync_time(latest_hplus1)
    except Exception:
        result["overall_status"] = "ERROR"
    return result


@st.cache_data(ttl=900, show_spinner=False)
def load_status_garansi_populations():
    """3 Official ATM Population Sets from Status Garansi (536 / 470 / 608 ATMs)."""
    empty_res = {"cro": (0, {}), "df_repeat": (0, {}), "out_flm": (0, {})}
    df_g = load_data_gspread(MASTER_V2_SS_ID, "Status Garansi")
    if df_g.empty or "PENGELOLA_CPC" not in df_g.columns:
        return empty_res

    df_g = df_g.copy()
    df_g["CABANG_CLEAN"] = df_g["PENGELOLA_CPC"].map(clean_branch_name)

    def summarize_subset(df_sub):
        if df_sub.empty:
            return 0, {}
        if "TID" in df_sub.columns:
            df_sub = df_sub[df_sub["TID"] != ""].drop_duplicates(subset=["TID"], keep="first")
        tot = int(len(df_sub))
        br_counts = df_sub[df_sub["CABANG_CLEAN"] != ""].groupby("CABANG_CLEAN").size().to_dict()
        return tot, {k: int(v) for k, v in br_counts.items()}

    has_status = "STATUS GARANSI" in df_g.columns
    has_portal_cols = ("JENIS" in df_g.columns) and ("ECH" in df_g.columns)

    is_cro = (
        df_g["STATUS GARANSI"].map(normalize_upper_space) == GARANSI_TARGET
        if has_status
        else pd.Series(False, index=df_g.index)
    )
    is_non_ecp_atm = (
        (df_g["JENIS"].map(normalize_upper_space) == PORTAL_JENIS_TARGET)
        & (df_g["ECH"].map(normalize_upper_space) == PORTAL_ECH_TARGET)
        if has_portal_cols
        else pd.Series(False, index=df_g.index)
    )

    cro_res = summarize_subset(df_g[is_cro]) if has_status else (0, {})
    if has_portal_cols:
        out_flm_res = summarize_subset(df_g[is_non_ecp_atm])
        df_repeat_res = summarize_subset(df_g[is_cro & is_non_ecp_atm]) if has_status else out_flm_res
    else:
        out_flm_res = cro_res
        df_repeat_res = cro_res

    return {"cro": cro_res, "df_repeat": df_repeat_res, "out_flm": out_flm_res}


@st.cache_data(ttl=900, show_spinner=False)
def load_ref_mri_tids():
    df_ref = load_data_gspread(MASTER_V2_SS_ID, "Ref_Status_Project")
    if df_ref.empty or "TID" not in df_ref.columns:
        return 0, set()

    df_ref = df_ref[df_ref["TID"] != ""].copy()
    if "STATUS PROJECT" in df_ref.columns:
        df_ref["SP_NORM"] = df_ref["STATUS PROJECT"].astype(str).str.strip().str.upper().str.replace(r"\s+", "", regex=True)
        df_ref = df_ref[df_ref["SP_NORM"] == MRI_STATUS_VALUE]

    mri_set = set(df_ref["TID"].unique().tolist())
    return len(mri_set), mri_set


@st.cache_data(ttl=900, show_spinner=False)
def load_slm_visit_log():
    try:
        sh = client.open_by_key(SLM_SS_ID)
        ws = sh.worksheet("SLM Visit Log")
        data = ws.get("B:F")
    except Exception as e:
        st.warning(f"⚠️ Failed to read external SLM Visit Log (check Service Account Viewer access): {e}")
        return {}, {}

    if not data or len(data) < 2:
        return {}, {}

    max_valid_year = datetime.now(WIB_TZ).year + 1
    visit_map = {}

    for row in data[1:]:
        try:
            row_pad = row + [""] * max(0, 5 - len(row))
            tid = normalize_tid(row_pad[0])
            if not tid:
                continue
            dt = parse_flexible_date(row_pad[3], dayfirst_fallback=True)
            if not dt:
                continue

            # Compare naive datetime directly (OS-safe on Windows & Linux, avoids Errno 22)
            dt_cmp = dt.replace(tzinfo=None)
            if not (2015 <= dt_cmp.year <= max_valid_year):
                continue

            tgl_str = f"{dt_cmp.day:02d}/{dt_cmp.month:02d}/{dt_cmp.year:04d}"
            if tid not in visit_map or dt_cmp >= visit_map[tid][0]:
                visit_map[tid] = (dt_cmp, tgl_str, clean_display_str(row_pad[4]))
        except Exception:
            continue

    dict_tgl = {tid: v[1] for tid, v in visit_map.items()}
    dict_act = {tid: (v[2] if v[2] else "No action details available") for tid, v in visit_map.items()}
    return dict_tgl, dict_act


@st.cache_data(ttl=30, show_spinner=False)
def load_webapp_notes():
    notes_dict = {}
    try:
        sh = client.open_by_key(SUPPORT_SS_ID)
        try:
            ws = sh.worksheet("WebApp_Notes")
        except gspread.WorksheetNotFound:
            return notes_dict

        vals = ws.get("A2:E")
        if not vals:
            return notes_dict

        for row in vals:
            row_pad = row + [""] * (5 - len(row))
            pk = str(row_pad[0] or "").strip()
            cat = str(row_pad[1] or "").strip()
            if pk and cat:
                notes_dict[(pk, cat.lower())] = {
                    "analisa": str(row_pad[2] or ""),
                    "solusi": str(row_pad[3] or ""),
                    "updated_at": str(row_pad[4] or ""),
                }
    except Exception as e:
        st.warning(f"⚠️ Failed to read WebApp_Notes: {e}")
    return notes_dict


def save_webapp_note(period_key, cat_key, analisa, solusi):
    sh = client.open_by_key(SUPPORT_SS_ID)
    try:
        ws = sh.worksheet("WebApp_Notes")
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title="WebApp_Notes", rows=200, cols=5)
        ws.update(range_name="A1:E1", values=[["Period_Key", "Category", "Analisa", "Solusi", "Updated_At"]])

    timestamp = datetime.now(WIB_TZ).strftime("%d/%m/%Y %H:%M") + " WIB"
    clean_period = str(period_key).strip()
    clean_cat = str(cat_key).strip()

    existing_keys = ws.get("A2:B")
    target_row = -1
    for i, r in enumerate(existing_keys):
        r_pad = r + [""] * (2 - len(r))
        if str(r_pad[0]).strip() == clean_period and str(r_pad[1]).strip().lower() == clean_cat.lower():
            target_row = i + 2
            break

    row_values = [clean_period, clean_cat, str(analisa or ""), str(solusi or ""), timestamp]
    if target_row > 0:
        ws.update(range_name=f"A{target_row}:E{target_row}", values=[row_values])
    else:
        ws.append_row(row_values, value_input_option="USER_ENTERED")

    load_webapp_notes.clear()
    return timestamp


# ==========================================
# 4. MAIN DATA LOAD & LIVE HEADER TICKER
# ==========================================
df_master, master_warnings = load_master_v2_with_fallback()
sync_info = load_sync_log()

now_wib = datetime.now(WIB_TZ)
current_date_full = now_wib.strftime("%A, %d %B %Y")
current_date_header = current_date_full.upper()

if sync_info["overall_status"] == "OK":
    dot_cls = "ok"
    sync_badge = f"SYNC DB: OK &nbsp;|&nbsp; PORTAL: {esc(sync_info['portal_last_sync'])} &nbsp;|&nbsp; H+1: {esc(sync_info['hplus1_last_sync'])}"
elif sync_info["overall_status"] == "FALLBACK":
    dot_cls = "fallback"
    fb_str = ", ".join(sync_info["fallback_cats"]) if sync_info["fallback_cats"] else "CHECK LOG"
    sync_badge = f"SYNC DB: FALLBACK ({esc(fb_str)}) &nbsp;|&nbsp; PORTAL: {esc(sync_info['portal_last_sync'])} &nbsp;|&nbsp; H+1: {esc(sync_info['hplus1_last_sync'])}"
else:
    dot_cls = "unknown"
    sync_badge = f"SYNC DB: {esc(sync_info['overall_status'])}"

st.markdown(
    f"<div class='main-header'>"
    f"<div style='display: flex; align-items: center; white-space: nowrap;'>"
    f"<img src='https://upload.wikimedia.org/wikipedia/commons/9/97/Logo_BRI.png' style='height: 26px; filter: brightness(0) invert(1);' alt='BRI Logo'>"
    f"<span class='header-title-text' style='margin-left: 14px; padding-left: 14px; border-left: 2px solid #E86A1F; color: #FFFFFF; font-weight: 800; font-size: 17px; letter-spacing: 1.5px;'>WEEKLY ATM PERFORMANCE REVIEW</span>"
    f"</div>"
    f"<div class='info-ticker-container'><div class='info-ticker-text'>"
    f"<span class='status-dot {dot_cls}'></span>{sync_badge} &nbsp; | &nbsp; "
    f"WIB DATE: {current_date_header} &nbsp; | &nbsp; "
    f"BANK BRI MONITORING ACTIVE &nbsp; | &nbsp; "
    f"<span style='color: #FFD24C; font-weight: 800; letter-spacing: 1px;'>PT KELOLA JASA ARTHA</span>"
    f"</div></div></div>",
    unsafe_allow_html=True,
)

for msg in master_warnings:
    st.warning(msg)

# ==========================================
# 5. NAVIGATION, BRANCH FILTER, PERIOD & FULLSCREEN
# ==========================================
kategori_valid = ["Elastic", "Complain", "DF Repeat", "OUT Flm"]

available_periods = (
    sorted(df_master["PERIODE_KEY"].dropna().unique().tolist(), reverse=True)
    if not df_master.empty and "PERIODE_KEY" in df_master.columns
    else [now_wib.strftime("%Y-%m")]
)
period_label_map = {pk: parse_period_meta(pk)["label"] for pk in available_periods}

col_nav, col_branch_top, col_filter1, col_filter2, col_refresh, col_fs = st.columns(
    [5.35, 1.45, 1.25, 0.70, 0.42, 0.83],
    vertical_alignment="center",
)

with col_nav:
    menu_list = ["Home", "⭐ MRI PROJECT", "Elastic", "Complain", "DF Repeat", "OUT Flm", "Logistics"]
    menu_pilihan = st.radio("Nav", menu_list, horizontal=True, label_visibility="collapsed", index=0)

with col_filter1:
    selected_period = st.selectbox(
        "Period",
        options=available_periods,
        format_func=lambda pk: period_label_map.get(pk, pk),
        index=0,
        label_visibility="collapsed",
    )

prev_period = get_prev_period_key(selected_period)
curr_meta = parse_period_meta(selected_period)
prev_meta = parse_period_meta(prev_period)

week_options = ["W1", "W2", "W3", "W4", "TOTAL"]
if not df_master.empty:
    df_p_active = df_master[df_master["PERIODE_KEY"] == selected_period]
    present_weeks = [w for w in ["W1", "W2", "W3", "W4"] if not df_p_active[df_p_active["WEEK_CLN"] == w].empty]
else:
    present_weeks = []

default_week = present_weeks[-1] if present_weeks else "TOTAL"
default_week_idx = week_options.index(default_week)

with col_filter2:
    selected_week = st.selectbox(
        "Week",
        week_options,
        index=default_week_idx,
        key=f"week_sel_{selected_period}",
        label_visibility="collapsed",
    )

with col_refresh:
    if st.button("🔄", key="btn_top_refresh", help="Refresh all data from Spreadsheet (bypass cache)", use_container_width=True):
        st.cache_data.clear()
        st.rerun()

with col_fs:
    render_fullscreen_button()

if selected_week == "TOTAL":
    active_weeks = ["W1", "W2", "W3", "W4"]
else:
    week_order = ["W1", "W2", "W3", "W4"]
    active_weeks = week_order[: week_order.index(selected_week) + 1]

show_w1, show_w2 = "W1" in active_weeks, "W2" in active_weeks
show_w3, show_w4 = "W3" in active_weeks, "W4" in active_weeks

selected_branch = "All Branches"
with col_branch_top:
    if menu_pilihan in kategori_valid:
        cat_u_top = menu_pilihan.upper()
        sort_col_top = "TOTAL" if selected_week == "TOTAL" else selected_week
        branch_hit_map_top = {}
        branch_opts_top = ["All Branches"]

        if not df_master.empty:
            df_cat_top = df_master[
                (df_master["KATEGORI"] == cat_u_top)
                & (df_master["PERIODE_KEY"] == selected_period)
                & (df_master["WEEK_CLN"].isin(active_weeks))
            ].copy()
            if not df_cat_top.empty:
                df_cat_top["VAL_METRIC"] = get_val_metric_series(df_cat_top, cat_u_top)
                df_cat_top = df_cat_top[(df_cat_top["VAL_METRIC"] > 0) & (df_cat_top["CABANG"] != "")]
                if not df_cat_top.empty:
                    piv_b_top = df_cat_top.pivot_table(
                        index="CABANG", columns="WEEK_CLN", values="VAL_METRIC", aggfunc="sum", fill_value=0
                    )
                    for w in ["W1", "W2", "W3", "W4"]:
                        if w not in piv_b_top.columns:
                            piv_b_top[w] = 0
                    piv_b_top["TOTAL"] = piv_b_top[active_weeks].sum(axis=1)
                    piv_b_top = piv_b_top[piv_b_top[sort_col_top] > 0].sort_values(
                        by=[sort_col_top, "TOTAL"], ascending=[False, False]
                    )
                    branch_hit_map_top = piv_b_top[sort_col_top].astype(int).to_dict()
                    branch_opts_top = ["All Branches"] + piv_b_top.index.tolist()

        branch_state_key = f"top_branch_filter_{cat_u_top}"
        if branch_state_key in st.session_state and st.session_state[branch_state_key] not in branch_opts_top:
            st.session_state[branch_state_key] = "All Branches"

        selected_branch = st.selectbox(
            "Branch",
            options=branch_opts_top,
            format_func=lambda b: (
                "All Branches"
                if b == "All Branches"
                else (f"{b} ({branch_hit_map_top[b]})" if b in branch_hit_map_top else b)
            ),
            key=branch_state_key,
            label_visibility="collapsed",
        )
    else:
        st.empty()

# Global lookup maps for latest location & branch per TID
if not df_master.empty:
    _df_meta_glb = df_master[df_master["TID"] != ""].drop_duplicates("TID", keep="last").set_index("TID")
    GLOBAL_LOC_MAP = _df_meta_glb["LOKASI"].to_dict() if "LOKASI" in _df_meta_glb.columns else {}
    GLOBAL_BR_MAP = _df_meta_glb["CABANG"].to_dict() if "CABANG" in _df_meta_glb.columns else {}
else:
    GLOBAL_LOC_MAP, GLOBAL_BR_MAP = {}, {}

# ==========================================
# 6. HOME PAGE
# ==========================================
if menu_pilihan == "Home":
    def get_mtd_data(kategori):
        if df_master.empty:
            return 0, 0
        cat_upper = kategori.upper()
        df_cat = df_master[df_master["KATEGORI"] == cat_upper].copy()
        if df_cat.empty:
            return 0, 0
        df_cat["VAL_METRIC"] = get_val_metric_series(df_cat, cat_upper)
        df_cat = df_cat[df_cat["VAL_METRIC"] > 0]
        df_curr = df_cat[(df_cat["PERIODE_KEY"] == selected_period) & (df_cat["WEEK_CLN"].isin(active_weeks))]
        df_prev = df_cat[(df_cat["PERIODE_KEY"] == prev_period) & (df_cat["WEEK_CLN"].isin(active_weeks))]
        return int(df_curr["VAL_METRIC"].sum()), int(df_prev["VAL_METRIC"].sum())

    kpi_cols = st.columns(4)
    for i, cat in enumerate(kategori_valid):
        val_curr, val_prev = get_mtd_data(cat)
        if val_prev > 0:
            diff = val_curr - val_prev
            pct = (diff / val_prev) * 100
            if diff < 0:
                delta_html = f"<div class='card-delta-down'>▼ {abs(pct):.1f}% vs {prev_meta['short']} MTD</div>"
            elif diff > 0:
                delta_html = f"<div class='card-delta-up'>▲ {abs(pct):.1f}% vs {prev_meta['short']} MTD</div>"
            else:
                delta_html = f"<div class='card-delta-neutral'>▬ No Change vs {prev_meta['short']} MTD</div>"
        else:
            delta_html = f"<div class='card-delta-neutral'>N/A vs {prev_meta['short']} MTD</div>"

        with kpi_cols[i]:
            st.markdown(
                f"<div class='home-card'>"
                f"<div class='card-title'>{cat.upper()} PROBLEM</div>"
                f"<div class='card-value'>{val_curr:,}</div>"
                f"{delta_html}</div>",
                unsafe_allow_html=True,
            )

    scope_label = (
        f"{curr_meta['label']} (Full Month)"
        if selected_week == "TOTAL"
        else f"{curr_meta['label']} • Cut-off {selected_week}"
    )
    st.markdown(
        f"<div class='hero-section'>"
        f"<div class='hero-left'>"
        f"<div class='hero-title'>WEEKLY PERFORMANCE REVIEW</div>"
        f"<div class='hero-subtitle'>ATM MONITORING DIVISION</div>"
        f"<div class='hero-text'>Presenter : Command Center BRI</div>"
        f"<div class='hero-text'>Period Scope : {esc(scope_label)}</div>"
        f"<div class='hero-text'>{current_date_full}</div>"
        f"</div>"
        f"<div class='hero-right'>"
        f"<img src='https://upload.wikimedia.org/wikipedia/commons/9/97/Logo_BRI.png' class='bri-logo-watermark' alt='BRI Logo'>"
        f"</div></div>",
        unsafe_allow_html=True,
    )

# ==========================================
# 7. ⭐ MRI PROJECT PAGE (+ TID TIMELINE MODAL)
# ==========================================
elif menu_pilihan == "⭐ MRI PROJECT":
    total_atm_mri, mri_tid_set = load_ref_mri_tids()
    dict_slm_tgl, dict_slm_act = load_slm_visit_log()

    if df_master.empty:
        st.warning("AIMS_Master_V2 data is empty. Please check the connection to AIMS_MASTER_V2_DB.")
    else:
        mask_mri = (df_master["STATUS_PROJECT_NORM"] == MRI_STATUS_VALUE) | (df_master["TID"].isin(mri_tid_set))
        df_mri_base = df_master[mask_mri].copy()

        def calculate_mri_metrics(category_name):
            cat_upper = category_name.upper()
            df_filter = df_mri_base[df_mri_base["KATEGORI"] == cat_upper].copy()
            if df_filter.empty:
                return {
                    "summary": [total_atm_mri, 0, 0, 0, 0, 0, 0],
                    "tiers": {k: [0, 0, 0, 0, 0, 0] for k in ["1 time", "2-3 times", "> 3 times"]},
                    "top_tid": pd.DataFrame(),
                    "all_tid": pd.DataFrame(),
                    "df_curr_all": pd.DataFrame(),
                }

            df_filter["VAL_METRIC"] = get_val_metric_series(df_filter, cat_upper)
            df_filter = df_filter[df_filter["VAL_METRIC"] > 0]

            df_prev_m = df_filter[(df_filter["PERIODE_KEY"] == prev_period) & (df_filter["WEEK_CLN"].isin(["W1", "W2", "W3", "W4"]))]
            df_curr_all = df_filter[df_filter["PERIODE_KEY"] == selected_period]
            df_curr_active = df_curr_all[df_curr_all["WEEK_CLN"].isin(active_weeks)]

            v_prev = int(df_prev_m["VAL_METRIC"].sum())
            v_w1 = int(df_curr_all[df_curr_all["WEEK_CLN"] == "W1"]["VAL_METRIC"].sum())
            v_w2 = int(df_curr_all[df_curr_all["WEEK_CLN"] == "W2"]["VAL_METRIC"].sum())
            v_w3 = int(df_curr_all[df_curr_all["WEEK_CLN"] == "W3"]["VAL_METRIC"].sum())
            v_w4 = int(df_curr_all[df_curr_all["WEEK_CLN"] == "W4"]["VAL_METRIC"].sum())
            v_total = int(df_curr_active["VAL_METRIC"].sum())

            def get_tiers(sub_df):
                if sub_df.empty:
                    return {"1 time": 0, "2-3 times": 0, "> 3 times": 0}
                counts = sub_df.groupby("TID")["VAL_METRIC"].sum()
                counts = counts[counts > 0]
                return {
                    "1 time": int((counts <= 1).sum()),
                    "2-3 times": int(((counts >= 2) & (counts <= 3)).sum()),
                    "> 3 times": int((counts > 3).sum()),
                }

            t_prev = get_tiers(df_prev_m)
            t_w1 = get_tiers(df_curr_all[df_curr_all["WEEK_CLN"] == "W1"])
            t_w2 = get_tiers(df_curr_all[df_curr_all["WEEK_CLN"] == "W2"])
            t_w3 = get_tiers(df_curr_all[df_curr_all["WEEK_CLN"] == "W3"])
            t_w4 = get_tiers(df_curr_all[df_curr_all["WEEK_CLN"] == "W4"])
            t_total = get_tiers(df_curr_active)

            if not df_curr_active.empty:
                pivot_t = df_curr_active.pivot_table(
                    index="TID", columns="WEEK_CLN", values="VAL_METRIC", aggfunc="sum", fill_value=0
                )
                for w in ["W1", "W2", "W3", "W4"]:
                    if w not in pivot_t.columns:
                        pivot_t[w] = 0
                pivot_t = pivot_t[["W1", "W2", "W3", "W4"]]
                pivot_t["TOTAL"] = pivot_t[active_weeks].sum(axis=1)

                prev_counts_map = df_prev_m.groupby("TID")["VAL_METRIC"].sum().to_dict()
                df_info = df_curr_active[df_curr_active["TID"] != ""].drop_duplicates("TID", keep="last").set_index("TID")
                loc_info_map = df_info["LOKASI"].to_dict() if "LOKASI" in df_info.columns else {}
                br_info_map = df_info["CABANG"].to_dict() if "CABANG" in df_info.columns else {}

                pivot_t["Location"] = [(loc_info_map.get(t) or GLOBAL_LOC_MAP.get(t) or "-") for t in pivot_t.index]
                pivot_t["Branch"] = [(br_info_map.get(t) or GLOBAL_BR_MAP.get(t) or "-") for t in pivot_t.index]
                pivot_t["PREV"] = [int(prev_counts_map.get(t, 0)) for t in pivot_t.index]

                sort_c = "TOTAL" if selected_week == "TOTAL" else selected_week
                pivot_t = pivot_t[pivot_t[sort_c] > 0].sort_values(
                    by=[sort_c, "TOTAL", "PREV"], ascending=[False, False, False]
                )
            else:
                pivot_t = pd.DataFrame()

            return {
                "summary": [total_atm_mri, v_prev, v_w1, v_w2, v_w3, v_w4, v_total],
                "tiers": {
                    "1 time": [t_prev["1 time"], t_w1["1 time"], t_w2["1 time"], t_w3["1 time"], t_w4["1 time"], t_total["1 time"]],
                    "2-3 times": [t_prev["2-3 times"], t_w1["2-3 times"], t_w2["2-3 times"], t_w3["2-3 times"], t_w4["2-3 times"], t_total["2-3 times"]],
                    "> 3 times": [t_prev["> 3 times"], t_w1["> 3 times"], t_w2["> 3 times"], t_w3["> 3 times"], t_w4["> 3 times"], t_total["> 3 times"]],
                },
                "top_tid": pivot_t.head(5),
                "all_tid": pivot_t,
                "df_curr_all": df_curr_all,
            }

        mri_complain = calculate_mri_metrics("Complain")
        mri_dfrepeat = calculate_mri_metrics("DF Repeat")

        col_mri_left, col_mri_spacer, col_mri_right = st.columns([10, 0.5, 10])
        prev_lbl, curr_lbl = f"{prev_meta['short']} (prev)", f"Σ {curr_meta['short']}"

        def render_mri_column(col_ctx, title_label, mri_data):
            cat_u = title_label.upper()
            slug = re.sub(r"\W+", "_", cat_u.lower())
            sort_c = "TOTAL" if selected_week == "TOTAL" else selected_week
            with col_ctx:
                s = mri_data["summary"]
                mom_html = format_mom_badge_html(s[6], s[1], f"MoM change thru {selected_week} vs {prev_meta['short']}")
                st.markdown(
                    f"<div class='section-title-row'>"
                    f"<span class='section-title' style='margin-bottom:0;'>TOTAL {title_label.upper()} (MRI2026)</span>"
                    f"{mom_html}</div>",
                    unsafe_allow_html=True,
                )
                html_sum = (
                    f"<div class='table-scroll' style='max-height:unset;'><table class='dash-table'>"
                    f"<tr><th style='width: 18%;'>TOTAL ATM</th><th style='width: 16%;'>{prev_lbl}</th>"
                    f"<th style='width: 12%;'>W1</th><th style='width: 12%;'>W2</th><th style='width: 12%;'>W3</th><th style='width: 12%;'>W4</th>"
                    f"<th style='width: 18%;'>{curr_lbl}</th></tr>"
                    f"<tr><td style='font-weight:700;'>{s[0]:,}</td><td>{fmt_vis(s[1])}</td>"
                    f"<td>{fmt_vis(s[2], show_w1)}</td><td>{fmt_vis(s[3], show_w2)}</td><td>{fmt_vis(s[4], show_w3)}</td><td>{fmt_vis(s[5], show_w4)}</td>"
                    f"<td class='highlight-sum'>{fmt_vis(s[6])}</td></tr></table></div>"
                )
                st.markdown(html_sum, unsafe_allow_html=True)

                st.markdown(f"<div class='section-title'>TID Risk Tiers ({title_label})</div>", unsafe_allow_html=True)
                t = mri_data["tiers"]
                tier_rows_list = []
                for label in ["1 time", "2-3 times", "> 3 times"]:
                    red_css = " color:#B91C1C;" if label == "> 3 times" else ""
                    tier_rows_list.append(
                        f"<tr><td style='font-weight:700;{red_css}'>{esc(label)}</td>"
                        f"<td>{fmt_vis(t[label][0])}</td>"
                        f"<td>{fmt_vis(t[label][1], show_w1)}</td><td>{fmt_vis(t[label][2], show_w2)}</td>"
                        f"<td>{fmt_vis(t[label][3], show_w3)}</td><td>{fmt_vis(t[label][4], show_w4)}</td>"
                        f"<td style='font-weight:700;{red_css}'>{fmt_vis(t[label][5])}</td></tr>"
                    )
                html_tier_rows = "".join(tier_rows_list)
                st.markdown(
                    f"<div class='table-scroll' style='max-height:unset;'><table class='dash-table'>"
                    f"<tr><th style='width: 18%;'>Tier</th><th style='width: 16%;'>{prev_lbl}</th>"
                    f"<th style='width: 12%;'>W1</th><th style='width: 12%;'>W2</th><th style='width: 12%;'>W3</th><th style='width: 12%;'>W4</th>"
                    f"<th style='width: 18%;'>{curr_lbl}</th></tr>{html_tier_rows}</table></div>",
                    unsafe_allow_html=True,
                )

                df_top = mri_data["top_tid"]
                df_all_mri_tid = mri_data["all_tid"]
                c_mt, c_mb = st.columns([7.5, 2.5], vertical_alignment="center")
                with c_mt:
                    st.markdown(
                        f"<div class='section-title-row'><span class='section-title' style='margin-bottom:0;'>Top {title_label} Problem Terminal IDs</span></div>",
                        unsafe_allow_html=True,
                    )
                with c_mb:
                    if not df_all_mri_tid.empty:
                        if st.button("📅 Timeline", key=f"btn_trigger_mri_kron_{slug}", help=f"View incident timeline for MRI {title_label} TIDs"):
                            opts_mri = [
                                (tid_k, f"{tid_k} — {r['Location']} ({r['Branch']}) • {selected_week}: {int(r[sort_c])}x")
                                for tid_k, r in df_all_mri_tid.iterrows()
                            ]
                            loc_m = dict(GLOBAL_LOC_MAP)
                            br_m = dict(GLOBAL_BR_MAP)
                            loc_m.update(df_all_mri_tid["Location"].to_dict())
                            br_m.update(df_all_mri_tid["Branch"].to_dict())
                            show_tid_chronology_dialog(
                                cat_label=title_label,
                                cat_upper=cat_u,
                                df_curr_all=mri_data["df_curr_all"],
                                tid_options_meta=opts_mri,
                                selected_week=selected_week,
                                curr_meta=curr_meta,
                                loc_map=loc_m,
                                br_map=br_m,
                                dict_slm_tgl=dict_slm_tgl,
                                dict_slm_act=dict_slm_act,
                                is_mri=True,
                            )

                if not df_top.empty:
                    html_top = "".join([
                        f"<tr><td>{i}</td><td class='tid-strong'>{esc(tid)}</td>"
                        f"<td style='text-align:left; max-width:150px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap;' title='{esc(row['Location'])}'>{esc(row['Location'])}</td>"
                        f"<td style='text-align:left;'>{esc(row['Branch'])}</td>"
                        f"<td>{fmt_vis(row['W1'], show_w1)}</td><td>{fmt_vis(row['W2'], show_w2)}</td>"
                        f"<td>{fmt_vis(row['W3'], show_w3)}</td><td>{fmt_vis(row['W4'], show_w4)}</td>"
                        f"<td style='font-weight:700;'>{fmt_vis(row['TOTAL'], True)}</td></tr>"
                        for i, (tid, row) in enumerate(df_top.iterrows(), 1)
                    ])
                else:
                    html_top = f"<tr><td colspan='9' style='padding: 15px; font-weight: bold; color: #157347; text-align: center;'>✅ No Data — Zero {title_label} issues in {selected_week}</td></tr>"

                st.markdown(
                    f"<div class='table-scroll' style='max-height:unset;'><table class='dash-table'>"
                    f"<tr><th style='width:5%;'>NO</th><th style='width:11%;'>TID</th><th style='text-align:left; width:30%;'>Location</th>"
                    f"<th style='text-align:left; width:16%;'>Branch</th><th>W1</th><th>W2</th><th>W3</th><th>W4</th><th>{curr_lbl}</th></tr>"
                    f"{html_top}</table></div>",
                    unsafe_allow_html=True,
                )

                st.markdown(f"<div class='section-title'>Technician Follow-up ({title_label})</div>", unsafe_allow_html=True)
                if not df_top.empty:
                    html_fup = "".join([
                        f"<tr><td>{i}</td><td class='tid-strong'>{esc(tid)}</td>"
                        f"<td style='text-align:left; max-width:140px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap;' title='{esc(df_top.loc[tid, 'Location'])}'>{esc(df_top.loc[tid, 'Location'])}</td>"
                        f"<td style='text-align:left;'>{esc(dict_slm_tgl.get(tid, '-'))}</td>"
                        f"<td style='text-align:left; max-width:160px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap;' title='{esc(dict_slm_act.get(tid, 'No recent technician visit log'))}'>{esc(dict_slm_act.get(tid, 'No recent technician visit log'))}</td></tr>"
                        for i, tid in enumerate(df_top.index, 1)
                    ])
                else:
                    html_fup = f"<tr><td colspan='5' style='padding: 15px; font-weight: bold; color: #157347; text-align: center;'>✅ No Data — No {title_label} follow-ups in {selected_week}</td></tr>"

                st.markdown(
                    f"<div class='table-scroll' style='max-height:unset;'><table class='dash-table'>"
                    f"<tr><th style='width:5%;'>NO</th><th style='width:11%;'>TID</th><th style='text-align:left; width:28%;'>Location</th>"
                    f"<th style='text-align:left; width:16%;'>Visit Date</th><th style='text-align:left;'>Action</th></tr>"
                    f"{html_fup}</table></div>",
                    unsafe_allow_html=True,
                )

        render_mri_column(col_mri_left, "Complain", mri_complain)
        render_mri_column(col_mri_right, "DF Repeat", mri_dfrepeat)

# ==========================================
# 8. 4 CORE CATEGORY HIGHLIGHTS (V14.2 CORPORATE 1-SCREEN)
# ==========================================
elif menu_pilihan in kategori_valid:
    dict_slm_tgl, dict_slm_act = load_slm_visit_log()
    pop_all = load_status_garansi_populations()
    notes_map = load_webapp_notes()

    current_cat = menu_pilihan.upper()
    cat_slug = re.sub(r"\W+", "_", current_cat.lower())
    notes_cat_key = NOTES_CAT_KEY_MAP[current_cat]
    sort_col = "TOTAL" if selected_week == "TOTAL" else selected_week
    is_branch_mode = selected_branch != "All Branches"

    if current_cat == "OUT FLM":
        total_atm_nat, dict_kelolaan = pop_all["out_flm"]
        pop_scope_base = "TID NON ECP + ATM (Warranty & Non-Warranty)"
    elif current_cat == "DF REPEAT":
        total_atm_nat, dict_kelolaan = pop_all["df_repeat"]
        pop_scope_base = "Non-Warranty - CRO + TID NON ECP + ATM"
    else:
        total_atm_nat, dict_kelolaan = pop_all["cro"]
        pop_scope_base = "Non-Warranty - CRO"

    if is_branch_mode:
        overview_total_atm = int(dict_kelolaan.get(selected_branch, 0))
        pop_scope_overview_tip = f"Managed ATM Population ({selected_branch}): {pop_scope_base}"
    else:
        overview_total_atm = total_atm_nat
        pop_scope_overview_tip = f"National Managed ATM Population: {pop_scope_base}"
    pop_scope_branch_tip = f"Managed ATM Population per Branch: {pop_scope_base}"

    val_prev = val_w1 = val_w2 = val_w3 = val_w4 = val_total = 0
    tier_prev = tier_w1 = tier_w2 = tier_w3 = tier_w4 = tier_total = {"1 time": 0, "2-3 times": 0, "> 3 times": 0}
    df_top_tid = pd.DataFrame()
    df_top_branch = pd.DataFrame()
    df_prev_scope = pd.DataFrame()
    df_curr_all_scope = pd.DataFrame()
    df_curr_scope = pd.DataFrame()
    nat_avg_ratio = 0.0

    loc_scope_map = dict(GLOBAL_LOC_MAP)
    br_scope_map = dict(GLOBAL_BR_MAP)

    if current_cat == "ELASTIC":
        df_followup_view = load_data_gspread(SUPPORT_SS_ID, "Summary_Monitoring_Cash", "U3:Y7")
    elif current_cat == "COMPLAIN":
        df_followup_view = load_data_gspread(SUPPORT_SS_ID, "Summary_Monitoring_Cash", "U17:Y20")
    else:
        df_followup_view = pd.DataFrame()

    if not df_master.empty:
        # 1) National Category Data -> Top Problem Branches Benchmark
        df_cat_nat = df_master[df_master["KATEGORI"] == current_cat].copy()
        df_cat_nat["VAL_METRIC"] = get_val_metric_series(df_cat_nat, current_cat)
        df_cat_nat = df_cat_nat[df_cat_nat["VAL_METRIC"] > 0]

        df_prev_nat = df_cat_nat[
            (df_cat_nat["PERIODE_KEY"] == prev_period)
            & (df_cat_nat["WEEK_CLN"].isin(["W1", "W2", "W3", "W4"]))
        ]
        prev_counts_branch_map = df_prev_nat.groupby("CABANG")["VAL_METRIC"].sum().to_dict()

        df_curr_nat = df_cat_nat[
            (df_cat_nat["PERIODE_KEY"] == selected_period)
            & (df_cat_nat["WEEK_CLN"].isin(active_weeks))
        ]

        if not df_curr_nat.empty:
            pivot_branch = df_curr_nat.pivot_table(
                index="CABANG", columns="WEEK_CLN", values="VAL_METRIC", aggfunc="sum", fill_value=0
            )
            for w in ["W1", "W2", "W3", "W4"]:
                if w not in pivot_branch.columns:
                    pivot_branch[w] = 0
            pivot_branch = pivot_branch[["W1", "W2", "W3", "W4"]]
            pivot_branch["TOTAL"] = pivot_branch[active_weeks].sum(axis=1)
            pivot_branch["PREV"] = [int(prev_counts_branch_map.get(b, 0)) for b in pivot_branch.index]
            pivot_branch["TID_COUNT"] = [
                int(dict_kelolaan.get(str(b).strip().upper(), 0))
                for b in pivot_branch.index
            ]
            df_top_branch = pivot_branch[pivot_branch[sort_col] > 0].copy()
            if not df_top_branch.empty:
                df_top_branch["RATIO"] = [
                    (float(v) / float(tc)) if tc > 0 else 0.0
                    for v, tc in zip(df_top_branch[sort_col], df_top_branch["TID_COUNT"])
                ]
                df_top_branch = df_top_branch.sort_values(
                    by=[sort_col, "TOTAL", "PREV"], ascending=[False, False, False]
                )
                total_week_hits_nat = float(df_top_branch[sort_col].sum())
                nat_avg_ratio = (total_week_hits_nat / float(total_atm_nat)) if total_atm_nat > 0 else 0.0

        # 2) Active Scope Data (National or Single Branch)
        df_cat_scope = df_cat_nat[df_cat_nat["CABANG"] == selected_branch] if is_branch_mode else df_cat_nat

        df_prev_scope = df_cat_scope[
            (df_cat_scope["PERIODE_KEY"] == prev_period)
            & (df_cat_scope["WEEK_CLN"].isin(["W1", "W2", "W3", "W4"]))
        ]
        val_prev = int(df_prev_scope["VAL_METRIC"].sum())
        prev_counts_tid_map = df_prev_scope.groupby("TID")["VAL_METRIC"].sum().to_dict()

        df_curr_all_scope = df_cat_scope[df_cat_scope["PERIODE_KEY"] == selected_period]
        df_curr_scope = df_curr_all_scope[df_curr_all_scope["WEEK_CLN"].isin(active_weeks)]
        val_total = int(df_curr_scope["VAL_METRIC"].sum())

        val_w1 = int(df_curr_all_scope[df_curr_all_scope["WEEK_CLN"] == "W1"]["VAL_METRIC"].sum())
        val_w2 = int(df_curr_all_scope[df_curr_all_scope["WEEK_CLN"] == "W2"]["VAL_METRIC"].sum())
        val_w3 = int(df_curr_all_scope[df_curr_all_scope["WEEK_CLN"] == "W3"]["VAL_METRIC"].sum())
        val_w4 = int(df_curr_all_scope[df_curr_all_scope["WEEK_CLN"] == "W4"]["VAL_METRIC"].sum())

        def calculate_tiers(df_p):
            if df_p.empty or "TID" not in df_p.columns:
                return {"1 time": 0, "2-3 times": 0, "> 3 times": 0}
            c = df_p.groupby("TID")["VAL_METRIC"].sum()
            c = c[c > 0]
            return {
                "1 time": int((c <= 1).sum()),
                "2-3 times": int(((c >= 2) & (c <= 3)).sum()),
                "> 3 times": int((c > 3).sum()),
            }

        tier_prev = calculate_tiers(df_prev_scope)
        tier_total = calculate_tiers(df_curr_scope)
        tier_w1 = calculate_tiers(df_curr_all_scope[df_curr_all_scope["WEEK_CLN"] == "W1"])
        tier_w2 = calculate_tiers(df_curr_all_scope[df_curr_all_scope["WEEK_CLN"] == "W2"])
        tier_w3 = calculate_tiers(df_curr_all_scope[df_curr_all_scope["WEEK_CLN"] == "W3"])
        tier_w4 = calculate_tiers(df_curr_all_scope[df_curr_all_scope["WEEK_CLN"] == "W4"])

        if not df_curr_all_scope.empty:
            _df_cm = df_curr_all_scope[df_curr_all_scope["TID"] != ""].drop_duplicates("TID", keep="last").set_index("TID")
            if "LOKASI" in _df_cm.columns:
                loc_scope_map.update({k: v for k, v in _df_cm["LOKASI"].to_dict().items() if v})
            if "CABANG" in _df_cm.columns:
                br_scope_map.update({k: v for k, v in _df_cm["CABANG"].to_dict().items() if v})

        if not df_curr_scope.empty:
            pivot_tid = df_curr_scope.pivot_table(
                index="TID", columns="WEEK_CLN", values="VAL_METRIC", aggfunc="sum", fill_value=0
            )
            for w in ["W1", "W2", "W3", "W4"]:
                if w not in pivot_tid.columns:
                    pivot_tid[w] = 0
            pivot_tid = pivot_tid[["W1", "W2", "W3", "W4"]]
            pivot_tid["TOTAL"] = pivot_tid[active_weeks].sum(axis=1)

            df_top_tid = pivot_tid.copy()
            df_top_tid["PREV"] = [int(prev_counts_tid_map.get(t, 0)) for t in df_top_tid.index]
            df_top_tid["Location"] = [(loc_scope_map.get(t) or "-") for t in df_top_tid.index]
            df_top_tid["Branch"] = [(br_scope_map.get(t) or "-") for t in df_top_tid.index]
            df_top_tid = df_top_tid[df_top_tid[sort_col] > 0].sort_values(
                by=[sort_col, "TOTAL", "PREV"], ascending=[False, False, False]
            )

    val_avg_prev = js_round(val_prev / 4)
    tgt_weekly_val = js_round((val_prev / 4) * 0.8)
    tgt_monthly_val = tgt_weekly_val * 4

    branch_badge_simple = f"<span class='filter-pill'>{esc(selected_branch)}</span>" if is_branch_mode else ""
    mom_ov_html = format_mom_badge_html(val_total, val_prev, f"Cumulative change thru {selected_week} vs {prev_meta['short']}")

    total_uniq_tier = int(tier_total["1 time"] + tier_total["2-3 times"] + tier_total["> 3 times"])
    uniq_pct_str = f" ({(total_uniq_tier / overview_total_atm) * 100:.1f}%)" if overview_total_atm > 0 else ""
    uniq_pill_html = (
        f"<span class='uniq-tid-pill' title='Total unique affected ATMs thru {esc(selected_week)} out of {overview_total_atm:,} ATMs'>"
        f"{total_uniq_tier:,} / {overview_total_atm:,} ATM{uniq_pct_str}</span>"
    )

    col_left, col_spacer, col_right = st.columns([10, 0.25, 10])

    # ==================== LEFT COLUMN ====================
    with col_left:
        ov_title_text = f"{menu_pilihan} Overview" if is_branch_mode else f"All {menu_pilihan} Overview"
        st.markdown(
            f"<div class='section-title-row'>"
            f"<div class='section-title-left'><span class='section-title' style='margin-bottom:0;'>{esc(ov_title_text)}</span>{branch_badge_simple}</div>"
            f"{mom_ov_html}</div>",
            unsafe_allow_html=True,
        )
        html_t1 = (
            f"<div class='table-scroll' style='max-height: unset; overflow: visible;'>"
            f"<table class='dash-table'>"
            f"<tr><th style='width: 14%;' title='{esc(pop_scope_overview_tip)}'>Total ATM</th><th style='width: 12%;'>{prev_meta['short']} (prev)</th>"
            f"<th style='width: 10%;'>W1</th><th style='width: 10%;'>W2</th><th style='width: 10%;'>W3</th><th style='width: 10%;'>W4</th>"
            f"<th style='width: 17%;'>Σ {curr_meta['short']}</th><th style='width: 17%;' title='Previous month weekly average (Prev ÷ 4)'>Avg/Week</th></tr>"
            f"<tr><td style='font-weight:700;' title='{esc(pop_scope_overview_tip)}'>{overview_total_atm:,}</td><td>{fmt_vis(val_prev, True)}</td>"
            f"<td>{fmt_vis(val_w1, show_w1)}</td><td>{fmt_vis(val_w2, show_w2)}</td><td>{fmt_vis(val_w3, show_w3)}</td><td>{fmt_vis(val_w4, show_w4)}</td>"
            f"<td class='highlight-sum'>{fmt_vis(val_total, True)}</td><td class='highlight-sum'>{fmt_vis(val_avg_prev, True)}</td></tr>"
            f"<tr class='target-row'><td colspan='2' style='color:#0B2E59;'>20% REDUCTION TARGET</td>"
            f"<td>{fmt_vis(tgt_weekly_val, show_w1)}</td><td>{fmt_vis(tgt_weekly_val, show_w2)}</td>"
            f"<td>{fmt_vis(tgt_weekly_val, show_w3)}</td><td>{fmt_vis(tgt_weekly_val, show_w4)}</td>"
            f"<td class='highlight-sum'>{fmt_vis(tgt_monthly_val, True)}</td><td class='highlight-sum'>{fmt_vis(tgt_weekly_val, True)}</td></tr>"
            f"</table></div>"
        )
        st.markdown(html_t1, unsafe_allow_html=True)

        # TID RISK TIERS + UNIQUE TID PILL + MINI BUTTON 🔍 TIER DETAILS (STYLE B: RIGHT-ALIGNED)
        c_rt_title, c_rt_btn = st.columns([7.8, 2.2], vertical_alignment="center")
        with c_rt_title:
            st.markdown(
                f"<div class='section-title-row'>"
                f"<div class='section-title-left'><span class='section-title' style='margin-bottom:0;'>{esc(menu_pilihan)} TID Risk Tiers</span>{branch_badge_simple}{uniq_pill_html}</div>"
                f"</div>",
                unsafe_allow_html=True,
            )
        with c_rt_btn:
            if not df_curr_all_scope.empty or not df_prev_scope.empty:
                if st.button("🔍 Tier Details", key=f"btn_trigger_tier_{cat_slug}", help="Inspect TIDs by Risk Tier, Pareto share, & cross-week recurrence patterns"):
                    st.session_state["_tier_dlg_subview"] = "tier"
                    show_risk_tier_dialog(
                        cat_label=menu_pilihan,
                        cat_upper=current_cat,
                        df_curr_all_scope=df_curr_all_scope,
                        df_prev_scope=df_prev_scope,
                        active_weeks=active_weeks,
                        present_weeks=present_weeks,
                        selected_week=selected_week,
                        curr_meta=curr_meta,
                        prev_meta=prev_meta,
                        loc_map=loc_scope_map,
                        br_map=br_scope_map,
                        dict_slm_tgl=dict_slm_tgl,
                        dict_slm_act=dict_slm_act,
                        branch_tag=selected_branch if is_branch_mode else "",
                    )

        html_t2 = (
            f"<div class='table-scroll' style='max-height: unset; overflow: visible;'>"
            f"<table class='dash-table'>"
            f"<tr><th style='width: 20%;'>Tier</th><th style='width: 12%;'>{prev_meta['short']} (prev)</th>"
            f"<th style='width: 13%;'>W1</th><th style='width: 13%;'>W2</th><th style='width: 13%;'>W3</th><th style='width: 13%;'>W4</th>"
            f"<th style='width: 16%;'>Σ {curr_meta['short']}</th></tr>"
            f"<tr><td style='font-weight: 700;'>1 time</td><td>{fmt_vis(tier_prev['1 time'], True)}</td>"
            f"<td>{fmt_vis(tier_w1['1 time'], show_w1)}</td><td>{fmt_vis(tier_w2['1 time'], show_w2)}</td>"
            f"<td>{fmt_vis(tier_w3['1 time'], show_w3)}</td><td>{fmt_vis(tier_w4['1 time'], show_w4)}</td>"
            f"<td style='font-weight:700;'>{fmt_vis(tier_total['1 time'], True)}</td></tr>"
            f"<tr><td style='font-weight: 700;'>2-3 times</td><td>{fmt_vis(tier_prev['2-3 times'], True)}</td>"
            f"<td>{fmt_vis(tier_w1['2-3 times'], show_w1)}</td><td>{fmt_vis(tier_w2['2-3 times'], show_w2)}</td>"
            f"<td>{fmt_vis(tier_w3['2-3 times'], show_w3)}</td><td>{fmt_vis(tier_w4['2-3 times'], show_w4)}</td>"
            f"<td style='font-weight:700;'>{fmt_vis(tier_total['2-3 times'], True)}</td></tr>"
            f"<tr><td style='font-weight: 700; color:#B91C1C;'>&gt; 3 times</td><td>{fmt_vis(tier_prev['> 3 times'], True)}</td>"
            f"<td>{fmt_vis(tier_w1['> 3 times'], show_w1)}</td><td>{fmt_vis(tier_w2['> 3 times'], show_w2)}</td>"
            f"<td>{fmt_vis(tier_w3['> 3 times'], show_w3)}</td><td>{fmt_vis(tier_w4['> 3 times'], show_w4)}</td>"
            f"<td style='font-weight:700; color:#B91C1C;'>{fmt_vis(tier_total['> 3 times'], True)}</td></tr>"
            f"</table></div>"
        )
        st.markdown(html_t2, unsafe_allow_html=True)

        # 3RD BLOCK LEFT: Daily Follow-up (Elastic/Complain) OR Nested Branch->TID Breakdown (OUT Flm/DF Repeat)
        if current_cat in ["ELASTIC", "COMPLAIN"]:
            nat_fup_pill = (
                "<span class='nat-pill' title='Summary_Monitoring_Cash represents national aggregate data'>National</span>"
                if is_branch_mode
                else ""
            )
            st.markdown(
                f"<div class='section-title-row'><div class='section-title-left'><span class='section-title' style='margin-bottom:0;'>{esc(menu_pilihan)} Daily Follow-up</span>{nat_fup_pill}</div></div>",
                unsafe_allow_html=True,
            )
            html_t3_rows, table_structure = "", ""
            if current_cat == "ELASTIC":
                if not df_followup_view.empty:
                    html_t3_rows = "".join([
                        f"<tr><td style='text-align:left;'>{esc(row.iloc[0])}</td>"
                        f"<td>{fmt_vis(row.iloc[1], True)}</td><td>{fmt_vis(row.iloc[2], True)}</td>"
                        f"<td style='font-weight:700;'>{fmt_vis(row.iloc[3], True)}</td>"
                        f"<td style='color:#0D4785; font-weight:700;'>{fmt_vis(row.iloc[4], True) if len(row) > 4 else ''}</td></tr>"
                        for _, row in df_followup_view.iterrows()
                    ])
                else:
                    html_t3_rows = "<tr><td colspan='5'>No Data Available</td></tr>"
                table_structure = f"<tr><th style='text-align: left; width: 50%;'>STATUS</th><th>Pending</th><th>Done</th><th>Total</th><th>% Done</th></tr>{html_t3_rows}"
            elif current_cat == "COMPLAIN":
                if not df_followup_view.empty:
                    total_rows = len(df_followup_view)
                    for i, (_, row) in enumerate(df_followup_view.iterrows()):
                        if i == 0:
                            html_t3_rows += (
                                f"<tr><td style='text-align:left;'>{esc(row.iloc[0])}</td>"
                                f"<td>{fmt_vis(row.iloc[1], True)}</td><td>{fmt_vis(row.iloc[2], True)}</td>"
                                f"<td rowspan='{total_rows}' style='color:#0B2E59; font-weight:800; vertical-align:middle; background-color:#F8FAFD; border-left: 1px solid #DCE5F0;'>{fmt_vis(row.iloc[3], True) if len(row) > 3 else ''}</td>"
                                f"<td rowspan='{total_rows}' style='color:#0B2E59; font-weight:800; vertical-align:middle; background-color:#F8FAFD; border-left: 1px solid #DCE5F0;'>{fmt_vis(row.iloc[4], True) if len(row) > 4 else ''}</td></tr>"
                            )
                        else:
                            html_t3_rows += (
                                f"<tr><td style='text-align:left;'>{esc(row.iloc[0])}</td>"
                                f"<td>{fmt_vis(row.iloc[1], True)}</td><td>{fmt_vis(row.iloc[2], True)}</td></tr>"
                            )
                    html_t3_rows += "<tr><td colspan='5' style='text-align:left; font-size: 9.5px; color:#64748B; background-color: #F8FAFC;'>Source: Summary_Monitoring_Cash</td></tr>"
                else:
                    html_t3_rows = "<tr><td colspan='5'>No Data Available</td></tr>"
                table_structure = (
                    f"<tr><th style='text-align: left; width: 36%;'>STATUS</th>"
                    f"<th>{prev_meta['short']}</th><th>{curr_meta['short']}</th>"
                    f"<th>% {prev_meta['short']}</th><th>% {curr_meta['short']}</th></tr>{html_t3_rows}"
                )
            st.markdown(
                f"<div class='table-scroll' style='max-height: unset; overflow: visible;'>"
                f"<table class='dash-table'>{table_structure}</table></div>",
                unsafe_allow_html=True,
            )

        elif current_cat in ["OUT FLM", "DF REPEAT"]:
            html_breakdown = build_problem_breakdown_html(
                title_label=f"{menu_pilihan} Breakdown by Problem Type",
                cat_upper=current_cat,
                df_curr_m=df_curr_scope,
                df_prev_m=df_prev_scope,
                df_master_ref=df_master,
                active_weeks=active_weeks,
                selected_week=selected_week,
                show_w1=show_w1,
                show_w2=show_w2,
                show_w3=show_w3,
                show_w4=show_w4,
                curr_short=curr_meta["short"],
                prev_short=prev_meta["short"],
                dict_slm_tgl=dict_slm_tgl,
                dict_slm_act=dict_slm_act,
                branch_tag=selected_branch if is_branch_mode else "",
            )
            st.markdown(html_breakdown, unsafe_allow_html=True)

        # EVALUATION NOTES FORM (CLEAN NO-PLACEHOLDER, RIGHT-ALIGNED MINI SAVE ICON)
        existing_note = notes_map.get(
            (selected_period, notes_cat_key.lower()),
            {"analisa": "", "solusi": "", "updated_at": ""},
        )
        save_tooltip = (
            f"Save to WebApp_Notes (Last updated: {existing_note['updated_at']})"
            if existing_note["updated_at"]
            else "Save to WebApp_Notes"
        )

        st.markdown(
            f"<div class='section-title'>Evaluation Notes — {menu_pilihan} ({curr_meta['label']})</div>",
            unsafe_allow_html=True,
        )
        with st.form(key=f"form_notes_{selected_period}_{notes_cat_key}", clear_on_submit=False):
            st.markdown("<div class='note-label'>General Root Cause Analysis (TID &gt; 3 times):</div>", unsafe_allow_html=True)
            input_analisa = st.text_area(
                "Analysis",
                value=existing_note["analisa"],
                key=f"ta_analisa_{selected_period}_{notes_cat_key}",
                placeholder="",
                label_visibility="collapsed",
                height=64,
            )
            st.markdown("<div class='note-label'>Corrective Action Plan:</div>", unsafe_allow_html=True)
            input_solusi = st.text_area(
                "ActionPlan",
                value=existing_note["solusi"],
                key=f"ta_solusi_{selected_period}_{notes_cat_key}",
                placeholder="",
                label_visibility="collapsed",
                height=64,
            )
            submitted = st.form_submit_button("💾", help=save_tooltip)

            if submitted:
                has_existing = bool(existing_note["analisa"].strip() or existing_note["solusi"].strip())
                if input_analisa.strip() == "" and input_solusi.strip() == "" and not has_existing:
                    st.toast("Notes are still empty.", icon="⚠️")
                else:
                    try:
                        saved_ts = save_webapp_note(selected_period, notes_cat_key, input_analisa, input_solusi)
                        st.toast(f"Notes saved ({saved_ts})", icon="✅")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Failed to save to WebApp_Notes: {e}")

    with col_spacer:
        st.empty()

    # ==================== RIGHT COLUMN ====================
    with col_right:
        if is_branch_mode and not df_top_tid.empty:
            filt_hits = int(df_top_tid[sort_col].sum())
            filt_tids = len(df_top_tid)
            wk_tag = selected_week if selected_week != "TOTAL" else f"Σ {curr_meta['short']}"
            tid_badge_html = f"<span class='filter-pill'>{esc(selected_branch)} • {esc(wk_tag)}: {filt_hits} hits • {filt_tids} TIDs</span>"
            slm_badge_html = f"<span class='filter-pill'>{esc(selected_branch)} • {filt_tids} TIDs</span>"
        elif is_branch_mode:
            tid_badge_html = f"<span class='filter-pill'>{esc(selected_branch)}</span>"
            slm_badge_html = f"<span class='filter-pill'>{esc(selected_branch)}</span>"
        else:
            tid_badge_html = ""
            slm_badge_html = ""

        # TOP PROBLEM TERMINAL IDs + MINI BUTTON 📅 TIMELINE (STYLE B: RIGHT-ALIGNED)
        c_tt_title, c_tt_btn = st.columns([7.8, 2.2], vertical_alignment="center")
        with c_tt_title:
            st.markdown(
                f"<div class='section-title-row'>"
                f"<div class='section-title-left'><span class='section-title' style='margin-bottom:0;'>Top {esc(menu_pilihan)} Problem Terminal IDs</span>{tid_badge_html}</div>"
                f"</div>",
                unsafe_allow_html=True,
            )
        with c_tt_btn:
            if not df_top_tid.empty:
                if st.button("📅 Timeline", key=f"btn_trigger_kron_{cat_slug}", help="View incident dates, capture times (WIB), & problem types per TID"):
                    wk_disp = selected_week if selected_week != "TOTAL" else f"Σ {curr_meta['short']}"
                    tid_opts_meta = [
                        (tid_k, f"{tid_k} — {r['Location']} ({r['Branch']}) • {wk_disp}: {int(r[sort_col])}x")
                        for tid_k, r in df_top_tid.iterrows()
                    ]
                    show_tid_chronology_dialog(
                        cat_label=menu_pilihan,
                        cat_upper=current_cat,
                        df_curr_all=df_curr_all_scope,
                        tid_options_meta=tid_opts_meta,
                        selected_week=selected_week,
                        curr_meta=curr_meta,
                        loc_map=loc_scope_map,
                        br_map=br_scope_map,
                        dict_slm_tgl=dict_slm_tgl,
                        dict_slm_act=dict_slm_act,
                        is_mri=False,
                    )

        if not df_top_tid.empty:
            html_t4_rows = "".join([
                f"<tr><td>{i}</td><td class='tid-strong'>{esc(tid)}</td>"
                f"<td style='text-align:left; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; max-width:130px;' title='{esc(row['Location'])}'>{esc(row['Location'])}</td>"
                f"<td style='text-align:left;'>{esc(row['Branch'])}</td>"
                f"<td>{fmt_vis(row['PREV'], True)}</td>"
                f"<td>{fmt_vis(row['W1'], show_w1)}</td><td>{fmt_vis(row['W2'], show_w2)}</td>"
                f"<td>{fmt_vis(row['W3'], show_w3)}</td><td>{fmt_vis(row['W4'], show_w4)}</td>"
                f"<td style='font-weight:700;'>{fmt_vis(row['TOTAL'], True)}</td></tr>"
                for i, (tid, row) in enumerate(df_top_tid.iterrows(), 1)
            ])
        else:
            html_t4_rows = "<tr><td colspan='10'>No Data Available</td></tr>"

        st.markdown(
            f"<div class='table-scroll'><table class='dash-table'>"
            f"<tr><th style='width:5%;'>NO</th><th style='width:10%;'>TID</th><th style='text-align:left; width:28%;'>Location</th>"
            f"<th style='text-align:left;'>Branch</th><th>{prev_meta['short']}</th><th>W1</th><th>W2</th><th>W3</th><th>W4</th>"
            f"<th>Σ {curr_meta['short']}</th></tr>{html_t4_rows}</table></div>",
            unsafe_allow_html=True,
        )

        st.markdown(
            f"<div class='section-title-row'><div class='section-title-left'><span class='section-title' style='margin-bottom:0;'>{esc(menu_pilihan)} Issue Resolution Follow-up</span>{slm_badge_html}</div></div>",
            unsafe_allow_html=True,
        )
        if not df_top_tid.empty:
            html_t5_rows = "".join([
                f"<tr><td>{i}</td><td class='tid-strong'>{esc(tid)}</td>"
                f"<td style='text-align:left; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; max-width:130px;' title='{esc(df_top_tid.loc[tid, 'Location'])}'>{esc(df_top_tid.loc[tid, 'Location'])}</td>"
                f"<td style='text-align:left;'>{esc(dict_slm_tgl.get(tid, '-'))}</td>"
                f"<td style='text-align:left; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; max-width:150px;' title='{esc(dict_slm_act.get(tid, 'No recent technician visit log'))}'>{esc(dict_slm_act.get(tid, 'No recent technician visit log'))}</td></tr>"
                for i, tid in enumerate(df_top_tid.index, 1)
            ])
        else:
            html_t5_rows = "<tr><td colspan='5'>No Data Available</td></tr>"

        st.markdown(
            f"<div class='table-scroll'><table class='dash-table'>"
            f"<tr><th style='width:5%;'>NO</th><th style='width:10%;'>TID</th><th style='text-align:left; width:28%;'>Location</th>"
            f"<th style='text-align:left; width:15%;'>Visit Date</th><th style='text-align:left;'>Action</th></tr>"
            f"{html_t5_rows}</table></div>",
            unsafe_allow_html=True,
        )

        # TOP PROBLEM BRANCHES (NATIONAL BENCHMARK + 140px LINEAR CHART)
        col_b_title, col_b_switch = st.columns([6.8, 3.2], vertical_alignment="center")
        with col_b_title:
            nat_br_pill = "<span class='nat-pill'>National Benchmark</span>" if is_branch_mode else ""
            st.markdown(
                f"<div class='section-title-row'><div class='section-title-left'><span class='section-title' style='margin-bottom:0;'>Top {esc(menu_pilihan)} Problem Branches</span>{nat_br_pill}</div></div>",
                unsafe_allow_html=True,
            )
        with col_b_switch:
            branch_sort_mode = st.radio(
                "SortBranch",
                ["Volume", "Ratio"],
                horizontal=True,
                index=0,
                key=f"branch_sort_{current_cat}",
                label_visibility="collapsed",
            )

        if not df_top_branch.empty:
            if branch_sort_mode == "Ratio":
                df_top_branch = df_top_branch.sort_values(
                    by=["RATIO", sort_col, "TOTAL"], ascending=[False, False, False]
                )
            else:
                df_top_branch = df_top_branch.sort_values(
                    by=[sort_col, "TOTAL", "PREV"], ascending=[False, False, False]
                )

        if selected_week == "W4":
            col_curr, col_prev = "W4", "W3"
        elif selected_week == "W3":
            col_curr, col_prev = "W3", "W2"
        elif selected_week == "W2":
            col_curr, col_prev = "W2", "W1"
        elif selected_week == "W1":
            col_curr, col_prev = "W1", "PREV"
        else:
            avail_pair = present_weeks[-2:] if len(present_weeks) >= 2 else (["PREV", present_weeks[0]] if len(present_weeks) == 1 else ["PREV", "W1"])
            col_prev, col_curr = avail_pair[0], avail_pair[1]

        df_chart = df_top_branch.head(5)
        if not df_chart.empty:
            fig = go.Figure()
            l_p = prev_meta["short"] if col_prev == "PREV" else col_prev
            x_labels = df_chart.index.tolist()

            if branch_sort_mode == "Ratio":
                y_p = [
                    round(float(r[col_prev]) / float(r["TID_COUNT"]), 2) if r["TID_COUNT"] > 0 else 0.0
                    for _, r in df_chart.iterrows()
                ]
                y_c = [
                    round(float(r[col_curr]) / float(r["TID_COUNT"]), 2) if r["TID_COUNT"] > 0 else 0.0
                    for _, r in df_chart.iterrows()
                ]
                text_p = [f"{v:.2f}" if v > 0 else "" for v in y_p]
                text_c = [f"{v:.2f}" if v > 0 else "" for v in y_c]
                max_y = max(max(y_p, default=0.0), max(y_c, default=0.0), 0.1)
                lbl_p_name = f"{l_p} (Hits/TID)"
                lbl_c_name = f"{col_curr} (Hits/TID)"
            else:
                y_p = df_chart[col_prev].tolist()
                y_c = df_chart[col_curr].tolist()
                text_p = [str(int(v)) if v > 0 else "" for v in y_p]
                text_c = [str(int(v)) if v > 0 else "" for v in y_c]
                max_y = max(max(y_p, default=0), max(y_c, default=0), 1)
                lbl_p_name = l_p
                lbl_c_name = col_curr

            pos_p, pos_c = compute_non_overlapping_positions(y_p, y_c, max_y)

            fig.add_trace(
                go.Scatter(
                    x=x_labels,
                    y=y_p,
                    mode="lines+markers+text",
                    name=lbl_p_name,
                    text=text_p,
                    textposition=pos_p,
                    textfont=dict(size=10, color="#475569"),
                    cliponaxis=False,
                    line=dict(color="#64748B", width=2, shape="linear"),
                    marker=dict(size=7.5, color="#FFFFFF", line=dict(color="#64748B", width=2)),
                )
            )
            fig.add_trace(
                go.Scatter(
                    x=x_labels,
                    y=y_c,
                    mode="lines+markers+text",
                    name=lbl_c_name,
                    text=text_c,
                    textposition=pos_c,
                    textfont=dict(size=10.5, color="#B44A10"),
                    cliponaxis=False,
                    line=dict(color="#E86A1F", width=2.8, shape="linear"),
                    marker=dict(size=8.5, color="#FFFFFF", line=dict(color="#E86A1F", width=2.4)),
                )
            )
            fig.update_layout(
                margin=dict(l=14, r=18, t=22, b=6),
                legend=dict(
                    orientation="h",
                    yanchor="bottom",
                    y=1.02,
                    xanchor="center",
                    x=0.5,
                    font=dict(size=10, color="#334155"),
                ),
                xaxis=dict(
                    showgrid=False,
                    range=[-0.45, max(len(x_labels) - 0.55, 0.55)],
                    tickfont=dict(size=10, color="#0F2238"),
                ),
                yaxis=dict(
                    showgrid=True,
                    gridcolor="#E8EEF5",
                    zeroline=False,
                    nticks=4,
                    range=[0, max_y * 1.42],
                    tickfont=dict(size=9.8, color="#64748B"),
                ),
                plot_bgcolor="rgba(0,0,0,0)",
                paper_bgcolor="rgba(0,0,0,0)",
                height=140,
            )
            st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})

        ratio_hdr_lbl = f"Ratio ({selected_week})" if selected_week != "TOTAL" else "Ratio (Σ)"
        ratio_hdr_tip = f"Ratio per managed ATM ({sort_col} ÷ TID Count) | National Avg: {nat_avg_ratio:.2f}"

        if not df_top_branch.empty:
            html_t6_rows = ""
            for i, (branch, row) in enumerate(df_top_branch.iterrows(), 1):
                is_sel_row = is_branch_mode and (str(branch).strip().upper() == selected_branch)
                row_cls = " class='branch-selected'" if is_sel_row else ""
                br_color = " color: #B44A10; font-weight: 800;" if is_sel_row else " font-weight: 700;"
                html_t6_rows += (
                    f"<tr{row_cls}>"
                    f"<td>{i}</td>"
                    f"<td>{int(row['TID_COUNT']) if row['TID_COUNT'] > 0 else ''}</td>"
                    f"<td style='text-align:left;{br_color}'>{esc(branch)}</td>"
                    f"<td>{fmt_vis(row['PREV'], True)}</td>"
                    f"<td>{fmt_vis(row['W1'], show_w1)}</td>"
                    f"<td>{fmt_vis(row['W2'], show_w2)}</td>"
                    f"<td>{fmt_vis(row['W3'], show_w3)}</td>"
                    f"<td>{fmt_vis(row['W4'], show_w4)}</td>"
                    f"<td style='font-weight:700;'>{fmt_vis(row['TOTAL'], True)}</td>"
                    f"<td>{format_ratio_badge(row[sort_col], row['TID_COUNT'], nat_avg_ratio)}</td>"
                    f"</tr>"
                )
        else:
            html_t6_rows = "<tr><td colspan='10'>No Data Available</td></tr>"

        st.markdown(
            f"<div class='table-scroll' style='margin-top:-4px; margin-bottom:0px;'><table class='dash-table'>"
            f"<tr>"
            f"<th style='width:5%;'>No</th>"
            f"<th style='width:10%;' title='{esc(pop_scope_branch_tip)}'>TID Count</th>"
            f"<th style='text-align:left; width:21%;'>Branch Name</th>"
            f"<th>{prev_meta['short']}</th><th>W1</th><th>W2</th><th>W3</th><th>W4</th>"
            f"<th>Σ {curr_meta['short']}</th>"
            f"<th style='width:11%;' title='{esc(ratio_hdr_tip)}'>{esc(ratio_hdr_lbl)}</th>"
            f"</tr>{html_t6_rows}</table></div>",
            unsafe_allow_html=True,
        )

# ==========================================
# 9. LOGISTICS PAGE (FROM SUPPORT_SS_ID)
# ==========================================
elif menu_pilihan == "Logistics":
    @st.cache_data(ttl=900, show_spinner=False)
    def load_logistic_block(worksheet_name, block_index):
        try:
            sh = client.open_by_key(SUPPORT_SS_ID)
            ws = sh.worksheet(worksheet_name)
            data = ws.get_all_values()
            if not data:
                return pd.DataFrame()
            blocks, current_block = [], []
            for row in data:
                is_empty = len(row) < 2 or (str(row[0]).strip() == "" and str(row[1]).strip() == "")
                if is_empty:
                    if current_block:
                        blocks.append(current_block)
                        current_block = []
                else:
                    current_block.append(row)
            if current_block:
                blocks.append(current_block)
            if block_index >= len(blocks):
                return pd.DataFrame()
            target_data = blocks[block_index]
            if len(target_data) < 2:
                return pd.DataFrame()
            headers = [str(h).strip().upper() for h in target_data[0]]
            max_cols, cleaned_data = len(headers), []
            for row in target_data[1:]:
                if len(row) > max_cols:
                    row = row[:max_cols]
                elif len(row) < max_cols:
                    row.extend([""] * (max_cols - len(row)))
                cleaned_data.append(row)
            df = pd.DataFrame(cleaned_data, columns=headers)
            df = df.loc[:, df.columns != ""]
            df = df.loc[:, ~df.columns.duplicated()]
            return df
        except Exception as e:
            st.error(f"Failed to load Logistics block '{worksheet_name}': {e}")
            return pd.DataFrame()

    def render_logistic_table(df, title):
        if df.empty:
            st.warning(f"No data available for {title}.")
            return

        st.markdown(f"<div class='section-title'>{title}</div>", unsafe_allow_html=True)
        th_html = "".join([
            f"<th style='text-align:left;'>{col}</th>" if col.upper() in ["KANWIL", "KANTOR LAYANAN"] else f"<th>{col}</th>"
            for col in df.columns
        ])

        records = df.to_dict("records")
        rows_html = "".join([
            "<tr>" + "".join([
                f"<td style='text-align:left; white-space:nowrap;'>{esc(row[col]) if pd.notna(row[col]) and str(row[col]).lower() != 'nan' else '-'}</td>"
                if col.upper() in ["KANWIL", "KANTOR LAYANAN"]
                else f"<td style='text-align:center;'>{esc(row[col]) if pd.notna(row[col]) and str(row[col]).lower() != 'nan' else '-'}</td>"
                for col in df.columns
            ]) + "</tr>"
            for row in records
        ])

        st.markdown(
            f"<div class='table-scroll' style='max-height: 400px;'>"
            f"<table class='log-table'><thead><tr>{th_html}</tr></thead><tbody>{rows_html}</tbody></table></div>",
            unsafe_allow_html=True,
        )

    tab_log_utama = st.radio(
        "MainTab",
        ["Spare Parts Stock", "Cassette Stock", "Preventive Maintenance (PM)"],
        horizontal=True,
        label_visibility="collapsed",
    )
    st.markdown("<div style='height:4px;'></div>", unsafe_allow_html=True)

    if tab_log_utama == "Spare Parts Stock":
        sub_tab_spare = st.radio("SubSpare", ["Hyosung", "Wincor", "NCR"], horizontal=True, label_visibility="collapsed")
        if sub_tab_spare == "Hyosung":
            render_logistic_table(load_logistic_block("Stock_Sparepart", 0), "Hyosung Spare Parts Inventory")
        elif sub_tab_spare == "Wincor":
            render_logistic_table(load_logistic_block("Stock_Sparepart", 1), "Wincor Spare Parts Inventory")
        elif sub_tab_spare == "NCR":
            render_logistic_table(load_logistic_block("Stock_Sparepart", 2), "NCR Spare Parts Inventory")

    elif tab_log_utama == "Cassette Stock":
        sub_tab_cass = st.radio("SubCass", ["Cassette Inventory", "Damaged Cassette Monitoring"], horizontal=True, label_visibility="collapsed")
        col_tabel, _ = st.columns([8.5, 1.5])
        with col_tabel:
            if sub_tab_cass == "Cassette Inventory":
                df_log = load_logistic_block("Stock_Cassete_Weekly", 0)
                df_log.columns = [str(c).replace(" GOOD ", "<br>GOOD ") for c in df_log.columns]
                render_logistic_table(df_log, "Weekly Cassette Stock Inventory")
            elif sub_tab_cass == "Damaged Cassette Monitoring":
                df_log = load_logistic_block("Stock_Cassete_Weekly", 1)
                render_logistic_table(df_log, "Damaged Cassette Monitoring Report")

    elif tab_log_utama == "Preventive Maintenance (PM)":
        sub_tab_pm = st.radio("SubPM", ["Quarterly PM", "Cassette PM"], horizontal=True, label_visibility="collapsed")
        col_tabel, _ = st.columns([6, 4])
        with col_tabel:
            if sub_tab_pm == "Quarterly PM":
                render_logistic_table(load_logistic_block("Preventive_Maintenance", 0), "ATM Quarterly PM Schedule")
            elif sub_tab_pm == "Cassette PM":
                render_logistic_table(load_logistic_block("Preventive_Maintenance", 1), "Cassette PM Monitoring")
else:
    st.info("Please select a monitoring category from the top navigation menu.")
