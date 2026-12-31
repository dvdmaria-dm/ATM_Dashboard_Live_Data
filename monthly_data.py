# ==============================================================================
# monthly_data.py
# Modern gspread Auth, 3-Population Dynamic Fleet Engine (Weekly Standard),
# Multi-Visit SLM Loader, & Vectorized Analytics
# ==============================================================================

import urllib.parse
from datetime import datetime
import gspread
import pandas as pd
import streamlit as st

from monthly_config import (
    V2_SPREADSHEET_ID,
    LEGACY_SPREADSHEET_ID,
    SLM_SPREADSHEET_ID,
    SHEET_V2_MASTER,
    SHEET_V2_SYNC,
    SHEET_V2_GARANSI,
    SHEET_SLM_LOG,
    SHEET_LEGACY_INPUT,
    SHEET_LEGACY_FOLLOWUP,
    COLORS,
)


# ==========================================
# 1. AUTHENTICATION (MODERN GSPREAD)
# ==========================================
@st.cache_resource
def get_gspread_client():
    try:
        if "gcp_service_account" in st.secrets:
            creds_dict = dict(st.secrets["gcp_service_account"])
            return gspread.service_account_from_dict(creds_dict)
        return gspread.service_account(filename="credentials.json")
    except Exception as e:
        st.toast(f"Google Sheets authentication failed: {e}", icon="⚠️")
        return None


def _gviz_csv_url(spreadsheet_id: str, sheet_name: str, range_name: str = "") -> str:
    encoded_sheet = urllib.parse.quote(sheet_name)
    url = f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/gviz/tq?tqx=out:csv&sheet={encoded_sheet}"
    if range_name:
        url += f"&range={urllib.parse.quote(range_name)}"
    return url


def _clean_tid(series: pd.Series) -> pd.Series:
    return (
        series.astype(str)
        .str.replace(r"\.0$", "", regex=True)
        .str.strip()
        .str.upper()
    )


def _clean_branch(series: pd.Series) -> pd.Series:
    return (
        series.astype(str)
        .str.replace(r"(?i)^KEJAR\s+", "", regex=True)
        .str.strip()
        .str.upper()
    )


def _clean_optional_text(val) -> str:
    txt = str(val).strip() if pd.notna(val) else ""
    if txt.lower() in ("", "-", "--", "nan", "none", "n/a"):
        return ""
    return txt


# ==========================================
# 2. CORE DATA LOADERS (AIMS_MASTER_V2_DB)
# ==========================================
@st.cache_data(ttl=1800, show_spinner=False)
def load_v2_master() -> pd.DataFrame:
    """Loads AIMS_Master_V2 (Columns A-O) with strict type normalization."""
    url = _gviz_csv_url(V2_SPREADSHEET_ID, SHEET_V2_MASTER)
    try:
        df = pd.read_csv(url, low_memory=False)
    except Exception:
        client = get_gspread_client()
        if not client:
            return pd.DataFrame()
        try:
            ws = client.open_by_key(V2_SPREADSHEET_ID).worksheet(SHEET_V2_MASTER)
            raw = ws.get_all_values()
            if len(raw) < 2:
                return pd.DataFrame()
            df = pd.DataFrame(raw[1:], columns=raw[0])
        except Exception as e:
            st.toast(f"Failed to load AIMS_Master_V2: {e}", icon="⚠️")
            return pd.DataFrame()

    expected_cols = [
        "TANGGAL", "PERIODE", "BULAN", "WEEK", "TID", "LOKASI", "CABANG",
        "WAKTU INSERT", "KATEGORI", "JUMLAH_COMPLAIN", "Status Project",
        "DETAIL_PROBLEM", "STATUS_GARANSI", "VENDOR_MESIN", "MERK",
    ]
    for col in expected_cols:
        if col not in df.columns:
            df[col] = ""

    df = df[expected_cols].copy()
    df["TID"] = _clean_tid(df["TID"])
    df["CABANG"] = _clean_branch(df["CABANG"])
    df["LOKASI"] = df["LOKASI"].fillna("").astype(str).str.strip()
    df["KATEGORI"] = df["KATEGORI"].fillna("").astype(str).str.strip()
    df["KATEGORI_KEY"] = df["KATEGORI"].str.upper()
    df["DETAIL_PROBLEM"] = df["DETAIL_PROBLEM"].fillna("").astype(str).str.strip()
    df["MERK"] = df["MERK"].fillna("-").astype(str).str.strip().replace("", "-")
    df["JUMLAH_COMPLAIN"] = (
        pd.to_numeric(df["JUMLAH_COMPLAIN"], errors="coerce").fillna(0).astype(int)
    )

    df["TANGGAL"] = pd.to_datetime(df["TANGGAL"], errors="coerce")
    periode_dt = pd.to_datetime(df["PERIODE"].astype(str).str.strip(), format="%Y-%m", errors="coerce")
    periode_dt = periode_dt.fillna(df["TANGGAL"])
    df = df.dropna(subset=["TANGGAL"]).copy()
    df["Periode"] = periode_dt.loc[df.index].dt.to_period("M")
    df = df.dropna(subset=["Periode"])

    return df


@st.cache_data(ttl=600, show_spinner=False)
def load_sync_status() -> dict:
    """Reads latest pipeline sync timestamp and health from Sync_Log."""
    default_info = {"last_sync": "Not detected", "all_ok": True, "summary": "V2 DB CONNECTED"}
    url = _gviz_csv_url(V2_SPREADSHEET_ID, SHEET_V2_SYNC, "A1:F7")
    try:
        df = pd.read_csv(url)
        if df.empty or "SYNC_SUKSES_TERAKHIR" not in df.columns:
            return default_info

        times = pd.to_datetime(df["SYNC_SUKSES_TERAKHIR"], errors="coerce").dropna()
        last_sync = times.max().strftime("%d %b %Y %H:%M WIB") if not times.empty else "-"
        statuses = df["STATUS_TERKINI"].astype(str).str.strip().str.upper()
        all_ok = (statuses == "OK").all() if not statuses.empty else True
        return {
            "last_sync": last_sync,
            "all_ok": all_ok,
            "summary": "SYNC OPTIMAL" if all_ok else "CHECK SYNC LOG",
        }
    except Exception:
        return default_info


@st.cache_data(ttl=86400, show_spinner=False)
def load_asset_populations() -> dict:
    """
    Computes the 3 standardized Weekly ATM fleet populations dynamically
    from 'Status Garansi' in AIMS_MASTER_V2_DB (CRM excluded):
      1. elastic_complain : Non-Warranty CRO ATMs (~535-536 ATMs)
      2. df_repeat        : Non-Warranty CRO + TID NON ECP + ATM (~468-470 ATMs)
      3. out_flm          : All FLM ATMs (TID NON ECP + ATM, Warranty & Non-Warranty, ~608 ATMs)
    """
    empty_pops = {
        "elastic_complain": {"total": 0, "by_branch": {}},
        "df_repeat": {"total": 0, "by_branch": {}},
        "out_flm": {"total": 0, "by_branch": {}},
    }

    url = _gviz_csv_url(V2_SPREADSHEET_ID, SHEET_V2_GARANSI)
    try:
        df = pd.read_csv(url, low_memory=False)
    except Exception:
        client = get_gspread_client()
        if not client:
            return empty_pops
        try:
            ws = client.open_by_key(V2_SPREADSHEET_ID).worksheet(SHEET_V2_GARANSI)
            raw = ws.get_all_values()
            if len(raw) < 2:
                return empty_pops
            headers = []
            seen = {}
            for h in raw[0]:
                if h in seen:
                    seen[h] += 1
                    headers.append(f"{h}_{seen[h]}")
                else:
                    seen[h] = 0
                    headers.append(h)
            df = pd.DataFrame(raw[1:], columns=headers)
        except Exception:
            return empty_pops

    if df.empty:
        return empty_pops

    # First-occurrence normalized column lookup (safely handles duplicate "Vendor Mesin")
    col_map = {}
    for c in df.columns:
        key = c.strip().lower()
        if key not in col_map:
            col_map[key] = c

    tid_col = col_map.get("tid")
    cpc_col = col_map.get("pengelola_cpc")
    garansi_col = col_map.get("status garansi")
    jenis_col = col_map.get("jenis")
    vendor_col = col_map.get("vendor mesin")
    ech_col = col_map.get("ech")

    if not tid_col or not cpc_col:
        return empty_pops

    d = df.copy()
    d["TID_CLEAN"] = _clean_tid(d[tid_col])
    d["CABANG_CLEAN"] = _clean_branch(d[cpc_col])
    d["GARANSI_CLEAN"] = d[garansi_col].fillna("").astype(str).str.strip().str.upper() if garansi_col else ""
    d["JENIS_CLEAN"] = d[jenis_col].fillna("").astype(str).str.strip().str.upper() if jenis_col else ""
    d["VENDOR_CLEAN"] = d[vendor_col].fillna("").astype(str).str.strip().str.upper() if vendor_col else ""
    d["ECH_CLEAN"] = d[ech_col].fillna("").astype(str).str.strip().str.upper() if ech_col else "ATM"

    d = d[d["TID_CLEAN"] != ""].copy()

    is_atm = d["ECH_CLEAN"] == "ATM"
    is_non_ecp = (d["JENIS_CLEAN"] == "TID NON ECP") if jenis_col else pd.Series(True, index=d.index)
    is_non_garansi_cro = d["GARANSI_CLEAN"] == "NON GARANSI - CRO"
    is_cro_vendor = (d["VENDOR_CLEAN"] == "CRO KEJAR") if vendor_col else is_non_garansi_cro

    def _summarize(mask: pd.Series) -> dict:
        sub = d[mask].drop_duplicates(subset=["TID_CLEAN"])
        return {
            "total": int(sub["TID_CLEAN"].nunique()),
            "by_branch": sub.groupby("CABANG_CLEAN")["TID_CLEAN"].nunique().to_dict(),
        }

    return {
        "elastic_complain": _summarize((is_non_garansi_cro | is_cro_vendor) & is_atm),
        "df_repeat": _summarize(is_non_garansi_cro & is_non_ecp & is_atm),
        "out_flm": _summarize(is_non_ecp & is_atm),
    }


# ==========================================
# 3. LAZY LOADERS (SLM VISIT, LEGACY, LOGISTICS)
# ==========================================
@st.cache_data(ttl=3600, show_spinner=False)
def load_slm_visit_map(max_visits: int = 3) -> dict:
    """
    Loads SLM Visit Log from ATM INTEGRATED MONITORING SYSTEM.
    Structure: A=No, B=TID, C=Lokasi, D=Cabang, E=TGL Visit SLM,
               F=Action, G=Bulan, H=Tahun, I=Replace/Repair, J=Part Yang diganti
    Returns {TID: [up to max_visits most recent visit dicts]}.
    """
    if not SLM_SPREADSHEET_ID or "PASTE_ID" in SLM_SPREADSHEET_ID:
        return {}

    df = pd.DataFrame()
    url = _gviz_csv_url(SLM_SPREADSHEET_ID, SHEET_SLM_LOG)
    try:
        df = pd.read_csv(url, low_memory=False)
    except Exception:
        client = get_gspread_client()
        if client:
            try:
                ws = client.open_by_key(SLM_SPREADSHEET_ID).worksheet(SHEET_SLM_LOG)
                raw = ws.get_all_values()
                if len(raw) >= 2:
                    df = pd.DataFrame(raw[1:], columns=raw[0])
            except Exception as e:
                st.toast(f"Failed to load SLM Visit Log: {e}", icon="⚠️")
                return {}

    if df.empty or len(df.columns) < 6:
        return {}

    res = pd.DataFrame()
    res["TID"] = _clean_tid(df.iloc[:, 1])
    res["TGL_RAW"] = df.iloc[:, 4].fillna("").astype(str).str.strip()
    res["TGL_DT"] = pd.to_datetime(res["TGL_RAW"], errors="coerce")
    res["ACTION"] = df.iloc[:, 5].fillna("").astype(str).str.strip()
    res["TYPE"] = df.iloc[:, 8].apply(_clean_optional_text) if len(df.columns) > 8 else ""
    res["PART"] = df.iloc[:, 9].apply(_clean_optional_text) if len(df.columns) > 9 else ""

    res = res[res["TID"] != ""].sort_values(by="TGL_DT", ascending=False, na_position="last")

    visit_map = {}
    for row in res.itertuples(index=False):
        bucket = visit_map.setdefault(row.TID, [])
        if len(bucket) >= max_visits:
            continue
        tgl_str = row.TGL_DT.strftime("%d %b %Y") if pd.notna(row.TGL_DT) else row.TGL_RAW[:10]
        bucket.append({
            "tgl": tgl_str or "-",
            "action": row.ACTION or "-",
            "type": row.TYPE,
            "part": row.PART,
        })
    return visit_map


@st.cache_data(ttl=3600, show_spinner=False)
def load_dashboard_inputs() -> pd.DataFrame:
    """Loads Action Plan & Follow-up Summary history from Legacy DB."""
    client = get_gspread_client()
    if not client:
        return pd.DataFrame()
    try:
        sheet = client.open_by_key(LEGACY_SPREADSHEET_ID).worksheet(SHEET_LEGACY_INPUT)
        if not sheet.row_values(1):
            sheet.append_row([
                "Timestamp", "Bulan", "Kategori", "Action_Plan",
                "Qty_1", "Qty_2", "Qty_3", "Qty_4",
            ])
        return pd.DataFrame(sheet.get_all_records())
    except Exception:
        return pd.DataFrame()


def save_dashboard_input(bulan: str, kategori: str, act_plan: str, q1: int, q2: int, q3: int, q4: int) -> tuple[bool, str]:
    """Saves new Action Plan & Follow-up Summary quantities to Legacy DB."""
    client = get_gspread_client()
    if not client:
        return False, "Google Sheets connection is unavailable."
    try:
        sheet = client.open_by_key(LEGACY_SPREADSHEET_ID).worksheet(SHEET_LEGACY_INPUT)
        sheet.append_row([
            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            bulan, kategori, act_plan, int(q1), int(q2), int(q3), int(q4),
        ])
        load_dashboard_inputs.clear()
        return True, "Data saved to database successfully!"
    except Exception as e:
        return False, f"Failed to save data: {e}"


@st.cache_data(ttl=3600, show_spinner=False)
def load_followup_tables() -> dict:
    """Single-fetch Summary_Monitoring_Cash for both Elastic & Complain."""
    result = {"Elastic": pd.DataFrame(), "Complain": pd.DataFrame()}
    url = _gviz_csv_url(LEGACY_SPREADSHEET_ID, SHEET_LEGACY_FOLLOWUP)
    try:
        df_raw = pd.read_csv(url, header=None).fillna("")
    except Exception:
        return result

    n_rows, n_cols = df_raw.shape

    for i in range(n_rows):
        row_vals = df_raw.iloc[i].astype(str).values
        for j in range(n_cols - 1):
            if "STATUS" in row_vals[j] and "Pending" in row_vals[j + 1]:
                result["Elastic"] = df_raw.iloc[i : i + 5, j : j + 5].copy()
                break
        if not result["Elastic"].empty:
            break

    for i in range(n_rows - 1):
        row_vals = df_raw.iloc[i].astype(str).values
        next_vals = df_raw.iloc[i + 1].astype(str).values
        for j in range(n_cols):
            if "STATUS" in row_vals[j] and "Belum Lengkap" in next_vals[j]:
                result["Complain"] = df_raw.iloc[i : i + 4, j : j + 5].copy()
                break
        if not result["Complain"].empty:
            break

    return result


@st.cache_data(ttl=3600, show_spinner=False)
def load_logistic_csv(sheet_name: str, range_name: str) -> pd.DataFrame:
    url = _gviz_csv_url(LEGACY_SPREADSHEET_ID, sheet_name, range_name)
    try:
        return pd.read_csv(url).fillna("")
    except Exception:
        return pd.DataFrame()


@st.cache_data(ttl=3600, show_spinner=False)
def load_logistic_sheet_blocks(worksheet_name: str, block_slices: dict) -> dict:
    """Single-fetch 1 worksheet via gspread, then slice multiple ranges in memory."""
    out = {k: pd.DataFrame() for k in block_slices}
    client = get_gspread_client()
    if not client:
        return out
    try:
        raw = client.open_by_key(LEGACY_SPREADSHEET_ID).worksheet(worksheet_name).get_all_values()
        if not raw:
            return out
        for name, (r0, r1, c1) in block_slices.items():
            sub = [row[:c1] for row in raw[r0:r1] if any(str(x).strip() for x in row[:c1])]
            if len(sub) > 1:
                out[name] = pd.DataFrame(sub[1:], columns=sub[0])
            elif len(sub) == 1:
                out[name] = pd.DataFrame(columns=sub[0])
        return out
    except Exception:
        return out


# ==========================================
# 4. VECTORIZED ANALYTICS HELPERS
# ==========================================
def get_latest_input(df_inputs: pd.DataFrame, bulan: str, kategori: str) -> tuple:
    """Case-insensitive category match so 'OUT FLM' preserves legacy 'OUT Flm' records."""
    if df_inputs.empty or "Bulan" not in df_inputs.columns or "Kategori" not in df_inputs.columns:
        return "", 0, 0, 0, 0
    sub = df_inputs[
        (df_inputs["Bulan"].astype(str).str.strip().str.upper() == bulan.strip().upper())
        & (df_inputs["Kategori"].astype(str).str.strip().str.upper() == kategori.strip().upper())
    ]
    if sub.empty:
        return "", 0, 0, 0, 0
    latest = sub.iloc[-1]

    def _safe_int(val):
        try:
            return int(float(val)) if pd.notna(val) and str(val).strip() != "" else 0
        except Exception:
            return 0

    return (
        str(latest.get("Action_Plan", "") or ""),
        _safe_int(latest.get("Qty_1", 0)),
        _safe_int(latest.get("Qty_2", 0)),
        _safe_int(latest.get("Qty_3", 0)),
        _safe_int(latest.get("Qty_4", 0)),
    )


def calculate_mom(current: int, prev: int) -> tuple[float, str, str]:
    if prev == 0 and current == 0:
        return 0.0, COLORS["slate"], "-"
    if prev == 0 and current > 0:
        return 100.0, COLORS["red"], "▲"
    mom = ((current - prev) / prev) * 100.0
    if mom > 0:
        return mom, COLORS["red"], "▲"
    if mom < 0:
        return mom, COLORS["green"], "▼"
    return 0.0, COLORS["slate"], "-"


def compute_tiering(df_sub: pd.DataFrame, calc_method: str = "freq") -> tuple[int, int, int, int]:
    if df_sub.empty:
        return 0, 0, 0, 0
    if calc_method == "complain":
        vc = df_sub.groupby("TID")["JUMLAH_COMPLAIN"].sum()
        vc = vc[vc > 0]
    else:
        vc = df_sub["TID"].value_counts()
    t1 = int((vc == 1).sum())
    t23 = int(((vc >= 2) & (vc <= 3)).sum())
    t3 = int((vc > 3).sum())
    return t1, t23, t3, int(len(vc))


def compute_metric_value(df_sub: pd.DataFrame, calc_method: str = "freq") -> int:
    if df_sub.empty:
        return 0
    if calc_method == "complain":
        return int(df_sub["JUMLAH_COMPLAIN"].sum())
    return int(len(df_sub))


def build_branch_summary(
    df_kat: pd.DataFrame,
    m1: pd.Period,
    m2: pd.Period,
    m3: pd.Period,
    branch_asset_map: dict,
    calc_method: str = "freq",
) -> pd.DataFrame:
    """Vectorized branch performance summary."""
    if df_kat.empty:
        return pd.DataFrame()

    df_3m = df_kat[df_kat["Periode"].isin([m1, m2, m3])]
    if df_3m.empty:
        return pd.DataFrame()

    if calc_method == "complain":
        piv = df_3m.groupby(["CABANG", "Periode"])["JUMLAH_COMPLAIN"].sum().unstack(fill_value=0)
    else:
        piv = df_3m.groupby(["CABANG", "Periode"]).size().unstack(fill_value=0)

    summary = pd.DataFrame(index=piv.index)
    summary["TOTAL_ATM"] = [int(branch_asset_map.get(cab, 0)) for cab in summary.index]
    summary["M1"] = piv[m1].astype(int) if m1 in piv.columns else 0
    summary["M2"] = piv[m2].astype(int) if m2 in piv.columns else 0
    summary["M3"] = piv[m3].astype(int) if m3 in piv.columns else 0
    summary = summary.reset_index()

    moms = [calculate_mom(r.M3, r.M2) for r in summary.itertuples(index=False)]
    summary["MoM"] = [x[0] for x in moms]
    summary["Color"] = [x[1] for x in moms]
    summary["Arrow"] = [x[2] for x in moms]

    return summary.sort_values(by=["M3", "M2"], ascending=[False, False]).reset_index(drop=True)
