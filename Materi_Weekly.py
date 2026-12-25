import html
import os
import re
from datetime import datetime, timedelta, timezone
from decimal import Decimal, ROUND_HALF_UP

import gspread
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
import streamlit.components.v1 as components
from google.oauth2.service_account import Credentials

# ==========================================
# 1. KONFIGURASI PAGE, KONSTANTA & KONEKSI
# ==========================================
st.set_page_config(
    page_title="ATM Performance Monitoring",
    layout="wide",
    initial_sidebar_state="collapsed",
)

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

# Kontrak case-sensitive WebApp_Notes (sinkron 100% dengan WeeklyPresent.gs)
NOTES_CAT_KEY_MAP = {
    "ELASTIC": "elastic",
    "COMPLAIN": "complain",
    "DF REPEAT": "dfRepeat",
    "OUT FLM": "outFlm",
}

# Konfigurasi urutan, label tampilan, dan aturan SLA Breakdown Problem Type
# Aturan SLA OUT Flm: HANYA CO & CO DF = 30m, selain itu semua = 2j
OUT_FLM_CANONICAL_ORDER = ["CO DF", "CO", "DF", "OFF", "CR", "CARD READER", "EPP"]
DF_REPEAT_CANONICAL_ORDER = ["CO DF", "DF"]
OUT_FLM_30M_SET = {"CO", "CO DF"}

PROBLEM_DISPLAY_MAP = {
    "CO DF": "CO DF",
    "CO": "CO",
    "DF": "DF",
    "OFF": "OFF",
    "CR": "CR",
    "CARD READER": "Card Reader",
    "EPP": "EPP",
    "LAINNYA": "Lainnya",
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
# 2. CSS STYLING
# ==========================================
st.markdown("""
    <style>
        .block-container {
            padding-top: 1.5rem !important;
            padding-bottom: 0.5rem !important;
            padding-left: 2rem !important;
            padding-right: 2rem !important;
            max-width: 100% !important;
            background-color: #F8FAFC;
        }
        header {visibility: hidden;}
        footer {visibility: hidden;}

        .table-scroll {
            max-height: 155px;
            overflow-y: auto;
            overflow-x: auto;
            border-radius: 6px;
            border: 1px solid #E2E8F0;
            box-shadow: 0 1px 3px rgba(0, 0, 0, 0.05);
            margin-bottom: 12px;
            background-color: #FFFFFF;
            -ms-overflow-style: none;
            scrollbar-width: none;
        }
        .table-scroll::-webkit-scrollbar { display: none; }

        .dash-table {
            width: 100%;
            border-collapse: separate; border-spacing: 0;
            font-family: 'Inter', 'Segoe UI', sans-serif;
            font-size: 10.5px; text-align: center;
        }
        .dash-table th {
            background-color: #00529C; color: #FFFFFF;
            padding: 5px 4px; font-weight: 600; text-transform: uppercase;
            font-size: 9px; border-bottom: 2px solid #003A70;
            position: sticky; top: 0; z-index: 10;
        }
        .dash-table td { padding: 4px 3px; border-bottom: 1px solid #F1F5F9; color: #334155; }
        .dash-table tr:last-child td { border-bottom: none; }
        .dash-table tr:nth-child(even) { background-color: #F8FAFC; }
        .dash-table tr:hover { background-color: #E2E8F0; }

        /* Highlight baris cabang aktif pada tabel Top Problem Branches */
        .dash-table tr.branch-selected td {
            background-color: #FFF7ED !important;
            color: #0F172A !important;
            border-top: 1px solid #FDBA74;
            border-bottom: 1px solid #FDBA74;
        }
        .dash-table tr.branch-selected td:first-child {
            box-shadow: inset 3px 0 0 #F37021;
            font-weight: 700;
            color: #C2410C !important;
        }

        .sla-pill {
            display: inline-block;
            padding: 1px 6px;
            border-radius: 99px;
            font-size: 9px;
            font-weight: 700;
            letter-spacing: 0.2px;
        }
        .sla-pill.fast { background-color: #FFF7ED; color: #C2410C; border: 1px solid #FDBA74; }
        .sla-pill.std { background-color: #EFF6FF; color: #00529C; border: 1px solid #BFDBFE; }

        /* Badge Rasio Cabang (vs Rata-rata Nasional) */
        .ratio-badge {
            display: inline-block;
            padding: 1px 6px;
            border-radius: 4px;
            font-size: 10px;
            font-weight: 700;
            font-variant-numeric: tabular-nums;
        }
        .ratio-badge.high { background-color: #FEE2E2; color: #B91C1C; }
        .ratio-badge.mid { background-color: #FEF3C7; color: #B45309; }
        .ratio-badge.low { background-color: #DCFCE7; color: #15803D; }
        .ratio-badge.na { background-color: transparent; color: #94A3B8; font-weight: 500; }

        /* Baris judul sejajar persis 1 baris (tanpa mendorong tinggi kolom) */
        .section-title-row {
            display: flex;
            align-items: center;
            gap: 6px;
            flex-wrap: nowrap;
            margin-bottom: 4px;
            margin-top: 0px;
            min-height: 18px;
        }
        .filter-pill {
            display: inline-block;
            font-size: 9.5px;
            font-weight: 700;
            color: #C2410C;
            background-color: #FFF7ED;
            border: 1px solid #FDBA74;
            border-radius: 99px;
            padding: 0px 7px;
            line-height: 1.4;
            white-space: nowrap;
        }
        .nat-pill {
            display: inline-block;
            font-size: 9px;
            font-weight: 600;
            color: #475569;
            background-color: #F1F5F9;
            border: 1px solid #CBD5E1;
            border-radius: 99px;
            padding: 0px 6px;
            line-height: 1.4;
            white-space: nowrap;
        }

        /* Accordion Utama Breakdown by Problem Type (Instant Toggle, Zero Reload) */
        details.breakdown-acc {
            margin-bottom: 12px;
            border-radius: 6px;
            border: 1px solid #E2E8F0;
            background-color: #FFFFFF;
            box-shadow: 0 1px 3px rgba(0, 0, 0, 0.05);
            overflow: hidden;
        }
        details.breakdown-acc > summary {
            list-style: none;
            cursor: pointer;
            padding: 7px 10px;
            background-color: #FFFFFF;
            display: flex;
            align-items: center;
            justify-content: space-between;
            user-select: none;
            transition: background-color 0.15s ease;
        }
        details.breakdown-acc > summary::-webkit-details-marker {
            display: none;
        }
        details.breakdown-acc > summary:hover {
            background-color: #F1F5F9;
        }
        details.breakdown-acc[open] > summary {
            border-bottom: 1px solid #E2E8F0;
            background-color: #F8FAFC;
        }
        .acc-title {
            font-size: 12px;
            font-weight: 700;
            color: #00529C;
            border-left: 4px solid #F37021;
            padding-left: 6px;
            line-height: 1.2;
        }
        .acc-right {
            display: flex;
            align-items: center;
            gap: 8px;
        }
        .acc-badge {
            font-size: 10px;
            font-weight: 600;
            color: #00529C;
            background-color: #EFF6FF;
            border: 1px solid #BFDBFE;
            border-radius: 99px;
            padding: 1px 8px;
            white-space: nowrap;
        }
        .acc-chevron {
            font-size: 11px;
            font-weight: 800;
            color: #00529C;
            transition: transform 0.2s ease, color 0.2s ease;
            display: inline-block;
            line-height: 1;
        }
        details.breakdown-acc[open] > summary .acc-chevron {
            transform: rotate(180deg);
            color: #F37021;
        }

        /* Nested Drill-Down per Tipe Problem -> Daftar TID */
        .drill-section-hdr {
            background-color: #F1F5F9;
            border-top: 1px solid #E2E8F0;
            border-bottom: 1px solid #E2E8F0;
            padding: 4px 10px;
            font-size: 9.5px;
            font-weight: 700;
            color: #475569;
            text-transform: uppercase;
            letter-spacing: 0.4px;
            display: flex;
            align-items: center;
            justify-content: space-between;
        }
        details.prob-drill {
            border-bottom: 1px solid #E2E8F0;
            background-color: #FFFFFF;
        }
        details.prob-drill:last-child {
            border-bottom: none;
        }
        details.prob-drill > summary {
            list-style: none;
            cursor: pointer;
            padding: 5.5px 10px;
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 8px;
            user-select: none;
            background-color: #FFFFFF;
            transition: background-color 0.15s ease;
        }
        details.prob-drill > summary::-webkit-details-marker {
            display: none;
        }
        details.prob-drill > summary:hover {
            background-color: #F8FAFC;
        }
        details.prob-drill[open] > summary {
            background-color: #EFF6FF;
            border-bottom: 1px solid #DBEAFE;
        }
        .drill-left {
            display: flex;
            align-items: center;
            gap: 6px;
            font-size: 10.5px;
            font-weight: 700;
            color: #0F172A;
        }
        .drill-right {
            display: flex;
            align-items: center;
            gap: 6px;
            flex-wrap: wrap;
            justify-content: flex-end;
        }
        .drill-chip {
            font-size: 9.5px;
            font-weight: 600;
            color: #334155;
            background-color: #F1F5F9;
            border: 1px solid #E2E8F0;
            border-radius: 99px;
            padding: 1px 7px;
            white-space: nowrap;
        }
        .drill-chip.warn {
            color: #9A3412;
            background-color: #FFF7ED;
            border-color: #FED7AA;
        }
        .drill-chip.night {
            color: #1E3A8A;
            background-color: #EEF2FF;
            border-color: #C7D2FE;
        }
        .drill-chevron {
            font-size: 10px;
            font-weight: 800;
            color: #64748B;
            transition: transform 0.2s ease, color 0.2s ease;
            display: inline-block;
            line-height: 1;
        }
        details.prob-drill[open] > summary .drill-chevron {
            transform: rotate(180deg);
            color: #F37021;
        }
        .drill-table-wrap {
            max-height: 175px;
            overflow-y: auto;
            overflow-x: auto;
            background-color: #FFFFFF;
        }
        .drill-table-wrap::-webkit-scrollbar { width: 5px; height: 5px; }
        .drill-table-wrap::-webkit-scrollbar-thumb { background: #CBD5E1; border-radius: 4px; }
        .dash-table.drill-table th {
            background-color: #1E40AF;
            font-size: 8.5px;
            padding: 4px 3px;
            border-bottom: 1px solid #1E3A8A;
        }
        .dash-table.drill-table td {
            font-size: 10px;
            padding: 3.5px 3px;
        }

        .log-table {
            width: 100%; border-collapse: separate; border-spacing: 0;
            font-family: 'Inter', 'Segoe UI', sans-serif;
            font-size: 10.5px; text-align: center; table-layout: fixed;
        }
        .log-table th {
            background-color: #00529C; color: #FFFFFF;
            padding: 5px 4px; font-weight: 600; text-transform: uppercase;
            font-size: 9px; border-bottom: 2px solid #003A70;
            position: sticky; top: 0; z-index: 10;
            word-wrap: break-word; word-break: break-word; white-space: normal; vertical-align: middle;
        }
        .log-table td {
            padding: 4px 3px; border-bottom: 1px solid #F1F5F9; color: #334155;
            word-wrap: break-word; word-break: break-word; white-space: normal; vertical-align: middle;
        }
        .log-table tr:last-child td { border-bottom: none; }
        .log-table tr:nth-child(even) { background-color: #F8FAFC; }
        .log-table tr:hover { background-color: #E2E8F0; }

        .section-title {
            font-size: 12px; font-weight: 700; color: #00529C;
            margin-bottom: 4px; margin-top: 0px;
            border-left: 4px solid #F37021; padding-left: 6px;
            line-height: 1.3;
        }
        .note-label {
            font-size: 11px; font-weight: 700; color: #003A70;
            margin-bottom: 2px; margin-top: 2px;
        }

        /* Selectbox Cabang, Bulan & Week ramping dan sejajar 38px */
        div[data-baseweb="select"] > div {
            font-size: 11.5px !important; font-weight: 600 !important;
            padding-top: 2px !important; padding-bottom: 2px !important;
            min-height: 38px !important; height: 38px !important;
            border-radius: 6px !important; color: #00529C !important;
            border-color: #CBD5E1 !important;
        }

        /* Tombol Refresh atas sejajar 38px dengan dropdown & fullscreen */
        div[data-testid="stButton"] button {
            min-height: 38px !important; height: 38px !important;
            padding: 0px 8px !important;
            border-radius: 6px !important;
            border: 1px solid #CBD5E1 !important;
            background-color: #FFFFFF !important;
            color: #00529C !important;
            font-weight: 700 !important;
            transition: all 0.15s ease !important;
        }
        div[data-testid="stButton"] button:hover {
            background-color: #00529C !important;
            color: #FFFFFF !important;
            border-color: #00529C !important;
        }

        /* Radio Navigation Tabs (Navigasi Utama & Sub-Tab Logistic) */
        div[data-testid="stRadio"] > div[role="radiogroup"],
        div.row-widget.stRadio > div[role="radiogroup"] {
            display: flex !important; flex-direction: row !important; gap: 4px !important;
            align-items: flex-end !important; border-bottom: 2px solid #E2E8F0 !important; padding-bottom: 0px !important;
        }
        div[data-testid="stRadio"] > div[role="radiogroup"] label > div:first-child,
        div.row-widget.stRadio > div[role="radiogroup"] label > div:first-child { display: none !important; }

        div[data-testid="stRadio"] > div[role="radiogroup"] label,
        div.row-widget.stRadio > div[role="radiogroup"] label {
            background-color: #F1F5F9 !important; padding: 9px 14px !important; border-radius: 8px 8px 0px 0px !important;
            cursor: pointer !important; border: none !important; border-bottom: 4px solid transparent !important;
            transition: all 0.2s ease-in-out !important; margin-bottom: 0px !important; box-shadow: none !important;
            white-space: nowrap !important;
        }
        div[data-testid="stRadio"] > div[role="radiogroup"] label p,
        div.row-widget.stRadio > div[role="radiogroup"] label p {
            color: #00529C !important; font-weight: 600 !important; font-size: 11.5px !important; margin: 0px !important;
        }

        div[data-testid="stRadio"] > div[role="radiogroup"] label:hover,
        div.row-widget.stRadio > div[role="radiogroup"] label:hover { background-color: #E2E8F0 !important; }
        div[data-testid="stRadio"] > div[role="radiogroup"] label:hover p,
        div.row-widget.stRadio > div[role="radiogroup"] label:hover p { color: #003A70 !important; }

        div[data-testid="stRadio"] > div[role="radiogroup"] label:has(input:checked),
        div[data-testid="stRadio"] > div[role="radiogroup"] label[data-checked="true"] {
            background-color: #00529C !important; border-bottom: 4px solid #F37021 !important;
            box-shadow: 0 -2px 5px rgba(0,0,0,0.1) !important;
        }
        div[data-testid="stRadio"] > div[role="radiogroup"] label:has(input:checked) p,
        div[data-testid="stRadio"] > div[role="radiogroup"] label[data-checked="true"] p { color: #FFFFFF !important; }

        /* Mini Switch Segmented Pill khusus Sort Branch (Volume | Rasio) — terisolasi total dari Nav Tab */
        div[data-testid="stRadio"]:has(div[role="radiogroup"][aria-label="SortBranch"]) {
            display: flex !important;
            justify-content: flex-end !important;
            width: 100% !important;
            margin-top: -4px !important;
            margin-bottom: -6px !important;
        }
        div[data-testid="stRadio"] > div[role="radiogroup"][aria-label="SortBranch"],
        div.row-widget.stRadio > div[role="radiogroup"][aria-label="SortBranch"] {
            display: inline-flex !important;
            flex-direction: row !important;
            align-items: center !important;
            gap: 2px !important;
            background-color: #E2E8F0 !important;
            padding: 2px !important;
            border-radius: 6px !important;
            border-bottom: none !important;
            width: auto !important;
        }
        div[data-testid="stRadio"] > div[role="radiogroup"][aria-label="SortBranch"] label,
        div.row-widget.stRadio > div[role="radiogroup"][aria-label="SortBranch"] label {
            background-color: transparent !important;
            padding: 2px 10px !important;
            border-radius: 4px !important;
            border: none !important;
            border-bottom: none !important;
            box-shadow: none !important;
            min-height: 20px !important;
        }
        div[data-testid="stRadio"] > div[role="radiogroup"][aria-label="SortBranch"] label p,
        div.row-widget.stRadio > div[role="radiogroup"][aria-label="SortBranch"] label p {
            color: #475569 !important;
            font-size: 10px !important;
            font-weight: 700 !important;
            letter-spacing: 0.2px !important;
            line-height: 1.2 !important;
        }
        div[data-testid="stRadio"] > div[role="radiogroup"][aria-label="SortBranch"] label:hover,
        div.row-widget.stRadio > div[role="radiogroup"][aria-label="SortBranch"] label:hover {
            background-color: #CBD5E1 !important;
        }
        div[data-testid="stRadio"] > div[role="radiogroup"][aria-label="SortBranch"] label:has(input:checked),
        div[data-testid="stRadio"] > div[role="radiogroup"][aria-label="SortBranch"] label[data-checked="true"] {
            background-color: #00529C !important;
            border-bottom: none !important;
            box-shadow: 0 1px 2px rgba(0, 58, 112, 0.25) !important;
        }
        div[data-testid="stRadio"] > div[role="radiogroup"][aria-label="SortBranch"] label:has(input:checked) p,
        div[data-testid="stRadio"] > div[role="radiogroup"][aria-label="SortBranch"] label[data-checked="true"] p {
            color: #FFFFFF !important;
        }

        .stTextArea textarea {
            font-size: 11px !important;
            border-left: 3px solid #F37021 !important;
            border-radius: 4px !important;
            padding: 6px !important;
            background-color: #F8FAFC !important;
        }
        .stTextArea textarea:focus {
            background-color: #FFFFFF !important;
        }

        /* Form Catatan Evaluasi rapi, rapat & bersih untuk presentasi klien */
        div[data-testid="stForm"] {
            padding: 10px 14px 8px 14px !important;
            border-radius: 8px !important;
            background-color: #FFFFFF !important;
            border: 1px solid #E2E8F0 !important;
        }

        /* Paksa wrapper tombol mini menempel presisi di pojok kanan bawah form */
        div[data-testid="stForm"] div[data-testid="stElementContainer"]:has(div[data-testid="stFormSubmitButton"]),
        div[data-testid="stForm"] div.element-container:has(div[data-testid="stFormSubmitButton"]) {
            width: 100% !important;
            display: flex !important;
            justify-content: flex-end !important;
            margin-top: -8px !important;
            margin-bottom: 0px !important;
        }
        div[data-testid="stFormSubmitButton"] {
            width: 100% !important;
            display: flex !important;
            justify-content: flex-end !important;
        }
        div[data-testid="stFormSubmitButton"] button {
            background-color: transparent !important;
            border: 1px solid transparent !important;
            border-radius: 5px !important;
            width: 26px !important;
            min-width: 26px !important;
            height: 26px !important;
            min-height: 26px !important;
            padding: 0px !important;
            display: inline-flex !important;
            align-items: center !important;
            justify-content: center !important;
            box-shadow: none !important;
            opacity: 0.42 !important;
            filter: grayscale(100%) !important;
            transition: all 0.18s ease !important;
        }
        div[data-testid="stFormSubmitButton"] button p {
            font-size: 13px !important;
            line-height: 1 !important;
            margin: 0px !important;
        }
        div[data-testid="stFormSubmitButton"] button:hover {
            background-color: #EFF6FF !important;
            border: 1px solid #BFDBFE !important;
            opacity: 1 !important;
            filter: none !important;
            transform: scale(1.06);
        }

        .main-header {
            background: linear-gradient(90deg, #00529C 0%, #003A70 100%);
            padding: 8px 15px; border-radius: 6px;
            box-shadow: 0 2px 4px rgba(0, 0, 0, 0.1);
            display: flex; align-items: center; justify-content: space-between;
            margin-bottom: 10px; margin-top: -10px;
        }

        /* Ticker Natural 120s */
        .info-ticker-container {
            flex-grow: 1; overflow: hidden; white-space: nowrap; max-width: 62%; margin-left: 20px;
            -webkit-mask-image: linear-gradient(to right, transparent 0%, black 5%, black 95%, transparent 100%);
            mask-image: linear-gradient(to right, transparent 0%, black 5%, black 95%, transparent 100%);
        }
        .info-ticker-text {
            display: inline-block;
            color: #F8FAFC; font-weight: 500; font-size: 11.5px; opacity: 0.95; letter-spacing: 0.4px;
            animation: ticker-slide 120s linear infinite;
        }
        @keyframes ticker-slide {
            0% { transform: translateX(100vw); }
            50% { transform: translateX(-100vw); }
            100% { transform: translateX(-100vw); }
        }

        .home-card {
            background-color: #FFFFFF; border-radius: 8px; padding: 18px 15px;
            box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.1), 0 2px 4px -1px rgba(0, 0, 0, 0.06);
            border-top: 4px solid #00529C; transition: transform 0.2s, box-shadow 0.2s; text-align: center;
        }
        .home-card:hover { transform: translateY(-5px); box-shadow: 0 10px 15px -3px rgba(0, 0, 0, 0.1); border-top: 4px solid #F37021; }
        .card-title { font-size: 13px; font-weight: 700; color: #64748B; margin-bottom: 8px; text-transform: uppercase; letter-spacing: 0.5px; }
        .card-value { font-size: 32px; font-weight: 800; color: #003A70; margin-bottom: 5px; line-height: 1.2; }
        .card-delta-down { font-size: 11.5px; font-weight: 600; color: #10B981; }
        .card-delta-up { font-size: 11.5px; font-weight: 600; color: #EF4444; }
        .card-delta-neutral { font-size: 11.5px; font-weight: 600; color: #94A3B8; }

        .hero-section {
            background-color: #002244; border-radius: 10px; padding: 35px 45px; margin-top: 25px;
            color: white; background-image: linear-gradient(135deg, #00529C 0%, #001f3f 100%);
            box-shadow: 0 10px 20px -5px rgba(0, 0, 0, 0.25);
            display: flex; align-items: center; justify-content: space-between; flex-direction: row;
        }
        .hero-left {
            display: flex; flex-direction: column; align-items: flex-start; text-align: left;
            border-left: 5px solid #F37021; padding-left: 25px;
        }
        .hero-right { display: flex; align-items: center; justify-content: center; padding-right: 10px; }
        .hero-title {
            font-size: 34px; font-weight: 800; color: #FBBF24; letter-spacing: 1px;
            margin-bottom: 8px; text-transform: uppercase; text-shadow: 1px 1px 3px rgba(0,0,0,0.3); line-height: 1.1;
        }
        .hero-subtitle {
            font-size: 16px; font-weight: 700; margin-bottom: 20px; color: #FFFFFF;
            letter-spacing: 0.5px; text-transform: uppercase; opacity: 0.9;
        }
        .hero-text { font-size: 14px; font-weight: 500; color: #94A3B8; margin-bottom: 4px; }

        .bri-logo-watermark {
            width: 240px; opacity: 0.9;
            filter: brightness(0) invert(1) drop-shadow(0px 4px 6px rgba(0,0,0,0.3));
            transition: all 0.3s ease;
        }
        .hero-section:hover .bri-logo-watermark { transform: scale(1.03); opacity: 1; }

        @keyframes heartbeat {
            0% { opacity: 1; transform: scale(1); }
            50% { opacity: 0.4; transform: scale(0.85); }
            100% { opacity: 1; transform: scale(1); }
        }
        .status-dot {
            height: 10px; width: 10px; border-radius: 50%;
            display: inline-block; margin-right: 8px;
            animation: heartbeat 2s infinite ease-in-out;
            vertical-align: middle; margin-bottom: 2px;
        }
        .status-dot.ok { background-color: #22C55E; box-shadow: 0 0 8px #22C55E; }
        .status-dot.fallback { background-color: #EF4444; box-shadow: 0 0 8px #EF4444; }
        .status-dot.unknown { background-color: #F59E0B; box-shadow: 0 0 8px #F59E0B; }

        /* RESPONSIVE MOBILE OPTIMIZATION */
        @media screen and (max-width: 768px) {
            .main-header { flex-direction: column; align-items: flex-start; gap: 8px; height: auto; padding-bottom: 12px; }
            .info-ticker-container { max-width: 100%; margin-left: 0; width: 100%; }

            .hero-section { flex-direction: column; padding: 20px; text-align: center; margin-top: 15px; }
            .hero-left { border-left: none; border-bottom: 3px solid #F37021; padding-left: 0; padding-bottom: 15px; margin-bottom: 15px; align-items: center; width: 100%; }
            .hero-right { padding-right: 0; }
            .bri-logo-watermark { width: 150px; }

            div[data-testid="stRadio"] > div[role="radiogroup"],
            div.row-widget.stRadio > div[role="radiogroup"] {
                flex-wrap: nowrap !important;
                overflow-x: auto !important;
                -webkit-overflow-scrolling: touch;
                padding-bottom: 5px !important;
            }
            div[data-testid="stRadio"] > div[role="radiogroup"]::-webkit-scrollbar { height: 4px; display: block; }
            div[data-testid="stRadio"] > div[role="radiogroup"]::-webkit-scrollbar-thumb { background: #CBD5E1; border-radius: 4px; }

            .table-scroll { overflow-x: auto !important; }
            .dash-table { min-width: 700px; }
            .log-table { min-width: 800px; }

            .home-card { margin-bottom: 10px; }
            .header-title-text { font-size: 14px !important; padding-left: 8px !important; margin-left: 8px !important; }
        }
    </style>
""", unsafe_allow_html=True)

# ==========================================
# 3. HELPER FUNCTIONS (ROUNDING, PARSING, ESCAPE)
# ==========================================
def esc(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    return html.escape(str(val), quote=True)


def js_round(val):
    """Pembulatan half-up identik dengan Math.round() di JavaScript/Apps Script."""
    try:
        return int(Decimal(str(float(val))).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    except Exception:
        return 0


def fmt_vis(val, is_visible=True):
    if not is_visible:
        return ""
    if pd.isna(val):
        return ""
    try:
        num = float(val)
        if num == 0:
            return ""
        return str(int(num) if num == int(num) else num)
    except Exception:
        s = str(val).strip()
        return "" if s in ("", "-", "–", "—") else esc(s)


def format_ratio_badge(hit_val, tid_count, nat_avg_ratio):
    """Format sel rasio cabang dengan badge warna terhadap rata-rata nasional."""
    if tid_count <= 0:
        return "<span class='ratio-badge na' title='TID Count cabang tidak tersedia'>-</span>"
    ratio = float(hit_val) / float(tid_count)
    tip = f"{int(hit_val)} hit ÷ {int(tid_count)} TID (Avg Nasional: {nat_avg_ratio:.2f})"
    if nat_avg_ratio > 0 and ratio > nat_avg_ratio * 1.5:
        cls = "high"
    elif nat_avg_ratio > 0 and ratio > nat_avg_ratio:
        cls = "mid"
    else:
        cls = "low"
    return f"<span class='ratio-badge {cls}' title='{esc(tip)}'>{ratio:.2f}</span>"


def compute_non_overlapping_positions(y_prev_list, y_curr_list, max_y):
    """Hitung posisi label per titik grafik agar angka dua garis tidak pernah saling menindih."""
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


def extract_hour_from_timestamp(val):
    """Ambil jam (0-23) dari kolom WAKTU INSERT untuk deteksi hit Jam Malam (21:00-06:00 WIB)."""
    s = clean_display_str(val)
    if not s:
        return None
    m = re.search(r"(?:^|[\sT])(\d{1,2}):(\d{2})(?::\d{2})?(?:\s*(AM|PM))?", s, flags=re.IGNORECASE)
    if not m:
        return None
    hour = int(m.group(1))
    ampm = m.group(3).upper() if m.group(3) else ""
    if ampm == "PM" and hour < 12:
        hour += 12
    elif ampm == "AM" and hour == 12:
        hour = 0
    return hour if 0 <= hour <= 23 else None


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


def build_problem_breakdown_html(
    title_label,
    cat_upper,
    df_curr_m,
    df_prev_m,
    df_master_ref,
    active_weeks,
    selected_week,
    show_w1,
    show_w2,
    show_w3,
    show_w4,
    curr_short,
    prev_short,
    dict_slm_tgl,
    dict_slm_act,
    branch_tag="",
):
    """Accordion Breakdown Problem Type + kolom Unik TID + Nested Drill-Down sampai level TID (Zero Reload)."""
    include_sla = cat_upper == "OUT FLM"
    include_night = cat_upper == "OUT FLM"
    canonical_order = OUT_FLM_CANONICAL_ORDER if include_sla else DF_REPEAT_CANONICAL_ORDER
    branch_pill_html = f"<span class='filter-pill'>{esc(branch_tag)}</span>" if branch_tag else ""

    has_curr_detail = (not df_curr_m.empty) and (df_curr_m["DETAIL_PROBLEM"] != "").any()
    has_prev_detail = (not df_prev_m.empty) and (df_prev_m["DETAIL_PROBLEM"] != "").any()

    if not has_curr_detail:
        info_msg = (
            "Belum ada data problem pada periode/minggu/cabang terpilih."
            if df_curr_m.empty
            else "Rincian Detail Problem tersedia mulai periode Desember 2026."
        )
        return (
            f"<details class='breakdown-acc'>"
            f"<summary>"
            f"<span style='display:flex; align-items:center; gap:6px;'><span class='acc-title'>{esc(title_label)}</span>{branch_pill_html}</span>"
            f"<span class='acc-right'><span class='acc-badge'>Info</span><span class='acc-chevron'>&#9662;</span></span>"
            f"</summary>"
            f"<div style='padding: 10px; color: #64748B; font-style: italic; font-size: 10.5px; text-align: center;'>{esc(info_msg)}</div>"
            f"</details>"
        )

    df_c = df_curr_m.copy()
    df_c["PROB_KEY"] = df_c["DETAIL_PROBLEM"].apply(lambda x: x if x != "" else "LAINNYA")

    pivot_bd = df_c.pivot_table(
        index="PROB_KEY", columns="WEEK_CLN", values="VAL_METRIC", aggfunc="sum", fill_value=0
    )
    for w in ["W1", "W2", "W3", "W4"]:
        if w not in pivot_bd.columns:
            pivot_bd[w] = 0
    pivot_bd = pivot_bd[["W1", "W2", "W3", "W4"]].astype(int)
    pivot_bd["TOTAL"] = pivot_bd[active_weeks].sum(axis=1).astype(int)

    uniq_tid_map = df_c[df_c["TID"] != ""].groupby("PROB_KEY")["TID"].nunique().astype(int).to_dict()

    if has_prev_detail:
        df_p = df_prev_m.copy()
        df_p["PROB_KEY"] = df_p["DETAIL_PROBLEM"].apply(lambda x: x if x != "" else "LAINNYA")
        prev_map = df_p.groupby("PROB_KEY")["VAL_METRIC"].sum().astype(int).to_dict()
        all_keys = pivot_bd.index.union(pd.Index(list(prev_map.keys())))
        pivot_bd = pivot_bd.reindex(all_keys, fill_value=0)
        pivot_bd["PREV"] = [int(prev_map.get(k, 0)) for k in pivot_bd.index]
    else:
        pivot_bd["PREV"] = 0

    pivot_bd["UNIQ_TID"] = [int(uniq_tid_map.get(k, 0)) for k in pivot_bd.index]

    if has_prev_detail:
        pivot_bd = pivot_bd[(pivot_bd["TOTAL"] > 0) | (pivot_bd["PREV"] > 0)]
    else:
        pivot_bd = pivot_bd[pivot_bd["TOTAL"] > 0]

    present_keys = list(pivot_bd.index)
    ordered_keys = [k for k in canonical_order if k in present_keys]
    extra_keys = [k for k in present_keys if k not in canonical_order and k != "LAINNYA"]
    extra_keys.sort(key=lambda k: (-int(pivot_bd.loc[k, "TOTAL"]), k))
    ordered_keys.extend(extra_keys)
    if "LAINNYA" in present_keys:
        ordered_keys.append("LAINNYA")

    pivot_bd = pivot_bd.loc[ordered_keys]

    grand_prev = int(pivot_bd["PREV"].sum())
    grand_w1 = int(pivot_bd["W1"].sum())
    grand_w2 = int(pivot_bd["W2"].sum())
    grand_w3 = int(pivot_bd["W3"].sum())
    grand_w4 = int(pivot_bd["W4"].sum())
    grand_total = int(pivot_bd["TOTAL"].sum())
    grand_uniq_tid = int(df_c[df_c["TID"] != ""]["TID"].nunique())

    sla_th = "<th style='width: 9%;'>SLA</th>" if include_sla else ""
    prev_th = f"<th style='width: 10%;'>{esc(prev_short)}</th>" if has_prev_detail else ""
    prob_w = "19%" if (include_sla and has_prev_detail) else ("23%" if (include_sla or has_prev_detail) else "28%")

    header_html = (
        f"<tr>"
        f"<th style='text-align: left; width: {prob_w};'>Problem Type</th>"
        f"{sla_th}{prev_th}"
        f"<th>W1</th><th>W2</th><th>W3</th><th>W4</th>"
        f"<th>Σ {esc(curr_short)}</th>"
        f"<th title='Jumlah TID unik yang terkena tipe problem ini'>Unik TID</th>"
        f"<th title='Proporsi terhadap Σ {esc(curr_short)}'>% Share</th>"
        f"</tr>"
    )

    rows_html = ""
    for prob_key, row in pivot_bd.iterrows():
        label = PROBLEM_DISPLAY_MAP.get(prob_key, prob_key)
        share_pct = f"{(row['TOTAL'] / grand_total) * 100:.1f}%" if grand_total > 0 and row["TOTAL"] > 0 else ""

        if include_sla:
            if prob_key in OUT_FLM_30M_SET:
                sla_val, sla_cls = "30m", "fast"
            else:
                sla_val, sla_cls = "2j", "std"
            sla_td = f"<td><span class='sla-pill {sla_cls}'>{sla_val}</span></td>"
        else:
            sla_td = ""

        prev_td = f"<td>{fmt_vis(row['PREV'], True)}</td>" if has_prev_detail else ""

        rows_html += (
            f"<tr>"
            f"<td style='text-align: left; font-weight: 600;'>{esc(label)}</td>"
            f"{sla_td}{prev_td}"
            f"<td>{fmt_vis(row['W1'], show_w1)}</td>"
            f"<td>{fmt_vis(row['W2'], show_w2)}</td>"
            f"<td>{fmt_vis(row['W3'], show_w3)}</td>"
            f"<td>{fmt_vis(row['W4'], show_w4)}</td>"
            f"<td style='font-weight: 700;'>{fmt_vis(row['TOTAL'], True)}</td>"
            f"<td style='font-weight: 600; color: #475569;'>{fmt_vis(row['UNIQ_TID'], True)}</td>"
            f"<td style='color: #00529C; font-weight: 600;'>{share_pct}</td>"
            f"</tr>"
        )

    tot_sla_td = "<td></td>" if include_sla else ""
    tot_prev_td = f"<td style='font-weight: 700;'>{fmt_vis(grand_prev, True)}</td>" if has_prev_detail else ""
    tot_share = "100%" if grand_total > 0 else ""

    rows_html += (
        f"<tr style='background-color: #F4F7FB; border-top: 1.5px solid #CBD5E1;'>"
        f"<td style='text-align: left; font-weight: 700; color: #00529C;'>TOTAL</td>"
        f"{tot_sla_td}{tot_prev_td}"
        f"<td style='font-weight: 700;'>{fmt_vis(grand_w1, show_w1)}</td>"
        f"<td style='font-weight: 700;'>{fmt_vis(grand_w2, show_w2)}</td>"
        f"<td style='font-weight: 700;'>{fmt_vis(grand_w3, show_w3)}</td>"
        f"<td style='font-weight: 700;'>{fmt_vis(grand_w4, show_w4)}</td>"
        f"<td style='font-weight: 700; color: #003A70;'>{fmt_vis(grand_total, True)}</td>"
        f"<td style='font-weight: 700; color: #003A70;' title='Total TID unik keseluruhan (1 TID bisa muncul di lebih dari 1 tipe problem)'>{fmt_vis(grand_uniq_tid, True)}</td>"
        f"<td style='font-weight: 700; color: #00529C;'>{tot_share}</td>"
        f"</tr>"
    )

    # ---- NESTED DRILL-DOWN SAMPAI LEVEL TID PER TIPE PROBLEM ----
    if not df_master_ref.empty:
        df_meta_all = df_master_ref[df_master_ref["TID"] != ""].drop_duplicates("TID", keep="last").set_index("TID")
        loc_master_dict = df_meta_all["LOKASI"].to_dict() if "LOKASI" in df_meta_all.columns else {}
        br_master_dict = df_meta_all["CABANG"].to_dict() if "CABANG" in df_meta_all.columns else {}
    else:
        loc_master_dict = {}
        br_master_dict = {}

    sort_wk_col = "TOTAL" if selected_week == "TOTAL" else selected_week

    drill_blocks_html = ""
    for prob_key in ordered_keys:
        sub_total = int(pivot_bd.loc[prob_key, "TOTAL"])
        if sub_total <= 0:
            continue

        label = PROBLEM_DISPLAY_MAP.get(prob_key, prob_key)
        df_sub = df_c[(df_c["PROB_KEY"] == prob_key) & (df_c["TID"] != "")].copy()
        if df_sub.empty:
            continue

        piv_tid = df_sub.pivot_table(
            index="TID", columns="WEEK_CLN", values="VAL_METRIC", aggfunc="sum", fill_value=0
        )
        for w in ["W1", "W2", "W3", "W4"]:
            if w not in piv_tid.columns:
                piv_tid[w] = 0
        piv_tid = piv_tid[["W1", "W2", "W3", "W4"]].astype(int)
        piv_tid["TOTAL"] = piv_tid[active_weeks].sum(axis=1).astype(int)
        piv_tid = piv_tid[piv_tid["TOTAL"] > 0]
        if piv_tid.empty:
            continue

        sub_meta = df_sub.drop_duplicates("TID", keep="last").set_index("TID")
        loc_sub_dict = sub_meta["LOKASI"].to_dict() if "LOKASI" in sub_meta.columns else {}
        br_sub_dict = sub_meta["CABANG"].to_dict() if "CABANG" in sub_meta.columns else {}

        piv_tid["Location"] = [
            (loc_sub_dict.get(t) or loc_master_dict.get(t) or "-")
            for t in piv_tid.index
        ]
        piv_tid["Branch"] = [
            (br_sub_dict.get(t) or br_master_dict.get(t) or "-")
            for t in piv_tid.index
        ]

        if include_night and "IS_NIGHT" in df_sub.columns:
            night_map = df_sub.groupby("TID")["IS_NIGHT"].sum().astype(int).to_dict()
            piv_tid["NIGHT"] = [int(night_map.get(t, 0)) for t in piv_tid.index]
            total_night = int(df_sub["IS_NIGHT"].sum())
            night_pct = (total_night / sub_total) * 100 if sub_total > 0 else 0.0
        else:
            piv_tid["NIGHT"] = 0
            total_night = 0
            night_pct = 0.0

        sort_cols = ["TOTAL", sort_wk_col] if sort_wk_col != "TOTAL" else ["TOTAL"]
        piv_tid = piv_tid.sort_values(by=sort_cols, ascending=[False] * len(sort_cols))

        sub_uniq = len(piv_tid)
        avg_hit = (sub_total / sub_uniq) if sub_uniq > 0 else 0.0

        if include_sla:
            if prob_key in OUT_FLM_30M_SET:
                sla_pill_html = "<span class='sla-pill fast'>30m</span>"
            else:
                sla_pill_html = "<span class='sla-pill std'>2j</span>"
        else:
            sla_pill_html = ""

        avg_cls = " warn" if avg_hit >= 3.0 else ""
        chips_html = (
            f"<span class='drill-chip'>{sub_total} hit</span>"
            f"<span class='drill-chip'>{sub_uniq} TID</span>"
            f"<span class='drill-chip{avg_cls}' title='Rata-rata hit per TID unik (indikator long-aging / repeat)'>Avg {avg_hit:.1f}x</span>"
        )
        if include_night:
            chips_html += (
                f"<span class='drill-chip night' title='{total_night} dari {sub_total} hit terjadi pukul 21:00-06:00 WIB'>"
                f"Malam {night_pct:.0f}%</span>"
            )

        night_th = "<th style='width: 8%;' title='Hit pada jam 21:00-06:00 WIB'>Mlm</th>" if include_night else ""
        tid_rows_html = ""
        for idx_n, (tid_val, t_row) in enumerate(piv_tid.iterrows(), 1):
            slm_tgl = dict_slm_tgl.get(tid_val, "-")
            slm_act = dict_slm_act.get(tid_val, "Belum ada log visit terbaru")
            row_tip = f"TID {tid_val} | {t_row['Location']} | SLM Visit: {slm_tgl} — {slm_act}"
            night_td = (
                f"<td style='color: #1E3A8A; font-weight: 600;'>{fmt_vis(t_row['NIGHT'], True)}</td>"
                if include_night
                else ""
            )
            tid_rows_html += (
                f"<tr title='{esc(row_tip)}'>"
                f"<td>{idx_n}</td>"
                f"<td style='font-weight: 600; color: #00529C;'>{esc(tid_val)}</td>"
                f"<td style='text-align: left; max-width: 125px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;'>{esc(t_row['Location'])}</td>"
                f"<td style='text-align: left; white-space: nowrap;'>{esc(t_row['Branch'])}</td>"
                f"<td>{fmt_vis(t_row['W1'], show_w1)}</td>"
                f"<td>{fmt_vis(t_row['W2'], show_w2)}</td>"
                f"<td>{fmt_vis(t_row['W3'], show_w3)}</td>"
                f"<td>{fmt_vis(t_row['W4'], show_w4)}</td>"
                f"<td style='font-weight: 700; color: #003A70;'>{fmt_vis(t_row['TOTAL'], True)}</td>"
                f"{night_td}"
                f"</tr>"
            )

        drill_blocks_html += (
            f"<details class='prob-drill'>"
            f"<summary title='Klik untuk buka/tutup daftar TID tipe {esc(label)}'>"
            f"<span class='drill-left'>{sla_pill_html}<span>{esc(label)}</span></span>"
            f"<span class='drill-right'>{chips_html}<span class='drill-chevron'>&#9662;</span></span>"
            f"</summary>"
            f"<div class='drill-table-wrap'>"
            f"<table class='dash-table drill-table'>"
            f"<tr>"
            f"<th style='width: 5%;'>No</th>"
            f"<th style='width: 11%;'>TID</th>"
            f"<th style='text-align: left; width: 29%;'>Location</th>"
            f"<th style='text-align: left; width: 15%;'>Branch</th>"
            f"<th>W1</th><th>W2</th><th>W3</th><th>W4</th>"
            f"<th>Σ {esc(curr_short)}</th>"
            f"{night_th}"
            f"</tr>"
            f"{tid_rows_html}"
            f"</table></div>"
            f"</details>"
        )

    drill_section_html = ""
    if drill_blocks_html:
        hint_right = "Hover baris TID untuk lihat SLM Visit"
        drill_section_html = (
            f"<div class='drill-section-hdr'>"
            f"<span>Bedah Detail per TID (Klik Tipe Problem)</span>"
            f"<span style='font-weight: 500; text-transform: none; color: #64748B;'>{hint_right}</span>"
            f"</div>"
            f"{drill_blocks_html}"
        )

    badge_text = f"{len(ordered_keys)} Tipe • {grand_total} Hit • {grand_uniq_tid} TID"

    return (
        f"<details class='breakdown-acc'>"
        f"<summary title='Klik untuk buka/tutup rincian jenis problem & bedah TID'>"
        f"<span style='display:flex; align-items:center; gap:6px;'><span class='acc-title'>{esc(title_label)}</span>{branch_pill_html}</span>"
        f"<span class='acc-right'>"
        f"<span class='acc-badge'>{esc(badge_text)}</span>"
        f"<span class='acc-chevron'>&#9662;</span>"
        f"</span>"
        f"</summary>"
        f"<div class='table-scroll' style='max-height: unset; overflow-x: auto; border: none; border-radius: 0; box-shadow: none; margin-bottom: 0;'>"
        f"<table class='dash-table'>{header_html}{rows_html}</table>"
        f"</div>"
        f"{drill_section_html}"
        f"</details>"
    )


def render_fullscreen_button():
    """Tombol toggle Fullscreen elegan sejajar dengan dropdown Cabang, Bulan & Week."""
    components.html(
        """
        <!DOCTYPE html>
        <html>
        <head>
          <style>
            * { box-sizing: border-box; margin: 0; padding: 0; }
            html, body {
              background: transparent;
              overflow: hidden;
              font-family: 'Inter', 'Segoe UI', sans-serif;
            }
            .fs-btn {
              width: 100%;
              height: 38px;
              background-color: #FFFFFF;
              color: #00529C;
              border: 1px solid #CBD5E1;
              border-radius: 6px;
              font-size: 11.5px;
              font-weight: 700;
              cursor: pointer;
              display: flex;
              align-items: center;
              justify-content: center;
              gap: 5px;
              transition: all 0.15s ease;
              white-space: nowrap;
              padding: 0 8px;
            }
            .fs-btn:hover {
              background-color: #00529C;
              color: #FFFFFF;
              border-color: #00529C;
            }
            .fs-btn.active {
              background-color: #F37021;
              color: #FFFFFF;
              border-color: #F37021;
            }
          </style>
        </head>
        <body>
          <button class="fs-btn" id="fsBtn" onclick="toggleFS()" title="Mode Layar Penuh (Fullscreen)">
            <span id="fsIcon">&#x26F6;</span>
            <span id="fsLabel">Fullscreen</span>
          </button>
          <script>
            function getTargetDoc() {
              try {
                if (window.parent && window.parent.document && window.parent.document.documentElement) {
                  return window.parent.document;
                }
              } catch (e) {}
              return document;
            }

            function updateBtn() {
              var doc = getTargetDoc();
              var isFS = !!(doc.fullscreenElement || doc.webkitFullscreenElement);
              var btn = document.getElementById('fsBtn');
              var lbl = document.getElementById('fsLabel');
              var ico = document.getElementById('fsIcon');
              if (isFS) {
                btn.classList.add('active');
                lbl.textContent = 'Exit';
                ico.innerHTML = '&#x2715;';
              } else {
                btn.classList.remove('active');
                lbl.textContent = 'Fullscreen';
                ico.innerHTML = '&#x26F6;';
              }
            }

            function toggleFS() {
              var doc = getTargetDoc();
              var elem = doc.documentElement;
              try {
                if (!doc.fullscreenElement && !doc.webkitFullscreenElement) {
                  if (elem.requestFullscreen) {
                    var p = elem.requestFullscreen();
                    if (p && p.catch) {
                      p.catch(function() {
                        alert('Browser membatasi Fullscreen otomatis di dalam iframe. Tekan tombol F11 di keyboard untuk layar penuh.');
                      });
                    }
                  } else if (elem.webkitRequestFullscreen) {
                    elem.webkitRequestFullscreen();
                  } else {
                    alert('Tekan tombol F11 di keyboard untuk masuk mode layar penuh.');
                  }
                } else {
                  if (doc.exitFullscreen) {
                    doc.exitFullscreen();
                  } else if (doc.webkitExitFullscreen) {
                    doc.webkitExitFullscreen();
                  }
                }
              } catch (err) {
                alert('Browser membatasi Fullscreen otomatis. Tekan tombol F11 di keyboard untuk layar penuh.');
              }
            }

            try {
              var d = getTargetDoc();
              d.addEventListener('fullscreenchange', updateBtn);
              d.addEventListener('webkitfullscreenchange', updateBtn);
            } catch (e) {}
            updateBtn();
          </script>
        </body>
        </html>
        """,
        height=40,
    )


# ==========================================
# 4. DATA LOADERS (TRIPLE-SPREADSHEET V2)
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
        st.error(f"Gagal Load '{worksheet_name}': {e}")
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

    # Deteksi jam capture dari WAKTU INSERT (Jam Malam = 21:00 s/d 06:00 WIB)
    df["IS_NIGHT"] = [
        1 if (h is not None and (h >= 21 or h <= 6)) else 0
        for h in (extract_hour_from_timestamp(v) for v in df["WAKTU INSERT"])
    ]

    df["PERIODE_KEY"] = [
        extract_period_key(p, t, b)
        for p, t, b in zip(df["PERIODE"], df["TANGGAL"], df["BULAN"])
    ]

    weeks_clean = []
    for wk_raw, tgl_raw in zip(df["WEEK"], df["TANGGAL"]):
        wk = normalize_week(wk_raw)
        if wk not in ("W1", "W2", "W3", "W4"):
            dt = parse_flexible_date(tgl_raw, dayfirst_fallback=False)
            if dt:
                wk = "W1" if dt.day <= 7 else ("W2" if dt.day <= 14 else ("W3" if dt.day <= 21 else "W4"))
        weeks_clean.append(wk)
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
                "⚠️ Peringatan Krusial: Tarikan dari AIMS_Master_V2 kosong/gagal. Menggunakan 100% Salinan Backup Lokal V2."
            )
            try:
                df_bkp = pd.read_csv(BACKUP_FILE_V2, dtype=str)
                return normalize_master_v2(df_bkp), warnings_list
            except Exception as e:
                warnings_list.append(f"⚠️ Gagal membaca salinan backup V2: {e}")
                return df_fresh, warnings_list
        return df_fresh, ["⚠️ Peringatan: Data AIMS_Master_V2 kosong dan file backup lokal V2 belum tersedia."]

    df_final = df_fresh.copy()
    kategori_hilang = [cat for cat in CORE_CATEGORIES if df_fresh[df_fresh["KATEGORI"] == cat].empty]

    if kategori_hilang and os.path.exists(BACKUP_FILE_V2):
        try:
            df_bkp = normalize_master_v2(pd.read_csv(BACKUP_FILE_V2, dtype=str))
            for cat in kategori_hilang:
                df_cat_bkp = df_bkp[df_bkp["KATEGORI"] == cat]
                if not df_cat_bkp.empty:
                    df_final = pd.concat([df_final, df_cat_bkp], ignore_index=True)
                    warnings_list.append(
                        f"⚠️ Peringatan: Sumber Kategori '{cat}' terdeteksi KOSONG. Menampilkan data '{cat}' dari Salinan Backup Lokal V2."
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
    """
    Hitung otomatis 3 set populasi resmi + himpunan TID dari tab Status Garansi (1x tarikan, sinkron Rev 2.7):
      - 'cro'       : Status Garansi == 'NON GARANSI - CRO' -> Elastic, Complain & saring silang MRI (536 ATM)
      - 'df_repeat' : Status Garansi == 'NON GARANSI - CRO' AND Jenis == 'TID NON ECP' AND ech == 'ATM' -> DF Repeat (470 ATM)
      - 'out_flm'   : Jenis == 'TID NON ECP' AND ech == 'ATM' (Garansi & Non Garansi) -> OUT Flm (608 ATM)
    """
    empty_res = {
        "cro": (0, {}),
        "df_repeat": (0, {}),
        "out_flm": (0, {}),
        "cro_tids": set(),
        "df_repeat_tids": set(),
        "out_flm_tids": set(),
    }
    df_g = load_data_gspread(MASTER_V2_SS_ID, "Status Garansi")
    if df_g.empty or "PENGELOLA_CPC" not in df_g.columns:
        return empty_res

    df_g = df_g.copy()
    df_g["CABANG_CLEAN"] = df_g["PENGELOLA_CPC"].map(clean_branch_name)

    def summarize_subset(df_sub):
        if df_sub.empty:
            return 0, {}, set()
        if "TID" in df_sub.columns:
            df_sub = df_sub[df_sub["TID"] != ""].drop_duplicates(subset=["TID"], keep="first")
            tid_set = set(df_sub["TID"].tolist())
        else:
            tid_set = set()
        tot = int(len(df_sub))
        br_counts = df_sub[df_sub["CABANG_CLEAN"] != ""].groupby("CABANG_CLEAN").size().to_dict()
        return tot, {k: int(v) for k, v in br_counts.items()}, tid_set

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

    cro_tot, cro_br, cro_tids = summarize_subset(df_g[is_cro]) if has_status else (0, {}, set())
    if has_portal_cols:
        out_tot, out_br, out_tids = summarize_subset(df_g[is_non_ecp_atm])
        if has_status:
            df_tot, df_br, df_tids = summarize_subset(df_g[is_cro & is_non_ecp_atm])
        else:
            df_tot, df_br, df_tids = out_tot, out_br, out_tids
    else:
        out_tot, out_br, out_tids = cro_tot, cro_br, cro_tids
        df_tot, df_br, df_tids = cro_tot, cro_br, cro_tids

    return {
        "cro": (cro_tot, cro_br),
        "df_repeat": (df_tot, df_br),
        "out_flm": (out_tot, out_br),
        "cro_tids": cro_tids,
        "df_repeat_tids": df_tids,
        "out_flm_tids": out_tids,
    }


@st.cache_data(ttl=900, show_spinner=False)
def load_ref_mri_tids_raw():
    """Tarik himpunan TID mentah MRI2026 dari tab Ref_Status_Project (sebelum saring silang Non Garansi - CRO)."""
    df_ref = load_data_gspread(MASTER_V2_SS_ID, "Ref_Status_Project")
    if df_ref.empty or "TID" not in df_ref.columns:
        return set()

    df_ref = df_ref[df_ref["TID"] != ""].copy()
    if "STATUS PROJECT" in df_ref.columns:
        df_ref["SP_NORM"] = df_ref["STATUS PROJECT"].astype(str).str.strip().str.upper().str.replace(r"\s+", "", regex=True)
        df_ref = df_ref[df_ref["SP_NORM"] == MRI_STATUS_VALUE]

    return set(df_ref["TID"].unique().tolist())


@st.cache_data(ttl=900, show_spinner=False)
def load_slm_visit_log():
    """Tarik langsung SLM Visit Log (Kolom B:F) dari file ketiga (SLM_SS_ID) agar real-time sama dengan Web App."""
    try:
        sh = client.open_by_key(SLM_SS_ID)
        ws = sh.worksheet("SLM Visit Log")
        data = ws.get("B:F")
        if not data or len(data) < 2:
            return {}, {}

        visit_map = {}
        for row in data[1:]:
            row_pad = row + [""] * (5 - len(row))
            tid = normalize_tid(row_pad[0])
            if not tid:
                continue
            dt = parse_flexible_date(row_pad[3], dayfirst_fallback=True)
            if not dt:
                continue
            ts = dt.timestamp()
            if tid not in visit_map or ts >= visit_map[tid][0]:
                visit_map[tid] = (ts, dt.strftime("%d/%m/%Y"), clean_display_str(row_pad[4]))

        dict_tgl = {tid: v[1] for tid, v in visit_map.items()}
        dict_act = {tid: (v[2] if v[2] else "Belum ada detail action") for tid, v in visit_map.items()}
        return dict_tgl, dict_act
    except Exception as e:
        st.warning(f"⚠️ Gagal membaca SLM Visit Log eksternal (cek akses Viewer Service Account): {e}")
        return {}, {}


@st.cache_data(ttl=30, show_spinner=False)
def load_webapp_notes():
    """Baca WebApp_Notes dari SUPPORT_SS_ID (sinkron dua arah dengan GAS Web App)."""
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
        st.warning(f"⚠️ Gagal membaca WebApp_Notes: {e}")
    return notes_dict


def save_webapp_note(period_key, cat_key, analisa, solusi):
    """Upsert Analisa & Solusi ke WebApp_Notes (format & header 100% identik dengan WeeklyPresent.gs)."""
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
# 5. LOAD DATA UTAMA & HEADER TICKER LIVE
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
    fb_str = ", ".join(sync_info["fallback_cats"]) if sync_info["fallback_cats"] else "CEK LOG"
    sync_badge = f"SYNC DB: FALLBACK ({esc(fb_str)}) &nbsp;|&nbsp; PORTAL: {esc(sync_info['portal_last_sync'])} &nbsp;|&nbsp; H+1: {esc(sync_info['hplus1_last_sync'])}"
else:
    dot_cls = "unknown"
    sync_badge = f"SYNC DB: {esc(sync_info['overall_status'])}"

st.markdown(
    f"<div class='main-header'>"
    f"<div style='display: flex; align-items: center; white-space: nowrap;'>"
    f"<img src='https://upload.wikimedia.org/wikipedia/commons/9/97/Logo_BRI.png' style='height: 28px; filter: brightness(0) invert(1);' alt='Logo BRI'>"
    f"<span class='header-title-text' style='margin-left: 15px; padding-left: 15px; border-left: 2px solid #F37021; color: #FFFFFF; font-weight: 700; font-size: 18px; letter-spacing: 2px; text-shadow: 1px 1px 3px rgba(0,0,0,0.3);'>WEEKLY ATM PERFORMANCE REVIEW</span>"
    f"</div>"
    f"<div class='info-ticker-container'><div class='info-ticker-text'>"
    f"<span class='status-dot {dot_cls}'></span>{sync_badge} &nbsp; | &nbsp; "
    f"WIB DATE: {current_date_header} &nbsp; | &nbsp; "
    f"BANK BRI MONITORING ACTIVE &nbsp; | &nbsp; "
    f"<span style='color: #FBBF24; font-weight: 800; letter-spacing: 1px;'>PT KELOLA JASA ARTHA</span>"
    f"</div></div></div>",
    unsafe_allow_html=True,
)

for msg in master_warnings:
    st.warning(msg)

# ==========================================
# 6. NAVIGASI, FILTER CABANG (PILIHAN B), PERIODE & FULLSCREEN
# ==========================================
kategori_valid = ["Elastic", "Complain", "DF Repeat", "OUT Flm"]

available_periods = (
    sorted(df_master["PERIODE_KEY"].dropna().unique().tolist(), reverse=True)
    if not df_master.empty and "PERIODE_KEY" in df_master.columns
    else [now_wib.strftime("%Y-%m")]
)
period_label_map = {pk: parse_period_meta(pk)["label"] for pk in available_periods}

col_nav, col_branch_top, col_filter1, col_filter2, col_refresh, col_fs = st.columns(
    [5.35, 1.45, 1.25, 0.70, 0.42, 0.83]
)

with col_nav:
    menu_list = ["Home", "⭐ MRI PROJECT", "Elastic", "Complain", "DF Repeat", "OUT Flm", "Logistic"]
    menu_pilihan = st.radio("Nav", menu_list, horizontal=True, label_visibility="collapsed", index=0)

with col_filter1:
    selected_period = st.selectbox(
        "Periode",
        options=available_periods,
        format_func=lambda pk: period_label_map.get(pk, pk),
        index=0,
        label_visibility="collapsed",
    )

prev_period = get_prev_period_key(selected_period)
curr_meta = parse_period_meta(selected_period)
prev_meta = parse_period_meta(prev_period)

# Deteksi week aktif pada periode terpilih untuk default otomatis (identik Web App V10)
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
        "Minggu",
        week_options,
        index=default_week_idx,
        key=f"week_sel_{selected_period}",
        label_visibility="collapsed",
    )

with col_refresh:
    if st.button("🔄", help="Refresh seluruh data dari Spreadsheet (bypass cache)", use_container_width=True):
        st.cache_data.clear()
        st.rerun()

with col_fs:
    render_fullscreen_button()

if selected_week == "TOTAL":
    active_weeks = ["W1", "W2", "W3", "W4"]
else:
    week_order = ["W1", "W2", "W3", "W4"]
    active_weeks = week_order[: week_order.index(selected_week) + 1]

show_w1 = "W1" in active_weeks
show_w2 = "W2" in active_weeks
show_w3 = "W3" in active_weeks
show_w4 = "W4" in active_weeks

# Dropdown Filter Cabang 1 Halaman Penuh (Pilihan B) di samping dropdown Bulan — khusus 4 kategori utama
selected_branch = "Semua Cabang"
with col_branch_top:
    if menu_pilihan in kategori_valid:
        cat_u_top = menu_pilihan.upper()
        sort_col_top = "TOTAL" if selected_week == "TOTAL" else selected_week
        branch_hit_map_top = {}
        branch_opts_top = ["Semua Cabang"]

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
                    branch_opts_top = ["Semua Cabang"] + piv_b_top.index.tolist()

        branch_state_key = f"top_branch_filter_{cat_u_top}"
        if branch_state_key in st.session_state and st.session_state[branch_state_key] not in branch_opts_top:
            st.session_state[branch_state_key] = "Semua Cabang"

        selected_branch = st.selectbox(
            "Cabang",
            options=branch_opts_top,
            format_func=lambda b: (
                "Semua Cabang"
                if b == "Semua Cabang"
                else (f"{b} ({branch_hit_map_top[b]})" if b in branch_hit_map_top else b)
            ),
            key=branch_state_key,
            label_visibility="collapsed",
        )
    else:
        st.empty()

st.markdown("<hr style='margin-top: 6px; margin-bottom: 10px; border: 0; height: 0px;'>", unsafe_allow_html=True)

# ==========================================
# 7. HALAMAN HOME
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

    kpi_categories = ["Elastic", "Complain", "DF Repeat", "OUT Flm"]
    kpi_cols = st.columns(4)

    for i, cat in enumerate(kpi_categories):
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

    scope_label = f"{curr_meta['label']} (Full Month)" if selected_week == "TOTAL" else f"{curr_meta['label']} • Cut-off {selected_week}"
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
        f"<img src='https://upload.wikimedia.org/wikipedia/commons/9/97/Logo_BRI.png' class='bri-logo-watermark' alt='Logo BRI'>"
        f"</div></div>",
        unsafe_allow_html=True,
    )

# ==========================================
# 8. HALAMAN ⭐ MRI PROJECT (SARING SILANG KETAT KE NON GARANSI - CRO)
# ==========================================
elif menu_pilihan == "⭐ MRI PROJECT":
    pop_all_mri = load_status_garansi_populations()
    cro_tid_set = pop_all_mri["cro_tids"]
    mri_raw_set = load_ref_mri_tids_raw()

    if cro_tid_set:
        mri_tid_set = mri_raw_set.intersection(cro_tid_set)
        mri_excluded_count = len(mri_raw_set - cro_tid_set)
        mri_pop_tip = (
            f"Populasi MRI2026 tersaring Non Garansi - CRO: {len(mri_tid_set)} ATM "
            f"(Ref_Status_Project: {len(mri_raw_set)} TID"
            + (f", {mri_excluded_count} TID non-CRO disaring" if mri_excluded_count > 0 else ", 100% cocok")
            + ")"
        )
    else:
        mri_tid_set = mri_raw_set
        mri_pop_tip = f"Populasi MRI2026 (Ref_Status_Project: {len(mri_tid_set)} ATM)"

    total_atm_mri = len(mri_tid_set)
    dict_slm_tgl, dict_slm_act = load_slm_visit_log()

    if df_master.empty:
        st.warning("Bah! Data AIMS_Master_V2 kosong. Periksa koneksi ke AIMS_MASTER_V2_DB!")
    else:
        mask_mri = (df_master["STATUS_PROJECT_NORM"] == MRI_STATUS_VALUE) | (df_master["TID"].isin(mri_tid_set))
        if cro_tid_set:
            mask_mri = mask_mri & (df_master["TID"].isin(cro_tid_set))
        df_mri_base = df_master[mask_mri].copy()

        def calculate_mri_metrics(category_name):
            cat_upper = category_name.upper()
            df_filter = df_mri_base[df_mri_base["KATEGORI"] == cat_upper].copy()
            if df_filter.empty:
                return {
                    "summary": [total_atm_mri, 0, 0, 0, 0, 0, 0],
                    "tiers": {k: [0, 0, 0, 0, 0, 0] for k in ["1 kali", "2-3 kali", "> 3 kali"]},
                    "top_tid": pd.DataFrame(),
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
                    return {"1 kali": 0, "2-3 kali": 0, "> 3 kali": 0}
                counts = sub_df.groupby("TID")["VAL_METRIC"].sum()
                counts = counts[counts > 0]
                return {
                    "1 kali": int((counts <= 1).sum()),
                    "2-3 kali": int(((counts >= 2) & (counts <= 3)).sum()),
                    "> 3 kali": int((counts > 3).sum()),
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

                pivot_t["Location"] = [(loc_info_map.get(t) or "-") for t in pivot_t.index]
                pivot_t["Branch"] = [(br_info_map.get(t) or "-") for t in pivot_t.index]
                pivot_t["PREV"] = [int(prev_counts_map.get(t, 0)) for t in pivot_t.index]

                sort_col = "TOTAL" if selected_week == "TOTAL" else selected_week
                pivot_t = pivot_t[pivot_t[sort_col] > 0]
                pivot_t = pivot_t.sort_values(
                    by=[sort_col, "TOTAL", "PREV"], ascending=[False, False, False]
                ).head(5)
            else:
                pivot_t = pd.DataFrame()

            return {
                "summary": [total_atm_mri, v_prev, v_w1, v_w2, v_w3, v_w4, v_total],
                "tiers": {
                    "1 kali": [t_prev["1 kali"], t_w1["1 kali"], t_w2["1 kali"], t_w3["1 kali"], t_w4["1 kali"], t_total["1 kali"]],
                    "2-3 kali": [t_prev["2-3 kali"], t_w1["2-3 kali"], t_w2["2-3 kali"], t_w3["2-3 kali"], t_w4["2-3 kali"], t_total["2-3 kali"]],
                    "> 3 kali": [t_prev["> 3 kali"], t_w1["> 3 kali"], t_w2["> 3 kali"], t_w3["> 3 kali"], t_w4["> 3 kali"], t_total["> 3 kali"]],
                },
                "top_tid": pivot_t,
            }

        mri_complain = calculate_mri_metrics("Complain")
        mri_dfrepeat = calculate_mri_metrics("DF Repeat")

        col_mri_left, col_mri_spacer, col_mri_right = st.columns([10, 0.5, 10])
        prev_lbl, curr_lbl = f"{prev_meta['short']}(prev)", f"Σ {curr_meta['short']}"

        def render_mri_column(col_ctx, title_label, mri_data):
            with col_ctx:
                st.markdown(f"<div class='section-title'>JUMLAH {title_label.upper()} (MRI2026)</div>", unsafe_allow_html=True)
                s = mri_data["summary"]
                html_sum = (
                    f"<div class='table-scroll' style='max-height:unset;'><table class='dash-table'>"
                    f"<tr><th style='width: 18%;' title='{esc(mri_pop_tip)}'>TOTAL ATM</th><th style='width: 16%;'>{prev_lbl}</th>"
                    f"<th style='width: 12%;'>W1</th><th style='width: 12%;'>W2</th><th style='width: 12%;'>W3</th><th style='width: 12%;'>W4</th>"
                    f"<th style='width: 18%;'>{curr_lbl}</th></tr>"
                    f"<tr><td style='font-weight:700;' title='{esc(mri_pop_tip)}'>{s[0]}</td><td>{fmt_vis(s[1])}</td>"
                    f"<td>{fmt_vis(s[2], show_w1)}</td><td>{fmt_vis(s[3], show_w2)}</td><td>{fmt_vis(s[4], show_w3)}</td><td>{fmt_vis(s[5], show_w4)}</td>"
                    f"<td style='font-weight:700;'>{fmt_vis(s[6])}</td></tr></table></div>"
                )
                st.markdown(html_sum, unsafe_allow_html=True)

                st.markdown(f"<div class='section-title'>Tiering by TID ({title_label})</div>", unsafe_allow_html=True)
                t = mri_data["tiers"]
                html_tier_rows = "".join([
                    f"<tr><td style='font-weight:600;'>{label}</td><td>{fmt_vis(t[label][0])}</td>"
                    f"<td>{fmt_vis(t[label][1], show_w1)}</td><td>{fmt_vis(t[label][2], show_w2)}</td>"
                    f"<td>{fmt_vis(t[label][3], show_w3)}</td><td>{fmt_vis(t[label][4], show_w4)}</td>"
                    f"<td style='font-weight:700;'>{fmt_vis(t[label][5])}</td></tr>"
                    for label in ["1 kali", "2-3 kali", "> 3 kali"]
                ])
                st.markdown(
                    f"<div class='table-scroll' style='max-height:unset;'><table class='dash-table'>"
                    f"<tr><th style='width: 18%;'>Tiering</th><th style='width: 16%;'>{prev_lbl}</th>"
                    f"<th style='width: 12%;'>W1</th><th style='width: 12%;'>W2</th><th style='width: 12%;'>W3</th><th style='width: 12%;'>W4</th>"
                    f"<th style='width: 18%;'>{curr_lbl}</th></tr>{html_tier_rows}</table></div>",
                    unsafe_allow_html=True,
                )

                st.markdown(f"<div class='section-title'>Top {title_label} Problem Terminal IDs</div>", unsafe_allow_html=True)
                df_top = mri_data["top_tid"]
                if not df_top.empty:
                    html_top = "".join([
                        f"<tr><td>{i}</td><td style='font-weight:600;'>{esc(tid)}</td>"
                        f"<td style='text-align:left; max-width:150px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap;' title='{esc(row['Location'])}'>{esc(row['Location'])}</td>"
                        f"<td style='text-align:left;'>{esc(row['Branch'])}</td>"
                        f"<td>{fmt_vis(row['W1'], show_w1)}</td><td>{fmt_vis(row['W2'], show_w2)}</td>"
                        f"<td>{fmt_vis(row['W3'], show_w3)}</td><td>{fmt_vis(row['W4'], show_w4)}</td>"
                        f"<td style='font-weight:700;'>{fmt_vis(row['TOTAL'], True)}</td></tr>"
                        for i, (tid, row) in enumerate(df_top.iterrows(), 1)
                    ])
                else:
                    html_top = f"<tr><td colspan='9' style='padding: 15px; font-weight: bold; color: #10B981; text-align: center;'>✅ Data Kosong - Nihil Problem {title_label} di {selected_week}</td></tr>"

                st.markdown(
                    f"<div class='table-scroll' style='max-height:unset;'><table class='dash-table'>"
                    f"<tr><th style='width:5%;'>NO</th><th style='width:11%;'>TID</th><th style='text-align:left; width:30%;'>Location</th>"
                    f"<th style='text-align:left; width:16%;'>Branch</th><th>W1</th><th>W2</th><th>W3</th><th>W4</th><th>{curr_lbl}</th></tr>"
                    f"{html_top}</table></div>",
                    unsafe_allow_html=True,
                )

                st.markdown(f"<div class='section-title'>Follow-up Teknisi ({title_label})</div>", unsafe_allow_html=True)
                if not df_top.empty:
                    html_fup = "".join([
                        f"<tr><td>{i}</td><td style='font-weight:600;'>{esc(tid)}</td>"
                        f"<td style='text-align:left; max-width:140px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap;' title='{esc(df_top.loc[tid, 'Location'])}'>{esc(df_top.loc[tid, 'Location'])}</td>"
                        f"<td style='text-align:left;'>{esc(dict_slm_tgl.get(tid, '-'))}</td>"
                        f"<td style='text-align:left; max-width:160px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap;' title='{esc(dict_slm_act.get(tid, 'Belum ada log visit terbaru'))}'>{esc(dict_slm_act.get(tid, 'Belum ada log visit terbaru'))}</td></tr>"
                        for i, tid in enumerate(df_top.index, 1)
                    ])
                else:
                    html_fup = f"<tr><td colspan='5' style='padding: 15px; font-weight: bold; color: #10B981; text-align: center;'>✅ Data Kosong - Tidak ada Follow-up {title_label} di {selected_week}</td></tr>"

                st.markdown(
                    f"<div class='table-scroll' style='max-height:unset;'><table class='dash-table'>"
                    f"<tr><th style='width:5%;'>NO</th><th style='width:11%;'>TID</th><th style='text-align:left; width:28%;'>Location</th>"
                    f"<th style='text-align:left; width:16%;'>TGL VISIT</th><th style='text-align:left;'>Action</th></tr>"
                    f"{html_fup}</table></div>",
                    unsafe_allow_html=True,
                )

        render_mri_column(col_mri_left, "Complain", mri_complain)
        render_mri_column(col_mri_right, "DF Repeat", mri_dfrepeat)

# ==========================================
# 9. HALAMAN HIGHLIGHT 4 KATEGORI UTAMA (MODE NASIONAL / BEDAH CABANG PENUH)
# ==========================================
elif menu_pilihan in kategori_valid:
    dict_slm_tgl, dict_slm_act = load_slm_visit_log()
    pop_all = load_status_garansi_populations()
    notes_map = load_webapp_notes()

    current_cat = menu_pilihan.upper()
    notes_cat_key = NOTES_CAT_KEY_MAP[current_cat]
    sort_col = "TOTAL" if selected_week == "TOTAL" else selected_week
    is_branch_mode = selected_branch != "Semua Cabang"

    # Pilih populasi kelolaan 100% apple-to-apple per kategori (sinkron Rev 2.7)
    if current_cat == "OUT FLM":
        total_atm_nat, dict_kelolaan = pop_all["out_flm"]
        pop_scope_base = "TID NON ECP + ATM (Garansi & Non Garansi)"
    elif current_cat == "DF REPEAT":
        total_atm_nat, dict_kelolaan = pop_all["df_repeat"]
        pop_scope_base = "Non Garansi - CRO + TID NON ECP + ATM"
    else:
        total_atm_nat, dict_kelolaan = pop_all["cro"]
        pop_scope_base = "Non Garansi - CRO"

    if is_branch_mode:
        overview_total_atm = int(dict_kelolaan.get(selected_branch, 0))
        pop_scope_overview_tip = f"Populasi Kelolaan {selected_branch}: {pop_scope_base}"
    else:
        overview_total_atm = total_atm_nat
        pop_scope_overview_tip = f"Populasi Kelolaan Nasional: {pop_scope_base}"
    pop_scope_branch_tip = f"Populasi Kelolaan per Cabang: {pop_scope_base}"

    val_prev = val_w1 = val_w2 = val_w3 = val_w4 = val_total = 0
    tier_prev = tier_w1 = tier_w2 = tier_w3 = tier_w4 = tier_total = {"1 kali": 0, "2-3 kali": 0, "> 3 kali": 0}
    df_top_tid = pd.DataFrame()
    df_top_branch = pd.DataFrame()
    df_prev_scope = pd.DataFrame()
    df_curr_scope = pd.DataFrame()
    nat_avg_ratio = 0.0

    if current_cat == "ELASTIC":
        df_followup_view = load_data_gspread(SUPPORT_SS_ID, "Summary_Monitoring_Cash", "U3:Y7")
    elif current_cat == "COMPLAIN":
        df_followup_view = load_data_gspread(SUPPORT_SS_ID, "Summary_Monitoring_Cash", "U17:Y20")
    else:
        df_followup_view = pd.DataFrame()

    if not df_master.empty:
        # 1) Data Nasional Kategori -> untuk Top Problem Branches (selalu nasional sebagai benchmark)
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

        # 2) Data Scope Aktif (Nasional atau Cabang Terpilih) -> Overview, Risk Tiers, Breakdown, Top TID, SLM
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
                return {"1 kali": 0, "2-3 kali": 0, "> 3 kali": 0}
            c = df_p.groupby("TID")["VAL_METRIC"].sum()
            c = c[c > 0]
            return {
                "1 kali": int((c <= 1).sum()),
                "2-3 kali": int(((c >= 2) & (c <= 3)).sum()),
                "> 3 kali": int((c > 3).sum()),
            }

        tier_prev = calculate_tiers(df_prev_scope)
        tier_total = calculate_tiers(df_curr_scope)
        tier_w1 = calculate_tiers(df_curr_all_scope[df_curr_all_scope["WEEK_CLN"] == "W1"])
        tier_w2 = calculate_tiers(df_curr_all_scope[df_curr_all_scope["WEEK_CLN"] == "W2"])
        tier_w3 = calculate_tiers(df_curr_all_scope[df_curr_all_scope["WEEK_CLN"] == "W3"])
        tier_w4 = calculate_tiers(df_curr_all_scope[df_curr_all_scope["WEEK_CLN"] == "W4"])

        if not df_curr_scope.empty:
            pivot_tid = df_curr_scope.pivot_table(
                index="TID", columns="WEEK_CLN", values="VAL_METRIC", aggfunc="sum", fill_value=0
            )
            for w in ["W1", "W2", "W3", "W4"]:
                if w not in pivot_tid.columns:
                    pivot_tid[w] = 0
            pivot_tid = pivot_tid[["W1", "W2", "W3", "W4"]]
            pivot_tid["TOTAL"] = pivot_tid[active_weeks].sum(axis=1)

            df_latest_meta = df_master[df_master["TID"] != ""].drop_duplicates("TID", keep="last").set_index("TID")
            loc_latest_map = df_latest_meta["LOKASI"].to_dict() if "LOKASI" in df_latest_meta.columns else {}
            br_latest_map = df_latest_meta["CABANG"].to_dict() if "CABANG" in df_latest_meta.columns else {}

            df_curr_meta = df_curr_scope[df_curr_scope["TID"] != ""].drop_duplicates("TID", keep="last").set_index("TID")
            loc_curr_map = df_curr_meta["LOKASI"].to_dict() if "LOKASI" in df_curr_meta.columns else {}
            br_curr_map = df_curr_meta["CABANG"].to_dict() if "CABANG" in df_curr_meta.columns else {}

            df_top_tid = pivot_tid.copy()
            df_top_tid["PREV"] = [int(prev_counts_tid_map.get(t, 0)) for t in df_top_tid.index]
            df_top_tid["Location"] = [(loc_curr_map.get(t) or loc_latest_map.get(t) or "-") for t in df_top_tid.index]
            df_top_tid["Branch"] = [(br_curr_map.get(t) or br_latest_map.get(t) or "-") for t in df_top_tid.index]
            df_top_tid = df_top_tid[df_top_tid[sort_col] > 0]
            df_top_tid = df_top_tid.sort_values(
                by=[sort_col, "TOTAL", "PREV"], ascending=[False, False, False]
            )

    # Rumus Avg/Week & TARGET 20% 100% identik dengan Web App V10 (WeeklyPresent.gs & Index.html)
    val_avg_prev = js_round(val_prev / 4)
    tgt_weekly_val = js_round((val_prev / 4) * 0.8)
    tgt_monthly_val = tgt_weekly_val * 4

    branch_badge_simple = f"<span class='filter-pill'>{esc(selected_branch)}</span>" if is_branch_mode else ""

    col_left, col_spacer, col_right = st.columns([10, 0.2, 10])

    with col_left:
        ov_title_text = f"{menu_pilihan} Overview" if is_branch_mode else f"All {menu_pilihan} Overview"
        st.markdown(
            f"<div class='section-title-row'>"
            f"<span class='section-title' style='margin-bottom:0;'>{esc(ov_title_text)}</span>"
            f"{branch_badge_simple}"
            f"</div>",
            unsafe_allow_html=True,
        )
        val_w1_s = fmt_vis(val_w1, show_w1)
        val_w2_s = fmt_vis(val_w2, show_w2)
        val_w3_s = fmt_vis(val_w3, show_w3)
        val_w4_s = fmt_vis(val_w4, show_w4)

        tgt_w1 = fmt_vis(tgt_weekly_val, show_w1)
        tgt_w2 = fmt_vis(tgt_weekly_val, show_w2)
        tgt_w3 = fmt_vis(tgt_weekly_val, show_w3)
        tgt_w4 = fmt_vis(tgt_weekly_val, show_w4)

        html_t1 = (
            f"<div class='table-scroll' style='max-height: unset; overflow: visible; box-shadow: none; border: none; margin-bottom: 12px;'>"
            f"<table class='dash-table' style='border: 1px solid #E2E8F0; box-shadow: 0 1px 3px rgba(0, 0, 0, 0.05);'>"
            f"<tr><th style='width: 14%;' title='{esc(pop_scope_overview_tip)}'>Total ATM</th><th style='width: 12%;'>{prev_meta['short']} (prev)</th>"
            f"<th style='width: 10%;'>W1</th><th style='width: 10%;'>W2</th><th style='width: 10%;'>W3</th><th style='width: 10%;'>W4</th>"
            f"<th style='width: 17%;'>Σ {curr_meta['short']}</th><th style='width: 17%;' title='Rata-rata mingguan bulan sebelumnya (Prev ÷ 4)'>Avg/Week</th></tr>"
            f"<tr><td style='font-weight:700;' title='{esc(pop_scope_overview_tip)}'>{overview_total_atm:,}</td><td>{fmt_vis(val_prev, True)}</td>"
            f"<td>{val_w1_s}</td><td>{val_w2_s}</td><td>{val_w3_s}</td><td>{val_w4_s}</td>"
            f"<td style='font-weight:700;'>{fmt_vis(val_total, True)}</td><td style='font-weight:700;'>{fmt_vis(val_avg_prev, True)}</td></tr>"
            f"<tr style='background-color:#F4F7FB;'><td colspan='2' style='font-weight:700; color:#00529C;'>TARGET PENURUNAN 20%</td>"
            f"<td>{tgt_w1}</td><td>{tgt_w2}</td><td>{tgt_w3}</td><td>{tgt_w4}</td>"
            f"<td style='font-weight:700;'>{fmt_vis(tgt_monthly_val, True)}</td><td style='font-weight:700;'>{fmt_vis(tgt_weekly_val, True)}</td></tr>"
            f"</table></div>"
        )
        st.markdown(html_t1, unsafe_allow_html=True)

        st.markdown(
            f"<div class='section-title-row'>"
            f"<span class='section-title' style='margin-bottom:0;'>{esc(menu_pilihan)} TID Risk Tiers</span>"
            f"{branch_badge_simple}"
            f"</div>",
            unsafe_allow_html=True,
        )
        html_t2 = (
            f"<div class='table-scroll' style='max-height: unset; overflow: visible; box-shadow: none; border: none; margin-bottom: 12px;'>"
            f"<table class='dash-table' style='border: 1px solid #E2E8F0; box-shadow: 0 1px 3px rgba(0, 0, 0, 0.05);'>"
            f"<tr><th style='width: 20%;'>Tiering</th><th style='width: 12%;'>{prev_meta['short']} (prev)</th>"
            f"<th style='width: 13%;'>W1</th><th style='width: 13%;'>W2</th><th style='width: 13%;'>W3</th><th style='width: 13%;'>W4</th>"
            f"<th style='width: 16%;'>Σ {curr_meta['short']}</th></tr>"
            f"<tr><td style='font-weight: 600;'>1 kali</td><td>{fmt_vis(tier_prev['1 kali'], True)}</td>"
            f"<td>{fmt_vis(tier_w1['1 kali'], show_w1)}</td><td>{fmt_vis(tier_w2['1 kali'], show_w2)}</td>"
            f"<td>{fmt_vis(tier_w3['1 kali'], show_w3)}</td><td>{fmt_vis(tier_w4['1 kali'], show_w4)}</td>"
            f"<td style='font-weight:700;'>{fmt_vis(tier_total['1 kali'], True)}</td></tr>"
            f"<tr><td style='font-weight: 600;'>2-3 kali</td><td>{fmt_vis(tier_prev['2-3 kali'], True)}</td>"
            f"<td>{fmt_vis(tier_w1['2-3 kali'], show_w1)}</td><td>{fmt_vis(tier_w2['2-3 kali'], show_w2)}</td>"
            f"<td>{fmt_vis(tier_w3['2-3 kali'], show_w3)}</td><td>{fmt_vis(tier_w4['2-3 kali'], show_w4)}</td>"
            f"<td style='font-weight:700;'>{fmt_vis(tier_total['2-3 kali'], True)}</td></tr>"
            f"<tr><td style='font-weight: 600; color:#C62828;'>&gt; 3 kali</td><td>{fmt_vis(tier_prev['> 3 kali'], True)}</td>"
            f"<td>{fmt_vis(tier_w1['> 3 kali'], show_w1)}</td><td>{fmt_vis(tier_w2['> 3 kali'], show_w2)}</td>"
            f"<td>{fmt_vis(tier_w3['> 3 kali'], show_w3)}</td><td>{fmt_vis(tier_w4['> 3 kali'], show_w4)}</td>"
            f"<td style='font-weight:700; color:#C62828;'>{fmt_vis(tier_total['> 3 kali'], True)}</td></tr>"
            f"</table></div>"
        )
        st.markdown(html_t2, unsafe_allow_html=True)

        # BLOK KE-3 KOLOM KIRI: Daily Follow-up (Elastic/Complain) ATAU Accordion Breakdown + Bedah TID (OUT Flm/DF Repeat)
        if current_cat in ["ELASTIC", "COMPLAIN"]:
            nat_fup_pill = (
                "<span class='nat-pill' title='Ringkasan dari Summary_Monitoring_Cash bersifat agregat nasional'>Nasional</span>"
                if is_branch_mode
                else ""
            )
            st.markdown(
                f"<div class='section-title-row'>"
                f"<span class='section-title' style='margin-bottom:0;'>{esc(menu_pilihan)} Daily Follow-up</span>"
                f"{nat_fup_pill}"
                f"</div>",
                unsafe_allow_html=True,
            )
            html_t3_rows, table_structure = "", ""
            if current_cat == "ELASTIC":
                if not df_followup_view.empty:
                    html_t3_rows = "".join([
                        f"<tr><td style='text-align:left;'>{esc(row.iloc[0])}</td>"
                        f"<td style='text-align:center;'>{fmt_vis(row.iloc[1], True)}</td>"
                        f"<td style='text-align:center;'>{fmt_vis(row.iloc[2], True)}</td>"
                        f"<td style='font-weight:600; text-align:center;'>{fmt_vis(row.iloc[3], True)}</td>"
                        f"<td style='color:#00529C; font-weight:600; text-align:center;'>{fmt_vis(row.iloc[4], True) if len(row) > 4 else ''}</td></tr>"
                        for _, row in df_followup_view.iterrows()
                    ])
                else:
                    html_t3_rows = "<tr><td colspan='5'>Data Kosong</td></tr>"
                table_structure = f"<tr><th style='text-align: left; width: 50%;'>STATUS</th><th>Pending</th><th>Done</th><th>Total</th><th>% TL</th></tr>{html_t3_rows}"
            elif current_cat == "COMPLAIN":
                if not df_followup_view.empty:
                    total_rows = len(df_followup_view)
                    for i, (_, row) in enumerate(df_followup_view.iterrows()):
                        if i == 0:
                            html_t3_rows += (
                                f"<tr><td style='text-align:left;'>{esc(row.iloc[0])}</td>"
                                f"<td style='text-align:center; vertical-align:middle;'>{fmt_vis(row.iloc[1], True)}</td>"
                                f"<td style='text-align:center; vertical-align:middle;'>{fmt_vis(row.iloc[2], True)}</td>"
                                f"<td rowspan='{total_rows}' style='color:#00529C; font-weight:600; text-align:center; vertical-align:middle; border-left: 1px solid #E2E8F0;'>{fmt_vis(row.iloc[3], True) if len(row) > 3 else ''}</td>"
                                f"<td rowspan='{total_rows}' style='color:#00529C; font-weight:600; text-align:center; vertical-align:middle; border-left: 1px solid #E2E8F0;'>{fmt_vis(row.iloc[4], True) if len(row) > 4 else ''}</td></tr>"
                            )
                        else:
                            html_t3_rows += (
                                f"<tr><td style='text-align:left;'>{esc(row.iloc[0])}</td>"
                                f"<td style='text-align:center; vertical-align:middle;'>{fmt_vis(row.iloc[1], True)}</td>"
                                f"<td style='text-align:center; vertical-align:middle;'>{fmt_vis(row.iloc[2], True)}</td></tr>"
                            )
                    html_t3_rows += "<tr><td colspan='5' style='text-align:left; font-size: 9.5px; font-weight: 500; color:#64748B; background-color: #F8FAFC;'>Source : Summary_Monitoring_Cash</td></tr>"
                else:
                    html_t3_rows = "<tr><td colspan='5'>Data Kosong</td></tr>"
                table_structure = (
                    f"<tr><th style='text-align: left; width: 36%;'>STATUS</th>"
                    f"<th style='text-align: center;'>{prev_meta['short']}</th><th style='text-align: center;'>{curr_meta['short']}</th>"
                    f"<th style='text-align: center;'>% {prev_meta['short']}</th><th style='text-align: center;'>% {curr_meta['short']}</th></tr>{html_t3_rows}"
                )
            st.markdown(
                f"<div class='table-scroll' style='max-height: unset; overflow: visible; box-shadow: none; border: none; margin-bottom: 12px;'>"
                f"<table class='dash-table' style='border: 1px solid #E2E8F0; box-shadow: 0 1px 3px rgba(0, 0, 0, 0.05);'>{table_structure}</table></div>",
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

        # FORM CATATAN EVALUASI (BERSIH TANPA PLACEHOLDER & TEKS STATUS, IKON MINI RATA KANAN)
        existing_note = notes_map.get(
            (selected_period, notes_cat_key.lower()),
            {"analisa": "", "solusi": "", "updated_at": ""},
        )
        save_tooltip = (
            f"Simpan ke WebApp_Notes (Terakhir: {existing_note['updated_at']})"
            if existing_note["updated_at"]
            else "Simpan ke WebApp_Notes"
        )

        st.markdown(
            f"<div class='section-title'>Catatan Evaluasi — {menu_pilihan} ({curr_meta['label']})</div>",
            unsafe_allow_html=True,
        )
        with st.form(key=f"form_notes_{selected_period}_{notes_cat_key}", clear_on_submit=False):
            st.markdown("<div class='note-label'>Analisa kenaikan TID &gt; 3 kali Secara Umum :</div>", unsafe_allow_html=True)
            input_analisa = st.text_area(
                "Analisa",
                value=existing_note["analisa"],
                key=f"ta_analisa_{selected_period}_{notes_cat_key}",
                placeholder="",
                label_visibility="collapsed",
                height=68,
            )
            st.markdown("<div class='note-label'>Solusi Perbaikan :</div>", unsafe_allow_html=True)
            input_solusi = st.text_area(
                "Solusi",
                value=existing_note["solusi"],
                key=f"ta_solusi_{selected_period}_{notes_cat_key}",
                placeholder="",
                label_visibility="collapsed",
                height=68,
            )
            submitted = st.form_submit_button("💾", help=save_tooltip)

            if submitted:
                has_existing = bool(existing_note["analisa"].strip() or existing_note["solusi"].strip())
                if input_analisa.strip() == "" and input_solusi.strip() == "" and not has_existing:
                    st.toast("Catatan masih kosong.", icon="⚠️")
                else:
                    try:
                        saved_ts = save_webapp_note(selected_period, notes_cat_key, input_analisa, input_solusi)
                        st.toast(f"Catatan tersimpan ({saved_ts})", icon="✅")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Gagal simpan ke WebApp_Notes: {e}")

    with col_spacer:
        st.empty()

    with col_right:
        # JUDUL SEJAJAR 100% DENGAN KOLOM KIRI (TANPA DROPDOWN DI DALAM KOLOM KANAN)
        if is_branch_mode and not df_top_tid.empty:
            filt_hits = int(df_top_tid[sort_col].sum())
            filt_tids = len(df_top_tid)
            wk_tag = selected_week if selected_week != "TOTAL" else f"Σ {curr_meta['short']}"
            tid_badge_html = f"<span class='filter-pill'>{esc(selected_branch)} • {esc(wk_tag)}: {filt_hits} hit • {filt_tids} TID</span>"
            slm_badge_html = f"<span class='filter-pill'>{esc(selected_branch)} • {filt_tids} TID</span>"
        elif is_branch_mode:
            tid_badge_html = f"<span class='filter-pill'>{esc(selected_branch)}</span>"
            slm_badge_html = f"<span class='filter-pill'>{esc(selected_branch)}</span>"
        else:
            tid_badge_html = ""
            slm_badge_html = ""

        st.markdown(
            f"<div class='section-title-row'>"
            f"<span class='section-title' style='margin-bottom:0;'>Top {esc(menu_pilihan)} Problem Terminal IDs</span>"
            f"{tid_badge_html}"
            f"</div>",
            unsafe_allow_html=True,
        )

        if not df_top_tid.empty:
            html_t4_rows = "".join([
                f"<tr><td>{i}</td><td style='font-weight:600;'>{esc(tid)}</td>"
                f"<td style='text-align:left; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; max-width:130px;' title='{esc(row['Location'])}'>{esc(row['Location'])}</td>"
                f"<td style='text-align:left;'>{esc(row['Branch'])}</td>"
                f"<td>{fmt_vis(row['PREV'], True)}</td>"
                f"<td>{fmt_vis(row['W1'], show_w1)}</td><td>{fmt_vis(row['W2'], show_w2)}</td>"
                f"<td>{fmt_vis(row['W3'], show_w3)}</td><td>{fmt_vis(row['W4'], show_w4)}</td>"
                f"<td style='font-weight:600;'>{fmt_vis(row['TOTAL'], True)}</td></tr>"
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
            f"<div class='section-title-row'>"
            f"<span class='section-title' style='margin-bottom:0;'>{esc(menu_pilihan)} Issue Resolution Follow-up</span>"
            f"{slm_badge_html}"
            f"</div>",
            unsafe_allow_html=True,
        )
        if not df_top_tid.empty:
            html_t5_rows = "".join([
                f"<tr><td>{i}</td><td style='font-weight:600;'>{esc(tid)}</td>"
                f"<td style='text-align:left; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; max-width:130px;' title='{esc(df_top_tid.loc[tid, 'Location'])}'>{esc(df_top_tid.loc[tid, 'Location'])}</td>"
                f"<td style='text-align:left;'>{esc(dict_slm_tgl.get(tid, '-'))}</td>"
                f"<td style='text-align:left; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; max-width:150px;' title='{esc(dict_slm_act.get(tid, 'Belum ada log visit teknisi terbaru'))}'>{esc(dict_slm_act.get(tid, 'Belum ada log visit teknisi terbaru'))}</td></tr>"
                for i, tid in enumerate(df_top_tid.index, 1)
            ])
        else:
            html_t5_rows = "<tr><td colspan='5'>No Data</td></tr>"

        st.markdown(
            f"<div class='table-scroll'><table class='dash-table'>"
            f"<tr><th style='width:5%;'>NO</th><th style='width:10%;'>TID</th><th style='text-align:left; width:28%;'>Location</th>"
            f"<th style='text-align:left; width:15%;'>Visit Date</th><th style='text-align:left;'>Action</th></tr>"
            f"{html_t5_rows}</table></div>",
            unsafe_allow_html=True,
        )

        # TOP PROBLEM BRANCHES (TETAP NASIONAL SEBAGAI BENCHMARK + HIGHLIGHT CABANG AKTIF)
        col_b_title, col_b_switch = st.columns([6.8, 3.2])
        with col_b_title:
            nat_br_pill = "<span class='nat-pill'>Benchmark Nasional</span>" if is_branch_mode else ""
            st.markdown(
                f"<div class='section-title-row'>"
                f"<span class='section-title' style='margin-bottom:0;'>Top {esc(menu_pilihan)} Problem Branches</span>"
                f"{nat_br_pill}"
                f"</div>",
                unsafe_allow_html=True,
            )
        with col_b_switch:
            branch_sort_mode = st.radio(
                "SortBranch",
                ["Volume", "Rasio"],
                horizontal=True,
                index=0,
                key=f"branch_sort_{current_cat}",
                label_visibility="collapsed",
            )

        if not df_top_branch.empty:
            if branch_sort_mode == "Rasio":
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

            if branch_sort_mode == "Rasio":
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
                lbl_p_name = f"{l_p} (Hit/TID)"
                lbl_c_name = f"{col_curr} (Hit/TID)"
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
                    x=df_chart.index.tolist(),
                    y=y_p,
                    mode="lines+markers+text",
                    name=lbl_p_name,
                    text=text_p,
                    textposition=pos_p,
                    textfont=dict(size=9.5, color="#475569"),
                    cliponaxis=False,
                    line=dict(color="#64748B", width=2, shape="spline"),
                    marker=dict(size=6, color="#64748B"),
                )
            )
            fig.add_trace(
                go.Scatter(
                    x=df_chart.index.tolist(),
                    y=y_c,
                    mode="lines+markers+text",
                    name=lbl_c_name,
                    text=text_c,
                    textposition=pos_c,
                    textfont=dict(size=10, color="#C2410C"),
                    cliponaxis=False,
                    line=dict(color="#F37021", width=3, shape="spline"),
                    marker=dict(size=7, color="#F37021"),
                )
            )
            fig.update_layout(
                margin=dict(l=12, r=12, t=22, b=6),
                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="center", x=0.5),
                xaxis=dict(showgrid=False, tickfont=dict(size=10, color="#334155")),
                yaxis=dict(showgrid=True, range=[0, max_y * 1.45], tickfont=dict(size=9.5, color="#64748B")),
                plot_bgcolor="rgba(0,0,0,0)",
                height=112,
            )
            st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})

        ratio_hdr_lbl = f"Ratio ({selected_week})" if selected_week != "TOTAL" else "Ratio (Σ)"
        ratio_hdr_tip = f"Rasio per ATM kelolaan ({sort_col} ÷ TID Count) | Avg Nasional: {nat_avg_ratio:.2f}"

        if not df_top_branch.empty:
            html_t6_rows = ""
            for i, (branch, row) in enumerate(df_top_branch.iterrows(), 1):
                is_sel_row = is_branch_mode and (str(branch).strip().upper() == selected_branch)
                row_cls = " class='branch-selected'" if is_sel_row else ""
                br_color = " color: #C2410C; font-weight: 700;" if is_sel_row else " font-weight: 600;"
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
                    f"<td style='font-weight:600;'>{fmt_vis(row['TOTAL'], True)}</td>"
                    f"<td>{format_ratio_badge(row[sort_col], row['TID_COUNT'], nat_avg_ratio)}</td>"
                    f"</tr>"
                )
        else:
            html_t6_rows = "<tr><td colspan='10'>No Data Available</td></tr>"

        st.markdown(
            f"<div class='table-scroll' style='margin-top:-6px;'><table class='dash-table'>"
            f"<tr>"
            f"<th style='width:5%;'>No</th>"
            f"<th style='width:10%;' title='{esc(pop_scope_branch_tip)}'>TID Count</th>"
            f"<th style='text-align:left; width:21%;'>Branch_Name</th>"
            f"<th>{prev_meta['short']}</th><th>W1</th><th>W2</th><th>W3</th><th>W4</th>"
            f"<th>Σ {curr_meta['short']}</th>"
            f"<th style='width:11%;' title='{esc(ratio_hdr_tip)}'>{esc(ratio_hdr_lbl)}</th>"
            f"</tr>{html_t6_rows}</table></div>",
            unsafe_allow_html=True,
        )

# ==========================================
# 10. HALAMAN LOGISTIC (DARI SUPPORT_SS_ID)
# ==========================================
elif menu_pilihan == "Logistic":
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
            st.error(f"Gagal Load Block Logistik {worksheet_name}: {e}")
            return pd.DataFrame()

    def render_logistic_table(df, title):
        if df.empty:
            st.warning(f"Bah! Data {title} kosong!")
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
        ["Stock Sparepart", "Stock Cassette", "Preventive Maintenance (PM)"],
        horizontal=True,
        label_visibility="collapsed",
    )
    st.markdown("<br>", unsafe_allow_html=True)

    if tab_log_utama == "Stock Sparepart":
        sub_tab_spare = st.radio("SubSpare", ["Hyosung", "Wincor", "NCR"], horizontal=True, label_visibility="collapsed")
        if sub_tab_spare == "Hyosung":
            render_logistic_table(load_logistic_block("Stock_Sparepart", 0), "Data Stock Sparepart Hyosung")
        elif sub_tab_spare == "Wincor":
            render_logistic_table(load_logistic_block("Stock_Sparepart", 1), "Data Stock Sparepart Wincor")
        elif sub_tab_spare == "NCR":
            render_logistic_table(load_logistic_block("Stock_Sparepart", 2), "Data Stock Sparepart NCR")

    elif tab_log_utama == "Stock Cassette":
        sub_tab_cass = st.radio("SubCass", ["Stock Kaset", "Monitoring Kaset Rusak"], horizontal=True, label_visibility="collapsed")
        col_tabel, _ = st.columns([8.5, 1.5])
        with col_tabel:
            if sub_tab_cass == "Stock Kaset":
                df_log = load_logistic_block("Stock_Cassete_Weekly", 0)
                df_log.columns = [str(c).replace(" GOOD ", "<br>GOOD ") for c in df_log.columns]
                render_logistic_table(df_log, "Inventory Stock Kaset (Weekly)")
            elif sub_tab_cass == "Monitoring Kaset Rusak":
                df_log = load_logistic_block("Stock_Cassete_Weekly", 1)
                render_logistic_table(df_log, "Laporan Monitoring Kaset Rusak")

    elif tab_log_utama == "Preventive Maintenance (PM)":
        sub_tab_pm = st.radio("SubPM", ["PM Triwulan", "PM Cassette"], horizontal=True, label_visibility="collapsed")
        col_tabel, _ = st.columns([6, 4])
        with col_tabel:
            if sub_tab_pm == "PM Triwulan":
                render_logistic_table(load_logistic_block("Preventive_Maintenance", 0), "Jadwal PM Triwulan ATM")
            elif sub_tab_pm == "PM Cassette":
                render_logistic_table(load_logistic_block("Preventive_Maintenance", 1), "Monitoring PM Cassette")
else:
    st.info("Pilih salah satu Kategori Monitoring di Menu Navigasi atas.")
