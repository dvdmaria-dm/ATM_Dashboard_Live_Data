# ==============================================================================
# monthly_styles.py
# Styling Korporat BRI Modern, Bersih, Responsif, & Tanpa CSS Hack
# ==============================================================================

import streamlit as st


def inject_custom_css():
    st.markdown("""
    <style>
    /* --- BASE LAYOUT --- */
    .block-container {
        padding-top: 0.6rem !important;
        padding-bottom: 1.5rem !important;
        padding-left: 2.2rem !important;
        padding-right: 2.2rem !important;
        max-width: 98% !important;
    }
    [data-testid="stHeader"] { display: none; }
    .stApp {
        background-color: #F4F7FA !important;
        color: #0F172A !important;
        font-family: 'Segoe UI', system-ui, -apple-system, sans-serif;
    }
    h1, h2, h3 { color: #002B5C !important; font-weight: 700; }

    /* --- CORPORATE HEADER BAR --- */
    .corp-header {
        background: linear-gradient(90deg, #00234B 0%, #003D7A 65%, #00529B 100%);
        color: #FFFFFF;
        padding: 10px 20px;
        border-radius: 8px;
        display: flex;
        justify-content: space-between;
        align-items: center;
        margin-bottom: 12px;
        box-shadow: 0 4px 12px rgba(0, 43, 92, 0.16);
        border-bottom: 3px solid #F37021;
    }
    .corp-brand {
        display: flex;
        align-items: center;
        gap: 14px;
    }
    .corp-brand img {
        height: 28px;
        filter: brightness(0) invert(1);
    }
    .corp-title {
        font-size: 17px;
        font-weight: 800;
        letter-spacing: 0.6px;
        color: #FFFFFF;
        line-height: 1.1;
    }
    .corp-sub {
        font-size: 11px;
        color: #CBD5E1;
        font-weight: 500;
        letter-spacing: 0.4px;
    }
    .corp-status {
        display: flex;
        align-items: center;
        gap: 12px;
        font-size: 12px;
        color: #E2E8F0;
        background: rgba(255, 255, 255, 0.10);
        padding: 6px 14px;
        border-radius: 20px;
        border: 1px solid rgba(255, 255, 255, 0.18);
        white-space: nowrap;
    }
    .sync-dot {
        display: inline-block;
        width: 8px;
        height: 8px;
        background-color: #10B981;
        border-radius: 50%;
        box-shadow: 0 0 8px #10B981;
        animation: pulseDot 1.6s infinite alternate;
    }
    @keyframes pulseDot {
        0% { opacity: 1; transform: scale(1); }
        100% { opacity: 0.45; transform: scale(0.85); }
    }

    /* --- HORIZONTAL TRUE LAZY-LOAD NAVIGATION (Styled st.radio) --- */
    div[role="radiogroup"] {
        display: flex;
        flex-wrap: wrap;
        gap: 6px;
        background-color: #E9EEF5;
        padding: 4px;
        border-radius: 8px;
        border: 1px solid #D8E1EC;
    }
    div[role="radiogroup"] > label {
        background-color: transparent !important;
        padding: 6px 16px !important;
        border-radius: 6px !important;
        margin-right: 0 !important;
        cursor: pointer !important;
        transition: all 0.2s ease !important;
        border: 1px solid transparent !important;
    }
    div[role="radiogroup"] > label:hover {
        background-color: #DCE6F2 !important;
    }
    div[role="radiogroup"] > label p {
        color: #002B5C !important;
        font-weight: 700 !important;
        font-size: 13px !important;
        margin: 0 !important;
    }
    /* Sembunyikan lingkaran radio default */
    div[role="radiogroup"] > label > div:first-child {
        display: none !important;
    }
    /* State Aktif */
    div[role="radiogroup"] > label:has(input:checked) {
        background-color: #002B5C !important;
        box-shadow: 0 2px 6px rgba(0, 43, 92, 0.25) !important;
    }
    div[role="radiogroup"] > label:has(input:checked) p {
        color: #FFFFFF !important;
    }

    /* --- SECTION TITLES --- */
    .section-title {
        color: #002B5C;
        font-weight: 800;
        font-size: 13.5px;
        letter-spacing: 0.3px;
        margin-top: 10px;
        margin-bottom: 6px;
        display: flex;
        align-items: center;
        gap: 8px;
        border-left: 4px solid #F37021;
        padding-left: 8px;
    }

    /* --- CORPORATE TABLES --- */
    .bri-table {
        width: 100%;
        border-collapse: collapse;
        background-color: #FFFFFF;
        margin-bottom: 14px;
        border-radius: 6px;
        overflow: hidden;
        box-shadow: 0 1px 4px rgba(15, 23, 42, 0.06);
        border: 1px solid #DCE3EC;
    }
    .bri-table th {
        background-color: #002B5C;
        color: #FFFFFF;
        text-align: center;
        padding: 8px 8px;
        font-weight: 700;
        font-size: 11.5px;
        letter-spacing: 0.3px;
        border: 1px solid #003D7A;
    }
    .bri-table td {
        text-align: center;
        padding: 7px 8px;
        border: 1px solid #E2E8F0;
        color: #1E293B;
        font-size: 12px;
    }
    .bri-table tr:hover td {
        background-color: #F8FAFC;
    }
    .bri-table .row-highlight td {
        background-color: #EDF2F7 !important;
        font-weight: 700;
    }

    /* --- DRILL-DOWN TID CARDS --- */
    details > summary {
        list-style: none;
        cursor: pointer;
        color: #002B5C;
        font-weight: 700;
        outline: none;
    }
    details summary::-webkit-details-marker { display: none; }

    .drill-box {
        margin-top: 8px;
        background-color: #F8FAFC;
        border: 1px solid #CBD5E1;
        border-radius: 6px;
        padding: 8px;
        text-align: left;
        font-size: 11px;
    }
    .drill-meta {
        display: flex;
        justify-content: space-between;
        padding-bottom: 5px;
        margin-bottom: 6px;
        border-bottom: 1px solid #CBD5E1;
        color: #334155;
        font-size: 10.5px;
    }
    .tid-item {
        padding: 6px 0;
        border-bottom: 1px dashed #CBD5E1;
    }
    .tid-item:last-child { border-bottom: none; }
    .tid-top {
        display: flex;
        justify-content: space-between;
        align-items: center;
        gap: 6px;
    }
    .badge-merk {
        display: inline-block;
        background-color: #E0F2FE;
        color: #0369A1;
        font-size: 9.5px;
        font-weight: 700;
        padding: 1px 5px;
        border-radius: 3px;
        margin-left: 4px;
    }
    .badge-slm {
        display: inline-block;
        background-color: #FEF3C7;
        color: #B45309;
        font-size: 9.5px;
        font-weight: 700;
        padding: 1px 5px;
        border-radius: 3px;
        margin-right: 4px;
    }
    .tid-detail {
        color: #475569;
        font-size: 10px;
        margin-top: 2px;
        line-height: 1.3;
    }
    .tid-slm {
        margin-top: 4px;
        background-color: #FFFFFF;
        border-left: 3px solid #00529B;
        padding: 4px 6px;
        border-radius: 0 4px 4px 0;
        font-size: 10px;
        color: #334155;
        line-height: 1.3;
    }

    /* --- ACTION PLAN BOX --- */
    .action-box {
        background-color: #FFFFFF;
        padding: 12px 14px;
        border: 1px solid #DCE3EC;
        border-left: 4px solid #002B5C;
        border-radius: 6px;
        font-size: 12.5px;
        color: #1E293B;
        box-shadow: 0 1px 4px rgba(15, 23, 42, 0.05);
        white-space: pre-wrap;
        min-height: 115px;
        line-height: 1.5;
    }

    /* --- KPI CARDS (HOME) --- */
    .kpi-card {
        background-color: #FFFFFF;
        border-radius: 8px;
        padding: 20px 16px;
        text-align: center;
        box-shadow: 0 2px 8px rgba(15, 23, 42, 0.06);
        border: 1px solid #E2E8F0;
        border-top: 4px solid #002B5C;
        transition: all 0.25s ease;
    }
    .kpi-card:hover {
        border-top-color: #F37021;
        transform: translateY(-3px);
        box-shadow: 0 8px 18px rgba(0, 43, 92, 0.12);
    }
    .kpi-title {
        color: #64748B;
        font-size: 11.5px;
        font-weight: 800;
        letter-spacing: 0.6px;
        text-transform: uppercase;
        margin-bottom: 8px;
    }
    .kpi-val {
        color: #0F172A;
        font-size: 36px;
        font-weight: 900;
        line-height: 1.1;
        margin-bottom: 8px;
    }
    .kpi-mom {
        display: inline-block;
        font-size: 12px;
        font-weight: 700;
        padding: 2px 10px;
        border-radius: 12px;
        background-color: #F1F5F9;
        margin-bottom: 6px;
    }
    .kpi-sub {
        color: #64748B;
        font-size: 11px;
        font-weight: 600;
    }

    /* --- EXECUTIVE BANNER (HOME) --- */
    .exec-banner {
        background: linear-gradient(120deg, #00234B 0%, #003D7A 70%, #00529B 100%);
        border-radius: 8px;
        padding: 28px 36px;
        margin-top: 12px;
        display: flex;
        justify-content: space-between;
        align-items: center;
        box-shadow: 0 6px 16px rgba(0, 43, 92, 0.18);
    }
    .exec-left {
        border-left: 5px solid #F37021;
        padding-left: 22px;
    }
    .exec-title {
        color: #FBBF24;
        font-size: 26px;
        font-weight: 800;
        letter-spacing: 0.8px;
        margin-bottom: 4px;
    }
    .exec-sub {
        color: #FFFFFF;
        font-size: 15px;
        font-weight: 700;
        letter-spacing: 0.5px;
        margin-bottom: 12px;
    }
    .exec-meta {
        color: #CBD5E1;
        font-size: 13px;
        font-weight: 500;
        line-height: 1.5;
    }
    .exec-logo img {
        height: 60px;
        filter: brightness(0) invert(1);
    }
    </style>
    """, unsafe_allow_html=True)
