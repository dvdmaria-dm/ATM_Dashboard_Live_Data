# ==============================================================================
# monthly_styles.py
# Corporate BRI Styling: Precision Fullscreen Balance, Compact/Wide Tables,
# & Discreet Ghost Trigger Button for Manual Adjustments
# ==============================================================================

import streamlit as st


def inject_custom_css():
    st.markdown("""
    <style>
    /* --- BASE LAYOUT (BALANCED FULLSCREEN FIT) --- */
    .block-container {
        padding-top: 0.45rem !important;
        padding-bottom: 1.0rem !important;
        padding-left: 2.0rem !important;
        padding-right: 2.0rem !important;
        max-width: 98% !important;
    }
    [data-testid="stHeader"] { display: none; }
    .stApp {
        background-color: #F4F7FA !important;
        color: #0F172A !important;
        font-family: 'Segoe UI', system-ui, -apple-system, sans-serif;
    }
    [data-testid="stVerticalBlock"] {
        gap: 0.65rem !important;
    }
    h1, h2, h3 { color: #002B5C !important; font-weight: 700; }

    iframe[title="streamlit_components_v1.html"],
    div[data-testid="stHtml"] {
        margin-bottom: -4px !important;
    }

    /* --- CORPORATE BUTTONS (ACTIVE TAB = PRIMARY | INACTIVE & INSPECT = SECONDARY) --- */
    button[data-testid="stBaseButton-primary"],
    button[kind="primary"] {
        background-color: #002B5C !important;
        color: #FFFFFF !important;
        border: 1px solid #002B5C !important;
        border-bottom: 3px solid #F37021 !important;
        border-radius: 6px !important;
        font-weight: 700 !important;
        font-size: 12.5px !important;
        min-height: 36px !important;
        padding: 4px 10px !important;
        box-shadow: 0 2px 6px rgba(0, 43, 92, 0.22) !important;
        transition: all 0.2s ease !important;
    }
    button[data-testid="stBaseButton-primary"] p,
    button[kind="primary"] p {
        color: #FFFFFF !important;
        font-weight: 700 !important;
        font-size: 12.5px !important;
    }
    button[data-testid="stBaseButton-primary"]:hover,
    button[kind="primary"]:hover {
        background-color: #003D7A !important;
        border-color: #003D7A !important;
        border-bottom: 3px solid #F37021 !important;
    }

    button[data-testid="stBaseButton-secondary"],
    button[kind="secondary"] {
        background-color: #FFFFFF !important;
        color: #002B5C !important;
        border: 1px solid #CBD5E1 !important;
        border-radius: 6px !important;
        font-weight: 700 !important;
        font-size: 12px !important;
        min-height: 36px !important;
        padding: 4px 10px !important;
        transition: all 0.2s ease !important;
    }
    button[data-testid="stBaseButton-secondary"] p,
    button[kind="secondary"] p {
        color: #002B5C !important;
        font-weight: 700 !important;
        font-size: 12px !important;
    }
    button[data-testid="stBaseButton-secondary"]:hover,
    button[kind="secondary"]:hover {
        background-color: #002B5C !important;
        border-color: #F37021 !important;
        color: #FFFFFF !important;
    }
    button[data-testid="stBaseButton-secondary"]:hover p,
    button[kind="secondary"]:hover p {
        color: #FFFFFF !important;
    }

    /* --- DISCREET GHOST TRIGGER BUTTON (INVISIBLE TO AUDIENCE UNTIL HOVERED) --- */
    .st-key-ghost_adj_trigger button,
    div[data-testid="stElementContainer"]:has(.ghost-anchor) + div[data-testid="stElementContainer"] button {
        background-color: transparent !important;
        border: 1px solid transparent !important;
        box-shadow: none !important;
        color: #94A3B8 !important;
        opacity: 0.04 !important;
        min-height: 36px !important;
        padding: 0 !important;
        font-size: 14px !important;
        transition: opacity 0.25s ease, background-color 0.2s ease !important;
    }
    .st-key-ghost_adj_trigger button p,
    div[data-testid="stElementContainer"]:has(.ghost-anchor) + div[data-testid="stElementContainer"] button p {
        color: #94A3B8 !important;
    }
    .st-key-ghost_adj_trigger button:hover,
    div[data-testid="stElementContainer"]:has(.ghost-anchor) + div[data-testid="stElementContainer"] button:hover {
        opacity: 0.92 !important;
        background-color: #E2E8F0 !important;
        border: 1px solid #94A3B8 !important;
        color: #002B5C !important;
    }
    .st-key-ghost_adj_trigger button:hover p,
    div[data-testid="stElementContainer"]:has(.ghost-anchor) + div[data-testid="stElementContainer"] button:hover p {
        color: #002B5C !important;
    }

    /* --- SECTION TITLES --- */
    .section-title {
        color: #002B5C;
        font-weight: 800;
        font-size: 13.5px;
        letter-spacing: 0.3px;
        margin-top: 4px;
        margin-bottom: 6px;
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 8px;
        border-left: 4px solid #F37021;
        padding-left: 8px;
    }
    .pop-pill {
        font-size: 10.5px;
        font-weight: 700;
        color: #00529B;
        background-color: #E0F2FE;
        padding: 2px 9px;
        border-radius: 12px;
        border: 1px solid #BAE6FD;
    }

    /* --- CORPORATE TABLES --- */
    .table-scroll-wrap {
        width: 100%;
        overflow-x: auto;
        margin-bottom: 10px;
        padding-bottom: 4px;
    }
    .bri-table {
        width: 100%;
        border-collapse: collapse;
        background-color: #FFFFFF;
        margin-bottom: 8px;
        border-radius: 6px;
        overflow: hidden;
        box-shadow: 0 1px 4px rgba(15, 23, 42, 0.06);
        border: 1px solid #DCE3EC;
    }
    .bri-table th {
        background-color: #002B5C;
        color: #FFFFFF;
        text-align: center;
        vertical-align: middle;
        padding: 7px 8px;
        font-weight: 700;
        font-size: 11.5px;
        letter-spacing: 0.3px;
        border: 1px solid #003D7A;
    }
    .bri-table td {
        text-align: center;
        vertical-align: middle;
        padding: 6.5px 8px;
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

    /* --- COMPACT TABLE (CASSETTE, THERMAL, PM) --- */
    .bri-table-compact {
        width: auto !important;
        min-width: 560px;
        max-width: 860px;
    }
    .bri-table-compact th {
        padding: 8px 18px !important;
        white-space: nowrap;
    }
    .bri-table-compact td {
        padding: 7px 18px !important;
        white-space: nowrap;
    }

    /* --- WIDE TABLE (SPAREPART 23 COLS / TECHNICIANS 17 COLS) --- */
    .bri-table-wide {
        width: max-content !important;
        min-width: 100%;
    }
    .bri-table-wide th {
        padding: 6px 9px !important;
        font-size: 10.5px !important;
        white-space: nowrap;
    }
    .bri-table-wide td {
        padding: 5.5px 9px !important;
        font-size: 11px !important;
        white-space: nowrap;
    }

    /* --- COMPACT EXPANDER --- */
    [data-testid="stExpander"] summary {
        padding-top: 8px !important;
        padding-bottom: 8px !important;
        font-size: 12.5px !important;
    }

    /* --- INSPECT BRANCH LABEL --- */
    .inspect-hint {
        display: block;
        font-size: 11.5px;
        font-weight: 700;
        color: #002B5C;
        margin-top: 6px;
        margin-bottom: 4px;
        line-height: 1.4;
    }

    /* --- EXECUTIVE BRANCH MODAL (st.dialog) --- */
    .modal-header-bar {
        background: linear-gradient(90deg, #00234B 0%, #00529B 100%);
        color: #FFFFFF;
        padding: 12px 18px;
        border-radius: 8px;
        border-left: 5px solid #F37021;
        display: flex;
        justify-content: space-between;
        align-items: center;
        margin-bottom: 14px;
    }
    .modal-branch-name {
        font-size: 18px;
        font-weight: 800;
        letter-spacing: 0.5px;
        color: #FFFFFF;
    }
    .modal-branch-sub {
        font-size: 11.5px;
        color: #CBD5E1;
        margin-top: 2px;
    }
    .modal-kpi-grid {
        display: grid;
        grid-template-columns: repeat(5, 1fr);
        gap: 10px;
        margin-bottom: 14px;
    }
    .modal-kpi-card {
        background-color: #F8FAFC;
        border: 1px solid #DCE3EC;
        border-top: 3px solid #002B5C;
        border-radius: 6px;
        padding: 10px 8px;
        text-align: center;
    }
    .modal-kpi-lbl {
        font-size: 10px;
        font-weight: 700;
        color: #64748B;
        text-transform: uppercase;
        letter-spacing: 0.4px;
    }
    .modal-kpi-val {
        font-size: 19px;
        font-weight: 800;
        color: #0F172A;
        margin-top: 3px;
    }
    .badge-merk {
        display: inline-block;
        background-color: #E0F2FE;
        color: #0369A1;
        font-size: 10px;
        font-weight: 700;
        padding: 1px 6px;
        border-radius: 4px;
        margin-top: 3px;
    }
    .badge-slm-replace {
        display: inline-block;
        background-color: #FEF3C7;
        color: #B45309;
        font-size: 10px;
        font-weight: 700;
        padding: 1px 6px;
        border-radius: 4px;
        margin-right: 5px;
    }
    .badge-slm-repair {
        display: inline-block;
        background-color: #DCFCE7;
        color: #15803D;
        font-size: 10px;
        font-weight: 700;
        padding: 1px 6px;
        border-radius: 4px;
        margin-right: 5px;
    }
    .slm-entry {
        padding: 4px 6px;
        margin-bottom: 4px;
        background-color: #F8FAFC;
        border-left: 3px solid #00529B;
        border-radius: 0 4px 4px 0;
        text-align: left;
        font-size: 11px;
        line-height: 1.35;
    }
    .slm-entry:last-child { margin-bottom: 0; }
    .slm-part {
        color: #00529B;
        font-weight: 600;
        font-size: 10.5px;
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
        min-height: 165px;
        line-height: 1.5;
    }

    /* --- KPI CARDS (HOME) --- */
    .kpi-card {
        background-color: #FFFFFF;
        border-radius: 8px;
        padding: 20px 14px;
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
        color: #475569;
        font-size: 11px;
        font-weight: 600;
        line-height: 1.35;
    }
    .kpi-fleet-tag {
        color: #00529B;
        font-size: 10px;
        font-weight: 700;
        margin-top: 3px;
    }

    /* --- EXECUTIVE BANNER (HOME) --- */
    .exec-banner {
        background: linear-gradient(120deg, #00234B 0%, #003D7A 70%, #00529B 100%);
        border-radius: 8px;
        padding: 28px 36px;
        margin-top: 10px;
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
        line-height: 1.55;
    }
    .exec-logo img {
        height: 60px;
        filter: brightness(0) invert(1);
    }
    </style>
    """, unsafe_allow_html=True)
