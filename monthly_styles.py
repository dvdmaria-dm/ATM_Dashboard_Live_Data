# ==============================================================================
# monthly_styles.py
# Corporate BRI Styling: Fullscreen-Calibrated Executive Cockpit Home (~920px),
# Isolated Category Tab Density, SLM Risk Badges, & Discreet Ghost Button
# ==============================================================================

import streamlit as st


def inject_custom_css():
    st.markdown("""
    <style>
    /* --- BASE LAYOUT (BALANCED FULLSCREEN FIT) --- */
    .block-container {
        padding-top: 0.45rem !important;
        padding-bottom: 0.9rem !important;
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
        gap: 0.55rem !important;
    }
    h1, h2, h3 { color: #002B5C !important; font-weight: 700; }

    iframe[title="streamlit_components_v1.html"],
    div[data-testid="stHtml"] {
        margin-bottom: -4px !important;
    }

    /* --- COCKPIT WHITE CARD CONTAINERS (HOME ONLY — SPACIOUS EQUAL-HEIGHT) --- */
    div[data-testid="stVerticalBlockBorderWrapper"] {
        background-color: #FFFFFF !important;
        border: 1px solid #DCE3EC !important;
        border-radius: 8px !important;
        box-shadow: 0 2px 10px rgba(15, 23, 42, 0.06) !important;
        min-height: 418px !important;
        padding: 4px 6px !important;
    }

    /* --- CORPORATE BUTTONS (ACTIVE TAB = PRIMARY | INACTIVE = SECONDARY) --- */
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

    /* --- COMPACT CHRONIC WATCHLIST (>3x) PILL BUTTON (LEFT COLUMN) --- */
    div[class*="st-key-chronic_btn_"] button {
        background-color: #FEF2F2 !important;
        border: 1px solid #FCA5A5 !important;
        color: #B91C1C !important;
        min-height: 28px !important;
        padding: 2px 10px !important;
        border-radius: 16px !important;
        font-size: 11px !important;
    }
    div[class*="st-key-chronic_btn_"] button p {
        color: #B91C1C !important;
        font-size: 11px !important;
        font-weight: 700 !important;
    }
    div[class*="st-key-chronic_btn_"] button:hover {
        background-color: #DC2626 !important;
        border-color: #DC2626 !important;
        color: #FFFFFF !important;
    }
    div[class*="st-key-chronic_btn_"] button:hover p {
        color: #FFFFFF !important;
    }

    /* --- COMPACT INSPECT BRANCH PILL BUTTON (RIGHT COLUMN, SYMMETRICAL) --- */
    div[class*="st-key-inspect_branch_btn_"] button {
        background-color: #EFF6FF !important;
        border: 1px solid #93C5FD !important;
        color: #002B5C !important;
        min-height: 28px !important;
        padding: 2px 10px !important;
        border-radius: 16px !important;
        font-size: 11px !important;
    }
    div[class*="st-key-inspect_branch_btn_"] button p {
        color: #002B5C !important;
        font-size: 11px !important;
        font-weight: 700 !important;
    }
    div[class*="st-key-inspect_branch_btn_"] button:hover {
        background-color: #002B5C !important;
        border-color: #F37021 !important;
        color: #FFFFFF !important;
    }
    div[class*="st-key-inspect_branch_btn_"] button:hover p {
        color: #FFFFFF !important;
    }

    /* --- COMPACT MODAL TOP 5 / TOP 10 BUTTONS --- */
    div[class*="st-key-modal_top_n_"] button {
        min-height: 28px !important;
        padding: 2px 8px !important;
        font-size: 11.5px !important;
    }
    div[class*="st-key-modal_top_n_"] button p {
        font-size: 11.5px !important;
    }

    /* --- DISCREET GHOST TRIGGER BUTTON (INVISIBLE TO AUDIENCE UNTIL HOVERED) --- */
    .st-key-ghost_adj_trigger button {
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
    .st-key-ghost_adj_trigger button p {
        color: #94A3B8 !important;
    }
    .st-key-ghost_adj_trigger button:hover {
        opacity: 0.92 !important;
        background-color: #E2E8F0 !important;
        border: 1px solid #94A3B8 !important;
        color: #002B5C !important;
    }
    .st-key-ghost_adj_trigger button:hover p {
        color: #002B5C !important;
    }

    /* --- EXECUTIVE HIGHLIGHT STRIP --- */
    .exec-highlight-strip {
        background: linear-gradient(90deg, #EDF4FC 0%, #FFFFFF 100%);
        border: 1px solid #D3E3F5;
        border-left: 4px solid #00529B;
        border-radius: 6px;
        padding: 8px 14px;
        margin-top: 2px;
        margin-bottom: 10px;
        font-size: 12px;
        color: #1E293B;
        line-height: 1.4;
        box-shadow: 0 1px 3px rgba(0, 43, 92, 0.05);
        display: flex;
        align-items: center;
        gap: 10px;
    }
    .exec-strip-badge {
        background-color: #002B5C;
        color: #FBBF24;
        font-size: 10px;
        font-weight: 800;
        letter-spacing: 0.6px;
        padding: 2px 8px;
        border-radius: 4px;
        white-space: nowrap;
        text-transform: uppercase;
    }

    /* --- MACHINE BRAND COMPOSITION BAR (VOLUME % + INCIDENTS/ATM RATIO) --- */
    .brand-bar-card {
        background-color: #FFFFFF;
        border: 1px solid #DCE3EC;
        border-radius: 6px;
        padding: 7px 11px;
        margin-bottom: 6px;
        box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04);
    }
    .brand-bar-top {
        display: flex;
        justify-content: space-between;
        align-items: center;
        flex-wrap: wrap;
        gap: 6px;
        margin-bottom: 6px;
        font-size: 11px;
    }
    .brand-bar-lbl {
        font-weight: 800;
        color: #002B5C;
        letter-spacing: 0.3px;
        text-transform: uppercase;
        font-size: 10.5px;
    }
    .brand-legend {
        display: flex;
        align-items: center;
        gap: 11px;
        flex-wrap: wrap;
        font-size: 11px;
        font-weight: 700;
        color: #334155;
    }
    .brand-item {
        cursor: help;
        white-space: nowrap;
    }
    .brand-ratio {
        color: #64748B;
        font-weight: 600;
        font-size: 10.3px;
    }
    .brand-ratio-high {
        color: #B91C1C;
        font-weight: 800;
        font-size: 10.3px;
    }
    .brand-dot {
        display: inline-block;
        width: 8px;
        height: 8px;
        border-radius: 2px;
        margin-right: 4px;
        vertical-align: middle;
    }
    .brand-track {
        width: 100%;
        height: 9px;
        border-radius: 4px;
        overflow: hidden;
        display: flex;
        background-color: #E2E8F0;
    }
    .brand-seg {
        height: 100%;
        transition: width 0.3s ease;
    }

    /* --- SECTION TITLES --- */
    .section-title {
        color: #002B5C;
        font-weight: 800;
        font-size: 13.5px;
        letter-spacing: 0.3px;
        margin-top: 2px;
        margin-bottom: 5px;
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
        white-space: nowrap;
    }

    /* --- CORPORATE TABLES --- */
    .table-scroll-wrap {
        width: 100%;
        overflow-x: auto;
        margin-bottom: 8px;
        padding-bottom: 3px;
    }
    .bri-table {
        width: 100%;
        border-collapse: collapse;
        background-color: #FFFFFF;
        margin-bottom: 6px;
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
        padding: 6.5px 8px;
        font-weight: 700;
        font-size: 11.5px;
        letter-spacing: 0.3px;
        border: 1px solid #003D7A;
    }
    .bri-table td {
        text-align: center;
        vertical-align: middle;
        padding: 6px 8px;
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
    .rate-high {
        color: #B91C1C;
        font-weight: 800;
        background-color: #FEF2F2;
        padding: 2px 7px;
        border-radius: 4px;
    }
    .rate-normal {
        color: #334155;
        font-weight: 600;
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

    /* --- EXECUTIVE MODALS (BRANCH DEEP-DIVE & CHRONIC WATCHLIST) --- */
    .modal-switch-lbl {
        font-size: 12px;
        font-weight: 800;
        color: #002B5C;
        letter-spacing: 0.2px;
    }
    .modal-header-bar {
        background: linear-gradient(90deg, #00234B 0%, #00529B 100%);
        color: #FFFFFF;
        padding: 12px 18px;
        border-radius: 8px;
        border-left: 5px solid #F37021;
        display: flex;
        justify-content: space-between;
        align-items: center;
        margin-bottom: 12px;
    }
    .modal-header-chronic {
        background: linear-gradient(90deg, #7F1D1D 0%, #B91C1C 100%);
        border-left: 5px solid #FBBF24;
    }
    .modal-branch-name {
        font-size: 18px;
        font-weight: 800;
        letter-spacing: 0.5px;
        color: #FFFFFF;
    }
    .modal-branch-sub {
        font-size: 11.5px;
        color: #E2E8F0;
        margin-top: 2px;
    }
    .modal-rank-badge {
        background-color: rgba(255, 255, 255, 0.14);
        border: 1px solid rgba(255, 255, 255, 0.28);
        color: #FBBF24;
        font-size: 12px;
        font-weight: 800;
        padding: 4px 12px;
        border-radius: 16px;
        white-space: nowrap;
    }
    .modal-kpi-grid {
        display: grid;
        grid-template-columns: repeat(5, 1fr);
        gap: 10px;
        margin-bottom: 14px;
    }
    .modal-kpi-grid-4 {
        display: grid;
        grid-template-columns: repeat(4, 1fr);
        gap: 10px;
        margin-bottom: 14px;
    }
    .modal-kpi-card {
        background-color: #F8FAFC;
        border: 1px solid #DCE3EC;
        border-top: 3px solid #002B5C;
        border-radius: 6px;
        padding: 9px 8px;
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
        font-size: 18px;
        font-weight: 800;
        color: #0F172A;
        margin-top: 2px;
        line-height: 1.2;
    }
    .modal-kpi-sub {
        font-size: 10.5px;
        font-weight: 700;
        color: #00529B;
        margin-top: 2px;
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

    /* --- AUTO SLM ALERT BADGES (STALE >30D & PENDING PART) --- */
    .slm-flags-row {
        display: flex;
        flex-wrap: wrap;
        gap: 5px;
        margin-bottom: 5px;
    }
    .badge-alert-stale {
        display: inline-block;
        background-color: #FEE2E2;
        color: #B91C1C;
        border: 1px solid #FCA5A5;
        font-size: 9.8px;
        font-weight: 800;
        padding: 1px 7px;
        border-radius: 4px;
        letter-spacing: 0.3px;
    }
    .badge-alert-pending {
        display: inline-block;
        background-color: #FFEDD5;
        color: #C2410C;
        border: 1px solid #FDBA74;
        font-size: 9.8px;
        font-weight: 800;
        padding: 1px 7px;
        border-radius: 4px;
        letter-spacing: 0.3px;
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
        min-height: 124px;
        line-height: 1.5;
    }

    /* --- EXECUTIVE COCKPIT HOME: KPI CARDS (SPACIOUS FULLSCREEN PROPORTION) --- */
    .kpi-card {
        background-color: #FFFFFF;
        border-radius: 8px;
        padding: 22px 16px 16px 16px;
        margin-top: 10px;
        margin-bottom: 16px;
        text-align: center;
        box-shadow: 0 2px 10px rgba(15, 23, 42, 0.06);
        border: 1px solid #DCE3EC;
        border-top: 4px solid #002B5C;
        transition: all 0.25s ease;
    }
    .kpi-card:hover {
        border-top-color: #F37021;
        transform: translateY(-3px);
        box-shadow: 0 10px 20px rgba(0, 43, 92, 0.12);
    }
    .kpi-title {
        color: #64748B;
        font-size: 11.5px;
        font-weight: 800;
        letter-spacing: 0.7px;
        text-transform: uppercase;
        margin-bottom: 8px;
    }
    .kpi-val {
        color: #0F172A;
        font-size: 40px;
        font-weight: 900;
        line-height: 1.08;
        margin-bottom: 9px;
    }
    .kpi-mom {
        display: inline-block;
        font-size: 12px;
        font-weight: 700;
        padding: 3px 12px;
        border-radius: 12px;
        background-color: #F1F5F9;
        margin-bottom: 8px;
    }
    .kpi-sub {
        color: #475569;
        font-size: 11.5px;
        font-weight: 600;
        line-height: 1.35;
    }
    .kpi-metrics-strip {
        display: flex;
        justify-content: center;
        align-items: center;
        gap: 8px;
        margin-top: 11px;
        padding-top: 10px;
        border-top: 1px dashed #E2E8F0;
        flex-wrap: wrap;
    }
    .kpi-chip-rate {
        background-color: #EFF6FF;
        color: #002B5C;
        border: 1px solid #BFDBFE;
        font-size: 11px;
        font-weight: 700;
        padding: 2px 9px;
        border-radius: 10px;
    }
    .kpi-chip-chronic {
        background-color: #FEF2F2;
        color: #B91C1C;
        border: 1px solid #FECACA;
        font-size: 11px;
        font-weight: 700;
        padding: 2px 9px;
        border-radius: 10px;
    }
    .kpi-chip-ok {
        background-color: #ECFDF5;
        color: #047857;
        border: 1px solid #A7F3D0;
        font-size: 11px;
        font-weight: 700;
        padding: 2px 9px;
        border-radius: 10px;
    }
    .kpi-fleet-tag {
        color: #64748B;
        font-size: 10.5px;
        font-weight: 600;
        margin-top: 7px;
    }

    /* --- EXECUTIVE COCKPIT HOME: MID ROW & INTENSITY SPOTLIGHTS --- */
    .cockpit-table {
        width: 100%;
        border-collapse: collapse;
        background-color: #FFFFFF;
        margin-top: 8px;
        margin-bottom: 14px;
        border-radius: 6px;
        overflow: hidden;
        border: 1px solid #DCE3EC;
    }
    .cockpit-table th {
        background-color: #002B5C;
        color: #FFFFFF;
        text-align: center;
        padding: 9px 7px;
        font-size: 11px;
        font-weight: 700;
        letter-spacing: 0.35px;
        border: 1px solid #003D7A;
    }
    .cockpit-table td {
        text-align: center;
        padding: 10px 7px;
        font-size: 12px;
        color: #1E293B;
        border: 1px solid #E2E8F0;
    }
    .cockpit-table tr:hover td {
        background-color: #F8FAFC;
    }
    .share-sub {
        color: #64748B;
        font-size: 10.5px;
        font-weight: 600;
    }
    .cockpit-brand-box {
        background-color: #F8FAFC;
        border: 1px solid #DCE3EC;
        border-radius: 6px;
        padding: 13px 14px;
        margin-top: 6px;
    }
    .cockpit-insights-wrap {
        margin-top: 11px;
        padding-top: 10px;
        border-top: 1px dashed #CBD5E1;
        display: flex;
        flex-direction: column;
        gap: 7px;
    }
    .cockpit-insight-row {
        font-size: 11.8px;
        color: #334155;
        line-height: 1.4;
    }
    .insight-spot-item {
        cursor: help;
        white-space: nowrap;
    }

    /* --- EXECUTIVE FOOTER BAR (ANCHORED PROPORTIONALLY AT BOTTOM) --- */
    .exec-footer-bar {
        background: linear-gradient(90deg, #00234B 0%, #003D7A 68%, #00529B 100%);
        border-radius: 8px;
        border-left: 5px solid #F37021;
        padding: 18px 28px;
        margin-top: 16px;
        display: flex;
        justify-content: space-between;
        align-items: center;
        box-shadow: 0 5px 14px rgba(0, 43, 92, 0.18);
    }
    .exec-footer-title {
        color: #FBBF24;
        font-size: 15.5px;
        font-weight: 800;
        letter-spacing: 0.7px;
        margin-bottom: 5px;
    }
    .exec-footer-meta {
        color: #E2E8F0;
        font-size: 12.5px;
        font-weight: 500;
        line-height: 1.45;
    }
    .exec-footer-logo img {
        height: 44px;
        filter: brightness(0) invert(1);
    }
    </style>
    """, unsafe_allow_html=True)
