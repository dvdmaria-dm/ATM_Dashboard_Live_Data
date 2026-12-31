# ==============================================================================
# app_monthly.py
# Entry Point Utama — BRI Monthly ATM Performance Review (V2 Modular)
# Jalankan: streamlit run app_monthly.py
# ==============================================================================

import os
from PIL import Image
import streamlit as st

from monthly_config import BRI_LOGO_URL, LOCAL_LOGO_PATH, NAV_PAGES
from monthly_data import load_asset_population, load_sync_status, load_v2_master
from monthly_styles import inject_custom_css
from monthly_views import (
    render_category_dashboard,
    render_home,
    render_logistic_dashboard,
)

# 1. PAGE CONFIG
page_icon = Image.open(LOCAL_LOGO_PATH) if os.path.exists(LOCAL_LOGO_PATH) else "🏦"
st.set_page_config(
    page_title="BRI Monthly ATM Performance Review",
    page_icon=page_icon,
    layout="wide",
    initial_sidebar_state="collapsed",
)

# 2. INJECT CORPORATE CSS
inject_custom_css()

# 3. LOAD CORE V2 DATA (Hanya 3 tarikan ringan & ter-cache)
df_master = load_v2_master()
sync_info = load_sync_status()
total_fleet, branch_asset_map = load_asset_population()

# 4. RENDER CORPORATE HEADER + LIVE SYNC STATUS (Pengganti Radar)
dot_color = "#10B981" if sync_info["all_ok"] else "#F59E0B"
st.markdown(f"""
<div class="corp-header">
    <div class="corp-brand">
        <img src="{BRI_LOGO_URL}" alt="BRI">
        <div>
            <div class="corp-title">MONTHLY ATM PERFORMANCE REVIEW</div>
            <div class="corp-sub">PT KELOLA JASA ARTHA — BANK BRI COMMAND CENTER</div>
        </div>
    </div>
    <div class="corp-status">
        <span class="sync-dot" style="background-color:{dot_color}; box-shadow:0 0 8px {dot_color};"></span>
        <span><b>{sync_info['summary']}</b> &nbsp;|&nbsp; Last Sync: {sync_info['last_sync']}</span>
    </div>
</div>
""", unsafe_allow_html=True)

if df_master.empty:
    st.error("Data AIMS_Master_V2 kosong atau gagal ditarik. Pastikan akses spreadsheet V2 DB aktif.")
    st.stop()

# 5. PREPARE AVAILABLE PERIODS
available_periods = sorted(df_master["Periode"].unique())
period_labels = [p.strftime("%B %Y") for p in available_periods]

# 6. CONTROL BAR (TRUE LAZY LOAD NAVIGASI + SELECTBOX PERIODE + REFRESH)
col_nav, col_period, col_refresh = st.columns([5.2, 1.45, 0.35], vertical_alignment="center")

with col_nav:
    active_page = st.radio(
        "Navigasi Utama",
        NAV_PAGES,
        horizontal=True,
        label_visibility="collapsed",
        key="main_nav_page",
    )

with col_period:
    selected_label = st.selectbox(
        "Pilih Periode",
        period_labels,
        index=len(period_labels) - 1,
        label_visibility="collapsed",
        key="main_period_select",
    )

with col_refresh:
    if st.button("🔄", help="Muat ulang data terbaru dari Google Sheets", use_container_width=True):
        st.cache_data.clear()
        st.rerun()

sel_idx = period_labels.index(selected_label)
m3 = available_periods[sel_idx]
m2 = available_periods[sel_idx - 1] if sel_idx >= 1 else m3
m1 = available_periods[sel_idx - 2] if sel_idx >= 2 else m2
m3_str = m3.strftime("%B %Y")

# 7. TRUE LAZY-LOAD ROUTING (Hanya halaman aktif yang dieksekusi!)
if active_page == "Home":
    render_home(df_master, m1, m2, m3, total_fleet)
elif active_page in ("Elastic", "Complain", "DF Repeat", "OUT Flm"):
    render_category_dashboard(
        kat_name=active_page,
        df_master=df_master,
        m1=m1,
        m2=m2,
        m3=m3,
        m3_str=m3_str,
        total_fleet=total_fleet,
        branch_asset_map=branch_asset_map,
    )
elif active_page == "Logistic":
    render_logistic_dashboard()
