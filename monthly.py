# ==============================================================================
# monthly.py
# Entry Point Utama — BRI Monthly ATM Performance Review (V2 Modular)
# Header dilengkapi Live Ticking Clock WIB (detik bergerak real-time) + Last Sync asli
# ==============================================================================

import html
import os
from PIL import Image
import streamlit as st
import streamlit.components.v1 as components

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

# 3. LOAD CORE V2 DATA
df_master = load_v2_master()
sync_info = load_sync_status()
total_fleet, branch_asset_map = load_asset_population()

# 4. RENDER CORPORATE HEADER + LIVE TICKING CLOCK WIB & REAL LAST SYNC
dot_color = "#10B981" if sync_info["all_ok"] else "#F59E0B"
sync_summary = html.escape(str(sync_info["summary"]))
last_sync_txt = html.escape(str(sync_info["last_sync"]))

header_component_html = f"""
<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{
    font-family: 'Segoe UI', system-ui, -apple-system, sans-serif;
    background: transparent;
    overflow: hidden;
  }}
  .corp-header {{
    background: linear-gradient(90deg, #00234B 0%, #003D7A 65%, #00529B 100%);
    color: #FFFFFF;
    padding: 10px 20px;
    border-radius: 8px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    box-shadow: 0 4px 12px rgba(0, 43, 92, 0.16);
    border-bottom: 3px solid #F37021;
    min-height: 60px;
  }}
  .corp-brand {{
    display: flex;
    align-items: center;
    gap: 14px;
  }}
  .corp-brand img {{
    height: 28px;
    filter: brightness(0) invert(1);
  }}
  .corp-title {{
    font-size: 17px;
    font-weight: 800;
    letter-spacing: 0.6px;
    color: #FFFFFF;
    line-height: 1.15;
  }}
  .corp-sub {{
    font-size: 11px;
    color: #CBD5E1;
    font-weight: 500;
    letter-spacing: 0.4px;
  }}
  .corp-right {{
    display: flex;
    align-items: center;
    gap: 10px;
    flex-wrap: wrap;
    justify-content: flex-end;
  }}
  .status-pill {{
    display: flex;
    align-items: center;
    gap: 8px;
    font-size: 12px;
    color: #E2E8F0;
    background: rgba(255, 255, 255, 0.10);
    padding: 6px 14px;
    border-radius: 20px;
    border: 1px solid rgba(255, 255, 255, 0.18);
    white-space: nowrap;
  }}
  .clock-pill {{
    display: flex;
    align-items: center;
    gap: 6px;
    font-size: 12px;
    font-weight: 700;
    color: #FBBF24;
    background: rgba(0, 20, 48, 0.45);
    padding: 6px 14px;
    border-radius: 20px;
    border: 1px solid rgba(251, 191, 36, 0.35);
    font-variant-numeric: tabular-nums;
    white-space: nowrap;
  }}
  .sync-dot {{
    display: inline-block;
    width: 8px;
    height: 8px;
    background-color: {dot_color};
    border-radius: 50%;
    box-shadow: 0 0 8px {dot_color};
    animation: pulseDot 1.5s infinite alternate;
  }}
  @keyframes pulseDot {{
    0% {{ opacity: 1; transform: scale(1); }}
    100% {{ opacity: 0.45; transform: scale(0.85); }}
  }}
</style>
</head>
<body>
  <div class="corp-header">
    <div class="corp-brand">
      <img src="{BRI_LOGO_URL}" alt="BRI">
      <div>
        <div class="corp-title">MONTHLY ATM PERFORMANCE REVIEW</div>
        <div class="corp-sub">PT KELOLA JASA ARTHA — BANK BRI COMMAND CENTER</div>
      </div>
    </div>
    <div class="corp-right">
      <div class="status-pill">
        <span class="sync-dot"></span>
        <span><b>{sync_summary}</b> &nbsp;|&nbsp; Last Sync: {last_sync_txt}</span>
      </div>
      <div class="clock-pill">
        <span id="live-wib-clock">-- --- ---- --:--:-- WIB</span>
      </div>
    </div>
  </div>
  <script>
    function updateWibClock() {{
      const now = new Date();
      const dateStr = now.toLocaleDateString('en-GB', {{
        timeZone: 'Asia/Jakarta',
        day: '2-digit',
        month: 'short',
        year: 'numeric'
      }});
      const timeStr = now.toLocaleTimeString('en-GB', {{
        timeZone: 'Asia/Jakarta',
        hour: '2-digit',
        minute: '2-digit',
        second: '2-digit',
        hour12: false
      }});
      const el = document.getElementById('live-wib-clock');
      if (el) el.textContent = dateStr + ' ' + timeStr + ' WIB';
    }}
    updateWibClock();
    setInterval(updateWibClock, 1000);
  </script>
</body>
</html>
"""
components.html(header_component_html, height=68)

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
