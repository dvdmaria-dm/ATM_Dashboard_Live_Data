# ==============================================================================
# monthly.py
# Main Entry Point — BRI Monthly ATM Performance Review (V2 Modular, 100% EN)
# Callback Navigation + Backstage Control Center (⚙ Left of Period Dropdown)
# ==============================================================================

import html
import os
from PIL import Image
import streamlit as st
import streamlit.components.v1 as components

from monthly_adjustments import (
    apply_manual_adjustments,
    load_manual_adjustments,
    show_backstage_modal,
)
from monthly_config import BRI_LOGO_URL, CATEGORIES, LOCAL_LOGO_PATH, NAV_PAGES
from monthly_data import (
    load_asset_populations,
    load_sync_status,
    load_tid_metadata,
    load_v2_master,
)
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


# 3. SAFE NAVIGATION CALLBACKS (ZERO st.rerun() + URL PERSISTENCE)
def _get_qp(key: str, default: str = "") -> str:
    try:
        val = st.query_params.get(key, default)
        if isinstance(val, list):
            return str(val[0]) if val else default
        return str(val) if val is not None else default
    except Exception:
        return default


def _set_main_page(page_name: str):
    st.session_state["main_nav_page"] = page_name
    try:
        st.query_params["page"] = page_name
    except Exception:
        pass


def _force_refresh_cache():
    st.cache_data.clear()


if "main_nav_page" not in st.session_state or st.session_state["main_nav_page"] not in NAV_PAGES:
    qp_page = _get_qp("page", NAV_PAGES[0])
    st.session_state["main_nav_page"] = qp_page if qp_page in NAV_PAGES else NAV_PAGES[0]

# 4. LOAD CORE V2 DATA + APPLY NON-DESTRUCTIVE MANUAL ADJUSTMENTS
df_raw_master = load_v2_master()
sync_info = load_sync_status()
asset_pops = load_asset_populations()
tid_meta_map = load_tid_metadata()
df_adjustments = load_manual_adjustments()

df_master = apply_manual_adjustments(df_raw_master, df_adjustments, tid_meta_map)

# 5. RENDER CORPORATE HEADER + REAL LAST SYNC & LIVE TICKING WIB CLOCK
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
    padding: 8px 20px;
    border-radius: 8px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    box-shadow: 0 3px 10px rgba(0, 43, 92, 0.16);
    border-bottom: 3px solid #F37021;
    min-height: 54px;
  }}
  .corp-brand {{
    display: flex;
    align-items: center;
    gap: 13px;
  }}
  .corp-brand img {{
    height: 26px;
    filter: brightness(0) invert(1);
  }}
  .corp-title {{
    font-size: 16.5px;
    font-weight: 800;
    letter-spacing: 0.6px;
    color: #FFFFFF;
    line-height: 1.15;
  }}
  .corp-sub {{
    font-size: 10.5px;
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
    font-size: 11.5px;
    color: #E2E8F0;
    background: rgba(255, 255, 255, 0.10);
    padding: 5px 13px;
    border-radius: 20px;
    border: 1px solid rgba(255, 255, 255, 0.18);
    white-space: nowrap;
  }}
  .clock-pill {{
    display: flex;
    align-items: center;
    gap: 6px;
    font-size: 11.5px;
    font-weight: 700;
    color: #FBBF24;
    background: rgba(0, 20, 48, 0.45);
    padding: 5px 13px;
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
      <img src="{BRI_LOGO_URL}" alt="BRI Logo">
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
components.html(header_component_html, height=62)

if df_master.empty:
    st.error("AIMS_Master_V2 data is empty or failed to load. Please verify V2 DB spreadsheet access.")
    st.stop()

# 6. PREPARE AVAILABLE PERIODS
available_periods = sorted(df_master["Periode"].unique())
period_labels = [p.strftime("%B %Y") for p in available_periods]

# 7. FLAT CONTROL BAR (6 TABS + SPACER + GHOST TRIGGER + PERIOD DROPDOWN + FLUSH-RIGHT REFRESH)
active_page = st.session_state["main_nav_page"]
bar_cols = st.columns(
    [0.75, 0.80, 0.95, 1.00, 0.90, 0.85, 0.98, 0.27, 1.35, 0.38],
    vertical_alignment="center",
    gap="small",
)

for idx, page in enumerate(NAV_PAGES):
    with bar_cols[idx]:
        btn_type = "primary" if active_page == page else "secondary"
        st.button(
            page,
            key=f"main_nav_{page}",
            type=btn_type,
            use_container_width=True,
            on_click=_set_main_page,
            args=(page,),
        )

with bar_cols[8]:
    selected_label = st.selectbox(
        "Select Period",
        period_labels,
        index=len(period_labels) - 1,
        label_visibility="collapsed",
        key="main_period_select",
    )

with bar_cols[9]:
    st.button(
        "🔄",
        key="force_refresh_btn",
        help="Force refresh latest data from Google Sheets",
        type="secondary",
        use_container_width=True,
        on_click=_force_refresh_cache,
    )

sel_idx = period_labels.index(selected_label)
m3 = available_periods[sel_idx]
m2 = available_periods[sel_idx - 1] if sel_idx >= 1 else m3
m1 = available_periods[sel_idx - 2] if sel_idx >= 2 else m2
m3_str = m3.strftime("%B %Y")

# Discreet Ghost Button -> Opens Full Backstage Control Center (Action Plan, Adjustments, Excel Pack)
with bar_cols[7]:
    if st.button("⚙", key="ghost_adj_trigger", type="secondary", use_container_width=True):
        all_branches = sorted(
            set(asset_pops.get("out_flm", {}).get("by_branch", {}).keys())
            | set(asset_pops.get("elastic_complain", {}).get("by_branch", {}).keys())
        )
        show_backstage_modal(
            df_effective=df_master,
            df_adj=df_adjustments,
            available_periods=available_periods,
            m1=m1,
            m2=m2,
            m3=m3,
            m3_str=m3_str,
            default_category=active_page if active_page in CATEGORIES else "Elastic",
            asset_pops=asset_pops,
            tid_meta_map=tid_meta_map,
            all_branches=all_branches,
        )

# 8. TRUE LAZY-LOAD ROUTING
if active_page == "Home":
    render_home(df_master, m1, m2, m3, asset_pops)
elif active_page in CATEGORIES:
    render_category_dashboard(
        kat_name=active_page,
        df_master=df_master,
        m1=m1,
        m2=m2,
        m3=m3,
        m3_str=m3_str,
        asset_pops=asset_pops,
    )
elif active_page == "Logistic":
    render_logistic_dashboard()
