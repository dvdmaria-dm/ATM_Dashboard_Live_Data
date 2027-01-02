# ==============================================================================
# monthly_dialogs.py
# Executive Pop-up Modals (@st.dialog):
#   1. Branch Performance Deep-Dive (All Active Branches, Rate/ATM, Top 5/10 TIDs)
#   2. National Chronic ATM Watchlist (> 3 Incidents) with Live Branch Filter
#   + Automatic SLM Risk Badges: STALE SLM (>30d), NO SLM VISIT, & PENDING PART
# ==============================================================================

import html
import re
import pandas as pd
import streamlit as st

from monthly_config import COLORS
from monthly_data import compute_affected_units, compute_metric_value

PENDING_PART_RE = re.compile(r"(pending|indent|tunggu\s*part|menunggu\s*part)", re.IGNORECASE)
STALE_SLM_DAYS = 30


def _esc(val) -> str:
    return html.escape(str(val)) if pd.notna(val) else ""


def _set_modal_limit(state_key: str, limit_val: int):
    st.session_state[state_key] = limit_val


def _resolve_ref_date(m3: pd.Period | None, m3_str: str) -> pd.Timestamp:
    """Uses end of review period (capped at today) so stale-SLM age is accurate for any selected month."""
    today = pd.Timestamp.now().normalize()
    if m3 is not None:
        return min(today, m3.end_time.normalize())
    try:
        per = pd.Period(pd.to_datetime(m3_str, format="%B %Y"), freq="M")
        return min(today, per.end_time.normalize())
    except Exception:
        return today


def _parse_visit_dt(visit: dict) -> pd.Timestamp:
    raw_iso = visit.get("tgl_iso", "")
    if raw_iso:
        dt = pd.to_datetime(raw_iso, errors="coerce")
        if pd.notna(dt):
            return dt.normalize()
    raw_tgl = visit.get("tgl", "")
    if raw_tgl and raw_tgl != "-":
        dt = pd.to_datetime(raw_tgl, format="%d %b %Y", errors="coerce")
        if pd.isna(dt):
            dt = pd.to_datetime(raw_tgl, errors="coerce")
        if pd.notna(dt):
            return dt.normalize()
    return pd.NaT


def _format_slm_cell(tid: str, slm_visit_map: dict, ref_date: pd.Timestamp) -> str:
    visits = slm_visit_map.get(tid, [])[:2]
    if not visits:
        return (
            "<div class='slm-flags-row'><span class='badge-alert-stale'>⚠ NO SLM VISIT</span></div>"
            "<span style='color:#94A3B8; font-size:11px;'>No SLM visit recorded</span>"
        )

    # Evaluate alerts strictly on the MOST RECENT SLM visit (avoids false alarms on resolved parts)
    latest = visits[0]
    flags = []

    latest_dt = _parse_visit_dt(latest)
    if pd.notna(latest_dt):
        age_days = int((ref_date - latest_dt).days)
        if age_days > STALE_SLM_DAYS:
            flags.append(f"<span class='badge-alert-stale'>⚠ STALE SLM ({age_days}d)</span>")

    latest_text = f"{latest.get('action', '')} {latest.get('part', '')}"
    if PENDING_PART_RE.search(latest_text):
        flags.append("<span class='badge-alert-pending'>⏳ PENDING PART</span>")

    flags_html = f"<div class='slm-flags-row'>{''.join(flags)}</div>" if flags else ""

    parts = []
    for v in visits:
        v_type = v.get("type", "")
        badge = ""
        if v_type:
            cls = "badge-slm-replace" if "replace" in v_type.lower() else "badge-slm-repair"
            badge = f"<span class='{cls}'>{_esc(v_type)}</span>"
        part_line = f"<div class='slm-part'>Part: {_esc(v['part'])}</div>" if v.get("part") else ""
        parts.append(
            f"<div class='slm-entry'>"
            f"{badge}<b>{_esc(v['tgl'])}</b> — {_esc(v['action'])}"
            f"{part_line}"
            f"</div>"
        )
    return flags_html + "".join(parts)


def _format_detail_cell(df_real: pd.DataFrame, tid: str) -> str:
    details = df_real.loc[df_real["TID"] == tid, "DETAIL_PROBLEM"]
    details = details[(details != "") & (details != "-")]
    if details.empty:
        return "<span style='color:#94A3B8;'>-</span>"
    top_dets = details.value_counts().head(2)
    return "<br>".join([f"• {_esc(k)} ({v}x)" for k, v in top_dets.items()])


# ==========================================
# 1. BRANCH PERFORMANCE DEEP-DIVE MODAL (ALL BRANCHES SWITCHER)
# ==========================================
@st.dialog("Branch Performance Deep-Dive", width="large")
def show_branch_detail_modal(
    kat_name: str,
    pop_label: str,
    m3_str: str,
    df_branches: pd.DataFrame,
    df_m3: pd.DataFrame,
    tot_freq_global: int,
    tot_tid_global: int,
    calc_method: str,
    slm_visit_map: dict,
    m3: pd.Period | None = None,
):
    if df_branches is None or df_branches.empty:
        st.info(f"No branch performance data available for {kat_name} in {m3_str}.")
        return

    ref_date = _resolve_ref_date(m3, m3_str)

    # Build ranked dropdown labels covering ALL active branches (with Rate/ATM)
    m3_short = m3_str[:3]
    branch_options = []
    branch_label_map = {}
    branch_rank_map = {}

    for rank_idx, r in enumerate(df_branches.itertuples(index=False), start=1):
        cab = str(r.CABANG)
        mom_sign = "+" if r.MoM > 0 else ("-" if r.MoM < 0 else "")
        rate_val = (r.M3 / r.TOTAL_ATM) if r.TOTAL_ATM > 0 else 0.0
        rate_str = f"{rate_val:.2f}/ATM · " if r.TOTAL_ATM > 0 else ""
        branch_options.append(cab)
        branch_rank_map[cab] = rank_idx
        branch_label_map[cab] = (
            f"#{rank_idx}  {cab}  —  {int(r.M3):,} {m3_short} Incidents "
            f"({rate_str}{mom_sign}{abs(r.MoM):.1f}% MoM)"
        )

    sw_c1, sw_c2 = st.columns([1.45, 3.55], vertical_alignment="center", gap="small")
    with sw_c1:
        st.markdown(
            f"<div class='modal-switch-lbl'>Select Branch ({len(branch_options)} Active):</div>",
            unsafe_allow_html=True,
        )
    with sw_c2:
        selected_branch = st.selectbox(
            "Select Branch",
            options=branch_options,
            index=0,
            format_func=lambda b: branch_label_map.get(b, b),
            label_visibility="collapsed",
            key=f"modal_branch_switch_{kat_name}_{m3_str}",
        )

    branch_row = df_branches[df_branches["CABANG"] == selected_branch].iloc[0]
    branch_rank = branch_rank_map.get(selected_branch, 1)
    df_branch_m3 = df_m3[df_m3["CABANG"] == selected_branch]

    header_html = (
        f"<div class='modal-header-bar'>"
        f"<div>"
        f"<div class='modal-branch-name'>{_esc(selected_branch)} — {_esc(kat_name)} Detail</div>"
        f"<div class='modal-branch-sub'>Review Period: {_esc(m3_str)} &nbsp;|&nbsp; Fleet Basis: {_esc(pop_label)}</div>"
        f"</div>"
        f"<div class='modal-rank-badge'>Rank #{branch_rank} of {len(branch_options)}</div>"
        f"</div>"
    )
    st.markdown(header_html, unsafe_allow_html=True)

    br_fleet = int(branch_row["TOTAL_ATM"])
    br_freq = compute_metric_value(df_branch_m3, calc_method)
    br_tid = compute_affected_units(df_branch_m3, calc_method)
    br_rate = (br_freq / br_fleet) if br_fleet > 0 else 0.0
    rate_sub_html = f"<div class='modal-kpi-sub'>{br_rate:.2f} / ATM</div>" if br_fleet > 0 else ""

    pct_freq = (br_freq / tot_freq_global * 100.0) if tot_freq_global > 0 else 0.0
    pct_tid = (br_tid / tot_tid_global * 100.0) if tot_tid_global > 0 else 0.0
    mom_val = float(branch_row["MoM"])
    mom_arrow = str(branch_row["Arrow"])
    mom_color = str(branch_row["Color"])
    mom_text = f"{abs(mom_val):.1f}% {mom_arrow}"

    kpi_strip_html = (
        f"<div class='modal-kpi-grid'>"
        f"<div class='modal-kpi-card'><div class='modal-kpi-lbl'>Branch Fleet</div><div class='modal-kpi-val'>{br_fleet}</div></div>"
        f"<div class='modal-kpi-card'><div class='modal-kpi-lbl'>{_esc(m3_short)} Incidents</div><div class='modal-kpi-val'>{br_freq:,}</div>{rate_sub_html}</div>"
        f"<div class='modal-kpi-card'><div class='modal-kpi-lbl'>Affected ATMs</div><div class='modal-kpi-val'>{br_tid}</div></div>"
        f"<div class='modal-kpi-card'><div class='modal-kpi-lbl'>Δ MoM</div><div class='modal-kpi-val' style='color:{mom_color};'>{mom_text}</div></div>"
        f"<div class='modal-kpi-card'><div class='modal-kpi-lbl'>Global Share</div><div class='modal-kpi-val' style='font-size:15px;'>{pct_freq:.1f}% Freq / {pct_tid:.1f}% Unit</div></div>"
        f"</div>"
    )
    st.markdown(kpi_strip_html, unsafe_allow_html=True)

    if df_branch_m3.empty:
        st.info(f"No {kat_name} incidents recorded for {selected_branch} in {m3_str}.")
        return

    if "_IS_REAL_TID" in df_branch_m3.columns:
        df_real = df_branch_m3[df_branch_m3["_IS_REAL_TID"] & (df_branch_m3["TID"] != "")]
    else:
        df_real = df_branch_m3[df_branch_m3["TID"] != ""]

    if df_real.empty:
        st.info("No individual TID breakdown available for this branch in this period.")
        return

    if "_VAL" in df_real.columns:
        tid_totals = df_real.groupby("TID")["_VAL"].sum()
    elif calc_method == "complain":
        tid_totals = df_real.groupby("TID")["JUMLAH_COMPLAIN"].sum()
    else:
        tid_totals = df_real["TID"].value_counts()

    active_tids = tid_totals[tid_totals > 0].sort_values(ascending=False)
    total_active_tids = int(len(active_tids))

    if total_active_tids == 0:
        st.info("No active problem TIDs remaining for this branch in this period.")
        return

    limit_key = f"modal_top_n_{kat_name}_{m3_str}_{selected_branch}"
    if limit_key not in st.session_state or total_active_tids <= 5:
        st.session_state[limit_key] = 5

    current_limit = int(st.session_state[limit_key])
    top_tids = active_tids.head(current_limit)

    h_col1, h_col2, h_col3 = st.columns([3.7, 0.65, 0.65], vertical_alignment="center", gap="small")
    with h_col1:
        st.markdown(
            f"<div class='section-title' style='margin:0;'>"
            f"<span>Top Problem Terminal IDs — {_esc(selected_branch)} (Showing {len(top_tids)} of {total_active_tids} TIDs)</span>"
            f"</div>",
            unsafe_allow_html=True,
        )
    with h_col2:
        st.button(
            "Top 5",
            key=f"{limit_key}_btn5",
            type="primary" if current_limit == 5 else "secondary",
            use_container_width=True,
            on_click=_set_modal_limit,
            args=(limit_key, 5),
        )
    with h_col3:
        st.button(
            "Top 10",
            key=f"{limit_key}_btn10",
            type="primary" if current_limit == 10 else "secondary",
            use_container_width=True,
            on_click=_set_modal_limit,
            args=(limit_key, 10),
            disabled=(total_active_tids <= 5),
        )

    if "_IS_V2" in df_real.columns:
        meta_per_tid = df_real.sort_values("_IS_V2", ascending=False).drop_duplicates(subset=["TID"]).set_index("TID")
    else:
        meta_per_tid = df_real.drop_duplicates(subset=["TID"]).set_index("TID")

    rows_html = []
    for rank, (tid, freq) in enumerate(top_tids.items(), start=1):
        lok = str(meta_per_tid.at[tid, "LOKASI"]) if tid in meta_per_tid.index else "-"
        merk = str(meta_per_tid.at[tid, "MERK"]) if tid in meta_per_tid.index else "-"
        det_html = _format_detail_cell(df_real, tid)
        slm_html = _format_slm_cell(tid, slm_visit_map, ref_date)

        rows_html.append(
            f"<tr>"
            f"<td style='width:5%; font-weight:700;'>{rank}</td>"
            f"<td style='width:12%; text-align:left; padding-left:8px;'>"
            f"<b style='color:#002B5C;'>{_esc(tid)}</b><br><span class='badge-merk'>{_esc(merk)}</span>"
            f"</td>"
            f"<td style='width:22%; text-align:left; padding-left:8px;'>{_esc(lok)}</td>"
            f"<td style='width:7%; color:{COLORS['red']}; font-weight:800; font-size:13px;'>{int(freq)}x</td>"
            f"<td style='width:17%; text-align:left; font-size:11px;'>{det_html}</td>"
            f"<td style='width:37%; text-align:left;'>{slm_html}</td>"
            f"</tr>"
        )

    modal_table_html = (
        f"<div class='table-scroll-wrap'>"
        f"<table class='bri-table'>"
        f"<tr>"
        f"<th>#</th>"
        f"<th>TID & Brand</th>"
        f"<th>Location</th>"
        f"<th>Freq</th>"
        f"<th>Problem Detail</th>"
        f"<th>Latest SLM Visit History</th>"
        f"</tr>"
        f"{''.join(rows_html)}"
        f"</table>"
        f"</div>"
    )
    st.markdown(modal_table_html, unsafe_allow_html=True)


# ==========================================
# 2. NATIONAL CHRONIC ATM WATCHLIST (> 3x) MODAL
# ==========================================
@st.dialog("National Chronic ATM Watchlist (> 3 Incidents)", width="large")
def show_chronic_watchlist_modal(
    kat_name: str,
    pop_label: str,
    m3_str: str,
    df_m3: pd.DataFrame,
    tot_freq_global: int,
    calc_method: str,
    slm_visit_map: dict,
    m3: pd.Period | None = None,
):
    ref_date = _resolve_ref_date(m3, m3_str)

    header_html = (
        f"<div class='modal-header-bar modal-header-chronic'>"
        f"<div>"
        f"<div class='modal-branch-name'>{_esc(kat_name)} — Chronic Watchlist (&gt; 3 Incidents)</div>"
        f"<div class='modal-branch-sub'>Review Period: {_esc(m3_str)} &nbsp;|&nbsp; Priority Escalation List &nbsp;|&nbsp; Fleet Basis: {_esc(pop_label)}</div>"
        f"</div>"
        f"</div>"
    )
    st.markdown(header_html, unsafe_allow_html=True)

    if df_m3.empty:
        st.info(f"No chronic (>3x) {kat_name} ATMs recorded in {m3_str}.")
        return

    if "_IS_REAL_TID" in df_m3.columns:
        df_real = df_m3[df_m3["_IS_REAL_TID"] & (df_m3["TID"] != "")]
    else:
        df_real = df_m3[df_m3["TID"] != ""]

    if df_real.empty:
        st.info(f"No chronic (>3x) {kat_name} ATMs recorded in {m3_str}.")
        return

    if "_VAL" in df_real.columns:
        vc = df_real.groupby("TID")["_VAL"].sum()
    elif calc_method == "complain":
        vc = df_real.groupby("TID")["JUMLAH_COMPLAIN"].sum()
    else:
        vc = df_real["TID"].value_counts()

    chronic_tids = vc[vc > 3].sort_values(ascending=False)
    if chronic_tids.empty:
        st.success(f"Zero chronic (>3x) {kat_name} ATMs in {m3_str}!")
        return

    if "_IS_V2" in df_real.columns:
        meta_per_tid = df_real.sort_values("_IS_V2", ascending=False).drop_duplicates(subset=["TID"]).set_index("TID")
    else:
        meta_per_tid = df_real.drop_duplicates(subset=["TID"]).set_index("TID")

    records = []
    for tid, freq in chronic_tids.items():
        br = str(meta_per_tid.at[tid, "CABANG"]) if tid in meta_per_tid.index else "-"
        lok = str(meta_per_tid.at[tid, "LOKASI"]) if tid in meta_per_tid.index else "-"
        merk = str(meta_per_tid.at[tid, "MERK"]) if tid in meta_per_tid.index else "-"
        records.append({"TID": tid, "Branch": br, "Location": lok, "Brand": merk, "Freq": int(freq)})

    df_ch = pd.DataFrame(records)
    total_units = len(df_ch)
    total_ch_inc = int(df_ch["Freq"].sum())
    pct_of_global = (total_ch_inc / tot_freq_global * 100.0) if tot_freq_global > 0 else 0.0
    top_br_counts = df_ch["Branch"].value_counts()
    top_br_label = f"{top_br_counts.index[0]} ({top_br_counts.iloc[0]})" if not top_br_counts.empty else "-"

    kpi_strip_html = (
        f"<div class='modal-kpi-grid-4'>"
        f"<div class='modal-kpi-card' style='border-top-color:#DC2626;'><div class='modal-kpi-lbl'>Chronic ATMs (&gt;3x)</div><div class='modal-kpi-val' style='color:#DC2626;'>{total_units}</div></div>"
        f"<div class='modal-kpi-card'><div class='modal-kpi-lbl'>Chronic Incidents</div><div class='modal-kpi-val'>{total_ch_inc:,}</div></div>"
        f"<div class='modal-kpi-card'><div class='modal-kpi-lbl'>Share of Total {_esc(kat_name)}</div><div class='modal-kpi-val'>{pct_of_global:.1f}%</div></div>"
        f"<div class='modal-kpi-card'><div class='modal-kpi-lbl'>Most Impacted Branch</div><div class='modal-kpi-val' style='font-size:15px;'>{_esc(top_br_label)}</div></div>"
        f"</div>"
    )
    st.markdown(kpi_strip_html, unsafe_allow_html=True)

    unique_branches = sorted(df_ch["Branch"].unique().tolist())
    f_col1, f_col2 = st.columns([3.2, 1.8], vertical_alignment="center", gap="small")
    with f_col1:
        st.markdown(
            f"<div class='section-title' style='margin:0;'>"
            f"<span>Priority Escalation Units — Sorted by Highest Frequency</span>"
            f"</div>",
            unsafe_allow_html=True,
        )
    with f_col2:
        branch_filter = st.selectbox(
            "Filter Branch",
            options=["All Branches"] + unique_branches,
            label_visibility="collapsed",
            key=f"chronic_br_filter_{kat_name}_{m3_str}",
        )

    df_view = df_ch if branch_filter == "All Branches" else df_ch[df_ch["Branch"] == branch_filter]

    rows_html = []
    for rank, row in enumerate(df_view.itertuples(index=False), start=1):
        det_html = _format_detail_cell(df_real, row.TID)
        slm_html = _format_slm_cell(row.TID, slm_visit_map, ref_date)
        rows_html.append(
            f"<tr>"
            f"<td style='width:4%; font-weight:700;'>{rank}</td>"
            f"<td style='width:12%; text-align:left; padding-left:8px;'>"
            f"<b style='color:#002B5C;'>{_esc(row.TID)}</b><br><span class='badge-merk'>{_esc(row.Brand)}</span>"
            f"</td>"
            f"<td style='width:11%; font-weight:700; color:#002B5C;'>{_esc(row.Branch)}</td>"
            f"<td style='width:19%; text-align:left; padding-left:8px;'>{_esc(row.Location)}</td>"
            f"<td style='width:7%; color:{COLORS['red']}; font-weight:800; font-size:13px;'>{row.Freq}x</td>"
            f"<td style='width:16%; text-align:left; font-size:11px;'>{det_html}</td>"
            f"<td style='width:31%; text-align:left;'>{slm_html}</td>"
            f"</tr>"
        )

    table_html = (
        f"<div class='table-scroll-wrap'>"
        f"<table class='bri-table'>"
        f"<tr>"
        f"<th>#</th>"
        f"<th>TID & Brand</th>"
        f"<th>Branch</th>"
        f"<th>Location</th>"
        f"<th>Freq</th>"
        f"<th>Problem Detail</th>"
        f"<th>Latest SLM Visit History</th>"
        f"</tr>"
        f"{''.join(rows_html)}"
        f"</table>"
        f"</div>"
    )
    st.markdown(table_html, unsafe_allow_html=True)
