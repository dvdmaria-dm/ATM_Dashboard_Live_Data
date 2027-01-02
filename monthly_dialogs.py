# ==============================================================================
# monthly_dialogs.py
# Executive Pop-up Modal (@st.dialog) for Branch Deep-Dive TID & SLM Inspection
# Default Top 5 TIDs + Seamless Callback Switch to Top 10 TIDs
# ==============================================================================

import html
import pandas as pd
import streamlit as st

from monthly_config import COLORS
from monthly_data import compute_affected_units, compute_metric_value


def _esc(val) -> str:
    return html.escape(str(val)) if pd.notna(val) else ""


def _set_modal_limit(state_key: str, limit_val: int):
    st.session_state[state_key] = limit_val


@st.dialog("Branch Performance Deep-Dive", width="large")
def show_branch_detail_modal(
    branch_name: str,
    kat_name: str,
    pop_label: str,
    m3_str: str,
    branch_row,
    df_branch_m3: pd.DataFrame,
    tot_freq_global: int,
    tot_tid_global: int,
    calc_method: str,
    slm_visit_map: dict,
):
    header_html = (
        f"<div class='modal-header-bar'>"
        f"<div>"
        f"<div class='modal-branch-name'>{_esc(branch_name)} — {_esc(kat_name)} Detail</div>"
        f"<div class='modal-branch-sub'>Review Period: {_esc(m3_str)} &nbsp;|&nbsp; Fleet Basis: {_esc(pop_label)}</div>"
        f"</div>"
        f"</div>"
    )
    st.markdown(header_html, unsafe_allow_html=True)

    if df_branch_m3.empty:
        st.info(f"No {kat_name} incidents recorded for {branch_name} in {m3_str}.")
        return

    # Branch KPI Calculations (Matches Top 5 Table 100%)
    br_freq = compute_metric_value(df_branch_m3, calc_method)
    br_tid = compute_affected_units(df_branch_m3, calc_method)
    pct_freq = (br_freq / tot_freq_global * 100.0) if tot_freq_global > 0 else 0.0
    pct_tid = (br_tid / tot_tid_global * 100.0) if tot_tid_global > 0 else 0.0
    mom_text = f"{abs(branch_row.MoM):.1f}% {branch_row.Arrow}"

    kpi_strip_html = (
        f"<div class='modal-kpi-grid'>"
        f"<div class='modal-kpi-card'><div class='modal-kpi-lbl'>Branch Fleet</div><div class='modal-kpi-val'>{branch_row.TOTAL_ATM}</div></div>"
        f"<div class='modal-kpi-card'><div class='modal-kpi-lbl'>{_esc(m3_str[:3])} Incidents</div><div class='modal-kpi-val'>{br_freq:,}</div></div>"
        f"<div class='modal-kpi-card'><div class='modal-kpi-lbl'>Affected ATMs</div><div class='modal-kpi-val'>{br_tid}</div></div>"
        f"<div class='modal-kpi-card'><div class='modal-kpi-lbl'>Δ MoM</div><div class='modal-kpi-val' style='color:{branch_row.Color};'>{mom_text}</div></div>"
        f"<div class='modal-kpi-card'><div class='modal-kpi-lbl'>Global Share</div><div class='modal-kpi-val' style='font-size:15px;'>{pct_freq:.1f}% Freq / {pct_tid:.1f}% Unit</div></div>"
        f"</div>"
    )
    st.markdown(kpi_strip_html, unsafe_allow_html=True)

    # Filter real TIDs only for TID breakdown (excludes branch-level overlay rows)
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

    # Default Top 5 + Seamless Switch to Top 10 (Scoped per Branch/Category/Period)
    limit_key = f"modal_top_n_{kat_name}_{m3_str}_{branch_name}"
    if limit_key not in st.session_state or total_active_tids <= 5:
        st.session_state[limit_key] = 5

    current_limit = int(st.session_state[limit_key])
    top_tids = active_tids.head(current_limit)

    h_col1, h_col2, h_col3 = st.columns([3.7, 0.65, 0.65], vertical_alignment="center", gap="small")
    with h_col1:
        st.markdown(
            f"<div class='section-title' style='margin:0;'>"
            f"<span>Top Problem Terminal IDs — {_esc(branch_name)} (Showing {len(top_tids)} of {total_active_tids} TIDs)</span>"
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

        details = df_real.loc[df_real["TID"] == tid, "DETAIL_PROBLEM"]
        details = details[(details != "") & (details != "-")]
        if not details.empty:
            top_dets = details.value_counts().head(2)
            det_html = "<br>".join([f"• {_esc(k)} ({v}x)" for k, v in top_dets.items()])
        else:
            det_html = "<span style='color:#94A3B8;'>-</span>"

        visits = slm_visit_map.get(tid, [])[:2]
        if visits:
            slm_parts = []
            for v in visits:
                v_type = v.get("type", "")
                badge = ""
                if v_type:
                    cls = "badge-slm-replace" if "replace" in v_type.lower() else "badge-slm-repair"
                    badge = f"<span class='{cls}'>{_esc(v_type)}</span>"
                part_line = f"<div class='slm-part'>Part: {_esc(v['part'])}</div>" if v.get("part") else ""
                slm_parts.append(
                    f"<div class='slm-entry'>"
                    f"{badge}<b>{_esc(v['tgl'])}</b> — {_esc(v['action'])}"
                    f"{part_line}"
                    f"</div>"
                )
            slm_html = "".join(slm_parts)
        else:
            slm_html = "<span style='color:#94A3B8; font-size:11px;'>No SLM visit recorded</span>"

        rows_html.append(
            f"<tr>"
            f"<td style='width:5%; font-weight:700;'>{rank}</td>"
            f"<td style='width:12%; text-align:left; padding-left:8px;'>"
            f"<b style='color:#002B5C;'>{_esc(tid)}</b><br><span class='badge-merk'>{_esc(merk)}</span>"
            f"</td>"
            f"<td style='width:22%; text-align:left; padding-left:8px;'>{_esc(lok)}</td>"
            f"<td style='width:7%; color:{COLORS['red']}; font-weight:800; font-size:13px;'>{int(freq)}x</td>"
            f"<td style='width:18%; text-align:left; font-size:11px;'>{det_html}</td>"
            f"<td style='width:36%; text-align:left;'>{slm_html}</td>"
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
