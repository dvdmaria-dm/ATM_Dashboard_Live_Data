# ==============================================================================
# monthly_dialogs.py
# Executive Pop-up Modal (@st.dialog) for Branch Deep-Dive TID & SLM Inspection
# ==============================================================================

import html
import pandas as pd
import streamlit as st

from monthly_config import COLORS


def _esc(val) -> str:
    return html.escape(str(val)) if pd.notna(val) else ""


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
    # Header Banner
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

    # Branch KPI Calculations
    if calc_method == "complain":
        br_freq = int(df_branch_m3["JUMLAH_COMPLAIN"].sum())
        top_tids = (
            df_branch_m3.groupby("TID")["JUMLAH_COMPLAIN"]
            .sum()
            .sort_values(ascending=False)
            .head(10)
        )
    else:
        br_freq = int(len(df_branch_m3))
        top_tids = df_branch_m3["TID"].value_counts().head(10)

    br_tid = int(df_branch_m3["TID"].nunique())
    pct_freq = (br_freq / tot_freq_global * 100.0) if tot_freq_global > 0 else 0.0
    pct_tid = (br_tid / tot_tid_global * 100.0) if tot_tid_global > 0 else 0.0
    mom_text = f"{abs(branch_row.MoM):.1f}% {branch_row.Arrow}"

    # 5-Metric Executive Strip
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

    # Top 10 TIDs Table (Full Width, Untruncated Locations, Multi-Visit SLM)
    st.markdown(
        f"<div class='section-title'>Top Problem Terminal IDs — {_esc(branch_name)} (Top {len(top_tids)})</div>",
        unsafe_allow_html=True,
    )

    meta_per_tid = df_branch_m3.drop_duplicates(subset=["TID"]).set_index("TID")
    rows_html = []

    for rank, (tid, freq) in enumerate(top_tids.items(), start=1):
        lok = str(meta_per_tid.at[tid, "LOKASI"]) if tid in meta_per_tid.index else "-"
        merk = str(meta_per_tid.at[tid, "MERK"]) if tid in meta_per_tid.index else "-"

        # Top 2 Problem Details from V2 DB
        details = df_branch_m3.loc[df_branch_m3["TID"] == tid, "DETAIL_PROBLEM"]
        details = details[(details != "") & (details != "-")]
        if not details.empty:
            top_dets = details.value_counts().head(2)
            det_html = "<br>".join([f"• {_esc(k)} ({v}x)" for k, v in top_dets.items()])
        else:
            det_html = "<span style='color:#94A3B8;'>-</span>"

        # Up to 2 Most Recent SLM Visits (clean badges, no '-' badge)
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
