# ==============================================================================
# monthly_views.py
# Modular UI Renderers (100% English): Home, Category Dashboard, & Logistics
# Callback-Driven Sub-Navigation (Zero st.rerun()) + URL State Persistence
# ==============================================================================

import html
from datetime import datetime
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

from monthly_config import (
    ACTION_LABELS,
    BRI_LOGO_URL,
    CATEGORIES,
    COLORS,
    FOLLOWUP_LABEL_TRANSLATIONS,
)
from monthly_data import (
    build_branch_summary,
    calculate_mom,
    compute_metric_value,
    compute_tiering,
    get_latest_input,
    load_dashboard_inputs,
    load_followup_tables,
    load_logistic_range,
    load_logistic_sheet_blocks,
    load_slm_visit_map,
    save_dashboard_input,
)
from monthly_dialogs import show_branch_detail_modal


def _esc(val) -> str:
    return html.escape(str(val)) if pd.notna(val) else ""


def _translate_followup_label(raw_text) -> str:
    txt = str(raw_text).strip() if pd.notna(raw_text) else ""
    key = txt.lower()
    return FOLLOWUP_LABEL_TRANSLATIONS.get(key, txt)


def _get_qp(key: str, default: str = "") -> str:
    try:
        val = st.query_params.get(key, default)
        if isinstance(val, list):
            return str(val[0]) if val else default
        return str(val) if val is not None else default
    except Exception:
        return default


def _set_tab_state(state_key: str, value: str, qp_key: str = ""):
    st.session_state[state_key] = value
    if qp_key:
        try:
            st.query_params[qp_key] = value
        except Exception:
            pass


def _render_button_tabs(
    options: list,
    state_key: str,
    qp_key: str = "",
    widths: list | None = None,
) -> str:
    """Callback-driven tab bar (zero st.rerun(), immune to double-rerun drops)."""
    if state_key not in st.session_state or st.session_state[state_key] not in options:
        qp_val = _get_qp(qp_key, options[0]) if qp_key else options[0]
        st.session_state[state_key] = qp_val if qp_val in options else options[0]

    current_val = st.session_state[state_key]
    col_spec = widths if widths else [1] * len(options)
    cols = st.columns(col_spec, gap="small")

    for idx, opt in enumerate(options):
        with cols[idx]:
            btn_type = "primary" if current_val == opt else "secondary"
            st.button(
                opt,
                key=f"{state_key}_btn_{idx}",
                type=btn_type,
                use_container_width=True,
                on_click=_set_tab_state,
                args=(state_key, opt, qp_key),
            )
    return current_val


# ==========================================
# 1. VIEW: HOME (EXECUTIVE SUMMARY)
# ==========================================
def render_home(df_master: pd.DataFrame, m1: pd.Period, m2: pd.Period, m3: pd.Period, asset_pops: dict):
    df_m1 = df_master[df_master["Periode"] == m1]
    df_m2 = df_master[df_master["Periode"] == m2]
    df_m3 = df_master[df_master["Periode"] == m3]

    cols = st.columns(4, gap="medium")
    trend_records = []

    for col, (kat_name, cfg) in zip(cols, CATEGORIES.items()):
        key = cfg["exact_key"]
        method = cfg["calc_method"]
        pop_info = asset_pops.get(cfg["pop_key"], {"total": 0, "by_branch": {}})
        cat_fleet = int(pop_info["total"])

        s1 = df_m1[df_m1["KATEGORI_KEY"] == key]
        s2 = df_m2[df_m2["KATEGORI_KEY"] == key]
        s3 = df_m3[df_m3["KATEGORI_KEY"] == key]

        v1 = compute_metric_value(s1, method)
        v2 = compute_metric_value(s2, method)
        v3 = compute_metric_value(s3, method)

        mom, mom_col, mom_arr = calculate_mom(v3, v2)
        unit_m3 = int(s3["TID"].nunique()) if not s3.empty else 0
        pct_fleet = (unit_m3 / cat_fleet * 100.0) if cat_fleet > 0 else 0.0

        trend_records.append({"Category": kat_name, "M1": v1, "M2": v2, "M3": v3})

        with col:
            kpi_html = (
                f"<div class='kpi-card'>"
                f"<div class='kpi-title'>{_esc(kat_name)} Incidents</div>"
                f"<div class='kpi-val'>{v3:,}</div>"
                f"<div class='kpi-mom' style='color:{mom_col};'>{mom_arr} {abs(mom):.1f}% vs {m2.strftime('%b')}</div>"
                f"<div class='kpi-sub'>{unit_m3} Affected ATMs ({pct_fleet:.1f}% of {cat_fleet} Fleet)</div>"
                f"<div class='kpi-fleet-tag'>{_esc(cfg['pop_label'])}</div>"
                f"</div>"
            )
            st.markdown(kpi_html, unsafe_allow_html=True)

    st.markdown(
        f"<div class='section-title'><span>3-Month Incident Trend ({m1.strftime('%b')} – {m3.strftime('%b %Y')})</span></div>",
        unsafe_allow_html=True,
    )
    df_trend = pd.DataFrame(trend_records)
    fig = go.Figure()
    bar_specs = [
        ("M1", m1.strftime("%B %Y"), "#94A3B8"),
        ("M2", m2.strftime("%B %Y"), "#00529B"),
        ("M3", m3.strftime("%B %Y"), "#F37021"),
    ]
    for col_key, label, color in bar_specs:
        fig.add_trace(go.Bar(
            name=label,
            x=df_trend["Category"],
            y=df_trend[col_key],
            text=df_trend[col_key],
            textposition="outside",
            textfont=dict(size=12, color="#0F172A", family="Segoe UI"),
            marker_color=color,
        ))

    max_y = max(df_trend[["M1", "M2", "M3"]].max().max(), 10)
    fig.update_layout(
        barmode="group",
        height=265,
        margin=dict(l=15, r=15, t=28, b=10),
        plot_bgcolor="white",
        paper_bgcolor="white",
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="center", x=0.5),
        yaxis=dict(showgrid=True, gridcolor="#EDF2F7", range=[0, max_y * 1.22]),
        xaxis=dict(tickfont=dict(size=12, color="#002B5C")),
    )
    st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})

    today_str = datetime.now().strftime("%A, %d %B %Y")
    fleet_ec = asset_pops["elastic_complain"]["total"]
    fleet_df = asset_pops["df_repeat"]["total"]
    fleet_out = asset_pops["out_flm"]["total"]

    banner_html = (
        f"<div class='exec-banner'>"
        f"<div class='exec-left'>"
        f"<div class='exec-title'>MONTHLY ATM PERFORMANCE REVIEW</div>"
        f"<div class='exec-sub'>ATM MONITORING & COMMAND CENTER DIVISION — PT KELOLA JASA ARTHA</div>"
        f"<div class='exec-meta'>"
        f"Review Period: <b>{m3.strftime('%B %Y')}</b> &nbsp;|&nbsp; Report Date: {today_str}<br>"
        f"Active Fleet Basis — Non-Warranty CRO: <b>{fleet_ec}</b> &nbsp;|&nbsp; "
        f"Non-Warranty CRO (Non-ECP): <b>{fleet_df}</b> &nbsp;|&nbsp; "
        f"All FLM Fleet: <b>{fleet_out}</b>"
        f"</div></div>"
        f"<div class='exec-logo'><img src='{BRI_LOGO_URL}' alt='BRI Logo'></div>"
        f"</div>"
    )
    st.markdown(banner_html, unsafe_allow_html=True)


# ==========================================
# 2. VIEW: CATEGORY DASHBOARD (BALANCED FULLSCREEN FIT)
# ==========================================
def render_category_dashboard(
    kat_name: str,
    df_master: pd.DataFrame,
    m1: pd.Period,
    m2: pd.Period,
    m3: pd.Period,
    m3_str: str,
    asset_pops: dict,
):
    cfg = CATEGORIES[kat_name]
    exact_key = cfg["exact_key"]
    calc_method = cfg["calc_method"]
    pop_label = cfg["pop_label"]
    pop_info = asset_pops.get(cfg["pop_key"], {"total": 0, "by_branch": {}})
    total_fleet = int(pop_info["total"])
    branch_asset_map = pop_info["by_branch"]

    df_kat = df_master[df_master["KATEGORI_KEY"] == exact_key]

    # True Lazy Load
    df_inputs = load_dashboard_inputs()
    slm_visit_map = load_slm_visit_map()
    df_followup = load_followup_tables().get(kat_name, pd.DataFrame()) if cfg["has_followup"] else pd.DataFrame()

    act_plan, q1, q2, q3, q4 = get_latest_input(df_inputs, m3_str, kat_name)

    df_m1 = df_kat[df_kat["Periode"] == m1]
    df_m2 = df_kat[df_kat["Periode"] == m2]
    df_m3 = df_kat[df_kat["Periode"] == m3]

    m1_all = compute_metric_value(df_m1, calc_method)
    m2_all = compute_metric_value(df_m2, calc_method)
    m3_all = compute_metric_value(df_m3, calc_method)

    t1_m1, t23_m1, t3_m1, tot_m1 = compute_tiering(df_m1, calc_method)
    t1_m2, t23_m2, t3_m2, tot_m2 = compute_tiering(df_m2, calc_method)
    t1_m3, t23_m3, t3_m3, tot_m3 = compute_tiering(df_m3, calc_method)

    mom_all, col_all, arr_all = calculate_mom(m3_all, m2_all)
    mom_t1, col_t1, arr_t1 = calculate_mom(t1_m3, t1_m2)
    mom_t23, col_t23, arr_t23 = calculate_mom(t23_m3, t23_m2)
    mom_t3, col_t3, arr_t3 = calculate_mom(t3_m3, t3_m2)
    mom_tot, col_tot, arr_tot = calculate_mom(tot_m3, tot_m2)

    tot_freq_global = m3_all
    tot_tid_global = int(df_m3["TID"].nunique()) if not df_m3.empty else 0

    col_left, col_right = st.columns([1, 1.15], gap="medium")

    # ------------------ LEFT COLUMN ------------------
    with col_left:
        left_tables_html = (
            f"<div class='section-title'>"
            f"<span>All {_esc(kat_name)} Overview</span>"
            f"<span class='pop-pill'>{_esc(pop_label)}</span>"
            f"</div>"
            f"<table class='bri-table'>"
            f"<tr><th>Total Fleet</th><th>{m1.strftime('%B')}</th><th>{m2.strftime('%B')}</th><th>{m3.strftime('%B')}</th><th>Δ MoM</th></tr>"
            f"<tr><td style='background-color:#F1F5F9;'><b>{total_fleet}</b></td>"
            f"<td>{m1_all:,}</td><td>{m2_all:,}</td><td><b>{m3_all:,}</b></td>"
            f"<td style='color:{col_all}; font-weight:700;'>{abs(mom_all):.2f}% {arr_all}</td></tr>"
            f"</table>"
            f"<div class='section-title'><span>{_esc(kat_name)} Unit Tiering</span></div>"
            f"<table class='bri-table'>"
            f"<tr><th>Tiering</th><th>{m1.strftime('%B')}</th><th>{m2.strftime('%B')}</th><th>{m3.strftime('%B')}</th><th>Δ MoM</th></tr>"
            f"<tr><td style='background-color:#F1F5F9;'><b>1 Time</b></td><td>{t1_m1}</td><td>{t1_m2}</td><td>{t1_m3}</td>"
            f"<td style='color:{col_t1}; font-weight:700;'>{abs(mom_t1):.2f}% {arr_t1}</td></tr>"
            f"<tr><td style='background-color:#F1F5F9;'><b>2–3 Times</b></td><td>{t23_m1}</td><td>{t23_m2}</td><td>{t23_m3}</td>"
            f"<td style='color:{col_t23}; font-weight:700;'>{abs(mom_t23):.2f}% {arr_t23}</td></tr>"
            f"<tr><td style='background-color:#F1F5F9;'><b>&gt; 3 Times</b></td>"
            f"<td style='color:{COLORS['red']}; font-weight:700;'>{t3_m1}</td>"
            f"<td style='color:{COLORS['red']}; font-weight:700;'>{t3_m2}</td>"
            f"<td style='color:{COLORS['red']}; font-weight:700;'>{t3_m3}</td>"
            f"<td style='color:{col_t3}; font-weight:700;'>{abs(mom_t3):.2f}% {arr_t3}</td></tr>"
            f"<tr class='row-highlight'><td>Total Units</td><td>{tot_m1}</td><td>{tot_m2}</td><td>{tot_m3}</td>"
            f"<td style='color:{col_tot};'>{abs(mom_tot):.2f}% {arr_tot}</td></tr>"
            f"</table>"
        )
        st.markdown(left_tables_html, unsafe_allow_html=True)

        # Daily Follow-up
        if not df_followup.empty and len(df_followup) > 1:
            data_fu = df_followup.iloc[1:].reset_index(drop=True)
            n_fu = len(data_fu)
            rows_fu = ""

            if calc_method == "complain":
                pct_merged = (
                    n_fu > 1
                    and all(str(data_fu.iloc[k, 3]).strip() == "" for k in range(1, n_fu))
                    and all(str(data_fu.iloc[k, 4]).strip() == "" for k in range(1, n_fu))
                )
                for idx in range(n_fu):
                    r = data_fu.iloc[idx]
                    lbl_en = _translate_followup_label(r.iloc[0])
                    base_cells = (
                        f"<td style='text-align:left; padding-left:10px;'>{_esc(lbl_en)}</td>"
                        f"<td>{_esc(r.iloc[1])}</td>"
                        f"<td>{_esc(r.iloc[2])}</td>"
                    )
                    if pct_merged:
                        if idx == 0:
                            pct_cells = (
                                f"<td rowspan='{n_fu}' style='text-align:center; vertical-align:middle; color:#002B5C; font-weight:800; font-size:13px; background-color:#F8FAFC;'>{_esc(r.iloc[3])}</td>"
                                f"<td rowspan='{n_fu}' style='text-align:center; vertical-align:middle; color:#002B5C; font-weight:800; font-size:13px; background-color:#F8FAFC;'>{_esc(r.iloc[4])}</td>"
                            )
                        else:
                            pct_cells = ""
                    else:
                        pct_cells = (
                            f"<td style='text-align:center; vertical-align:middle; color:#002B5C; font-weight:700;'>{_esc(r.iloc[3])}</td>"
                            f"<td style='text-align:center; vertical-align:middle; color:#002B5C; font-weight:700;'>{_esc(r.iloc[4])}</td>"
                        )
                    rows_fu += f"<tr>{base_cells}{pct_cells}</tr>"

                st.markdown(
                    f"<div class='section-title'><span>{_esc(kat_name)} Daily Follow-up</span></div>"
                    f"<table class='bri-table'>"
                    f"<tr><th>STATUS</th><th>{m2.strftime('%b')}</th><th>{m3.strftime('%b')}</th>"
                    f"<th>% {m2.strftime('%b')}</th><th>% {m3.strftime('%b')}</th></tr>"
                    f"{rows_fu}</table>",
                    unsafe_allow_html=True,
                )
            else:
                for idx in range(n_fu):
                    r = data_fu.iloc[idx]
                    lbl_en = _translate_followup_label(r.iloc[0])
                    rows_fu += (
                        f"<tr><td style='text-align:left; padding-left:10px;'>{_esc(lbl_en)}</td>"
                        f"<td>{_esc(r.iloc[1])}</td><td>{_esc(r.iloc[2])}</td><td>{_esc(r.iloc[3])}</td>"
                        f"<td style='text-align:center; vertical-align:middle; color:#002B5C; font-weight:700;'>{_esc(r.iloc[4])}</td></tr>"
                    )
                st.markdown(
                    f"<div class='section-title'><span>{_esc(kat_name)} Daily Follow-up</span></div>"
                    f"<table class='bri-table'>"
                    f"<tr><th>STATUS</th><th>Pending</th><th>Done</th><th>Total</th><th>% Follow-up</th></tr>"
                    f"{rows_fu}</table>",
                    unsafe_allow_html=True,
                )

        # Action Plan Box
        safe_plan = _esc(act_plan) if act_plan.strip() else "&nbsp;"
        st.markdown(
            f"<div class='section-title'><span>Action Plan</span></div>"
            f"<div class='action-box'>{safe_plan}</div>",
            unsafe_allow_html=True,
        )

    # ------------------ RIGHT COLUMN ------------------
    with col_right:
        summary_tl_html = (
            f"<div class='section-title'><span>{_esc(kat_name)} Follow-up Summary</span></div>"
            f"<table class='bri-table'>"
            f"<tr><th style='width:25%;'>QTY</th><th>ACTION</th></tr>"
            f"<tr><td><b>{q1 if q1 else '-'}</b></td><td style='text-align:left; padding-left:14px;'>{ACTION_LABELS[0]}</td></tr>"
            f"<tr><td><b>{q2 if q2 else '-'}</b></td><td style='text-align:left; padding-left:14px;'>{ACTION_LABELS[1]}</td></tr>"
            f"<tr><td><b>{q3 if q3 else '-'}</b></td><td style='text-align:left; padding-left:14px;'>{ACTION_LABELS[2]}</td></tr>"
            f"<tr><td><b>{q4 if q4 else '-'}</b></td><td style='text-align:left; padding-left:14px;'>{ACTION_LABELS[3]}</td></tr>"
            f"</table>"
        )
        st.markdown(summary_tl_html, unsafe_allow_html=True)

        with st.expander(f"✏️ Update Action Plan & Summary ({m3_str} — {kat_name})"):
            with st.form(key=f"form_{kat_name}"):
                new_act = st.text_area("Next Month Action Plan:", value=act_plan, height=90)
                ca, cb = st.columns(2)
                new_q1 = ca.number_input(ACTION_LABELS[0], value=q1, min_value=0, step=1)
                new_q2 = cb.number_input(ACTION_LABELS[1], value=q2, min_value=0, step=1)
                new_q3 = ca.number_input(ACTION_LABELS[2], value=q3, min_value=0, step=1)
                new_q4 = cb.number_input(ACTION_LABELS[3], value=q4, min_value=0, step=1)

                if st.form_submit_button("Save to Database", type="primary", use_container_width=True):
                    ok, msg = save_dashboard_input(m3_str, kat_name, new_act, new_q1, new_q2, new_q3, new_q4)
                    if ok:
                        st.success(msg)
                        st.rerun()
                    else:
                        st.error(msg)

        # --- TOP 5 BRANCHES ---
        df_branches = build_branch_summary(df_kat, m1, m2, m3, branch_asset_map, calc_method)
        if not df_branches.empty:
            df_top5 = df_branches.head(5)
            y_max = max(int(df_top5["M2"].max()), int(df_top5["M3"].max()), 5)

            pos_m2 = []
            pos_m3 = []
            for v2, v3 in zip(df_top5["M2"], df_top5["M3"]):
                if v3 >= v2:
                    pos_m3.append("top center")
                    pos_m2.append("bottom center")
                else:
                    pos_m2.append("top center")
                    pos_m3.append("bottom center")

            st.markdown(
                f"<div class='section-title'><span>{_esc(kat_name)} Trend — Top 5 Branches</span></div>",
                unsafe_allow_html=True,
            )
            fig = go.Figure()
            fig.add_trace(go.Scatter(
                x=df_top5["CABANG"], y=df_top5["M2"],
                mode="lines+markers+text", name=m2.strftime("%B"),
                text=df_top5["M2"], textposition=pos_m2,
                textfont=dict(color=COLORS["blue"], size=11.5, family="Arial Black"),
                line=dict(color=COLORS["blue"], width=3),
                marker=dict(size=6.5), cliponaxis=False,
            ))
            fig.add_trace(go.Scatter(
                x=df_top5["CABANG"], y=df_top5["M3"],
                mode="lines+markers+text", name=m3.strftime("%B"),
                text=df_top5["M3"], textposition=pos_m3,
                textfont=dict(color=COLORS["red"], size=11.5, family="Arial Black"),
                line=dict(color=COLORS["red"], width=3),
                marker=dict(size=6.5), cliponaxis=False,
            ))
            fig.update_layout(
                height=215,
                margin=dict(l=10, r=10, t=26, b=10),
                plot_bgcolor="white",
                paper_bgcolor="white",
                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="center", x=0.5, font=dict(size=11)),
                xaxis=dict(showgrid=True, gridcolor="#EDF2F7", tickfont=dict(size=11)),
                yaxis=dict(showgrid=True, gridcolor="#EDF2F7", tickfont=dict(size=11), range=[0, y_max * 1.25]),
            )
            st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})

            rows_top5_list = []
            for row in df_top5.itertuples(index=False):
                rows_top5_list.append(
                    f"<tr>"
                    f"<td>{row.TOTAL_ATM}</td>"
                    f"<td style='text-align:left; padding-left:12px; font-weight:700; color:#002B5C;'>{_esc(row.CABANG)}</td>"
                    f"<td>{row.M1}</td>"
                    f"<td>{row.M2}</td>"
                    f"<td><b>{row.M3}</b></td>"
                    f"<td style='color:{row.Color}; font-weight:700;'>{abs(row.MoM):.1f}% {row.Arrow}</td>"
                    f"</tr>"
                )

            table_top5_html = (
                f"<table class='bri-table'>"
                f"<tr>"
                f"<th style='width:12%;'>FLEET</th>"
                f"<th style='width:34%;'>BRANCH</th>"
                f"<th style='width:12%;'>{m1.strftime('%b')}</th>"
                f"<th style='width:12%;'>{m2.strftime('%b')}</th>"
                f"<th style='width:12%;'>{m3.strftime('%b')}</th>"
                f"<th style='width:18%;'>Δ MoM</th>"
                f"</tr>"
                f"{''.join(rows_top5_list)}"
                f"</table>"
            )
            st.markdown(table_top5_html, unsafe_allow_html=True)

            st.markdown(
                "<span class='inspect-hint'>🔍 Inspect Branch Top TIDs & SLM History:</span>",
                unsafe_allow_html=True,
            )
            btn_cols = st.columns(len(df_top5), gap="small")
            for b_col, row in zip(btn_cols, df_top5.itertuples(index=False)):
                with b_col:
                    if st.button(
                        row.CABANG,
                        key=f"modal_btn_{kat_name}_{m3_str}_{row.CABANG}",
                        type="secondary",
                        use_container_width=True,
                    ):
                        df_branch_m3 = df_m3[df_m3["CABANG"] == row.CABANG]
                        show_branch_detail_modal(
                            branch_name=row.CABANG,
                            kat_name=kat_name,
                            pop_label=pop_label,
                            m3_str=m3_str,
                            branch_row=row,
                            df_branch_m3=df_branch_m3,
                            tot_freq_global=tot_freq_global,
                            tot_tid_global=tot_tid_global,
                            calc_method=calc_method,
                            slm_visit_map=slm_visit_map,
                        )
        else:
            st.info(f"No branch data available for {kat_name} in this period.")


# ==========================================
# 3. VIEW: LOGISTIC DASHBOARD (CALLBACK SUB-TABS + SAFE WIDE RENDERER)
# ==========================================
def _render_simple_html_table(
    df: pd.DataFrame,
    title: str = "",
    left_first_col: bool = True,
    mode: str = "compact",
):
    """
    Renders clean HTML tables using df.to_numpy() (safe even if sheet has duplicate headers).
    mode: 'compact' (Cassette/Thermal/PM) | 'wide' (Sparepart 23 cols / SDM 17 cols) | 'normal'
    """
    if df.empty:
        st.warning(f"{title} data is currently empty or unavailable.")
        return
    if title:
        st.markdown(f"<div class='section-title'><span>{_esc(title)}</span></div>", unsafe_allow_html=True)

    headers = "".join([f"<th>{_esc(c)}</th>" for c in df.columns])
    body_rows = []
    for row_vals in df.to_numpy():
        cells = []
        for idx, val in enumerate(row_vals):
            if left_first_col and idx == 0:
                cells.append(f"<td style='text-align:left; padding-left:12px;'><b>{_esc(val)}</b></td>")
            else:
                cells.append(f"<td>{_esc(val)}</td>")
        body_rows.append(f"<tr>{''.join(cells)}</tr>")

    if mode == "compact":
        tbl_cls = "bri-table bri-table-compact"
    elif mode == "wide":
        tbl_cls = "bri-table bri-table-wide"
    else:
        tbl_cls = "bri-table"

    html_out = f"<div class='table-scroll-wrap'><table class='{tbl_cls}'><tr>{headers}</tr>{''.join(body_rows)}</table></div>"
    st.markdown(html_out, unsafe_allow_html=True)


def render_logistic_dashboard():
    st.markdown("<div class='section-title'><span>Logistics & Workforce Management</span></div>", unsafe_allow_html=True)

    sub_options = [
        "Cassette Stock",
        "Thermal Paper Stock",
        "Sparepart Inventory",
        "Technicians & Workforce",
        "Preventive Maintenance (PM)",
    ]
    sub_menu = _render_button_tabs(
        sub_options,
        state_key="logistic_sub_nav",
        qp_key="sub",
        widths=[1.1, 1.3, 1.3, 1.45, 1.75, 1.1],
    )

    if sub_menu == "Cassette Stock":
        with st.spinner("Loading Cassette Stock..."):
            df = load_logistic_range("Stock_Cassette", "A1:F10")
        _render_simple_html_table(df, "Cassette Stock by Branch", left_first_col=True, mode="compact")

    elif sub_menu == "Thermal Paper Stock":
        with st.spinner("Loading Thermal Paper Stock..."):
            df = load_logistic_range("Stock_Thermal", "A1:D10")
        _render_simple_html_table(df, "Thermal Paper Stock by Branch", left_first_col=True, mode="compact")

    elif sub_menu == "Sparepart Inventory":
        merk_choice = _render_button_tabs(
            ["HYOSUNG", "WINCOR", "NCR"],
            state_key="sparepart_merk_nav",
            qp_key="brand",
            widths=[0.95, 0.95, 0.95, 5.15],
        )
        with st.spinner(f"Loading Sparepart Inventory ({merk_choice})..."):
            blocks = load_logistic_sheet_blocks(
                "Stock_Sparepart",
                "A1:W32",
                {
                    "HYOSUNG": (0, 10, 23),
                    "WINCOR": (11, 21, 23),
                    "NCR": (22, 32, 17),
                },
            )
        _render_simple_html_table(
            blocks.get(merk_choice, pd.DataFrame()),
            f"Sparepart Inventory — {merk_choice}",
            left_first_col=True,
            mode="wide",
        )

    elif sub_menu == "Technicians & Workforce":
        with st.spinner("Loading Technicians & Workforce..."):
            df = load_logistic_range("Stock_SDM", "A1:Q10")
        _render_simple_html_table(df, "Technician & Workforce Allocation", left_first_col=True, mode="wide")

    elif sub_menu == "Preventive Maintenance (PM)":
        with st.spinner("Loading Preventive Maintenance..."):
            blocks = load_logistic_sheet_blocks(
                "Preventive_Maintenance",
                "A1:E9",
                {
                    "Machine PM": (0, 3, 5),
                    "Cassette PM": (5, 9, 5),
                },
            )
        c1, c2 = st.columns(2, gap="medium")
        with c1:
            _render_simple_html_table(blocks.get("Machine PM", pd.DataFrame()), "Machine PM", left_first_col=False, mode="compact")
        with c2:
            _render_simple_html_table(blocks.get("Cassette PM", pd.DataFrame()), "Cassette PM", left_first_col=False, mode="compact")
