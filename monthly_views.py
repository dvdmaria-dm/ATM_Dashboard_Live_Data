# ==============================================================================
# monthly_views.py
# Modular UI Renderers (100% English, Presentation-Sterile):
#   - Home: Executive Cockpit (Equal-Height Cards + Peak Brand & Branch Intensity)
#   - Category Tabs: Key Takeaway Strip, Brand Mix (/ATM), Watchlist, Inspect Branch
#   - Logistic Tab: Callback Sub-Tabs & Safe Wide Table Renderer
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
    compute_affected_units,
    compute_metric_value,
    compute_tiering,
    get_latest_input,
    load_dashboard_inputs,
    load_followup_tables,
    load_logistic_range,
    load_logistic_sheet_blocks,
    load_slm_visit_map,
)
from monthly_dialogs import (
    show_branch_detail_modal,
    show_chronic_watchlist_modal,
)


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


def _build_executive_highlight_html(
    kat_name: str,
    m2: pd.Period,
    m3: pd.Period,
    m2_all: int,
    m3_all: int,
    mom_all: float,
    col_all: str,
    t3_m3: int,
    df_branches: pd.DataFrame,
) -> str:
    m3_month = m3.strftime("%B")
    m2_month = m2.strftime("%b")

    if m3_all == 0:
        body = f"No <b>{_esc(kat_name)}</b> incidents recorded in <b>{_esc(m3_month)}</b>."
    else:
        if m2_all == 0:
            trend_phrase = (
                f"reached <b style='color:{COLORS['red']};'>{m3_all:,} incidents</b> "
                f"(up from 0 in {_esc(m2_month)})"
            )
        elif mom_all < 0:
            trend_phrase = (
                f"declined <b style='color:{col_all};'>{abs(mom_all):.2f}% MoM</b> "
                f"({m3_all:,} vs {m2_all:,} in {_esc(m2_month)})"
            )
        elif mom_all > 0:
            trend_phrase = (
                f"increased <b style='color:{col_all};'>{abs(mom_all):.2f}% MoM</b> "
                f"({m3_all:,} vs {m2_all:,} in {_esc(m2_month)})"
            )
        else:
            trend_phrase = f"remained unchanged MoM ({m3_all:,} incidents)"

        lead_phrase = ""
        if not df_branches.empty and int(df_branches.iloc[0]["M3"]) > 0:
            top_row = df_branches.iloc[0]
            br_name = str(top_row["CABANG"])
            br_m3 = int(top_row["M3"])
            br_share = (br_m3 / m3_all * 100.0) if m3_all > 0 else 0.0
            br_mom = float(top_row["MoM"])
            br_sign = "+" if br_mom > 0 else ("-" if br_mom < 0 else "")
            br_col = str(top_row["Color"])
            lead_phrase = (
                f", led by <b style='color:#002B5C;'>{_esc(br_name)}</b> "
                f"({br_m3:,} incidents, {br_share:.1f}% national share, "
                f"<b style='color:{br_col};'>{br_sign}{abs(br_mom):.1f}% MoM</b>)"
            )

        if t3_m3 > 0:
            unit_word = "ATM" if t3_m3 == 1 else "ATMs"
            chronic_phrase = (
                f", with <b style='color:{COLORS['red']};'>{t3_m3} chronic {unit_word} (&gt;3x)</b> "
                f"requiring priority SLM review."
            )
        else:
            chronic_phrase = ", with <b style='color:#059669;'>0 chronic ATMs (&gt;3x)</b>."

        body = f"{_esc(m3_month)} <b>{_esc(kat_name)}</b> {trend_phrase}{lead_phrase}{chronic_phrase}"

    return (
        f"<div class='exec-highlight-strip'>"
        f"<span class='exec-strip-badge'>KEY TAKEAWAY</span>"
        f"<span>{body}</span>"
        f"</div>"
    )


def _build_brand_bar_html(df_m3: pd.DataFrame, brand_asset_map: dict | None = None) -> str:
    if df_m3.empty:
        return ""

    if "_IS_REAL_TID" in df_m3.columns:
        df_real = df_m3[df_m3["_IS_REAL_TID"] & (df_m3["TID"] != "")]
    else:
        df_real = df_m3[df_m3["TID"] != ""]
    if df_real.empty:
        return ""

    d = df_real.copy()
    d["MERK_CLEAN"] = (
        d["MERK"].fillna("OTHER").astype(str).str.strip().str.upper().replace({"": "OTHER", "-": "OTHER"})
    )
    if "_VAL" in d.columns:
        vc = d.groupby("MERK_CLEAN")["_VAL"].sum()
    else:
        vc = d["MERK_CLEAN"].value_counts()

    vc = vc[vc > 0].sort_values(ascending=False)
    total = int(vc.sum())
    if total <= 0:
        return ""

    brand_asset_map = brand_asset_map or {}
    ratios = {}
    for merk, cnt in vc.items():
        fleet_cnt = int(brand_asset_map.get(merk, 0))
        if fleet_cnt > 0:
            ratios[merk] = cnt / fleet_cnt
    max_ratio = max(ratios.values()) if len(ratios) >= 2 else None

    brand_palette = {
        "WINCOR": "#00529B",
        "HYOSUNG": "#F37021",
        "NCR": "#0D9488",
        "DIEBOLD": "#6366F1",
        "DN": "#0284C7",
    }
    fallback_colors = ["#64748B", "#94A3B8", "#475569"]

    legend_items = []
    segments = []
    fb_idx = 0
    for merk, cnt in vc.items():
        pct = cnt / total * 100.0
        color = brand_palette.get(merk)
        if not color:
            color = fallback_colors[fb_idx % len(fallback_colors)]
            fb_idx += 1

        if merk in ratios:
            fleet_cnt = int(brand_asset_map.get(merk, 0))
            ratio_val = ratios[merk]
            r_cls = "brand-ratio-high" if (max_ratio is not None and ratio_val == max_ratio and ratio_val > 0) else "brand-ratio"
            detail_html = f"({int(cnt):,} &middot; <span class='{r_cls}'>{ratio_val:.2f}/ATM</span>)"
            tooltip = f"{merk}: {int(cnt):,} incidents across {fleet_cnt} ATMs ({ratio_val:.2f} incidents/ATM)"
        else:
            detail_html = f"({int(cnt):,})"
            tooltip = f"{merk}: {int(cnt):,} incidents"

        legend_items.append(
            f"<span class='brand-item' title='{_esc(tooltip)}'>"
            f"<span class='brand-dot' style='background-color:{color};'></span>"
            f"{_esc(merk)} <b>{pct:.1f}%</b> {detail_html}"
            f"</span>"
        )
        segments.append(
            f"<div class='brand-seg' style='width:{pct:.2f}%; background-color:{color};' title='{_esc(tooltip)}'></div>"
        )

    return (
        f"<div class='brand-bar-card'>"
        f"<div class='brand-bar-top'>"
        f"<span class='brand-bar-lbl'>Machine Brand Mix</span>"
        f"<div class='brand-legend'>{''.join(legend_items)}</div>"
        f"</div>"
        f"<div class='brand-track'>{''.join(segments)}</div>"
        f"</div>"
    )


def _build_home_brand_snapshot_html(
    df_m3: pd.DataFrame,
    brand_hotspots: list,
    branch_hotspots: list,
) -> str:
    """Renders National Brand Volume Mix + Peak Brand Intensity + Peak Branch Intensity."""
    cat_keys = {cfg["exact_key"] for cfg in CATEGORIES.values()}
    df_scope = df_m3[df_m3["KATEGORI_KEY"].isin(cat_keys)]

    if "_IS_REAL_TID" in df_scope.columns:
        df_real = df_scope[df_scope["_IS_REAL_TID"] & (df_scope["TID"] != "")]
    else:
        df_real = df_scope[df_scope["TID"] != ""]

    if df_real.empty:
        return ""

    d = df_real.copy()
    d["MERK_CLEAN"] = (
        d["MERK"].fillna("OTHER").astype(str).str.strip().str.upper().replace({"": "OTHER", "-": "OTHER"})
    )
    if "_VAL" in d.columns:
        vc = d.groupby("MERK_CLEAN")["_VAL"].sum()
    else:
        vc = d["MERK_CLEAN"].value_counts()

    vc = vc[vc > 0].sort_values(ascending=False)
    total = int(vc.sum())
    if total <= 0:
        return ""

    brand_palette = {
        "WINCOR": "#00529B",
        "HYOSUNG": "#F37021",
        "NCR": "#0D9488",
        "DIEBOLD": "#6366F1",
        "DN": "#0284C7",
    }
    fallback_colors = ["#64748B", "#94A3B8", "#475569"]

    legend_items = []
    segments = []
    fb_idx = 0
    for merk, cnt in vc.items():
        pct = cnt / total * 100.0
        color = brand_palette.get(merk)
        if not color:
            color = fallback_colors[fb_idx % len(fallback_colors)]
            fb_idx += 1
        legend_items.append(
            f"<span class='brand-item'>"
            f"<span class='brand-dot' style='background-color:{color};'></span>"
            f"{_esc(merk)} <b>{pct:.1f}%</b> ({int(cnt):,})"
            f"</span>"
        )
        segments.append(
            f"<div class='brand-seg' style='width:{pct:.2f}%; background-color:{color};'></div>"
        )

    insight_rows = []
    if brand_hotspots:
        top_brand_spots = sorted(brand_hotspots, key=lambda x: x["rate"], reverse=True)[:2]
        brand_items = []
        for s in top_brand_spots:
            tip = f"{s['merk']} ({s['category']}): {s['count']:,} incidents across {s['fleet']} ATMs"
            brand_items.append(
                f"<span class='insight-spot-item' title='{_esc(tip)}'>"
                f"<b style='color:#B91C1C;'>{_esc(s['merk'])} {s['rate']:.2f}/ATM</b> "
                f"<span style='color:#475569;'>({_esc(s['category'])})</span>"
                f"</span>"
            )
        insight_rows.append(
            f"<div class='cockpit-insight-row'>"
            f"<b style='color:#002B5C;'>Peak Brand Intensity:</b> &nbsp;{' &nbsp;&middot;&nbsp; '.join(brand_items)}"
            f"</div>"
        )

    if branch_hotspots:
        top_branch_spots = sorted(branch_hotspots, key=lambda x: x["rate"], reverse=True)[:2]
        branch_items = []
        for b in top_branch_spots:
            tip = f"{b['branch']} ({b['category']}): {b['count']:,} incidents across {b['fleet']} ATMs"
            branch_items.append(
                f"<span class='insight-spot-item' title='{_esc(tip)}'>"
                f"<b style='color:#C2410C;'>{_esc(b['branch'])} {b['rate']:.2f}/ATM</b> "
                f"<span style='color:#475569;'>({_esc(b['category'])})</span>"
                f"</span>"
            )
        insight_rows.append(
            f"<div class='cockpit-insight-row'>"
            f"<b style='color:#002B5C;'>Peak Branch Intensity:</b> &nbsp;{' &nbsp;&middot;&nbsp; '.join(branch_items)}"
            f"</div>"
        )

    insights_html = (
        f"<div class='cockpit-insights-wrap'>{''.join(insight_rows)}</div>"
        if insight_rows else ""
    )

    return (
        f"<div class='cockpit-brand-box'>"
        f"<div class='brand-bar-top'>"
        f"<span class='brand-bar-lbl'>National Brand Volume (All 4 Categories)</span>"
        f"<div class='brand-legend'>{''.join(legend_items)}</div>"
        f"</div>"
        f"<div class='brand-track'>{''.join(segments)}</div>"
        f"{insights_html}"
        f"</div>"
    )


# ==========================================
# 1. VIEW: HOME (OPTION 2A — POLISHED EXECUTIVE COCKPIT)
# ==========================================
def render_home(df_master: pd.DataFrame, m1: pd.Period, m2: pd.Period, m3: pd.Period, asset_pops: dict):
    df_m1 = df_master[df_master["Periode"] == m1]
    df_m2 = df_master[df_master["Periode"] == m2]
    df_m3 = df_master[df_master["Periode"] == m3]

    cols = st.columns(4, gap="medium")
    trend_records = []
    focus_rows = []
    brand_hotspots = []
    branch_hotspots = []

    for col, (kat_name, cfg) in zip(cols, CATEGORIES.items()):
        key = cfg["exact_key"]
        method = cfg["calc_method"]
        pop_info = asset_pops.get(cfg["pop_key"], {"total": 0, "by_branch": {}, "by_brand": {}})
        cat_fleet = int(pop_info["total"])
        branch_map = pop_info.get("by_branch", {})
        brand_map = pop_info.get("by_brand", {})
        fleet_label = "All FLM Fleet (Non-ECP)" if cfg["pop_key"] == "out_flm" else cfg["pop_label"]

        df_kat = df_master[df_master["KATEGORI_KEY"] == key]
        s1 = df_m1[df_m1["KATEGORI_KEY"] == key]
        s2 = df_m2[df_m2["KATEGORI_KEY"] == key]
        s3 = df_m3[df_m3["KATEGORI_KEY"] == key]

        v1 = compute_metric_value(s1, method)
        v2 = compute_metric_value(s2, method)
        v3 = compute_metric_value(s3, method)

        mom, mom_col, mom_arr = calculate_mom(v3, v2)
        _, _, t3_m3, unit_m3 = compute_tiering(s3, method)
        pct_fleet = (unit_m3 / cat_fleet * 100.0) if cat_fleet > 0 else 0.0
        rate_atm = (v3 / cat_fleet) if cat_fleet > 0 else 0.0

        chronic_cls = "kpi-chip-chronic" if t3_m3 > 0 else "kpi-chip-ok"
        chronic_txt = f"&gt;3x: {t3_m3} ATMs"

        trend_records.append({"Category": kat_name, "M1": v1, "M2": v2, "M3": v3})

        # Compute Branch Summary for Top #1 Volume & Peak Branch Intensity (all branches)
        df_br = build_branch_summary(df_kat, m1, m2, m3, branch_map, method)
        if not df_br.empty:
            for br_r in df_br.itertuples(index=False):
                if br_r.TOTAL_ATM > 0 and br_r.M3 > 0:
                    branch_hotspots.append({
                        "category": kat_name,
                        "branch": str(br_r.CABANG),
                        "rate": float(br_r.M3) / int(br_r.TOTAL_ATM),
                        "count": int(br_r.M3),
                        "fleet": int(br_r.TOTAL_ATM),
                    })

        if not df_br.empty and int(df_br.iloc[0]["M3"]) > 0:
            top_r = df_br.iloc[0]
            br_m3 = int(top_r["M3"])
            br_fleet = int(top_r["TOTAL_ATM"])
            br_rate = (br_m3 / br_fleet) if br_fleet > 0 else 0.0
            br_share = (br_m3 / v3 * 100.0) if v3 > 0 else 0.0
            focus_rows.append({
                "category": kat_name,
                "branch": str(top_r["CABANG"]),
                "m3": br_m3,
                "share": br_share,
                "rate": br_rate,
                "has_fleet": br_fleet > 0,
                "mom": float(top_r["MoM"]),
                "color": str(top_r["Color"]),
                "arrow": str(top_r["Arrow"]),
            })
        else:
            focus_rows.append({
                "category": kat_name,
                "branch": "-",
                "m3": 0,
                "share": 0.0,
                "rate": 0.0,
                "has_fleet": False,
                "mom": 0.0,
                "color": COLORS["slate"],
                "arrow": "-",
            })

        # Apple-to-apple Peak Brand Rate/ATM tracker
        if not s3.empty and brand_map:
            s3_real = s3[s3["_IS_REAL_TID"] & (s3["TID"] != "")] if "_IS_REAL_TID" in s3.columns else s3[s3["TID"] != ""]
            if not s3_real.empty:
                m_ser = s3_real["MERK"].fillna("OTHER").astype(str).str.strip().str.upper().replace({"": "OTHER", "-": "OTHER"})
                if "_VAL" in s3_real.columns:
                    b_vc = s3_real.groupby(m_ser)["_VAL"].sum()
                else:
                    b_vc = m_ser.value_counts()
                for mk, mk_cnt in b_vc.items():
                    mk_fleet = int(brand_map.get(mk, 0))
                    if mk_fleet > 0 and mk_cnt > 0:
                        brand_hotspots.append({
                            "category": kat_name,
                            "merk": mk,
                            "rate": float(mk_cnt) / mk_fleet,
                            "count": int(mk_cnt),
                            "fleet": mk_fleet,
                        })

        with col:
            kpi_html = (
                f"<div class='kpi-card'>"
                f"<div class='kpi-title'>{_esc(kat_name)} Incidents</div>"
                f"<div class='kpi-val'>{v3:,}</div>"
                f"<div class='kpi-mom' style='color:{mom_col};'>{mom_arr} {abs(mom):.1f}% vs {m2.strftime('%b')}</div>"
                f"<div class='kpi-sub'>{unit_m3} Affected ATMs ({pct_fleet:.1f}% of {cat_fleet})</div>"
                f"<div class='kpi-metrics-strip'>"
                f"<span class='kpi-chip-rate'>{rate_atm:.2f} / ATM</span>"
                f"<span class='{chronic_cls}'>{chronic_txt}</span>"
                f"</div>"
                f"<div class='kpi-fleet-tag'>{_esc(fleet_label)}</div>"
                f"</div>"
            )
            st.markdown(kpi_html, unsafe_allow_html=True)

    # --- ROW 2: SPLIT EXECUTIVE COCKPIT (58% LEFT CHART : 42% RIGHT FOCUS — FLUSH ALIGNED) ---
    col_chart, col_focus = st.columns([1.35, 1.0], gap="medium")

    with col_chart:
        with st.container(border=True):
            st.markdown(
                f"<div class='section-title'>"
                f"<span>3-Month Incident Trend</span>"
                f"<span class='pop-pill'>{m1.strftime('%b')} – {m3.strftime('%b %Y')}</span>"
                f"</div>",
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
                    textfont=dict(size=11.5, color="#0F172A", family="Segoe UI"),
                    marker_color=color,
                ))

            max_y = max(df_trend[["M1", "M2", "M3"]].max().max(), 10)
            fig.update_layout(
                barmode="group",
                height=260,
                margin=dict(l=10, r=10, t=26, b=8),
                plot_bgcolor="white",
                paper_bgcolor="white",
                legend=dict(orientation="h", yanchor="bottom", y=1.03, xanchor="center", x=0.5, font=dict(size=11)),
                yaxis=dict(showgrid=True, gridcolor="#EDF2F7", range=[0, max_y * 1.22], tickfont=dict(size=11)),
                xaxis=dict(tickfont=dict(size=11.5, color="#002B5C")),
            )
            st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})

    with col_focus:
        with st.container(border=True):
            st.markdown(
                f"<div class='section-title'>"
                f"<span>Executive Focus — {m3.strftime('%B %Y')}</span>"
                f"<span class='pop-pill'>Top Branch / Category</span>"
                f"</div>",
                unsafe_allow_html=True,
            )

            max_focus_rate = max((r["rate"] for r in focus_rows if r["has_fleet"]), default=0.0)
            focus_trs = []
            for r in focus_rows:
                if r["has_fleet"] and r["m3"] > 0:
                    r_cls = "rate-high" if (max_focus_rate > 0 and r["rate"] == max_focus_rate) else "rate-normal"
                    rate_html = f"<span class='{r_cls}'>{r['rate']:.2f}</span>"
                else:
                    rate_html = "-"

                m3_cell = (
                    f"<b>{r['m3']:,}</b> <span class='share-sub'>({r['share']:.0f}%)</span>"
                    if r["m3"] > 0 else "-"
                )
                mom_cell = f"{abs(r['mom']):.1f}% {r['arrow']}" if r["arrow"] != "-" else "-"

                focus_trs.append(
                    f"<tr>"
                    f"<td style='text-align:left; padding-left:9px; font-weight:700; color:#334155;'>{_esc(r['category'])}</td>"
                    f"<td style='text-align:left; padding-left:8px; font-weight:800; color:#002B5C;'>{_esc(r['branch'])}</td>"
                    f"<td>{m3_cell}</td>"
                    f"<td>{rate_html}</td>"
                    f"<td style='color:{r['color']}; font-weight:700;'>{mom_cell}</td>"
                    f"</tr>"
                )

            focus_table_html = (
                f"<table class='cockpit-table'>"
                f"<tr>"
                f"<th style='width:22%;'>CATEGORY</th>"
                f"<th style='width:25%;'>TOP BRANCH</th>"
                f"<th style='width:21%;'>{m3.strftime('%b').upper()}</th>"
                f"<th style='width:14%;'>RATE</th>"
                f"<th style='width:18%;'>Δ MoM</th>"
                f"</tr>"
                f"{''.join(focus_trs)}"
                f"</table>"
            )
            st.markdown(focus_table_html, unsafe_allow_html=True)

            brand_snapshot_html = _build_home_brand_snapshot_html(df_m3, brand_hotspots, branch_hotspots)
            if brand_snapshot_html:
                st.markdown(brand_snapshot_html, unsafe_allow_html=True)

    # --- ROW 3: COMPACT EXECUTIVE FOOTER BAR ---
    today_str = datetime.now().strftime("%A, %d %B %Y")
    fleet_ec = asset_pops["elastic_complain"]["total"]
    fleet_df = asset_pops["df_repeat"]["total"]
    fleet_out = asset_pops["out_flm"]["total"]

    footer_html = (
        f"<div class='exec-footer-bar'>"
        f"<div>"
        f"<div class='exec-footer-title'>MONTHLY ATM PERFORMANCE REVIEW &nbsp;&mdash;&nbsp; {m3.strftime('%B %Y').upper()}</div>"
        f"<div class='exec-footer-meta'>"
        f"Active Fleet Basis: <b>Non-Warranty CRO: {fleet_ec}</b> &nbsp;&middot;&nbsp; "
        f"<b>Non-Warranty CRO (Non-ECP): {fleet_df}</b> &nbsp;&middot;&nbsp; "
        f"<b>All FLM (Non-ECP): {fleet_out}</b> &nbsp;|&nbsp; Report Date: {today_str}"
        f"</div>"
        f"</div>"
        f"<div class='exec-footer-logo'><img src='{BRI_LOGO_URL}' alt='BRI Logo'></div>"
        f"</div>"
    )
    st.markdown(footer_html, unsafe_allow_html=True)


# ==========================================
# 2. VIEW: CATEGORY DASHBOARD (SYMMETRICAL & STERILE)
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
    pop_label = "All FLM Fleet (Non-ECP)" if cfg["pop_key"] == "out_flm" else cfg["pop_label"]
    pop_info = asset_pops.get(cfg["pop_key"], {"total": 0, "by_branch": {}, "by_brand": {}})
    total_fleet = int(pop_info["total"])
    branch_asset_map = pop_info.get("by_branch", {})
    brand_asset_map = pop_info.get("by_brand", {})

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
    tot_tid_global = compute_affected_units(df_m3, calc_method)

    df_branches = build_branch_summary(df_kat, m1, m2, m3, branch_asset_map, calc_method)

    # --- AUTO EXECUTIVE HIGHLIGHT STRIP ---
    st.markdown(
        _build_executive_highlight_html(
            kat_name, m2, m3, m2_all, m3_all, mom_all, col_all, t3_m3, df_branches
        ),
        unsafe_allow_html=True,
    )

    col_left, col_right = st.columns([1, 1.15], gap="medium")

    # ------------------ LEFT COLUMN ------------------
    with col_left:
        overview_html = (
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
        )
        st.markdown(overview_html, unsafe_allow_html=True)

        # Machine Brand Composition Bar (Volume % + Rate/ATM)
        brand_bar_html = _build_brand_bar_html(df_m3, brand_asset_map)
        if brand_bar_html:
            st.markdown(brand_bar_html, unsafe_allow_html=True)

        # Unit Tiering + National >3x Watchlist Pill
        th_c1, th_c2 = st.columns([2.5, 1.5], vertical_alignment="center", gap="small")
        with th_c1:
            st.markdown(
                f"<div class='section-title' style='margin:0;'><span>{_esc(kat_name)} Unit Tiering</span></div>",
                unsafe_allow_html=True,
            )
        with th_c2:
            if st.button(
                f"🔍 > 3x Watchlist ({t3_m3})",
                key=f"chronic_btn_{kat_name}_{m3_str}",
                type="secondary",
                use_container_width=True,
                disabled=(t3_m3 == 0),
            ):
                show_chronic_watchlist_modal(
                    kat_name=kat_name,
                    pop_label=pop_label,
                    m3_str=m3_str,
                    df_m3=df_m3,
                    tot_freq_global=tot_freq_global,
                    calc_method=calc_method,
                    slm_visit_map=slm_visit_map,
                    m3=m3,
                )

        tiering_html = (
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
        st.markdown(tiering_html, unsafe_allow_html=True)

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

        # --- TOP 5 BRANCHES + SYMMETRICAL INSPECT BRANCH PILL TRIGGER ---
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

            bh_c1, bh_c2 = st.columns([2.6, 1.4], vertical_alignment="center", gap="small")
            with bh_c1:
                st.markdown(
                    f"<div class='section-title' style='margin:0;'><span>{_esc(kat_name)} Trend — Top 5 Branches</span></div>",
                    unsafe_allow_html=True,
                )
            with bh_c2:
                if st.button(
                    f"🔍 Inspect Branch ({len(df_branches)})",
                    key=f"inspect_branch_btn_{kat_name}_{m3_str}",
                    type="secondary",
                    use_container_width=True,
                ):
                    show_branch_detail_modal(
                        kat_name=kat_name,
                        pop_label=pop_label,
                        m3_str=m3_str,
                        df_branches=df_branches,
                        df_m3=df_m3,
                        tot_freq_global=tot_freq_global,
                        tot_tid_global=tot_tid_global,
                        calc_method=calc_method,
                        slm_visit_map=slm_visit_map,
                        m3=m3,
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
                height=230,
                margin=dict(l=10, r=10, t=26, b=10),
                plot_bgcolor="white",
                paper_bgcolor="white",
                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="center", x=0.5, font=dict(size=11)),
                xaxis=dict(showgrid=True, gridcolor="#EDF2F7", tickfont=dict(size=11)),
                yaxis=dict(showgrid=True, gridcolor="#EDF2F7", tickfont=dict(size=11), range=[0, y_max * 1.25]),
            )
            st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})

            top5_rates = [
                (r.M3 / r.TOTAL_ATM) if r.TOTAL_ATM > 0 else 0.0
                for r in df_top5.itertuples(index=False)
            ]
            max_top5_rate = max(top5_rates) if top5_rates else 0.0

            rows_top5_list = []
            for row, r_val in zip(df_top5.itertuples(index=False), top5_rates):
                if row.TOTAL_ATM > 0:
                    r_cls = "rate-high" if (max_top5_rate > 0 and r_val == max_top5_rate) else "rate-normal"
                    rate_cell = f"<span class='{r_cls}'>{r_val:.2f}</span>"
                else:
                    rate_cell = "-"

                rows_top5_list.append(
                    f"<tr>"
                    f"<td>{row.TOTAL_ATM}</td>"
                    f"<td style='text-align:left; padding-left:12px; font-weight:700; color:#002B5C;'>{_esc(row.CABANG)}</td>"
                    f"<td>{row.M1}</td>"
                    f"<td>{row.M2}</td>"
                    f"<td><b>{row.M3}</b></td>"
                    f"<td>{rate_cell}</td>"
                    f"<td style='color:{row.Color}; font-weight:700;'>{abs(row.MoM):.1f}% {row.Arrow}</td>"
                    f"</tr>"
                )

            table_top5_html = (
                f"<table class='bri-table'>"
                f"<tr>"
                f"<th style='width:9%;'>FLEET</th>"
                f"<th style='width:29%;'>BRANCH</th>"
                f"<th style='width:10%;'>{m1.strftime('%b')}</th>"
                f"<th style='width:10%;'>{m2.strftime('%b')}</th>"
                f"<th style='width:10%;'>{m3.strftime('%b')}</th>"
                f"<th style='width:14%;'>RATE/ATM</th>"
                f"<th style='width:18%;'>Δ MoM</th>"
                f"</tr>"
                f"{''.join(rows_top5_list)}"
                f"</table>"
            )
            st.markdown(table_top5_html, unsafe_allow_html=True)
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
