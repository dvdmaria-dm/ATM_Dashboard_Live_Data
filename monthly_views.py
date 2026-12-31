# ==============================================================================
# monthly_views.py
# Komponen Rendering UI Modular: Home, Category Dashboard, & Logistic Dashboard
# ==============================================================================

import html
from datetime import datetime
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

from monthly_config import ACTION_LABELS, BRI_LOGO_URL, CATEGORIES, COLORS
from monthly_data import (
    build_branch_summary,
    calculate_mom,
    compute_metric_value,
    compute_tiering,
    get_latest_input,
    load_dashboard_inputs,
    load_followup_tables,
    load_logistic_csv,
    load_logistic_sheet_blocks,
    load_slm_visit_map,
    save_dashboard_input,
)


def _esc(val) -> str:
    return html.escape(str(val)) if pd.notna(val) else ""


# ==========================================
# 1. VIEW: HOME (EXECUTIVE SUMMARY)
# ==========================================
def render_home(df_master: pd.DataFrame, m1: pd.Period, m2: pd.Period, m3: pd.Period, total_fleet: int):
    df_m1 = df_master[df_master["Periode"] == m1]
    df_m2 = df_master[df_master["Periode"] == m2]
    df_m3 = df_master[df_master["Periode"] == m3]

    # --- 4 EXECUTIVE KPI CARDS ---
    cols = st.columns(4, gap="medium")
    trend_records = []

    for col, (kat_name, cfg) in zip(cols, CATEGORIES.items()):
        key = cfg["exact_key"]
        method = cfg["calc_method"]

        s1 = df_m1[df_m1["KATEGORI_KEY"] == key]
        s2 = df_m2[df_m2["KATEGORI_KEY"] == key]
        s3 = df_m3[df_m3["KATEGORI_KEY"] == key]

        v1 = compute_metric_value(s1, method)
        v2 = compute_metric_value(s2, method)
        v3 = compute_metric_value(s3, method)

        mom, mom_col, mom_arr = calculate_mom(v3, v2)
        unit_m3 = int(s3["TID"].nunique()) if not s3.empty else 0
        pct_fleet = (unit_m3 / total_fleet * 100.0) if total_fleet > 0 else 0.0

        trend_records.append({"Kategori": kat_name, "M1": v1, "M2": v2, "M3": v3})

        with col:
            st.markdown(f"""
            <div class="kpi-card">
                <div class="kpi-title">{kat_name} Problem</div>
                <div class="kpi-val">{v3:,}</div>
                <div class="kpi-mom" style="color: {mom_col};">{mom_arr} {abs(mom):.1f}% vs {m2.strftime('%b')}</div>
                <div class="kpi-sub">{unit_m3} Unit ATM ({pct_fleet:.1f}% dari {total_fleet} Populasi)</div>
            </div>
            """, unsafe_allow_html=True)

    # --- 3-MONTH EXECUTIVE TREND OVERVIEW ---
    st.markdown(
        f"<div class='section-title'>Tren Problem 3 Bulan Terakhir ({m1.strftime('%b')} – {m3.strftime('%b %Y')})</div>",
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
            x=df_trend["Kategori"],
            y=df_trend[col_key],
            text=df_trend[col_key],
            textposition="outside",
            textfont=dict(size=12, color="#0F172A", family="Segoe UI"),
            marker_color=color,
        ))

    max_y = max(df_trend[["M1", "M2", "M3"]].max().max(), 10)
    fig.update_layout(
        barmode="group",
        height=255,
        margin=dict(l=15, r=15, t=30, b=10),
        plot_bgcolor="white",
        paper_bgcolor="white",
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="center", x=0.5),
        yaxis=dict(showgrid=True, gridcolor="#EDF2F7", range=[0, max_y * 1.22]),
        xaxis=dict(tickfont=dict(size=12, color="#002B5C")),
    )
    st.plotly_chart(fig, use_container_width=True)

    # --- EXECUTIVE PRESENTATION COVER BANNER ---
    today_str = datetime.now().strftime("%A, %d %B %Y")
    st.markdown(f"""
    <div class="exec-banner">
        <div class="exec-left">
            <div class="exec-title">MONTHLY ATM PERFORMANCE REVIEW</div>
            <div class="exec-sub">ATM MONITORING & COMMAND CENTER DIVISION — PT KELOLA JASA ARTHA</div>
            <div class="exec-meta">
                Periode Review: <b>{m3.strftime('%B %Y')}</b> &nbsp;|&nbsp; Populasi Aktif Non Garansi CRO: <b>{total_fleet} ATM</b><br>
                Generated: {today_str}
            </div>
        </div>
        <div class="exec-logo">
            <img src="{BRI_LOGO_URL}" alt="Logo BRI">
        </div>
    </div>
    """, unsafe_allow_html=True)


# ==========================================
# 2. VIEW: CATEGORY DASHBOARD (ELASTIC / COMPLAIN / DF REPEAT / OUT FLM)
# ==========================================
def render_category_dashboard(
    kat_name: str,
    df_master: pd.DataFrame,
    m1: pd.Period,
    m2: pd.Period,
    m3: pd.Period,
    m3_str: str,
    total_fleet: int,
    branch_asset_map: dict,
):
    cfg = CATEGORIES[kat_name]
    exact_key = cfg["exact_key"]
    calc_method = cfg["calc_method"]

    # Filter KETAT berdasarkan exact_key (tidak akan pernah bocor ke DF Repeat Garansi)
    df_kat = df_master[df_master["KATEGORI_KEY"] == exact_key]

    # True Lazy Load: hanya dipanggil saat halaman kategori aktif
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

    # ------------------ KOLOM KIRI ------------------
    with col_left:
        st.markdown(f"""
        <div class="section-title">All {kat_name} Overview</div>
        <table class="bri-table">
            <tr>
                <th>TTL Asset</th>
                <th>{m1.strftime('%B')}</th>
                <th>{m2.strftime('%B')}</th>
                <th>{m3.strftime('%B')}</th>
                <th>Δ MoM</th>
            </tr>
            <tr>
                <td style="background-color:#F1F5F9;"><b>{total_fleet}</b></td>
                <td>{m1_all:,}</td>
                <td>{m2_all:,}</td>
                <td><b>{m3_all:,}</b></td>
                <td style="color:{col_all}; font-weight:700;">{abs(mom_all):.2f}% {arr_all}</td>
            </tr>
        </table>

        <div class="section-title">Tiering Unit {kat_name}</div>
        <table class="bri-table">
            <tr>
                <th>Tiering</th>
                <th>{m1.strftime('%B')}</th>
                <th>{m2.strftime('%B')}</th>
                <th>{m3.strftime('%B')}</th>
                <th>Δ MoM</th>
            </tr>
            <tr>
                <td style="background-color:#F1F5F9;"><b>1 kali</b></td>
                <td>{t1_m1}</td><td>{t1_m2}</td><td>{t1_m3}</td>
                <td style="color:{col_t1}; font-weight:700;">{abs(mom_t1):.2f}% {arr_t1}</td>
            </tr>
            <tr>
                <td style="background-color:#F1F5F9;"><b>2-3 kali</b></td>
                <td>{t23_m1}</td><td>{t23_m2}</td><td>{t23_m3}</td>
                <td style="color:{col_t23}; font-weight:700;">{abs(mom_t23):.2f}% {arr_t23}</td>
            </tr>
            <tr>
                <td style="background-color:#F1F5F9;"><b>> 3 kali</b></td>
                <td style="color:{COLORS['red']}; font-weight:700;">{t3_m1}</td>
                <td style="color:{COLORS['red']}; font-weight:700;">{t3_m2}</td>
                <td style="color:{COLORS['red']}; font-weight:700;">{t3_m3}</td>
                <td style="color:{col_t3}; font-weight:700;">{abs(mom_t3):.2f}% {arr_t3}</td>
            </tr>
            <tr class="row-highlight">
                <td>Total Unit</td>
                <td>{tot_m1}</td><td>{tot_m2}</td><td>{tot_m3}</td>
                <td style="color:{col_tot};">{abs(mom_tot):.2f}% {arr_tot}</td>
            </tr>
        </table>
        """, unsafe_allow_html=True)

        # Daily Follow-up (hanya muncul jika tabel ditemukan di Summary_Monitoring_Cash)
        if not df_followup.empty and len(df_followup) > 1:
            rows_fu = ""
            if calc_method == "complain":
                for i in range(1, len(df_followup)):
                    r = df_followup.iloc[i]
                    rows_fu += (
                        f"<tr><td style='text-align:left; padding-left:10px;'>{_esc(r.iloc[0])}</td>"
                        f"<td>{_esc(r.iloc[1])}</td><td>{_esc(r.iloc[2])}</td>"
                        f"<td style='color:#002B5C; font-weight:700;'>{_esc(r.iloc[3])}</td>"
                        f"<td style='color:#002B5C; font-weight:700;'>{_esc(r.iloc[4])}</td></tr>"
                    )
                st.markdown(
                    f"<div class='section-title'>{kat_name} Daily Follow-up</div>"
                    f"<table class='bri-table'><tr><th>STATUS</th><th>{m2.strftime('%b')}</th>"
                    f"<th>{m3.strftime('%b')}</th><th>% {m2.strftime('%b')}</th><th>% {m3.strftime('%b')}</th></tr>"
                    f"{rows_fu}</table>",
                    unsafe_allow_html=True,
                )
            else:
                for i in range(1, len(df_followup)):
                    r = df_followup.iloc[i]
                    rows_fu += (
                        f"<tr><td style='text-align:left; padding-left:10px;'>{_esc(r.iloc[0])}</td>"
                        f"<td>{_esc(r.iloc[1])}</td><td>{_esc(r.iloc[2])}</td><td>{_esc(r.iloc[3])}</td>"
                        f"<td style='color:#002B5C; font-weight:700;'>{_esc(r.iloc[4])}</td></tr>"
                    )
                st.markdown(
                    f"<div class='section-title'>{kat_name} Daily Follow-up</div>"
                    f"<table class='bri-table'><tr><th>STATUS</th><th>Pending</th><th>Done</th>"
                    f"<th>Total</th><th>% TL</th></tr>{rows_fu}</table>",
                    unsafe_allow_html=True,
                )

        safe_plan = _esc(act_plan) if act_plan.strip() else "Belum ada Action Plan untuk periode ini."
        st.markdown(
            f"<div class='section-title'>Action Plan</div><div class='action-box'>{safe_plan}</div>",
            unsafe_allow_html=True,
        )

    # ------------------ KOLOM KANAN ------------------
    with col_right:
        st.markdown(f"""
        <div class="section-title">Summary Tindaklanjut {kat_name}</div>
        <table class="bri-table">
            <tr><th style="width:25%;">QTY</th><th>ACTION</th></tr>
            <tr><td><b>{q1 if q1 else '-'}</b></td><td style="text-align:left; padding-left:14px;">{ACTION_LABELS[0]}</td></tr>
            <tr><td><b>{q2 if q2 else '-'}</b></td><td style="text-align:left; padding-left:14px;">{ACTION_LABELS[1]}</td></tr>
            <tr><td><b>{q3 if q3 else '-'}</b></td><td style="text-align:left; padding-left:14px;">{ACTION_LABELS[2]}</td></tr>
            <tr><td><b>{q4 if q4 else '-'}</b></td><td style="text-align:left; padding-left:14px;">{ACTION_LABELS[3]}</td></tr>
        </table>
        """, unsafe_allow_html=True)

        with st.expander(f"✏️ Update Action Plan & Summary ({m3_str} — {kat_name})"):
            with st.form(key=f"form_{kat_name}"):
                new_act = st.text_area("Action Plan Bulan Selanjutnya:", value=act_plan, height=90)
                ca, cb = st.columns(2)
                new_q1 = ca.number_input(ACTION_LABELS[0], value=q1, min_value=0, step=1)
                new_q2 = cb.number_input(ACTION_LABELS[1], value=q2, min_value=0, step=1)
                new_q3 = ca.number_input(ACTION_LABELS[2], value=q3, min_value=0, step=1)
                new_q4 = cb.number_input(ACTION_LABELS[3], value=q4, min_value=0, step=1)

                if st.form_submit_button("Simpan ke Database", use_container_width=True):
                    ok, msg = save_dashboard_input(m3_str, kat_name, new_act, new_q1, new_q2, new_q3, new_q4)
                    if ok:
                        st.success(msg)
                        st.rerun()
                    else:
                        st.error(msg)

        # --- TOP 5 CABANG (VEKTORISASI) ---
        df_branches = build_branch_summary(df_kat, m1, m2, m3, branch_asset_map, calc_method)
        if not df_branches.empty:
            df_top5 = df_branches.head(5)
            y_max = max(int(df_top5["M2"].max()), int(df_top5["M3"].max()), 5)

            st.markdown(f"<div class='section-title'>Grafik {kat_name} — Top 5 Cabang</div>", unsafe_allow_html=True)
            fig = go.Figure()
            fig.add_trace(go.Scatter(
                x=df_top5["CABANG"], y=df_top5["M2"],
                mode="lines+markers+text", name=m2.strftime("%B"),
                text=df_top5["M2"], textposition="top center",
                textfont=dict(color=COLORS["blue"], size=12, family="Arial Black"),
                line=dict(color=COLORS["blue"], width=3),
                marker=dict(size=7), cliponaxis=False,
            ))
            fig.add_trace(go.Scatter(
                x=df_top5["CABANG"], y=df_top5["M3"],
                mode="lines+markers+text", name=m3.strftime("%B"),
                text=df_top5["M3"], textposition="top center",
                textfont=dict(color=COLORS["red"], size=12, family="Arial Black"),
                line=dict(color=COLORS["red"], width=3),
                marker=dict(size=7), cliponaxis=False,
            ))
            fig.update_layout(
                height=225,
                margin=dict(l=10, r=10, t=28, b=10),
                plot_bgcolor="white",
                paper_bgcolor="white",
                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="center", x=0.5),
                xaxis=dict(showgrid=True, gridcolor="#EDF2F7", tickfont=dict(size=11)),
                yaxis=dict(showgrid=True, gridcolor="#EDF2F7", tickfont=dict(size=11), range=[0, y_max * 1.25]),
            )
            st.plotly_chart(fig, use_container_width=True)

            # --- TABEL TOP 5 CABANG + DRILL-DOWN TID (MERK, DETAIL PROBLEM, & SLM VISIT) ---
            rows_top5 = ""
            for row in df_top5.itertuples(index=False):
                branch_name = row.CABANG
                df_drill = df_m3[df_m3["CABANG"] == branch_name]
                drill_html = ""

                if not df_drill.empty:
                    if calc_method == "complain":
                        br_freq = int(df_drill["JUMLAH_COMPLAIN"].sum())
                        top_tids = (
                            df_drill.groupby("TID")["JUMLAH_COMPLAIN"]
                            .sum()
                            .sort_values(ascending=False)
                            .head(5)
                        )
                    else:
                        br_freq = int(len(df_drill))
                        top_tids = df_drill["TID"].value_counts().head(5)

                    br_tid = int(df_drill["TID"].nunique())
                    pct_freq = (br_freq / tot_freq_global * 100.0) if tot_freq_global > 0 else 0.0
                    pct_tid = (br_tid / tot_tid_global * 100.0) if tot_tid_global > 0 else 0.0

                    meta_per_tid = df_drill.drop_duplicates(subset=["TID"]).set_index("TID")
                    drill_html += (
                        f"<div class='drill-box'>"
                        f"<div class='drill-meta'>"
                        f"<span>Kontribusi Freq: <b>{pct_freq:.1f}%</b></span>"
                        f"<span>Kontribusi Unit: <b>{pct_tid:.1f}%</b></span>"
                        f"</div>"
                    )

                    for tid, jml in top_tids.items():
                        lok_raw = str(meta_per_tid.at[tid, "LOKASI"]) if tid in meta_per_tid.index else ""
                        lok = (lok_raw[:24] + "..") if len(lok_raw) > 24 else lok_raw
                        merk = str(meta_per_tid.at[tid, "MERK"]) if tid in meta_per_tid.index else "-"

                        # Ambil top detail problem (jika ada di V2 DB)
                        details = df_drill.loc[df_drill["TID"] == tid, "DETAIL_PROBLEM"]
                        details = details[(details != "") & (details != "-")]
                        detail_str = ""
                        if not details.empty:
                            top_det = details.value_counts().head(2).index.tolist()
                            detail_str = f"<div class='tid-detail'><b>Detail:</b> {_esc(' | '.join(top_det))}</div>"

                        # Ambil visit SLM terakhir (jika tersedia)
                        slm_html = ""
                        slm_info = slm_visit_map.get(tid)
                        if slm_info:
                            badge_type = f"<span class='badge-slm'>{_esc(slm_info['type'])}</span>" if slm_info["type"] else ""
                            part_txt = f" | <b>Part:</b> {_esc(slm_info['part'])}" if slm_info["part"] else ""
                            slm_html = (
                                f"<div class='tid-slm'>"
                                f"{badge_type}<b>Last SLM ({_esc(slm_info['tgl'])}):</b> "
                                f"{_esc(slm_info['action'])}{part_txt}</div>"
                            )

                        drill_html += (
                            f"<div class='tid-item'>"
                            f"<div class='tid-top'>"
                            f"<span><b style='color:#0F172A;'>{_esc(tid)}</b>"
                            f"<span class='badge-merk'>{_esc(merk)}</span> "
                            f"<span style='color:#475569;'>{_esc(lok)}</span></span>"
                            f"<span style='color:{COLORS['red']}; font-weight:800;'>{int(jml)}x</span>"
                            f"</div>"
                            f"{detail_str}{slm_html}"
                            f"</div>"
                        )
                    drill_html += "</div>"

                rows_top5 += f"""
                <tr>
                    <td style="vertical-align:top;">{row.TOTAL_ATM}</td>
                    <td style="text-align:left; padding-left:10px; vertical-align:top; width:42%;">
                        <details><summary>{_esc(branch_name)} ▾</summary>{drill_html}</details>
                    </td>
                    <td style="vertical-align:top;">{row.M1}</td>
                    <td style="vertical-align:top;">{row.M2}</td>
                    <td style="vertical-align:top;"><b>{row.M3}</b></td>
                    <td style="color:{row.Color}; font-weight:700; vertical-align:top;">{abs(row.MoM):.1f}% {row.Arrow}</td>
                </tr>
                """

            st.markdown(f"""
            <table class="bri-table">
                <tr>
                    <th style="width:11%;">ATM</th>
                    <th style="width:42%;">CABANG (Klik Detail TID)</th>
                    <th style="width:10%;">{m1.strftime('%b')}</th>
                    <th style="width:10%;">{m2.strftime('%b')}</th>
                    <th style="width:10%;">{m3.strftime('%b')}</th>
                    <th style="width:17%;">Δ MoM</th>
                </tr>
                {rows_top5}
            </table>
            """, unsafe_allow_html=True)
        else:
            st.info(f"Belum ada data cabang untuk kategori {kat_name} pada periode ini.")


# ==========================================
# 3. VIEW: LOGISTIC DASHBOARD (TRUE LAZY LOAD SUB-MENU)
# ==========================================
def _render_simple_html_table(df: pd.DataFrame, title: str = "", left_first_col: bool = True):
    if df.empty:
        st.warning(f"Data {title} masih kosong atau gagal ditarik.")
        return
    if title:
        st.markdown(f"<div class='section-title'>{_esc(title)}</div>", unsafe_allow_html=True)

    headers = "".join([f"<th>{_esc(c)}</th>" for c in df.columns])
    body_rows = ""
    for _, row in df.iterrows():
        cells = ""
        for idx, val in enumerate(row):
            if left_first_col and idx == 0:
                cells += f"<td style='text-align:left; padding-left:10px;'><b>{_esc(val)}</b></td>"
            else:
                cells += f"<td>{_esc(val)}</td>"
        body_rows += f"<tr>{cells}</tr>"

    st.markdown(f"<table class='bri-table'><tr>{headers}</tr>{body_rows}</table>", unsafe_allow_html=True)


def render_logistic_dashboard():
    st.markdown("<div class='section-title'>Manajemen Logistik & Resource SDM</div>", unsafe_allow_html=True)

    sub_menu = st.radio(
        "Sub-Menu Logistic",
        ["Stock Cassette", "Stock Thermal", "Stock Sparepart", "Resource SDM / Teknisi", "Preventive Maintenance (PM)"],
        horizontal=True,
        label_visibility="collapsed",
        key="logistic_sub_nav",
    )

    if sub_menu == "Stock Cassette":
        df = load_logistic_csv("Stock_Cassette", "A1:F10")
        _render_simple_html_table(df, "Data Stock Cassette per Cabang")

    elif sub_menu == "Stock Thermal":
        df = load_logistic_csv("Stock_Thermal", "A1:D10")
        _render_simple_html_table(df, "Data Stock Thermal per Cabang")

    elif sub_menu == "Stock Sparepart":
        # Single-fetch 1 sheet untuk 3 merk sekaligus (hemat 3x API call -> 1x!)
        blocks = load_logistic_sheet_blocks("Stock_Sparepart", {
            "MESIN HYOSUNG": (0, 10, 23),
            "MESIN WINCOR": (11, 21, 23),
            "MESIN NCR": (22, 32, 17),
        })
        merk_choice = st.radio(
            "Pilih Merk Mesin",
            ["MESIN HYOSUNG", "MESIN WINCOR", "MESIN NCR"],
            horizontal=True,
            label_visibility="collapsed",
            key="sparepart_merk_nav",
        )
        _render_simple_html_table(blocks.get(merk_choice, pd.DataFrame()), f"Inventory Sparepart — {merk_choice}", left_first_col=False)

    elif sub_menu == "Resource SDM / Teknisi":
        df = load_logistic_csv("Stock_SDM", "A1:Q10")
        _render_simple_html_table(df, "Data Resource SDM / Teknisi")

    elif sub_menu == "Preventive Maintenance (PM)":
        blocks = load_logistic_sheet_blocks("Preventive_Maintenance", {
            "PM Mesin": (0, 3, 5),
            "PM Cassette": (5, 9, 5),
        })
        c1, c2 = st.columns(2, gap="medium")
        with c1:
            _render_simple_html_table(blocks.get("PM Mesin", pd.DataFrame()), "PM Mesin", left_first_col=False)
        with c2:
            _render_simple_html_table(blocks.get("PM Cassette", pd.DataFrame()), "PM Cassette", left_first_col=False)
