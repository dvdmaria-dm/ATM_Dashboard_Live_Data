# ==============================================================================
# monthly_export.py
# Executive Excel Pack Generator (.xlsx) — Corporate BRI Styling
# Generates 3 Sheets: Executive_Summary, Branch_Performance (with Rate/ATM),
# & Chronic_Watchlist_GT3x (with Automatic SLM Alert Flags)
# ==============================================================================

import io
import re
from datetime import datetime
import pandas as pd

from monthly_config import ACTION_LABELS, CATEGORIES
from monthly_data import (
    build_branch_summary,
    calculate_mom,
    compute_metric_value,
    compute_tiering,
    get_latest_input,
)

PENDING_PART_RE = re.compile(r"(pending|indent|tunggu\s*part|menunggu\s*part)", re.IGNORECASE)
STALE_SLM_DAYS = 30


def _brand_split_text(df_m3: pd.DataFrame, brand_asset_map: dict | None = None) -> str:
    if df_m3.empty:
        return "-"
    if "_IS_REAL_TID" in df_m3.columns:
        df_real = df_m3[df_m3["_IS_REAL_TID"] & (df_m3["TID"] != "")]
    else:
        df_real = df_m3[df_m3["TID"] != ""]
    if df_real.empty:
        return "-"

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
        return "-"

    brand_asset_map = brand_asset_map or {}
    parts = []
    for m, v in vc.items():
        pct = v / total * 100.0
        fleet_cnt = int(brand_asset_map.get(m, 0))
        if fleet_cnt > 0:
            parts.append(f"{m}: {pct:.1f}% ({int(v)} | {v / fleet_cnt:.2f}/ATM)")
        else:
            parts.append(f"{m}: {pct:.1f}% ({int(v)})")
    return " | ".join(parts)


def _compute_slm_alert_text(visits: list, ref_date: pd.Timestamp) -> str:
    if not visits:
        return "NO SLM VISIT"

    latest = visits[0]
    flags = []

    raw_iso = latest.get("tgl_iso", "")
    dt = pd.to_datetime(raw_iso, errors="coerce") if raw_iso else pd.NaT
    if pd.isna(dt):
        raw_tgl = latest.get("tgl", "")
        if raw_tgl and raw_tgl != "-":
            dt = pd.to_datetime(raw_tgl, format="%d %b %Y", errors="coerce")
            if pd.isna(dt):
                dt = pd.to_datetime(raw_tgl, errors="coerce")
    if pd.notna(dt):
        age_days = int((ref_date - dt.normalize()).days)
        if age_days > STALE_SLM_DAYS:
            flags.append(f"STALE SLM ({age_days}d)")

    latest_text = f"{latest.get('action', '')} {latest.get('part', '')}"
    if PENDING_PART_RE.search(latest_text):
        flags.append("PENDING PART")

    return " | ".join(flags) if flags else "OK"


def build_monthly_excel_pack(
    df_master: pd.DataFrame,
    m1: pd.Period,
    m2: pd.Period,
    m3: pd.Period,
    m3_str: str,
    asset_pops: dict,
    df_inputs: pd.DataFrame,
    slm_visit_map: dict,
) -> tuple[bytes | None, str]:
    """Builds a formatted corporate Excel workbook in memory."""
    try:
        import openpyxl
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.utils import get_column_letter
    except ImportError:
        return None, "Library 'openpyxl' is not installed. Please add 'openpyxl' to requirements.txt."

    wb = openpyxl.Workbook()

    navy_fill = PatternFill(start_color="002B5C", end_color="002B5C", fill_type="solid")
    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

    title_font = Font(name="Calibri", size=14, bold=True, color="002B5C")
    subtitle_font = Font(name="Calibri", size=10, italic=True, color="475569")
    sec_font = Font(name="Calibri", size=11, bold=True, color="002B5C")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="1E293B")
    bold_font = Font(name="Calibri", size=10, bold=True, color="0F172A")
    red_font = Font(name="Calibri", size=10, bold=True, color="DC2626")
    orange_font = Font(name="Calibri", size=10, bold=True, color="C2410C")
    green_font = Font(name="Calibri", size=10, bold=True, color="059669")

    thin_side = Side(style="thin", color="CBD5E1")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)

    def _style_table(ws, header_row: int, last_row: int, n_cols: int, left_cols: set, mom_col: int | None = None):
        for col_idx in range(1, n_cols + 1):
            c = ws.cell(row=header_row, column=col_idx)
            c.fill = navy_fill
            c.font = hdr_font
            c.alignment = align_center
            c.border = cell_border
        ws.row_dimensions[header_row].height = 24

        for r_idx in range(header_row + 1, last_row + 1):
            row_fill = zebra_fill if (r_idx - header_row) % 2 == 0 else white_fill
            for col_idx in range(1, n_cols + 1):
                c = ws.cell(row=r_idx, column=col_idx)
                c.fill = row_fill
                c.border = cell_border
                c.font = body_font
                c.alignment = align_left if col_idx in left_cols else align_center

                if mom_col and col_idx == mom_col and isinstance(c.value, str):
                    if "▲" in c.value:
                        c.font = red_font
                    elif "▼" in c.value:
                        c.font = green_font

    def _autofit(ws, max_width: int = 48):
        for col in ws.columns:
            col_letter = get_column_letter(col[0].column)
            best = 10
            for cell in col:
                if cell.row <= 2:
                    continue
                val = str(cell.value or "")
                longest_line = max((len(line) for line in val.splitlines()), default=0)
                best = max(best, longest_line + 3)
            ws.column_dimensions[col_letter].width = min(best, max_width)

    m1_lbl, m2_lbl, m3_lbl = m1.strftime("%b %Y"), m2.strftime("%b %Y"), m3.strftime("%b %Y")
    gen_ts = datetime.now().strftime("%d %b %Y %H:%M WIB")
    ref_date = min(pd.Timestamp.now().normalize(), m3.end_time.normalize())

    # ==========================================================================
    # SHEET 1: EXECUTIVE SUMMARY
    # ==========================================================================
    ws1 = wb.active
    ws1.title = "Executive_Summary"
    ws1.views.sheetView[0].showGridLines = True

    ws1["A1"] = f"BRI MONTHLY ATM PERFORMANCE REVIEW — {m3_str.upper()}"
    ws1["A1"].font = title_font
    ws1["A2"] = f"PT Kelola Jasa Artha (Command Center) | Generated: {gen_ts} | Synced with Manual Adjustments"
    ws1["A2"].font = subtitle_font

    ws1["A4"] = "1. CATEGORY PERFORMANCE & UNIT TIERING OVERVIEW"
    ws1["A4"].font = sec_font

    sum_headers = [
        "Category", "Fleet Basis", "Total Fleet",
        m1_lbl, m2_lbl, m3_lbl, "Δ MoM",
        "1 Time", "2–3 Times", "> 3 Times",
        "Affected ATMs", "% of Fleet", "Brand Composition (Share & Rate/ATM)",
    ]
    ws1.append([])
    for idx, h in enumerate(sum_headers, start=1):
        ws1.cell(row=5, column=idx, value=h)

    cur_row = 6
    action_rows = []
    for kat_name, cfg in CATEGORIES.items():
        key = cfg["exact_key"]
        method = cfg["calc_method"]
        pop_info = asset_pops.get(cfg["pop_key"], {"total": 0, "by_branch": {}, "by_brand": {}})
        total_fleet = int(pop_info["total"])
        brand_map = pop_info.get("by_brand", {})

        df_kat = df_master[df_master["KATEGORI_KEY"] == key]
        df_m1 = df_kat[df_kat["Periode"] == m1]
        df_m2 = df_kat[df_kat["Periode"] == m2]
        df_m3 = df_kat[df_kat["Periode"] == m3]

        v1 = compute_metric_value(df_m1, method)
        v2 = compute_metric_value(df_m2, method)
        v3 = compute_metric_value(df_m3, method)
        mom, _, arr = calculate_mom(v3, v2)
        mom_str = f"{abs(mom):.2f}% {arr}" if arr != "-" else "0.00% -"

        t1, t23, t3, tot_u = compute_tiering(df_m3, method)
        pct_fleet = (tot_u / total_fleet * 100.0) if total_fleet > 0 else 0.0
        brand_txt = _brand_split_text(df_m3, brand_map)

        vals = [
            kat_name, cfg["pop_label"], total_fleet,
            v1, v2, v3, mom_str,
            t1, t23, t3, tot_u, f"{pct_fleet:.1f}%", brand_txt,
        ]
        for c_idx, val in enumerate(vals, start=1):
            ws1.cell(row=cur_row, column=c_idx, value=val)
        cur_row += 1

        act_plan, q1, q2, q3, q4 = get_latest_input(df_inputs, m3_str, kat_name)
        action_rows.append([kat_name, q1, q2, q3, q4, act_plan or "-"])

    _style_table(ws1, 5, cur_row - 1, len(sum_headers), left_cols={1, 2, 13}, mom_col=7)
    for r_i in range(6, cur_row):
        ws1.cell(row=r_i, column=1).font = bold_font
        if (ws1.cell(row=r_i, column=10).value or 0) > 0:
            ws1.cell(row=r_i, column=10).font = red_font

    ap_title_row = cur_row + 1
    ws1.cell(row=ap_title_row, column=1, value=f"2. FOLLOW-UP SUMMARY & ACTION PLAN ({m3_str.upper()})").font = sec_font
    ap_hdr_row = ap_title_row + 1
    ap_headers = ["Category", ACTION_LABELS[0], ACTION_LABELS[1], ACTION_LABELS[2], ACTION_LABELS[3], "Action Plan"]
    for idx, h in enumerate(ap_headers, start=1):
        ws1.cell(row=ap_hdr_row, column=idx, value=h)

    ap_row = ap_hdr_row + 1
    for r_vals in action_rows:
        for c_idx, val in enumerate(r_vals, start=1):
            ws1.cell(row=ap_row, column=c_idx, value=val)
        ws1.row_dimensions[ap_row].height = 32
        ap_row += 1

    _style_table(ws1, ap_hdr_row, ap_row - 1, len(ap_headers), left_cols={1, 6})
    ws1.freeze_panes = "A6"
    _autofit(ws1, max_width=58)

    # ==========================================================================
    # SHEET 2: BRANCH PERFORMANCE (ALL 4 CATEGORIES + RATE/ATM)
    # ==========================================================================
    ws2 = wb.create_sheet(title="Branch_Performance")
    ws2["A1"] = f"BRANCH PERFORMANCE BREAKDOWN — {m3_str.upper()}"
    ws2["A1"].font = title_font
    ws2["A2"] = f"All Active Branches Across 4 Categories | Generated: {gen_ts}"
    ws2["A2"].font = subtitle_font

    br_headers = [
        "Category", "Rank", "Branch", "Branch Fleet",
        m1_lbl, m2_lbl, m3_lbl, "Rate/ATM", "Δ MoM", f"{m3.strftime('%b')} Global Share",
    ]
    for idx, h in enumerate(br_headers, start=1):
        ws2.cell(row=4, column=idx, value=h)

    br_row = 5
    for kat_name, cfg in CATEGORIES.items():
        key = cfg["exact_key"]
        method = cfg["calc_method"]
        branch_map = asset_pops.get(cfg["pop_key"], {}).get("by_branch", {})

        df_kat = df_master[df_master["KATEGORI_KEY"] == key]
        df_br = build_branch_summary(df_kat, m1, m2, m3, branch_map, method)
        if df_br.empty:
            continue

        tot_m3_cat = compute_metric_value(df_kat[df_kat["Periode"] == m3], method)
        for rank_idx, r in enumerate(df_br.itertuples(index=False), start=1):
            share_pct = (r.M3 / tot_m3_cat * 100.0) if tot_m3_cat > 0 else 0.0
            rate_str = f"{r.M3 / r.TOTAL_ATM:.2f}" if r.TOTAL_ATM > 0 else "-"
            mom_str = f"{abs(r.MoM):.1f}% {r.Arrow}" if r.Arrow != "-" else "0.0% -"
            vals = [
                kat_name, rank_idx, r.CABANG, int(r.TOTAL_ATM),
                int(r.M1), int(r.M2), int(r.M3), rate_str, mom_str, f"{share_pct:.1f}%",
            ]
            for c_idx, val in enumerate(vals, start=1):
                ws2.cell(row=br_row, column=c_idx, value=val)
            br_row += 1

    if br_row > 5:
        _style_table(ws2, 4, br_row - 1, len(br_headers), left_cols={1, 3}, mom_col=9)
    else:
        _style_table(ws2, 4, 4, len(br_headers), left_cols={1, 3})
    ws2.freeze_panes = "A5"
    _autofit(ws2, max_width=32)

    # ==========================================================================
    # SHEET 3: CHRONIC WATCHLIST (> 3x) + LAST SLM VISIT & RISK ALERTS
    # ==========================================================================
    ws3 = wb.create_sheet(title="Chronic_Watchlist_GT3x")
    ws3["A1"] = f"NATIONAL CHRONIC ATM WATCHLIST (> 3 INCIDENTS) — {m3_str.upper()}"
    ws3["A1"].font = title_font
    ws3["A2"] = f"Priority Units for SLM Escalation | Generated: {gen_ts}"
    ws3["A2"].font = subtitle_font

    ch_headers = [
        "Category", "Rank", "TID", "Brand", "Branch", "Location",
        "Incidents", "Problem Detail", "SLM Alert",
        "Last SLM Date", "SLM Type", "Last SLM Action", "Part Replaced",
    ]
    for idx, h in enumerate(ch_headers, start=1):
        ws3.cell(row=4, column=idx, value=h)

    ch_row = 5
    for kat_name, cfg in CATEGORIES.items():
        key = cfg["exact_key"]
        method = cfg["calc_method"]

        df_m3 = df_master[(df_master["KATEGORI_KEY"] == key) & (df_master["Periode"] == m3)]
        if df_m3.empty:
            continue

        if "_IS_REAL_TID" in df_m3.columns:
            df_real = df_m3[df_m3["_IS_REAL_TID"] & (df_m3["TID"] != "")]
        else:
            df_real = df_m3[df_m3["TID"] != ""]
        if df_real.empty:
            continue

        if "_VAL" in df_real.columns:
            vc = df_real.groupby("TID")["_VAL"].sum()
        elif method == "complain":
            vc = df_real.groupby("TID")["JUMLAH_COMPLAIN"].sum()
        else:
            vc = df_real["TID"].value_counts()

        chronic_tids = vc[vc > 3].sort_values(ascending=False)
        if chronic_tids.empty:
            continue

        if "_IS_V2" in df_real.columns:
            meta = df_real.sort_values("_IS_V2", ascending=False).drop_duplicates(subset=["TID"]).set_index("TID")
        else:
            meta = df_real.drop_duplicates(subset=["TID"]).set_index("TID")

        for rank_idx, (tid, freq) in enumerate(chronic_tids.items(), start=1):
            branch = str(meta.at[tid, "CABANG"]) if tid in meta.index else "-"
            lok = str(meta.at[tid, "LOKASI"]) if tid in meta.index else "-"
            merk = str(meta.at[tid, "MERK"]) if tid in meta.index else "-"

            dets = df_real.loc[df_real["TID"] == tid, "DETAIL_PROBLEM"]
            dets = dets[(dets != "") & (dets != "-")]
            det_txt = " | ".join([f"{k} ({v}x)" for k, v in dets.value_counts().head(2).items()]) if not dets.empty else "-"

            visits = slm_visit_map.get(tid, [])
            alert_txt = _compute_slm_alert_text(visits, ref_date)
            last_v = visits[0] if visits else {}
            slm_dt = last_v.get("tgl", "-")
            slm_tp = last_v.get("type", "-") or "-"
            slm_act = last_v.get("action", "No SLM visit recorded")
            slm_part = last_v.get("part", "-") or "-"

            vals = [
                kat_name, rank_idx, tid, merk, branch, lok,
                int(freq), det_txt, alert_txt, slm_dt, slm_tp, slm_act, slm_part,
            ]
            for c_idx, val in enumerate(vals, start=1):
                ws3.cell(row=ch_row, column=c_idx, value=val)
            ch_row += 1

    if ch_row > 5:
        _style_table(ws3, 4, ch_row - 1, len(ch_headers), left_cols={1, 5, 6, 8, 12, 13})
        for r_i in range(5, ch_row):
            ws3.cell(row=r_i, column=7).font = red_font
            alert_cell = ws3.cell(row=r_i, column=9)
            a_val = str(alert_cell.value or "")
            if "STALE" in a_val or "NO SLM" in a_val:
                alert_cell.font = red_font
            elif "PENDING" in a_val:
                alert_cell.font = orange_font
            else:
                alert_cell.font = green_font
    else:
        _style_table(ws3, 4, 4, len(ch_headers), left_cols={1, 5, 6, 8, 12, 13})
    ws3.freeze_panes = "A5"
    _autofit(ws3, max_width=44)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue(), "Excel pack generated successfully."
