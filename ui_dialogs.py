import html
from datetime import datetime

import pandas as pd
import streamlit as st

# ==========================================
# CONSTANTS & STANDALONE HELPERS (ANTI-CIRCULAR)
# ==========================================
OUT_FLM_CANONICAL_ORDER = ["CO DF", "CO", "DF", "OFF", "CR", "CARD READER", "EPP"]
DF_REPEAT_CANONICAL_ORDER = ["CO DF", "DF"]
OUT_FLM_30M_SET = {"CO", "CO DF"}

PROBLEM_DISPLAY_MAP = {
    "CO DF": "CO DF",
    "CO": "CO",
    "DF": "DF",
    "OFF": "OFF",
    "CR": "CR",
    "CARD READER": "Card Reader",
    "EPP": "EPP",
    "LAINNYA": "Other",
    "OTHER": "Other",
}

WEEK_RANK = {"W1": 1, "W2": 2, "W3": 3, "W4": 4}
DAY_SHORT_EN = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]  # weekday(): Mon=0..Sun=6
TIER_LABEL_MAP = {"tgt3": "> 3 times", "t23": "2-3 times", "t1": "1 time"}


def _esc(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    return html.escape(str(val), quote=True)


def _fmt_vis(val, is_visible=True):
    if not is_visible or pd.isna(val):
        return ""
    try:
        num = float(val)
        if num == 0:
            return ""
        return f"{int(num):,}" if num == int(num) else str(num)
    except Exception:
        s = str(val).strip()
        return "" if s in ("", "-", "–", "—") else _esc(s)


def _is_night_hhmm(hhmm):
    s = str(hhmm or "").strip()
    if ":" not in s:
        return False
    try:
        hr = int(s.split(":")[0])
        return hr >= 21 or hr <= 6
    except Exception:
        return False


def _format_active_date_label(day_num, curr_meta):
    try:
        d_int = int(day_num)
        if d_int <= 0:
            return "-"
        yr = int(curr_meta.get("year", 2026))
        mo = int(curr_meta.get("month", 1))
        short_mo = str(curr_meta.get("short", ""))
        dt = datetime(yr, mo, d_int)
        day_name = DAY_SHORT_EN[dt.weekday()]
        return f"{day_name}, {d_int:02d} {short_mo} {yr}"
    except Exception:
        short_fallback = curr_meta.get("short", "")
        return f"{day_num} {short_fallback}"


def _matches_tier(val, tier_key):
    if val <= 0:
        return False
    if tier_key == "t1":
        return val <= 1
    if tier_key == "t23":
        return 2 <= val <= 3
    return val > 3


# ==========================================
# 1. NESTED <details> PROBLEM TYPE BREAKDOWN
#    (Problem Type -> Branch Ranking Table -> Click Branch for TID List, 0 ms)
# ==========================================
def build_problem_breakdown_html(
    title_label,
    cat_upper,
    df_curr_m,
    df_prev_m,
    df_master_ref,
    active_weeks,
    selected_week,
    show_w1,
    show_w2,
    show_w3,
    show_w4,
    curr_short,
    prev_short,
    dict_slm_tgl,
    dict_slm_act,
    branch_tag="",
):
    """Problem Type Breakdown Accordion (Instant 0 ms without Python rerun):
    - National Mode: Problem Type Summary -> Click Problem Type -> Branch Ranking Table
      (sorted by highest active Week) + Nested <details> per Branch for TID drilldown.
    - Single Branch Mode: Problem Type Summary -> Click Problem Type -> Direct TID List.
    """
    include_sla = cat_upper == "OUT FLM"
    include_night = cat_upper == "OUT FLM"
    canonical_order = OUT_FLM_CANONICAL_ORDER if include_sla else DF_REPEAT_CANONICAL_ORDER
    branch_pill_html = f"<span class='filter-pill'>{_esc(branch_tag)}</span>" if branch_tag else ""
    is_branch_mode = bool(branch_tag)

    has_curr_detail = (not df_curr_m.empty) and (df_curr_m["DETAIL_PROBLEM"] != "").any()
    has_prev_detail = (not df_prev_m.empty) and (df_prev_m["DETAIL_PROBLEM"] != "").any()

    if not has_curr_detail:
        info_msg = (
            "No problem data available for the selected period/week/branch."
            if df_curr_m.empty
            else "Detailed problem breakdown is available starting December 2026."
        )
        return (
            f"<details class='breakdown-acc'>"
            f"<summary>"
            f"<span style='display:flex; align-items:center; gap:6px;'><span class='acc-title'>{_esc(title_label)}</span>{branch_pill_html}</span>"
            f"<span class='acc-right'><span class='acc-badge'>Info</span><span class='acc-chevron'>&#9662;</span></span>"
            f"</summary>"
            f"<div style='padding: 10px; color: #64748B; font-style: italic; font-size: 10.5px; text-align: center;'>{_esc(info_msg)}</div>"
            f"</details>"
        )

    df_c = df_curr_m.copy()
    df_c["PROB_KEY"] = df_c["DETAIL_PROBLEM"].apply(lambda x: x if x != "" else "OTHER")

    pivot_bd = df_c.pivot_table(
        index="PROB_KEY", columns="WEEK_CLN", values="VAL_METRIC", aggfunc="sum", fill_value=0
    )
    for w in ["W1", "W2", "W3", "W4"]:
        if w not in pivot_bd.columns:
            pivot_bd[w] = 0
    pivot_bd = pivot_bd[["W1", "W2", "W3", "W4"]].astype(int)
    pivot_bd["TOTAL"] = pivot_bd[active_weeks].sum(axis=1).astype(int)

    uniq_tid_map = df_c[df_c["TID"] != ""].groupby("PROB_KEY")["TID"].nunique().astype(int).to_dict()

    if has_prev_detail:
        df_p = df_prev_m.copy()
        df_p["PROB_KEY"] = df_p["DETAIL_PROBLEM"].apply(lambda x: x if x != "" else "OTHER")
        prev_map = df_p.groupby("PROB_KEY")["VAL_METRIC"].sum().astype(int).to_dict()
        all_keys = pivot_bd.index.union(pd.Index(list(prev_map.keys())))
        pivot_bd = pivot_bd.reindex(all_keys, fill_value=0)
        pivot_bd["PREV"] = [int(prev_map.get(k, 0)) for k in pivot_bd.index]
    else:
        pivot_bd["PREV"] = 0

    pivot_bd["UNIQ_TID"] = [int(uniq_tid_map.get(k, 0)) for k in pivot_bd.index]
    pivot_bd = pivot_bd[(pivot_bd["TOTAL"] > 0) | (pivot_bd["PREV"] > 0)] if has_prev_detail else pivot_bd[pivot_bd["TOTAL"] > 0]

    present_keys = list(pivot_bd.index)
    ordered_keys = [k for k in canonical_order if k in present_keys]
    extra_keys = [k for k in present_keys if k not in canonical_order and k not in ("OTHER", "LAINNYA")]
    extra_keys.sort(key=lambda k: (-int(pivot_bd.loc[k, "TOTAL"]), k))
    ordered_keys.extend(extra_keys)
    for tail_k in ("LAINNYA", "OTHER"):
        if tail_k in present_keys:
            ordered_keys.append(tail_k)

    pivot_bd = pivot_bd.loc[ordered_keys]

    grand_prev = int(pivot_bd["PREV"].sum())
    grand_w1 = int(pivot_bd["W1"].sum())
    grand_w2 = int(pivot_bd["W2"].sum())
    grand_w3 = int(pivot_bd["W3"].sum())
    grand_w4 = int(pivot_bd["W4"].sum())
    grand_total = int(pivot_bd["TOTAL"].sum())
    grand_uniq_tid = int(df_c[df_c["TID"] != ""]["TID"].nunique())

    sla_th = "<th style='width: 9%;'>SLA</th>" if include_sla else ""
    prev_th = f"<th style='width: 10%;'>{_esc(prev_short)}</th>" if has_prev_detail else ""
    prob_w = "19%" if (include_sla and has_prev_detail) else ("23%" if (include_sla or has_prev_detail) else "28%")

    header_html = (
        f"<tr>"
        f"<th style='text-align: left; width: {prob_w};'>Problem Type</th>"
        f"{sla_th}{prev_th}"
        f"<th>W1</th><th>W2</th><th>W3</th><th>W4</th>"
        f"<th>Σ {_esc(curr_short)}</th>"
        f"<th title='Number of unique TIDs affected by this problem type'>Unique TID</th>"
        f"<th title='Proportion of Σ {_esc(curr_short)}'>% Share</th>"
        f"</tr>"
    )

    rows_html = ""
    for prob_key, row in pivot_bd.iterrows():
        label = PROBLEM_DISPLAY_MAP.get(prob_key, prob_key)
        share_pct = f"{(row['TOTAL'] / grand_total) * 100:.1f}%" if grand_total > 0 and row["TOTAL"] > 0 else ""

        if include_sla:
            sla_val, sla_cls = ("30m", "fast") if prob_key in OUT_FLM_30M_SET else ("2h", "std")
            sla_td = f"<td><span class='sla-pill {sla_cls}'>{sla_val}</span></td>"
        else:
            sla_td = ""

        prev_td = f"<td>{_fmt_vis(row['PREV'], True)}</td>" if has_prev_detail else ""
        rows_html += (
            f"<tr>"
            f"<td style='text-align: left; font-weight: 700;'>{_esc(label)}</td>"
            f"{sla_td}{prev_td}"
            f"<td>{_fmt_vis(row['W1'], show_w1)}</td>"
            f"<td>{_fmt_vis(row['W2'], show_w2)}</td>"
            f"<td>{_fmt_vis(row['W3'], show_w3)}</td>"
            f"<td>{_fmt_vis(row['W4'], show_w4)}</td>"
            f"<td style='font-weight: 700;'>{_fmt_vis(row['TOTAL'], True)}</td>"
            f"<td style='font-weight: 600; color: #475569;'>{_fmt_vis(row['UNIQ_TID'], True)}</td>"
            f"<td style='color: #0D4785; font-weight: 700;'>{share_pct}</td>"
            f"</tr>"
        )

    tot_sla_td = "<td></td>" if include_sla else ""
    tot_prev_td = f"<td style='font-weight: 700;'>{_fmt_vis(grand_prev, True)}</td>" if has_prev_detail else ""
    tot_share = "100%" if grand_total > 0 else ""

    rows_html += (
        f"<tr class='target-row'>"
        f"<td style='text-align: left; font-weight: 800; color: #0B2E59;'>TOTAL</td>"
        f"{tot_sla_td}{tot_prev_td}"
        f"<td>{_fmt_vis(grand_w1, show_w1)}</td>"
        f"<td>{_fmt_vis(grand_w2, show_w2)}</td>"
        f"<td>{_fmt_vis(grand_w3, show_w3)}</td>"
        f"<td>{_fmt_vis(grand_w4, show_w4)}</td>"
        f"<td class='highlight-sum'>{_fmt_vis(grand_total, True)}</td>"
        f"<td style='font-weight: 800; color: #071D3B;' title='Total overall unique TIDs'>{_fmt_vis(grand_uniq_tid, True)}</td>"
        f"<td style='font-weight: 800; color: #0D4785;'>{tot_share}</td>"
        f"</tr>"
    )

    if not df_master_ref.empty:
        df_meta_all = df_master_ref[df_master_ref["TID"] != ""].drop_duplicates("TID", keep="last").set_index("TID")
        loc_master_dict = df_meta_all["LOKASI"].to_dict() if "LOKASI" in df_meta_all.columns else {}
        br_master_dict = df_meta_all["CABANG"].to_dict() if "CABANG" in df_meta_all.columns else {}
    else:
        loc_master_dict, br_master_dict = {}, {}

    sort_wk_col = "TOTAL" if selected_week == "TOTAL" else selected_week
    wk_share_lbl = "% Share" if selected_week == "TOTAL" else f"% {_esc(selected_week)}"
    night_th = "<th style='width: 8%;' title='Hits during 21:00-06:00 WIB'>Night</th>" if include_night else ""

    def render_tid_subtable(df_tids_piv, show_branch_col=True):
        br_th = "<th style='text-align: left; width: 15%;'>Branch</th>" if show_branch_col else ""
        loc_w = "29%" if show_branch_col else "44%"
        t_rows = ""
        for idx_n, (tid_val, t_row) in enumerate(df_tids_piv.iterrows(), 1):
            slm_tgl = dict_slm_tgl.get(tid_val, "-")
            slm_act = dict_slm_act.get(tid_val, "No recent technician visit log")
            row_tip = f"TID {tid_val} | {t_row['Location']} | SLM Visit: {slm_tgl} — {slm_act}"
            br_td = f"<td style='text-align: left; white-space: nowrap;'>{_esc(t_row['Branch'])}</td>" if show_branch_col else ""
            night_td = (
                f"<td style='color: #1E3A8A; font-weight: 700;'>{_fmt_vis(t_row['NIGHT'], True)}</td>"
                if include_night
                else ""
            )
            t_rows += (
                f"<tr title='{_esc(row_tip)}'>"
                f"<td>{idx_n}</td>"
                f"<td class='tid-strong'>{_esc(tid_val)}</td>"
                f"<td style='text-align: left; max-width: 145px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;'>{_esc(t_row['Location'])}</td>"
                f"{br_td}"
                f"<td>{_fmt_vis(t_row['W1'], show_w1)}</td>"
                f"<td>{_fmt_vis(t_row['W2'], show_w2)}</td>"
                f"<td>{_fmt_vis(t_row['W3'], show_w3)}</td>"
                f"<td>{_fmt_vis(t_row['W4'], show_w4)}</td>"
                f"<td style='font-weight: 700; color: #071D3B;'>{_fmt_vis(t_row['TOTAL'], True)}</td>"
                f"{night_td}"
                f"</tr>"
            )
        return (
            f"<div class='drill-table-wrap'>"
            f"<table class='dash-table drill-table'>"
            f"<tr>"
            f"<th style='width: 5%;'>No</th>"
            f"<th style='width: 12%;'>TID</th>"
            f"<th style='text-align: left; width: {loc_w};'>Location</th>"
            f"{br_th}"
            f"<th>W1</th><th>W2</th><th>W3</th><th>W4</th>"
            f"<th>Σ {_esc(curr_short)}</th>"
            f"{night_th}"
            f"</tr>{t_rows}</table></div>"
        )

    drill_blocks_html = ""
    for prob_key in ordered_keys:
        sub_total = int(pivot_bd.loc[prob_key, "TOTAL"])
        if sub_total <= 0:
            continue

        label = PROBLEM_DISPLAY_MAP.get(prob_key, prob_key)
        df_sub = df_c[(df_c["PROB_KEY"] == prob_key) & (df_c["TID"] != "")].copy()
        if df_sub.empty:
            continue

        piv_tid = df_sub.pivot_table(
            index="TID", columns="WEEK_CLN", values="VAL_METRIC", aggfunc="sum", fill_value=0
        )
        for w in ["W1", "W2", "W3", "W4"]:
            if w not in piv_tid.columns:
                piv_tid[w] = 0
        piv_tid = piv_tid[["W1", "W2", "W3", "W4"]].astype(int)
        piv_tid["TOTAL"] = piv_tid[active_weeks].sum(axis=1).astype(int)
        piv_tid = piv_tid[piv_tid["TOTAL"] > 0]
        if piv_tid.empty:
            continue

        sub_meta = df_sub.drop_duplicates("TID", keep="last").set_index("TID")
        loc_sub_dict = sub_meta["LOKASI"].to_dict() if "LOKASI" in sub_meta.columns else {}
        br_sub_dict = sub_meta["CABANG"].to_dict() if "CABANG" in sub_meta.columns else {}

        piv_tid["Location"] = [(loc_sub_dict.get(t) or loc_master_dict.get(t) or "-") for t in piv_tid.index]
        piv_tid["Branch"] = [(br_sub_dict.get(t) or br_master_dict.get(t) or "-") for t in piv_tid.index]

        if include_night and "IS_NIGHT" in df_sub.columns:
            night_map = df_sub.groupby("TID")["IS_NIGHT"].sum().astype(int).to_dict()
            piv_tid["NIGHT"] = [int(night_map.get(t, 0)) for t in piv_tid.index]
            total_night = int(df_sub["IS_NIGHT"].sum())
            night_pct = (total_night / sub_total) * 100 if sub_total > 0 else 0.0
        else:
            piv_tid["NIGHT"] = 0
            total_night, night_pct = 0, 0.0

        sort_cols_tid = [sort_wk_col, "TOTAL"] if sort_wk_col != "TOTAL" else ["TOTAL"]
        piv_tid = piv_tid.sort_values(by=sort_cols_tid, ascending=[False] * len(sort_cols_tid))

        sub_uniq = len(piv_tid)
        avg_hit = (sub_total / sub_uniq) if sub_uniq > 0 else 0.0
        sla_pill_html = (
            ("<span class='sla-pill fast'>30m</span>" if prob_key in OUT_FLM_30M_SET else "<span class='sla-pill std'>2h</span>")
            if include_sla
            else ""
        )
        avg_cls = " warn" if avg_hit >= 3.0 else ""
        chips_html = (
            f"<span class='drill-chip'>{sub_total} hits</span>"
            f"<span class='drill-chip'>{sub_uniq} TIDs</span>"
            f"<span class='drill-chip{avg_cls}' title='Average hits per unique TID'>Avg {avg_hit:.1f}x</span>"
        )
        if include_night:
            chips_html += (
                f"<span class='drill-chip night' title='{total_night} of {sub_total} hits occurred between 21:00-06:00 WIB'>"
                f"Night {night_pct:.0f}%</span>"
            )

        if is_branch_mode:
            inner_html = render_tid_subtable(piv_tid, show_branch_col=False)
        else:
            br_grp = piv_tid.groupby("Branch").agg(
                W1=("W1", "sum"),
                W2=("W2", "sum"),
                W3=("W3", "sum"),
                W4=("W4", "sum"),
                TOTAL=("TOTAL", "sum"),
                NIGHT=("NIGHT", "sum"),
                UNIQ_TID=("Location", "count"),
            )
            br_sort_cols = [sort_wk_col, "TOTAL"] if sort_wk_col != "TOTAL" else ["TOTAL"]
            br_grp = br_grp.sort_values(by=br_sort_cols, ascending=[False] * len(br_sort_cols))

            sum_sort_wk = int(br_grp[sort_wk_col].sum()) if sort_wk_col in br_grp.columns else sub_total
            denom_br = sum_sort_wk if sum_sort_wk > 0 else sub_total

            br_table_rows = ""
            br_nested_html = ""
            for br_idx, (br_name, br_r) in enumerate(br_grp.iterrows(), 1):
                numer = int(br_r[sort_wk_col]) if sum_sort_wk > 0 else int(br_r["TOTAL"])
                share_str = f"{(numer / denom_br) * 100:.1f}%" if denom_br > 0 and numer > 0 else ""
                night_td = (
                    f"<td style='color: #1E3A8A; font-weight: 700;'>{_fmt_vis(br_r['NIGHT'], True)}</td>"
                    if include_night
                    else ""
                )
                br_table_rows += (
                    f"<tr>"
                    f"<td>{br_idx}</td>"
                    f"<td style='text-align: left; font-weight: 700; color: #0D4785;'>{_esc(br_name)}</td>"
                    f"<td>{_fmt_vis(br_r['W1'], show_w1)}</td>"
                    f"<td>{_fmt_vis(br_r['W2'], show_w2)}</td>"
                    f"<td>{_fmt_vis(br_r['W3'], show_w3)}</td>"
                    f"<td>{_fmt_vis(br_r['W4'], show_w4)}</td>"
                    f"<td style='font-weight: 700;'>{_fmt_vis(br_r['TOTAL'], True)}</td>"
                    f"<td style='font-weight: 600; color: #475569;'>{_fmt_vis(br_r['UNIQ_TID'], True)}</td>"
                    f"<td style='font-weight: 700; color: #0D4785;'>{share_str}</td>"
                    f"{night_td}"
                    f"</tr>"
                )

                df_br_tids = piv_tid[piv_tid["Branch"] == br_name]
                if selected_week != "TOTAL" and int(br_r[selected_week]) > 0:
                    wk_chip_txt = f"{selected_week}: {int(br_r[selected_week])} ({share_str})"
                else:
                    wk_chip_txt = f"Σ {curr_short}: {int(br_r['TOTAL'])} ({share_str})"

                mlm_br_chip = (
                    f"<span class='drill-chip night'>Night {int(br_r['NIGHT'])}</span>"
                    if include_night and int(br_r["NIGHT"]) > 0
                    else ""
                )
                br_nested_html += (
                    f"<details class='branch-drill'>"
                    f"<summary title='Click to view {_esc(label)} TID list in {_esc(br_name)}'>"
                    f"<span class='drill-left'><span class='br-rank-num'>#{br_idx}</span><span class='br-rank-name'>{_esc(br_name)}</span></span>"
                    f"<span class='drill-right'>"
                    f"<span class='drill-chip warn'>{_esc(wk_chip_txt)}</span>"
                    f"<span class='drill-chip'>{int(br_r['UNIQ_TID'])} TIDs</span>"
                    f"{mlm_br_chip}"
                    f"<span class='drill-chevron'>&#9662;</span>"
                    f"</span>"
                    f"</summary>"
                    f"{render_tid_subtable(df_br_tids, show_branch_col=False)}"
                    f"</details>"
                )

            br_rank_table_html = (
                f"<div class='drill-table-wrap'>"
                f"<table class='dash-table drill-table'>"
                f"<tr>"
                f"<th style='width: 5%;'>No</th>"
                f"<th style='text-align: left; width: 24%;'>Branch</th>"
                f"<th>W1</th><th>W2</th><th>W3</th><th>W4</th>"
                f"<th>Σ {_esc(curr_short)}</th>"
                f"<th>Unique TID</th>"
                f"<th>{wk_share_lbl}</th>"
                f"{night_th}"
                f"</tr>{br_table_rows}</table></div>"
            )
            inner_html = (
                f"{br_rank_table_html}"
                f"<div class='branch-drill-hdr'>"
                f"<span>TID Drilldown by Branch (Click Branch Name)</span>"
                f"<span style='font-weight: 500; text-transform: none;'>Hover TID row to view SLM Visit</span>"
                f"</div>"
                f"{br_nested_html}"
            )

        drill_blocks_html += (
            f"<details class='prob-drill'>"
            f"<summary title='Click to view branch ranking &amp; TID drilldown for {_esc(label)}'>"
            f"<span class='drill-left'>{sla_pill_html}<span>{_esc(label)}</span></span>"
            f"<span class='drill-right'>{chips_html}<span class='drill-chevron'>&#9662;</span></span>"
            f"</summary>"
            f"{inner_html}"
            f"</details>"
        )

    drill_section_html = ""
    if drill_blocks_html:
        sort_lbl = f"Σ {curr_short}" if selected_week == "TOTAL" else selected_week
        hdr_left = "Detail Drilldown by TID (Click Problem Type)" if is_branch_mode else "Branch Ranking &amp; TID Drilldown (Click Problem Type)"
        hdr_right = "Hover TID row for SLM Visit" if is_branch_mode else f"Sorted by Highest {_esc(sort_lbl)} Branch Ranking"
        drill_section_html = (
            f"<div class='drill-section-hdr'>"
            f"<span>{hdr_left}</span>"
            f"<span style='font-weight: 500; text-transform: none; color: #64748B;'>{hdr_right}</span>"
            f"</div>"
            f"{drill_blocks_html}"
        )

    badge_text = f"{len(ordered_keys)} Types • {grand_total} Hits • {grand_uniq_tid} TIDs"
    return (
        f"<details class='breakdown-acc'>"
        f"<summary title='Click to expand/collapse problem type breakdown &amp; branch/TID ranking'>"
        f"<span style='display:flex; align-items:center; gap:6px;'><span class='acc-title'>{_esc(title_label)}</span>{branch_pill_html}</span>"
        f"<span class='acc-right'><span class='acc-badge'>{_esc(badge_text)}</span><span class='acc-chevron'>&#9662;</span></span>"
        f"</summary>"
        f"<div class='table-scroll' style='max-height: unset; overflow-x: auto; border: none; border-radius: 0; box-shadow: none; margin-bottom: 0;'>"
        f"<table class='dash-table'>{header_html}{rows_html}</table>"
        f"</div>"
        f"{drill_section_html}"
        f"</details>"
    )


# ==========================================
# 2. TID DATE & TIME TIMELINE RENDERER (SHARED)
# ==========================================
def _render_tid_chronology_body(
    cat_label,
    cat_upper,
    tid_val,
    df_curr_all,
    focus_week,
    curr_meta,
    loc_map,
    br_map,
    dict_slm_tgl,
    dict_slm_act,
    is_mri=False,
    key_prefix="tid_dlg",
):
    is_portal_cat = cat_upper in ("OUT FLM", "DF REPEAT")
    is_out_flm = cat_upper == "OUT FLM"
    badge_label = f"MRI • {cat_label}" if is_mri else cat_label

    loc = loc_map.get(tid_val, "-")
    br = br_map.get(tid_val, "-")
    slm_date = dict_slm_tgl.get(tid_val, "-")
    slm_act = dict_slm_act.get(tid_val, "No recent technician visit log")

    st.markdown(
        f"<div class='modal-banner'>"
        f"<div class='modal-banner-top'>"
        f"<span class='modal-cat-pill'>{_esc(badge_label)}</span>"
        f"<span class='modal-banner-title'>TID Timeline — {_esc(tid_val)}</span>"
        f"</div>"
        f"<div class='modal-banner-sub'><strong>{_esc(loc)}</strong> &nbsp;&bull;&nbsp; Branch: <strong>{_esc(br)}</strong></div>"
        f"</div>",
        unsafe_allow_html=True,
    )

    has_wk_toggle = focus_week in WEEK_RANK
    col_sum_area, col_sw_area = st.columns([7.2, 2.8])
    with col_sw_area:
        if has_wk_toggle:
            all_lbl = f"All {curr_meta['short']}"
            scope_choice = st.radio(
                "TimelineScope",
                [focus_week, all_lbl],
                horizontal=True,
                index=0,
                key=f"{key_prefix}_scope_{cat_upper}_{tid_val}_{focus_week}",
                label_visibility="collapsed",
            )
            use_week_only = scope_choice == focus_week
        else:
            use_week_only = False
            scope_choice = f"All {curr_meta['short']}"

    df_tid = df_curr_all[df_curr_all["TID"] == tid_val].copy() if not df_curr_all.empty else pd.DataFrame()
    if not df_tid.empty and use_week_only:
        df_tid = df_tid[df_tid["WEEK_CLN"] == focus_week]

    total_hits = 0
    total_night = 0
    distinct_days = set()
    table_html = ""

    if is_portal_cat:
        day_groups = {}
        if not df_tid.empty:
            for _, r in df_tid.iterrows():
                day_num = int(r["DAY_NUM"]) if "DAY_NUM" in df_tid.columns and pd.notna(r["DAY_NUM"]) else 0
                wk = str(r["WEEK_CLN"] or "")
                hhmm = str(r["TIME_HHMM"] or "") if "TIME_HHMM" in df_tid.columns else ""
                prob = str(r["DETAIL_PROBLEM"] or "") or "OTHER"

                dk = (day_num, wk)
                if dk not in day_groups:
                    day_groups[dk] = {"day": day_num, "wk": wk, "count": 0, "times": [], "probs": {}}
                g = day_groups[dk]
                g["count"] += 1
                total_hits += 1
                if day_num > 0:
                    distinct_days.add(day_num)
                if hhmm:
                    is_n = is_out_flm and _is_night_hhmm(hhmm)
                    if is_n:
                        total_night += 1
                    g["times"].append((hhmm, is_n))
                g["probs"][prob] = g["probs"].get(prob, 0) + 1

        sorted_keys = sorted(day_groups.keys(), key=lambda x: (x[0], WEEK_RANK.get(x[1], 9)))
        rows_html = ""
        for dk in sorted_keys:
            g = day_groups[dk]
            g["times"].sort(key=lambda x: x[0])
            if g["times"]:
                t_chips = []
                for t_str, is_n in g["times"]:
                    night_cls = " night" if is_n else ""
                    t_chips.append(f"<span class='tid-time-chip{night_cls}'>{_esc(t_str)}</span>")
                times_html = "<div class='tid-time-wrap'>" + "".join(t_chips) + "</div>"
            else:
                times_html = "<span style='color:#94A3B8;'>-</span>"

            p_items = list(g["probs"].items())
            p_tags = []
            for pk, cnt in p_items:
                fast_cls = " fast" if (is_out_flm and pk in OUT_FLM_30M_SET) else ""
                p_lbl = PROBLEM_DISPLAY_MAP.get(pk, pk)
                cnt_sfx = f" ({cnt}x)" if (len(p_items) > 1 or cnt > 1) else ""
                p_tags.append(f"<span class='tid-prob-tag{fast_cls}'>{_esc(p_lbl)}{cnt_sfx}</span>")
            probs_html = "<div class='tid-prob-wrap'>" + "".join(p_tags) + "</div>"

            hit_cls = " heavy" if g["count"] >= 3 else ""
            date_lbl = _format_active_date_label(g["day"], curr_meta)
            rows_html += (
                f"<tr>"
                f"<td style='text-align:left; font-weight:700; white-space:nowrap;'>{_esc(date_lbl)}</td>"
                f"<td><span class='tid-wk-pill'>{_esc(g['wk'])}</span></td>"
                f"<td><span class='tid-day-hit{hit_cls}'>{g['count']}x</span></td>"
                f"<td style='text-align:left;'>{times_html}</td>"
                f"<td style='text-align:left;'>{probs_html}</td>"
                f"</tr>"
            )

        if not rows_html:
            rows_html = f"<tr><td colspan='5' style='padding:14px; color:#64748B; font-style:italic;'>No incidents recorded in {_esc(scope_choice)}.</td></tr>"

        table_html = (
            f"<div class='modal-table-wrap'><table class='dash-table modal-table'>"
            f"<tr>"
            f"<th style='text-align:left; width:22%;'>Date</th>"
            f"<th style='width:9%;'>Week</th>"
            f"<th style='width:10%;'>Hits</th>"
            f"<th style='text-align:left; width:35%;'>Capture Time (WIB)</th>"
            f"<th style='text-align:left; width:24%;'>Problem Type</th>"
            f"</tr>{rows_html}</table></div>"
        )
    else:
        daily_rows = []
        if not df_tid.empty and "DAY_NUM" in df_tid.columns:
            grp = df_tid.groupby(["DAY_NUM", "WEEK_CLN"], as_index=False)["VAL_METRIC"].sum()
            grp = grp.sort_values(by=["DAY_NUM", "WEEK_CLN"])
            for _, r in grp.iterrows():
                d_num = int(r["DAY_NUM"])
                cnt = int(r["VAL_METRIC"])
                if cnt <= 0:
                    continue
                total_hits += cnt
                if d_num > 0:
                    distinct_days.add(d_num)
                daily_rows.append((d_num, str(r["WEEK_CLN"]), cnt))

        metric_hdr = "Complaints" if cat_upper == "COMPLAIN" else "Incidents"
        rows_html = ""
        for d_num, wk, cnt in daily_rows:
            pct_str = f"{(cnt / total_hits) * 100:.1f}%" if total_hits > 0 else ""
            hit_cls = " heavy" if cnt >= 3 else ""
            date_lbl = _format_active_date_label(d_num, curr_meta)
            rows_html += (
                f"<tr>"
                f"<td style='text-align:left; font-weight:700;'>{_esc(date_lbl)}</td>"
                f"<td><span class='tid-wk-pill'>{_esc(wk)}</span></td>"
                f"<td><span class='tid-day-hit{hit_cls}'>{cnt:,}x</span></td>"
                f"<td style='font-weight:700; color:#0D4785;'>{pct_str}</td>"
                f"</tr>"
            )
        if not rows_html:
            rows_html = f"<tr><td colspan='4' style='padding:14px; color:#64748B; font-style:italic;'>No incidents recorded in {_esc(scope_choice)}.</td></tr>"

        table_html = (
            f"<div class='modal-table-wrap'><table class='dash-table modal-table'>"
            f"<tr>"
            f"<th style='text-align:left; width:42%;'>Date</th>"
            f"<th style='width:16%;'>Week</th>"
            f"<th style='width:24%;'>{metric_hdr}</th>"
            f"<th style='width:18%;'>Share</th>"
            f"</tr>{rows_html}</table></div>"
        )

    hit_unit = "Complaints" if cat_upper == "COMPLAIN" else "Incidents"
    day_cnt_lbl = "1 Day" if len(distinct_days) == 1 else f"{len(distinct_days)} Days"
    if is_out_flm and total_hits > 0 and total_night > 0:
        night_pct_round = round((total_night / total_hits) * 100)
        night_chip = (
            f"<span class='modal-chip night' title='Incidents between 21:00-06:00 WIB'>"
            f"Night Shift: {total_night}x ({night_pct_round}%)</span>"
        )
    else:
        night_chip = ""

    with col_sum_area:
        st.markdown(
            f"<div class='modal-kpi-row'>"
            f"<span class='modal-chip accent'>{_esc(scope_choice)}: {total_hits:,} {hit_unit}</span>"
            f"<span class='modal-chip'>across {day_cnt_lbl}</span>"
            f"{night_chip}"
            f"</div>",
            unsafe_allow_html=True,
        )

    st.markdown(
        f"<div class='modal-slm-strip'>"
        f"<span class='modal-slm-tag'>Last SLM Visit</span>"
        f"<strong>{_esc(slm_date)}</strong>"
        f"<span style='color:#B6C6D8;'>|</span>"
        f"<span>{_esc(slm_act)}</span>"
        f"</div>",
        unsafe_allow_html=True,
    )
    st.markdown(table_html, unsafe_allow_html=True)

    foot_note = (
        "Dark blue time chips = Night Shift (21:00-06:00 WIB) • Red counts = ≥ 3x in a single day"
        if is_out_flm
        else f"Red counts = ≥ 3x in a single day • Source: AIMS_Master_V2 ({curr_meta['label']})"
    )
    st.markdown(f"<div class='modal-foot-note'>{_esc(foot_note)}</div>", unsafe_allow_html=True)


# ==========================================
# 3. TID TIMELINE POP-UP DIALOG (4 HIGHLIGHTS & MRI)
# ==========================================
@st.dialog("TID Incident Timeline", width="large")
def show_tid_chronology_dialog(
    cat_label,
    cat_upper,
    df_curr_all,
    tid_options_meta,
    selected_week,
    curr_meta,
    loc_map,
    br_map,
    dict_slm_tgl,
    dict_slm_act,
    is_mri=False,
):
    """Center-screen modal to inspect incident dates, capture times (WIB), and problem types per TID."""
    if not tid_options_meta:
        st.info("No TID list available for the selected period/week/branch.")
        return

    tid_list = [item[0] for item in tid_options_meta]
    label_map = {item[0]: item[1] for item in tid_options_meta}
    mri_tag = "mri" if is_mri else "hl"

    chosen_tid = st.selectbox(
        "Select a TID to inspect its timeline",
        options=tid_list,
        format_func=lambda t: label_map.get(t, t),
        index=0,
        key=f"dlg_tid_pick_{cat_upper}_{mri_tag}_{selected_week}",
        label_visibility="collapsed",
    )

    _render_tid_chronology_body(
        cat_label=cat_label,
        cat_upper=cat_upper,
        tid_val=chosen_tid,
        df_curr_all=df_curr_all,
        focus_week=selected_week,
        curr_meta=curr_meta,
        loc_map=loc_map,
        br_map=br_map,
        dict_slm_tgl=dict_slm_tgl,
        dict_slm_act=dict_slm_act,
        is_mri=is_mri,
        key_prefix="standalone_tid",
    )


# ==========================================
# 4. RISK TIER DRILLDOWN DIALOG + RECURRENCE DETECTOR
#    (2-way jump to TID Timeline + ← Back to Tiers button)
# ==========================================
def _tier_jump_to_tid(tid_val, focus_wk):
    st.session_state["_tier_dlg_subview"] = "tid"
    st.session_state["_tier_dlg_tid"] = tid_val
    st.session_state["_tier_dlg_focus_wk"] = focus_wk


def _tier_back_to_list():
    st.session_state["_tier_dlg_subview"] = "tier"


@st.dialog("TID Risk Tiers Drilldown", width="large")
def show_risk_tier_dialog(
    cat_label,
    cat_upper,
    df_curr_all_scope,
    df_prev_scope,
    active_weeks,
    present_weeks,
    selected_week,
    curr_meta,
    prev_meta,
    loc_map,
    br_map,
    dict_slm_tgl,
    dict_slm_act,
    branch_tag="",
):
    """Risk Tier Drilldown Modal V14 (4 Highlight Slides):
    - Automatic Pareto + Column Picker (Prev / W1-W4 / Σ) + Tier Picker (>3x / 2-3x / 1x)
    - Recurrence Pattern Detector (Chronic >3x, Active Every Week, Escalating, New Cases, Carry-Over, 1D Long-Aging)
    - By TID tab (highlights >3 cells in red) | By Branch tab
    - Direct jump to TID Incident Timeline & ← Back to Tiers button
    """
    subview = st.session_state.get("_tier_dlg_subview", "tier")
    if subview == "tid":
        tid_jump = st.session_state.get("_tier_dlg_tid", "")
        focus_wk = st.session_state.get("_tier_dlg_focus_wk", selected_week)
        c_back, _ = st.columns([2.6, 7.4])
        with c_back:
            st.button("← Back to Tiers", key="btn_back_to_tier_modal", on_click=_tier_back_to_list)
        if tid_jump:
            _render_tid_chronology_body(
                cat_label=cat_label,
                cat_upper=cat_upper,
                tid_val=tid_jump,
                df_curr_all=df_curr_all_scope,
                focus_week=focus_wk,
                curr_meta=curr_meta,
                loc_map=loc_map,
                br_map=br_map,
                dict_slm_tgl=dict_slm_tgl,
                dict_slm_act=dict_slm_act,
                is_mri=False,
                key_prefix="from_tier_tid",
            )
        return

    prev_map = (
        df_prev_scope[df_prev_scope["TID"] != ""].groupby("TID")["VAL_METRIC"].sum().astype(int).to_dict()
        if not df_prev_scope.empty
        else {}
    )

    if not df_curr_all_scope.empty:
        df_cur_valid = df_curr_all_scope[df_curr_all_scope["TID"] != ""].copy()
        piv = df_cur_valid.pivot_table(
            index="TID", columns="WEEK_CLN", values="VAL_METRIC", aggfunc="sum", fill_value=0
        )
        for w in ["W1", "W2", "W3", "W4"]:
            if w not in piv.columns:
                piv[w] = 0
        piv = piv[["W1", "W2", "W3", "W4"]].astype(int)
    else:
        df_cur_valid = pd.DataFrame()
        piv = pd.DataFrame(columns=["W1", "W2", "W3", "W4"])

    all_tids = sorted(set(piv.index.tolist()) | set(prev_map.keys()))
    if not all_tids:
        st.info("No TID data available for the selected category/branch.")
        return

    visible_weeks = [w for w in active_weeks if w in present_weeks] if present_weeks else active_weeks
    eval_weeks = visible_weeks if visible_weeks else active_weeks

    col_options = ["cum"] + [w for w in ["W1", "W2", "W3", "W4"] if w in active_weeks] + ["prev"]
    cum_lbl = f"Σ {curr_meta['short']} (thru {selected_week})" if selected_week != "TOTAL" else f"Σ {curr_meta['short']}"
    col_label_map = {
        "cum": cum_lbl,
        "W1": f"W1 {curr_meta['short']}",
        "W2": f"W2 {curr_meta['short']}",
        "W3": f"W3 {curr_meta['short']}",
        "W4": f"W4 {curr_meta['short']}",
        "prev": f"{prev_meta['short']} (prev)",
    }

    c_col, c_tier, c_tab = st.columns([3.4, 2.8, 3.8])
    with c_col:
        col_key = st.selectbox(
            "Period / Column",
            options=col_options,
            format_func=lambda k: col_label_map.get(k, k),
            index=0,
            key=f"tier_col_{cat_upper}_{selected_week}",
            label_visibility="collapsed",
        )
    with c_tier:
        tier_key = st.selectbox(
            "Risk Tier",
            options=["tgt3", "t23", "t1"],
            format_func=lambda k: f"Tier: {TIER_LABEL_MAP[k]}",
            index=0,
            key=f"tier_lvl_{cat_upper}_{selected_week}",
            label_visibility="collapsed",
        )
    with c_tab:
        active_tab = st.radio(
            "TierTab",
            ["By TID", "By Branch"],
            horizontal=True,
            index=0,
            key=f"tier_tab_{cat_upper}_{selected_week}",
            label_visibility="collapsed",
        )

    is_out_flm = cat_upper == "OUT FLM"
    is_weekly_col = col_key in WEEK_RANK
    cur_col_rank = WEEK_RANK.get(col_key, 0)

    day_count_map = {}
    if col_key != "prev" and not df_cur_valid.empty and "DAY_NUM" in df_cur_valid.columns:
        if is_weekly_col:
            df_d_sub = df_cur_valid[(df_cur_valid["WEEK_CLN"] == col_key) & (df_cur_valid["DAY_NUM"] > 0)]
        else:
            df_d_sub = df_cur_valid[(df_cur_valid["WEEK_CLN"].isin(active_weeks)) & (df_cur_valid["DAY_NUM"] > 0)]
        if not df_d_sub.empty:
            day_count_map = df_d_sub.groupby("TID")["DAY_NUM"].nunique().astype(int).to_dict()

    total_scope_col_hits = 0
    tier_total_hits = 0
    items = []

    for tid in all_tids:
        prev_v = int(prev_map.get(tid, 0))
        if tid in piv.index:
            w1 = int(piv.loc[tid, "W1"])
            w2 = int(piv.loc[tid, "W2"])
            w3 = int(piv.loc[tid, "W3"])
            w4 = int(piv.loc[tid, "W4"])
        else:
            w1 = w2 = w3 = w4 = 0

        wk_vals = {"W1": w1, "W2": w2, "W3": w3, "W4": w4}
        cum_v = sum(wk_vals[w] for w in active_weeks)
        target_v = prev_v if col_key == "prev" else (cum_v if col_key == "cum" else wk_vals[col_key])

        if target_v > 0:
            total_scope_col_hits += target_v
        if not _matches_tier(target_v, tier_key):
            continue

        tier_total_hits += target_v
        day_cnt = int(day_count_map.get(tid, 0))
        gt3_wks = sum(1 for w in eval_weeks if wk_vals[w] > 3)
        act_wks = sum(1 for w in eval_weeks if wk_vals[w] > 0)

        flags = {}
        badges = []

        if is_weekly_col:
            if cur_col_rank >= 2:
                prior_wks = ["W1", "W2", "W3", "W4"][: cur_col_rank - 1]
                prior_vals = [wk_vals[w] for w in prior_wks]
                had_prior_gt3 = any(v > 3 for v in prior_vals)
                had_prior_any = any(v > 0 for v in prior_vals)
                all_prior_act = all(v > 0 for v in prior_vals)

                if had_prior_gt3:
                    flags["repeatGt3"] = True
                    badges.append(("Recurring >3x", "red"))
                elif had_prior_any:
                    flags["escalate"] = True
                    badges.append(("Escalating" if tier_key == "tgt3" else "Repeated", "orange"))
                else:
                    flags["newCase"] = True
                    badges.append((f"New in {col_key}", "blue"))

                if all_prior_act:
                    flags["everyWeek"] = True
                    if not had_prior_gt3:
                        badges.append(("Every Week", "orange"))
                if prev_v > 3:
                    flags["carryNov"] = True
                    badges.append((f"Carry {prev_meta['short']}", "purple"))
            else:
                if prev_v > 3:
                    flags["carryNov"] = True
                    badges.append((f"Carry {prev_meta['short']} >3x", "purple"))
                elif prev_v > 0:
                    flags["escalate"] = True
                    badges.append((f"Cont. {prev_meta['short']}", "orange"))
                else:
                    flags["newCase"] = True
                    badges.append(("New in W1", "blue"))
        elif col_key == "cum":
            if gt3_wks >= 2:
                flags["repeatGt3"] = True
                badges.append((f"Chronic >3x ({gt3_wks} Wks)", "red"))
            if len(eval_weeks) >= 2 and act_wks == len(eval_weeks):
                flags["everyWeek"] = True
                badges.append(("Every Week", "orange"))
            if prev_v > 3:
                flags["carryNov"] = True
                badges.append((f"Carry {prev_meta['short']}", "purple"))
            if act_wks == 1 and target_v > 3:
                flags["singleSpike"] = True
                badges.append(("1-Wk Spike", "blue"))
        elif col_key == "prev":
            if cum_v > 3:
                flags["stillGt3"] = True
                badges.append((f"Still >3x {curr_meta['short']}", "red"))
            elif cum_v > 0:
                flags["stillActive"] = True
                badges.append(("Reduced (1-3x)", "orange"))
            else:
                flags["resolved"] = True
                badges.append(("Resolved (0)", "teal"))

        if is_out_flm and col_key != "prev" and tier_key != "t1" and day_cnt > 0:
            if day_cnt == 1:
                flags["longAging"] = True
                badges.append(("1D Long-Aging", "indigo"))
            else:
                flags["multiDay"] = True

        items.append(
            {
                "tid": tid,
                "location": loc_map.get(tid, "-"),
                "branch": br_map.get(tid, "-"),
                "visit_date": dict_slm_tgl.get(tid, "-"),
                "action": dict_slm_act.get(tid, "No recent technician visit log"),
                "prev": prev_v,
                "W1": w1,
                "W2": w2,
                "W3": w3,
                "W4": w4,
                "cum": cum_v,
                "target": target_v,
                "days": day_cnt,
                "gt3_wks": gt3_wks,
                "flags": flags,
                "badges": badges,
            }
        )

    items.sort(key=lambda x: (-x["target"], -x["gt3_wks"], -x["cum"], -x["prev"], x["tid"]))

    scope_sub = f"Branch: {branch_tag}" if branch_tag else "National Scale"
    tier_lbl = TIER_LABEL_MAP[tier_key]
    pareto_pct = (tier_total_hits / total_scope_col_hits * 100.0) if total_scope_col_hits > 0 else 0.0
    hit_unit = "complaints" if cat_upper == "COMPLAIN" else "hits"
    cat_pill_cls = "modal-cat-pill risk-red" if tier_key == "tgt3" else "modal-cat-pill"
    pareto_chip_cls = "modal-chip danger" if tier_key == "tgt3" else "modal-chip accent"

    st.markdown(
        f"<div class='modal-banner'>"
        f"<div class='modal-banner-top'>"
        f"<span class='{cat_pill_cls}'>{_esc(cat_label)} &bull; {_esc(tier_lbl)}</span>"
        f"<span class='modal-banner-title'>Risk Tier Drilldown — {_esc(col_label_map[col_key])}</span>"
        f"</div>"
        f"<div class='modal-banner-sub'><strong>{_esc(scope_sub)}</strong> &nbsp;&bull;&nbsp; Detects chronic &gt;3x TIDs across weeks &amp; carry-over trends</div>"
        f"</div>",
        unsafe_allow_html=True,
    )

    def cnt_flag(fk):
        return sum(1 for it in items if it["flags"].get(fk))

    filter_defs = [("all", f"All ({len(items)})")]
    if is_weekly_col:
        if cur_col_rank >= 2:
            lbl_esc = "Escalating (1-3x)" if tier_key == "tgt3" else "Repeated"
            filter_defs.extend([
                ("repeatGt3", f"🔴 Recurring >3x ({cnt_flag('repeatGt3')})"),
                ("escalate", f"🟠 {lbl_esc} ({cnt_flag('escalate')})"),
                ("newCase", f"🔵 New Cases ({cnt_flag('newCase')})"),
                ("everyWeek", f"🟠 Every Week ({cnt_flag('everyWeek')})"),
                ("carryNov", f"🟣 Carry {prev_meta['short']} ({cnt_flag('carryNov')})"),
            ])
        else:
            filter_defs.extend([
                ("carryNov", f"🟣 Carry {prev_meta['short']} >3x ({cnt_flag('carryNov')})"),
                ("escalate", f"🟠 Cont. {prev_meta['short']} ({cnt_flag('escalate')})"),
                ("newCase", f"🔵 New Cases ({cnt_flag('newCase')})"),
            ])
    elif col_key == "cum":
        filter_defs.extend([
            ("repeatGt3", f"🔴 Chronic >3x ≥2Wks ({cnt_flag('repeatGt3')})"),
            ("everyWeek", f"🟠 Active Every Week ({cnt_flag('everyWeek')})"),
            ("carryNov", f"🟣 Carry-Over {prev_meta['short']} ({cnt_flag('carryNov')})"),
        ])
        if tier_key == "tgt3":
            filter_defs.append(("singleSpike", f"🔵 1-Wk Spike ({cnt_flag('singleSpike')})"))
    elif col_key == "prev":
        filter_defs.extend([
            ("stillGt3", f"🔴 Still >3x {curr_meta['short']} ({cnt_flag('stillGt3')})"),
            ("stillActive", f"🟠 Reduced 1-3x ({cnt_flag('stillActive')})"),
            ("resolved", f"🟢 Resolved 0 ({cnt_flag('resolved')})"),
        ])

    show_day_split = is_out_flm and col_key != "prev" and tier_key != "t1"
    if show_day_split:
        filter_defs.extend([
            ("longAging", f"🌙 1D Long-Aging ({cnt_flag('longAging')})"),
            ("multiDay", f"📅 Multi-Day ≥2D ({cnt_flag('multiDay')})"),
        ])

    f_keys = [fd[0] for fd in filter_defs]
    f_labels = {fd[0]: fd[1] for fd in filter_defs}

    if hasattr(st, "pills"):
        picked_f = st.pills(
            "PatternFilter",
            options=f_keys,
            format_func=lambda k: f_labels[k],
            default="all",
            selection_mode="single",
            key=f"tier_pills_{cat_upper}_{col_key}_{tier_key}_{selected_week}",
            label_visibility="collapsed",
        )
        active_filter = picked_f if picked_f in f_labels else "all"
    else:
        active_filter = st.selectbox(
            "Pattern Filter",
            options=f_keys,
            format_func=lambda k: f_labels[k],
            index=0,
            key=f"tier_sel_f_{cat_upper}_{col_key}_{tier_key}_{selected_week}",
            label_visibility="collapsed",
        )

    base_filtered = [it for it in items if active_filter == "all" or it["flags"].get(active_filter)]

    internal_br = "All Branches"
    if active_tab == "By TID" and not branch_tag and base_filtered:
        br_counts_int = {}
        for it in base_filtered:
            br_counts_int[it["branch"]] = br_counts_int.get(it["branch"], 0) + 1
        br_opts_int = ["All Branches"] + sorted(br_counts_int.keys(), key=lambda b: (-br_counts_int[b], b))
        c_kpi_l, c_br_int = st.columns([6.8, 3.2])
        with c_br_int:
            internal_br = st.selectbox(
                "ModalBranchFilter",
                options=br_opts_int,
                format_func=lambda b: "All Branches" if b == "All Branches" else f"{b} ({br_counts_int[b]} TIDs)",
                index=0,
                key=f"tier_br_int_{cat_upper}_{col_key}_{tier_key}_{active_filter}",
                label_visibility="collapsed",
            )
    else:
        c_kpi_l = st.container()

    filtered_items = (
        [it for it in base_filtered if it["branch"] == internal_br]
        if internal_br != "All Branches"
        else base_filtered
    )

    tampil_chip = (
        f"<span class='modal-chip accent'>Showing: {len(filtered_items):,} TIDs</span>"
        if (active_filter != "all" or internal_br != "All Branches")
        else ""
    )
    with c_kpi_l:
        st.markdown(
            f"<div class='modal-kpi-row'>"
            f"<span class='{pareto_chip_cls}'>{len(items):,} TIDs ({_esc(tier_lbl)})</span>"
            f"<span class='modal-chip'>Pareto: {tier_total_hits:,} of {total_scope_col_hits:,} {hit_unit} ({pareto_pct:.1f}%)</span>"
            f"{tampil_chip}"
            f"</div>",
            unsafe_allow_html=True,
        )

    if active_tab == "By Branch":
        br_agg = {}
        for it in base_filtered:
            bn = it["branch"]
            if bn not in br_agg:
                br_agg[bn] = {"tid_cnt": 0, "hits": 0, "rep": 0, "evwk": 0, "la": 0}
            g = br_agg[bn]
            g["tid_cnt"] += 1
            g["hits"] += it["target"]
            if it["flags"].get("repeatGt3") or it["flags"].get("stillGt3"):
                g["rep"] += 1
            if it["flags"].get("everyWeek"):
                g["evwk"] += 1
            if it["flags"].get("longAging"):
                g["la"] += 1

        br_sorted = sorted(br_agg.items(), key=lambda kv: (-kv[1]["tid_cnt"], -kv[1]["hits"], kv[0]))
        denom_t = len(base_filtered)
        la_th = "<th style='width:13%;'>1D Long-Aging</th>" if show_day_split else ""
        tot_metric_lbl = "Complaints" if cat_upper == "COMPLAIN" else "Hits"
        br_rows_html = ""
        for idx_b, (bn, g) in enumerate(br_sorted, 1):
            pct_t = f"{(g['tid_cnt'] / denom_t) * 100:.1f}%" if denom_t > 0 else ""
            la_td = f"<td>{_fmt_vis(g['la'], True)}</td>" if show_day_split else ""
            br_rows_html += (
                f"<tr>"
                f"<td>{idx_b}</td>"
                f"<td style='text-align:left; font-weight:700; color:#0D4785;'>{_esc(bn)}</td>"
                f"<td style='font-weight:700;'>{g['tid_cnt']:,}</td>"
                f"<td style='font-weight:700; color:#0D4785;'>{pct_t}</td>"
                f"<td style='font-weight:700;'>{g['hits']:,}</td>"
                f"<td style='color:#B91C1C; font-weight:700;'>{_fmt_vis(g['rep'], True)}</td>"
                f"<td style='color:#C2410C; font-weight:700;'>{_fmt_vis(g['evwk'], True)}</td>"
                f"{la_td}"
                f"</tr>"
            )
        if not br_rows_html:
            col_span_br = 8 if show_day_split else 7
            br_rows_html = f"<tr><td colspan='{col_span_br}' style='padding:14px; color:#64748B; font-style:italic;'>No branch data matches the selected filter.</td></tr>"

        st.markdown(
            f"<div class='modal-table-wrap'><table class='dash-table modal-table'>"
            f"<tr>"
            f"<th style='width:6%;'>No</th>"
            f"<th style='text-align:left; width:26%;'>Branch</th>"
            f"<th style='width:12%;'>TID Count</th>"
            f"<th style='width:11%;'>% Share</th>"
            f"<th style='width:12%;'>Total {tot_metric_lbl}</th>"
            f"<th style='width:11%;'>Recurring &gt;3x</th>"
            f"<th style='width:11%;'>Every Week</th>"
            f"{la_th}"
            f"</tr>{br_rows_html}</table></div>",
            unsafe_allow_html=True,
        )
    else:
        show_days_col = col_key != "prev"
        show_w1, show_w2 = "W1" in active_weeks, "W2" in active_weeks
        show_w3, show_w4 = "W3" in active_weeks, "W4" in active_weeks

        def wk_td_cls(wk_k, val):
            if val > 3:
                return " class='wk-hot'"
            if col_key == wk_k:
                return " class='wk-cur-col'"
            return ""

        def wk_th_cls(wk_k):
            return "wk-cur-col" if col_key == wk_k else ""

        tid_rows_html = ""
        for idx_t, it in enumerate(filtered_items, 1):
            if it["badges"]:
                p_spans = [f"<span class='pola-badge {cls}'>{_esc(txt)}</span>" for txt, cls in it["badges"]]
                pola_html = "<div class='pola-wrap'>" + "".join(p_spans) + "</div>"
            else:
                pola_html = "<span style='color:#94A3B8;'>-</span>"

            slm_tip = f"{it['visit_date']} — {it['action']}" if it["visit_date"] != "-" else it["action"]

            if show_days_col:
                day_color = "#3730A3" if (it["days"] == 1 and is_out_flm and it["target"] > 3) else "#334155"
                day_str = f"{it['days']}D" if it["days"] > 0 else "-"
                day_td = f"<td style='font-weight:700; color:{day_color};'>{day_str}</td>"
            else:
                day_td = ""

            cum_cls = " class='highlight-sum'" if col_key == "cum" else " style='font-weight:700;'"

            tid_rows_html += (
                f"<tr>"
                f"<td>{idx_t}</td>"
                f"<td class='tid-strong'>{_esc(it['tid'])}</td>"
                f"<td style='text-align:left; max-width:140px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap;' title='{_esc(it['location'])}'>{_esc(it['location'])}</td>"
                f"<td style='text-align:left; max-width:85px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap;' title='{_esc(it['branch'])}'>{_esc(it['branch'])}</td>"
                f"<td{wk_td_cls('prev', it['prev'])}>{_fmt_vis(it['prev'], True)}</td>"
                f"<td{wk_td_cls('W1', it['W1'])}>{_fmt_vis(it['W1'], show_w1)}</td>"
                f"<td{wk_td_cls('W2', it['W2'])}>{_fmt_vis(it['W2'], show_w2)}</td>"
                f"<td{wk_td_cls('W3', it['W3'])}>{_fmt_vis(it['W3'], show_w3)}</td>"
                f"<td{wk_td_cls('W4', it['W4'])}>{_fmt_vis(it['W4'], show_w4)}</td>"
                f"<td{cum_cls}>{_fmt_vis(it['cum'], True)}</td>"
                f"{day_td}"
                f"<td style='text-align:left;'>{pola_html}</td>"
                f"<td style='text-align:left; white-space:nowrap;' title='{_esc(slm_tip)}'>{_esc(it['visit_date'])}</td>"
                f"</tr>"
            )

        if not tid_rows_html:
            col_span_tid = 13 if show_days_col else 12
            tid_rows_html = f"<tr><td colspan='{col_span_tid}' style='padding:14px; color:#64748B; font-style:italic;'>No TIDs match the selected filter.</td></tr>"

        day_th = "<th style='width:5%;' title='Number of unique incident days in the selected column'>Days</th>" if show_days_col else ""
        st.markdown(
            f"<div class='modal-table-wrap'><table class='dash-table modal-table'>"
            f"<tr>"
            f"<th style='width:4%;'>No</th>"
            f"<th style='width:8.5%;'>TID</th>"
            f"<th style='text-align:left; width:17%;'>Location</th>"
            f"<th style='text-align:left; width:10.5%;'>Branch</th>"
            f"<th class='{wk_th_cls('prev')}' style='width:5%;'>{_esc(prev_meta['short'])}</th>"
            f"<th class='{wk_th_cls('W1')}' style='width:4.5%;'>W1</th>"
            f"<th class='{wk_th_cls('W2')}' style='width:4.5%;'>W2</th>"
            f"<th class='{wk_th_cls('W3')}' style='width:4.5%;'>W3</th>"
            f"<th class='{wk_th_cls('W4')}' style='width:4.5%;'>W4</th>"
            f"<th class='{wk_th_cls('cum')}' style='width:6%;'>Σ {_esc(curr_meta['short'])}</th>"
            f"{day_th}"
            f"<th style='text-align:left; width:16%;'>Pattern</th>"
            f"<th style='text-align:left; width:9.5%;' title='Hover date to view the latest SLM Visit action'>SLM Visit</th>"
            f"</tr>{tid_rows_html}</table></div>",
            unsafe_allow_html=True,
        )

        if filtered_items:
            c_pick, c_go = st.columns([7.5, 2.5])
            jump_opts = [it["tid"] for it in filtered_items]
            jump_lbls = {
                it["tid"]: f"{it['tid']} — {it['location']} ({it['branch']}) • {it['target']}x"
                for it in filtered_items
            }
            with c_pick:
                sel_jump_tid = st.selectbox(
                    "SelectTIDTimeline",
                    options=jump_opts,
                    format_func=lambda t: jump_lbls.get(t, t),
                    index=0,
                    key=f"tier_jump_sel_{cat_upper}_{col_key}_{tier_key}_{active_filter}_{internal_br}",
                    label_visibility="collapsed",
                )
            with c_go:
                focus_for_jump = col_key if is_weekly_col else "TOTAL"
                st.button(
                    "📅 View TID Timeline",
                    key="btn_jump_kronologi_from_tier",
                    use_container_width=True,
                    on_click=_tier_jump_to_tid,
                    args=(sel_jump_tid, focus_for_jump),
                )

    st.markdown(
        "<div class='modal-foot-note'><strong style='color:#B91C1C;'>Red</strong> cells = week with &gt; 3 incidents • Hover SLM Visit date to view Action</div>",
        unsafe_allow_html=True,
    )
