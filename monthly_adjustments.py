# ==============================================================================
# monthly_adjustments.py
# Backstage Control Center (Hidden Behind Discreet Ghost Button ⚙):
#   Tab 1: Update Action Plan & Follow-up Summary
#   Tab 2: Add Non-Destructive Manual Adjustments (+ / -, TID & Branch Level)
#   Tab 3: Manage / Delete Active Adjustments
#   Tab 4: 1-Click Executive Excel Pack Export (.xlsx)
# ==============================================================================

from datetime import datetime
import gspread
import numpy as np
import pandas as pd
import streamlit as st

from monthly_config import (
    ACTION_LABELS,
    CATEGORIES,
    LEGACY_SPREADSHEET_ID,
    SHEET_LEGACY_ADJUSTMENTS,
)
from monthly_data import (
    _clean_branch,
    _clean_tid,
    compute_metric_value,
    get_gspread_client,
    get_latest_input,
    load_dashboard_inputs,
    load_slm_visit_map,
    save_dashboard_input,
)
from monthly_export import build_monthly_excel_pack

ADJ_HEADERS = [
    "Adj_ID", "Timestamp", "Category", "Period",
    "Level", "Branch", "TID", "Delta", "Note",
]


# ==========================================
# 1. GOOGLE SHEETS STORAGE (AUTO-INIT SHEET)
# ==========================================
def _get_or_create_adj_sheet(client):
    sh = client.open_by_key(LEGACY_SPREADSHEET_ID)
    try:
        ws = sh.worksheet(SHEET_LEGACY_ADJUSTMENTS)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=SHEET_LEGACY_ADJUSTMENTS, rows=500, cols=len(ADJ_HEADERS))
        ws.append_row(ADJ_HEADERS)
        return ws

    if not ws.row_values(1):
        ws.append_row(ADJ_HEADERS)
    return ws


@st.cache_data(ttl=1800, show_spinner=False)
def load_manual_adjustments() -> pd.DataFrame:
    """Loads saved manual delta adjustments from Legacy DB without touching V2 DB."""
    client = get_gspread_client()
    if not client:
        return pd.DataFrame(columns=ADJ_HEADERS)
    try:
        sh = client.open_by_key(LEGACY_SPREADSHEET_ID)
        try:
            ws = sh.worksheet(SHEET_LEGACY_ADJUSTMENTS)
        except gspread.WorksheetNotFound:
            return pd.DataFrame(columns=ADJ_HEADERS)

        raw = ws.get_all_values()
        if len(raw) < 2:
            return pd.DataFrame(columns=ADJ_HEADERS)

        n_cols = len(ADJ_HEADERS)
        rows = []
        for r in raw[1:]:
            if any(str(x).strip() for x in r):
                rows.append(r[:n_cols] + [""] * max(0, n_cols - len(r)))

        if not rows:
            return pd.DataFrame(columns=ADJ_HEADERS)

        df = pd.DataFrame(rows, columns=ADJ_HEADERS)
        df["Delta"] = pd.to_numeric(df["Delta"], errors="coerce").fillna(0).astype(int)
        return df
    except Exception:
        return pd.DataFrame(columns=ADJ_HEADERS)


def save_manual_adjustment(
    category: str,
    period_str: str,
    level: str,
    branch: str,
    tid: str,
    delta: int,
    note: str = "",
) -> tuple[bool, str]:
    """Appends a new non-destructive delta adjustment record."""
    if int(delta) == 0:
        return False, "Adjustment delta cannot be 0."

    client = get_gspread_client()
    if not client:
        return False, "Google Sheets connection is unavailable."

    try:
        ws = _get_or_create_adj_sheet(client)
        now = datetime.now()
        adj_id = f"ADJ-{now.strftime('%Y%m%d%H%M%S%f')[:17]}"
        ws.append_row([
            adj_id,
            now.strftime("%Y-%m-%d %H:%M:%S"),
            str(category).strip(),
            str(period_str).strip(),
            str(level).strip().upper(),
            str(branch).strip().upper(),
            str(tid).strip().upper() if str(level).strip().upper() == "TID" else "",
            int(delta),
            str(note).strip(),
        ])
        load_manual_adjustments.clear()
        return True, f"Adjustment saved ({delta:+d})!"
    except Exception as e:
        return False, f"Failed to save adjustment: {e}"


def delete_manual_adjustment(adj_id: str) -> tuple[bool, str]:
    """Deletes a specific adjustment record by Adj_ID."""
    client = get_gspread_client()
    if not client:
        return False, "Google Sheets connection is unavailable."
    try:
        sh = client.open_by_key(LEGACY_SPREADSHEET_ID)
        ws = sh.worksheet(SHEET_LEGACY_ADJUSTMENTS)
        col_ids = ws.col_values(1)
        for row_idx, val in enumerate(col_ids, start=1):
            if str(val).strip() == str(adj_id).strip():
                ws.delete_rows(row_idx)
                load_manual_adjustments.clear()
                return True, f"Adjustment {adj_id} deleted."
        return False, "Adjustment ID not found."
    except Exception as e:
        return False, f"Failed to delete adjustment: {e}"


# ==========================================
# 2. IN-MEMORY OVERLAY ENGINE (AIRTIGHT MATH)
# ==========================================
def apply_manual_adjustments(
    df_master: pd.DataFrame,
    df_adj: pd.DataFrame,
    tid_meta_map: dict,
) -> pd.DataFrame:
    """Applies non-destructive + / - adjustments in memory on top of AIMS_Master_V2."""
    if df_master.empty:
        return df_master

    df = df_master.copy()
    df["_VAL"] = np.where(df["KATEGORI_KEY"] == "COMPLAIN", df["JUMLAH_COMPLAIN"], 1).astype(int)
    df["_IS_REAL_TID"] = True
    df["_IS_V2"] = True

    if df_adj is None or df_adj.empty:
        return df

    valid_cat_map = {cfg["exact_key"]: name for name, cfg in CATEGORIES.items()}

    adj = df_adj.copy()
    adj["CAT_KEY"] = adj["Category"].fillna("").astype(str).str.strip().str.upper()
    adj["PERIODE_OBJ"] = pd.to_datetime(
        adj["Period"].fillna("").astype(str).str.strip(),
        format="%Y-%m",
        errors="coerce",
    ).dt.to_period("M")
    adj["LEVEL_KEY"] = adj["Level"].fillna("").astype(str).str.strip().str.upper()
    adj["BRANCH_CLEAN"] = _clean_branch(adj["Branch"])
    adj["TID_CLEAN"] = _clean_tid(adj["TID"])
    adj["DELTA_INT"] = pd.to_numeric(adj["Delta"], errors="coerce").fillna(0).astype(int)

    adj = adj[
        adj["PERIODE_OBJ"].notna()
        & adj["CAT_KEY"].isin(valid_cat_map.keys())
        & (adj["DELTA_INT"] != 0)
    ]
    if adj.empty:
        return df

    v2_tid_meta = (
        df[df["TID"] != ""]
        .drop_duplicates(subset=["TID"], keep="last")
        .set_index("TID")[["CABANG", "LOKASI", "MERK"]]
        .to_dict("index")
    )

    # --- STEP A: TID-LEVEL DELTAS ---
    tid_adj = adj[(adj["LEVEL_KEY"] == "TID") & (adj["TID_CLEAN"] != "")]
    if not tid_adj.empty:
        tid_grouped = (
            tid_adj.groupby(["CAT_KEY", "PERIODE_OBJ", "TID_CLEAN"], as_index=False)
            .agg(DELTA_SUM=("DELTA_INT", "sum"), FALLBACK_BR=("BRANCH_CLEAN", "last"))
        )
        new_tid_rows = []
        for row in tid_grouped.itertuples(index=False):
            if row.DELTA_SUM == 0:
                continue

            mask = (
                (df["KATEGORI_KEY"] == row.CAT_KEY)
                & (df["Periode"] == row.PERIODE_OBJ)
                & (df["TID"] == row.TID_CLEAN)
            )
            base_val = int(df.loc[mask, "_VAL"].sum())
            target_val = max(0, base_val + int(row.DELTA_SUM))
            eff_delta = target_val - base_val
            if eff_delta == 0:
                continue

            if row.TID_CLEAN in v2_tid_meta:
                meta = v2_tid_meta[row.TID_CLEAN]
                branch = meta["CABANG"] or row.FALLBACK_BR
                lokasi = meta["LOKASI"] or "-"
                merk = meta["MERK"] or "-"
            elif row.TID_CLEAN in tid_meta_map:
                meta = tid_meta_map[row.TID_CLEAN]
                branch = meta["branch"] or row.FALLBACK_BR
                lokasi = meta["lokasi"] or "-"
                merk = meta["merk"] or "-"
            else:
                branch = row.FALLBACK_BR or "UNKNOWN"
                lokasi = "-"
                merk = "-"

            per = row.PERIODE_OBJ
            new_tid_rows.append({
                "TANGGAL": per.to_timestamp(),
                "PERIODE": str(per),
                "BULAN": per.strftime("%B"),
                "WEEK": "",
                "TID": row.TID_CLEAN,
                "LOKASI": lokasi,
                "CABANG": branch,
                "WAKTU INSERT": "",
                "KATEGORI": valid_cat_map.get(row.CAT_KEY, row.CAT_KEY),
                "JUMLAH_COMPLAIN": eff_delta if row.CAT_KEY == "COMPLAIN" else 0,
                "Status Project": "",
                "DETAIL_PROBLEM": "",
                "STATUS_GARANSI": "",
                "VENDOR_MESIN": "",
                "MERK": merk,
                "KATEGORI_KEY": row.CAT_KEY,
                "Periode": per,
                "_VAL": eff_delta,
                "_IS_REAL_TID": True,
                "_IS_V2": False,
            })

        if new_tid_rows:
            df = pd.concat([df, pd.DataFrame(new_tid_rows)], ignore_index=True)

    # --- STEP B: BRANCH-LEVEL DELTAS ---
    br_adj = adj[(adj["LEVEL_KEY"] == "BRANCH") & (adj["BRANCH_CLEAN"] != "")]
    if not br_adj.empty:
        br_grouped = (
            br_adj.groupby(["CAT_KEY", "PERIODE_OBJ", "BRANCH_CLEAN"], as_index=False)
            .agg(DELTA_SUM=("DELTA_INT", "sum"))
        )
        new_br_rows = []
        for row in br_grouped.itertuples(index=False):
            if row.DELTA_SUM == 0:
                continue

            mask = (
                (df["KATEGORI_KEY"] == row.CAT_KEY)
                & (df["Periode"] == row.PERIODE_OBJ)
                & (df["CABANG"] == row.BRANCH_CLEAN)
            )
            curr_val = int(df.loc[mask, "_VAL"].sum())
            target_val = max(0, curr_val + int(row.DELTA_SUM))
            eff_delta = target_val - curr_val
            if eff_delta == 0:
                continue

            per = row.PERIODE_OBJ
            new_br_rows.append({
                "TANGGAL": per.to_timestamp(),
                "PERIODE": str(per),
                "BULAN": per.strftime("%B"),
                "WEEK": "",
                "TID": "",
                "LOKASI": "",
                "CABANG": row.BRANCH_CLEAN,
                "WAKTU INSERT": "",
                "KATEGORI": valid_cat_map.get(row.CAT_KEY, row.CAT_KEY),
                "JUMLAH_COMPLAIN": eff_delta if row.CAT_KEY == "COMPLAIN" else 0,
                "Status Project": "",
                "DETAIL_PROBLEM": "",
                "STATUS_GARANSI": "",
                "VENDOR_MESIN": "",
                "MERK": "-",
                "KATEGORI_KEY": row.CAT_KEY,
                "Periode": per,
                "_VAL": eff_delta,
                "_IS_REAL_TID": False,
                "_IS_V2": False,
            })

        if new_br_rows:
            df = pd.concat([df, pd.DataFrame(new_br_rows)], ignore_index=True)

    return df


# ==========================================
# 3. BACKSTAGE CONTROL CENTER MODAL (@st.dialog)
# ==========================================
@st.dialog("Backstage Control Center (Presenter Only)", width="large")
def show_backstage_modal(
    df_effective: pd.DataFrame,
    df_adj: pd.DataFrame,
    available_periods: list,
    m1: pd.Period,
    m2: pd.Period,
    m3: pd.Period,
    m3_str: str,
    default_category: str,
    asset_pops: dict,
    tid_meta_map: dict,
    all_branches: list,
):
    st.caption(
        "Private presenter workspace — hidden from audience view. Manage Action Plans, "
        "non-destructive data adjustments (+ / -), and Executive Excel exports here."
    )

    tab_ap, tab_add, tab_manage, tab_export = st.tabs([
        "📝 Action Plan & Summary",
        "➕ Add Adjustment",
        f"📋 Active Adjustments ({len(df_adj)})",
        "📥 Export Excel Pack",
    ])

    cat_names = list(CATEGORIES.keys())
    default_cat_idx = cat_names.index(default_category) if default_category in cat_names else 0
    sorted_periods_desc = sorted(available_periods, reverse=True)
    period_ym_opts = [str(p) for p in sorted_periods_desc]
    period_label_opts = [p.strftime("%B %Y") for p in sorted_periods_desc]

    default_ym = str(m3)
    if default_ym not in period_ym_opts:
        period_ym_opts.insert(0, default_ym)
        period_label_opts.insert(0, m3_str)
    default_per_idx = period_ym_opts.index(default_ym)

    # ------------------ TAB 1: ACTION PLAN & FOLLOW-UP SUMMARY ------------------
    with tab_ap:
        df_inputs = load_dashboard_inputs()

        ap_c1, ap_c2 = st.columns(2, gap="medium")
        with ap_c1:
            ap_cat = st.selectbox("Category", cat_names, index=default_cat_idx, key="bs_ap_cat")
        with ap_c2:
            ap_per_label = st.selectbox("Review Period", period_label_opts, index=default_per_idx, key="bs_ap_per")

        cur_plan, cur_q1, cur_q2, cur_q3, cur_q4 = get_latest_input(df_inputs, ap_per_label, ap_cat)

        form_suffix = f"{ap_cat}_{ap_per_label}".replace(" ", "_")
        with st.form(key=f"bs_ap_form_{form_suffix}"):
            new_act = st.text_area(
                "Next Month Action Plan:",
                value=cur_plan,
                height=110,
                key=f"bs_ap_txt_{form_suffix}",
            )
            st.markdown("**Follow-up Summary Quantities:**")
            qa, qb = st.columns(2, gap="medium")
            new_q1 = qa.number_input(ACTION_LABELS[0], value=cur_q1, min_value=0, step=1, key=f"bs_q1_{form_suffix}")
            new_q2 = qb.number_input(ACTION_LABELS[1], value=cur_q2, min_value=0, step=1, key=f"bs_q2_{form_suffix}")
            new_q3 = qa.number_input(ACTION_LABELS[2], value=cur_q3, min_value=0, step=1, key=f"bs_q3_{form_suffix}")
            new_q4 = qb.number_input(ACTION_LABELS[3], value=cur_q4, min_value=0, step=1, key=f"bs_q4_{form_suffix}")

            if st.form_submit_button("Save Action Plan & Summary", type="primary", use_container_width=True):
                ok, msg = save_dashboard_input(ap_per_label, ap_cat, new_act, new_q1, new_q2, new_q3, new_q4)
                if ok:
                    st.success(msg)
                    st.rerun()
                else:
                    st.error(msg)

    # ------------------ TAB 2: ADD ADJUSTMENT ------------------
    with tab_add:
        adj_level = st.radio(
            "Adjustment Level",
            ["TID Level (Updates Overview, Tiering, Branch & Pop-up TIDs)", "Branch Level (Updates Overview & Branch Totals)"],
            horizontal=True,
            key="adj_level_selector",
        )
        is_tid_mode = adj_level.startswith("TID")

        c1, c2 = st.columns(2, gap="medium")
        with c1:
            sel_cat = st.selectbox("Category", cat_names, index=default_cat_idx, key="adj_cat_sel")
        with c2:
            sel_per_str = st.selectbox("Period (YYYY-MM)", period_ym_opts, index=default_per_idx, key="adj_per_sel")

        cat_key = CATEGORIES[sel_cat]["exact_key"]
        calc_method = CATEGORIES[sel_cat]["calc_method"]
        sel_per_obj = pd.Period(sel_per_str, freq="M")

        df_scope = df_effective[
            (df_effective["KATEGORI_KEY"] == cat_key)
            & (df_effective["Periode"] == sel_per_obj)
        ]

        chosen_branch = ""
        chosen_tid = ""
        current_count = 0

        if is_tid_mode:
            tid_entries = {}
            for t_id, meta in tid_meta_map.items():
                tid_entries[t_id] = f"{t_id}  |  {meta['branch']}  |  {meta['lokasi']} ({meta['merk']})"
            for row in df_effective[["TID", "CABANG", "LOKASI", "MERK"]].drop_duplicates(subset=["TID"]).itertuples(index=False):
                if row.TID and row.TID not in tid_entries:
                    tid_entries[row.TID] = f"{row.TID}  |  {row.CABANG}  |  {row.LOKASI} ({row.MERK})"

            sorted_tids = sorted(tid_entries.keys())
            sel_tid_display = st.selectbox(
                "Search & Select TID",
                options=sorted_tids,
                format_func=lambda t: tid_entries.get(t, t),
                key="adj_tid_sel",
            )
            chosen_tid = str(sel_tid_display).strip().upper()

            if chosen_tid in tid_meta_map:
                chosen_branch = tid_meta_map[chosen_tid]["branch"]
            else:
                match_br = df_effective.loc[df_effective["TID"] == chosen_tid, "CABANG"]
                chosen_branch = str(match_br.iloc[0]) if not match_br.empty else (all_branches[0] if all_branches else "")

            df_tid_curr = df_scope[df_scope["TID"] == chosen_tid]
            current_count = compute_metric_value(df_tid_curr, calc_method)
            st.info(
                f"**Target TID:** `{chosen_tid}`  |  **Branch:** `{chosen_branch}`  |  "
                f"**Current {sel_cat} Count ({sel_per_str}):** `{current_count}`"
            )
        else:
            branch_opts = sorted(set(all_branches + df_effective["CABANG"].dropna().unique().tolist()))
            branch_opts = [b for b in branch_opts if b and b != "NAN"]
            chosen_branch = st.selectbox("Select Branch", options=branch_opts, key="adj_branch_sel")

            df_br_curr = df_scope[df_scope["CABANG"] == chosen_branch]
            current_count = compute_metric_value(df_br_curr, calc_method)
            st.info(
                f"**Target Branch:** `{chosen_branch}`  |  "
                f"**Current {sel_cat} Total ({sel_per_str}):** `{current_count}`"
            )

        d1, d2 = st.columns([1, 2], gap="medium")
        with d1:
            delta_val = st.number_input(
                "Adjustment Delta (+ / -)",
                value=0,
                step=1,
                help="Positive (e.g. 5) to add, negative (e.g. -3) to subtract.",
                key="adj_delta_input",
            )
        with d2:
            note_val = st.text_input(
                "Internal Note (Optional, never shown to audience)",
                placeholder="e.g., Reconciliation with BRI manual ticket log",
                key="adj_note_input",
            )

        projected_val = max(0, current_count + int(delta_val))
        st.markdown(
            f"**Live Preview:** `{current_count}` &nbsp;→&nbsp; **`{projected_val}`** "
            f"(Delta: `{int(delta_val):+d}`)"
        )

        if st.button("Save Adjustment", type="primary", use_container_width=True, key="save_adj_btn"):
            ok, msg = save_manual_adjustment(
                category=sel_cat,
                period_str=sel_per_str,
                level="TID" if is_tid_mode else "BRANCH",
                branch=chosen_branch,
                tid=chosen_tid,
                delta=int(delta_val),
                note=note_val,
            )
            if ok:
                st.success(msg)
                st.rerun()
            else:
                st.error(msg)

    # ------------------ TAB 3: MANAGE / DELETE ADJUSTMENTS ------------------
    with tab_manage:
        if df_adj.empty:
            st.info("No manual adjustments recorded yet. Dashboard is displaying 100% pure AIMS_MASTER_V2_DB data.")
        else:
            filter_opt = st.radio(
                "View Scope",
                [f"Selected Period ({default_ym})", "All Periods"],
                horizontal=True,
                key="adj_view_scope",
            )
            df_show = df_adj.copy()
            if filter_opt.startswith("Selected"):
                df_show = df_show[df_show["Period"].astype(str).str.strip() == default_ym]

            if df_show.empty:
                st.info(f"No adjustments recorded for {default_ym}.")
            else:
                st.dataframe(
                    df_show[["Adj_ID", "Period", "Category", "Level", "Branch", "TID", "Delta", "Note"]],
                    use_container_width=True,
                    hide_index=True,
                )

                del_options = df_show["Adj_ID"].tolist()
                label_map = {
                    r.Adj_ID: (
                        f"{r.Adj_ID} | {r.Period} | {r.Category} | {r.Level} | "
                        f"{r.Branch}{(' - ' + r.TID) if r.TID else ''} | {int(r.Delta):+d}"
                    )
                    for r in df_show.itertuples(index=False)
                }

                c_del1, c_del2 = st.columns([3, 1], vertical_alignment="bottom")
                with c_del1:
                    target_del_id = st.selectbox(
                        "Select Adjustment to Delete / Undo",
                        options=del_options,
                        format_func=lambda x: label_map.get(x, x),
                        key="adj_del_sel",
                    )
                with c_del2:
                    if st.button("Delete Entry", type="primary", use_container_width=True, key="adj_del_btn"):
                        ok, msg = delete_manual_adjustment(target_del_id)
                        if ok:
                            st.success(msg)
                            st.rerun()
                        else:
                            st.error(msg)

    # ------------------ TAB 4: 1-CLICK EXECUTIVE EXCEL PACK ------------------
    with tab_export:
        st.markdown(f"**Executive Monthly Report Pack — {m3_str}**")
        st.markdown(
            "Generates a professionally formatted `.xlsx` workbook synchronized with your active "
            "3-population fleet rules, Action Plans, SLM Visit Log, and Manual Adjustments:"
        )
        st.markdown(
            "- **Sheet 1 (`Executive_Summary`):** All 4 Categories (3-Month Trend, Δ MoM, Tiering, Brand Split, Follow-up QTY & Action Plans)\n"
            "- **Sheet 2 (`Branch_Performance`):** Complete Branch Breakdown across all 4 categories with Global Share %\n"
            "- **Sheet 3 (`Chronic_Watchlist_GT3x`):** All National Chronic ATMs (>3 incidents) + Latest SLM Visit & Part Replaced"
        )

        cache_bytes_key = f"excel_pack_bytes_{default_ym}"
        if st.button(
            f"⚙️ Build Executive Excel Pack ({m3_str})",
            type="primary",
            use_container_width=True,
            key="build_excel_pack_btn",
        ):
            with st.spinner("Compiling corporate Excel workbook..."):
                df_inp = load_dashboard_inputs()
                slm_map = load_slm_visit_map()
                xlsx_bytes, status_msg = build_monthly_excel_pack(
                    df_master=df_effective,
                    m1=m1,
                    m2=m2,
                    m3=m3,
                    m3_str=m3_str,
                    asset_pops=asset_pops,
                    df_inputs=df_inp,
                    slm_visit_map=slm_map,
                )
            if xlsx_bytes:
                st.session_state[cache_bytes_key] = xlsx_bytes
                st.success(status_msg)
            else:
                st.error(status_msg)

        if cache_bytes_key in st.session_state and st.session_state[cache_bytes_key]:
            fname = f"BRI_Monthly_Performance_{default_ym}.xlsx"
            st.download_button(
                label=f"📥 Download {fname}",
                data=st.session_state[cache_bytes_key],
                file_name=fname,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
                key="download_excel_pack_btn",
            )
