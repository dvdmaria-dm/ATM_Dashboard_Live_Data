# ==============================================================================
# monthly_adjustments.py
# Non-Destructive Manual Delta Adjustment Engine (+ / -) for All 4 Categories
# Supports BOTH Branch-Level and TID-Level Adjustments Stored in Google Sheets
# ==============================================================================

from datetime import datetime
import gspread
import numpy as np
import pandas as pd
import streamlit as st

from monthly_config import (
    CATEGORIES,
    LEGACY_SPREADSHEET_ID,
    SHEET_LEGACY_ADJUSTMENTS,
)
from monthly_data import (
    _clean_branch,
    _clean_tid,
    compute_metric_value,
    get_gspread_client,
)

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
    """
    Applies non-destructive + / - adjustments in memory on top of AIMS_Master_V2.
    - Adds `_VAL` (effective incident count), `_IS_REAL_TID`, and `_IS_V2`.
    - TID-level deltas update Global, Branch, Unit Tiering, Affected ATMs, & Modal Top TIDs.
    - Branch-level deltas update Global, Branch Chart/Table, & Modal Branch Totals
      without fabricating fake TIDs or distorting Unit Tiering.
    """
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

    # Build fast fallback metadata lookup from V2 DB itself
    v2_tid_meta = (
        df[df["TID"] != ""]
        .drop_duplicates(subset=["TID"], keep="last")
        .set_index("TID")[["CABANG", "LOKASI", "MERK"]]
        .to_dict("index")
    )

    # --- STEP A: APPLY TID-LEVEL DELTAS FIRST ---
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

            # Resolve Branch, Location, and Brand automatically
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

    # --- STEP B: APPLY BRANCH-LEVEL DELTAS SECOND ---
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
# 3. HIDDEN ADMIN MODAL (@st.dialog)
# ==========================================
@st.dialog("Manual Data Adjustment (Overlay Mode)", width="large")
def show_adjustment_modal(
    df_effective: pd.DataFrame,
    df_adj: pd.DataFrame,
    available_periods: list,
    default_period: pd.Period,
    default_category: str,
    tid_meta_map: dict,
    all_branches: list,
):
    st.caption(
        "Non-destructive adjustment layer (+ / -). Original records in AIMS_MASTER_V2_DB "
        "remain completely untouched. Saved entries persist in 'Manual_Adjustments'."
    )

    tab_add, tab_manage = st.tabs(["➕ Add Adjustment", f"📋 Active Adjustments ({len(df_adj)})"])

    cat_names = list(CATEGORIES.keys())
    default_cat_idx = cat_names.index(default_category) if default_category in cat_names else 0
    period_opts = [str(p) for p in sorted(available_periods, reverse=True)]
    default_per_str = str(default_period)
    if default_per_str not in period_opts:
        period_opts.insert(0, default_per_str)
    default_per_idx = period_opts.index(default_per_str)

    # ------------------ TAB 1: ADD ADJUSTMENT ------------------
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
            sel_per_str = st.selectbox("Period (YYYY-MM)", period_opts, index=default_per_idx, key="adj_per_sel")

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
            # Build searchable TID list from Status Garansi + V2 DB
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
                help="Use positive number (e.g. 5) to add, negative number (e.g. -3) to subtract.",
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

    # ------------------ TAB 2: MANAGE / DELETE ADJUSTMENTS ------------------
    with tab_manage:
        if df_adj.empty:
            st.info("No manual adjustments recorded yet. Dashboard is displaying 100% pure AIMS_MASTER_V2_DB data.")
        else:
            filter_opt = st.radio(
                "View Scope",
                [f"Selected Period ({default_per_str})", "All Periods"],
                horizontal=True,
                key="adj_view_scope",
            )
            df_show = df_adj.copy()
            if filter_opt.startswith("Selected"):
                df_show = df_show[df_show["Period"].astype(str).str.strip() == default_per_str]

            if df_show.empty:
                st.info(f"No adjustments recorded for {default_per_str}.")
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
