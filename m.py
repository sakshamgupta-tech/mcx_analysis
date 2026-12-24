import io
import re

import pandas as pd
import streamlit as st

st.set_page_config(page_title="mcx_analysis", layout="wide")
st.title("mcx_analysis")

uploaded_file = st.file_uploader("Upload the Excel file", type=["xlsx", "xls"])

if uploaded_file is None:
    st.info("Upload a file to begin.")
    st.stop()

# ---- Load the 'Legs' sheet ----
try:
    xls = pd.ExcelFile(uploaded_file)
except Exception as e:
    st.error(f"Could not read the file: {e}")
    st.stop()

sheet_names = xls.sheet_names
default_sheet = next((s for s in sheet_names if "leg" in s.lower()), sheet_names[0])

# ---- Column mapping (auto-guess, user can override) ----
def guess_column(columns, candidates):
    for cand in candidates:
        for col in columns:
            if col.strip().lower() == cand.lower():
                return col
    for cand in candidates:
        for col in columns:
            if cand.lower() in col.strip().lower():
                return col
    return columns[0]

def parse_time_column(series):
    """Parse a time-of-day column ("HH:MM:SS.fff" or "HH:MM:SS") so every value
    lands on the SAME reference date (1900-01-01). Mixing parse paths that assign
    different default dates (e.g. one branch defaulting to today's real date) makes
    values incomparable — a value with a real 2026 date would always look "later"
    than a 1900-01-01 value regardless of actual time-of-day, silently corrupting
    any max()/min() comparison across rows. """
    s = series.astype(str)
    parsed = pd.to_datetime(s, format="%H:%M:%S.%f", errors="coerce")

    missing = parsed.isna()
    if missing.any():
        parsed.loc[missing] = pd.to_datetime(s[missing], format="%H:%M:%S", errors="coerce")

    missing = parsed.isna()
    if missing.any():
        generic = pd.to_datetime(s[missing], errors="coerce")
        # Strip whatever date the generic parser assigned and re-anchor to the
        # same 1900-01-01 reference date used by the explicit-format branches above.
        time_only = generic - generic.dt.normalize() + pd.Timestamp("1900-01-01")
        parsed.loc[missing] = time_only

    return parsed


with st.expander("Advanced: sheet & column mapping (auto-detected — override only if needed)"):
    sheet_name = st.selectbox("Sheet", sheet_names, index=sheet_names.index(default_sheet))

    df = xls.parse(sheet_name)
    df.columns = [str(c).strip() for c in df.columns]
    cols = list(df.columns)

    st.caption(f"Loaded {len(df):,} rows from '{sheet_name}'.")
    with st.expander("Preview raw data"):
        st.dataframe(df.head(20), use_container_width=True)

    c1, c2 = st.columns(2)
    with c1:
        portfolio_col = st.selectbox(
            "Portfolio Name column",
            cols,
            index=cols.index(guess_column(cols, ["Portfolio Name", "Portfolio"])),
        )
        time_col = st.selectbox(
            "Entry Time column",
            cols,
            index=cols.index(guess_column(cols, ["Entry Time", "Order Entry Time", "Time"])),
        )
        exit_time_col = st.selectbox(
            "Exit Time column",
            cols,
            index=cols.index(guess_column(cols, ["Exit Time"])),
        )
        exit_type_col = st.selectbox(
            "Exit Type column",
            cols,
            index=cols.index(guess_column(cols, ["Exit Type"])),
        )
        status_col = st.selectbox(
            "Status column",
            cols,
            index=cols.index(guess_column(cols, ["Status"])),
        )
    with c2:
        user_id_col = st.selectbox(
            "User ID column",
            cols,
            index=cols.index(guess_column(cols, ["User ID", "UserID"])),
        )
        user_name_col = st.selectbox(
            "User Name column (display name)",
            cols,
            index=cols.index(guess_column(cols, ["User Alias", "User Name", "UserName", "Alias"])),
        )
        pnl_col = st.selectbox(
            "PNL column",
            cols,
            index=cols.index(guess_column(cols, ["PNL", "P&L", "PnL"])),
        )
        _ppl_options = ["(none)"] + cols
        _ppl_guess = next(
            (c for c in cols if re.sub(r"[\s_]+", "", c.lower()) in ("pnlperlot", "p&lperlot", "pnl/lot")),
            next((c for c in cols if "per lot" in c.lower() or "perlot" in c.lower()), "(none)"),
        )
        pnl_per_lot_col = st.selectbox(
            "PNL Per Lot column (Legs sheet)",
            _ppl_options,
            index=_ppl_options.index(_ppl_guess),
        )
        leg_id_col = st.selectbox(
            "Leg ID column",
            cols,
            index=cols.index(guess_column(cols, ["Leg ID", "LegID", "Leg Id"])),
        )
        # Strategy Tag lives in column G of the Legs sheet; fall back to that position
        # if no header says "Strategy".
        _tag_guess = next((c for c in cols if "strategy" in c.lower()), cols[min(6, len(cols) - 1)])
        strategy_tag_col = st.selectbox(
            "Strategy Tag column (Legs sheet, col G)",
            cols,
            index=cols.index(_tag_guess),
        )
        lots_col = st.selectbox(
            "Lots column",
            cols,
            index=cols.index(guess_column(cols, ["Lots", "Lot", "Lot Size"])),
        )
        tx_col = st.selectbox(
            "Txn (BUY/SELL) column",
            cols,
            index=cols.index(guess_column(cols, ["Tx", "Txn", "Transaction Type", "Buy/Sell", "Side"])),
        )

    status_values = sorted(df[status_col].dropna().astype(str).unique().tolist())
    # Default to both "Completed" and "EntryCompleted" when present — a leg that only
    # got its entry filled (EntryCompleted) still contributes real PNL and should not
    # be silently dropped from the calculation.
    completed_status_keys = {"complete", "completed", "entrycomplete", "entrycompleted"}
    default_statuses = [
        s for s in status_values
        if re.sub(r"[\s_-]+", "", s.strip().lower()) in completed_status_keys
    ]
    if not default_statuses and status_values:
        default_statuses = [status_values[0]]
    status_filters = st.multiselect("Only include rows with Status in", status_values, default=default_statuses)
    status_filter = " + ".join(status_filters) if status_filters else ""

# ---- Prepare working data ----
work = df[
    [portfolio_col, user_id_col, user_name_col, time_col, exit_time_col, exit_type_col, pnl_col, status_col, leg_id_col, tx_col, strategy_tag_col, lots_col]
].copy()
work.columns = ["Portfolio Name", "User ID", "User Name", "Entry Time", "Exit Time", "Exit Type", "PNL", "Status", "Leg ID", "Tx", "Strategy Tag", "Lots"]
work["Lots"] = pd.to_numeric(work["Lots"], errors="coerce")
# PNL Per Lot comes straight from the Legs sheet column; if none is mapped, derive PNL / Lots.
if pnl_per_lot_col != "(none)":
    work["PNL Per Lot"] = pd.to_numeric(df.loc[work.index, pnl_per_lot_col], errors="coerce")
else:
    work["PNL Per Lot"] = pd.to_numeric(work["PNL"], errors="coerce") / work["Lots"].where(work["Lots"] != 0)
work["PNL"] = pd.to_numeric(work["PNL"], errors="coerce")
work = work.dropna(subset=["Portfolio Name", "User ID", "Entry Time", "Status"])


def norm_id(series):
    """Leg IDs may be 1330 in one sheet and 1330.0 / ' 1330' in another — compare as clean text."""
    return series.astype(str).str.strip().str.replace(r"\.0+$", "", regex=True)


work["Leg ID"] = norm_id(work["Leg ID"])
# Strip stray whitespace so joins against other sheets/files (Grid Log, MultiLeg Orders)
# match on value, not on incidental leading/trailing spaces.
work["Portfolio Name"] = work["Portfolio Name"].astype(str).str.strip()
work["User ID"] = work["User ID"].astype(str).str.strip()

# ---- Filter to the selected Status(es) FIRST ----
status_filters_lower = [s.strip().lower() for s in status_filters]
work = work[work["Status"].astype(str).str.strip().str.lower().isin(status_filters_lower)]

if work.empty:
    st.error(f"No rows with Status in {status_filters}. Check the column mapping / filter above.")
    st.stop()

# The report universe must come from the filtered rows. Building this list before
# the Status filter creates orphan portfolios with 0 PNL and '-' start/end values.
all_portfolios = sorted(work["Portfolio Name"].unique())

work["Entry Time Parsed"] = parse_time_column(work["Entry Time"])

bad_rows = work["Entry Time Parsed"].isna().sum()
if bad_rows:
    st.warning(f"{bad_rows} row(s) had an Entry Time that couldn't be parsed and were skipped.")
work = work.dropna(subset=["Entry Time Parsed"])

if work.empty:
    st.error("No usable rows after parsing Entry Time. Check the column mapping above.")
    st.stop()

# =========================================================================
# Real entry DATE of every leg: the Legs sheet only has a time of day, so a leg that
# executed the next day (e.g. 09:00:02) looks earlier than one entered the evening
# before. The 'MultiLeg Orders' sheet carries the date, found by Leg ID. From here on
# Entry / Exit times are full date+time values (the report still displays HH:MM:SS).
# =========================================================================
BASE_DATE = pd.Timestamp("1900-01-01")
leg_date_map = {}
mlo_leg_sheet = next((s for s in sheet_names if "multileg" in s.lower()), None)
if mlo_leg_sheet is None:
    st.warning("No 'MultiLeg Orders' sheet found — leg dates unavailable, all legs are treated as the same day.")
else:
    _mlo = xls.parse(mlo_leg_sheet)
    _mlo.columns = [str(c).strip() for c in _mlo.columns]
    _mlo_cols = list(_mlo.columns)
    with st.expander("MultiLeg Orders — Leg ID & date mapping (gives each leg its real entry date)"):
        lc1, lc2 = st.columns(2)
        with lc1:
            mlo_leg_id_col = st.selectbox(
                "Leg ID column",
                _mlo_cols,
                index=_mlo_cols.index(guess_column(_mlo_cols, ["Leg ID", "LegID", "Leg Id"])),
                key="mlo_leg_id_col",
            )
        with lc2:
            mlo_date_col = st.selectbox(
                "Date / time column",
                _mlo_cols,
                index=_mlo_cols.index(guess_column(_mlo_cols, ["Entry Time", "Order Time", "Order Entry Time", "Date", "Time"])),
                key="mlo_date_col",
            )
        mlo_dayfirst = st.checkbox("Dates are day-first (DD-MM-YYYY)", value=True, key="mlo_dayfirst")
    _dates = pd.to_datetime(_mlo[mlo_date_col], errors="coerce", dayfirst=mlo_dayfirst, format="mixed").dt.normalize()
    _ids = norm_id(_mlo[mlo_leg_id_col])
    # earliest date seen for a leg = the day it was entered
    leg_date_map = pd.DataFrame({"id": _ids, "d": _dates}).dropna().groupby("id")["d"].min().to_dict()
    if leg_date_map:
        st.caption(
            f"Leg dates found for {len(leg_date_map):,} legs "
            f"({min(leg_date_map.values()).date()} → {max(leg_date_map.values()).date()})."
        )
    else:
        st.warning("No dates could be read from the chosen MultiLeg Orders date column — check the mapping.")

work["Entry Date"] = work["Leg ID"].map(leg_date_map)
_no_date = work["Entry Date"].isna()
if leg_date_map and _no_date.any():
    st.warning(f"{int(_no_date.sum())} leg(s) were not found in MultiLeg Orders by Leg ID; they are treated as the base day.")
work["Entry Date"] = work["Entry Date"].fillna(BASE_DATE)
work["Entry Time Parsed"] = work["Entry Date"] + (work["Entry Time Parsed"] - BASE_DATE)

# ---- Start: per portfolio, earliest Entry Time among Status-filtered rows, and its user ----
idx_min = work.groupby("Portfolio Name")["Entry Time Parsed"].idxmin()
start_found = work.loc[idx_min, ["Portfolio Name", "User ID", "Entry Time Parsed"]].copy()
start_found = start_found.rename(columns={"User ID": "Start User ID", "Entry Time Parsed": "Start Time"})
start_found["Start Time"] = start_found["Start Time"].dt.strftime("%H:%M:%S")

# =========================================================================
# End / sq-off: per portfolio,
#   1. For each user, take their LAST leg (max Exit Time) row — including its Exit Type.
#   2. Across users of that portfolio, take the row with the SMALLEST of those max times.
#      That's the portfolio's End Time — the fastest user to finish
#      exiting all their legs — and that user (End User ID) + Exit Type is shown alongside it.
#   This is independent of Max Portfolio User ID (that's a separate ranking, used only for PnL).
# =========================================================================
# Exit Type / Exit Time come only from SELL legs — BUY (hedge) legs are ignored here.
exit_work = work[work["Tx"].astype(str).str.strip().str.upper().str.startswith("S")].copy()
exit_work["Exit Time Parsed"] = parse_time_column(exit_work["Exit Time"])
exit_work = exit_work.dropna(subset=["Exit Time Parsed"])
# Exit carries no date either: assume the leg's entry day, and if that lands before its
# entry (compared to the second) the exit happened after midnight -> next day.
_exit_dt = exit_work["Entry Date"] + (exit_work["Exit Time Parsed"] - BASE_DATE)
exit_work["Exit Time Parsed"] = _exit_dt.where(
    _exit_dt >= exit_work["Entry Time Parsed"].dt.floor("s"), _exit_dt + pd.Timedelta(days=1)
)

end_found = pd.DataFrame(columns=["Portfolio Name", "End User ID", "End Time", "End User Exit Type"])
if not exit_work.empty:
    # Step 1: each user's last-leg row (max Exit Time) per portfolio
    idx_last_leg = exit_work.groupby(["Portfolio Name", "User ID"])["Exit Time Parsed"].idxmax()
    per_user_exit = exit_work.loc[idx_last_leg, ["Portfolio Name", "User ID", "Exit Time Parsed", "Exit Type"]]

    # Step 2: End Time = smallest of those per-user last-exit times, per portfolio
    idx_sqoff = per_user_exit.groupby("Portfolio Name")["Exit Time Parsed"].idxmin()
    end_found = per_user_exit.loc[idx_sqoff, ["Portfolio Name", "User ID", "Exit Time Parsed", "Exit Type"]].copy()
    end_found = end_found.rename(
        columns={"User ID": "End User ID", "Exit Time Parsed": "End Time", "Exit Type": "End User Exit Type"}
    )
    end_found["End Time"] = end_found["End Time"].dt.strftime("%H:%M:%S")

# ---- Combine Start + End into one table: Portfolio Name, Start Time, Start User,
# End Time, End User, End User Exit Type. PnL / Max Portfolio User ID / Exit Type
# (Max Portfolio User's own Exit Type) get merged in later. ----
result = pd.DataFrame({"Portfolio Name": all_portfolios})
result = result.merge(start_found, on="Portfolio Name", how="left")
result = result.merge(end_found, on="Portfolio Name", how="left")
fill_cols = ["Start User ID", "Start Time", "End User ID", "End Time", "End User Exit Type"]
result[fill_cols] = result[fill_cols].fillna("-")

# =========================================================================
# Portfolio PnL by "primary" user:
#   1. From the 'MultiLeg Orders' sheet, filter to the chosen Status
#      (e.g. COMPLETE) and count the unique Portfolio Names — that's the
#      total portfolios considered.
#   2. Count how many of those distinct portfolios each user appears in;
#      rank users by that count, highest first.
#   3. The top-ranked (max-portfolio) user is assigned every portfolio
#      they appear in. Whichever portfolios are left go to the
#      next-ranked (2nd max) user who appears in them, and so on, until
#      every portfolio is assigned to exactly one user.
#   4. That assigned (Max Portfolio) user's PnL for each portfolio is the SUM
#      of their leg PNL from the 'Legs' sheet (Status-filtered) for that
#      portfolio. (End Time / End User ID / Exit Type are computed separately
#      above, independent of this ranking.)
# =========================================================================
mlo_sheet_name = next((s for s in sheet_names if "multileg" in s.lower()), None)

if mlo_sheet_name is None:
    st.error("Could not find a 'MultiLeg Orders' sheet in this file.")
else:
    mlo_df = xls.parse(mlo_sheet_name)
    mlo_df.columns = [str(c).strip() for c in mlo_df.columns]
    mlo_cols = list(mlo_df.columns)

    with st.expander("MultiLeg Orders sheet — column mapping"):
        mc1, mc2 = st.columns(2)
        with mc1:
            mlo_portfolio_col = st.selectbox(
                "Portfolio Name column",
                mlo_cols,
                index=mlo_cols.index(guess_column(mlo_cols, ["Portfolio Name", "Portfolio"])),
                key="mlo_portfolio_col",
            )
            mlo_user_col = st.selectbox(
                "User ID column",
                mlo_cols,
                index=mlo_cols.index(guess_column(mlo_cols, ["User ID", "UserID"])),
                key="mlo_user_col",
            )
        with mc2:
            mlo_status_col = st.selectbox(
                "Status column",
                mlo_cols,
                index=mlo_cols.index(guess_column(mlo_cols, ["Status"])),
                key="mlo_status_col",
            )
            mlo_status_values = sorted(mlo_df[mlo_status_col].dropna().astype(str).unique().tolist())
            mlo_default_status = next(
                (s for s in mlo_status_values if s.strip().lower() in ("complete", "completed")),
                mlo_status_values[0] if mlo_status_values else None,
            )
            mlo_status_filter = st.selectbox(
                "Only include rows with Status =",
                mlo_status_values,
                index=mlo_status_values.index(mlo_default_status) if mlo_default_status else 0,
                key="mlo_status_filter",
            )

    mlo_work = mlo_df[[mlo_portfolio_col, mlo_user_col, mlo_status_col]].copy()
    mlo_work.columns = ["Portfolio Name", "User ID", "Status"]
    mlo_work = mlo_work.dropna(subset=["Portfolio Name", "User ID", "Status"])
    mlo_work["Portfolio Name"] = mlo_work["Portfolio Name"].astype(str).str.strip()
    mlo_work["User ID"] = mlo_work["User ID"].astype(str).str.strip()

    mlo_ran = mlo_work[mlo_work["Status"].astype(str).str.strip().str.lower() == mlo_status_filter.strip().lower()]
    # Only selected-status MultiLeg portfolios participate in assignment and PNL.
    # Unfiltered names otherwise become artificial rows with no assigned user.
    mlo_all_portfolios = sorted(mlo_ran["Portfolio Name"].unique())

    mlo_coverage = mlo_ran.groupby("User ID")["Portfolio Name"].apply(set).to_dict()
    legs_coverage = work.groupby("User ID")["Portfolio Name"].apply(set).to_dict()

    # Count Legs portfolios only when that portfolio is absent from MultiLeg Orders.
    # Those fallback portfolios now participate in the SAME user ranking/count.
    mlo_portfolio_set = set(mlo_all_portfolios)
    legs_only_portfolios = set(all_portfolios) - mlo_portfolio_set
    all_candidate_users = set(mlo_coverage) | set(legs_coverage)
    coverage = {
        u: mlo_coverage.get(u, set()) | (legs_coverage.get(u, set()) & legs_only_portfolios)
        for u in all_candidate_users
    }
    coverage = {u: portfolios for u, portfolios in coverage.items() if portfolios}
    user_portfolio_counts = {u: len(portfolios) for u, portfolios in coverage.items()}
    ranked_users = sorted(user_portfolio_counts, key=lambda u: (-user_portfolio_counts[u], u))

    unassigned = mlo_portfolio_set | legs_only_portfolios
    assignment_rows = []
    user_of_portfolio = {}
    for rank, u in enumerate(ranked_users, start=1):
        got = coverage[u] & unassigned
        if got:
            assignment_rows.append(
                {
                    "Rank": rank,
                    "User ID": u,
                    "Portfolio Count": user_portfolio_counts[u],
                    "Portfolios Assigned": len(got),
                }
            )
            for p in got:
                user_of_portfolio[p] = u
        unassigned -= got

    # ---- If the assigned (ranked) user has NO executed SELL leg in a portfolio (e.g. the
    # sell leg was rejected), fall back to another user who does have an executed SELL
    # leg there, preferring one whose lot size matches the assigned user's. ----
    lots_of = work.groupby(["Portfolio Name", "User ID"])["Lots"].max().to_dict()
    sell_users = per_user_exit.groupby("Portfolio Name")["User ID"].apply(list).to_dict()
    rank_of = {u: i for i, u in enumerate(ranked_users)}
    replaced_rows = []
    for p, u in list(user_of_portfolio.items()):
        candidates = sell_users.get(p, [])
        if not candidates or u in candidates:
            continue
        target_lots = lots_of.get((p, u))
        new_u = min(
            candidates,
            key=lambda c: (target_lots is None or lots_of.get((p, c)) != target_lots, rank_of.get(c, len(rank_of))),
        )
        user_of_portfolio[p] = new_u
        replaced_rows.append(
            {
                "Portfolio Name": p,
                "Ranked User (no SELL leg executed)": u,
                "Lots": target_lots,
                "Replaced By": new_u,
                "Replaced By Lots": lots_of.get((p, new_u)),
                "Lots Match": lots_of.get((p, new_u)) == target_lots,
            }
        )

    with st.expander("How portfolios were assigned to a primary user"):
        st.dataframe(pd.DataFrame(assignment_rows), use_container_width=True)
    if replaced_rows:
        with st.expander(f"Users replaced because no SELL leg executed ({len(replaced_rows)})"):
            st.dataframe(pd.DataFrame(replaced_rows), use_container_width=True)

    # ---- Look up each assigned user's PNL for that portfolio by summing their leg PNL
    # from the 'Legs' sheet (the Status-filtered `work` table built earlier already has
    # Portfolio Name, User ID and PNL for every leg). ----
    leg_pnl_by_portfolio_user = work.groupby(["Portfolio Name", "User ID"])["PNL"].sum()
    pnl_lookup = leg_pnl_by_portfolio_user.to_dict()
    # PNL Per Lot for the assigned user = sum of their legs' PNL Per Lot (same basis as PNL).
    pnl_per_lot_lookup = work.groupby(["Portfolio Name", "User ID"])["PNL Per Lot"].sum(min_count=1).to_dict()

    pnl_rows = []
    # Include every eligible Legs portfolio, plus eligible MultiLeg portfolios.
    # Legs-only portfolios now receive PNL/start/end values instead of being lost.
    report_portfolios = sorted(set(all_portfolios) | set(mlo_all_portfolios))
    for p in report_portfolios:
        u = user_of_portfolio.get(p)
        if u is None:
            pnl_rows.append({"Portfolio Name": p, "Max Portfolio User ID": "-", "PnL": 0, "PnL Per Lot": 0})
        else:
            pnl_rows.append(
                {
                    "Portfolio Name": p,
                    "Max Portfolio User ID": u,
                    "PnL": pnl_lookup.get((p, u), 0.0),
                    "PnL Per Lot": pnl_per_lot_lookup.get((p, u), 0.0),
                }
            )

    pnl_result = pd.DataFrame(pnl_rows)

    # =====================================================================
    # One combined table, keyed on the unique Portfolio Name: Start/End time
    # info (independent "fastest to finish" logic) + PnL by primary user,
    # merged side by side.
    # =====================================================================
    combined = result.merge(pnl_result, on="Portfolio Name", how="outer")

    fill_cols_combined = ["Start Time", "Start User ID", "End Time", "End User ID", "End User Exit Type", "Max Portfolio User ID"]
    combined["_missing"] = combined["Start Time"].isna() & combined["Max Portfolio User ID"].isna()
    combined_missing_count = combined["_missing"].sum()
    combined[fill_cols_combined] = combined[fill_cols_combined].fillna("-")
    combined["PnL"] = combined["PnL"].fillna(0)
    combined["PnL Per Lot"] = combined["PnL Per Lot"].fillna(0)

    # ---- Exit Type = the Max Portfolio User's own last leg (max Exit Time) Exit
    # Type for that portfolio — same user as Max Portfolio User ID / PnL, not End
    # User ID's. End User Exit Type (a separate column) keeps the End User ID's own
    # value for comparison. (per_user_exit was built earlier in the End/sq-off section.) ----
    max_user_exit_type = per_user_exit.set_index(["Portfolio Name", "User ID"])["Exit Type"].to_dict()

    def base_exit_type(row):
        return max_user_exit_type.get((row["Portfolio Name"], row["Max Portfolio User ID"]), "-")

    combined["Exit Type"] = combined.apply(base_exit_type, axis=1)

    # Show only the original exit type from the Legs sheet, as-is
    def show_all_legs_completed(exit_type, pnl):
        return exit_type

    combined["Exit Type"] = combined.apply(
        lambda r: show_all_legs_completed(r["Exit Type"], r["PnL"]), axis=1
    )
    combined["End User Exit Type"] = combined.apply(
        lambda r: show_all_legs_completed(r["End User Exit Type"], r["PnL"]), axis=1
    )

    combined = combined.sort_values(["_missing", "Portfolio Name"]).drop(columns="_missing").reset_index(drop=True)
    combined = combined[
        [
            "Portfolio Name", "Start User ID", "Start Time", "End User ID", "End Time", "End User Exit Type",
            "Max Portfolio User ID", "PnL", "PnL Per Lot", "Exit Type",
        ]
    ]

    # =====================================================================
    # Grid Log (separate file): if the log has a "Combined SL" entry for a
    # portfolio's End User ID, that overrides the Exit Type shown for that
    # portfolio with "Combined SL".
    # =====================================================================
    st.subheader("Grid Log — Combined SL override (optional)")
    grid_log_files = st.file_uploader(
        "Upload the Grid Log CSV file(s) — one per day; the date is read from each file name",
        type=["csv"],
        accept_multiple_files=True,
        key="grid_log_file",
    )

    def date_from_filename(name):
        """Find a date in a file name: YYYY-MM-DD / YYYYMMDD first, then DD-MM-YYYY / DDMMYYYY."""
        for pattern, order in (
            (r"(?<!\d)(\d{4})[-_.]?(\d{2})[-_.]?(\d{2})(?!\d)", "ymd"),
            (r"(?<!\d)(\d{2})[-_.]?(\d{2})[-_.]?(\d{4})(?!\d)", "dmy"),
        ):
            for m in re.finditer(pattern, name):
                a, b, c = (int(g) for g in m.groups())
                y, mo, d = (a, b, c) if order == "ymd" else (c, b, a)
                try:
                    return pd.Timestamp(year=y, month=mo, day=d)
                except ValueError:
                    continue
        return pd.NaT

    grid_df = None
    if grid_log_files:
        frames, file_summary = [], []
        for f in grid_log_files:
            try:
                part = pd.read_csv(f)
            except Exception as e:
                st.error(f"Could not read the Grid Log file '{f.name}': {e}")
                continue
            log_date = date_from_filename(f.name)
            part["Log Date"] = log_date
            part["Source File"] = f.name
            frames.append(part)
            file_summary.append(
                {"File": f.name, "Date": log_date.date() if pd.notna(log_date) else "not found", "Rows": len(part)}
            )
        if frames:
            grid_df = pd.concat(frames, ignore_index=True)
            st.dataframe(pd.DataFrame(file_summary), use_container_width=True)

    ignore_window = False
    if grid_df is not None:
        ignore_window = st.checkbox(
            "Don't limit Combined SL to the user's entry→exit window",
            value=bool(grid_df["Log Date"].isna().any()),
            help="Legs now carry real dates, and Grid Log dates come from the file names, so the window check is "
                 "date-aware. Tick this only if a Grid Log file name has no date; then any Combined SL line "
                 "for that portfolio + user counts and the latest one wins.",
        )

    if grid_df is not None:
        if True:
            grid_df.columns = [str(c).strip() for c in grid_df.columns]
            grid_cols = list(grid_df.columns)

            with st.expander("Grid Log — column mapping"):
                gc1, gc2 = st.columns(2)
                with gc1:
                    grid_message_col = st.selectbox(
                        "Message column (e.g. 'Combined SL: -2500 hit for User: ...; Option Portfolio: ...;')",
                        grid_cols,
                        index=grid_cols.index(
                            guess_column(grid_cols, ["Message", "Remark", "Remarks", "Log", "Description", "Event", "Reason"])
                        ),
                        key="grid_message_col",
                    )
                    grid_time_col = st.selectbox(
                        "Log time column (e.g. '15:30:21:267')",
                        grid_cols,
                        index=grid_cols.index(guess_column(grid_cols, ["Time", "Timestamp", "Log Time", "Date Time"])),
                        key="grid_time_col",
                    )
                with gc2:
                    grid_user_col = st.selectbox(
                        "User ID column",
                        grid_cols,
                        index=grid_cols.index(guess_column(grid_cols, ["UserID", "User ID"])),
                        key="grid_user_col",
                    )
                    grid_portfolio_col = st.selectbox(
                        "Portfolio column",
                        grid_cols,
                        index=grid_cols.index(guess_column(grid_cols, ["Option Portfolio", "Portfolio Name", "Portfolio"])),
                        key="grid_portfolio_col",
                    )

            grid_work = grid_df[[grid_time_col, grid_message_col, grid_user_col, grid_portfolio_col, "Log Date"]].copy()
            grid_work.columns = ["Time", "Message", "User ID", "Portfolio Name", "Log Date"]
            grid_work = grid_work.dropna(subset=["Time", "Message", "User ID", "Portfolio Name"])
            grid_work["Message"] = grid_work["Message"].astype(str)
            grid_work["User ID"] = grid_work["User ID"].astype(str).str.strip()
            grid_work["Portfolio Name"] = grid_work["Portfolio Name"].astype(str).str.strip()

            # ---- Grid Log times are "HH:MM:SS:fff" (colon before the milliseconds,
            # not a dot) — normalize to "HH:MM:SS.fff" so parse_time_column can read it. ----
            grid_time_str = grid_work["Time"].astype(str).str.strip()
            four_part = grid_time_str.str.count(":") == 3
            grid_time_str.loc[four_part] = grid_time_str[four_part].str.replace(r":(\d+)$", r".\1", regex=True)
            # ---- The report only ever displays/compares time down to whole seconds
            # (e.g. "16:20:25", no milliseconds) — so floor the Grid Log timestamp to
            # the same second-level precision before comparing, instead of comparing
            # at millisecond precision the report never actually shows. ----
            # Full date+time: the file-name date plus the time of day (undated files -> base day).
            grid_work["Time Parsed"] = (
                grid_work["Log Date"].fillna(BASE_DATE)
                + (parse_time_column(grid_time_str) - BASE_DATE)
            ).dt.floor("s")

            # ---- Only rows where "Combined SL" is at the START of the message — this
            # excludes unrelated lines like "Start Monitoring ... FOR Combined SL" where
            # the phrase only appears at the end. Portfolio Name / User ID come directly
            # from their own CSV columns, not parsed out of the message text. ----
            combined_sl_rows = grid_work[grid_work["Message"].str.strip().str.match(r"(?i)^combined sl")].copy()
            # If there is no Combined SL row, there is nothing to override.
            combined_sl_text = {}
            combined_sl_pairs = set()

            # ---- Only a valid trigger if it happened BETWEEN that specific user's own
            # entry into the portfolio and their own exit (their own first leg's Entry
            # Time and last leg's Exit Time, from the Legs sheet) — not the portfolio's
            # overall Start/End Time, which may belong to a different user. A Grid Log
            # line timestamped before the user entered, OR after they'd already exited,
            # can't be the real reason for that exit. Both sides are floored to whole
            # seconds to match the precision the report actually shows. ----
            user_entry_time = work.groupby(["Portfolio Name", "User ID"])["Entry Time Parsed"].min().dt.floor("s").to_dict()
            user_exit_time = exit_work.groupby(["Portfolio Name", "User ID"])["Exit Time Parsed"].max().dt.floor("s").to_dict()
            combined_sl_rows["User Entry Time"] = combined_sl_rows.apply(
                lambda r: user_entry_time.get((r["Portfolio Name"], r["User ID"])), axis=1
            )
            combined_sl_rows["User Exit Time"] = combined_sl_rows.apply(
                lambda r: user_exit_time.get((r["Portfolio Name"], r["User ID"])), axis=1
            )
            # apply() returns object-typed values; normalize them before comparing
            # against the datetime64 Time Parsed column. NaT values compare safely.
            combined_sl_rows["User Entry Time"] = pd.to_datetime(
                combined_sl_rows["User Entry Time"], errors="coerce"
            ).dt.floor("s")
            combined_sl_rows["User Exit Time"] = pd.to_datetime(
                combined_sl_rows["User Exit Time"], errors="coerce"
            ).dt.floor("s")
            t, t_in, t_out = (
                combined_sl_rows["Time Parsed"],
                combined_sl_rows["User Entry Time"],
                combined_sl_rows["User Exit Time"],
            )
            known_user = t_in.notna() & t_out.notna()
            in_window = known_user if ignore_window else (known_user & (t >= t_in) & (t <= t_out))
            combined_sl_rows = combined_sl_rows[in_window]
            combined_sl_rows = combined_sl_rows[
                ["Portfolio Name", "User ID", "Log Date", "Time", "Time Parsed", "Message"]
            ]

            # ---- If a (Portfolio, User) has more than one valid Combined SL line, use
            # the LATEST one — the trigger closest to their actual exit. The text shown
            # in the report is the literal message as written in the Grid Log, up to
            # " for User:" (e.g. "Combined SL: -2500 hit"), not a synthesized string. ----
            def extract_sl_text(message):
                m = re.match(r"(?i)^(.*?)\s+for\s+User:", message)
                return m.group(1).strip() if m else message.strip()

            if not combined_sl_rows.empty:
                idx_latest_sl = combined_sl_rows.groupby(["Portfolio Name", "User ID"])["Time Parsed"].idxmax()
                latest_sl = combined_sl_rows.loc[idx_latest_sl]
                combined_sl_text = {
                    (row["Portfolio Name"], row["User ID"]): extract_sl_text(row["Message"])
                    for _, row in latest_sl.iterrows()
                }
                combined_sl_pairs = set(combined_sl_text.keys())

            combined_sl_rows = combined_sl_rows.drop(columns="Time Parsed")

            def make_combined_sl_applier(user_col, value_col):
                def apply_combined_sl(row):
                    key = (row["Portfolio Name"], row[user_col])
                    # A portfolio in profit can't have exited on a Combined SL: keep the
                    # last SELL leg's own exit type.
                    if key in combined_sl_pairs and row["PnL"] <= 0:
                        return combined_sl_text[key]
                    return row[value_col]
                return apply_combined_sl

            # Exit Type = Max Portfolio User ID's own Combined SL check (already in place).
            combined["Exit Type"] = combined.apply(
                make_combined_sl_applier("Max Portfolio User ID", "Exit Type"), axis=1
            )
            # End User Exit Type = the SAME Combined SL check, but against End User ID instead.
            combined["End User Exit Type"] = combined.apply(
                make_combined_sl_applier("End User ID", "End User Exit Type"), axis=1
            )

            # ---- A separate file/table with ONLY the Grid Log lines that are Combined SL ----
            with st.expander(f"Grid Log rows — Combined SL only ({len(combined_sl_pairs)} found)"):
                st.dataframe(combined_sl_rows.reset_index(drop=True), use_container_width=True)

                combined_sl_csv_bytes = combined_sl_rows.to_csv(index=False).encode("utf-8")
                st.download_button(
                    "Download Combined SL grid log rows as CSV",
                    data=combined_sl_csv_bytes,
                    file_name="grid_log_combined_sl_only.csv",
                    mime="text/csv",
                )

    # =====================================================================
    # 5 lead columns — the Max Portfolio User's OWN metrics for that portfolio
    # (the user who ran the most portfolios overall, per the ranking above):
    # their own entry time, their own last-leg exit time/type, and their PnL.
    # These are separate from the "other information as-is" columns that
    # follow, which keep the independently-computed End User ID logic.
    # =====================================================================
    own_start_time = (
        work.groupby(["Portfolio Name", "User ID"])["Entry Time Parsed"].min().dt.strftime("%H:%M:%S").to_dict()
    )
    own_exit_time = (
        per_user_exit.set_index(["Portfolio Name", "User ID"])["Exit Time Parsed"].dt.strftime("%H:%M:%S").to_dict()
    )

    def lookup_own(mapping, row):
        return mapping.get((row["Portfolio Name"], row["Max Portfolio User ID"]), "-")

    strategy_tag_of = (
        work.dropna(subset=["Strategy Tag"])
        .assign(**{"Strategy Tag": lambda d: d["Strategy Tag"].astype(str).str.strip()})
        .groupby("Portfolio Name")["Strategy Tag"].first().to_dict()
    )

    lead_cols = pd.DataFrame(
        {
            "Portfolio Name": combined["Portfolio Name"],
            "PNL": combined["PnL"],
            "PNL Per Lot": combined["PnL Per Lot"],
            "Start Time": combined.apply(lambda r: lookup_own(own_start_time, r), axis=1),
            "Sqr off type": combined["Exit Type"],
            "Sqr off time": combined.apply(lambda r: lookup_own(own_exit_time, r), axis=1),
            "User ID": combined["Max Portfolio User ID"],
            "Strategy Tag": combined["Portfolio Name"].map(strategy_tag_of).fillna("-"),
        }
    )

    # ---- 5 blank spacer columns between the lead block and the rest of the report.
    # Header labels use increasing amounts of whitespace so they render blank while
    # still being unique (Streamlit's Arrow renderer rejects duplicate/empty labels). ----
    blank_cols = pd.DataFrame({" " * (i + 1): [""] * len(combined) for i in range(5)})

    # ---- The rest of the original columns, renamed for display, kept as-is otherwise.
    # "Start Time" is renamed here to avoid a duplicate column name with the lead
    # "Start Time" above (Streamlit's Arrow renderer rejects duplicate labels, even
    # though Excel/CSV tolerate them) — this one is the Start User ID's entry time. ----
    rest_cols = combined.drop(columns=["Portfolio Name"]).rename(
        columns={
            "Start Time": "Start Time (Start User ID)",
            "End User ID": "FIRST SQR OFF User ID",
            "End Time": "Sqr off Time",
            "End User Exit Type": "SQR OFF User Exit Type",
            "Max Portfolio User ID": "PNL wise User ID",
        }
    )

    combined = pd.concat([lead_cols, blank_cols, rest_cols], axis=1)
    combined = combined.drop(columns=["PNL wise User ID", "PnL", "PnL Per Lot", "Exit Type"])

    st.subheader("Portfolio report — start/end time + PnL by primary user")
    if combined_missing_count:
        st.warning(f"{combined_missing_count} portfolio(s) had no data under the current filters and are marked accordingly.")
    st.dataframe(combined, use_container_width=True)

    # ---- Excel download: Sheet 1 = the combined report, Sheet 2 = the ranking that
    # decided each portfolio's Max Portfolio User ID. ----
    rank_df = pd.DataFrame(assignment_rows)

    excel_buffer = io.BytesIO()
    with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
        combined.to_excel(writer, sheet_name="Portfolio Report", index=False)
        rank_df.to_excel(writer, sheet_name="Rank", index=False)
        # ---- Leave row 2 blank (below the header row) before the data starts. ----
        writer.book["Portfolio Report"].insert_rows(2)

    st.download_button(
        "Download combined report as Excel",
        data=excel_buffer.getvalue(),
        file_name="portfolio_report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
