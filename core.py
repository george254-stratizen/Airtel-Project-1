# core.py
from __future__ import annotations

import os
from typing import Dict, Tuple

import numpy as np
import pandas as pd

# -------------------------------
# Classifications / Lookup Lists
# -------------------------------
with_customer_issues = [
    "Customer : Device Powered off",
    "Customer : Device powered off",
    "Customer : Barring",
    "Customer : Enquiry",
    "Customer : LAN Failure",
    "Customer : No Outage Observed",
    "Customer : Non Payment",
    "Customer : Reconnection",
    "Customer : Router Configuration",
    "Customer : Unknown",
    "Network : Bandwidth Maxing",
    "Physical Connection of Router Port",
    "Customer : Physical Router Connection",
    "Router Configuration : No downtime observed",
    "Customer : Radio / Router reboot",
    "Customer : Password Reset",
]

without_customer_issues = [
    "24 Online : Monthly Renewal",
    "24Online : Monthly Renewal",
    "Equipment : Hardware Failure : IDU",
    "Equipment : Hardware Failure : Radio",
    "Equipment : Hardware Failure : Router",
    "Equipment : Hardware Failure",
    "Equipment : Soft Failure : Radio",
    "Equipment : Soft Failure : Router",
    "Fiber Outage : Backhaul Issue",
    "Fiber Outage : FTTH : Low power signal",
    "Fiber Outage : FTTH : Loss of Signal",
    "Hardware : Cable issue",
    "Hardware : Cable Issue",
    "LOS - Radio Alignment",
    "LOS- Radio Alignment",
    "MW Transmission outages : Backhaul Issue",
    "MW Transmission Outage : Backhaul Issue",
    "MW Transmission outages : Last Mile",
    "MW Transmission Outage : Last Mile",
    "Network : Site Passive Failure",
    "Planned Activity",
    "Projects : Radio replacement",
    "Projects : Relocation",
    "Projects : Service integration",
    "Project : Service Integration",
    "Projects : Physical Survey",
    "Radio Configuration : Subscriber Module - SM",
    "Radio Link Test : Poor uploads/ downloads",
    "Radio Link Test : Radio packet drops",
    "Radio Link Test : Radio Packet Drops",
    "Radio Link Test : Poor uploads/Downloads",
    "Radio Stability : Access Point Down",
    "Radio Stability : Access Point - AP",
    "Router Configuration : Default in configuration",
    "SIP Line : ODU/5G Router",
    "SIP Line",
    "Fiber Outage : Last Mile",
    "Fiber Outage : FTTH : Low power signal",
    "Fiber Outage : FTTH : Loss of Signal",
    "Equipment : Software Failure",
    "24Online : Outage",
    "24 Online : Outage",
    "Non Outage Related Ticket : NSA - DCN Visibility",
    "NON Outage Related Ticket : NSA - DCN Visibility : No Downtime Observed",
    "NON Outage Related Ticket : NSA - DCN Visibility : No downtime observed",
]

l1_resolvers = [
    "Customer : Device powered off",
    "Customer : Device Powered off",
    "Customer : Enquiry",
    "Customer : LAN Failure",
    "Customer : No Outage Observed",
    "Customer : Router Configuration",
    "Customer : Unknown",
    "Equipment : Soft Failure : Radio",
    "Equipment : Soft Failure : Router",
    "Network : Bandwidth Maxing",
    "Physical Connection of Router Port",
    "Customer : Physical Router Connection",
    "Radio Link Test : Poor uploads/ downloads",
    "Radio Link Test : Poor uploads/Downloads",
    "Router Configuration : No downtime observed",
    "Customer : Radio / Router reboot",
    "Customer : Password Reset",
    "Radio Configuration : Access Point - AP",
    "Non Outage Related Ticket : NSA - DCN Visibility",
    "NON Outage Related Ticket : NSA - DCN Visibility : No Downtime Observed",
    "NON Outage Related Ticket : NSA - DCN Visibility : No downtime observed",
]

l2_resolvers = [
    "24 Online : Monthly Renewal",
    "24Online : Monthly Renewal",
    "Customer : Barring",
    "Customer : Non Payment",
    "Customer : Reconnection",
    "Equipment : Hardware Failure : IDU",
    "Equipment : Hardware Failure : Radio",
    "Equipment : Hardware Failure : Router",
    "Equipment : Hardware Failure",
    "Fiber Outage : Backhaul Issue",
    "Hardware : Cable issue",
    "Hardware : Cable Issue",
    "LOS - Radio Alignment",
    "LOS- Radio Alignment",
    "MW Transmission outages : Backhaul Issue",
    "MW Transmission Outage : Backhaul Issue",
    "MW Transmission outages : Last Mile",
    "MW Transmission Outage : Last Mile",
    "Network : Site Passive Failure",
    "Planned Activity",
    "Projects : Radio replacement",
    "Projects : Relocation",
    "Projects : Service integration",
    "Project : Service Integration",
    "Projects : Physical Survey",
    "Radio Configuration : Subscriber Module - SM",
    "Radio Link Test : Radio packet drops",
    "Radio Link Test : Radio Packet Drops",
    "Radio Stability : Access Point Down",
    "Radio Stability : Access Point - AP",
    "Router Configuration : Default in configuration",
    "SIP Line : ODU/5G Router",
    "SIP Line",
    "Fiber Outage : Last Mile",
    "Fiber Outage : FTTH : Low power signal",
    "Fiber Outage : FTTH : Loss of Signal",
    "Equipment : Software Failure",
    "24Online : Outage",
    "24 Online : Outage",
]


# -------------------------------
# Utility helpers
# -------------------------------
def _require_columns(df: pd.DataFrame, cols: Tuple[str, ...], ctx: str = "") -> None:
    missing = [c for c in cols if c not in df.columns]
    if missing:
        raise KeyError(f"Missing required columns {missing} in {ctx or 'DataFrame'}.")

def _safe_pct(num: float, den: float, digits: int = 0) -> float:
    if den in (0, 0.0, None) or pd.isna(den):
        return float("nan")
    return round((num / den) * 100, digits)

def _parse_dayfirst_series(s: pd.Series) -> pd.Series:
    """
    Robust day-first parser for mixed 'dd/mm/YYYY HH:MM[:SS]' cases.
    Tries exact formats first, then falls back to general day-first parsing.
    Compatible with pandas 3.0+ (no infer_datetime_format).
    """
    out = pd.to_datetime(s, format="%d/%m/%Y %H:%M:%S", errors="coerce")
    mask = out.isna()
    if mask.any():
        out.loc[mask] = pd.to_datetime(s[mask], format="%d/%m/%Y %H:%M", errors="coerce")
        mask = out.isna()
    if mask.any():
        out.loc[mask] = pd.to_datetime(s[mask], dayfirst=True, errors="coerce")
    return out


# -------------------------------
# Core business logic
# -------------------------------
def sheetAnalysis(workBook: str, country: str, month_date: str, *, sheet_name: str = "Sheet1") -> pd.DataFrame:
    """
    Reads raw source workbook, filters/derives metrics for a given country (prefix in 'Request Type'),
    and returns a single-column DataFrame named [month_date] with 23 rows.

    Expected input columns (in Sheet1):
      - "Status", "Date", "Close Date", "Problem End Time",
        "Request Type", "Request Type.1", "No."
    """
    if not os.path.exists(workBook):
        raise FileNotFoundError(f"Source file not found: {workBook}")

    df = pd.read_excel(workBook, sheet_name=sheet_name, engine="openpyxl")

    _require_columns(
        df,
        (
            "Status",
            "Date",
            "Close Date",
            "Problem End Time",
            "Request Type",
            "Request Type.1",
            "No.",
        ),
        ctx=f"{workBook}:{sheet_name}",
    )

    # Drop cancelled
    df_clean = df[df["Status"] != "Cancelled"].copy()

    # Normalize strings to avoid .str errors
    for col in ["Request Type", "Request Type.1", "Status"]:
        if col in df_clean.columns:
            df_clean[col] = df_clean[col].fillna("").astype(str)

    # Robust day-first datetime parsing
    df_clean["Date"] = _parse_dayfirst_series(df_clean["Date"])
    df_clean["Close Date"] = _parse_dayfirst_series(df_clean["Close Date"])
    df_clean["Problem End Time"] = _parse_dayfirst_series(df_clean["Problem End Time"])

    # Fill Problem End Time with Close Date when missing
    df_clean["Problem End Time"] = df_clean["Problem End Time"].fillna(df_clean["Close Date"])

    # MTTR in hours
    df_clean["MTTR"] = (df_clean["Problem End Time"] - df_clean["Date"]).dt.total_seconds() / 3600

    # Resolver (L1/L2)
    df_clean["Resolver"] = np.select(
        [
            df_clean["Request Type"].str[3:].isin(l1_resolvers),
            df_clean["Request Type"].str[3:].isin(l2_resolvers),
        ],
        ["L1", "L2"],
        default=None,
    )

    # Issue type
    df_clean["issue_type"] = np.select(
        [
            df_clean["Request Type"].str[3:].isin(with_customer_issues),
            df_clean["Request Type"].str[3:].isin(without_customer_issues),
        ],
        ["with_customer_issues", "without_customer_issues"],
        default=None,
    )

    # Country filter (prefix "KE", "UG", "SC", etc.)
    df_ke = df_clean[df_clean["Request Type"].str.startswith(country)].copy()

    # Totals
    total_tickets = df_ke["No."].count()
    proactive = df_ke[df_ke["Request Type.1"] == "Proactive"]["No."].count()
    reactive = df_ke[df_ke["Request Type.1"] == "Reactive"]["No."].count()

    percentage_proactive = _safe_pct(proactive, total_tickets, 0)
    percentage_reactive = _safe_pct(reactive, total_tickets, 0)

    mean_mttr = round(df_ke["MTTR"].mean(), 2) if not df_ke["MTTR"].empty else float("nan")

    # SLA parts
    less_than = df_ke[df_ke["MTTR"] <= 4]["No."].count()
    greater_than = df_ke[df_ke["MTTR"] > 4]["No."].count()

    df_ke_closed = df_ke[df_ke["Status"] == "Closed"]["No."].count()
    total_sla_perc = _safe_pct(less_than, df_ke_closed, 2)

    # Filter out device powered off & interference (as per your earlier logic)
    filtered_ke = df_ke[
        ~df_ke["Request Type"].str[3:].isin(
            [
                "Customer : Device Powered off",
                "Customer : Device powered off",
                "Customer : Radio / Router reboot",
                "Network : Interference",
            ]
        )
    ].copy()

    fil_total_tickets = filtered_ke["No."].count()
    fil_re_tickets = filtered_ke[filtered_ke["Request Type.1"] == "Reactive"]["No."].count()
    fil_pro_tickets = filtered_ke[filtered_ke["Request Type.1"] == "Proactive"]["No."].count()

    fil_less = round(filtered_ke[filtered_ke["MTTR"] <= 4]["No."].count(), 2)
    fil_greater = round(filtered_ke[filtered_ke["MTTR"] > 4]["No."].count(), 2)

    filtered_ke_closed = round(filtered_ke[filtered_ke["Status"] == "Closed"]["No."].count(), 2)
    Perc_sla_without_device_off = _safe_pct(fil_less, filtered_ke_closed, 2)

    # Filtered without customer issue
    filtered_ke_without_customer_issue = filtered_ke[filtered_ke["issue_type"] == "without_customer_issues"]
    mean_mttr_filtered_without_customer_issue = (
        round(filtered_ke_without_customer_issue["MTTR"].mean(), 2)
        if not filtered_ke_without_customer_issue["MTTR"].empty
        else float("nan")
    )

    # Fault rate (% of filtered subset vs total country total)
    faultrate = _safe_pct(fil_total_tickets, total_tickets, 2)

    # Compose rows (23 rows as per your design)
    my_rows = [
        total_tickets,
        proactive,
        percentage_proactive,
        percentage_reactive,
        faultrate,
        _safe_pct(fil_less, filtered_ke_closed, 2),  # sla_perc
        mean_mttr,
        "",
        total_tickets,
        proactive,
        reactive,
        less_than,
        greater_than,
        total_sla_perc,
        mean_mttr,
        "",
        fil_total_tickets,
        fil_re_tickets,
        fil_pro_tickets,
        fil_less,
        fil_greater,
        Perc_sla_without_device_off,
        mean_mttr_filtered_without_customer_issue,
    ]

    # Return as a single column named by the month label
    stacked_df = pd.DataFrame(my_rows, columns=[month_date])
    return stacked_df


def append_month_to_master_simple(
    master_df: pd.DataFrame,
    new_df: pd.DataFrame,
    month: str,
    key_cols: Tuple[str, str] = (" ", "Parameters"),
    fy_col: str = "FY26",
) -> pd.DataFrame:
    """
    Appends/overwrites a month column into the master_df.

    Cases:
      - If new_df lacks key columns, assumes same row order/length as master and assigns by position.
      - If new_df has keys, merges using keys plus a within-key ordinal to ensure 1:1 mapping.

    Recomputes FY column:
      - rows 0–1: SUM across month columns
      - rows 2–7: MEAN across month columns
      - rows >= 8: NaN

    Keeps column order: keys + sorted months (chronological) + FY + any remaining columns.
    """
    md = master_df.copy()

    # Detect parameter column in master
    if "Parameters" in md.columns:
        param_col = "Parameters"
    elif "Parameter" in md.columns:
        param_col = "Parameter"
    else:
        raise KeyError("Master sheet is missing a 'Parameter' or 'Parameters' column.")

    first_key = key_cols[0]
    if first_key not in md.columns:
        raise KeyError(f"Master sheet is missing the '{first_key}' column.")
    key_cols = (first_key, param_col)

    # Ensure FY column exists
    if fy_col not in md.columns:
        md[fy_col] = np.nan

    # Normalize new_df column name if it's single-column unnamed
    if month not in new_df.columns and new_df.shape[1] == 1:
        new_df = new_df.copy()
        new_df.columns = [month]

    # Case A: no keys in new_df -> assign by position
    if not all(c in new_df.columns for c in key_cols):
        if len(new_df) != len(md):
            raise ValueError(
                f"new_df has {len(new_df)} rows but master has {len(md)} rows; "
                "cannot align by position. Regenerate new_df with keys or fix the mismatch."
            )
        md[month] = pd.to_numeric(new_df[month], errors="coerce").values
    else:
        # Case B: new_df has keys -> merge using within-key ordinal to ensure 1:1 mapping
        incoming = new_df[list(key_cols) + [month]].copy()
        md["_ord"] = md.groupby(list(key_cols)).cumcount()
        incoming["_ord"] = incoming.groupby(list(key_cols)).cumcount()

        aligned = md.merge(
            incoming,
            on=list(key_cols) + ["_ord"],
            how="left",
            suffixes=("", "_incoming"),
            sort=False,
        )

        md[month] = pd.to_numeric(aligned[month], errors="coerce").values
        md = md.drop(columns=["_ord"])

    # Identify month columns (headers parsable as "Jan 2026"/"January 2026")
    def _is_month_col(col: str) -> bool:
        if col in list(key_cols) + [fy_col]:
            return False
        for fmt in ("%b %Y", "%B %Y"):
            dt = pd.to_datetime(col, format=fmt, errors="coerce")
            if pd.notna(dt):
                return True
        return False

    month_cols = [c for c in md.columns if _is_month_col(c)]

    # Recompute FY column
    if month_cols:
        num_block = md[month_cols].apply(pd.to_numeric, errors="coerce")
        fy = pd.Series(np.nan, index=md.index, dtype="float64")

        top = min(2, len(md))
        if top > 0:
            fy.iloc[:top] = num_block.iloc[:top].sum(axis=1, skipna=True)

        if len(md) > 2:
            fy.iloc[2: min(8, len(md))] = num_block.iloc[2: min(8, len(md))].mean(axis=1, skipna=True)

        md[fy_col] = fy
    else:
        md[fy_col] = np.nan

    # Keep order: keys + sorted months + FY + remaining
    def _month_sort_key(col: str):
        for fmt in ("%b %Y", "%B %Y"):
            dt = pd.to_datetime(col, format=fmt, errors="coerce")
            if pd.notna(dt):
                return dt
        return pd.NaT

    month_cols_sorted = sorted(month_cols, key=_month_sort_key)
    ordered = list(key_cols) + month_cols_sorted + [fy_col]
    remaining = [c for c in md.columns if c not in ordered]
    md = md.reindex(columns=ordered + remaining)


    return md


# -------------------------------
# Public API for GUI
# -------------------------------
SHEET_COUNTRY_MAP: Dict[str, str] = {
    "KE_2026": "KE",
    "UG_2026": "UG",
    "SC_2026": "SC",
}

def build_month_df_for_country(file_path: str, country_code: str, month_label: str) -> pd.DataFrame:
    """
    Returns either:
      - single column [month_label] with same number of rows as master, OR
      - keyed df with [" ", "Parameter"/"Parameters", month_label]
    """
    return sheetAnalysis(file_path, country_code, month_label)

def update_all_from_source(
    output_path: str,
    file_path: str,
    month_label: str,
    sheet_country_map: Dict[str, str],
    fy_col: str = "FY26",
) -> Dict[str, pd.DataFrame]:
    """
    Opens the existing master workbook, loops through sheet_country_map,
    builds the month's data per country from the source file,
    merges/overwrites the month column, recomputes FY, and writes back.

    Returns a dict of {sheet_name: updated_df}.
    """
    if not os.path.exists(output_path):
        raise FileNotFoundError(f"Master not found: {output_path}")
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"Source not found: {file_path}")

    results: Dict[str, pd.DataFrame] = {}

    # Validate sheets exist up front for a clearer error
    with pd.ExcelFile(output_path, engine="openpyxl") as xls:
        existing = set(xls.sheet_names)
    missing = [s for s in sheet_country_map.keys() if s not in existing]
    if missing:
        raise KeyError(f"Master is missing expected sheets: {missing}")

    # Write back (replace sheets)
    with pd.ExcelWriter(output_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
        for sheet_name, country_code in sheet_country_map.items():
            master_df = pd.read_excel(output_path, sheet_name=sheet_name, engine="openpyxl")
            new_df = build_month_df_for_country(file_path, country_code, month_label)
            updated = append_month_to_master_simple(master_df, new_df, month_label, fy_col=fy_col)
            updated.to_excel(writer, index=False, sheet_name=sheet_name)
            results[sheet_name] = updated

    return results


# -------------------------------
# Optional: manual test runner
# (Only runs when executing `python core.py`, NOT when imported by GUI)
# -------------------------------
if __name__ == "__main__":
    # Example manual test (edit paths if you want to test without the GUI)
    SRC_XL = r"D:\23225631\Book5.xlsx"  # <-- set to a real file if you run this directly
    OUTPUT = r"C:\Users\23225631\Documents\Master.xlsx"
    MONTH = "Mar 2026"

    try:
        res = update_all_from_source(
            output_path=OUTPUT,
            file_path=SRC_XL,
            month_label=MONTH,
            sheet_country_map=SHEET_COUNTRY_MAP,
            fy_col="FY26",
        )
        print("Manual run complete. Updated sheets:", list(res.keys()))
    except Exception as e:
        print("Manual run failed:", e)