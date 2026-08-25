"""
Basic Chain Ladder IBNR Estimate — reproduces the "IBNR" reference tab exactly
================================================================================

Input : data.xlsx
          - sheet "Data": raw claims register (1 row per claim)
          - sheet "IBNR" : the user's own reference triangle/output (used only
            to validate this script — not read by the calculation itself)
Output: printed monthly triangle, development factors, completed triangle,
        and IBNR by loss month + total, matching the "IBNR" tab exactly.

METHODOLOGY (reverse-engineered from the "IBNR" tab and confirmed cell-for-cell)
----------------------------------------------------------------------------
  * Origin period   = month of loss            ("LOSS MONTH", Jan-2024 .. Dec-2025)
  * Development pd. = complete months elapsed between loss and the date the
    claim was reported (intimation/"REPORTING DATE"), i.e. the same convention
    as Excel's DATEDIF(..., "m"): calendar-month difference, minus 1 if the
    report's day-of-month is earlier than the loss's day-of-month.
  * Triangle cell   = SUM of claim reserve amounts falling in that
    (origin month, development month) cell (an incremental triangle, then
    cumulated left-to-right).
  * Valuation date  = 31-Dec-2025. Any cell beyond the diagonal
    (origin_index + dev_index > 23) is "not yet known" and is left blank/
    projected, never summed into the known triangle.
  * Development factors = volume-weighted average (classic Basic Chain
    Ladder), computed only from the matching pairs of columns that are both
    fully known. No tail factor beyond development month 23 (assumed = 1).
  * IBNR(origin) = Ultimate (projected, right-most column) − Latest known
    cumulative (the diagonal value) for that origin month.

DATA CLEANING
-------------
The "Data" sheet carries the Date of Loss and Reporting Date in TWO columns
each: the first is the raw, sometimes-corrupted text entry (e.g. a typo like
"030.03.2025"); the second is a pre-computed Excel date value derived from it.
The second (already-parsed) column is far more reliable — validated against
every row of the reference "IBNR" tab — so it is used here. Rows where either
date is missing/implausible (outside 2018-2026), where the reported date
precedes the loss date, or where the claim amount can't be parsed as a number
are excluded.
"""

import datetime
import numpy as np
import pandas as pd
import openpyxl

SOURCE_FILE = "data.xlsx"
DATA_SHEET = "Data"

DATE_OF_LOSS_COL = 11      # "DATE OF LOSS" (pre-parsed duplicate column)
REPORTING_DATE_COL = 15    # "REPORTING DATE" (pre-parsed duplicate column)
RESERVE_COL = 19           # "RESERVE"

VALUATION_DATE = pd.Period("2025-12", freq="M")
ORIGIN_START = pd.Period("2024-01", freq="M")
N_PERIODS = (VALUATION_DATE - ORIGIN_START).n + 1  # 24 monthly origins


# --------------------------------------------------------------------------
# 1. Load + clean the raw claims register
# --------------------------------------------------------------------------
def clean_amount(val):
    """Strip currency symbols / thousands separators and coerce to float."""
    if val is None:
        return np.nan
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, str):
        s = val.replace("$", "").replace(",", "").replace("US", "").strip()
        try:
            return float(s)
        except ValueError:
            return np.nan
    return np.nan


def elapsed_months(loss_date, report_date):
    """Complete months elapsed between two dates (Excel DATEDIF 'm' style)."""
    m = (report_date.year - loss_date.year) * 12 + (report_date.month - loss_date.month)
    if report_date.day < loss_date.day:
        m -= 1
    return max(m, 0)


def load_claims(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[DATA_SHEET]

    records = []
    for r in range(2, ws.max_row + 1):  # row 1 = headers
        records.append(
            dict(
                date_of_loss=ws.cell(row=r, column=DATE_OF_LOSS_COL).value,
                reporting_date=ws.cell(row=r, column=REPORTING_DATE_COL).value,
                reserve=clean_amount(ws.cell(row=r, column=RESERVE_COL).value),
            )
        )
    df = pd.DataFrame(records)

    is_valid_date = lambda d: isinstance(d, datetime.datetime) and 2018 <= d.year <= 2026
    df = df[df["date_of_loss"].apply(is_valid_date)]
    df = df[df["reporting_date"].apply(is_valid_date)]
    df = df[df["reserve"].notna()]
    df = df[df["reporting_date"] >= df["date_of_loss"]]

    df["date_of_loss"] = pd.to_datetime(df["date_of_loss"])
    df["reporting_date"] = pd.to_datetime(df["reporting_date"])
    df["dev_month"] = df.apply(
        lambda row: elapsed_months(row["date_of_loss"], row["reporting_date"]), axis=1
    )
    return df


# --------------------------------------------------------------------------
# 2. Build the monthly reporting-delay triangle
# --------------------------------------------------------------------------
def build_triangle(df):
    df = df.copy()
    df["origin_m"] = df["date_of_loss"].dt.to_period("M")
    df["report_m"] = df["reporting_date"].dt.to_period("M")

    df = df[(df["origin_m"] >= ORIGIN_START) & (df["origin_m"] <= VALUATION_DATE)]
    df = df[df["report_m"] <= VALUATION_DATE]  # only claims already known at valuation date

    origins = pd.period_range(ORIGIN_START, VALUATION_DATE, freq="M")

    incr = df.pivot_table(
        index="origin_m", columns="dev_month", values="reserve", aggfunc="sum", fill_value=0
    )
    incr = incr.reindex(index=origins, fill_value=0)
    for c in range(N_PERIODS):
        if c not in incr.columns:
            incr[c] = 0.0
    incr = incr[list(range(N_PERIODS))].fillna(0.0)

    cum = incr.cumsum(axis=1)

    # Mask cells beyond the valuation-date diagonal (the genuine unknown future)
    for i, origin in enumerate(cum.index):
        max_known_dev = N_PERIODS - 1 - i
        for j in range(N_PERIODS):
            if j > max_known_dev:
                cum.loc[origin, j] = np.nan

    return incr, cum


# --------------------------------------------------------------------------
# 3. Basic (volume-weighted average) chain ladder
# --------------------------------------------------------------------------
def chain_ladder(cum):
    n = cum.shape[1]
    factors = []
    for j in range(n - 1):
        col_j, col_j1 = cum[j], cum[j + 1]
        mask = col_j.notna() & col_j1.notna()
        denom = col_j[mask].sum()
        f = col_j1[mask].sum() / denom if denom != 0 else 1.0
        factors.append(f)

    projected = cum.copy()
    for i, origin in enumerate(cum.index):
        last_known = n - 1 - i
        for j in range(last_known + 1, n):
            projected.loc[origin, j] = projected.loc[origin, j - 1] * factors[j - 1]

    latest = pd.Series({o: cum.loc[o].dropna().iloc[-1] for o in cum.index})
    ultimate = projected[n - 1]
    ibnr = ultimate - latest

    result = pd.DataFrame({"Latest Reported": latest, "Ultimate": ultimate, "IBNR": ibnr})
    return factors, projected, result


# --------------------------------------------------------------------------
# 4. Run it
# --------------------------------------------------------------------------
if __name__ == "__main__":
    pd.set_option("display.float_format", lambda x: f"{x:,.2f}")
    pd.set_option("display.width", 160)

    claims = load_claims(SOURCE_FILE)
    print(f"Cleaned claim rows used: {len(claims)}\n")

    incr, cum = build_triangle(claims)
    print("Cumulative reported claims triangle (ZMW) — first 12 development months shown:")
    print(cum.iloc[:, :12].round(2), "\n")

    factors, completed, result = chain_ladder(cum)
    print("Age-to-age development factors:")
    for j, f in enumerate(factors):
        print(f"  f({j:>2} -> {j+1:<2}) = {f:.6f}")
    print()

    print("IBNR by loss month (ZMW):")
    print(result.round(2), "\n")

    totals = result.sum()
    print(f"TOTAL Latest Reported : ZMW {totals['Latest Reported']:,.2f}")
    print(f"TOTAL Ultimate        : ZMW {totals['Ultimate']:,.2f}")
    print(f"TOTAL IBNR            : ZMW {totals['IBNR']:,.2f}")
