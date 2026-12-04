"""
screener_loader.py - reads a Screener.in 'Export to Excel' file (sheet "Data Sheet") into tidy tables.

Only values printed in the export are used. A BLANK cell in Screener's export means 'nil / not applicable'
(e.g. no borrowings, no inventory); blanks are kept as NaN here and are converted to zero only in
`to_canonical` for the fields listed in NIL_IF_BLANK - and every such case is logged in the data-quality sheet.
"""
from __future__ import annotations

import datetime as dt
from typing import Any

import numpy as np
import pandas as pd

ANNUAL_ROWS = {
    # label in the export -> canonical column
    "Sales": "sales", "Raw Material Cost": "raw_material", "Change in Inventory": "chg_inventory",
    "Power and Fuel": "power_fuel", "Other Mfr. Exp": "other_mfr", "Employee Cost": "employee_cost",
    "Selling and admin": "selling_admin", "Other Expenses": "other_expenses", "Other Income": "other_income",
    "Depreciation": "depreciation", "Interest": "interest", "Profit before tax": "pbt", "Tax": "tax",
    "Net profit": "net_profit", "Dividend Amount": "dividend",
}
BS_ROWS = {
    "Equity Share Capital": "equity_capital", "Reserves": "reserves", "Borrowings": "borrowings",
    "Other Liabilities": "other_liabilities", "Net Block": "net_block",
    "Capital Work in Progress": "cwip", "Investments": "investments", "Other Assets": "other_assets",
    "Receivables": "receivables", "Inventory": "inventory", "Cash & Bank": "cash",
    "No. of Equity Shares": "shares_no",
}
CF_ROWS = {"Cash from Operating Activity": "cfo", "Cash from Investing Activity": "cfi",
           "Cash from Financing Activity": "cff", "Net Cash Flow": "net_cash_flow"}
Q_ROWS = {"Sales": "sales", "Expenses": "expenses", "Other Income": "other_income", "Depreciation": "depreciation",
          "Interest": "interest", "Profit before tax": "pbt", "Tax": "tax", "Net profit": "net_profit",
          "Operating Profit": "operating_profit"}
NIL_IF_BLANK = ["raw_material", "chg_inventory", "power_fuel", "other_mfr", "interest", "dividend",
                "borrowings", "cwip", "investments", "inventory", "selling_admin", "other_expenses"]


def _date(x) -> pd.Timestamp | None:
    if isinstance(x, (dt.datetime, dt.date, pd.Timestamp)):
        return pd.Timestamp(x)
    if isinstance(x, str):
        try:
            return pd.Timestamp(x)
        except Exception:
            return None
    return None


def _num(x):
    if x is None or isinstance(x, str):
        return np.nan
    try:
        return float(x)
    except Exception:
        return np.nan


def load_screener(path_or_file) -> dict[str, Any]:
    import openpyxl
    wb = openpyxl.load_workbook(path_or_file, data_only=True)
    if "Data Sheet" not in wb.sheetnames:
        raise ValueError("This does not look like a Screener export (sheet 'Data Sheet' not found).")
    ws = wb["Data Sheet"]
    rows = [[c.value for c in r] for r in ws.iter_rows(min_row=1, max_row=ws.max_row)]

    def find(label, start=0):
        for i in range(start, len(rows)):
            if rows[i][0] is not None and str(rows[i][0]).strip().upper() == label.upper():
                return i
        return None

    name = rows[0][1]
    meta = {"face_value": None, "price": None, "market_cap": None}
    for r in rows[:15]:
        k = str(r[0]).strip() if r[0] else ""
        if k == "Face Value":
            meta["face_value"] = _num(r[1])
        elif k == "Current Price":
            meta["price"] = _num(r[1])
        elif k == "Market Capitalization":
            meta["market_cap"] = _num(r[1])

    pl0, q0, bs0, cf0 = find("PROFIT & LOSS"), find("Quarters"), find("BALANCE SHEET"), find("CASH FLOW:")
    pr = find("PRICE:")
    dv = find("DERIVED:")
    if None in (pl0, q0, bs0, cf0):
        raise ValueError("Could not locate all sections in the Data Sheet.")

    def block(start, end, mapping, date_row=None):
        dr = start + 1  # 'Report Date' row
        dates = [_date(x) for x in rows[dr][1:]]
        data: dict[str, list] = {}
        for i in range(dr + 1, end):
            lab = rows[i][0]
            if lab in mapping and mapping[lab] not in data:
                data[mapping[lab]] = [_num(x) for x in rows[i][1:len(dates) + 1]]
        df = pd.DataFrame(data, index=dates)
        return df[df.index.notna()]

    pl = block(pl0, q0, ANNUAL_ROWS)
    q = block(q0, bs0, Q_ROWS)
    bs_end = cf0
    bs = block(bs0, bs_end, BS_ROWS)
    cf = block(cf0, pr if pr else len(rows), CF_ROWS)
    annual = pl.join(bs, how="outer").join(cf, how="outer").sort_index()
    if pr is not None:
        px = pd.Series([_num(x) for x in rows[pr][1:len(annual) + 1]], index=annual.index)
        annual["price_fy_end"] = px.values
    if dv is not None:
        for i in range(dv, len(rows)):
            if rows[i][0] and str(rows[i][0]).startswith("Adjusted Equity Shares"):
                annual["adj_shares_cr"] = [_num(x) for x in rows[i][1:len(annual) + 1]]
    annual.index.name = "report_date"
    q.index.name = "report_date"
    return dict(name=str(name).strip() if name else "Unknown", meta=meta, annual=annual, quarterly=q.sort_index())


def to_canonical(annual: pd.DataFrame) -> tuple[pd.DataFrame, list[dict]]:
    """Add derived fields. Returns (frame, log of blanks treated as nil)."""
    a = annual.copy()
    log = []
    for col in NIL_IF_BLANK:
        if col in a.columns:
            m = a[col].isna()
            for d in a.index[m]:
                log.append(dict(field=col, report_date=d))
            a[col] = a[col].fillna(0.0)
        else:
            a[col] = 0.0
    a["total_expenses"] = (a["raw_material"] - a["chg_inventory"] + a["power_fuel"] + a["other_mfr"]
                           + a["employee_cost"] + a["selling_admin"] + a["other_expenses"])
    a["operating_profit"] = a["sales"] - a["total_expenses"]           # = Screener 'Operating Profit' (EBITDA before other income)
    a["ebit_core"] = a["operating_profit"] - a["depreciation"]
    a["ebit_reported"] = a["pbt"] + a["interest"]
    a["equity"] = a["equity_capital"] + a["reserves"]
    a["total_assets"] = a["net_block"] + a["cwip"] + a["investments"] + a["other_assets"]
    a["total_liabilities"] = a["borrowings"] + a["other_liabilities"]
    a["fy"] = ["FY" + str(d.year) for d in a.index]
    return a, log
