"""
build_workbook.py - builds FSAFA_Equity_Research_Workbook.xlsx from the Screener exports.
Inputs are values (blue); every indicator is an Excel formula so it can be audited; the engine's scores,
stretch, gap and verdict are written as values on the Scorecard (with the mapping tables on the Method sheet).
"""
import glob
import os
import sys

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import engine as E
from screener_loader import load_screener, to_canonical

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "FSAFA_Equity_Research_Workbook.xlsx")

NAVY, BLUE_IN, YELLOW = "172033", "1F4FD8", "FFF4C2"
HFILL = PatternFill("solid", fgColor=NAVY)
HFONT = Font(bold=True, color="FFFFFF", name="Calibri", size=10)
INFONT = Font(color=BLUE_IN, name="Calibri", size=10)
FFONT = Font(color="000000", name="Calibri", size=10)
YFILL = PatternFill("solid", fgColor=YELLOW)
THIN = Side(style="thin", color="D9DEE7")

# ------------------------------------------------------------------------------ load
companies = {}
for f in sorted(glob.glob(os.path.join(BASE, "data", "raw", "*.xlsx"))):
    d = load_screener(f)
    a, log = to_canonical(d["annual"])
    key = os.path.basename(f)[:-5]
    companies[key] = dict(d=d, a=a, log=log, cd=E.make_company(d["name"], d["meta"], a, d["quarterly"]))
keys = list(companies)

INPUT_FIELDS = [
    ("sales", "Sales"), ("raw_material", "Raw material cost"), ("chg_inventory", "Change in inventory"),
    ("power_fuel", "Power and fuel"), ("other_mfr", "Other mfr. exp"), ("employee_cost", "Employee cost"),
    ("selling_admin", "Selling and admin"), ("other_expenses", "Other expenses"), ("other_income", "Other income"),
    ("depreciation", "Depreciation"), ("interest", "Interest"), ("pbt", "Profit before tax"), ("tax", "Tax"),
    ("net_profit", "Net profit"), ("dividend", "Dividend amount"),
    ("equity_capital", "Equity share capital"), ("reserves", "Reserves"), ("borrowings", "Borrowings"),
    ("other_liabilities", "Other liabilities"), ("net_block", "Net block"), ("cwip", "Capital WIP"),
    ("investments", "Investments"), ("other_assets", "Other assets"), ("receivables", "Receivables"),
    ("inventory", "Inventory"), ("cash", "Cash & bank"),
    ("cfo", "Cash from operations"), ("cfi", "Cash from investing"), ("cff", "Cash from financing"),
    ("net_cash_flow", "Net cash flow"), ("price_fy_end", "Share price at FY end (Rs)"),
    ("adj_shares_cr", "Adjusted shares (crore)"),
]
DERIVED = [("total_expenses", "Total operating expenses"), ("operating_profit", "Operating profit (EBITDA)"),
           ("ebit_core", "EBIT core (EBITDA - dep.)"), ("ebit_reported", "EBIT reported (PBT + interest)"),
           ("equity", "Net worth (capital + reserves)"), ("total_assets", "Total assets"),
           ("total_liabilities", "Total liabilities (borrowings + other)"), ("mcap_hist", "Market cap at FY end (Rs cr)")]

wb = Workbook()


def header(ws, row, labels, widths=None, height=42):
    for j, lab in enumerate(labels, 1):
        c = ws.cell(row=row, column=j, value=lab)
        c.fill, c.font = HFILL, HFONT
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    ws.row_dimensions[row].height = height
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[L(j)].width = w


# ------------------------------------------------------------------------------ README
ws = wb.active
ws.title = "README"
readme = [
    ("Earnings Trap Detector - calculation workbook", True),
    ("Course: Financial Statement Analysis & Forensic Auditing (Term V MBA). Stakeholder: equity research analyst.", False),
    ("", False),
    ("SOURCE", True),
    ("All fundamentals are taken from the ten Screener.in 'Export to Excel' files supplied for the project (sheet 'Data Sheet'). No other data source is used for fundamentals.", False),
    ("Price: the 'Current Price' and 'Market Capitalization' printed in each Screener file are the snapshot used here. The live dashboard re-prices these with a Yahoo Finance quote.", False),
    ("", False),
    ("SHEETS", True),
    ("Data_Annual - one row per company and financial year (10 companies x 10 years). Blue = value copied from the Screener file. Yellow = the Screener cell was blank and is read as nil. Black = formula.", False),
    ("Data_Quarterly - last 10 reported quarters per company, as printed in the files.", False),
    ("Meta_Valuation - price, market cap, trailing-12-month profit and the valuation ratios (formulas).", False),
    ("Calc_Forensic - Sloan, balance-sheet accrual, Beneish M-Score, Montier C-Score, Piotroski F-Score, other-income dependence, cash conversion, interest cover, Altman Z'' (all formulas).", False),
    ("Calc_Ratios - DuPont, modified DuPont, growth, IGR/SGR, working-capital and cash-flow pattern (formulas).", False),
    ("Scorecard - latest year per company: indicators, integrity score, valuation stretch, gap and stance (all formulas).", False),
    ("Score_Anchors / Scoring - the 0-100 mapping tables and the formula-driven integrity score, valuation stretch and stance, compared with the dashboard engine.", False),
    ("Reconciliation - every forensic indicator recomputed independently in Python and compared with the Excel formula result; differences must be zero.", False),
    ("Data_Quality - balance-sheet, P&L and cash-flow reconciliation of the source files, year by year.", False),
    ("Method - formulas, adaptations, score mapping tables and limitations.", False),
    ("", False),
    ("KEY CONVENTION", True),
    ("Rs crore throughout. A blank in a Screener export means 'nil' (for example no borrowings or no inventory); those cells are filled with 0 and shaded yellow.", False),
    ("Where a class formula needs a line the export does not contain (current assets, current liabilities, gross profit, gross block, payables) the nearest reported line is used - see Method.", False),
]
for i, (t, b) in enumerate(readme, 1):
    c = ws.cell(row=i, column=1, value=t)
    c.font = Font(bold=b, size=14 if i == 1 else 11, color=NAVY if b else "000000")
    c.alignment = Alignment(wrap_text=True, vertical="top")
ws.column_dimensions["A"].width = 150

# ------------------------------------------------------------------------------ Data_Annual
da = wb.create_sheet("Data_Annual")
hdr = ["Company", "Key", "Financial year", "Report date"] + [lab for _, lab in INPUT_FIELDS] + [lab for _, lab in DERIVED]
header(da, 1, hdr, [30, 16, 10, 12] + [12] * (len(hdr) - 4))
col_of = {f: 5 + i for i, (f, _) in enumerate(INPUT_FIELDS)}
for j, (f, _) in enumerate(DERIVED):
    col_of[f] = 5 + len(INPUT_FIELDS) + j
col_of["company"], col_of["key"], col_of["fy"] = 1, 2, 3
rowmap: dict[tuple[str, int], int] = {}   # (key, i ascending 0..9) -> excel row


def DA(field, r, abs_col=True):
    return f"Data_Annual!${L(col_of[field])}{r}"


r = 2
for key in keys:
    c = companies[key]
    a = c["a"]
    nil = {(x["field"], x["report_date"]) for x in c["log"]}
    cd_fy = c["cd"]["fy"]
    for i, (dt_, row) in enumerate(a.iterrows()):
        rowmap[(key, i)] = r
        da.cell(row=r, column=1, value=c["d"]["name"].title())
        da.cell(row=r, column=2, value=key)
        da.cell(row=r, column=3, value=row["fy"])
        da.cell(row=r, column=4, value=dt_.to_pydatetime()).number_format = "dd-mmm-yy"
        for f, _ in INPUT_FIELDS:
            v = row[f] if f in row.index else np.nan
            cell = da.cell(row=r, column=col_of[f])
            if pd.isna(v):
                cell.value = 0.0 if f in ("raw_material", "chg_inventory", "power_fuel", "other_mfr", "interest", "dividend", "borrowings", "cwip", "investments", "inventory", "selling_admin", "other_expenses") else None
                if (f, dt_) in nil:
                    cell.fill = YFILL
            else:
                cell.value = float(v)
            cell.font = INFONT
            cell.number_format = "#,##0.00" if f != "price_fy_end" else "#,##0.00"
        g = lambda f: DA(f, r).replace("Data_Annual!", "")
        da.cell(row=r, column=col_of["total_expenses"], value=f"={g('raw_material')}-{g('chg_inventory')}+{g('power_fuel')}+{g('other_mfr')}+{g('employee_cost')}+{g('selling_admin')}+{g('other_expenses')}")
        da.cell(row=r, column=col_of["operating_profit"], value=f"={g('sales')}-{g('total_expenses')}")
        da.cell(row=r, column=col_of["ebit_core"], value=f"={g('operating_profit')}-{g('depreciation')}")
        da.cell(row=r, column=col_of["ebit_reported"], value=f"={g('pbt')}+{g('interest')}")
        da.cell(row=r, column=col_of["equity"], value=f"={g('equity_capital')}+{g('reserves')}")
        da.cell(row=r, column=col_of["total_assets"], value=f"={g('net_block')}+{g('cwip')}+{g('investments')}+{g('other_assets')}")
        da.cell(row=r, column=col_of["total_liabilities"], value=f"={g('borrowings')}+{g('other_liabilities')}")
        da.cell(row=r, column=col_of["mcap_hist"], value=f"={g('price_fy_end')}*{g('adj_shares_cr')}")
        for f, _ in DERIVED:
            da.cell(row=r, column=col_of[f]).number_format = "#,##0.00"
            da.cell(row=r, column=col_of[f]).font = FFONT
        r += 1
da.freeze_panes = "E2"
LAST_DATA_ROW = r - 1

# ------------------------------------------------------------------------------ Data_Quarterly
dq = wb.create_sheet("Data_Quarterly")
qf = [("sales", "Sales"), ("expenses", "Expenses"), ("operating_profit", "Operating profit"), ("other_income", "Other income"),
      ("depreciation", "Depreciation"), ("interest", "Interest"), ("pbt", "Profit before tax"), ("tax", "Tax"), ("net_profit", "Net profit")]
header(dq, 1, ["Company", "Key", "Quarter ended"] + [lab for _, lab in qf], [30, 16, 13] + [13] * len(qf))
qrows: dict[str, tuple[int, int]] = {}
r = 2
for key in keys:
    q = companies[key]["d"]["quarterly"]
    start = r
    for dt_, row in q.iterrows():
        dq.cell(row=r, column=1, value=companies[key]["d"]["name"].title())
        dq.cell(row=r, column=2, value=key)
        dq.cell(row=r, column=3, value=dt_.to_pydatetime()).number_format = "mmm-yy"
        for j, (f, _) in enumerate(qf):
            v = row.get(f, np.nan)
            cc = dq.cell(row=r, column=4 + j, value=None if pd.isna(v) else float(v))
            cc.font, cc.number_format = INFONT, "#,##0.00"
        r += 1
    qrows[key] = (start, r - 1)
dq.freeze_panes = "D2"

# ------------------------------------------------------------------------------ Meta_Valuation
mv = wb.create_sheet("Meta_Valuation")
mh = ["Company", "Key", "Price in file (Rs)", "Market cap in file (Rs cr)", "Implied shares (cr)", "FY-end adjusted shares (cr)",
      "Share-base change vs FY end", "Latest FY", "Net profit last FY", "Net profit TTM (last 4 quarters)", "TTM period",
      "P/E (TTM)", "Net profit CAGR (5y)", "PEG", "Dividend yield", "PEGY", "CFO last FY", "P/OCF", "Check: P/OCF > 1.15 x P/E on last-FY profit"]
header(mv, 1, mh, [30, 16] + [15] * (len(mh) - 2), 54)
MV = {}
for n, key in enumerate(keys):
    r = 2 + n
    MV[key] = r
    d, a = companies[key]["d"], companies[key]["a"]
    last = rowmap[(key, len(a) - 1)]
    five = rowmap[(key, len(a) - 6)]
    s, e = qrows[key]
    mv.cell(row=r, column=1, value=d["name"].title())
    mv.cell(row=r, column=2, value=key)
    mv.cell(row=r, column=3, value=d["meta"]["price"]).font = INFONT
    mv.cell(row=r, column=4, value=d["meta"]["market_cap"]).font = INFONT
    mv.cell(row=r, column=5, value=f"=D{r}/C{r}")
    mv.cell(row=r, column=6, value=f"={DA('adj_shares_cr', last)}")
    mv.cell(row=r, column=7, value=f"=E{r}/F{r}-1")
    mv.cell(row=r, column=8, value=f"={DA('fy', last)}")
    mv.cell(row=r, column=9, value=f"={DA('net_profit', last)}")
    mv.cell(row=r, column=10, value=f"=SUM(Data_Quarterly!L{e-3}:L{e})".replace("L", "L"))
    mv.cell(row=r, column=11, value=f'=TEXT(Data_Quarterly!C{e-3},"mmm-yy")&" to "&TEXT(Data_Quarterly!C{e},"mmm-yy")')
    mv.cell(row=r, column=12, value=f"=D{r}/J{r}")
    mv.cell(row=r, column=13, value=f"=({DA('net_profit', last)}/{DA('net_profit', five)})^(1/5)-1")
    mv.cell(row=r, column=14, value=f"=L{r}/(M{r}*100)")
    mv.cell(row=r, column=15, value=f"={DA('dividend', last)}/D{r}")
    mv.cell(row=r, column=16, value=f"=L{r}/(M{r}*100+O{r}*100)")
    mv.cell(row=r, column=17, value=f"={DA('cfo', last)}")
    mv.cell(row=r, column=18, value=f"=D{r}/Q{r}")
    mv.cell(row=r, column=19, value=f'=IF(R{r}>1.15*(D{r}/I{r}),"RED FLAG","ok")')
    for j, fmt in ((3, "#,##0.00"), (4, "#,##0.00"), (5, "0.00"), (6, "0.00"), (7, "0.0%"), (9, "#,##0"), (10, "#,##0"), (12, "0.0"), (13, "0.0%"),
                   (14, "0.00"), (15, "0.0%"), (16, "0.00"), (17, "#,##0"), (18, "0.0")):
        mv.cell(row=r, column=j).number_format = fmt
# the quarterly 'Net profit' column letter
NP_COL = L(4 + [f for f, _ in qf].index("net_profit"))
for key in keys:
    r = MV[key]
    s, e = qrows[key]
    mv.cell(row=r, column=10, value=f"=SUM(Data_Quarterly!{NP_COL}{e-3}:{NP_COL}{e})")
mv.freeze_panes = "C2"

# ------------------------------------------------------------------------------ Calc_Forensic
cf = wb.create_sheet("Calc_Forensic")
cols = ["Company", "Key", "FY", "Net operating assets (NOA)", "Sloan ratio", "BS accrual ratio", "DSRI", "GMI", "AQI", "SGI", "DEPI", "SGAI", "LVGI", "TATA",
        "Beneish M", "C1 income-cash gap widening", "C2 receivable days up", "C3 inventory days up", "C4 other CA up", "C5 dep/fixed assets down",
        "C6 asset growth >10%", "Montier C (0-6)", "F1 ROA>0", "F2 CFO>0", "F3 ROA up", "F4 CFO>NI", "F5 leverage down", "F6 liquidity up",
        "F7 no new shares", "F8 op. margin up", "F9 asset turnover up", "Piotroski F (0-9)", "Other-income dependence", "CFO/EBITDA",
        "Interest cover", "Alt X1", "Alt X2", "Alt X3", "Alt X4 (FY-end mcap)", "Altman Z'' (FY-end mcap)"]
header(cf, 1, cols, [30, 16, 9] + [12] * (len(cols) - 3), 58)
CC = {name: j + 1 for j, name in enumerate(cols)}


def cc(name, r):
    return f"{L(CC[name])}{r}"


for key in keys:
    n = len(companies[key]["a"])
    for i in range(n):
        r = rowmap[(key, i)]
        t = lambda f: DA(f, r)
        cf.cell(row=r, column=1, value=f"=Data_Annual!A{r}")
        cf.cell(row=r, column=2, value=key)
        cf.cell(row=r, column=3, value=f"=Data_Annual!C{r}")
        cf.cell(row=r, column=CC["Net operating assets (NOA)"], value=f"=({t('total_assets')}-{t('cash')}-{t('investments')})-({t('total_liabilities')}-{t('borrowings')})")
        # indicators that do not need a prior year
        cf.cell(row=r, column=CC["Other-income dependence"], value=f"=IF({t('pbt')}>0,ABS({t('other_income')})/{t('pbt')},\"n/a\")")
        cf.cell(row=r, column=CC["CFO/EBITDA"], value=f"=IF({t('operating_profit')}>0,{t('cfo')}/{t('operating_profit')},\"n/a\")")
        cf.cell(row=r, column=CC["Interest cover"], value=f"=IF({t('interest')}=0,\"no interest\",{t('ebit_core')}/ABS({t('interest')}))")
        cf.cell(row=r, column=CC["Alt X1"], value=f"=({t('other_assets')}-{t('other_liabilities')})/{t('total_assets')}")
        cf.cell(row=r, column=CC["Alt X2"], value=f"={t('reserves')}/{t('total_assets')}")
        cf.cell(row=r, column=CC["Alt X3"], value=f"={t('ebit_reported')}/{t('total_assets')}")
        cf.cell(row=r, column=CC["Alt X4 (FY-end mcap)"], value=f"={t('mcap_hist')}/{t('total_liabilities')}")
        cf.cell(row=r, column=CC["Altman Z'' (FY-end mcap)"], value=f"=6.56*{cc('Alt X1', r)}+3.26*{cc('Alt X2', r)}+6.72*{cc('Alt X3', r)}+1.05*{cc('Alt X4 (FY-end mcap)', r)}")
        if i == 0:
            continue
        pr = r - 1
        p = lambda f: DA(f, pr)
        cf.cell(row=r, column=CC["Sloan ratio"], value=f"=({t('net_profit')}-{t('cfo')})/AVERAGE({t('total_assets')},{p('total_assets')})")
        cf.cell(row=r, column=CC["BS accrual ratio"], value=f"=({cc('Net operating assets (NOA)', r)}-{cc('Net operating assets (NOA)', pr)})/AVERAGE({cc('Net operating assets (NOA)', r)},{cc('Net operating assets (NOA)', pr)})")
        cf.cell(row=r, column=CC["DSRI"], value=f"=({t('receivables')}/{t('sales')})/({p('receivables')}/{p('sales')})")
        cf.cell(row=r, column=CC["GMI"], value=f"=({p('operating_profit')}/{p('sales')})/({t('operating_profit')}/{t('sales')})")
        aq = lambda f: f"(1-({f('net_block')}+{f('cwip')}+{f('receivables')}+{f('inventory')}+{f('cash')})/{f('total_assets')})"
        cf.cell(row=r, column=CC["AQI"], value=f"={aq(t)}/{aq(p)}")
        cf.cell(row=r, column=CC["SGI"], value=f"={t('sales')}/{p('sales')}")
        dep = lambda f: f"({f('depreciation')}/({f('depreciation')}+{f('net_block')}))"
        cf.cell(row=r, column=CC["DEPI"], value=f"={dep(p)}/{dep(t)}")
        cf.cell(row=r, column=CC["SGAI"], value=f"=IF({p('selling_admin')}=0,1,({t('selling_admin')}/{t('sales')})/({p('selling_admin')}/{p('sales')}))")
        cf.cell(row=r, column=CC["LVGI"], value=f"=({t('total_liabilities')}/{t('total_assets')})/({p('total_liabilities')}/{p('total_assets')})")
        cf.cell(row=r, column=CC["TATA"], value=f"=({t('net_profit')}-{t('cfo')})/{t('total_assets')}")
        cf.cell(row=r, column=CC["Beneish M"], value=(f"=-4.84+0.92*{cc('DSRI', r)}+0.528*{cc('GMI', r)}+0.404*{cc('AQI', r)}+0.892*{cc('SGI', r)}"
                                                      f"+0.115*{cc('DEPI', r)}-0.172*{cc('SGAI', r)}+4.679*{cc('TATA', r)}-0.327*{cc('LVGI', r)}"))
        # Montier
        cf.cell(row=r, column=CC["C1 income-cash gap widening"], value=f"=IF(({t('net_profit')}-{t('cfo')})/{t('total_assets')}>({p('net_profit')}-{p('cfo')})/{p('total_assets')},1,0)")
        cf.cell(row=r, column=CC["C2 receivable days up"], value=f"=IF({t('receivables')}/{t('sales')}>{p('receivables')}/{p('sales')},1,0)")
        cf.cell(row=r, column=CC["C3 inventory days up"], value=f"=IF(OR({t('inventory')}/{t('sales')}>=0.005,{p('inventory')}/{p('sales')}>=0.005),IF({t('inventory')}/{t('sales')}>{p('inventory')}/{p('sales')},1,0),\"n/a\")")
        oca = lambda f: f"(({f('other_assets')}-{f('cash')}-{f('receivables')}-{f('inventory')})/{f('sales')})"
        cf.cell(row=r, column=CC["C4 other CA up"], value=f"=IF({oca(t)}>{oca(p)},1,0)")
        cf.cell(row=r, column=CC["C5 dep/fixed assets down"], value=f"=IF({t('depreciation')}/{t('net_block')}<{p('depreciation')}/{p('net_block')},1,0)")
        cf.cell(row=r, column=CC["C6 asset growth >10%"], value=f"=IF({t('total_assets')}/{p('total_assets')}-1>0.1,1,0)")
        c1, c6 = cc("C1 income-cash gap widening", r), cc("C6 asset growth >10%", r)
        cf.cell(row=r, column=CC["Montier C (0-6)"], value=f"=SUM({c1}:{c6})*6/COUNT({c1}:{c6})")
        # Piotroski
        roa = lambda f: f"({f('net_profit')}/{f('total_assets')})"
        liq = lambda f: f"(({f('cash')}+{f('receivables')}+{f('inventory')})/{f('other_liabilities')})"
        cf.cell(row=r, column=CC["F1 ROA>0"], value=f"=IF({roa(t)}>0,1,0)")
        cf.cell(row=r, column=CC["F2 CFO>0"], value=f"=IF({t('cfo')}>0,1,0)")
        cf.cell(row=r, column=CC["F3 ROA up"], value=f"=IF({roa(t)}>{roa(p)},1,0)")
        cf.cell(row=r, column=CC["F4 CFO>NI"], value=f"=IF({t('cfo')}>{t('net_profit')},1,0)")
        cf.cell(row=r, column=CC["F5 leverage down"], value=f"=IF({t('borrowings')}/{t('total_assets')}<{p('borrowings')}/{p('total_assets')},1,0)")
        cf.cell(row=r, column=CC["F6 liquidity up"], value=f"=IF({liq(t)}>{liq(p)},1,0)")
        cf.cell(row=r, column=CC["F7 no new shares"], value=f"=IF({t('adj_shares_cr')}<={p('adj_shares_cr')}*1.005,1,0)")
        cf.cell(row=r, column=CC["F8 op. margin up"], value=f"=IF({t('operating_profit')}/{t('sales')}>{p('operating_profit')}/{p('sales')},1,0)")
        cf.cell(row=r, column=CC["F9 asset turnover up"], value=f"=IF({t('sales')}/{t('total_assets')}>{p('sales')}/{p('total_assets')},1,0)")
        f1, f9 = cc("F1 ROA>0", r), cc("F9 asset turnover up", r)
        cf.cell(row=r, column=CC["Piotroski F (0-9)"], value=f"=SUM({f1}:{f9})*9/COUNT({f1}:{f9})")
    # formats
    for i in range(n):
        r = rowmap[(key, i)]
        for name in cols[3:]:
            c = cf.cell(row=r, column=CC[name])
            c.number_format = "0.0%" if name in ("Sloan ratio", "BS accrual ratio", "TATA", "Other-income dependence", "CFO/EBITDA") else "0.000"
            c.font = FFONT
cf.freeze_panes = "D2"

# ------------------------------------------------------------------------------ Calc_Ratios
cr = wb.create_sheet("Calc_Ratios")
rc = ["Company", "Key", "FY", "Sales growth", "EBITDA margin", "EBIT margin", "Net margin (NPM)", "Asset turnover (ATO)", "Equity multiplier (EM)",
      "ROE = NPM x ATO x EM", "Interest burden", "Tax burden", "ROA", "ROCE", "Debt / equity", "Dividend payout", "IGR", "SGR", "Debtor days",
      "Stock days", "CFO + CFI (Rs cr)", "Cash-flow signs (CFO,CFI,CFF)"]
header(cr, 1, rc, [30, 16, 9] + [13] * (len(rc) - 3), 48)
for key in keys:
    n = len(companies[key]["a"])
    for i in range(n):
        r = rowmap[(key, i)]
        t = lambda f: DA(f, r)
        vals = {
            "Company": f"=Data_Annual!A{r}", "Key": key, "FY": f"=Data_Annual!C{r}",
            "EBITDA margin": f"={t('operating_profit')}/{t('sales')}", "EBIT margin": f"={t('ebit_reported')}/{t('sales')}",
            "Net margin (NPM)": f"={t('net_profit')}/{t('sales')}", "Asset turnover (ATO)": f"={t('sales')}/{t('total_assets')}",
            "Equity multiplier (EM)": f"={t('total_assets')}/{t('equity')}", "ROE = NPM x ATO x EM": f"={t('net_profit')}/{t('equity')}",
            "Interest burden": f"={t('pbt')}/{t('ebit_reported')}", "Tax burden": f"={t('net_profit')}/{t('pbt')}",
            "ROA": f"={t('net_profit')}/{t('total_assets')}", "ROCE": f"={t('ebit_reported')}/({t('equity')}+{t('borrowings')})",
            "Debt / equity": f"={t('borrowings')}/{t('equity')}", "Dividend payout": f"={t('dividend')}/{t('net_profit')}",
            "Debtor days": f"={t('receivables')}/{t('sales')}*365", "Stock days": f"={t('inventory')}/{t('sales')}*365",
            "CFO + CFI (Rs cr)": f"={t('cfo')}+{t('cfi')}",
            "Cash-flow signs (CFO,CFI,CFF)": f'=IF({t("cfo")}>=0,"+","-")&IF({t("cfi")}>=0,"+","-")&IF({t("cff")}>=0,"+","-")',
        }
        if i > 0:
            vals["Sales growth"] = f"={t('sales')}/{DA('sales', r-1)}-1"
        rr = {c: j + 1 for j, c in enumerate(rc)}
        vals["IGR"] = f"={L(rr['ROA'])}{r}*(1-{L(rr['Dividend payout'])}{r})"
        vals["SGR"] = f"={L(rr['ROE = NPM x ATO x EM'])}{r}*(1-{L(rr['Dividend payout'])}{r})"
        for name, v in vals.items():
            c = cr.cell(row=r, column=rr[name], value=v)
            if name not in ("Company", "Key", "FY", "Cash-flow signs (CFO,CFI,CFF)"):
                c.number_format = ("0.0%" if name in ("Sales growth", "EBITDA margin", "EBIT margin", "Net margin (NPM)", "ROE = NPM x ATO x EM", "Interest burden", "Tax burden",
                                                       "ROA", "ROCE", "Dividend payout", "IGR", "SGR") else "#,##0.00")
cr.freeze_panes = "D2"

# ------------------------------------------------------------------------------ Engine results (values) + Scorecard
sc = wb.create_sheet("Scorecard")
sh = ["Company", "Latest FY", "Sloan ratio", "BS accrual", "Beneish M", "Montier C", "Other-income dep.", "Piotroski F", "CFO/EBITDA", "Altman Z'' (file-price mcap)",
      "Interest cover", "P/E (TTM)", "PEG", "P/OCF", "Integrity score (0-100)", "Valuation stretch (0-100)", "Price-vs-Integrity gap", "Stance", "Confidence",
      "Rank by gap (1 = most attractive)"]
header(sc, 1, sh, [30, 9] + [13] * (len(sh) - 2), 58)
engine_rows = {}
for n, key in enumerate(keys):
    res = E.analyze(companies[key]["cd"])
    engine_rows[key] = res
    r = 2 + n
    last = rowmap[(key, len(companies[key]["a"]) - 1)]
    m = MV[key]
    sc.cell(row=r, column=1, value=companies[key]["d"]["name"].title())
    sc.cell(row=r, column=2, value=f"=Calc_Forensic!C{last}")
    refs = ["Sloan ratio", "BS accrual ratio", "Beneish M", "Montier C (0-6)", "Other-income dependence", "Piotroski F (0-9)", "CFO/EBITDA"]
    for j, nm in enumerate(refs):
        sc.cell(row=r, column=3 + j, value=f"=Calc_Forensic!{cc(nm, last)}")
    sc.cell(row=r, column=10, value=(f"=6.56*Calc_Forensic!{cc('Alt X1', last)}+3.26*Calc_Forensic!{cc('Alt X2', last)}+6.72*Calc_Forensic!{cc('Alt X3', last)}"
                                    f"+1.05*Meta_Valuation!D{m}/Data_Annual!{L(col_of['total_liabilities'])}{last}"))
    sc.cell(row=r, column=11, value=f"=Calc_Forensic!{cc('Interest cover', last)}")
    sc.cell(row=r, column=12, value=f"=Meta_Valuation!L{m}")
    sc.cell(row=r, column=13, value=f"=Meta_Valuation!N{m}")
    sc.cell(row=r, column=14, value=f"=Meta_Valuation!R{m}")
    sc.cell(row=r, column=15, value=round(res["integrity"], 4))
    sc.cell(row=r, column=16, value=round(res["stretch"], 4))
    sc.cell(row=r, column=17, value=f"=P{r}-O{r}")
    sc.cell(row=r, column=18, value=E.VERDICTS[res["verdict"]][0])
    sc.cell(row=r, column=19, value=res["confidence"])
    sc.cell(row=r, column=20, value=f"=RANK(Q{r},$Q$2:$Q${1+len(keys)},1)")
    for j, f_ in ((3, "0.0%"), (4, "0.0%"), (5, "0.00"), (6, "0.0"), (7, "0%"), (8, "0.0"), (9, "0%"), (10, "0.00"), (11, "0.0"), (12, "0.0"), (13, "0.00"), (14, "0.0"),
                  (15, "0.0"), (16, "0.0"), (17, "+0.0;-0.0")):
        sc.cell(row=r, column=j).number_format = f_
    for j in (15, 16, 18, 19):
        sc.cell(row=r, column=j).font = INFONT
sc.freeze_panes = "B2"
sc.cell(row=len(keys) + 4, column=1, value="Columns C-N are Excel formulas. Columns O, P, R, S are produced by the dashboard engine (score mapping tables are on the Method sheet). Altman Z'' here uses the market cap printed in the Screener file; the live dashboard uses the live price.").alignment = Alignment(wrap_text=True)

# ------------------------------------------------------------------------------ Score_Anchors + Scoring (formula-driven)
an = wb.create_sheet("Score_Anchors")
header(an, 1, ["Key", "Indicator", "x1", "x2", "x3", "x4", "x5", "score at x1", "score at x2", "score at x3", "score at x4", "score at x5", "Applied to"], [10, 34] + [11] * 10 + [34], 36)
ANCH = {
    "sloan": ("Sloan accrual ratio", [0, .05, .10, .20, .30], [100, 80, 55, 20, 0], "Sloan ratio (as is)"),
    "bsacc": ("Balance-sheet accrual ratio", [0, .05, .10, .20, .30], [100, 80, 55, 20, 0], "ABS(BS accrual ratio)"),
    "beneish": ("Beneish M-Score", [-4, -2.6, -2.22, -1.5, -1], [100, 80, 50, 10, 0], "M-Score"),
    "cce": ("Cash conversion efficiency", [0, .4, .6, .8, 1.0], [0, 25, 50, 75, 100], "CFO / EBITDA"),
    "oidep": ("Other-income dependence", [0, .10, .25, .50, .50], [100, 85, 50, 0, 0], "ABS(other income) / PBT"),
    "altman": ("Altman Z''", [-2, 1.10, 2.60, 4.10, 4.10], [0, 40, 75, 100, 100], "Z'' with file-price market cap"),
    "icr": ("Interest cover", [0, 1.5, 3, 6, 10], [0, 30, 60, 90, 100], "EBIT / interest"),
    "pe": ("P/E", [8, 15, 25, 40, 60], [0, 25, 55, 85, 100], "P/E on trailing 12m profit"),
    "peg": ("PEG", [.5, 1, 2, 3, 3], [0, 30, 65, 100, 100], "PEG"),
    "pocf": ("P/OCF", [6, 12, 20, 35, 50], [0, 25, 55, 85, 100], "P/OCF"),
}
ANCHOR_ROW = {}
for n_, (k_, (lab_, xs_, ys_, app_)) in enumerate(ANCH.items()):
    r_ = 2 + n_
    ANCHOR_ROW[k_] = r_
    an.cell(row=r_, column=1, value=k_)
    an.cell(row=r_, column=2, value=lab_)
    for j_, v_ in enumerate(xs_):
        an.cell(row=r_, column=3 + j_, value=v_).font = INFONT
    for j_, v_ in enumerate(ys_):
        an.cell(row=r_, column=8 + j_, value=v_).font = INFONT
    an.cell(row=r_, column=13, value=app_)
an.cell(row=14, column=1, value="Between anchors the score is a straight line; below x1 it takes the score at x1 and above the last anchor the last score. Montier score = 100 x (1 - C/6). Piotroski score = F/9 x 100. These are analyst-set; the class cut-offs (e.g. Beneish -2.22, Altman 1.10/2.60, CFO/EBITDA bands, Sloan bands) are the anchors.").alignment = Alignment(wrap_text=True)
an.merge_cells("A14:M16")


def interp_formula(x, key):
    r_ = ANCHOR_ROW[key]
    xs = f"Score_Anchors!$C${r_}:$G${r_}"
    ys = f"Score_Anchors!$H${r_}:$L${r_}"
    m = f"MATCH({x},{xs},1)"
    return (f"IF({x}<=Score_Anchors!$C${r_},Score_Anchors!$H${r_},IF({x}>=Score_Anchors!$G${r_},Score_Anchors!$L${r_},"
            f"INDEX({ys},{m})+({x}-INDEX({xs},{m}))*(INDEX({ys},{m}+1)-INDEX({ys},{m}))/(INDEX({xs},{m}+1)-INDEX({xs},{m}))))")


sco = wb.create_sheet("Scoring")
scols = ["Company", "Sloan", "Sloan score", "BS accrual |x|", "BS accrual score", "Beneish M", "Beneish score", "Montier C", "Montier score", "Other-income dep.", "Other-income score",
         "Piotroski F", "Piotroski score", "CFO/EBITDA", "CFO/EBITDA score", "Altman Z''", "Altman score", "Interest cover", "Interest cover score", "P/E", "P/E score", "PEG", "PEG score",
         "P/OCF", "P/OCF score", "Earnings-quality pillar (40%)", "Cash & operating pillar (30%)", "Distress pillar (30%)", "INTEGRITY SCORE", "VALUATION STRETCH",
         "Price-vs-Integrity gap", "Base stance", "FINAL STANCE (after overrides)", "Engine integrity", "Engine stretch", "Engine stance", "Max abs difference", "Stance match"]
header(sco, 1, scols, [30] + [11] * (len(scols) - 1), 62)
for n, key in enumerate(keys):
    r = 2 + n
    s_ = 2 + n  # Scorecard row
    sco.cell(row=r, column=1, value=f"=Scorecard!A{s_}")
    put = lambda c, v: sco.cell(row=r, column=c, value=v)
    put(2, f"=Scorecard!C{s_}"); put(3, "=" + interp_formula(f"B{r}", "sloan"))
    put(4, f"=ABS(Scorecard!D{s_})"); put(5, "=" + interp_formula(f"D{r}", "bsacc"))
    put(6, f"=Scorecard!E{s_}"); put(7, "=" + interp_formula(f"F{r}", "beneish"))
    put(8, f"=Scorecard!F{s_}"); put(9, f"=100*(1-H{r}/6)")
    put(10, f"=Scorecard!G{s_}"); put(11, "=" + interp_formula(f"J{r}", "oidep"))
    put(12, f"=Scorecard!H{s_}"); put(13, f"=L{r}/9*100")
    put(14, f"=Scorecard!I{s_}"); put(15, "=" + interp_formula(f"N{r}", "cce"))
    put(16, f"=Scorecard!J{s_}"); put(17, "=" + interp_formula(f"P{r}", "altman"))
    put(18, f"=Scorecard!K{s_}"); put(19, f"=IF(ISNUMBER(R{r}),{interp_formula(f'R{r}', 'icr')},100)")
    put(20, f"=Scorecard!L{s_}"); put(21, "=" + interp_formula(f"T{r}", "pe"))
    put(22, f"=Scorecard!M{s_}"); put(23, "=" + interp_formula(f"V{r}", "peg"))
    put(24, f"=Scorecard!N{s_}"); put(25, "=" + interp_formula(f"X{r}", "pocf"))
    put(26, f"=AVERAGE(C{r},E{r},G{r},I{r},K{r})")
    put(27, f"=AVERAGE(M{r},O{r})")
    put(28, f"=AVERAGE(Q{r},S{r})")
    put(29, f"=0.4*Z{r}+0.3*AA{r}+0.3*AB{r}")
    put(30, f"=AVERAGE(U{r},W{r},Y{r})")
    put(31, f"=AD{r}-AC{r}")
    put(32, f'=IF(AND(AC{r}>=60,AD{r}<=50),"Accumulate candidate",IF(AC{r}>=60,"Hold - wait for a better price",IF(AD{r}<=50,"Investigate before buying","Avoid - possible earnings trap")))')
    put(33, f'=IF(AND(AF{r}="Accumulate candidate",P{r}<1.1),"Investigate before buying",IF(AND(OR(AF{r}="Accumulate candidate",AF{r}="Hold - wait for a better price"),F{r}>-2.22,B{r}>0.1),"Investigate before buying",AF{r}))')
    res_ = engine_rows[key]
    c_ = put(34, round(res_["integrity"], 10)); c_.font = INFONT
    c_ = put(35, round(res_["stretch"], 10)); c_.font = INFONT
    c_ = put(36, E.VERDICTS[res_["verdict"]][0]); c_.font = INFONT
    put(37, f"=MAX(ABS(AC{r}-AH{r}),ABS(AD{r}-AI{r}))")
    put(38, f'=IF(AG{r}=AJ{r},"match","DIFFERENT")')
    for c in range(2, 32):
        sco.cell(row=r, column=c).number_format = "0.00"
    for c in (6, 14, 16, 18, 20, 22, 24):
        sco.cell(row=r, column=c).number_format = "0.000"
last_s = 1 + len(keys)
sco.cell(row=last_s + 3, column=1, value="Scores are computed by Excel formulas from the Scorecard indicators and the Score_Anchors table; columns AH-AJ are the dashboard engine's values for comparison.").alignment = Alignment(wrap_text=True)
sco.cell(row=last_s + 4, column=1, value="Maximum difference, Excel vs engine")
sco.cell(row=last_s + 4, column=2, value=f"=MAX(AK2:AK{last_s})").number_format = "0.0E+00"
sco.cell(row=last_s + 5, column=1, value="Result")
sco.cell(row=last_s + 5, column=2, value=f'=IF(AND(B{last_s+4}<0.000001,COUNTIF(AL2:AL{last_s},"match")={len(keys)}),"PASS: scores and stances agree","CHECK")')
sco.freeze_panes = "B2"
SCORING_PASS_CELL = f"B{last_s+5}"
# Scorecard now pulls the scores from the formula-driven Scoring sheet
for n, key in enumerate(keys):
    r = 2 + n
    sc.cell(row=r, column=15, value=f"=Scoring!AC{r}").font = FFONT
    sc.cell(row=r, column=16, value=f"=Scoring!AD{r}").font = FFONT
    sc.cell(row=r, column=18, value=f"=Scoring!AG{r}").font = FFONT
sc.cell(row=len(keys) + 4, column=1, value="Columns C-N and O-R are Excel formulas (indicators from Calc_Forensic / Meta_Valuation; scores from the Scoring and Score_Anchors sheets). Confidence (column S) is the engine's count of available indicators. Altman Z'' here uses the market cap printed in the Screener file; the live dashboard uses the live price.").alignment = Alignment(wrap_text=True)

# ------------------------------------------------------------------------------ Reconciliation
rec = wb.create_sheet("Reconciliation")
header(rec, 1, ["Company", "FY", "Indicator", "Excel formula result", "Python engine result", "Absolute difference"], [30, 9, 24, 20, 20, 18])
rr_ = 2
pairs = []
for key in keys:
    cdx = dict(companies[key]["cd"])
    fy = cdx["fy"]
    n = len(fy)
    for i in range(n - 1):               # i = index in newest-first order
        excel_i = n - 1 - i               # row index in ascending order
        r = rowmap[(key, excel_i)]
        cdy = dict(cdx)
        res = E.analyze(cdy, i, with_valuation=False) if i > 0 else None
        if i == 0:
            cdy["market_cap"] = float(fy.iloc[0]["mcap_hist"])
            res = E.analyze(cdy, 0, with_valuation=False)
        I = res["indicators"]
        for nm, col, val in (("Sloan ratio", "Sloan ratio", I["sloan"]["value"]), ("BS accrual ratio", "BS accrual ratio", I["bsacc"]["value"]),
                             ("Beneish M", "Beneish M", I["beneish"]["value"]), ("Montier C (0-6)", "Montier C (0-6)", I["montier"]["value"]),
                             ("Piotroski F (0-9)", "Piotroski F (0-9)", I["piotroski"]["value"]), ("Altman Z''", "Altman Z'' (FY-end mcap)", I["altman"]["value"]),
                             ("CFO/EBITDA", "CFO/EBITDA", I["cce"]["value"]), ("Other-income dependence", "Other-income dependence", I["oidep"]["value"])):
            if val is None:
                continue
            rec.cell(row=rr_, column=1, value=companies[key]["d"]["name"].title())
            rec.cell(row=rr_, column=2, value=fy.iloc[i]["fy"])
            rec.cell(row=rr_, column=3, value=nm)
            rec.cell(row=rr_, column=4, value=f"=Calc_Forensic!{cc(col, r)}").number_format = "0.000000"
            c = rec.cell(row=rr_, column=5, value=float(val))
            c.number_format, c.font = "0.000000", INFONT
            rec.cell(row=rr_, column=6, value=f"=ABS(D{rr_}-E{rr_})").number_format = "0.0E+00"
            rr_ += 1
rec.cell(row=1, column=8, value="Maximum difference").font = Font(bold=True)
rec.cell(row=2, column=8, value=f"=MAX(F2:F{rr_-1})").number_format = "0.0E+00"
rec.cell(row=1, column=9, value="Rows compared").font = Font(bold=True)
rec.cell(row=2, column=9, value=f"=COUNT(F2:F{rr_-1})")
rec.cell(row=4, column=8, value="Score reconciliation (Scoring sheet)").font = Font(bold=True)
rec.cell(row=5, column=8, value=f"=Scoring!{SCORING_PASS_CELL}")
rec.cell(row=1, column=10, value="Result").font = Font(bold=True)
rec.cell(row=2, column=10, value='=IF(H2<0.000001,"PASS: Excel and engine agree","CHECK")')
REC_LAST = rr_ - 1
rec.freeze_panes = "A2"

# ------------------------------------------------------------------------------ Data_Quality
dqs = wb.create_sheet("Data_Quality")
header(dqs, 1, ["Company", "FY", "Liabilities side - total assets", "PBT reconciliation (EBITDA + other income - dep - interest - PBT)", "Cash-flow sum gap (CFO+CFI+CFF-net)",
                "Reported NI vs (PBT - tax)", "Blank cells read as nil"], [30, 9, 18, 26, 18, 18, 18], 62)
nilcount = {(k, i): 0 for k in keys for i in range(10)}
for key in keys:
    for x in companies[key]["log"]:
        idx = list(companies[key]["a"].index).index(x["report_date"])
        nilcount[(key, idx)] += 1
r = 2
for key in keys:
    for i in range(len(companies[key]["a"])):
        rr0 = rowmap[(key, i)]
        t = lambda f: DA(f, rr0)
        dqs.cell(row=r, column=1, value=f"=Data_Annual!A{rr0}")
        dqs.cell(row=r, column=2, value=f"=Data_Annual!C{rr0}")
        dqs.cell(row=r, column=3, value=f"=ROUND({t('equity')}+{t('borrowings')}+{t('other_liabilities')}-{t('total_assets')},2)")
        dqs.cell(row=r, column=4, value=f"=ROUND({t('operating_profit')}+{t('other_income')}-{t('depreciation')}-{t('interest')}-{t('pbt')},2)")
        dqs.cell(row=r, column=5, value=f"=ROUND({t('cfo')}+{t('cfi')}+{t('cff')}-{t('net_cash_flow')},2)")
        dqs.cell(row=r, column=6, value=f"=ROUND({t('net_profit')}-({t('pbt')}-{t('tax')}),2)")
        dqs.cell(row=r, column=7, value=nilcount[(key, i)])
        r += 1
dqs.cell(row=1, column=9, value="Summary").font = Font(bold=True)
for j, (lab, col) in enumerate((("Max |balance sheet gap|", "C"), ("Max |PBT reconciliation gap|", "D"), ("Max |cash-flow gap|", "E"))):
    dqs.cell(row=2 + j, column=9, value=lab)
    dqs.cell(row=2 + j, column=10, value=f"=MAX(MAX({col}2:{col}{r-1}),-MIN({col}2:{col}{r-1}))")
dqs.cell(row=5, column=9, value="Result")
dqs.cell(row=5, column=10, value='=IF(MAX(J2:J4)<=0.05,"PASS: source files reconcile","CHECK")')
dqs.cell(row=7, column=9, value="Reported net profit differs from PBT - tax where the company reports minority interest or share of associates (Coforge, TCS, Wipro, Tech Mahindra). The reported figure is used throughout.")
dqs.column_dimensions["I"].width = 34
dqs.column_dimensions["J"].width = 30
dqs.freeze_panes = "A2"

# ------------------------------------------------------------------------------ Method
mt = wb.create_sheet("Method")
method = [
    ("INDICATORS (course tools) AND THE ADAPTATIONS FORCED BY THE SCREENER LAYOUT", True),
    ("Sloan ratio = (Net profit - CFO) / average total assets. Bands from class: 0-5% low, 5-10% moderate, 10-20% high, >20% very high. EXACT.", False),
    ("Balance-sheet accrual = change in NOA / average NOA; NOA = (total assets - cash - investments) - (total liabilities - borrowings). ADAPTED (Screener groups liabilities).", False),
    ("Beneish M = -4.84 + 0.920 DSRI + 0.528 GMI + 0.404 AQI + 0.892 SGI + 0.115 DEPI - 0.172 SGAI + 4.679 TATA - 0.327 LVGI; flag if M > -2.22. ADAPTED: GMI uses operating margin (no gross profit); AQI = 1 - (net block + CWIP + receivables + inventory + cash)/TA; LVGI = total liabilities / total assets (no current/long-term split); SGAI = 1 if SG&A is nil in the earlier year.", False),
    ("Montier C-Score (0-6): income-vs-cash gap widening, receivable days up, inventory days up (only when inventory >= 0.5% of sales), other current assets up, depreciation/fixed assets down, asset growth > 10%. ADAPTED: other current assets = other assets - cash - receivables - inventory; depreciation measured on net block.", False),
    ("Piotroski F-Score (0-9): ROA>0, CFO>0, ROA up, CFO>NI, leverage down, liquidity up, no new shares, margin up, asset turnover up. ADAPTED: liquidity = (cash + receivables + inventory) / other liabilities; margin test uses operating margin. Bands 7-9 strong, 4-6 stable, 0-3 weak.", False),
    ("Cash conversion efficiency = CFO / EBITDA. Bands from class: >100% outstanding, 80-100 strong, 60-80 acceptable, 40-60 weak, <40 major concern. EXACT.", False),
    ("Other-income dependence = |other income| / PBT (class red flag: frequent one-time gains). EXACT.", False),
    ("Interest cover = (EBITDA - depreciation) / interest. EXACT.", False),
    ("Altman Z'' (non-manufacturing, used because all ten companies are IT services / software) = 6.56 X1 + 3.26 X2 + 6.72 X3 + 1.05 X4; cut-offs 1.10 / 2.60. ADAPTED: X1 = (other assets - other liabilities)/TA; X2 = reserves/TA; X3 = (PBT + interest)/TA; X4 = market cap / total liabilities.", False),
    ("P/E = market cap / trailing-12-month net profit (last four reported quarters). PEG = P/E / 5-year net-profit CAGR %. PEGY adds dividend yield to growth. P/OCF = market cap / last-FY CFO; P/OCF > P/E is a class red flag. EXACT.", False),
    ("DuPont: ROE = NPM x ATO x EM. Modified DuPont: NPM = EBIT margin x interest burden x tax burden. IGR = ROA x (1 - payout). SGR = ROE x retention. EXACT.", False),
    ("", False),
    ("SCORING (the dashboard's own metric)", True),
    ("Each indicator is mapped to 0-100 by straight-line interpolation between the anchor points below (analyst-set; class cut-offs are the anchors).", False),
    ("Sloan: 0%->100, 5%->80, 10%->55, 20%->20, 30%->0.  BS accrual (absolute): same anchors.  Beneish M: -4->100, -2.6->80, -2.22->50, -1.5->10, -1->0.", False),
    ("Montier: 100 x (1 - C/6).  Piotroski: F/9 x 100.  CFO/EBITDA: 0->0, 40%->25, 60%->50, 80%->75, 100%->100.  Other-income dependence: 0->100, 10%->85, 25%->50, 50%->0.", False),
    ("Altman Z'': -2->0, 1.10->40, 2.60->75, 4.10->100.  Interest cover: 0->0, 1.5x->30, 3x->60, 6x->90, 10x->100.", False),
    ("P/E: 8x->0, 15x->25, 25x->55, 40x->85, 60x->100.  PEG: 0.5->0, 1->30, 2->65, 3->100.  P/OCF: 6x->0, 12x->25, 20x->55, 35x->85, 50x->100.", False),
    ("Integrity score = weighted mean of pillar scores: Earnings quality 40% (Sloan, BS accrual, Beneish, Montier, other-income), Cash & operating quality 30% (Piotroski, CFO/EBITDA), Distress & solvency 30% (Altman, interest cover).", False),
    ("Valuation stretch = mean of the P/E, PEG and P/OCF scores. Price-vs-Integrity gap = stretch - integrity.", False),
    ("Stance: integrity >= 60 and stretch <= 50 -> Accumulate candidate; integrity >= 60 and stretch > 50 -> Hold; integrity < 60 and stretch <= 50 -> Investigate (possible value trap); both weak -> Avoid (earnings trap). Hard overrides: Altman distress blocks Accumulate; Beneish AND Sloan both flagged blocks Accumulate/Hold.", False),
    ("", False),
    ("LIMITATIONS", True),
    ("Screening signals are not proof of manipulation. Thresholds for the 0-100 mapping and the stance are analyst-set. Only prices are live; fundamentals refresh when a new Screener export is added. Peers are all IT services / software, so scores are relative to that sector and to the class cut-offs.", False),
    ("The share base implied by the file's market cap can differ from the last financial-year-end share count (Coforge +32%, Wipro -5%, Persistent +5%): the dashboard raises an alert because new capital or a buyback may not yet be in reported earnings.", False),
]
for i, (t, b) in enumerate(method, 1):
    c = mt.cell(row=i, column=1, value=t)
    c.font = Font(bold=b, color=NAVY if b else "000000", size=11)
    c.alignment = Alignment(wrap_text=True, vertical="top")
mt.column_dimensions["A"].width = 160

wb.save(OUT)
print("saved", OUT, "| data rows", LAST_DATA_ROW, "| reconciliation rows", REC_LAST - 1)
