"""
engine.py - Equity Research Integrity Dashboard: calculation engine.

All fundamentals come from the Screener.in Excel exports supplied for the project (no other source).
Only the share price is live; it re-prices market capitalisation, P/E, P/OCF, PEG and Altman X4.

Each indicator carries a `basis`:
  exact   - computed exactly as defined in the course material
  adapted - the course formula needs a line item the Screener export does not report
            (current assets, current liabilities, gross profit, gross block, payables); the closest
            available line item is used and the proxy is stated in `note` / the Method sheet.
Nothing is estimated or filled in: if an input is missing the indicator shows 'n/a' and names the gap.
"""
from __future__ import annotations

import math
from typing import Any

import numpy as np
import pandas as pd


# ---------------------------------------------------------------------------------------------
# helpers
# ---------------------------------------------------------------------------------------------
def _v(x: Any) -> float | None:
    try:
        if x is None:
            return None
        f = float(x)
        return None if (math.isnan(f) or math.isinf(f)) else f
    except (TypeError, ValueError):
        return None


def _div(a, b):
    a, b = _v(a), _v(b)
    if a is None or b is None or b == 0:
        return None
    return a / b


def _interp(x, pts):
    xs, ys = zip(*pts)
    return float(np.interp(x, xs, ys))


class Row:
    """One fiscal year of canonical fields (floats / None). `fy` is sorted newest first."""

    def __init__(self, fy: pd.DataFrame, i: int):
        self.ok = 0 <= i < len(fy)
        self._r = fy.iloc[i] if self.ok else None

    def __getitem__(self, k):
        return _v(self._r[k]) if self.ok and k in self._r.index else None


def _ind(key, label, pillar, value=None, display="n/a", zone="na", score=None, note="", missing=None,
         formula="", detail=None, basis="exact"):
    return dict(key=key, label=label, pillar=pillar, value=value, display=display, zone=zone, score=score,
                note=note, missing=missing or [], formula=formula, detail=detail or {}, basis=basis)


def _na(key, label, pillar, missing, formula="", basis="exact"):
    return _ind(key, label, pillar, note="Cannot be computed - missing: " + ", ".join(missing),
                missing=missing, formula=formula, basis=basis)


PILLARS = {"Earnings quality": 0.40, "Cash & operating quality": 0.30, "Distress & solvency": 0.30}
ALL_KEYS = ["sloan", "bsacc", "beneish", "montier", "oidep", "piotroski", "cce", "altman", "icr",
            "pe", "peg", "pocf"]
INTEGRITY_KEYS = ["sloan", "bsacc", "beneish", "montier", "oidep", "piotroski", "cce", "altman", "icr"]


def _days(num, den):
    x = _div(num, den)
    return None if x is None else x * 365


# ---------------------------------------------------------------------------------------------
# indicators
# ---------------------------------------------------------------------------------------------
def ind_sloan(t: Row, p: Row):
    f = "Sloan ratio = (Net profit - Cash from operations) / average total assets"
    need = {"net profit": t["net_profit"], "cash from operations": t["cfo"], "total assets": t["total_assets"]}
    m = [k for k, v in need.items() if v is None]
    if m:
        return _na("sloan", "Sloan accrual ratio", "Earnings quality", m, f)
    ta = t["total_assets"] if p["total_assets"] is None else (t["total_assets"] + p["total_assets"]) / 2
    r = (t["net_profit"] - t["cfo"]) / ta
    score = _interp(r, [(0, 100), (0.05, 80), (0.10, 55), (0.20, 20), (0.30, 0)])
    if r <= 0.05:
        zone, band = "good", "low (0-5%) or cash-backed"
    elif r <= 0.10:
        zone, band = "watch", "moderate (5-10%)"
    elif r <= 0.20:
        zone, band = "bad", "high (10-20%)"
    else:
        zone, band = "bad", "very high (>20%)"
    return _ind("sloan", "Sloan accrual ratio", "Earnings quality", r, f"{r*100:.1f}%", zone, score,
                f"Accruals are {band}.", formula=f)


def _noa(r: Row):
    ta, cash, inv, tl, debt = r["total_assets"], r["cash"], r["investments"], r["total_liabilities"], r["borrowings"]
    if None in (ta, cash, inv, tl, debt):
        return None
    return (ta - cash - inv) - (tl - debt)


def ind_bsacc(t: Row, p: Row):
    f = "BS accrual ratio = change in NOA / average NOA ; NOA = (Total assets - cash - investments) - (Total liabilities - borrowings)"
    n1, n0 = _noa(t), _noa(p)
    if n1 is None or n0 is None or (n1 + n0) == 0:
        return _na("bsacc", "Balance-sheet accrual ratio", "Earnings quality", ["two consecutive balance sheets"], f, "adapted")
    r = (n1 - n0) / ((n1 + n0) / 2)
    a = abs(r)
    score = _interp(a, [(0, 100), (0.05, 80), (0.10, 55), (0.20, 20), (0.30, 0)])
    zone = "good" if a <= 0.05 else "watch" if a <= 0.10 else "bad"
    note = ("Net operating assets moved sharply relative to their base." if zone == "bad"
            else "Net operating assets are changing at a moderate pace." if zone == "watch"
            else "Net operating assets are stable.")
    return _ind("bsacc", "Balance-sheet accrual ratio", "Earnings quality", r, f"{r*100:.1f}%", zone, score,
                note + " Cash and investments treated as financial assets.", formula=f, basis="adapted")


def ind_beneish(t: Row, p: Row):
    f = ("M = -4.84 + 0.920 DSRI + 0.528 GMI + 0.404 AQI + 0.892 SGI + 0.115 DEPI - 0.172 SGAI + 4.679 TATA - 0.327 LVGI ; "
         "manipulation flag if M > -2.22")
    d: dict[str, float | None] = {}
    d["DSRI"] = _div(_div(t["receivables"], t["sales"]), _div(p["receivables"], p["sales"]))
    d["GMI"] = _div(_div(p["operating_profit"], p["sales"]), _div(t["operating_profit"], t["sales"]))  # operating-margin proxy

    def aq(r):
        parts = [r["net_block"], r["cwip"], r["receivables"], r["inventory"], r["cash"], r["total_assets"]]
        if None in parts:
            return None
        return 1 - (r["net_block"] + r["cwip"] + r["receivables"] + r["inventory"] + r["cash"]) / r["total_assets"]

    d["AQI"] = _div(aq(t), aq(p))
    d["SGI"] = _div(t["sales"], p["sales"])

    def dep(r):
        if r["depreciation"] is None or r["net_block"] is None:
            return None
        return _div(r["depreciation"], r["depreciation"] + r["net_block"])

    d["DEPI"] = _div(dep(p), dep(t))
    sg1, sg0 = _div(t["selling_admin"], t["sales"]), _div(p["selling_admin"], p["sales"])
    d["SGAI"] = _div(sg1, sg0)
    d["LVGI"] = _div(_div(t["total_liabilities"], t["total_assets"]), _div(p["total_liabilities"], p["total_assets"]))
    d["TATA"] = _div(None if None in (t["net_profit"], t["cfo"]) else t["net_profit"] - t["cfo"], t["total_assets"])
    approx = False
    if d["SGAI"] is None:
        d["SGAI"] = 1.0
        approx = True
    miss = [k for k, v in d.items() if v is None]
    if miss:
        return _na("beneish", "Beneish M-Score", "Earnings quality", miss, f, "adapted")
    m = (-4.84 + 0.920 * d["DSRI"] + 0.528 * d["GMI"] + 0.404 * d["AQI"] + 0.892 * d["SGI"] + 0.115 * d["DEPI"]
         - 0.172 * d["SGAI"] + 4.679 * d["TATA"] - 0.327 * d["LVGI"])
    score = _interp(m, [(-4, 100), (-2.6, 80), (-2.22, 50), (-1.5, 10), (-1.0, 0)])
    zone = "bad" if m > -2.22 else "good"
    note = ("Above the -2.22 cut-off: profile resembles known manipulators." if zone == "bad"
            else "Below the -2.22 cut-off: no manipulation signal.")
    note += " Adapted: GMI uses operating margin; AQI/LVGI use the Screener asset and liability groupings."
    if approx:
        note += " SG&A not reported: SGAI set to neutral 1.0."
    return _ind("beneish", "Beneish M-Score", "Earnings quality", m, f"{m:.2f}", zone, score, note, formula=f,
                detail={k: round(v, 3) for k, v in d.items()}, basis="adapted")


def ind_montier(t: Row, p: Row):
    f = "C-Score (0-6): one point per manipulation sign; 0 = no evidence, 6 = lots"
    tests: dict[str, bool | None] = {}
    a1 = _div(None if None in (t["net_profit"], t["cfo"]) else t["net_profit"] - t["cfo"], t["total_assets"])
    a0 = _div(None if None in (p["net_profit"], p["cfo"]) else p["net_profit"] - p["cfo"], p["total_assets"])
    tests["Income-vs-cash divergence widening"] = None if None in (a1, a0) else a1 > a0
    d1, d0 = _days(t["receivables"], t["sales"]), _days(p["receivables"], p["sales"])
    tests["Receivable days rising"] = None if None in (d1, d0) else d1 > d0
    i1, i0 = _days(t["inventory"], t["sales"]), _days(p["inventory"], p["sales"])
    material = (_div(t["inventory"], t["sales"]) or 0) >= 0.005 or (_div(p["inventory"], p["sales"]) or 0) >= 0.005
    tests["Inventory days rising"] = None if (None in (i1, i0) or not material) else i1 > i0

    def oca(r):
        if None in (r["other_assets"], r["cash"], r["receivables"], r["inventory"], r["sales"]):
            return None
        return (r["other_assets"] - r["cash"] - r["receivables"] - r["inventory"]) / r["sales"]

    o1, o0 = oca(t), oca(p)
    tests["Other current assets rising"] = None if None in (o1, o0) else o1 > o0
    g1, g0 = _div(t["depreciation"], t["net_block"]), _div(p["depreciation"], p["net_block"])
    tests["Depreciation / fixed assets falling"] = None if None in (g1, g0) else g1 < g0
    ag = _div(t["total_assets"], p["total_assets"])
    tests["Asset growth above 10%"] = None if ag is None else (ag - 1) > 0.10
    avail = {k: v for k, v in tests.items() if v is not None}
    if len(avail) < 5:
        return _na("montier", "Montier C-Score", "Earnings quality", [k for k, v in tests.items() if v is None], f, "adapted")
    c = sum(avail.values()) * 6 / len(avail)
    zone = "good" if c <= 1.5 else "watch" if c <= 3.5 else "bad"
    hits = [k for k, v in avail.items() if v]
    note = "No signs triggered." if not hits else "Triggered: " + "; ".join(hits) + "."
    note += " Adapted: other current assets = other assets less cash, receivables, inventory; depreciation measured on net block."
    return _ind("montier", "Montier C-Score", "Earnings quality", c, f"{c:.1f}/6", zone,
                100 * (1 - c / 6), note, formula=f, detail={k: ("yes" if v else "no") for k, v in avail.items()},
                basis="adapted")


def ind_oidep(t: Row):
    f = "Other-income dependence = |Other income| / Profit before tax  (course red flag: frequent one-time gains)"
    oi, pbt = t["other_income"], t["pbt"]
    if oi is None or pbt is None or pbt <= 0:
        return _na("oidep", "Other-income dependence", "Earnings quality", ["other income", "positive PBT"], f)
    r = abs(oi) / pbt
    score = _interp(r, [(0, 100), (0.10, 85), (0.25, 50), (0.50, 0)])
    zone = "good" if r <= 0.10 else "watch" if r <= 0.25 else "bad"
    note = ("Core operations drive profit." if zone == "good" else
            "Non-operating items are a noticeable share of profit." if zone == "watch" else
            "Profit leans heavily on non-operating items.")
    if oi < 0:
        note += " Other income was negative this year."
    return _ind("oidep", "Other-income dependence", "Earnings quality", r, f"{r*100:.0f}%", zone, score, note, formula=f)


def ind_piotroski(t: Row, p: Row):
    f = "F-Score (0-9): profitability, leverage/liquidity and efficiency tests; 7-9 strong, 4-6 stable, 0-3 weak"

    def roa(r):
        return _div(r["net_profit"], r["total_assets"])

    def lev(r):
        return _div(r["borrowings"], r["total_assets"])

    def liq(r):
        if None in (r["cash"], r["receivables"], r["inventory"]):
            return None
        return _div(r["cash"] + r["receivables"] + r["inventory"], r["other_liabilities"])

    def opm(r):
        return _div(r["operating_profit"], r["sales"])

    def at(r):
        return _div(r["sales"], r["total_assets"])

    r1, r0 = roa(t), roa(p)
    tests = {
        "ROA positive": None if r1 is None else r1 > 0,
        "Operating cash flow positive": None if t["cfo"] is None else t["cfo"] > 0,
        "ROA improving": None if None in (r1, r0) else r1 > r0,
        "CFO greater than net profit": None if None in (t["cfo"], t["net_profit"]) else t["cfo"] > t["net_profit"],
        "Leverage falling": None if None in (lev(t), lev(p)) else lev(t) < lev(p),
        "Liquidity improving (proxy)": None if None in (liq(t), liq(p)) else liq(t) > liq(p),
        "No new shares issued": None if None in (t["shares"], p["shares"]) else t["shares"] <= p["shares"] * 1.005,
        "Operating margin improving (proxy for gross margin)": None if None in (opm(t), opm(p)) else opm(t) > opm(p),
        "Asset turnover improving": None if None in (at(t), at(p)) else at(t) > at(p),
    }
    avail = {k: v for k, v in tests.items() if v is not None}
    if len(avail) < 7:
        return _na("piotroski", "Piotroski F-Score", "Cash & operating quality",
                   [k for k, v in tests.items() if v is None], f, "adapted")
    passed = sum(avail.values())
    fs = passed * 9 / len(avail)
    zone = "good" if fs >= 7 else "watch" if fs >= 4 else "bad"
    failed = [k for k, v in avail.items() if not v]
    note = "All tests passed." if not failed else "Failed: " + "; ".join(failed) + "."
    note += " Adapted: liquidity and margin tests use the closest reported items."
    return _ind("piotroski", "Piotroski F-Score", "Cash & operating quality", fs,
                f"{passed}/{len(avail)}", zone, fs / 9 * 100, note, formula=f,
                detail={k: ("pass" if v else "fail") for k, v in avail.items()}, basis="adapted")


def ind_cce(t: Row):
    f = "Cash Conversion Efficiency = CFO / EBITDA  (>100% outstanding, 80-100 strong, 60-80 acceptable, 40-60 weak, <40 major concern)"
    if t["cfo"] is None or t["operating_profit"] is None or t["operating_profit"] <= 0:
        miss = []
        if t["cfo"] is None:
            miss.append("cash from operations")
        if t["operating_profit"] is None or t["operating_profit"] <= 0:
            miss.append("positive EBITDA")
        return _na("cce", "Cash conversion efficiency", "Cash & operating quality", miss, f)
    r = t["cfo"] / t["operating_profit"]
    score = _interp(r, [(0, 0), (0.4, 25), (0.6, 50), (0.8, 75), (1.0, 100)])
    band, zone = (("outstanding", "good") if r >= 1.0 else ("strong", "good") if r >= 0.8 else
                  ("acceptable", "watch") if r >= 0.6 else ("weak", "bad") if r >= 0.4 else ("a major concern", "bad"))
    return _ind("cce", "Cash conversion efficiency", "Cash & operating quality", r, f"{r*100:.0f}%", zone, score,
                f"EBITDA-to-cash conversion is {band}.", formula=f)


def ind_altman(t: Row, mve: float | None):
    f = "Z'' = 6.56 X1 + 3.26 X2 + 6.72 X3 + 1.05 X4  (non-manufacturing / services; cut-offs 1.10 and 2.60). X4 uses LIVE market cap"
    ta = t["total_assets"]
    x1 = None if None in (t["other_assets"], t["other_liabilities"], ta) or not ta else (t["other_assets"] - t["other_liabilities"]) / ta
    x2 = _div(t["reserves"], ta)
    x3 = _div(t["ebit_reported"], ta)
    x4 = _div(mve, t["total_liabilities"])
    xs = {"X1 (net other assets / TA)": x1, "X2 (reserves / TA)": x2, "X3 (EBIT / TA)": x3, "X4 (market cap / liabilities)": x4}
    miss = [k for k, v in xs.items() if v is None]
    if miss:
        return _na("altman", "Altman Z''-Score", "Distress & solvency", miss, f, "adapted")
    z = 6.56 * x1 + 3.26 * x2 + 6.72 * x3 + 1.05 * x4
    lo, hi = 1.10, 2.60
    score = _interp(z, [(-2, 0), (lo, 40), (hi, 75), (hi + 1.5, 100)])
    zone = "bad" if z < lo else "watch" if z < hi else "good"
    label = {"bad": "distress zone", "watch": "grey zone", "good": "safe zone"}[zone]
    return _ind("altman", "Altman Z''-Score", "Distress & solvency", z, (">10" if z > 10 else f"{z:.2f}"), zone, score,
                f"{label.capitalize()} (cut-offs {lo} / {hi}). Adapted: working capital = other assets less other liabilities; retained earnings = reserves.",
                formula=f, detail={k: round(v, 3) for k, v in xs.items()}, basis="adapted")


def ind_icr(t: Row):
    f = "Interest coverage = EBIT (operating profit - depreciation) / interest"
    if t["ebit_core"] is None or t["interest"] is None:
        return _na("icr", "Interest coverage", "Distress & solvency", ["EBIT", "interest"], f)
    if t["interest"] == 0:
        return _ind("icr", "Interest coverage", "Distress & solvency", None, "no interest", "good", 100,
                    "No interest cost reported.", formula=f)
    r = t["ebit_core"] / abs(t["interest"])
    score = _interp(r, [(0, 0), (1.5, 30), (3, 60), (6, 90), (10, 100)])
    zone = "bad" if r < 1.5 else "watch" if r < 3 else "good"
    return _ind("icr", "Interest coverage", "Distress & solvency", r, (">100x" if r > 100 else f"{r:.1f}x"), zone, score,
                f"Operating profit covers interest {r:.1f} times.", formula=f)


def ind_valuation(t: Row, mcap, ttm_ni, fy: pd.DataFrame, i: int, use_ttm: bool):
    out = {}
    ni_for_pe = ttm_ni if (use_ttm and ttm_ni is not None) else t["net_profit"]
    basis_txt = "trailing 12 months (last four reported quarters)" if (use_ttm and ttm_ni is not None) else "financial-year net profit"
    f_pe = f"P/E = market capitalisation / net profit ({basis_txt})"
    pe = None
    if mcap is None or ni_for_pe is None:
        out["pe"] = _na("pe", "P/E", "Valuation", ["market cap" if mcap is None else "net profit"], f_pe)
    elif ni_for_pe <= 0:
        out["pe"] = _ind("pe", "P/E", "Valuation", None, "loss-making", "bad", 100, "Net profit is not positive.", formula=f_pe)
    else:
        pe = mcap / ni_for_pe
        out["pe"] = _ind("pe", "P/E", "Valuation", pe, f"{pe:.1f}x", "good" if pe <= 20 else "watch" if pe <= 35 else "bad",
                         _interp(pe, [(8, 0), (15, 25), (25, 55), (40, 85), (60, 100)]),
                         f"Price relative to {basis_txt}.", formula=f_pe)
    f_peg = "PEG = P/E / net-profit CAGR % (up to 5 years of reported net profit)"
    series = [(k, _v(fy.iloc[k]["net_profit"])) for k in range(i, min(len(fy), i + 6))]
    series = [(k, v) for k, v in series if v is not None]
    g = None
    if len(series) >= 3 and series[0][1] > 0 and series[-1][1] > 0:
        n = series[-1][0] - series[0][0]
        g = (series[0][1] / series[-1][1]) ** (1 / n) - 1 if n > 0 else None
    if pe is None or g is None:
        out["peg"] = _na("peg", "PEG", "Valuation", (["positive P/E"] if pe is None else []) + (["positive profit history"] if g is None else []), f_peg)
    elif g <= 0:
        out["peg"] = _ind("peg", "PEG", "Valuation", None, "n.m.", "bad", None,
                          f"Profit is shrinking ({g*100:.1f}% a year); PEG not meaningful.", formula=f_peg)
    else:
        peg = pe / (g * 100)
        dy = _div(t["dividend"], mcap)
        det = {"growth": g, "dividend_yield": dy}
        if dy is not None:
            det["pegy"] = pe / (g * 100 + dy * 100)
        out["peg"] = _ind("peg", "PEG", "Valuation", peg, f"{peg:.2f}", "good" if peg <= 1.2 else "watch" if peg <= 2 else "bad",
                          _interp(peg, [(0.5, 0), (1, 30), (2, 65), (3, 100)]),
                          f"Profit CAGR {g*100:.1f}% a year.", formula=f_peg, detail=det)
    pe_fy = None if (mcap is None or t["net_profit"] is None or t["net_profit"] <= 0) else mcap / t["net_profit"]
    f_po = "P/OCF = market capitalisation / cash from operations (last financial year). Class rule: P/OCF > P/E (same financial year) is a red flag"
    if mcap is None or t["cfo"] is None:
        out["pocf"] = _na("pocf", "P/OCF", "Valuation", ["market cap" if mcap is None else "cash from operations"], f_po)
    elif t["cfo"] <= 0:
        out["pocf"] = _ind("pocf", "P/OCF", "Valuation", None, "negative CFO", "bad", 100, "Operating cash flow is not positive.", formula=f_po)
    else:
        po = mcap / t["cfo"]
        zone = "good" if po <= 18 else "watch" if po <= 30 else "bad"
        note = "Price relative to operating cash flow."
        if pe_fy is not None and po > pe_fy * 1.15:
            note, zone = "P/OCF is above P/E on the same financial-year profit: earnings are not matched by cash (class red flag).", "bad"
        out["pocf"] = _ind("pocf", "P/OCF", "Valuation", po, f"{po:.1f}x", zone,
                           _interp(po, [(6, 0), (12, 25), (20, 55), (35, 85), (50, 100)]), note, formula=f_po,
                           detail={"pe_fy": pe_fy})
    return out


# ---------------------------------------------------------------------------------------------
# scores, verdict, alerts
# ---------------------------------------------------------------------------------------------
def pillar_scores(inds):
    ps = {}
    for pillar in PILLARS:
        sc = [v["score"] for v in inds.values() if v["pillar"] == pillar and v["score"] is not None]
        ps[pillar] = float(np.mean(sc)) if sc else None
    avail = {k: v for k, v in ps.items() if v is not None}
    if not avail:
        return ps, None
    w = sum(PILLARS[k] for k in avail)
    return ps, sum(PILLARS[k] * v for k, v in avail.items()) / w


def valuation_stretch(inds):
    sc = [inds[k]["score"] for k in ("pe", "peg", "pocf") if k in inds and inds[k]["score"] is not None]
    return float(np.mean(sc)) if sc else None


VERDICTS = {
    "ACCUMULATE": ("Accumulate candidate", "Quality earnings at a price that is not stretched.", "#0E8A7D"),
    "HOLD": ("Hold - wait for a better price", "Earnings look sound, but the price already asks a lot of them.", "#3B5BDB"),
    "INVESTIGATE": ("Investigate before buying", "Looks cheap, but the earnings-quality signals do not support it - possible value trap.", "#C98200"),
    "AVOID": ("Avoid - possible earnings trap", "Price is stretched while the numbers behind it look weak.", "#C03A2B"),
    "PARTIAL": ("Partial view only", "Not enough data to combine quality and price into a verdict.", "#6B7585"),
}


def decide(integrity, stretch, inds, n_avail):
    conf = "High" if n_avail >= 10 else "Medium" if n_avail >= 6 else "Low"
    n_int = sum(1 for k in INTEGRITY_KEYS if inds.get(k, {}).get("score") is not None)
    if integrity is None or stretch is None or n_int < 3:
        return "PARTIAL", conf
    hi_q, cheap = integrity >= 60, stretch <= 50
    key = "ACCUMULATE" if hi_q and cheap else "HOLD" if hi_q else "INVESTIGATE" if cheap else "AVOID"
    if key == "ACCUMULATE" and inds.get("altman", {}).get("zone") == "bad":
        key = "INVESTIGATE"
    if key in ("ACCUMULATE", "HOLD") and inds.get("beneish", {}).get("zone") == "bad" and inds.get("sloan", {}).get("zone") == "bad":
        key = "INVESTIGATE"
    return key, conf


CHECKS = {
    "profit_cash": "Reconcile profit to cash flow; look for revenue booked but not collected.",
    "receivables": "Review debtor ageing, top-customer concentration and customer verification (Kore Digital pattern).",
    "inventory": "Check inventory build-up and whether costs are being deferred.",
    "accruals": "Decompose accruals; test for accrual-based earnings management.",
    "beneish": "Treat as a screening signal, not proof; examine the individual indices.",
    "noncash": "Check one-time gains, other income and working-capital swings.",
    "distress": "Review liquidity, refinancing risk and covenant headroom.",
    "interest": "Stress-test debt servicing.",
    "cash": "Look at working-capital drag and capitalised costs.",
    "leverage": "Find what is driving liabilities: provisions, deferred revenue, borrowings or related-party balances.",
    "multi": "Escalate to a forensic review: related parties, bank trail, auditor remarks.",
    "oi": "Split profit into core and non-operating; test whether other income will recur.",
    "clean": "Focus due diligence on valuation and growth durability.",
    "sharebase": "A new issue, buyback or acquisition after year-end may not yet be in reported earnings; read the latest quarterly note before relying on P/E.",
}


def make_alerts(inds, t: Row, p: Row, share_check=None):
    A = []

    def add(sev, title, ev, ck):
        A.append(dict(severity=sev, title=title, evidence=ev, check=CHECKS[ck]))

    ni_g, cfo_g = _div(t["net_profit"], p["net_profit"]), _div(t["cfo"], p["cfo"])
    if ni_g and ni_g > 1.05 and t["cfo"] is not None and p["cfo"] is not None and t["cfo"] < p["cfo"]:
        if t["cfo"] < 0:
            ev = f"Net profit grew {100*(ni_g-1):.0f}% while operating cash flow turned negative."
        elif cfo_g is not None:
            ev = f"Net profit grew {100*(ni_g-1):.0f}% while operating cash flow fell {100*(1-cfo_g):.0f}%."
        else:
            ev = "Net profit grew while operating cash flow fell."
        add("red" if t["cfo"] < (t["net_profit"] or 0) else "amber", "Profit up, cash flow down", ev, "profit_cash")
    d = inds.get("beneish", {}).get("detail", {})
    if d.get("DSRI") and d["DSRI"] > 1.2:
        add("red" if d["DSRI"] > 1.4 else "amber", "Receivables growing faster than sales",
            f"Receivables-to-sales index is {d['DSRI']:.2f} (1.00 = unchanged).", "receivables")
    if inds.get("montier", {}).get("detail", {}).get("Inventory days rising") == "yes" and (_div(t["inventory"], t["sales"]) or 0) >= 0.005:
        add("amber", "Inventory days rising", "Stock is taking longer to sell than last year.", "inventory")
    if inds.get("sloan", {}).get("zone") == "bad":
        add("red", "High accruals", f"Sloan ratio is {inds['sloan']['display']}: profit is not matched by cash.", "accruals")
    elif inds.get("sloan", {}).get("zone") == "watch":
        add("amber", "Moderate accruals", f"Sloan ratio is {inds['sloan']['display']}.", "accruals")
    mc = inds.get("montier", {})
    if mc.get("zone") == "bad":
        add("amber", "Montier C-Score elevated", f"C-Score {mc['display']}: " + mc["note"].split(" Adapted")[0], "accruals")
    if inds.get("beneish", {}).get("zone") == "bad":
        add("red", "Beneish screen flagged", f"M-Score {inds['beneish']['display']} is above the -2.22 cut-off.", "beneish")
    po_ = inds.get("pocf", {}).get("value")
    pe_fy_ = inds.get("pocf", {}).get("detail", {}).get("pe_fy")
    if pe_fy_ and po_ and po_ > pe_fy_ * 1.15:
        add("amber", "Valuation rests on non-cash earnings",
            f"P/OCF {po_:.1f}x is above P/E {pe_fy_:.1f}x on the same financial-year profit.", "noncash")
    z = inds.get("altman", {})
    if z.get("zone") == "bad":
        add("red", "Altman distress zone", f"Z'' = {z['display']}.", "distress")
    elif z.get("zone") == "watch":
        add("amber", "Altman grey zone", f"Z'' = {z['display']}.", "distress")
    ic = inds.get("icr", {})
    if ic.get("zone") == "bad":
        add("red", "Thin interest cover", f"EBIT covers interest only {ic['display']}.", "interest")
    cc = inds.get("cce", {})
    if cc.get("zone") == "bad":
        add("amber", "Weak cash conversion", f"CFO is {cc['display']} of EBITDA.", "cash")
    elif cc.get("zone") == "watch":
        add("amber", "Cash conversion only acceptable", f"CFO is {cc['display']} of EBITDA.", "cash")
    lv = inds.get("beneish", {}).get("detail", {}).get("LVGI")
    if lv and lv > 1.2:
        add("amber", "Liabilities rising faster than assets", f"Liabilities-to-assets index {lv:.2f} (1.00 = unchanged).", "leverage")
    oi = inds.get("oidep", {})
    if oi.get("zone") in ("watch", "bad"):
        add("amber" if oi["zone"] == "watch" else "red", "Profit leans on other income",
            f"Other income is {oi['display']} of profit before tax.", "oi")
    if share_check is not None and abs(share_check) > 0.05:
        add("amber", "Share base changed since year-end",
            f"Current market cap implies {share_check*100:+.0f}% shares versus the last financial year-end.", "sharebase")
    n_red = sum(1 for k in ("sloan", "bsacc", "beneish", "montier") if inds.get(k, {}).get("zone") == "bad")
    if n_red >= 3:
        add("red", "Several forensic screens agree", f"{n_red} of 4 earnings-quality screens are flagged.", "multi")
    if all(inds.get(k, {}).get("zone") == "good" for k in ("piotroski", "cce", "icr")):
        add("green", "Clean quality profile", "Strong F-Score, strong cash conversion and comfortable interest cover.", "clean")
    A.sort(key=lambda a: {"red": 0, "amber": 1, "green": 2}[a["severity"]])
    return A


# ---------------------------------------------------------------------------------------------
# orchestration
# ---------------------------------------------------------------------------------------------
def make_company(name, meta, annual, quarterly, ticker=None):
    """Build the company dict used everywhere. `annual` is the output of to_canonical (ascending dates)."""
    a = annual.copy()
    a["shares"] = a["adj_shares_cr"] if "adj_shares_cr" in a else np.nan
    a["mcap_hist"] = a["price_fy_end"] * a["adj_shares_cr"] if "price_fy_end" in a and "adj_shares_cr" in a else np.nan
    fy = a.sort_index(ascending=False)  # newest first
    q = quarterly.sort_index()
    ttm = None
    if q is not None and len(q) >= 4 and q["net_profit"].iloc[-4:].notna().all():
        ttm = dict(net_profit=float(q["net_profit"].iloc[-4:].sum()), sales=float(q["sales"].iloc[-4:].sum()),
                   operating_profit=float(q["operating_profit"].iloc[-4:].sum()),
                   period=f"{q.index[-4].strftime('%b-%y')} to {q.index[-1].strftime('%b-%y')}")
    return dict(name=name, ticker=ticker, fy=fy, quarterly=q, ttm=ttm, file_price=meta.get("price"),
                file_mcap=meta.get("market_cap"), price=meta.get("price"), market_cap=meta.get("market_cap"),
                live=False)


def apply_live_price(cd: dict, live_price: float | None):
    """Re-price market cap with a live quote (scales the file's market cap; the share count is the file's)."""
    cd = dict(cd)
    if live_price and cd.get("file_price"):
        cd["price"] = live_price
        cd["market_cap"] = cd["file_mcap"] * live_price / cd["file_price"]
        cd["live"] = True
    return cd


def analyze(cd: dict, i: int = 0, price_factor: float = 1.0, with_valuation: bool = True) -> dict:
    fy = cd["fy"]
    if fy is None or len(fy) < 2:
        return dict(ok=False, error="Need at least two years of statements.")
    t, p = Row(fy, i), Row(fy, i + 1)
    if i == 0:
        mcap = None if cd.get("market_cap") is None else cd["market_cap"] * price_factor
        ttm_ni = cd["ttm"]["net_profit"] if cd.get("ttm") else None
        use_ttm = True
    else:
        mcap, ttm_ni, use_ttm = t["mcap_hist"], None, False
    inds = {"sloan": ind_sloan(t, p), "bsacc": ind_bsacc(t, p), "beneish": ind_beneish(t, p),
            "montier": ind_montier(t, p), "oidep": ind_oidep(t), "piotroski": ind_piotroski(t, p),
            "cce": ind_cce(t), "altman": ind_altman(t, mcap), "icr": ind_icr(t)}
    if with_valuation:
        inds.update(ind_valuation(t, mcap, ttm_ni, fy, i, use_ttm))
    n_avail = sum(1 for k in ALL_KEYS if k in inds and inds[k]["zone"] != "na")
    pillars, integrity = pillar_scores(inds)
    stretch = valuation_stretch(inds) if with_valuation else None
    verdict, conf = decide(integrity, stretch, inds, n_avail)
    gap = None if (integrity is None or stretch is None) else stretch - integrity
    share_check = None
    if i == 0 and cd.get("file_mcap") and cd.get("file_price") and t["shares"]:
        share_check = (cd["file_mcap"] / cd["file_price"]) / t["shares"] - 1
    ni = t["net_profit"]
    eq, debt = t["equity"], t["borrowings"]
    sg = _div(t["sales"], p["sales"])
    perf = dict(
        sales=t["sales"], sales_growth=None if sg is None else sg - 1,
        ebitda=t["operating_profit"], ebitda_margin=_div(t["operating_profit"], t["sales"]),
        net_profit=ni, net_margin=_div(ni, t["sales"]), roe=_div(ni, eq),
        roce=_div(t["ebit_reported"], None if eq is None or debt is None else eq + debt),
        debt_equity=_div(debt, eq), cfo=t["cfo"], market_cap=mcap,
    )
    return dict(ok=True, fy_label=fy.iloc[i]["fy"], fy_index=i, indicators=inds, pillars=pillars, integrity=integrity,
                stretch=stretch, gap=gap, verdict=verdict, confidence=conf, coverage=(n_avail, len(ALL_KEYS)), share_check=share_check,
                alerts=make_alerts(inds, t, p, share_check if i == 0 else None), perf=perf)


def history(cd: dict) -> pd.DataFrame:
    """Integrity, valuation stretch and gap for every fiscal year (past years use year-end price x adjusted shares)."""
    rows = []
    fy = cd["fy"]
    for i in range(len(fy) - 1):
        r = analyze(cd, i, with_valuation=True)
        if not r.get("ok"):
            continue
        row = dict(FY=r["fy_label"], Integrity=r["integrity"], **r["pillars"])
        row["Valuation stretch"] = r["stretch"]
        row["Gap"] = r["gap"]
        rows.append(row)
    return pd.DataFrame(rows).iloc[::-1].reset_index(drop=True)


def ratio_table(cd: dict) -> pd.DataFrame:
    """Year-by-year ratio set for an equity analyst (DuPont, modified DuPont, growth, IGR/SGR, cash-flow pattern)."""
    a = cd["fy"].sort_index()
    out = pd.DataFrame(index=a["fy"])
    out["Sales (Rs cr)"] = a["sales"].values
    out["Sales growth"] = a["sales"].pct_change().values
    out["EBITDA margin"] = (a["operating_profit"] / a["sales"]).values
    out["EBIT margin (reported)"] = (a["ebit_reported"] / a["sales"]).values
    out["Net profit (Rs cr)"] = a["net_profit"].values
    out["Net profit growth"] = a["net_profit"].pct_change().values
    out["Net margin (NPM)"] = (a["net_profit"] / a["sales"]).values
    out["Asset turnover (ATO)"] = (a["sales"] / a["total_assets"]).values
    out["Equity multiplier (EM)"] = (a["total_assets"] / a["equity"]).values
    out["ROE = NPM x ATO x EM"] = (a["net_profit"] / a["equity"]).values
    out["Interest burden (PBT/EBIT)"] = (a["pbt"] / a["ebit_reported"]).values
    out["Tax burden (NI/PBT)"] = (a["net_profit"] / a["pbt"]).values
    out["ROA"] = (a["net_profit"] / a["total_assets"]).values
    out["ROCE"] = (a["ebit_reported"] / (a["equity"] + a["borrowings"])).values
    out["Debt / equity"] = (a["borrowings"] / a["equity"]).values
    payout = (a["dividend"] / a["net_profit"])
    out["Dividend payout"] = payout.values
    out["IGR = ROA x (1 - payout)"] = out["ROA"].values * (1 - payout.values)
    out["SGR = ROE x retention"] = out["ROE = NPM x ATO x EM"].values * (1 - payout.values)
    out["Debtor days"] = (a["receivables"] / a["sales"] * 365).values
    out["CFO / EBITDA"] = (a["cfo"] / a["operating_profit"]).values
    out["CFO + CFI (Rs cr)"] = (a["cfo"] + a["cfi"]).values

    def life(r):
        s = ("+" if r["cfo"] >= 0 else "-", "+" if r["cfi"] >= 0 else "-", "+" if r["cff"] >= 0 else "-")
        m = {("-", "-", "+"): "Introduction", ("+", "-", "+"): "Growth", ("+", "-", "-"): "Mature",
             ("+", "+", "-"): "Mature / harvesting", ("-", "+", "+"): "Stress / restructuring",
             ("-", "+", "-"): "Decline", ("+", "+", "+"): "Cash build", ("-", "-", "-"): "Distress"}
        return f"{''.join(s)} {m.get(s, '')}".strip()

    out["Cash-flow pattern (CFO,CFI,CFF)"] = a.apply(life, axis=1).values
    return out


def backtest(companies: dict) -> pd.DataFrame:
    """Exploratory test: does the year-end gap precede weaker next-year price returns? (prices exclude dividends)."""
    rows = []
    for k, cd in companies.items():
        fy = cd["fy"]
        for i in range(1, len(fy) - 1):
            r = analyze(cd, i)
            p0, p1 = _v(fy.iloc[i]["price_fy_end"]), _v(fy.iloc[i - 1]["price_fy_end"])
            if r.get("ok") and r["gap"] is not None and p0 and p1:
                rows.append(dict(Company=k, FY=fy.iloc[i]["fy"], Integrity=r["integrity"], Stretch=r["stretch"],
                                 Gap=r["gap"], NextYearReturn=p1 / p0 - 1))
    df = pd.DataFrame(rows)
    if len(df):
        df["GapRankInYear"] = df.groupby("FY")["Gap"].rank(pct=True)
    return df
