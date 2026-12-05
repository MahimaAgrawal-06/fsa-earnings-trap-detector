"""
Earnings Trap Detector - an AI-assisted decision-support dashboard for an EQUITY RESEARCH ANALYST.
Decision supported: buy / hold / avoid / investigate for IT-services and software stocks.
Fundamentals: Screener.in exports in data/raw (audited for internal consistency). Price: live (Yahoo Finance).
"""
from __future__ import annotations

import concurrent.futures as cf
import glob
import html
import io
import json
import os
from datetime import datetime

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

import ai_layer as AI
import engine as E
from screener_loader import load_screener, to_canonical

st.set_page_config(page_title="Earnings Trap Detector", page_icon="📈", layout="wide", initial_sidebar_state="expanded")

BASE = os.path.dirname(os.path.abspath(__file__))
YAHOO = {"coforge": "COFORGE.NS", "hcl": "HCLTECH.NS", "infosys": "INFY.NS", "mphasis": "MPHASIS.NS",
         "oracle": "OFSS.NS", "persistent": "PERSISTENT.NS", "tata consultancy": "TCS.NS", "tcs": "TCS.NS",
         "tech mahindra": "TECHM.NS", "wipro": "WIPRO.NS", "zensar": "ZENSARTECH.NS"}
SHORT = {"Tech_Mahindra": "Tech Mahindra", "Oracle_Fin_Serv": "Oracle FSS", "HCL_Technologies": "HCL Tech",
         "Persistent_Systems": "Persistent", "Zensar_Tech": "Zensar"}
LABEL_POS = {"Persistent_Systems": "middle left", "Coforge": "top center", "Tech_Mahindra": "middle right", "Mphasis": "top center",
             "Oracle_Fin_Serv": "top center", "HCL_Technologies": "middle right", "Wipro": "middle left", "TCS": "bottom right",
             "Infosys": "middle right", "Zensar_Tech": "middle right"}
INK, MUTED, LINE = "#172033", "#5B6577", "#DDE2EA"
TEAL, BLUE, AMBER, RED, GREY = "#0E8A7D", "#3B5BDB", "#C98200", "#C03A2B", "#6B7585"
ZONE_COL = {"good": TEAL, "watch": AMBER, "bad": RED, "na": GREY, "info": GREY}
SEV_COL = {"red": RED, "amber": AMBER, "green": TEAL}

CSS = f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Sans:wght@400;500;600;700&display=swap');
html, body, [class*="css"], .stMarkdown, button, input {{ font-family: 'IBM Plex Sans', system-ui, sans-serif; color:{INK}; }}
.stApp {{ background:#F2F4F8; }}
.block-container {{ padding-top: 4.2rem; max-width: 1400px; }}
section[data-testid="stSidebar"] {{ background:#FFFFFF; border-right:1px solid {LINE}; }}
.card {{ background:#fff; border:1px solid {LINE}; border-radius:10px; padding:16px 18px; }}
.hdr {{ display:flex; flex-wrap:wrap; gap:18px 30px; align-items:flex-end; }}
.hdr .name {{ font-size:1.55rem; font-weight:700; letter-spacing:-0.01em; line-height:1.1; }}
.hdr .sub {{ color:{MUTED}; font-size:.83rem; margin-top:3px; }}
.hdr .kv .k {{ color:{MUTED}; font-size:.72rem; text-transform:uppercase; letter-spacing:.06em; }}
.hdr .kv .v {{ font-size:1.18rem; font-weight:600; }}
.verdict {{ border-radius:10px; padding:18px 20px; color:#fff; }}
.verdict .lab {{ font-size:.72rem; letter-spacing:.09em; text-transform:uppercase; opacity:.85; }}
.verdict .big {{ font-size:1.7rem; font-weight:700; line-height:1.15; margin:4px 0 6px; }}
.verdict .why {{ font-size:.95rem; opacity:.95; }}
.score {{ background:#fff; border:1px solid {LINE}; border-radius:10px; padding:12px 14px; }}
.score .k {{ color:{MUTED}; font-size:.72rem; text-transform:uppercase; letter-spacing:.06em; }}
.score .v {{ font-size:1.9rem; font-weight:700; line-height:1.1; }}
.score .d {{ color:{MUTED}; font-size:.78rem; }}
.q5 {{ background:#fff; border:1px solid {LINE}; border-radius:10px; padding:12px 14px; height:100%; }}
.q5 .k {{ color:{BLUE}; font-size:.72rem; font-weight:700; text-transform:uppercase; letter-spacing:.07em; margin-bottom:4px; }}
.q5 .v {{ font-size:.88rem; line-height:1.4; }}
.chip {{ display:inline-block; padding:2px 9px; border-radius:99px; font-size:.74rem; font-weight:600; color:#fff; }}
.alert {{ border-left:4px solid; background:#fff; border-radius:6px; padding:9px 12px; margin-bottom:8px; border-top:1px solid {LINE}; border-right:1px solid {LINE}; border-bottom:1px solid {LINE}; }}
.alert .t {{ font-weight:600; font-size:.92rem; }}
.alert .e {{ font-size:.84rem; color:{MUTED}; }}
.alert .c {{ font-size:.82rem; margin-top:2px; }}
.small {{ color:{MUTED}; font-size:.8rem; }}
h2, h3 {{ letter-spacing:-0.01em; }}
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)


# --------------------------------------------------------------------------------------------- data
@st.cache_resource(show_spinner="Reading the Screener files...")
def load_universe() -> dict:
    out = {}
    # Screener exports may sit in data/raw (intended) or directly in the repository root (if folders were flattened on upload)
    paths, seen = [], set()
    for p in glob.glob(os.path.join(BASE, "data", "raw", "*.xlsx")) + glob.glob(os.path.join(BASE, "*.xlsx")):
        nm = os.path.basename(p)
        if nm.upper().startswith("FSAFA") or nm in seen:
            continue
        seen.add(nm)
        paths.append(p)
    for f in sorted(paths):
        try:
            d = load_screener(f)
            a, log = to_canonical(d["annual"])
            cd = E.make_company(d["name"], d["meta"], a, d["quarterly"])
            cd["nil_blanks"] = len(log)
            cd["ticker"] = yahoo_for(d["name"])
            out[os.path.basename(f)[:-5]] = cd
        except Exception as e:  # keep the app alive if one file is malformed
            st.sidebar.warning(f"Could not read {os.path.basename(f)}: {e}")
    return out


def yahoo_for(name: str) -> str | None:
    n = name.lower()
    for k, v in YAHOO.items():
        if k in n:
            return v
    return None


def _one_quote(tk: str):
    import yfinance as yf
    try:
        fi = yf.Ticker(tk).fast_info
        px = float(fi["last_price"])
        prev = float(fi["previous_close"])
        if px > 0:
            return tk, dict(price=px, prev=prev)
    except Exception:
        pass
    try:
        h = yf.Ticker(tk).history(period="5d")
        if len(h):
            return tk, dict(price=float(h["Close"].iloc[-1]), prev=float(h["Close"].iloc[-2]) if len(h) > 1 else None)
    except Exception:
        pass
    return tk, None


@st.cache_data(ttl=300, show_spinner=False)
def live_quotes(tickers: tuple) -> dict:
    res = {}
    with cf.ThreadPoolExecutor(max_workers=6) as ex:
        for tk, q in ex.map(_one_quote, tickers):
            if q:
                res[tk] = q
    res["_asof"] = datetime.now().strftime("%d %b %Y, %H:%M")
    return res


def priced(universe: dict, use_live: bool):
    """Return (companies with the price applied, quote dict)."""
    quotes = {}
    if use_live:
        tks = tuple(sorted({c["ticker"] for c in universe.values() if c.get("ticker")}))
        try:
            quotes = live_quotes(tks)
        except Exception:
            quotes = {}
    out = {}
    for k, cd in universe.items():
        q = quotes.get(cd.get("ticker")) if quotes else None
        c = E.apply_live_price(cd, q["price"] if q else None)
        c["prev"] = q["prev"] if q else None
        out[k] = c
    return out, quotes


# --------------------------------------------------------------------------------------------- format helpers
def esc(x) -> str:
    return html.escape(str(x))


def fmt_cr(x):
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return "n/a"
    return f"Rs {x/1e5:,.2f} lakh cr" if abs(x) >= 1e5 else f"Rs {x:,.0f} cr"


def fmt_pct(x, d=1):
    return "n/a" if x is None or (isinstance(x, float) and np.isnan(x)) else f"{x*100:.{d}f}%"


def chip(text, color):
    return f'<span class="chip" style="background:{color}">{esc(text)}</span>'


LAYOUT = dict(margin=dict(l=10, r=10, t=36, b=10), paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
              font=dict(family="IBM Plex Sans", color=INK, size=12), legend=dict(orientation="h", y=-0.2))


def fig_style(fig, h=320, title=None):
    fig.update_layout(height=h, title=dict(text=title, x=0, font=dict(size=14)) if title else None, **LAYOUT)
    fig.update_xaxes(gridcolor="#E9EDF3", zeroline=False)
    fig.update_yaxes(gridcolor="#E9EDF3", zeroline=False)
    return fig


# --------------------------------------------------------------------------------------------- charts
def quadrant(peers: pd.DataFrame, selected: str, h=420):
    fig = go.Figure()
    fig.add_shape(type="rect", x0=0, x1=60, y0=50, y1=100, fillcolor="rgba(192,58,43,.07)", line_width=0)
    fig.add_shape(type="rect", x0=60, x1=100, y0=0, y1=50, fillcolor="rgba(14,138,125,.08)", line_width=0)
    fig.add_shape(type="line", x0=60, x1=60, y0=0, y1=100, line=dict(color=GREY, dash="dot", width=1))
    fig.add_shape(type="line", x0=0, x1=100, y0=50, y1=50, line=dict(color=GREY, dash="dot", width=1))
    for x, y, t in ((3, 97, "EARNINGS TRAP - avoid"), (63, 97, "Good earnings, rich price - hold"),
                    (3, 3, "Cheap but weak - investigate"), (63, 3, "ACCUMULATE zone")):
        fig.add_annotation(x=x, y=y, text=t, showarrow=False, xanchor="left", font=dict(size=10, color=MUTED))
    d = peers.dropna(subset=["Integrity", "Stretch"])
    for _, r in d.iterrows():
        sel = r["Key"] == selected
        fig.add_trace(go.Scatter(
            x=[r["Integrity"]], y=[r["Stretch"]], mode="markers+text", text=[r["Short"]], textposition=LABEL_POS.get(r["Key"], "top center"),
            marker=dict(size=19 if sel else 11, color=E.VERDICTS[r["VerdictKey"]][2], line=dict(color=INK if sel else "#fff", width=2.5 if sel else 1)),
            hovertemplate=f"<b>{esc(r['Company'])}</b><br>Integrity {r['Integrity']:.0f}<br>Valuation stretch {r['Stretch']:.0f}<extra></extra>",
            showlegend=False, textfont=dict(size=11, color=INK, family="IBM Plex Sans")))
    fig.update_xaxes(title="Integrity score (higher = safer earnings)", range=[0, 100])
    fig.update_yaxes(title="Valuation stretch (higher = pricier)", range=[0, 100])
    return fig_style(fig, h)


def bar_h(labels, values, colors, h=230, rng=(0, 100)):
    fig = go.Figure(go.Bar(x=values, y=labels, orientation="h", marker_color=colors,
                           text=[("n/a" if v is None else f"{v:.0f}") for v in values], textposition="outside"))
    fig.update_xaxes(range=list(rng), showgrid=False, visible=False)
    fig.update_yaxes(autorange="reversed")
    return fig_style(fig, h)


def gap_color(v):
    """Green (low gap) to red (high gap) cell shading without matplotlib."""
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return ""
    t = max(0.0, min(1.0, (float(v) + 50) / 100))
    g, y, r = (191, 229, 223), (246, 240, 200), (240, 180, 172)
    a, b, u = (g, y, t * 2) if t < 0.5 else (y, r, (t - 0.5) * 2)
    c = tuple(int(a[i] + (b[i] - a[i]) * u) for i in range(3))
    return f"background-color: rgb({c[0]},{c[1]},{c[2]}); color: {INK}"


def score_color(v):
    return GREY if v is None else TEAL if v >= 70 else AMBER if v >= 50 else RED


# --------------------------------------------------------------------------------------------- peer table
def build_peers(cos: dict) -> pd.DataFrame:
    rows = []
    for k, cd in cos.items():
        r = E.analyze(cd)
        if not r.get("ok"):
            continue
        I = r["indicators"]
        rows.append(dict(Key=k, Company=cd["name"].title().replace(" Ltd", ""), Short=SHORT.get(k, k.split("_")[0][:12]),
                         VerdictKey=r["verdict"], Verdict=E.VERDICTS[r["verdict"]][0], Integrity=r["integrity"],
                         Stretch=r["stretch"], Gap=r["gap"], Confidence=r["confidence"],
                         **{x: I[x]["value"] for x in E.ALL_KEYS if x in I}))
    return pd.DataFrame(rows)


IND_LABELS = {"sloan": "Sloan accrual ratio", "bsacc": "Balance-sheet accrual ratio", "beneish": "Beneish M-Score",
              "montier": "Montier C-Score", "oidep": "Other-income dependence", "piotroski": "Piotroski F-Score",
              "cce": "Cash conversion efficiency", "altman": "Altman Z''", "icr": "Interest coverage",
              "pe": "P/E", "peg": "PEG", "pocf": "P/OCF"}


# --------------------------------------------------------------------------------------------- main
universe = load_universe()
if not universe:
    st.error("No company files found. Upload the ten Screener .xlsx exports to the repository (root or data/raw).")
    st.stop()

with st.sidebar:
    st.markdown("### Earnings Trap Detector")
    st.caption("Decision support for an equity research analyst: buy, hold, avoid or investigate.")
    sel_box = st.container()          # the company dropdown is drawn here, after any upload has been processed
    use_live = st.toggle("Live prices (Yahoo Finance)", value=True, help="Re-prices market cap, P/E, P/OCF, PEG and Altman X4. Fundamentals come from the Screener files.")
    if st.button("Refresh prices now"):
        live_quotes.clear()
    st.markdown("**Add another company**")
    up = st.file_uploader("Screener Excel export (.xlsx)", type=["xlsx"], help="Use 'Export to Excel' on the company's Screener page. Meant for non-financial companies; not for banks or NBFCs.")
    tk_in = st.text_input("Yahoo Finance ticker for that company (for the live price)", placeholder="e.g. LTIM.NS", help="Optional. Without it the price saved in the file is used.")
    uploaded_key = None
    if up is not None:
        try:
            d = load_screener(up)
            a, log = to_canonical(d["annual"])
            cd_new = E.make_company(d["name"], d["meta"], a, d["quarterly"])
            tk = tk_in.strip().upper().replace(" ", "")
            if tk and "." not in tk:
                tk += ".NS"
            cd_new["ticker"] = tk or yahoo_for(d["name"])
            cd_new["nil_blanks"] = len(log)
            uploaded_key = "uploaded_" + d["name"][:14].strip()
            universe = {**universe, uploaded_key: cd_new}
            st.success(f"Added {d['name'].title()}. It is selected above and included in the peer comparison for this session.")
        except Exception as e:
            st.error(f"Could not read that file: {e}")
    with sel_box:
        keys = list(universe)
        sel = st.selectbox("Company", keys, index=keys.index(uploaded_key) if uploaded_key in keys else 0,
                           format_func=lambda k: universe[k]["name"].title().replace(" Ltd", ""))
    st.divider()
    api_key = ""
    try:
        api_key = st.secrets.get("ANTHROPIC_API_KEY", "")
    except Exception:
        pass
    api_key = api_key or st.text_input("Anthropic API key (optional, for the AI brief)", type="password")
    st.caption("Screening signals are not proof of fraud. Models support, not replace, professional judgement.")

cos, quotes = priced(universe, use_live)
if sel not in cos:
    sel = list(cos)[0]
cd = cos[sel]
res = E.analyze(cd)
_h = E.history(cd)
if len(_h) >= 3 and _h["Integrity"].notna().iloc[-3:].all():
    _d = float(_h["Integrity"].iloc[-1] - _h["Integrity"].iloc[-3])
    _ev = f"Integrity moved from {_h['Integrity'].iloc[-3]:.0f} ({_h['FY'].iloc[-3]}) to {_h['Integrity'].iloc[-1]:.0f} ({_h['FY'].iloc[-1]})."
    if _d <= -8:
        res["alerts"].append(dict(severity="amber", title="Earnings quality is deteriorating", evidence=_ev, check=E.CHECKS["accruals"]))
    elif _d >= 8:
        res["alerts"].append(dict(severity="green", title="Earnings quality is improving", evidence=_ev, check=E.CHECKS["clean"]))
    res["alerts"].sort(key=lambda a: {"red": 0, "amber": 1, "green": 2}[a["severity"]])
peers = build_peers(cos)
vk = res["verdict"]
vlabel, vwhy, vcol = E.VERDICTS[vk]
live_ok = bool(cd.get("live"))
asof = quotes.get("_asof") if quotes else None

# header ------------------------------------------------------------------------------------------
price = cd.get("price")
chg = None
if live_ok and cd.get("prev"):
    chg = price / cd["prev"] - 1
price_src = (f"Live Yahoo Finance, {asof}" if live_ok else "Screener file snapshot (live quote unavailable)")
st.markdown(
    f"""<div class="card hdr">
      <div><div class="name">{esc(cd['name'].title())}</div>
      <div class="sub">{esc(cd.get('ticker') or 'no ticker')} &nbsp;|&nbsp; IT services / software &nbsp;|&nbsp; Fundamentals: {esc(res['fy_label'])} + trailing 12 months</div></div>
      <div class="kv"><div class="k">Price</div><div class="v">Rs {price:,.2f}
        {'<span style="font-size:.85rem;color:' + (TEAL if (chg or 0) >= 0 else RED) + '"> ' + f'{chg*100:+.2f}%' + '</span>' if chg is not None else ''}</div></div>
      <div class="kv"><div class="k">Market cap</div><div class="v">{esc(fmt_cr(cd.get('market_cap')))}</div></div>
      <div class="kv"><div class="k">Price source</div><div class="v" style="font-size:.85rem;font-weight:500">{esc(price_src)}</div></div>
      <div class="kv"><div class="k">Data coverage</div><div class="v">{res['coverage'][0]}/{res['coverage'][1]} indicators</div></div>
      <div class="kv"><div class="k">Confidence</div><div class="v">{esc(res['confidence'])}</div></div>
    </div>""", unsafe_allow_html=True)
if use_live and not live_ok:
    st.warning("Live price could not be fetched, so valuation uses the price saved in the Screener file. Press 'Refresh prices now' to retry.")
st.write("")

# verdict + scores + map -----------------------------------------------------------------------------
left, right = st.columns([1.15, 1])
with left:
    st.markdown(f'<div class="verdict" style="background:{vcol}"><div class="lab">Recommended stance</div>'
                f'<div class="big">{esc(vlabel)}</div><div class="why">{esc(vwhy)}</div></div>', unsafe_allow_html=True)
    st.write("")
    c1, c2, c3 = st.columns(3)
    ig, st_, gp = res["integrity"], res["stretch"], res["gap"]
    c1.markdown(f'<div class="score"><div class="k">Integrity score</div><div class="v" style="color:{score_color(ig)}">{"n/a" if ig is None else f"{ig:.0f}"}</div><div class="d">earnings quality, cash, solvency</div></div>', unsafe_allow_html=True)
    c2.markdown(f'<div class="score"><div class="k">Valuation stretch</div><div class="v" style="color:{score_color(None if st_ is None else 100-st_)}">{"n/a" if st_ is None else f"{st_:.0f}"}</div><div class="d">P/E, PEG, P/OCF at live price</div></div>', unsafe_allow_html=True)
    c3.markdown(f'<div class="score"><div class="k">Price-vs-Integrity gap</div><div class="v" style="color:{score_color(None if gp is None else 50-gp)}">{"n/a" if gp is None else f"{gp:+.0f}"}</div><div class="d">positive = price ahead of quality</div></div>', unsafe_allow_html=True)
    st.write("")
    p = res["perf"]
    reds = [a for a in res["alerts"] if a["severity"] == "red"]
    ambers = [a for a in res["alerts"] if a["severity"] == "amber"]
    risks = [a["title"] for a in (reds + ambers)[:3]] or ["No red or amber signal on the available indicators"]
    checks = AI.investigation_list(res)
    q1, q2 = st.columns(2)
    q1.markdown(f'<div class="q5"><div class="k">1 - What am I looking at</div><div class="v">{esc(cd["name"].title())}: integrity vs price check on {esc(res["fy_label"])} statements and a trailing-12-month P/E.</div></div>', unsafe_allow_html=True)
    q2.markdown(f'<div class="q5"><div class="k">2 - How is it performing</div><div class="v">Sales {esc(fmt_pct(p["sales_growth"]))} YoY, EBITDA margin {esc(fmt_pct(p["ebitda_margin"]))}, ROE {esc(fmt_pct(p["roe"]))}, ROCE {esc(fmt_pct(p["roce"]))}.</div></div>', unsafe_allow_html=True)
    st.write("")
    q3, q4 = st.columns(2)
    q3.markdown(f'<div class="q5"><div class="k">3 - Risks and opportunities</div><div class="v">{"<br>".join("&bull; " + esc(r) for r in risks)}</div></div>', unsafe_allow_html=True)
    q4.markdown(f'<div class="q5"><div class="k">4 - What deserves investigation</div><div class="v">{"<br>".join("&bull; " + esc(c.split(":")[0]) for c in checks[:3])}</div></div>', unsafe_allow_html=True)
    st.write("")
    st.markdown(f'<div class="q5"><div class="k">5 - Decision to consider</div><div class="v"><b>{esc(vlabel)}.</b> {esc(vwhy)}</div></div>', unsafe_allow_html=True)
with right:
    st.plotly_chart(quadrant(peers, sel), width="stretch", config={"displayModeBar": False})
    st.caption("Each dot is a company in the peer set. The larger ring is the selected company. Lines: integrity 60 and valuation stretch 50.")

st.write("")
tabs = st.tabs(["Scorecard & alerts", "Performance", "Forensic detail", "Valuation & simulator", "Peers & anomalies", "AI analyst brief", "Data & method"])

# ----- tab 1 scorecard
with tabs[0]:
    a, b = st.columns([1.35, 1])
    with a:
        st.subheader("Indicator scorecard")
        rows = []
        for k in E.ALL_KEYS + ["ccc"]:
            pass
        for k in E.ALL_KEYS:
            i = res["indicators"].get(k)
            if i:
                rows.append({"Indicator": i["label"], "Pillar": i["pillar"], "Value": i["display"],
                             "Signal": {"good": "Healthy", "watch": "Watch", "bad": "Flag", "na": "n/a", "info": "-"}[i["zone"]],
                             "Basis": "Exact" if i["basis"] == "exact" else "Adapted", "Reading": i["note"]})
        df = pd.DataFrame(rows)
        sty = df.style.map(lambda v: f"background-color:{ZONE_COL['good']}22;color:{ZONE_COL['good']};font-weight:600" if v == "Healthy"
                           else f"background-color:{AMBER}22;color:{AMBER};font-weight:600" if v == "Watch"
                           else f"background-color:{RED}22;color:{RED};font-weight:600" if v == "Flag" else "", subset=["Signal"])
        st.dataframe(sty, hide_index=True, width="stretch", height=470)
        st.caption("Exact = computed as defined in class. Adapted = the class formula needs a line the Screener export does not report (current assets, current liabilities, gross profit, payables); the nearest reported line is used and named in the Reading column.")
    with b:
        st.subheader("Pillars")
        pl = list(E.PILLARS)
        vals = [res["pillars"][x] for x in pl]
        st.plotly_chart(bar_h(pl, vals, [score_color(v) for v in vals]), width="stretch", config={"displayModeBar": False})
        st.subheader("Alerts from signal fusion")
        if not res["alerts"]:
            st.info("No alert triggered.")
        for al in res["alerts"]:
            c = SEV_COL[al["severity"]]
            st.markdown(f'<div class="alert" style="border-left-color:{c}"><div class="t">{esc(al["title"])}</div>'
                        f'<div class="e">{esc(al["evidence"])}</div><div class="c">Check: {esc(al["check"])}</div></div>', unsafe_allow_html=True)

# ----- tab 2 performance
with tabs[1]:
    rt = E.ratio_table(cd)
    st.subheader("Is the business growing profitably?")
    c1, c2 = st.columns(2)
    f1 = go.Figure()
    f1.add_bar(x=rt.index, y=rt["Sales (Rs cr)"], name="Sales", marker_color="#B8C4E8")
    f1.add_bar(x=rt.index, y=rt["Net profit (Rs cr)"], name="Net profit", marker_color=BLUE)
    c1.plotly_chart(fig_style(f1, 320, "Sales and net profit (Rs cr)"), width="stretch", config={"displayModeBar": False})
    f2 = go.Figure()
    for col, colr in (("EBITDA margin", TEAL), ("Net margin (NPM)", BLUE), ("ROCE", AMBER), ("ROE = NPM x ATO x EM", RED)):
        f2.add_scatter(x=rt.index, y=rt[col] * 100, name=col.split(" =")[0], mode="lines+markers", line=dict(color=colr))
    c2.plotly_chart(fig_style(f2, 320, "Margins and returns (%)"), width="stretch", config={"displayModeBar": False})
    q = cd["quarterly"].copy()
    c3, c4 = st.columns(2)
    f3 = go.Figure()
    f3.add_bar(x=[d.strftime("%b-%y") for d in q.index], y=q["sales"], name="Sales", marker_color="#B8C4E8")
    f3.add_scatter(x=[d.strftime("%b-%y") for d in q.index], y=q["operating_profit"] / q["sales"] * 100, name="Operating margin %", yaxis="y2", line=dict(color=TEAL))
    f3.update_layout(yaxis2=dict(overlaying="y", side="right", showgrid=False, title="%"))
    c3.plotly_chart(fig_style(f3, 320, "Quarterly momentum (last 10 quarters)"), width="stretch", config={"displayModeBar": False})
    f4 = go.Figure()
    a_ = cd["fy"].sort_index()
    f4.add_bar(x=a_["fy"], y=a_["cfo"], name="Cash from operations", marker_color=TEAL)
    f4.add_bar(x=a_["fy"], y=a_["cfi"], name="Investing", marker_color=AMBER)
    f4.add_bar(x=a_["fy"], y=a_["cff"], name="Financing", marker_color=GREY)
    c4.plotly_chart(fig_style(f4, 320, "Cash-flow pattern (Rs cr)"), width="stretch", config={"displayModeBar": False})
    st.subheader("DuPont, growth sustainability and cash-flow stage")
    PCT = ("growth", "margin", "ROE", "ROA", "ROCE", "payout", "IGR", "SGR", "burden", "CFO / EBITDA")

    def cell(label, v):
        if isinstance(v, str):
            return v
        if v is None or (isinstance(v, float) and np.isnan(v)):
            return "-"
        if "Rs cr" in label or label == "Debtor days":
            return f"{v:,.0f}"
        if any(w in label for w in PCT):
            return f"{v*100:.1f}%"
        return f"{v:,.2f}"

    disp = pd.DataFrame({fy_: [cell(lbl, rt.loc[fy_, lbl]) for lbl in rt.columns] for fy_ in rt.index[::-1]}, index=rt.columns)
    st.dataframe(disp, width="stretch", height=560)
    st.caption("ROE = net margin x asset turnover x equity multiplier (DuPont). IGR = ROA x (1 - payout). SGR = ROE x retention. Cash-flow pattern signs are CFO, CFI, CFF (indicative life-cycle label).")

# ----- tab 3 forensic
with tabs[2]:
    st.subheader("Is profit backed by cash and by honest accounting?")
    fy_asc = cd["fy"].sort_index()
    c1, c2 = st.columns(2)
    f = go.Figure()
    f.add_bar(x=fy_asc["fy"], y=fy_asc["net_profit"], name="Net profit", marker_color=BLUE)
    f.add_bar(x=fy_asc["fy"], y=fy_asc["cfo"], name="Cash from operations", marker_color=TEAL)
    c1.plotly_chart(fig_style(f, 320, "Profit vs cash (Rs cr)"), width="stretch", config={"displayModeBar": False})
    sl = ((fy_asc["net_profit"] - fy_asc["cfo"]) / fy_asc["total_assets"]) * 100
    f = go.Figure(go.Bar(x=fy_asc["fy"], y=sl, marker_color=[RED if v > 10 else AMBER if v > 5 else TEAL for v in sl]))
    f.add_hline(y=5, line_dash="dot", line_color=AMBER)
    f.add_hline(y=10, line_dash="dot", line_color=RED)
    c2.plotly_chart(fig_style(f, 320, "Accrual ratio (profit - CFO) / total assets, %"), width="stretch", config={"displayModeBar": False})
    st.markdown("**Beneish M-Score components**")
    d = res["indicators"]["beneish"]["detail"]
    if d:
        dd = pd.DataFrame({"Index": list(d), "Value": [f"{x:.3f}" for x in d.values()]})
        st.dataframe(dd, hide_index=True, width="stretch")
        st.caption(res["indicators"]["beneish"]["formula"])
    mt = res["indicators"]["montier"]["detail"]
    pf = res["indicators"]["piotroski"]["detail"]
    c3, c4 = st.columns(2)
    with c3:
        st.markdown("**Montier C-Score tests (yes = warning sign)**")
        st.dataframe(pd.DataFrame({"Test": list(mt), "Triggered": list(mt.values())}), hide_index=True, width="stretch")
    with c4:
        st.markdown("**Piotroski F-Score tests**")
        st.dataframe(pd.DataFrame({"Test": list(pf), "Result": list(pf.values())}), hide_index=True, width="stretch")
    hist = E.history(cd)
    f = go.Figure()
    for col, colr in (("Earnings quality", BLUE), ("Cash & operating quality", TEAL), ("Distress & solvency", AMBER), ("Integrity", INK)):
        if col in hist:
            f.add_scatter(x=hist["FY"], y=hist[col], name=col, mode="lines+markers", line=dict(color=colr, width=3 if col == "Integrity" else 1.6))
    st.plotly_chart(fig_style(f, 330, "Integrity score through time (each year scored on its own statements)"), width="stretch", config={"displayModeBar": False})

# ----- tab 4 valuation
with tabs[3]:
    st.subheader("What is the market paying for these earnings?")
    I = res["indicators"]
    cols = st.columns(5)
    pegd = I["peg"].get("detail", {})
    for col, (lab, val, sub) in zip(cols, [
            ("P/E (trailing 12m)", I["pe"]["display"], f"peer median {peers['pe'].median():.1f}x"),
            ("PEG", I["peg"]["display"], f"peer median {peers['peg'].median():.2f}"),
            ("PEGY", f"{pegd['pegy']:.2f}" if pegd.get("pegy") else "n/a", "PEG adjusted for dividend yield"),
            ("P/OCF", I["pocf"]["display"], f"peer median {peers['pocf'].median():.1f}x"),
            ("Dividend yield", fmt_pct(pegd.get("dividend_yield")) if pegd else "n/a", "last FY dividend / market cap")]):
        col.markdown(f'<div class="score"><div class="k">{lab}</div><div class="v">{val}</div><div class="d">{sub}</div></div>', unsafe_allow_html=True)
    if cd.get("ttm"):
        st.caption(f"Trailing 12 months = {cd['ttm']['period']}, net profit Rs {cd['ttm']['net_profit']:,.0f} cr. P/OCF uses the last financial year's cash flow.")
    st.markdown("**Price-shock simulator** - how would the verdict change if the share price moved?")
    shock = st.slider("Change in share price", -50, 50, 0, 5, format="%d%%")
    r2 = E.analyze(cd, 0, price_factor=1 + shock / 100)
    s1, s2, s3, s4 = st.columns(4)
    s1.markdown(f'<div class="score"><div class="k">New P/E</div><div class="v">{r2["indicators"]["pe"]["display"]}</div></div>', unsafe_allow_html=True)
    s2.markdown(f'<div class="score"><div class="k">Valuation stretch</div><div class="v">{r2["stretch"]:.0f}</div><div class="d">from {res["stretch"]:.0f}</div></div>', unsafe_allow_html=True)
    s3.markdown(f'<div class="score"><div class="k">Altman Z\'\'</div><div class="v">{r2["indicators"]["altman"]["display"]}</div></div>', unsafe_allow_html=True)
    s4.markdown(f'<div class="score"><div class="k">Stance</div><div class="v" style="font-size:1.05rem;color:{E.VERDICTS[r2["verdict"]][2]}">{esc(E.VERDICTS[r2["verdict"]][0])}</div></div>', unsafe_allow_html=True)
    hist = E.history(cd)
    f = go.Figure()
    f.add_scatter(x=hist["FY"], y=hist["Integrity"], name="Integrity", line=dict(color=TEAL, width=3))
    f.add_scatter(x=hist["FY"], y=hist["Valuation stretch"], name="Valuation stretch (year-end price)", line=dict(color=RED, width=3))
    st.plotly_chart(fig_style(f, 320, "Did the price run ahead of quality? Integrity vs valuation stretch by year"), width="stretch", config={"displayModeBar": False})
    st.caption("Past years use the financial-year-end share price from the Screener file multiplied by split-adjusted shares; the latest point uses the live price and trailing earnings.")

# ----- tab 5 peers
with tabs[4]:
    st.subheader("How does it compare with the other nine?")
    show = peers[["Company", "Verdict", "Integrity", "Stretch", "Gap", "pe", "peg", "pocf", "beneish", "piotroski", "cce"]].copy()
    show.columns = ["Company", "Stance", "Integrity", "Valuation stretch", "Gap", "P/E", "PEG", "P/OCF", "Beneish M", "F-Score", "CFO/EBITDA"]
    show = show.sort_values("Gap")
    st.dataframe(show.style.format({"Integrity": "{:.0f}", "Valuation stretch": "{:.0f}", "Gap": "{:+.0f}", "P/E": "{:.1f}", "PEG": "{:.2f}", "P/OCF": "{:.1f}",
                                    "Beneish M": "{:.2f}", "F-Score": "{:.1f}", "CFO/EBITDA": "{:.0%}"}, na_rep="n/a")
                 .map(gap_color, subset=["Gap"]), hide_index=True, width="stretch")
    st.caption("Sorted by price-vs-integrity gap: the most attractive (price well below quality) at the top, the most stretched at the bottom.")
    an = AI.anomalies_for(sel, peers, {k: v for k, v in IND_LABELS.items()})
    st.markdown("**Peer anomaly detection** (robust z-score against the peer median; |z| >= 2 flagged)")
    if an:
        for x in an:
            st.markdown(f"- {x['text']}")
    else:
        st.write("No indicator is more than two robust standard deviations from the peer median.")

# ----- tab 6 AI brief
with tabs[5]:
    st.subheader("AI analyst brief")
    facts = AI.build_facts(cd, res)
    st.caption("The brief is written only from the computed numbers below. Every number in an AI-written brief is checked against them.")
    c1, c2 = st.columns([1, 1])
    with c1:
        if st.button("Generate brief", type="primary"):
            if api_key:
                try:
                    with st.spinner("Claude is drafting the brief..."):
                        txt = AI.claude_brief(facts, api_key, os.environ.get("CLAUDE_MODEL", "claude-sonnet-5-5"))
                    st.session_state["brief"] = (sel, txt, "claude")
                except Exception as e:
                    st.error(f"The AI call failed ({type(e).__name__}). Showing the rule-based brief instead.")
                    st.session_state["brief"] = (sel, AI.template_brief(cd, res), "template")
            else:
                st.session_state["brief"] = (sel, AI.template_brief(cd, res), "template")
    b = st.session_state.get("brief")
    if b and b[0] == sel:
        src = "Written by Claude from the computed facts" if b[2] == "claude" else "Rule-based brief (add an Anthropic API key in the sidebar for an AI-written one)"
        st.markdown(f'<div class="card">{src}<hr style="border:none;border-top:1px solid {LINE}">', unsafe_allow_html=True)
        st.markdown(b[1])
        st.markdown("</div>", unsafe_allow_html=True)
        v = AI.verify_numbers(b[1], facts)
        if v["passed"]:
            st.success(f"Reliability check passed: all {v['checked']} numbers in the brief trace back to the calculation table.")
        else:
            st.error(f"Reliability check FAILED: these numbers are not in the calculation table: {', '.join(v['unsupported'])}. Do not use this brief without correcting them.")
    with c2:
        st.markdown("**What to investigate next**")
        for c in AI.investigation_list(res):
            st.markdown(f"- {c}")
    with st.expander("Facts handed to the AI (JSON)"):
        st.json(facts)
    with st.expander("System prompt used for the AI brief"):
        st.code(AI.SYSTEM_PROMPT)

# ----- tab 7 data & method
with tabs[6]:
    st.subheader("Data audit")
    aud = []
    for k, c in cos.items():
        a = c["fy"]
        bs = ((a["equity_capital"] + a["reserves"] + a["borrowings"] + a["other_liabilities"]) - a["total_assets"]).abs().max()
        pb = (a["operating_profit"] + a["other_income"] - a["depreciation"] - a["interest"] - a["pbt"]).abs().max()
        cfx = (a["cfo"] + a["cfi"] + a["cff"] - a["net_cash_flow"]).abs().max()
        aud.append({"Company": c["name"].title(), "Years": len(a), "Quarters": len(c["quarterly"]),
                    "Balance sheet gap (Rs cr)": round(bs, 2), "PBT reconciliation gap": round(pb, 2), "Cash-flow gap": round(cfx, 2),
                    "Blanks read as nil": c.get("nil_blanks", 0)})
    st.dataframe(pd.DataFrame(aud), hide_index=True, width="stretch")
    st.caption("Gaps are the largest absolute difference across all years. Every file balances and reconciles to within rounding. A blank in a Screener export means nil (e.g. no borrowings, no inventory) and is read as zero; the count is shown.")
    st.subheader("Does the price-vs-integrity gap help? Exploratory back-test")
    bt = E.backtest({k: c for k, c in universe.items() if not k.startswith("uploaded_")})
    if len(bt) >= 20:
        rho = bt[["Gap", "NextYearReturn"]].rank().corr().iloc[0, 1]
        lo = bt[bt["GapRankInYear"] <= 1 / 3]["NextYearReturn"].mean()
        mid = bt[(bt["GapRankInYear"] > 1 / 3) & (bt["GapRankInYear"] < 2 / 3)]["NextYearReturn"].mean()
        hi = bt[bt["GapRankInYear"] >= 2 / 3]["NextYearReturn"].mean()
        b1, b2 = st.columns([1, 1.4])
        b1.markdown(f'<div class="score"><div class="k">Rank correlation, gap vs next-year price return</div><div class="v">{rho:+.2f}</div><div class="d">{len(bt)} company-years, {bt["FY"].nunique()} year-ends; negative = a high gap preceded weaker returns</div></div>', unsafe_allow_html=True)
        f = go.Figure(go.Bar(x=["Lowest gap third", "Middle third", "Highest gap third"], y=[lo * 100, mid * 100, hi * 100], marker_color=[TEAL, GREY, RED],
                             text=[f"{v*100:.0f}%" for v in (lo, mid, hi)], textposition="outside"))
        b2.plotly_chart(fig_style(f, 260, "Average next-year share-price return (%)"), width="stretch", config={"displayModeBar": False})
        st.caption("Exploratory only: ten large IT companies, year-end prices without dividends, survivorship bias, observations within a year are not independent. Thresholds were fixed before this test and were not tuned to it. It supports using the gap as a screening aid, not as a forecast.")
    st.subheader("Method in brief")
    st.markdown("""
**Stakeholder.** An equity research analyst or portfolio manager deciding whether to buy, hold, avoid or investigate an IT-services stock.

**Integrity score (0-100)** averages three pillars: Earnings quality 40% (Sloan, balance-sheet accruals, Beneish M, Montier C, other-income dependence), Cash and operating quality 30% (Piotroski F, CFO/EBITDA) and Distress and solvency 30% (Altman Z'', interest coverage). Each indicator is mapped to 0-100 with the cut-offs taught in class.

**Valuation stretch (0-100)** averages P/E, PEG and P/OCF at the live price.

**Price-vs-Integrity gap = stretch - integrity.** Integrity >= 60 and stretch <= 50 is *Accumulate*; integrity >= 60 and stretch > 50 is *Hold*; integrity < 60 and stretch <= 50 is *Investigate* (possible value trap); both weak is *Avoid* (earnings trap).

**Adaptations.** The Screener export has no current assets, current liabilities, gross profit, gross block or payables. Where a class formula needs them the nearest reported line is used and flagged *Adapted* (details on the scorecard). Nothing is estimated.

**Limitations.** Screening signals are not proof of manipulation. The thresholds for the 0-100 mapping and the verdict cut-offs are analyst-set. Fundamentals refresh when a new Screener export is added; only prices are live. All peers are IT services and software, so results are relative to that sector.
""")
    wb_path = os.path.join(BASE, "FSAFA_Equity_Research_Workbook.xlsx")
    if os.path.exists(wb_path):
        with open(wb_path, "rb") as fh:
            st.download_button("Download the calculation workbook (Excel)", fh.read(), file_name="FSAFA_Equity_Research_Workbook.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
