"""
ai_layer.py - the AI components of the Earnings Trap Detector.

1. Peer anomaly detection  - robust z-scores (median / MAD) of every indicator against the peer set.
2. Signal fusion           - rules in engine.make_alerts connect several indicators into one alert.
3. Analyst brief           - written by Claude (optional API key) from computed numbers ONLY.
4. Reliability check       - every number in the AI text is matched back to the calculation table;
                             unsupported numbers are listed so the analyst can reject the brief.
If no API key is configured, a deterministic template brief is produced instead (clearly labelled).
"""
from __future__ import annotations

import json
import re

import numpy as np
import pandas as pd

from engine import VERDICTS

IND_ORDER = ["sloan", "bsacc", "beneish", "montier", "piotroski", "cce", "altman", "icr", "pe", "peg", "pocf"]


# ---------------------------------------------------------------- peer anomaly detection
def robust_z(df: pd.DataFrame, cols: list[str]) -> pd.DataFrame:
    z = pd.DataFrame(index=df.index, columns=cols, dtype=float)
    for c in cols:
        s = pd.to_numeric(df[c], errors="coerce")
        med = s.median()
        mad = (s - med).abs().median() * 1.4826
        if s.notna().sum() >= 4 and mad and mad > 0:
            z[c] = (s - med) / mad
    return z


def anomalies_for(ticker: str, peers: pd.DataFrame, labels: dict[str, str], thr: float = 2.0) -> list[dict]:
    cols = [c for c in labels if c in peers.columns]
    z = robust_z(peers.set_index("Key"), cols)
    out = []
    if ticker not in z.index:
        return out
    for c in cols:
        v = z.loc[ticker, c]
        if pd.notna(v) and abs(v) >= thr:
            out.append(dict(indicator=labels[c], z=float(v),
                            text=f"{labels[c]} is {abs(v):.1f} robust standard deviations "
                                 f"{'above' if v > 0 else 'below'} the peer median."))
    return sorted(out, key=lambda a: -abs(a["z"]))


# ---------------------------------------------------------------- facts handed to the AI
def build_facts(cd: dict, res: dict) -> dict:
    inds = res["indicators"]
    f = dict(
        company=cd["name"], ticker=cd.get("ticker"), fiscal_year=res["fy_label"],
        sector=cd.get("sector") or "IT services / software",
        verdict=VERDICTS[res["verdict"]][0], confidence=res["confidence"],
        integrity_score=None if res["integrity"] is None else round(res["integrity"], 1),
        valuation_stretch=None if res["stretch"] is None else round(res["stretch"], 1),
        gap=None if res["gap"] is None else round(res["gap"], 1),
        indicators_available=res["coverage"][0], indicators_total=res["coverage"][1],
        pillars={k: (None if v is None else round(v, 1)) for k, v in res["pillars"].items()},
        indicators={k: dict(value=v["display"], zone=v["zone"], note=v["note"])
                    for k, v in inds.items() if v["zone"] != "na"},
        not_computed={k: v["missing"] for k, v in inds.items() if v["zone"] == "na"},
        alerts=[dict(severity=a["severity"], title=a["title"], evidence=a["evidence"]) for a in res["alerts"]],
        performance={k: (None if v is None else round(v, 4)) for k, v in res["perf"].items()},
    )
    return f


# ---------------------------------------------------------------- deterministic brief
def template_brief(cd: dict, res: dict) -> str:
    v = VERDICTS[res["verdict"]]
    inds = res["indicators"]
    p = res["perf"]
    lines = []
    ig = "n/a" if res["integrity"] is None else f"{res['integrity']:.0f}"
    st = "n/a" if res["stretch"] is None else f"{res['stretch']:.0f}"
    lines.append(f"**{cd['name']} ({res['fy_label']}): {v[0]}.** Integrity score {ig}/100, valuation stretch {st}/100, "
                 f"confidence {res['confidence']} ({res['coverage'][0]} of {res['coverage'][1]} indicators available).")
    if p.get("sales_growth") is not None and p.get("ebitda_margin") is not None:
        lines.append(f"Sales grew {p['sales_growth']*100:.1f}% with an EBITDA margin of {p['ebitda_margin']*100:.1f}%.")
    reds = [a for a in res["alerts"] if a["severity"] == "red"]
    ambers = [a for a in res["alerts"] if a["severity"] == "amber"]
    if reds:
        lines.append("Main concerns: " + "; ".join(f"{a['title'].lower()} ({a['evidence']})" for a in reds[:3]))
    elif ambers:
        lines.append("Points to watch: " + "; ".join(a["title"].lower() for a in ambers[:3]) + ".")
    else:
        lines.append("No red or amber signals were triggered by the available indicators.")
    good = [i["label"] for i in inds.values() if i["zone"] == "good"]
    if good:
        lines.append("Supportive signals: " + ", ".join(good[:4]) + ".")
    lines.append(v[1])
    if res["confidence"] == "Low":
        lines.append("Confidence is low because several indicators could not be computed from the statements available.")
    return "\n\n".join(lines)


# ---------------------------------------------------------------- Claude brief (optional)
SYSTEM_PROMPT = (
    "You are a senior equity research analyst writing a short, stakeholder-specific brief for a portfolio manager "
    "who must decide whether to buy, hold, avoid or investigate a stock. You are given a JSON of numbers that were "
    "computed by a deterministic calculation engine from the company's reported statements and a live price. "
    "Rules: (1) Use ONLY numbers present in the JSON; never introduce a figure, event, news item, or fact about the "
    "company that is not in the JSON. (2) If an indicator is listed in not_computed, say it could not be assessed - do not "
    "estimate it. (3) Explain how the signals combine (e.g. profit vs cash, receivables vs sales, price vs quality). "
    "(4) Mention that screening signals are not proof of fraud. (5) Structure: Verdict in one sentence; What the numbers say "
    "(3-4 sentences); Key risks (up to 3 bullets); What to investigate next (up to 3 bullets); Action for the portfolio "
    "manager (one sentence). Maximum 220 words."
)


def claude_brief(facts: dict, api_key: str, model: str = "claude-sonnet-5-5") -> str:
    import anthropic
    client = anthropic.Anthropic(api_key=api_key)
    msg = client.messages.create(
        model=model, max_tokens=700, system=SYSTEM_PROMPT,
        messages=[{"role": "user", "content": "Computed facts (JSON):\n" + json.dumps(facts, default=str)}],
    )
    return "".join(b.text for b in msg.content if getattr(b, "type", "") == "text")


# ---------------------------------------------------------------- reliability check
_NUM = re.compile(r"(?<![\w.])-?\d+(?:\.\d+)?")


def _collect_numbers(obj, out: set):
    if isinstance(obj, dict):
        for v in obj.values():
            _collect_numbers(v, out)
    elif isinstance(obj, (list, tuple)):
        for v in obj:
            _collect_numbers(v, out)
    elif isinstance(obj, (int, float)) and obj is not None:
        out.add(float(obj))
        out.add(float(obj) * 100)
    elif isinstance(obj, str):
        for m in _NUM.findall(obj):
            try:
                out.add(float(m))
            except ValueError:
                pass


def verify_numbers(text: str, facts: dict) -> dict:
    """Return numbers in `text` that cannot be traced to the calculation facts."""
    allowed: set[float] = set()
    _collect_numbers(facts, allowed)
    stripped = re.sub(r"FY\s?\d{4}|\b(19|20)\d{2}\b", " ", text)
    stripped = re.sub(r"/\s?\d+", " ", stripped)  # scale denominators such as 25/100 or 7/9
    unsupported, checked = [], 0
    for m in _NUM.findall(stripped):
        x = float(m)
        if abs(x) <= 3 and float(x).is_integer():  # small counts / list numbering
            continue
        checked += 1
        ok = any(abs(x - a) <= max(0.06, 0.012 * abs(a)) for a in allowed)
        if not ok:
            unsupported.append(m)
    return dict(checked=checked, unsupported=sorted(set(unsupported)), passed=len(unsupported) == 0)


def investigation_list(res: dict) -> list[str]:
    seen, out = set(), []
    for a in res["alerts"]:
        if a["severity"] in ("red", "amber") and a["check"] not in seen:
            seen.add(a["check"])
            out.append(f"{a['title']}: {a['check']}")
    if not out:
        out.append("No forensic trigger found. Validate growth durability and the sources of any one-time income.")
    out.append("Read the auditor's report and related-party notes in the latest annual report.")
    return out[:6]
