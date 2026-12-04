# Earnings Trap Detector

AI-assisted decision-support dashboard for an **equity research analyst** (buy / hold / avoid / investigate),
built for *Financial Statement Analysis & Forensic Auditing* (Term V MBA).

* Fundamentals: ten Screener.in exports in `data/raw/` (10 years annual + 10 quarters each).
* Live: share price from Yahoo Finance re-prices market cap, P/E, P/OCF, PEG and Altman X4.
* `engine.py` course indicators and scores | `ai_layer.py` anomaly detection, AI brief and number verification |
  `screener_loader.py` file parser | `app.py` dashboard | `FSAFA_Equity_Research_Workbook.xlsx` formula-driven calculation file.
* Optional: add `ANTHROPIC_API_KEY` in Streamlit *Settings > Secrets* for the AI-written brief.

Run locally: `pip install -r requirements.txt && streamlit run app.py`
