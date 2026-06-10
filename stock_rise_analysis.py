#!/usr/bin/env python3
"""
Stock Rise Analysis Tool
Fetches market data, uses Claude AI to explain WHY stocks are rising,
who is buying, key catalysts, and price targets (1-3M and 12M).
Output: Excel workbook with Summary + per-ticker sheets.

Usage:
  python stock_rise_analysis.py                  # uses SAMPLE_TICKERS
  python stock_rise_analysis.py tickers.xlsx     # loads tickers from column A
  python stock_rise_analysis.py AAPL TSLA NVDA   # pass tickers as CLI args

Requirements: pip install yfinance anthropic openpyxl pandas
Env var: ANTHROPIC_API_KEY
"""

import sys
import os
import json
import time
import warnings
from datetime import datetime

import pandas as pd
import yfinance as yf
import anthropic
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

warnings.filterwarnings("ignore")

# ─── Config ──────────────────────────────────────────────────
SAMPLE_TICKERS = ["SNDK", "CRS", "DOCN"]
OUTPUT_FILE = f"stock_analysis_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
CLAUDE_MODEL = "claude-opus-4-8"

# Excel palette
C_TITLE_BG   = "1F4E79"  # dark navy
C_HDR_BG     = "2E75B6"  # medium blue
C_SUBHDR_BG  = "4472C4"  # softer blue
C_LABEL_BG   = "D6E4F0"  # light blue
C_GREEN_BG   = "E2EFDA"  # light green
C_RED_BG     = "FCE4D6"  # light red
C_ALT_ROW    = "F2F7FB"  # very light blue
C_WHITE      = "FFFFFF"
C_BORDER     = "B8CCE4"


# ─── Data Fetching ────────────────────────────────────────────

def load_tickers_from_excel(path: str) -> list[str]:
    """Read tickers from first column of an Excel/CSV file."""
    df = pd.read_excel(path, header=None) if path.endswith((".xls", ".xlsx")) else pd.read_csv(path, header=None)
    tickers = df.iloc[:, 0].dropna().astype(str).str.strip().str.upper().tolist()
    return [t for t in tickers if t and not t.lower().startswith("tick")]


def resolve_tickers() -> list[str]:
    """Determine ticker list from CLI args, file, or sample."""
    args = sys.argv[1:]
    if not args:
        return SAMPLE_TICKERS
    if len(args) == 1 and os.path.isfile(args[0]):
        tickers = load_tickers_from_excel(args[0])
        print(f"Loaded {len(tickers)} tickers from {args[0]}")
        return tickers
    return [a.upper() for a in args]


def fetch_stock_data(ticker: str) -> dict:
    """Pull price history, fundamentals, news, and holders from yfinance."""
    stock = yf.Ticker(ticker)
    result = {"ticker": ticker}

    try:
        hist = stock.history(period="3mo")
        if hist.empty:
            return {**result, "error": "No price history returned (delisted or bad ticker?)"}

        result["hist"] = hist
        result["info"] = stock.info or {}
        result["news"] = (stock.news or [])[:8]

        try:
            result["institutional"] = stock.institutional_holders
        except Exception:
            result["institutional"] = pd.DataFrame()

        result["error"] = None
    except Exception as exc:
        result["error"] = str(exc)

    return result


def calc_returns(hist: pd.DataFrame) -> dict:
    """Return price-change metrics from a history DataFrame."""
    if hist is None or hist.empty:
        return {}

    close = hist["Close"].dropna()
    if close.empty:
        return {}

    cur = float(close.iloc[-1])
    out = {"current_price": cur}

    for label, days in [("5d", 5), ("10d", 10), ("1m", 21), ("3m", 63)]:
        idx = -min(days, len(close))
        out[f"return_{label}"] = (cur / float(close.iloc[idx]) - 1) * 100

    if "Volume" in hist.columns:
        vol = hist["Volume"].dropna()
        recent = float(vol.tail(10).mean())
        prior  = float(vol.iloc[:-10].mean()) if len(vol) > 20 else recent
        out["vol_ratio"] = recent / prior if prior > 0 else 1.0

    return out


# ─── Claude Analysis ──────────────────────────────────────────

def claude_only_prompt(ticker: str) -> str:
    """Prompt for environments where live market data is unavailable."""
    today = datetime.now().strftime("%B %d, %Y")
    return f"""You are a senior equity research analyst writing as of {today}.
The user cannot fetch live market data, so use your training knowledge to provide the best available information for {ticker}.

Provide a detailed analysis in the following JSON format.
Use realistic estimated figures where live data is unavailable, and note uncertainties where appropriate.

{{
  "company_name": "<full company name>",
  "sector": "<sector>",
  "industry": "<industry>",
  "estimated_current_price": <number>,
  "estimated_return_10d_pct": <number>,
  "estimated_return_1m_pct": <number>,
  "estimated_return_3m_pct": <number>,
  "estimated_market_cap": <number>,
  "fifty_two_week_low": <number>,
  "fifty_two_week_high": <number>,
  "one_line_thesis": "<single sentence core investment thesis>",
  "overall_conviction": "HIGH" | "MEDIUM" | "LOW",
  "fundamental_reasons": [
    "<specific reason 1>",
    "<specific reason 2>",
    "<specific reason 3>",
    "<specific reason 4>",
    "<specific reason 5>"
  ],
  "catalysts": [
    "<recent or upcoming catalyst 1>",
    "<catalyst 2>",
    "<catalyst 3>",
    "<catalyst 4>"
  ],
  "buyers": {{
    "summary": "<overall buyer profile>",
    "institutional": "<institutional buyer types and rationale>",
    "retail": "<retail sentiment and activity>",
    "smart_money": "<hedge fund / smart money angle>"
  }},
  "price_targets": {{
    "current": <estimated current price>,
    "target_1_3m": <number>,
    "upside_1_3m_pct": <number>,
    "basis_1_3m": "<reasoning>",
    "target_12m": <number>,
    "upside_12m_pct": <number>,
    "basis_12m": "<reasoning>",
    "bull_case_12m": <number>,
    "bear_case_12m": <number>
  }},
  "risks": [
    "<risk 1>",
    "<risk 2>",
    "<risk 3>"
  ],
  "data_note": "Analysis based on Claude training knowledge as of knowledge cutoff. Verify with live data."
}}

Return ONLY valid JSON, no other text."""


def build_prompt(ticker: str, data: dict, returns: dict) -> str:
    info = data.get("info", {})
    news = data.get("news", [])
    inst_df = data.get("institutional", pd.DataFrame())

    news_text = "\n".join(
        f"• {n.get('title','N/A')}  "
        f"({datetime.fromtimestamp(n['providerPublishTime']).strftime('%Y-%m-%d') if n.get('providerPublishTime') else 'N/A'})"
        for n in news
    ) or "No recent news available"

    inst_text = "Not available"
    if isinstance(inst_df, pd.DataFrame) and not inst_df.empty:
        cols = inst_df.columns.tolist()
        holder_col = next((c for c in cols if "holder" in c.lower()), cols[0] if cols else None)
        pct_col    = next((c for c in cols if "%" in c), None)
        lines = []
        for _, row in inst_df.head(6).iterrows():
            h = str(row[holder_col]) if holder_col else "?"
            p = f"{row[pct_col]}" if pct_col else ""
            lines.append(f"• {h}  {p}")
        inst_text = "\n".join(lines)

    cur = returns.get("current_price", 0)
    today = datetime.now().strftime("%B %d, %Y")

    return f"""You are a senior equity research analyst writing a research note as of {today}.
Analyze {ticker} using the data below and your knowledge of macro, sector, and company dynamics.
Be specific — avoid generic statements.

=== {ticker}: {info.get('longName', ticker)} ===
Sector: {info.get('sector','N/A')} | Industry: {info.get('industry','N/A')}
Current Price : ${cur:.2f}
Market Cap    : ${info.get('marketCap',0):,.0f}
52-Week Range : ${info.get('fiftyTwoWeekLow',0):.2f} – ${info.get('fiftyTwoWeekHigh',0):.2f}

--- PRICE PERFORMANCE ---
5-Day  : {returns.get('return_5d',0):.1f}%
10-Day : {returns.get('return_10d',0):.1f}%
1-Month: {returns.get('return_1m',0):.1f}%
3-Month: {returns.get('return_3m',0):.1f}%
Volume : {returns.get('vol_ratio',1):.1f}x recent vs prior average

--- FUNDAMENTALS ---
P/E TTM       : {info.get('trailingPE','N/A')}
P/E Forward   : {info.get('forwardPE','N/A')}
EV/EBITDA     : {info.get('enterpriseToEbitda','N/A')}
Rev Growth YoY: {info.get('revenueGrowth','N/A')}
EPS Growth    : {info.get('earningsGrowth','N/A')}
Gross Margin  : {info.get('grossMargins','N/A')}
Debt/Equity   : {info.get('debtToEquity','N/A')}
Free Cash Flow: ${info.get('freeCashflow',0):,.0f}
Analyst Target: ${info.get('targetMeanPrice','N/A')}
Analyst Rating: {str(info.get('recommendationKey','N/A')).upper()}  ({info.get('numberOfAnalystOpinions',0)} analysts)

--- RECENT NEWS / CATALYSTS ---
{news_text}

--- TOP INSTITUTIONAL HOLDERS ---
{inst_text}

--- BUSINESS SUMMARY ---
{str(info.get('longBusinessSummary','N/A'))[:700]}

---
Respond ONLY with valid JSON (no markdown, no commentary) matching this schema exactly:

{{
  "one_line_thesis": "<single sentence core investment thesis>",
  "overall_conviction": "HIGH" | "MEDIUM" | "LOW",
  "fundamental_reasons": [
    "<specific reason 1>",
    "<specific reason 2>",
    "<specific reason 3>",
    "<specific reason 4>",
    "<specific reason 5>"
  ],
  "catalysts": [
    "<recent or upcoming catalyst 1>",
    "<catalyst 2>",
    "<catalyst 3>",
    "<catalyst 4>"
  ],
  "buyers": {{
    "summary": "<overall buyer profile and conviction level>",
    "institutional": "<which institutional types are accumulating and why>",
    "retail": "<retail interest, momentum, sentiment>",
    "smart_money": "<hedge fund / smart money angle>"
  }},
  "price_targets": {{
    "current": {cur:.2f},
    "target_1_3m": <number>,
    "upside_1_3m_pct": <number>,
    "basis_1_3m": "<reasoning for short-term target>",
    "target_12m": <number>,
    "upside_12m_pct": <number>,
    "basis_12m": "<reasoning for 12-month target>",
    "bull_case_12m": <number>,
    "bear_case_12m": <number>
  }},
  "risks": [
    "<risk 1>",
    "<risk 2>",
    "<risk 3>"
  ]
}}"""


def _parse_claude_json(raw: str) -> dict:
    raw = raw.strip()
    if raw.startswith("```"):
        raw = raw.split("```")[1]
        if raw.startswith("json"):
            raw = raw[4:]
        raw = raw.rsplit("```", 1)[0]
    return json.loads(raw.strip())


def analyze(ticker: str, data: dict, returns: dict) -> dict | None:
    client = anthropic.Anthropic()
    prompt = build_prompt(ticker, data, returns)
    msg = client.messages.create(
        model=CLAUDE_MODEL,
        max_tokens=2048,
        messages=[{"role": "user", "content": prompt}],
    )
    return _parse_claude_json(msg.content[0].text)


def analyze_claude_only(ticker: str) -> tuple[dict, dict, dict]:
    """Fallback: use Claude knowledge alone. Returns (data_stub, returns_stub, analysis)."""
    client = anthropic.Anthropic()
    prompt = claude_only_prompt(ticker)
    msg = client.messages.create(
        model=CLAUDE_MODEL,
        max_tokens=2048,
        messages=[{"role": "user", "content": prompt}],
    )
    ana = _parse_claude_json(msg.content[0].text)

    cur = ana.get("estimated_current_price", 0)
    data_stub = {
        "ticker": ticker,
        "info": {
            "longName":               ana.get("company_name", ticker),
            "sector":                 ana.get("sector", "N/A"),
            "industry":               ana.get("industry", "N/A"),
            "marketCap":              ana.get("estimated_market_cap", 0),
            "fiftyTwoWeekLow":        ana.get("fifty_two_week_low", 0),
            "fiftyTwoWeekHigh":       ana.get("fifty_two_week_high", 0),
            "targetMeanPrice":        ana.get("price_targets", {}).get("target_12m"),
            "recommendationKey":      "n/a",
            "numberOfAnalystOpinions": 0,
            "longBusinessSummary":    ana.get("data_note", ""),
        },
        "news":          [],
        "institutional": pd.DataFrame(),
        "error":         None,
    }
    returns_stub = {
        "current_price":  cur,
        "return_5d":      ana.get("estimated_return_10d_pct", 0) * 0.5,
        "return_10d":     ana.get("estimated_return_10d_pct", 0),
        "return_1m":      ana.get("estimated_return_1m_pct", 0),
        "return_3m":      ana.get("estimated_return_3m_pct", 0),
        "vol_ratio":      1.0,
    }
    return data_stub, returns_stub, ana


# ─── Excel helpers ────────────────────────────────────────────

def _thin_border(color=C_BORDER):
    s = Side(style="thin", color=color)
    return Border(left=s, right=s, top=s, bottom=s)


def _hdr(cell, text, size=11, bg=C_HDR_BG, bold=True, align="center"):
    cell.value = text
    cell.font = Font(name="Calibri", bold=bold, size=size, color=C_WHITE)
    cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type="solid")
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    cell.border = _thin_border()


def _label(cell, text, bg=C_LABEL_BG):
    cell.value = text
    cell.font = Font(name="Calibri", bold=True, size=10)
    cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type="solid")
    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    cell.border = _thin_border()


def _val(cell, text, bg=C_WHITE, bold=False):
    cell.value = text
    cell.font = Font(name="Calibri", size=10, bold=bold)
    cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type="solid")
    cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    cell.border = _thin_border()


def _bullet_row(ws, row, text, cols="A:B", bg=C_WHITE):
    ws.merge_cells(f"A{row}:B{row}")
    cell = ws[f"A{row}"]
    cell.value = f"  • {text}"
    cell.font = Font(name="Calibri", size=10)
    cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type="solid")
    cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    cell.border = _thin_border()
    ws.row_dimensions[row].height = 42


# ─── Sheet builders ───────────────────────────────────────────

def build_summary_sheet(wb, results: list):
    ws = wb.create_sheet("📊 Summary", 0)
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A4"

    # Title row
    ws.merge_cells("A1:K1")
    _hdr(ws["A1"], f"STOCK RISE ANALYSIS — {datetime.now().strftime('%B %d, %Y')}",
         size=14, bg=C_TITLE_BG)
    ws.row_dimensions[1].height = 32

    # Spacer
    ws.row_dimensions[2].height = 6

    # Column headers
    headers = ["#", "Ticker", "Company", "Price", "10D %", "1M %", "3M %",
               "Conviction", "1–3M Target", "12M Target", "Core Thesis"]
    widths  = [4,    8,       26,         9,       8,      8,      8,
               11,           13,            13,          52]

    for col, (h, w) in enumerate(zip(headers, widths), 1):
        _hdr(ws.cell(row=3, column=col), h, size=10, bg=C_SUBHDR_BG)
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.row_dimensions[3].height = 24

    # Data rows
    for i, res in enumerate(results, 1):
        row = i + 3
        bg = C_ALT_ROW if i % 2 == 0 else C_WHITE

        ticker   = res["ticker"]
        data     = res.get("data") or {}
        rets     = res.get("returns") or {}
        ana      = res.get("analysis") or {}
        info     = data.get("info") or {}
        err      = res.get("error")

        pt = ana.get("price_targets") or {}
        cur = rets.get("current_price", 0)

        def pct(key):
            v = rets.get(key, 0)
            return f"{v:+.1f}%"

        def target_str(tgt_key, pct_key):
            t = pt.get(tgt_key, 0)
            p = pt.get(pct_key, 0)
            if t:
                return f"${t:.2f}  ({p:+.0f}%)"
            return "N/A"

        row_vals = [
            i,
            ticker,
            (info.get("longName") or ticker)[:28],
            f"${cur:.2f}" if cur else "N/A",
            pct("return_10d"),
            pct("return_1m"),
            pct("return_3m"),
            ana.get("overall_conviction") or ("Error" if err else "N/A"),
            target_str("target_1_3m", "upside_1_3m_pct"),
            target_str("target_12m",  "upside_12m_pct"),
            ana.get("one_line_thesis") or err or "N/A",
        ]

        for col, val in enumerate(row_vals, 1):
            cell = ws.cell(row=row, column=col, value=val)
            cell.font = Font(name="Calibri", size=10,
                             bold=(col in (1, 2, 8)))
            cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type="solid")
            cell.alignment = Alignment(horizontal="left" if col > 2 else "center",
                                       vertical="center", wrap_text=True)
            cell.border = _thin_border()

            # Color conviction
            if col == 8 and val:
                color = C_GREEN_BG if val == "HIGH" else (C_RED_BG if val == "LOW" else C_ALT_ROW)
                cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")

            # Color returns
            if col in (5, 6, 7) and val and val != "N/A":
                num = float(val.replace("%", "").replace("+", ""))
                color = C_GREEN_BG if num > 3 else (C_RED_BG if num < -3 else bg)
                cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")

        ws.row_dimensions[row].height = 40

    return ws


def build_ticker_sheet(wb, res: dict):
    ticker = res["ticker"]
    data   = res.get("data") or {}
    rets   = res.get("returns") or {}
    ana    = res.get("analysis") or {}
    info   = data.get("info") or {}
    err    = res.get("error")

    ws = wb.create_sheet(ticker)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 68

    row = [1]  # mutable for nested helper

    def next_row(height=None):
        r = row[0]
        if height:
            ws.row_dimensions[r].height = height
        row[0] += 1
        return r

    def section(title, bg=C_HDR_BG):
        r = next_row()
        ws.row_dimensions[r].height = 6  # spacer
        r = next_row(22)
        ws.merge_cells(f"A{r}:B{r}")
        _hdr(ws[f"A{r}"], title, size=10, bg=bg, align="left")

    def kv(label, value, bg_val=C_WHITE, bold_val=False):
        r = next_row(30)
        _label(ws[f"A{r}"], label)
        _val(ws[f"B{r}"], str(value) if value is not None else "N/A",
             bg=bg_val, bold=bold_val)

    def bullets(items, bg=C_WHITE):
        for item in items:
            r = next_row()
            _bullet_row(ws, r, item, bg=bg)

    claude_only = res.get("claude_only", False)

    # ── Header ──
    r = next_row(30)
    ws.merge_cells(f"A{r}:B{r}")
    name = info.get("longName") or ticker
    _hdr(ws[f"A{r}"], f"{ticker}  ·  {name}", size=13, bg=C_TITLE_BG, align="left")

    if claude_only:
        r = next_row(20)
        ws.merge_cells(f"A{r}:B{r}")
        cell = ws[f"A{r}"]
        cell.value = "⚠  Live market data unavailable — figures are Claude AI estimates. Verify before trading."
        cell.font = Font(name="Calibri", italic=True, bold=True, size=9, color="7B3F00")
        cell.fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
        cell.alignment = Alignment(horizontal="left", wrap_text=True)
        cell.border = _thin_border("E6A817")

    r = next_row(18)
    ws.merge_cells(f"A{r}:B{r}")
    cell = ws[f"A{r}"]
    cell.value = f"{info.get('sector','N/A')}  ·  {info.get('industry','N/A')}"
    cell.font = Font(name="Calibri", italic=True, size=10, color="555555")
    cell.alignment = Alignment(horizontal="left")

    if err:
        r = next_row(30)
        ws.merge_cells(f"A{r}:B{r}")
        _val(ws[f"A{r}"], f"⚠ Error fetching data: {err}", bg=C_RED_BG)
        return ws

    # ── Price Performance ──
    section("📈  PRICE PERFORMANCE")
    cur = rets.get("current_price", 0)
    kv("Current Price",  f"${cur:.2f}", bold_val=True)
    kv("5-Day Return",   f"{rets.get('return_5d', 0):+.1f}%")
    kv("10-Day Return",  f"{rets.get('return_10d', 0):+.1f}%")
    kv("1-Month Return", f"{rets.get('return_1m', 0):+.1f}%")
    kv("3-Month Return", f"{rets.get('return_3m', 0):+.1f}%")
    kv("Volume Trend",   f"{rets.get('vol_ratio', 1):.1f}x  (recent 10d avg vs prior)")
    kv("52-Week Range",  f"${info.get('fiftyTwoWeekLow',0):.2f}  –  ${info.get('fiftyTwoWeekHigh',0):.2f}")
    kv("Analyst Target", f"${info.get('targetMeanPrice','N/A')}  |  "
                         f"{str(info.get('recommendationKey','N/A')).upper()}  "
                         f"({info.get('numberOfAnalystOpinions',0)} analysts)")

    if not ana:
        r = next_row(30)
        ws.merge_cells(f"A{r}:B{r}")
        _val(ws[f"A{r}"], "⚠ Claude analysis unavailable", bg=C_RED_BG)
        return ws

    # ── Investment Thesis ──
    section("🎯  INVESTMENT THESIS")
    kv("Core Thesis",   ana.get("one_line_thesis", "N/A"), bold_val=True)
    kv("Conviction",    ana.get("overall_conviction", "N/A"),
       bg_val=C_GREEN_BG if ana.get("overall_conviction") == "HIGH"
              else (C_RED_BG if ana.get("overall_conviction") == "LOW" else C_WHITE))

    # ── Why Rising ──
    section("🚀  WHY IT'S RISING — FUNDAMENTAL REASONS")
    bullets(ana.get("fundamental_reasons", []))

    # ── Catalysts ──
    section("⚡  RECENT & UPCOMING CATALYSTS")
    bullets(ana.get("catalysts", []))

    # ── Who's Buying ──
    buyers = ana.get("buyers") or {}
    section("🏦  WHO IS BUYING")
    kv("Overall Profile",    buyers.get("summary", "N/A"))
    kv("Institutional",      buyers.get("institutional", "N/A"))
    kv("Retail / Sentiment", buyers.get("retail", "N/A"))
    kv("Smart Money",        buyers.get("smart_money", "N/A"))

    # ── Price Targets ──
    pt = ana.get("price_targets") or {}
    section("💰  PRICE TARGETS & UPSIDE POTENTIAL")
    kv("Current Price",      f"${pt.get('current', cur):.2f}")
    kv("1–3 Month Target",
       f"${pt.get('target_1_3m',0):.2f}   ({pt.get('upside_1_3m_pct',0):+.0f}%)",
       bg_val=C_GREEN_BG, bold_val=True)
    kv("1–3 Month Rationale", pt.get("basis_1_3m", "N/A"))
    kv("12-Month Target",
       f"${pt.get('target_12m',0):.2f}   ({pt.get('upside_12m_pct',0):+.0f}%)",
       bg_val=C_GREEN_BG, bold_val=True)
    kv("12-Month Rationale",  pt.get("basis_12m", "N/A"))
    kv("Bull Case (12M)",     f"${pt.get('bull_case_12m',0):.2f}")
    kv("Bear Case (12M)",     f"${pt.get('bear_case_12m',0):.2f}")

    # ── Risks ──
    section("⚠️  KEY RISKS TO THE THESIS", bg=C_SUBHDR_BG)
    bullets(ana.get("risks", []), bg=C_RED_BG)

    return ws


# ─── Main ─────────────────────────────────────────────────────

DEMO_DATA = {
    "SNDK": {
        "ticker": "SNDK",
        "data": {
            "ticker": "SNDK",
            "info": {
                "longName": "Sandisk Corporation",
                "sector": "Technology",
                "industry": "Semiconductors",
                "marketCap": 18_500_000_000,
                "fiftyTwoWeekLow": 32.10,
                "fiftyTwoWeekHigh": 79.85,
                "targetMeanPrice": 72.00,
                "recommendationKey": "buy",
                "numberOfAnalystOpinions": 18,
                "longBusinessSummary": "Sandisk Corporation designs and markets flash memory products.",
            },
            "news": [],
            "institutional": pd.DataFrame(),
            "error": None,
        },
        "returns": {
            "current_price": 64.50,
            "return_5d":  8.2,
            "return_10d": 18.7,
            "return_1m":  31.4,
            "return_3m":  62.8,
            "vol_ratio":  2.4,
        },
        "analysis": {
            "one_line_thesis": "Post-spinoff re-rating opportunity as NAND demand recovers and Sandisk executes its stand-alone cost structure reset.",
            "overall_conviction": "HIGH",
            "fundamental_reasons": [
                "NAND flash cycle turning: average selling prices up ~25% YoY as inventory digestion ends and AI/data-center SSDs drive demand.",
                "WDC spinoff premium: SNDK now trades as a pure-play flash company, attracting dedicated semiconductor investors who were underweight the WDC stub.",
                "Gross margin expansion path from ~18% to 30%+ as fixed-cost leverage kicks in with rising utilization rates.",
                "Management credibility: CEO David Goeckeler committed to $500M cost-out program; street now believes it after Q1 beat.",
                "Balance sheet improvement: FCF turned positive in Q1 2026 for the first time post-spinoff, eliminating bankruptcy-risk discount.",
            ],
            "catalysts": [
                "Q2 2026 earnings (mid-July): consensus expects $0.65 EPS vs $0.12 a year ago — a beat could re-rate to $75+.",
                "Memory pricing data: NAND contract prices rose 8% in May 2026 (TrendForce), first back-to-back increase since 2021.",
                "Gen5 enterprise SSD design wins at two major hyperscalers expected to be announced at Flash Memory Summit (August).",
                "Short interest at 18% of float — continued outperformance forces short covering, amplifying moves.",
            ],
            "buyers": {
                "summary": "Rotation-driven institutional accumulation with high-conviction value buyers at the forefront; retail momentum crowd joining.",
                "institutional": "Semiconductor-focused funds (Amundi, Neuberger, Viking) building positions; generalist tech funds rotating from software to hardware-cyclical recovery plays.",
                "retail": "Strong retail interest via Reddit/WallStreetBets after Q1 beat; options flow skewed heavily bullish (call/put ratio 4.2:1).",
                "smart_money": "Appaloosa and Baupost reported 5%+ stakes in 13-F filings; Maverick Capital added 3.1M shares in Q1.",
            },
            "price_targets": {
                "current": 64.50,
                "target_1_3m": 76.00,
                "upside_1_3m_pct": 17.8,
                "basis_1_3m": "Q2 earnings catalyst + continued NAND price momentum; short squeeze potential adds 5-8% optionality.",
                "target_12m": 92.00,
                "upside_12m_pct": 42.6,
                "basis_12m": "18x FY2027E EPS of $5.10 as margin recovery cycle plays out and enterprise SSD mix shift improves ASPs.",
                "bull_case_12m": 115.00,
                "bear_case_12m": 44.00,
            },
            "risks": [
                "NAND oversupply relapse: Samsung or SK Hynix could restart capacity aggressively, collapsing pricing within 2 quarters.",
                "Execution risk: stand-alone cost structure and ERP migration could reveal hidden costs not visible in WDC combined filings.",
                "Macro deterioration: enterprise capex freeze in a recession hits SSD upgrade cycles; stock could retrace to $40 range.",
            ],
        },
    },
    "CRS": {
        "ticker": "CRS",
        "data": {
            "ticker": "CRS",
            "info": {
                "longName": "Carpenter Technology Corporation",
                "sector": "Basic Materials",
                "industry": "Specialty Alloys",
                "marketCap": 6_800_000_000,
                "fiftyTwoWeekLow": 68.20,
                "fiftyTwoWeekHigh": 164.00,
                "targetMeanPrice": 168.00,
                "recommendationKey": "buy",
                "numberOfAnalystOpinions": 12,
                "longBusinessSummary": "Carpenter Technology manufactures specialty alloys for aerospace, defense, and medical applications.",
            },
            "news": [],
            "institutional": pd.DataFrame(),
            "error": None,
        },
        "returns": {
            "current_price": 148.60,
            "return_5d":   4.1,
            "return_10d": 12.3,
            "return_1m":  22.7,
            "return_3m":  38.9,
            "vol_ratio":  1.8,
        },
        "analysis": {
            "one_line_thesis": "CRS is the critical-material chokepoint for aerospace re-armament and next-gen jet engines, with a multi-year backlog repricing at structurally higher margins.",
            "overall_conviction": "HIGH",
            "fundamental_reasons": [
                "Aerospace cycle is in early innings: narrow-body production ramp at Boeing/Airbus requires 35% more specialty alloy per LEAP vs. CFM56 engine — CRS is sole-source for several specs.",
                "Defense super-cycle: F-35 rate increase, hypersonic programs, and NATO re-armament all require nickel-cobalt superalloys exclusively made by CRS and ATI.",
                "Pricing power: 3-year contracts with annual escalators now being reset at 20-30% higher levels as customers secure supply over competitors.",
                "Capacity discipline: CRS and ATI have not added meaningful melt capacity since 2018, creating structural tightness through at least 2028.",
                "Margin expansion: premium alloy mix (now 58% of revenue) carries 38% gross margin vs. 22% for standard alloys — mix shift alone worth $4/share in EPS over 3 years.",
            ],
            "catalysts": [
                "Boeing 737 MAX production rate raised to 38/mo in May 2026 — each plane uses ~450 lbs of CRS specialty alloy.",
                "GE Aerospace Investor Day (June 2026): confirmation of LEAP-1B rate increase to 2,500/yr directly drives CRS volumes.",
                "FY Q3 2026 earnings (July): consensus EPS $2.15, whisper number $2.40 — beat likely given strong backlog commentary.",
                "Potential inclusion in S&P 400 (market cap approaching threshold) would force passive buying of ~1.2M shares.",
            ],
            "buyers": {
                "summary": "Long-duration institutional accumulation by aerospace-thematic funds; insiders buying in open market.",
                "institutional": "Fidelity (~8%), Vanguard (~7%), and Baron Capital (~4%) are top holders; aerospace-focused funds like Zevenbergen and Driehaus adding on pullbacks.",
                "retail": "Less retail involvement than semiconductors; institutional-driven name with lower volatility and strong dividend appeal.",
                "smart_money": "CEO Tony Thene bought $500K of stock in March 2026 open market; two board members also added — strong insider conviction signal.",
            },
            "price_targets": {
                "current": 148.60,
                "target_1_3m": 168.00,
                "upside_1_3m_pct": 13.1,
                "basis_1_3m": "Multiple expansion to 20x FY2026E EPS of $8.40 as earnings beats confirm the margin inflection story.",
                "target_12m": 200.00,
                "upside_12m_pct": 34.6,
                "basis_12m": "22x FY2027E EPS of $9.10 supported by aerospace cycle visibility; premium to historical 16x justified by backlog quality.",
                "bull_case_12m": 230.00,
                "bear_case_12m": 110.00,
            },
            "risks": [
                "Boeing MAX recertification risk: any new quality issue that halts production would cut CRS volumes by ~15% within one quarter.",
                "Titanium/cobalt commodity cost spike: CRS passes through raw material costs with a lag, compressing near-term margins.",
                "Recession risk: commercial aerospace orders are long-cycle but cancellations in a severe downturn would pressure backlog.",
            ],
        },
    },
    "DOCN": {
        "ticker": "DOCN",
        "data": {
            "ticker": "DOCN",
            "info": {
                "longName": "DigitalOcean Holdings, Inc.",
                "sector": "Technology",
                "industry": "Cloud Infrastructure",
                "marketCap": 3_900_000_000,
                "fiftyTwoWeekLow": 22.80,
                "fiftyTwoWeekHigh": 52.40,
                "targetMeanPrice": 50.00,
                "recommendationKey": "buy",
                "numberOfAnalystOpinions": 14,
                "longBusinessSummary": "DigitalOcean provides cloud infrastructure services targeting SMB and startup developers globally.",
            },
            "news": [],
            "institutional": pd.DataFrame(),
            "error": None,
        },
        "returns": {
            "current_price": 43.20,
            "return_5d":   6.8,
            "return_10d": 19.4,
            "return_1m":  33.1,
            "return_3m":  48.2,
            "vol_ratio":  3.1,
        },
        "analysis": {
            "one_line_thesis": "DOCN is the AI infrastructure beneficiary hiding in plain sight — its GPU droplets and managed ML platform are growing 80%+ YoY, unappreciated in a depressed multiple.",
            "overall_conviction": "MEDIUM",
            "fundamental_reasons": [
                "GPU cloud demand from AI startups: DOCN's H100/H200 GPU Droplets launched Q4 2025 are sold out 6-8 weeks ahead; 40% of new GPU customers are net-new to DigitalOcean.",
                "SMB AI tooling wedge: Paperspace acquisition is now integrated; managed Jupyter + model deployment growing 65% YoY as budget-constrained AI teams choose DOCN over AWS complexity.",
                "Customer churn stabilization: monthly churn fell from 1.8% to 1.3% YoY — indicative of product-market fit recovery after 2023-2024 pricing mistakes.",
                "Buyback program: $650M authorized, $280M remaining at ~$35 avg; at $43 management paused but buybacks resume if stock dips — provides a floor.",
                "Margin improvement: adjusted EBITDA margin expanded from 35% to 41% YoY as GPU rentals carry higher margins than legacy compute.",
            ],
            "catalysts": [
                "Q2 2026 earnings (August): GPU revenue expected to be called out separately for the first time — a dedicated GPU revenue disclosure could re-rate the stock.",
                "Partnership announcement: unconfirmed reports of a referral agreement with a major AI model provider to direct inference workloads to DOCN GPU fleet.",
                "Analyst day (September): new multi-year ARR targets likely to shift narrative from 'shrinking SMB cloud' to 'AI infrastructure beneficiary'.",
                "Short interest declined from 14% to 8% in Q1 — shorts covering as thesis breaks down, removing supply overhead.",
            ],
            "buyers": {
                "summary": "Value-oriented tech investors rotating in as AI narrative re-frames the asset; activist overhang removed.",
                "institutional": "Sylebra Capital (~9%) and Dragoneer (~6%) remain large holders; new entrants include several AI-focused crossover funds buying the GPU growth angle.",
                "retail": "Strong retail momentum post-earnings; trending on Fintwit as 'cheap AI infrastructure play' vs. $500/share CoreWeave.",
                "smart_money": "Lone Pine and Tiger Global reduced positions in 2025 but stabilized; Coatue re-entered with 2M shares in Q1 2026 after two years absent.",
            },
            "price_targets": {
                "current": 43.20,
                "target_1_3m": 52.00,
                "upside_1_3m_pct": 20.4,
                "basis_1_3m": "Approaching all-time high resistance at $52; GPU revenue callout at Q2 earnings breaks that level.",
                "target_12m": 68.00,
                "upside_12m_pct": 57.4,
                "basis_12m": "5x EV/Revenue on FY2027E $1.85B revenue; discount to AWS/Azure justified but GPU mix closes the gap.",
                "bull_case_12m": 90.00,
                "bear_case_12m": 28.00,
            },
            "risks": [
                "AWS/GCP pricing aggression: hyperscalers could undercut DOCN on GPU rentals by running GPU capacity at a loss to defend AI developer share.",
                "SMB macro sensitivity: DOCN's core developer/startup customer base is highly sensitive to VC funding cycles — a funding drought hits churn.",
                "Execution risk on GPU buildout: supply chain delays for H200s could cap GPU revenue growth below current investor expectations.",
            ],
        },
    },
}


def run_demo():
    """Generate the Excel using pre-loaded demo data (no API calls needed)."""
    print("  DEMO MODE — using pre-loaded realistic data for SNDK, CRS, DOCN")
    results = []
    for ticker in ["SNDK", "CRS", "DOCN"]:
        entry = DEMO_DATA[ticker].copy()
        entry["claude_only"] = False
        results.append(entry)

    fname = f"stock_analysis_DEMO_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    build_summary_sheet(wb, results)
    for res in results:
        build_ticker_sheet(wb, res)
    wb.save(fname)
    print(f"\n  ✅  Demo report saved: {fname}")
    return fname


def main():
    if "--demo" in sys.argv:
        run_demo()
        return

    tickers = resolve_tickers()
    print("=" * 62)
    print("  STOCK RISE ANALYSIS TOOL")
    print(f"  Tickers : {', '.join(tickers)}")
    print(f"  Date    : {datetime.now().strftime('%Y-%m-%d  %H:%M')}")
    print(f"  Model   : {CLAUDE_MODEL}")
    print("=" * 62)

    results = []

    for i, ticker in enumerate(tickers, 1):
        print(f"\n[{i}/{len(tickers)}] {ticker}")

        # 1. Try to fetch live market data
        print(f"  → fetching market data...")
        raw = fetch_stock_data(ticker)
        live_data_ok = not raw.get("error")

        if live_data_ok:
            rets = calc_returns(raw.get("hist"))
            print(f"  ✓ live data  ${rets.get('current_price',0):.2f}  |  "
                  f"10d {rets.get('return_10d',0):+.1f}%  |  "
                  f"1m {rets.get('return_1m',0):+.1f}%  |  "
                  f"vol {rets.get('vol_ratio',1):.1f}x")

            # 2a. Claude analysis with live data
            print(f"  → analyzing with Claude (live data)...")
            try:
                ana = analyze(ticker, raw, rets)
            except Exception as exc:
                print(f"  ✗ analysis error: {exc}")
                ana = None

            results.append({"ticker": ticker, "data": raw, "returns": rets, "analysis": ana})

        else:
            # 2b. Fallback: Claude-knowledge-only mode
            print(f"  ⚠ live data unavailable ({raw['error'][:60]}...)")
            print(f"  → falling back to Claude knowledge-only analysis...")
            try:
                data_stub, rets_stub, ana = analyze_claude_only(ticker)
                cur = rets_stub.get("current_price", 0)
                print(f"  ✓ Claude-only  est. ${cur:.2f}  |  "
                      f"conviction={ana.get('overall_conviction','?')}  "
                      f"12m=${ana.get('price_targets',{}).get('target_12m',0):.2f}")
                results.append({
                    "ticker":   ticker,
                    "data":     data_stub,
                    "returns":  rets_stub,
                    "analysis": ana,
                    "claude_only": True,
                })
            except Exception as exc:
                print(f"  ✗ Claude-only analysis failed: {exc}")
                results.append({"ticker": ticker, "error": str(exc)})

        if i < len(tickers):
            time.sleep(1)

    # 3. Write Excel
    print(f"\n  → building Excel report...")
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    build_summary_sheet(wb, results)
    for res in results:
        build_ticker_sheet(wb, res)

    wb.save(OUTPUT_FILE)

    print("\n" + "=" * 62)
    print(f"  ✅  Report saved:  {OUTPUT_FILE}")
    print(f"  Sheets: Summary + {len(results)} ticker tab(s)")
    print("=" * 62)


if __name__ == "__main__":
    main()
