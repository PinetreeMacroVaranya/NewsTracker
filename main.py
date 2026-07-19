#!/usr/bin/env python3
"""
main.py
-------
Single self-contained script - market data, news scanning, summarizing,
and report building all live in this one file on purpose, so there's no
subfolder that can fail to upload. Run:

    python main.py --config config/watchlist.yaml --out output/report.docx

Or, to enter tickers/themes/countries interactively instead of editing the
YAML file:

    python main.py --interactive
"""

import argparse
import os
import re
import time
from datetime import datetime, timedelta, timezone
from urllib.parse import quote_plus

import feedparser
import requests
import yaml
import yfinance as yf
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

USER_AGENT = "Mozilla/5.0 (compatible; MarketNewsScanner/1.0; +https://github.com/)"

# ===========================================================================
# NEWS SCANNING (free, keyless: Google News RSS, Yahoo Finance RSS, Bing News RSS)
# ===========================================================================

MATERIAL_KEYWORDS = [
    "rate hike", "rate cut", "interest rate", "central bank", "fed ", "fomc",
    "inflation", "cpi", "gdp", "recession", "downgrade", "upgrade",
    "credit rating", "default", "bankruptcy", "sanction", "tariff", "trade war",
    "regulation", "regulator", "antitrust", "lawsuit", "investigation",
    "merger", "acquisition", "buyout", "ipo", "earnings", "guidance",
    "profit warning", "layoffs", "strike", "election", "war", "conflict",
    "ban", "export control", "supply chain", "shortage", "stimulus",
    "budget", "deficit", "currency", "devaluation", "yield", "bond",
    # ticker/company-level financial relevance
    "shares", "stock", "price target", "analyst", "rating", "dividend",
    "buyback", "share repurchase", "quarterly", "revenue", "net income",
    "profit", "loss", "contract", "deal", "partnership", "product launch",
    "ceo", "cfo", "executive", "resign", "appoint", "fraud", "probe",
    "settlement", "fine", "outlook", "forecast", "results", "filing", "sec",
    "listing", "delisting", "spinoff", "restructuring", "capex", "etf",
    "fund flow", "holdings", "index", "commodity", "oil price", "gold price",
]

# News about these topics is never relevant to an investment thesis and
# gets dropped outright, even if a headline happens to mention a ticker's
# company name (e.g. a celebrity news story that name-drops a brand).
EXCLUDE_KEYWORDS = [
    "celebrity", "actress", "actor", "singer", "musician", "kardashian",
    "royal family", "wedding", "divorce", "red carpet", "premiere",
    "grammy", "oscar", "emmy", "box office", "dating", "engagement",
    "reality tv", "influencer", "tiktok star", "instagram star",
    "fashion week", "runway", "album release", "concert tour",
    "horoscope", "recipe", "celebrity chef", "gossip",
]

KNOWN_UNDERLYINGS = {
    "SPY": "S&P 500 index", "QQQ": "Nasdaq 100 index", "DIA": "Dow Jones Industrial Average",
    "IWM": "Russell 2000 index", "VOO": "S&P 500 index", "GLD": "gold price",
    "SLV": "silver price", "XLF": "financial sector stocks", "XLK": "technology sector stocks",
    "EEM": "emerging markets equities",
}


def _within_lookback(published_struct, lookback_hours):
    if not published_struct:
        return True
    published_dt = datetime(*published_struct[:6], tzinfo=timezone.utc)
    cutoff = datetime.now(timezone.utc) - timedelta(hours=lookback_hours)
    return published_dt >= cutoff


def _clean_summary(text, max_len=220):
    if not text:
        return ""
    text = " ".join(text.split())
    for junk in ["<a href", "&nbsp;"]:
        if junk in text:
            text = text.split(junk)[0]
    return text[:max_len].rsplit(" ", 1)[0] + ("…" if len(text) > max_len else "")


def _is_excluded(text):
    lower = text.lower()
    return any(kw in lower for kw in EXCLUDE_KEYWORDS)


def _is_material(text, require_material):
    lower = text.lower()
    if _is_excluded(lower):
        return False
    if not require_material:
        return True
    return any(kw in lower for kw in MATERIAL_KEYWORDS)


def fetch_google_news(query, lookback_hours, limit=8):
    url = f"https://news.google.com/rss/search?q={quote_plus(query)}+when:{lookback_hours}h&hl=en-US&gl=US&ceid=US:en"
    items = []
    try:
        feed = feedparser.parse(url, agent=USER_AGENT)
        for entry in feed.entries[: limit * 2]:
            if not _within_lookback(entry.get("published_parsed"), lookback_hours):
                continue
            items.append({
                "title": entry.get("title", "").split(" - ")[0],
                "summary": _clean_summary(entry.get("summary", "")),
                "link": entry.get("link", ""),
                "source": "Google News",
                "published": entry.get("published", ""),
            })
    except Exception as e:
        print(f"  [warn] Google News fetch failed for '{query}': {e}")
    return items[:limit]


def fetch_bing_news(query, lookback_hours, limit=8):
    url = f"https://www.bing.com/news/search?q={quote_plus(query)}&format=RSS"
    items = []
    try:
        resp = requests.get(url, headers={"User-Agent": USER_AGENT}, timeout=10)
        feed = feedparser.parse(resp.content)
        for entry in feed.entries[: limit * 2]:
            if not _within_lookback(entry.get("published_parsed"), lookback_hours):
                continue
            items.append({
                "title": entry.get("title", ""),
                "summary": _clean_summary(entry.get("summary", "")),
                "link": entry.get("link", ""),
                "source": "Bing News",
                "published": entry.get("published", ""),
            })
    except Exception as e:
        print(f"  [warn] Bing News fetch failed for '{query}': {e}")
    return items[:limit]


def fetch_yahoo_finance_news(ticker, lookback_hours, limit=8):
    url = f"https://feeds.finance.yahoo.com/rss/2.0/headline?s={quote_plus(ticker)}&region=US&lang=en-US"
    items = []
    try:
        feed = feedparser.parse(url, agent=USER_AGENT)
        for entry in feed.entries[: limit * 2]:
            if not _within_lookback(entry.get("published_parsed"), lookback_hours):
                continue
            items.append({
                "title": entry.get("title", ""),
                "summary": _clean_summary(entry.get("summary", "")),
                "link": entry.get("link", ""),
                "source": "Yahoo Finance",
                "published": entry.get("published", ""),
            })
    except Exception as e:
        print(f"  [warn] Yahoo Finance fetch failed for '{ticker}': {e}")
    return items[:limit]


def get_etf_underlying_query(ticker):
    return KNOWN_UNDERLYINGS.get(ticker.upper(), f"{ticker} ETF holdings")


def dedupe(items):
    seen = set()
    out = []
    for it in items:
        key = it["title"].strip().lower()
        if key and key not in seen:
            seen.add(key)
            out.append(it)
    return out


def scan_topic(query, lookback_hours, limit, require_material=False, sleep=0.5):
    results = []
    results += fetch_google_news(query, lookback_hours, limit)
    time.sleep(sleep)
    results += fetch_bing_news(query, lookback_hours, limit)
    time.sleep(sleep)
    results = dedupe(results)
    results = [r for r in results if _is_material(r["title"] + " " + r["summary"], require_material)]
    return results[:limit]


def scan_all(config):
    lookback = config.get("lookback_hours", 24)
    limit = config.get("max_items_per_topic", 8)
    out = {"tickers": {}, "themes": {}, "countries": {}}

    for ticker in config.get("tickers", []):
        print(f"Scanning ticker: {ticker}")
        items = fetch_yahoo_finance_news(ticker, lookback, limit)
        items += fetch_google_news(ticker, lookback, limit)
        underlying_query = get_etf_underlying_query(ticker)
        if underlying_query:
            print(f"  + underlying/benchmark: {underlying_query}")
            items += fetch_google_news(underlying_query, lookback, max(2, limit // 2))
        items = dedupe(items)
        items = [it for it in items if _is_material(it["title"] + " " + it["summary"], require_material=True)]
        out["tickers"][ticker] = items[:limit]
        time.sleep(0.5)

    for theme in config.get("themes", []):
        print(f"Scanning theme: {theme}")
        out["themes"][theme] = scan_topic(theme, lookback, limit, require_material=True)
        time.sleep(0.5)

    for country in config.get("countries", []):
        print(f"Scanning country: {country}")
        query = f"{country} economy OR markets OR policy"
        out["countries"][country] = scan_topic(query, lookback, limit, require_material=True)
        time.sleep(0.5)

    return out


# ===========================================================================
# SUMMARIZER (free offline by default; optional free Hugging Face token)
# ===========================================================================

HF_API_TOKEN = os.environ.get("HF_API_TOKEN", "").strip()
HF_MODEL_URL = "https://api-inference.huggingface.co/models/sshleifer/distilbart-cnn-12-6"


def _split_sentences(text):
    parts = re.split(r'(?<=[.!?])\s+', text.strip())
    return [p for p in parts if p]


def offline_summary(title, snippet):
    sentences = _split_sentences(snippet)
    if len(sentences) >= 2:
        summary = f"{sentences[0].strip()} {sentences[1].strip()}"
    elif len(sentences) == 1:
        summary = sentences[0].strip()
    else:
        summary = ""
    # snippet was too thin/empty to build a real gist -> fall back to the headline
    if len(summary.split()) < 6:
        summary = title.strip()
    words = summary.split()
    if len(words) > 45:
        summary = " ".join(words[:45]) + "…"
    return summary


def hf_summary(title, snippet):
    if not HF_API_TOKEN:
        return offline_summary(title, snippet)
    try:
        text = f"{title}. {snippet}"
        resp = requests.post(
            HF_MODEL_URL,
            headers={"Authorization": f"Bearer {HF_API_TOKEN}"},
            json={"inputs": text, "parameters": {"max_length": 55, "min_length": 20}},
            timeout=20,
        )
        resp.raise_for_status()
        data = resp.json()
        if isinstance(data, list) and data and "summary_text" in data[0]:
            return data[0]["summary_text"].strip()
    except Exception as e:
        print(f"  [warn] HF summarization failed, using offline summary instead: {e}")
    return offline_summary(title, snippet)


def summarize_item(item):
    if HF_API_TOKEN:
        return hf_summary(item.get("title", ""), item.get("summary", ""))
    return offline_summary(item.get("title", ""), item.get("summary", ""))


# ===========================================================================
# MARKET DATA TABLES (free, via yfinance / Yahoo Finance)
# ===========================================================================

EQUITY_INDICES = {
    "KOSPI": "^KS11", "S&P/ASX 200": "^AXJO", "CSI 300": "000300.SS",
    "Shanghai": "000001.SS", "Hang Seng": "^HSI", "Nikkei 225": "^N225",
    "CAC 40": "^FCHI", "DAX": "^GDAXI", "FTSE 100": "^FTSE", "STOXX 600": "^STOXX",
    "Russell 2000": "^RUT", "Dow Jones": "^DJI", "Nasdaq": "^IXIC",
    "S&P 500": "^GSPC", "Nifty 50": "^NSEI", "Sensex": "^BSESN",
}

FX_PAIRS = {
    "AUD/USD": "AUDUSD=X", "USD/INR": "INR=X", "USD/JPY": "JPY=X",
    "USD/CNY": "CNY=X", "GBP/USD": "GBPUSD=X", "EUR/USD": "EURUSD=X",
    "Dollar Index": "DX-Y.NYB",
}

COMMODITIES = {
    "Gold": "GC=F", "Silver": "SI=F", "Copper": "HG=F", "Aluminium": "ALI=F",
    "Brent Oil": "BZ=F", "Crude WTI": "CL=F", "Natural Gas": "NG=F",
}

BOND_YIELDS = {
    "U.S. 10Y": "^TNX", "U.S. 5Y": "^FVX", "U.S. 30Y": "^TYX",
}


def _fetch_row(name, symbol, scale=1.0):
    try:
        t = yf.Ticker(symbol)
        hist = t.history(period="5d", interval="1d")
        if hist.empty or len(hist) < 2:
            return {"name": name, "last": "N/A", "chg": "N/A", "chg_pct": "N/A"}
        last = hist["Close"].iloc[-1] * scale
        prev = hist["Close"].iloc[-2] * scale
        chg = last - prev
        chg_pct = (chg / prev) * 100 if prev else 0
        return {
            "name": name,
            "last": round(last, 4 if abs(last) < 10 else 2),
            "chg": round(chg, 4 if abs(chg) < 10 else 2),
            "chg_pct": round(chg_pct, 2),
        }
    except Exception as e:
        print(f"  [warn] market data fetch failed for {name} ({symbol}): {e}")
        return {"name": name, "last": "N/A", "chg": "N/A", "chg_pct": "N/A"}


def build_table(mapping, scale=1.0):
    return [_fetch_row(name, symbol, scale) for name, symbol in mapping.items()]


def build_all_tables():
    return {
        "Global Equities": build_table(EQUITY_INDICES),
        "Fixed Income (Yield %)": build_table(BOND_YIELDS, scale=0.1),
        "Foreign Exchange": build_table(FX_PAIRS),
        "Commodities": build_table(COMMODITIES),
    }


# ===========================================================================
# REPORT BUILDER (.docx output)
# ===========================================================================

NAVY = RGBColor(0x1F, 0x2A, 0x44)
GREEN = RGBColor(0x1B, 0x7A, 0x3D)
RED = RGBColor(0xB0, 0x2A, 0x2A)


def _add_heading(doc, text, size=16, color=NAVY):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(size)
    run.font.color.rgb = color
    return p


def _add_market_table(doc, title, rows):
    _add_heading(doc, title, size=13)
    table = doc.add_table(rows=1, cols=4)
    table.style = "Light Grid Accent 1"
    hdr = table.rows[0].cells
    hdr[0].text, hdr[1].text, hdr[2].text, hdr[3].text = "Name", "Last", "Chg", "Chg %"
    for row in rows:
        cells = table.add_row().cells
        cells[0].text = str(row["name"])
        cells[1].text = str(row["last"])
        cells[2].text = str(row["chg"])
        cells[3].text = str(row["chg_pct"])
        try:
            val = float(row["chg"])
            color = GREEN if val >= 0 else RED
            for idx in (2, 3):
                for p in cells[idx].paragraphs:
                    for r in p.runs:
                        r.font.color.rgb = color
        except (ValueError, TypeError):
            pass
    doc.add_paragraph()


def _add_news_section(doc, section_title, topic_dict):
    _add_heading(doc, section_title, size=14)
    if not topic_dict:
        doc.add_paragraph("No topics configured.")
        return
    for topic, items in topic_dict.items():
        p = doc.add_paragraph()
        run = p.add_run(topic)
        run.bold = True
        run.font.size = Pt(12)
        if not items:
            doc.add_paragraph("  No material news found in the lookback window.", style="List Bullet")
            continue
        for item in items:
            summary = summarize_item(item)
            bullet = doc.add_paragraph(style="List Bullet")
            bullet.add_run(f"{summary}  ").font.size = Pt(10.5)
            src_run = bullet.add_run(f"[{item.get('source','')}]")
            src_run.italic = True
            src_run.font.size = Pt(9)
        doc.add_paragraph()


def build_report(market_tables, news_results, output_path, generated_at=None):
    generated_at = generated_at or datetime.now()
    doc = Document()

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("OPENING BELL — DAILY MARKET & NEWS BRIEF")
    run.bold = True
    run.font.size = Pt(20)
    run.font.color.rgb = NAVY

    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub_run = sub.add_run(f"Generated {generated_at.strftime('%d %b %Y, %H:%M %Z').strip()}")
    sub_run.italic = True
    sub_run.font.size = Pt(10)

    doc.add_paragraph()

    for section_title, rows in market_tables.items():
        _add_market_table(doc, section_title, rows)

    doc.add_page_break()

    _add_heading(doc, "CONSOLIDATED NEWS", size=16)
    doc.add_paragraph(
        "Headlines from the last lookback window across Google News, Yahoo "
        "Finance, and Bing News (aggregator). Theme and country items are "
        "pre-filtered for material-event relevance."
    )
    doc.add_paragraph()

    _add_news_section(doc, "TICKERS", news_results.get("tickers", {}))
    _add_news_section(doc, "THEMES", news_results.get("themes", {}))
    _add_news_section(doc, "COUNTRIES", news_results.get("countries", {}))

    doc.save(output_path)
    return output_path


# ===========================================================================
# ENTRY POINT
# ===========================================================================

def load_config(path):
    with open(path, "r") as f:
        return yaml.safe_load(f)


def interactive_config():
    def ask_list(label):
        raw = input(f"Enter {label} (comma-separated, blank to skip): ").strip()
        return [x.strip() for x in raw.split(",") if x.strip()]

    tickers = ask_list("security tickers")
    themes = ask_list("themes/tags")
    countries = ask_list("country names")
    return {
        "tickers": tickers,
        "themes": themes,
        "countries": countries,
        "lookback_hours": 24,
        "max_items_per_topic": 8,
    }


def main():
    parser = argparse.ArgumentParser(description="Market news scanner + daily brief generator")
    parser.add_argument("--config", default="config/watchlist.yaml", help="Path to watchlist YAML")
    parser.add_argument("--interactive", action="store_true", help="Enter tickers/themes/countries via prompts instead of YAML")
    parser.add_argument("--out", default=None, help="Output .docx path")
    args = parser.parse_args()

    config = interactive_config() if args.interactive else load_config(args.config)

    print("=== Fetching market snapshot tables ===")
    market_tables = build_all_tables()

    print("=== Scanning news (tickers / themes / countries) ===")
    news_results = scan_all(config)

    out_path = args.out or f"output/report_{datetime.now().strftime('%Y%m%d_%H%M')}.docx"
    os.makedirs(os.path.dirname(out_path), exist_ok=True)

    print(f"=== Building report: {out_path} ===")
    build_report(market_tables, news_results, out_path)

    print(f"Done. Report saved to {out_path}")


if __name__ == "__main__":
    main()
