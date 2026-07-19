# Market News Scanner & Daily Brief

Generates a Word document (`report.docx`) with:
- **Page 1** — market snapshot tables (Global Equities, Fixed Income yields, FX, Commodities), same layout as an "Opening Bell" sheet.
- **Page 2+** — consolidated news for your chosen tickers, themes, and countries, each item summarized in 1-2 lines, pulled from free sources only (Google News RSS, Yahoo Finance RSS, Bing News RSS).

No paid APIs or subscriptions are required.

---

## 1. What's in this repo

```
market-news-scanner/
├── config/watchlist.yaml        # <- you edit this: tickers, themes, countries
├── main.py                      # everything lives in this one file on purpose:
│                                 #   market data tables, news scanning, the
│                                 #   material-event filter, the 1-2 line
│                                 #   summarizer, and the .docx report builder
├── .github/workflows/daily-brief.yml   # scheduled/manual run on GitHub Actions
├── requirements.txt
└── README.md
```

> **Note:** an earlier version of this project split the logic across a
> `src/` folder. It's deliberately merged into a single `main.py` now,
> because folder uploads through GitHub's web "Upload files" button can
> silently drop subfolders, causing `ModuleNotFoundError: No module named
> 'src'` in Actions. One file removes that failure mode entirely. If you
> ever add new features, you can still split it back into modules later
> — just make sure to push via `git`, not drag-and-drop, if you do.

## 2. How it meets each requirement

| Requirement | How it's handled |
|---|---|
| Enter tickers, themes, countries | Edit `config/watchlist.yaml`, or run `python main.py --interactive` to type them in at the prompt |
| Scan news for ticker + underlying (if ETF) + theme + country, last 24h | News-scanning section of `main.py`; `lookback_hours` in the config controls the window (default 24) |
| Theme/country news filtered to material events | `MATERIAL_KEYWORDS` list in `main.py` (rate decisions, downgrades, M&A, regulation, sanctions, elections, etc.) — only headlines matching these are kept for themes/countries |
| Sources: Google, Yahoo, news aggregators, AI — all free | Google News RSS, Yahoo Finance RSS, Bing News RSS (aggregator); optional free-tier Hugging Face summarization model as the "AI pull" |
| One run → consolidated news, 1-2 line summaries | Summarizer + report-builder sections of `main.py` |
| First page = market tables from the reference sheet | Market-data section of `main.py`, via free Yahoo Finance data (`yfinance`) |

**Honest limitation:** non-US government bond yields (Germany, UK, Japan, India 10Y, etc.) aren't reliably available from any free, keyless source. The report includes what Yahoo Finance does expose for free (U.S. 10Y/5Y/30Y) and marks anything unavailable as `N/A` rather than guessing — see Section 6 below for a free workaround if you need the full yield table.

---

## 3. Prerequisites

- A free [GitHub](https://github.com) account
- [Git](https://git-scm.com/downloads) installed locally
- [Python 3.10+](https://www.python.org/downloads/) installed locally
- (Optional) A free [Hugging Face](https://huggingface.co/join) account if you want hosted AI summarization instead of the built-in offline summarizer

---

## 4. Step-by-step: get it running locally

1. **Download the code** (from the files you were given), then open a terminal in that folder:
   ```bash
   cd market-news-scanner
   ```

2. **Create a virtual environment (recommended):**
   ```bash
   python -m venv .venv
   source .venv/bin/activate        # Windows: .venv\Scripts\activate
   ```

3. **Install dependencies:**
   ```bash
   pip install -r requirements.txt
   ```

4. **Edit your watchlist:**
   Open `config/watchlist.yaml` and set your tickers, themes, and countries. Example:
   ```yaml
   tickers:
     - AAPL
     - SPY
   themes:
     - "artificial intelligence regulation"
     - "interest rate policy"
   countries:
     - "United States"
     - "India"
   lookback_hours: 24
   ```

5. **Run it:**
   ```bash
   python main.py
   ```
   or, to type in your list interactively instead of editing the YAML:
   ```bash
   python main.py --interactive
   ```

6. **Open the report:** it's saved to `output/report_<timestamp>.docx`.

---

## 5. Step-by-step: deploy to GitHub (so it can run on a schedule, in the cloud, for free)

1. **Create a new repository** on GitHub (github.com → "New repository"). Keep it private if your watchlist is sensitive.

2. **Push this code to it:**
   ```bash
   cd market-news-scanner
   git init
   git add .
   git commit -m "Initial commit: market news scanner"
   git branch -M main
   git remote add origin https://github.com/<your-username>/<your-repo>.git
   git push -u origin main
   ```

3. **(Optional) Add a free Hugging Face token for AI summarization:**
   - Get one at https://huggingface.co/settings/tokens (free tier).
   - In your GitHub repo: **Settings → Secrets and variables → Actions → New repository secret**.
   - Name: `HF_API_TOKEN`, value: your token.
   - If you skip this, the scanner still works — it just uses the built-in free offline summarizer instead of the hosted model.

4. **The included workflow (`.github/workflows/daily-brief.yml`) does the rest automatically:**
   - Runs on a schedule (default: 07:15 UTC, weekdays — edit the `cron` line to change the time; use [crontab.guru](https://crontab.guru) to build a schedule).
   - Can also be triggered manually: go to your repo's **Actions** tab → **Daily Market & News Brief** → **Run workflow**.
   - Installs dependencies, runs `main.py`, and uploads `report.docx` as a downloadable workflow artifact (**Actions → [latest run] → Artifacts**).

5. **Update your watchlist any time** by editing `config/watchlist.yaml` in the GitHub web UI or pushing a new commit — no code changes needed.

---

## 6. Notes, limitations & free alternatives

- **RSS endpoints are unofficial.** Google/Bing/Yahoo don't publish these as a stable public API; they can change format or occasionally rate-limit. The code catches failures per-source so one broken feed won't crash the whole run — you'll just see a `[warn]` line and fewer results for that topic.
- **"AI pull"**: the default summarizer is a free, offline, rule-based condenser (no key needed). If you want closer-to-AI summarization, add the free `HF_API_TOKEN` secret described above — it calls a free-tier Hugging Face summarization model.
- **Non-US bond yields**: for a full free yield table (India, Germany, UK, Japan 10Y, etc.), the most reliable no-cost option is a light scrape of a public site such as worldgovernmentbonds.com — this isn't included by default because such scraping is more fragile and the site's terms should be checked before automating it. Swap in your own broker/terminal data feed here if you have one.
- **Rate limits**: the scanner sleeps briefly between requests to be a polite client. If you add many tickers/themes/countries, a full run will simply take a bit longer.
- **This is not investment advice** — it's a headline-aggregation and summarization tool. Always verify a material item against a primary source before acting on it.

---

## 7. Customizing

Everything lives in `main.py`, organized into clearly-labeled sections (look for the `# ===...===` banners):

- **Material-event keywords**: edit `MATERIAL_KEYWORDS` near the top to tighten/loosen what counts as "material" for theme/country news.
- **Lookback window**: change `lookback_hours` in `config/watchlist.yaml`.
- **Report styling**: edit the "REPORT BUILDER" section (colors, fonts, table style).
- **Add more market tables/tickers**: edit the dictionaries in the "MARKET DATA TABLES" section (`EQUITY_INDICES`, `FX_PAIRS`, `COMMODITIES`, `BOND_YIELDS`).

## 8. Uploading to GitHub — avoid the web "Upload files" button for folders

If you use **Add file → Upload files** and drag a folder in, GitHub's web
uploader can silently skip subfolders (especially ones with hidden or
empty files, like `.github/`). This project is now flattened to avoid
that risk for the code itself, but you'll still have `config/` and
`.github/` as folders. The reliable way to get everything up in one go is
the command line:

```bash
cd market-news-scanner
git init
git add .
git commit -m "Initial commit"
git branch -M main
git remote add origin https://github.com/<your-username>/<your-repo>.git
git push -u origin main
```

After pushing, check the **Code** tab on GitHub and confirm you see
`main.py`, `requirements.txt`, `config/watchlist.yaml`, and
`.github/workflows/daily-brief.yml` all present before running the
workflow.
