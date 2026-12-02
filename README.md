# lazy-prices

A Python research pipeline that reads companies' annual reports (10-K) from SEC EDGAR, compares them with last year's, and flags the wording changes that can hide bad news.

Based on Cohen, Malloy & Nguyen (2020), *Lazy Prices*, Journal of Finance 75(3): firms whose 10-K text barely changes tended to outperform firms that rewrote a lot, and the market was slow to notice.

## What it does

**`lazy_prices.py`: the detector**

1. Downloads the two latest 10-Ks of a company and extracts Items 1A (Risk Factors), 3 (Legal Proceedings), 7 (MD&A) and 7A (Market Risk).
2. Splits them into clean sentences (drops headings, page numbers, table rows).
3. Matches sentences across years: unchanged, **added**, **removed**, or **edited** (fuzzy word-overlap matching, threshold 0.7).
4. Scores similarity with cosine and Jaccard measures, the paper's signal.
5. Looks for "hidden bad news" with weighted rules: a new going-concern doubt or material weakness, hedges removed ("may" becomes "will" in a negative sentence), stronger words ("significantly", "materially"), reassurances deleted. Each category is capped so one noisy pattern can't dominate the score.
6. Optional: `--prices` compares the stock's return since the filing with a benchmark ETF (IWM), and `--analyze` asks Claude to read the changed sentences like an analyst and return structured JSON.

**`hunt_all.py`: the market-wide scanner**

- Scans every US stock between $500M and $10B market cap (~2,200 companies).
- Resumable and incremental: it stores sentence fingerprints and state, so later runs only read new filings (minutes instead of hours).
- Also checks 10-Qs that **added** risk factors since the last 10-K.
- A watchdog skips companies that hang. `run_hunt.bat` restarts the scan automatically and runs as a Windows scheduled task.
- Writes `hunt.xlsx`: a WATCH list (hidden bad news, yet the stock beat the market), a BUY list (text barely changed or risks went away), 10-Q alerts, and a journal that tracks how each pick did since it appeared.

The scanning runs locally with zero API cost; the LLM step is opt-in.

## Usage

```bash
pip install -r requirements.txt
export EDGAR_IDENTITY="Your Name your@email.com"   # the SEC requires this

python lazy_prices.py MU                    # latest 10-K vs the previous one
python lazy_prices.py MU --years 5          # 5 year-over-year comparisons
python lazy_prices.py MU --flags --prices   # hidden-bad-news flags + price since filing
python lazy_prices.py MU --analyze          # + Claude analyst read (needs ANTHROPIC_API_KEY)

python hunt_all.py --limit 50               # test the full scanner on 50 companies
python hunt_all.py                          # whole $500M-$10B universe
```

## Status

Research project, in progress. The pick journal started in November 2026, so there is no performance result yet. Next step: an insider-buying signal from SEC Form 4 filings.

Built with the help of Claude Code. Not financial advice.
