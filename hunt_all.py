#!/usr/bin/env python3
"""
hunt_all.py: scan every US stock in a market-cap range with the lazy_prices.py detector,
remember what it already read, track how its picks do, and write everything to Excel.

What it builds (hunt.xlsx):
  WATCH       hidden bad news in the 10-K, and the stock still beat the market since (avoid / sell list)
  BUY         10-K barely changed or risks went away (the side of the paper you can trade without shorting)
  10-Q alerts a 10-Q that ADDED risk factors since the 10-K (most 10-Qs say "no material changes")
  Journal     every WATCH / BUY / 10-Q alert with its price the day it appeared, and how it did since
  All, Evidence, Skipped

First run: hours (2 10-Ks + 1 10-Q per company). If it stops, run it again: it resumes.
Later runs: only new filings are read, so minutes.

Setup (once, in this folder):
    python -m pip install "edgartools>=6.4,<7" openpyxl
    setx EDGAR_IDENTITY "Your Name your@email.com"

Run:
    python hunt_all.py                          default range: $500M to $10B
    python hunt_all.py --min-cap 1 --max-cap 3  in billions
    python hunt_all.py --limit 50               stop after reading 50 companies (to test)
    python hunt_all.py --no-10q                 skip the 10-Q pass

Research tool, not financial advice.
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import json
import re
import os
import sys
import threading
import time
from datetime import date, datetime
from pathlib import Path

import lazy_prices as lp

HERE = Path(__file__).resolve().parent
STATE_FILE = HERE / "hunt_state.json"
JOURNAL_FILE = HERE / "hunt_journal.csv"
PICKS_FILE = HERE / "picks.csv"           # your own picks: edit it in Excel (side = BUY or SHORT)
CACHE_DIR = HERE / "hunt_cache"           # fingerprints of each company's 10-K risk factors
ITEMS = ["1A", "7"]
RECHECK_SKIPPED_DAYS = 30     # companies with < 2 10-Ks get rechecked monthly
SIGNAL_WINDOW_DAYS = 365      # only filings from the last 12 months make the lists
PRICE_MIN_SCORE = 3           # only fetch "since filing" prices for filings with some red flags
MAX_EVIDENCE = 15
HANG_SECONDS = 180            # a company that takes longer than this gets skipped (see Watchdog)
EXIT_HUNG = 3                 # exit code after skipping a stuck company; run_hunt.bat restarts on it
BUY_TOP_SHARE = 0.2           # BUY = among the 20% least-changed filings...
BUY_RISKS_GONE = -3           # ...or risks clearly went away (score <= -3)
Q_SHORT_WORDS = 400           # a 10-Q risk section shorter than this is usually "no material changes"
NO_CHANGE_RE = re.compile(r"no (?:material|significant) changes?\b[^.]{0,120}risk factors|"
                          r"risk factors[^.]{0,80}have not (?:materially )?changed|"
                          r"not required for smaller reporting compan", re.I)
EXCEPT_RE = re.compile(r"(?:other than|except (?:for|as))[^.]{0,120}(?:below|set forth|following|described)", re.I)


# ---------------------------------------------------------------- state and universe

def load_state() -> dict:
    if STATE_FILE.exists():
        return json.loads(STATE_FILE.read_text(encoding="utf-8"))
    return {}


def save_state(state: dict) -> None:
    tmp = STATE_FILE.with_suffix(".tmp")
    tmp.write_text(json.dumps(state, indent=1), encoding="utf-8")
    tmp.replace(STATE_FILE)


def nasdaq_universe(min_cap: float, max_cap: float) -> list[dict]:
    """Every stock listed on Nasdaq, NYSE and AMEX, from Nasdaq's public screener."""
    data = lp.http_json("https://api.nasdaq.com/api/screener/stocks",
                        {"tableonly": "true", "limit": "25", "offset": "0", "download": "true"})
    out = []
    for row in data["data"]["rows"]:
        sym = (row.get("symbol") or "").strip().upper()
        try:
            cap = float(row.get("marketCap") or 0)
        except ValueError:
            continue
        if not re.fullmatch(r"[A-Z]{1,5}", sym) or not (min_cap <= cap <= max_cap):
            continue  # skips preferreds, warrants, units (they have ^ / . in the symbol)
        out.append({"ticker": sym, "name": (row.get("name") or "").strip(), "cap": cap,
                    "sector": row.get("sector") or "", "industry": row.get("industry") or ""})
    return out


def file_universe(path: Path) -> list[dict]:
    out = []
    for line in path.read_text(encoding="utf-8").splitlines():
        t = line.split("#")[0].strip().upper()
        if t:
            out.append({"ticker": t, "name": "", "cap": None, "sector": "", "industry": ""})
    return out


def days_since(iso: str | None) -> int:
    if not iso:
        return 10 ** 6
    return (date.today() - datetime.strptime(iso[:10], "%Y-%m-%d").date()).days


def flag_dicts(flags, n=MAX_EVIDENCE) -> list[dict]:
    flags = sorted(flags, key=lambda f: -abs(f.weight))
    return [{"category": f.category, "weight": f.weight, "item": f.item, "kind": f.kind,
             "text": lp.clip(f.text, 500)} for f in flags[:n]]


# ---------------------------------------------------------------- watchdog

class Watchdog:
    """Some filings make the HTML parser hang, and Ctrl+C can't interrupt it. If one company takes
    longer than HANG_SECONDS, mark it as skipped, save, and exit so the next run moves past it."""

    def __init__(self, state: dict):
        self.state, self.current, self.lock = state, None, threading.Lock()
        threading.Thread(target=self._watch, daemon=True).start()

    def start(self, ticker: str, phase: str) -> None:
        with self.lock:
            self.current = (ticker, phase, time.time())

    def done(self) -> None:
        with self.lock:
            self.current = None

    def _watch(self) -> None:
        while True:
            time.sleep(5)
            with self.lock:
                cur = self.current
            if cur and time.time() - cur[2] > HANG_SECONDS:
                t, phase, _ = cur
                note = {"status": f"skipped: {phase} took over {HANG_SECONDS // 60} min",
                        "checked": date.today().isoformat()}
                if phase == "10-K":
                    self.state[t] = {**(self.state.get(t) or {}), "ticker": t, **note}
                else:
                    self.state[t]["q"] = note
                save_state(self.state)
                print(f"\n{t}: {phase} stuck for {HANG_SECONDS // 60} min, skipped. "
                      f"Run again to continue (run_hunt.bat does it automatically).", file=sys.stderr, flush=True)
                os._exit(EXIT_HUNG)


WATCHDOG: Watchdog | None = None


def watch(ticker: str, phase: str) -> None:
    if WATCHDOG:
        WATCHDOG.start(ticker, phase)


def unwatch() -> None:
    if WATCHDOG:
        WATCHDOG.done()


# ---------------------------------------------------------------- 10-K pass

def fingerprint(sentences: list[str]) -> set[str]:
    return {hashlib.sha1(" ".join(lp.tokens(s)).encode()).hexdigest()[:10] for s in sentences}


def save_fingerprints(ticker: str, accession: str, text: str | None) -> set[str]:
    keys = fingerprint(lp.clean_sentences(text)) if text else set()
    CACHE_DIR.mkdir(exist_ok=True)
    (CACHE_DIR / f"{ticker}.txt").write_text(accession + "\n" + "\n".join(sorted(keys)), encoding="utf-8")
    return keys


def load_fingerprints(ticker: str, accession: str) -> set[str] | None:
    f = CACHE_DIR / f"{ticker}.txt"
    if not f.exists():
        return None
    lines = f.read_text(encoding="utf-8").splitlines()
    return set(lines[1:]) if lines and lines[0] == accession else None


def scan_one(info: dict, cache: lp.SectionCache) -> dict:
    """State entry for one ticker: its latest 10-K vs the one before."""
    t = info["ticker"]
    filings = lp.latest_10ks(t, 2)
    entry = {"ticker": t, "name": info["name"], "cap": info["cap"], "sector": info["sector"],
             "industry": info["industry"], "checked": date.today().isoformat()}
    if len(filings) < 2:
        return {**entry, "status": f"skipped: {len(filings)} 10-K on EDGAR"}
    new, old = filings[0], filings[1]
    rows = lp.compare_filings(t, new, old, ITEMS, cache)
    save_fingerprints(t, str(new.accession_no), cache.section(new, "1A"))
    flags = []
    for r in rows:
        r.flags = lp.find_flags(r)
        flags += r.flags
    main = rows[0]
    return {**entry, "status": "ok", "accession": str(new.accession_no), "filed": str(new.filing_date),
            "prior_filed": str(old.filing_date), "cosine": main.cosine, "jaccard": main.jaccard,
            "changed_pct": main.changed_pct, "note": "; ".join(r.note for r in rows if r.note),
            "score": lp.score_flags(flags), "flags": flag_dicts(flags)}


def needs_scan(old: dict | None) -> bool:
    if not old:
        return True
    if old.get("status", "").startswith(("skipped", "error")):
        return days_since(old.get("checked")) >= RECHECK_SKIPPED_DAYS
    return False  # an ok entry is re-read only if EDGAR shows a newer 10-K (checked in the loop)


def tenk_pass(universe: list[dict], state: dict, limit: int | None) -> int:
    cache = lp.SectionCache()
    read = 0
    for i, info in enumerate(universe, 1):
        t = info["ticker"]
        old = state.get(t)
        try:
            if not needs_scan(old):
                if old.get("status") != "ok":
                    continue  # skipped or errored recently: recheck in RECHECK_SKIPPED_DAYS
                latest = lp.latest_10ks(t, 1)
                if latest and str(latest[0].accession_no) == old.get("accession"):
                    old.update({"cap": info["cap"] or old.get("cap"), "checked": date.today().isoformat()})
                    continue  # nothing new since last time
            if limit is not None and read >= limit:
                break
            print(f"[10-K {i}/{len(universe)}] {t}", file=sys.stderr, flush=True)
            q = (old or {}).get("q")
            watch(t, "10-K")
            state[t] = scan_one(info, cache)
            if q:
                state[t]["q"] = q  # keep the last 10-Q result; the 10-Q pass decides if it's stale
            read += 1
        except Exception as exc:
            state[t] = {"ticker": t, "name": info["name"], "status": f"error: {type(exc).__name__}",
                        "checked": date.today().isoformat()}
        finally:
            unwatch()
            cache.clear()
        if read and read % 10 == 0:
            save_state(state)  # crash-safe: a stopped run resumes here
    save_state(state)
    return read


# ---------------------------------------------------------------- 10-Q pass

def latest_10q(ticker: str):
    from edgar import Company
    filings = Company(ticker).get_filings(form="10-Q", amendments=False)
    if not filings:
        return None
    f = filings.latest(1)
    if f is not None and hasattr(f, "get_filing_at"):
        f = f[0] if len(f) else None
    return f


def scan_10q(e: dict, cache: lp.SectionCache, qf=None) -> dict:
    """New risk-factor sentences in the latest 10-Q compared with the latest 10-K."""
    t = e["ticker"]
    qf = qf or latest_10q(t)
    if qf is None:
        return {"status": "no 10-Q", "checked": date.today().isoformat()}
    q = {"accession": str(qf.accession_no), "filed": str(qf.filing_date), "checked": date.today().isoformat()}
    if q["filed"] <= e["filed"]:
        return {**q, "status": "10-K is newer"}
    report = qf.obj()
    rf = report.get("Part II, Item 1A") if report is not None else None
    words = len(rf.split()) if rf else 0
    if not rf or (words < Q_SHORT_WORDS and NO_CHANGE_RE.search(rf) and not EXCEPT_RE.search(rf)):
        return {**q, "status": "no change", "new_count": 0, "score": 0, "flags": []}
    keys = load_fingerprints(t, e["accession"])
    if keys is None:  # 10-K read by an older version: read its risk factors once
        k = lp.latest_10ks(t, 1)
        if not k or str(k[0].accession_no) != e["accession"]:
            return {**q, "status": "10-K changed, rescan next run"}
        keys = save_fingerprints(t, e["accession"], cache.section(k[0], "1A"))
    new_sents = [s for s in lp.clean_sentences(rf) if fingerprint([s]).pop() not in keys]
    fake = lp.Comparison(t, "10-Q 1A", q["filed"], e["filed"], q["accession"], e["accession"], added=new_sents)
    flags = lp.find_flags(fake)
    for f in flags:
        f.kind = "10-Q new"
    return {**q, "status": "updates" if new_sents else "no change", "new_count": len(new_sents),
            "words": words, "score": lp.score_flags(flags), "flags": flag_dicts(flags, 10),
            "sample": [lp.clip(s, 300) for s in new_sents[:5]]}


def tenq_pass(state: dict, limit: int | None) -> int:
    cache = lp.SectionCache()
    read = 0
    todo = [e for e in state.values() if e.get("status") == "ok"]
    for i, e in enumerate(todo, 1):
        old_q = e.get("q") or {}
        if (old_q.get("status") == "no 10-Q" or old_q.get("status", "").startswith(("skipped", "error"))) \
                and days_since(old_q.get("checked")) < RECHECK_SKIPPED_DAYS:
            continue
        try:
            if limit is not None and read >= limit:
                break
            qf = latest_10q(e["ticker"])
            same_10k = old_q.get("tenk") == e.get("accession")
            if qf is not None and str(qf.accession_no) == old_q.get("accession") and same_10k:
                continue  # same 10-Q and same 10-K as last time
            print(f"[10-Q {i}/{len(todo)}] {e['ticker']}", file=sys.stderr, flush=True)
            watch(e["ticker"], "10-Q")
            e["q"] = scan_10q(e, cache, qf) if qf is not None else {"status": "no 10-Q",
                                                                    "checked": date.today().isoformat()}
            e["q"]["tenk"] = e.get("accession")
            read += 1
        except Exception as exc:
            e["q"] = {"status": f"error: {type(exc).__name__}", "checked": date.today().isoformat()}
        finally:
            unwatch()
            cache.clear()
        if read and read % 10 == 0:
            save_state(state)
    save_state(state)
    return read


# ---------------------------------------------------------------- prices, lists, journal

def last_close(ticker: str) -> float:
    data = lp.http_json(f"https://query1.finance.yahoo.com/v8/finance/chart/{ticker}",
                        {"range": "5d", "interval": "1d"})
    closes = [c for c in data["chart"]["result"][0]["indicators"]["quote"][0]["close"] if c]
    return round(closes[-1], 4)


def refresh_prices(state: dict, bench: str, fetch=None) -> None:
    fetch = fetch or lp.price_change
    bench_cache: dict[str, float | None] = {}
    todo = [e for e in state.values() if e.get("status") == "ok" and (e.get("score") or 0) >= PRICE_MIN_SCORE
            and days_since(e.get("filed")) <= SIGNAL_WINDOW_DAYS]
    print(f"Checking prices for {len(todo)} filings with red flags ...", file=sys.stderr, flush=True)
    for e in todo:
        try:
            e["price_pct"] = fetch(e["ticker"], e["filed"])
            if e["filed"] not in bench_cache:
                bench_cache[e["filed"]] = fetch(bench, e["filed"])
            e["bench_pct"] = bench_cache[e["filed"]]
            e.pop("price_error", None)
        except Exception as exc:
            e["price_pct"] = e["bench_pct"] = None
            e["price_error"] = f"{type(exc).__name__}: {lp.clip(str(exc), 80)}"
        time.sleep(0.2)


def watch_list(state: dict, min_score: int) -> list[dict]:
    out = [e for e in state.values() if e.get("status") == "ok" and (e.get("score") or 0) >= min_score
           and e.get("price_pct") is not None and e.get("bench_pct") is not None
           and e["price_pct"] > e["bench_pct"] and days_since(e.get("filed")) <= SIGNAL_WINDOW_DAYS]
    return sorted(out, key=lambda e: (days_since(e["filed"]) > 90, -e["score"]))  # fresh ones first


def buy_list(state: dict) -> list[dict]:
    ok = [e for e in state.values() if e.get("status") == "ok" and e.get("cosine") is not None]
    if not ok:
        return []
    cut = sorted((e["cosine"] for e in ok), reverse=True)[max(0, int(len(ok) * BUY_TOP_SHARE) - 1)]
    out = []
    for e in ok:
        serious = any(f["weight"] >= 3 for f in e.get("flags", []))
        recent = days_since(e.get("filed")) <= SIGNAL_WINDOW_DAYS
        quiet = e["cosine"] >= cut and (e.get("score") or 0) <= 0
        risks_gone = (e.get("score") or 0) <= BUY_RISKS_GONE
        if recent and not serious and (quiet or risks_gone):
            out.append(e)
    return sorted(out, key=lambda e: (days_since(e["filed"]) > 90, e.get("score") or 0, -e["cosine"]))


def q_alerts(state: dict) -> list[dict]:
    out = [e for e in state.values() if e.get("status") == "ok" and (e.get("q") or {}).get("status") == "updates"
           and days_since(e["q"].get("filed")) <= SIGNAL_WINDOW_DAYS]
    return sorted(out, key=lambda e: (-(e["q"].get("score") or 0), -(e["q"].get("new_count") or 0)))


JOURNAL_COLS = ["added", "list", "ticker", "filed", "score", "price_at_add", "bench_at_add", "updated",
                "price_now", "bench_now", "return_pct", "bench_return_pct", "excess_pts",
                "excess_3m", "excess_6m", "excess_12m"]


def update_journal(lists: dict[str, list[dict]], bench: str, min_q_score: int, close=None) -> list[dict]:
    """Logs every pick the day it appears, then tracks it against the benchmark."""
    close = close or last_close
    rows = []
    if JOURNAL_FILE.exists():
        with open(JOURNAL_FILE, newline="", encoding="utf-8") as f:
            rows = list(csv.DictReader(f))
    have = {(r["list"], r["ticker"], r["filed"]) for r in rows}
    prices: dict[str, float | None] = {}

    def px(t):
        if t not in prices:
            try:
                prices[t] = close(t)
            except Exception:
                prices[t] = None
            time.sleep(0.15)
        return prices[t]

    today = date.today().isoformat()
    for name, items in lists.items():
        for e in items:
            filed = e["q"]["filed"] if name == "10Q" else e["filed"]
            score = e["q"].get("score") if name == "10Q" else e.get("score")
            if name == "10Q" and (score or 0) < min_q_score:
                continue
            if (name, e["ticker"], filed) in have or px(e["ticker"]) is None or px(bench) is None:
                continue
            rows.append({"added": today, "list": name, "ticker": e["ticker"], "filed": filed, "score": score,
                         "price_at_add": px(e["ticker"]), "bench_at_add": px(bench)})
            have.add((name, e["ticker"], filed))
    for r in rows:
        p, b = px(r["ticker"]), px(bench)
        if p is None or b is None:
            continue
        ret = 100 * (p / float(r["price_at_add"]) - 1)
        bret = 100 * (b / float(r["bench_at_add"]) - 1)
        r.update({"updated": today, "price_now": p, "bench_now": b, "return_pct": round(ret, 1),
                  "bench_return_pct": round(bret, 1), "excess_pts": round(ret - bret, 1)})
        age = days_since(r["added"])
        for col, days in (("excess_3m", 91), ("excess_6m", 182), ("excess_12m", 365)):
            if age >= days and not r.get(col):
                r[col] = round(ret - bret, 1)  # frozen the first run after the milestone
    with open(JOURNAL_FILE, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=JOURNAL_COLS, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)
    return rows


PICK_COLS = ["added", "side", "ticker", "note", "price_at_add", "bench_at_add", "updated", "price_now", "bench_now",
             "return_pct", "bench_return_pct", "result_pts"]


def update_picks(bench: str, close=None) -> list[dict]:
    """Tracks picks.csv. Blank add prices get today's close. result_pts > 0 means the pick worked:
    BUY = stock return minus benchmark, SHORT = benchmark minus stock return."""
    if not PICKS_FILE.exists():
        return []
    close = close or last_close
    with open(PICKS_FILE, newline="", encoding="utf-8-sig") as f:
        rows = [r for r in csv.DictReader(f) if (r.get("ticker") or "").strip()]
    cache: dict[str, float | None] = {}

    def px(t):
        if t not in cache:
            try:
                cache[t] = close(t)
            except Exception:
                cache[t] = None
            time.sleep(0.15)
        return cache[t]

    today = date.today().isoformat()
    for r in rows:
        r["ticker"], r["side"] = r["ticker"].strip().upper(), (r.get("side") or "BUY").strip().upper()
        p, b = px(r["ticker"]), px(bench)
        if p is None or b is None:
            continue
        if not r.get("price_at_add"):
            r.update({"added": r.get("added") or today, "price_at_add": p, "bench_at_add": b})
        ret = 100 * (p / float(r["price_at_add"]) - 1)
        bret = 100 * (b / float(r["bench_at_add"]) - 1)
        res = bret - ret if r["side"] == "SHORT" else ret - bret
        r.update({"updated": today, "price_now": p, "bench_now": b, "return_pct": round(ret, 1),
                  "bench_return_pct": round(bret, 1), "result_pts": round(res, 1)})
    with open(PICKS_FILE, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=PICK_COLS, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)
    return rows


def journal_summary(rows: list[dict]) -> list[list]:
    out = []
    for name in ("WATCH", "BUY", "10Q"):
        rs = [r for r in rows if r["list"] == name]
        if not rs:
            continue
        row = [name, len(rs)]
        for col in ("excess_pts", "excess_3m", "excess_6m", "excess_12m"):
            vals = [float(r[col]) for r in rs if r.get(col) not in (None, "")]
            row += [round(sum(vals) / len(vals), 1) if vals else None, len(vals)]
        beat = [float(r["excess_pts"]) > 0 for r in rs if r.get("excess_pts") not in (None, "")]
        row.append(f"{100 * sum(beat) / len(beat):.0f}%" if beat else None)
        out.append(row)
    return out


# ---------------------------------------------------------------- Excel

def write_excel(state: dict, lists: dict, journal: list[dict], path: Path, min_score: int, bench: str,
                picks: list[dict] | None = None) -> Path:
    from openpyxl import Workbook
    from openpyxl.formatting.rule import ColorScaleRule
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    def style_header(ws, row):
        for c in ws[row]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="1F3864")
            c.alignment = Alignment(wrap_text=True, vertical="center")

    def finish(ws, header_row, widths, score_col=None):
        ws.freeze_panes = ws.cell(row=header_row + 1, column=2)
        last_col = get_column_letter(ws.max_column)
        ws.auto_filter.ref = f"A{header_row}:{last_col}{max(header_row, ws.max_row)}"
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        if score_col and ws.max_row > header_row:
            ws.conditional_formatting.add(f"{score_col}{header_row + 1}:{score_col}{ws.max_row}", ColorScaleRule(
                start_type="num", start_value=-6, start_color="63BE7B", mid_type="num", mid_value=0,
                mid_color="FFFFFF", end_type="num", end_value=12, end_color="F8696B"))

    head = ["Ticker", "Company", "Sector", "Market cap ($B)", "10-K filed", "Days ago", "Red-flag score",
            "Cosine 1A", "Changed % 1A", "Price since filing %", f"{bench} same period %", "Beat by (pts)",
            "Top flags", "Note"]
    widths = [8, 32, 18, 10, 11, 8, 10, 9, 10, 12, 12, 10, 40, 30]

    def row_for(e):
        p, b = e.get("price_pct"), e.get("bench_pct")
        cats = []
        for f in e.get("flags", []):
            label = f["category"] if f["weight"] > 0 else f"{f['category']} (good)"
            if label not in cats:
                cats.append(label)
        return [e["ticker"], e.get("name", ""), e.get("sector", ""),
                round(e["cap"] / 1e9, 2) if e.get("cap") else None, e["filed"], days_since(e["filed"]),
                e.get("score"), e.get("cosine"), e.get("changed_pct"), p, b,
                round(p - b, 1) if p is not None and b is not None else None, ", ".join(cats[:4]), e.get("note", "")]

    def company_sheet(ws, rows, note):
        ws.append([note])
        ws["A1"].font = Font(italic=True, color="666666")
        ws.append(head)
        style_header(ws, 2)
        for e in rows:
            ws.append(row_for(e))
        finish(ws, 2, widths, "G")

    today = date.today().isoformat()
    wb = Workbook()
    ws = wb.active
    ws.title = "WATCH"
    company_sheet(ws, lists["WATCH"], f"Red-flag score >= {min_score}, 10-K from the last 12 months, and the stock "
                  f"beat {bench} since. Use it to avoid or sell, not to short (rising stocks tend to keep rising). "
                  f"Fresh filings (< 90 days) first. Updated {today}.")
    company_sheet(wb.create_sheet("BUY"), lists["BUY"],
                  f"10-K from the last 12 months that barely changed (top {int(BUY_TOP_SHARE * 100)}% most similar) "
                  f"or whose risks went away (score <= {BUY_RISKS_GONE}), with no serious red flag. "
                  "Fresh filings first. Candidates to research, not buy orders.")

    qs = wb.create_sheet("10-Q alerts")
    qs.append(["Latest 10-Q added risk-factor sentences that are not in the 10-K. Most 10-Qs say "
               "'no material changes', so these stand out. Highest red-flag score first."])
    qs["A1"].font = Font(italic=True, color="666666")
    qs.append(["Ticker", "Company", "10-Q filed", "Days ago", "New risk sentences", "Red-flag score (new)",
               "Top flags", "First new sentence"])
    style_header(qs, 2)
    for e in lists["10Q"]:
        q = e["q"]
        cats = list(dict.fromkeys(f["category"] for f in q.get("flags", []) if f["weight"] > 0))
        qs.append([e["ticker"], e.get("name", ""), q["filed"], days_since(q["filed"]), q.get("new_count"),
                   q.get("score"), ", ".join(cats[:4]), (q.get("sample") or [""])[0]])
    finish(qs, 2, [8, 30, 11, 8, 10, 10, 30, 100], "F")

    ok = sorted((e for e in state.values() if e.get("status") == "ok"),
                key=lambda e: (-(e.get("score") or 0), e["ticker"]))
    company_sheet(wb.create_sheet("All"), ok, f"{len(ok)} companies with two 10-Ks, highest red-flag score first. "
                                               "Negative score = risks went away.")

    ev = wb.create_sheet("Evidence")
    ev.append(["Ticker", "Filed", "Category", "Weight", "Item", "Kind", "Sentence"])
    style_header(ev, 1)
    shown = {e["ticker"] for v in lists.values() for e in v}
    for e in ok:
        if (e.get("score") or 0) >= PRICE_MIN_SCORE or e["ticker"] in shown:
            for f in e.get("flags", []):
                ev.append([e["ticker"], e["filed"], f["category"], f["weight"], f["item"], f["kind"], f["text"]])
        for f in (e.get("q") or {}).get("flags", []):
            ev.append([e["ticker"], e["q"]["filed"], f["category"], f["weight"], "10-Q", f["kind"], f["text"]])
    finish(ev, 1, [8, 11, 18, 8, 7, 9, 120])

    jn = wb.create_sheet("Journal")
    jn.append(["How each list did since the day it was logged, vs " + bench + ". WATCH should come out negative, "
               "BUY positive. Give it months before trusting the numbers."])
    jn["A1"].font = Font(italic=True, color="666666")
    jn.append(["List", "Picks", "Avg excess now (pts)", "n", "Avg excess at 3 months", "n",
               "Avg excess at 6 months", "n", "Avg excess at 12 months", "n", "% beating " + bench])
    style_header(jn, 2)
    for r in journal_summary(journal):
        jn.append(r)
    jn.append([])
    start = jn.max_row + 1
    jn.append(JOURNAL_COLS)
    style_header(jn, start)
    for r in sorted(journal, key=lambda r: r["added"], reverse=True):
        jn.append([r.get(c) for c in JOURNAL_COLS])
    for i, w in enumerate([11, 8, 8, 11, 7, 11, 11, 11, 11, 11, 10, 10, 10, 10, 10, 10], 1):
        jn.column_dimensions[get_column_letter(i)].width = w

    pk = wb.create_sheet("My picks", 0)
    pk.append([f"Your picks from picks.csv. Result > 0 = the pick worked (BUY: beat {bench}; SHORT: did worse "
               f"than {bench}). Edit picks.csv to add or remove picks."])
    pk["A1"].font = Font(italic=True, color="666666")
    pk.append(["Side", "Picks", "Avg result (pts)", "% that worked"])
    style_header(pk, 2)
    for side in ("BUY", "SHORT"):
        rs = [r for r in (picks or []) if r.get("side") == side and r.get("result_pts") not in (None, "")]
        if rs:
            vals = [float(r["result_pts"]) for r in rs]
            pk.append([side, len(rs), round(sum(vals) / len(vals), 1), f"{100 * sum(v > 0 for v in vals) / len(vals):.0f}%"])
    pk.append([])
    start = pk.max_row + 1
    pk.append(PICK_COLS)
    style_header(pk, start)
    for r in picks or []:
        pk.append([r.get(c) for c in PICK_COLS])
    for i, w in enumerate([11, 7, 8, 40, 11, 11, 11, 11, 11, 10, 10, 10], 1):
        pk.column_dimensions[get_column_letter(i)].width = w

    sk = wb.create_sheet("Skipped")
    sk.append(["Ticker", "Company", "Why", "Checked"])
    style_header(sk, 1)
    for e in sorted((e for e in state.values() if e.get("status", "ok") != "ok"), key=lambda e: e["ticker"]):
        sk.append([e["ticker"], e.get("name", ""), e.get("status", ""), e.get("checked", "")])

    try:
        wb.save(path)
    except PermissionError:  # the file is open in Excel
        path = path.with_name(f"{path.stem}_{datetime.now():%Y%m%d_%H%M}{path.suffix}")
        wb.save(path)
        print(f"hunt.xlsx was open in Excel, so I saved {path.name} instead.", file=sys.stderr)
    return path


# ---------------------------------------------------------------- main

def main(argv=None) -> int:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(errors="replace")
        except (AttributeError, ValueError):
            pass
    p = argparse.ArgumentParser(description="Scan a market-cap range with lazy_prices.py and write hunt.xlsx")
    p.add_argument("--min-cap", type=float, default=0.5, help="in $ billions (default 0.5)")
    p.add_argument("--max-cap", type=float, default=10.0, help="in $ billions (default 10)")
    p.add_argument("--tickers-file", help="use this ticker list instead of downloading the market list")
    p.add_argument("--limit", type=int, help="read at most this many new filings per pass (for testing)")
    p.add_argument("--no-10q", action="store_true", help="skip the 10-Q pass")
    p.add_argument("--bench", default="IWM", help="benchmark ETF (default IWM)")
    p.add_argument("--min-score", type=int, default=lp.DEFAULT_MIN_SCORE)
    p.add_argument("--out", default=str(HERE / "hunt.xlsx"))
    p.add_argument("--identity", help="'Your Name you@email.com' (or set EDGAR_IDENTITY)")
    p.add_argument("--report-only", action="store_true",
                   help="build hunt_preview.xlsx from what is already saved, without scanning (safe while a scan runs)")
    args = p.parse_args(argv)
    bench = args.bench.upper()

    if args.report_only:
        state = load_state()  # read-only: nothing is saved, so a running scan is not disturbed
        refresh_prices(state, bench)
        lists = {"WATCH": watch_list(state, args.min_score), "BUY": buy_list(state), "10Q": q_alerts(state)}
        journal = []
        if JOURNAL_FILE.exists():
            with open(JOURNAL_FILE, newline="", encoding="utf-8") as f:
                journal = list(csv.DictReader(f))
        out_path = Path(args.out).with_name("hunt_preview.xlsx") if args.out == str(HERE / "hunt.xlsx") else Path(args.out)
        out = write_excel(state, lists, journal, out_path, args.min_score, bench, update_picks(bench))
        print(f"Wrote {out}: {len(lists['WATCH'])} WATCH, {len(lists['BUY'])} BUY, {len(lists['10Q'])} 10-Q alerts, "
              f"{sum(e.get('status') == 'ok' for e in state.values())} companies so far.")
        return 0

    lp.require_identity(args.identity)
    if args.tickers_file:
        universe = file_universe(Path(args.tickers_file))
    else:
        try:
            universe = nasdaq_universe(args.min_cap * 1e9, args.max_cap * 1e9)
        except Exception as exc:
            fallback = HERE / "smallcaps_2B.txt"
            print(f"Could not download the market list ({type(exc).__name__}); using {fallback.name}", file=sys.stderr)
            universe = file_universe(fallback)
    print(f"{len(universe)} stocks in range.", file=sys.stderr, flush=True)

    state = load_state()
    global WATCHDOG
    WATCHDOG = Watchdog(state)
    started = time.time()
    n_k = tenk_pass(universe, state, args.limit)
    n_q = 0 if args.no_10q else tenq_pass(state, args.limit)
    print(f"Read {n_k} new 10-Ks and {n_q} new 10-Qs in {(time.time() - started) / 60:.0f} min.", file=sys.stderr)

    refresh_prices(state, bench)
    save_state(state)
    lists = {"WATCH": watch_list(state, args.min_score), "BUY": buy_list(state), "10Q": q_alerts(state)}
    journal = update_journal(lists, bench, args.min_score)
    out = write_excel(state, lists, journal, Path(args.out), args.min_score, bench, update_picks(bench))
    print(f"Wrote {out}: {len(lists['WATCH'])} WATCH, {len(lists['BUY'])} BUY, {len(lists['10Q'])} 10-Q alerts, "
          f"{len(journal)} picks in the journal.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
