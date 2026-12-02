#!/usr/bin/env python3
"""
lazy_prices.py: compare a company's 10-K sections with last year's (the "Lazy Prices" signal).

Idea from Cohen, Malloy & Nguyen (2020), "Lazy Prices", Journal of Finance 75(3):
companies whose 10-K text barely changes ("non-changers") tended to beat companies
that rewrote a lot ("changers"), and the market was slow to notice.

Setup (once):
    pip install "edgartools>=6.4,<7"

The SEC asks every script to identify itself with a name and an email:
    Windows (cmd):         set EDGAR_IDENTITY=Your Name your@email.com
    Windows (PowerShell):  $env:EDGAR_IDENTITY="Your Name your@email.com"
    macOS / Linux:         export EDGAR_IDENTITY="Your Name your@email.com"

Examples:
    python lazy_prices.py MU                        latest 10-K vs the previous one
    python lazy_prices.py MU --years 5              5 year-over-year comparisons
    python lazy_prices.py MU NVDA AAOI CIEN         several tickers, ranked at the end
    python lazy_prices.py --scan watchlist.txt --csv scores.csv --json changes.json
    python lazy_prices.py --local old.html new.html two 10-K files saved on disk
    python lazy_prices.py MU --analyze              plus an AI analyst read of what changed
    python lazy_prices.py --scan watchlist.txt --hunt   hidden bad news + price up, ranked

--analyze needs:  python -m pip install anthropic
and your key:     setx ANTHROPIC_API_KEY "sk-ant-..."   (then open a new window)

Research tool, not financial advice.
"""
from __future__ import annotations

import argparse
import csv
import json
import os
import re
import sys
import unicodedata
from collections import Counter
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from math import sqrt
from pathlib import Path

DEFAULT_ITEMS = ["1A", "3", "7", "7A"]  # Risk Factors, Legal Proceedings, MD&A, Market Risk
MIN_SENTENCE_WORDS = 6        # shorter fragments are headings, page numbers, etc.
MAX_NUMERIC_SHARE = 0.4       # "sentences" that are mostly numbers are table rows
EDIT_THRESHOLD = 0.7          # word-overlap ratio at which a sentence counts as "edited", not new
TINY_SECTION_WORDS = 150      # usually "See Note 12" or incorporated by reference
MAX_FUZZY_PAIRS = 3_000_000   # skip fuzzy matching past this many pairs (huge rewrites)

WORD_RE = re.compile(r"[a-z]+(?:'[a-z]+)*|\d+(?:[.,]\d+)*")
SPLIT_RE = re.compile(r"\n+|(?<=[.!?])\s+(?=[\"'“(\[]?[A-Z•])")
BULLET_RE = re.compile(r"^[\s•◦▪·*\-–—]+")


# ---------------------------------------------------------------- text basics

def normalize(text: str) -> str:
    text = unicodedata.normalize("NFKC", text or "")
    return text.replace("’", "'").replace("‘", "'").lower()


def tokens(text: str) -> list[str]:
    """Lowercase words. Every number becomes '#', so a new year or amount isn't a 'change'."""
    return ["#" if t[0].isdigit() else t for t in WORD_RE.findall(normalize(text))]


def clean_sentences(text: str | None) -> list[str]:
    """Split a section into sentences, dropping headings, page numbers and table rows."""
    out = []
    for raw in SPLIT_RE.split(text or ""):
        sent = BULLET_RE.sub("", " ".join(raw.split()))
        toks = tokens(sent)
        if len(toks) < MIN_SENTENCE_WORDS:
            continue
        if sum(t == "#" for t in toks) / len(toks) > MAX_NUMERIC_SHARE:
            continue
        out.append(sent)
    return out


# ---------------------------------------------------------------- similarity

def cosine(a: Counter, b: Counter) -> float:
    """sum(a_i * b_i) / (sqrt(sum a_i^2) * sqrt(sum b_i^2)) over word counts."""
    if not a or not b:
        return 0.0
    dot = sum(n * b[w] for w, n in a.items() if w in b)
    return dot / (sqrt(sum(n * n for n in a.values())) * sqrt(sum(n * n for n in b.values())))


def jaccard(a: set, b: set) -> float:
    """|A and B| / |A or B| over sets of distinct words."""
    union = a | b
    return len(a & b) / len(union) if union else 0.0


@dataclass
class Diff:
    added: list[str]
    removed: list[str]
    edited: list[tuple[str, str, float]]  # (old sentence, new sentence, overlap ratio)
    n_new: int = 0                        # distinct sentences in the new section
    fuzzy_skipped: bool = False


def diff_sentences(old: list[str], new: list[str]) -> Diff:
    """Exact matches first; leftovers are paired up as 'edited' if they mostly overlap."""
    old_keys = {" ".join(tokens(s)): s for s in old}  # dicts keep order and drop duplicates
    new_keys = {" ".join(tokens(s)): s for s in new}
    only_new = [(k, s) for k, s in new_keys.items() if k not in old_keys]
    only_old = [(k, s) for k, s in old_keys.items() if k not in new_keys]
    if len(only_new) * len(only_old) > MAX_FUZZY_PAIRS:
        return Diff([s for _, s in only_new], [s for _, s in only_old], [], len(new_keys), fuzzy_skipped=True)

    old_tokens = [k.split() for k, _ in only_old]
    used: set[int] = set()
    added, edited = [], []
    matcher = SequenceMatcher(None, autojunk=False)
    for key, sent in only_new:
        matcher.set_seq2(key.split())  # seq2 is cached, so compare it against every old sentence
        best_ratio, best_j = 0.0, -1
        for j, otoks in enumerate(old_tokens):
            if j in used:
                continue
            matcher.set_seq1(otoks)
            if matcher.real_quick_ratio() < EDIT_THRESHOLD or matcher.quick_ratio() < EDIT_THRESHOLD:
                continue
            ratio = matcher.ratio()
            if ratio > best_ratio:
                best_ratio, best_j = ratio, j
        if best_j >= 0 and best_ratio >= EDIT_THRESHOLD:
            used.add(best_j)
            edited.append((only_old[best_j][1], sent, round(best_ratio, 3)))
        else:
            added.append(sent)
    removed = [s for j, (_, s) in enumerate(only_old) if j not in used]
    return Diff(added, removed, edited, len(new_keys))


@dataclass
class Comparison:
    ticker: str
    item: str
    filed: str
    prior_filed: str
    accession: str
    prior_accession: str
    cosine: float | None = None
    jaccard: float | None = None
    changed_pct: float | None = None  # share of this year's sentences that are new or edited
    words_prior: int = 0
    words_now: int = 0
    added: list[str] = field(default_factory=list)
    removed: list[str] = field(default_factory=list)
    edited: list[tuple[str, str, float]] = field(default_factory=list)
    note: str = ""
    analysis: dict | None = None  # filled by --analyze
    flags: list = field(default_factory=list)  # filled by --flags / --hunt
    flag_score: int = 0
    price_pct: float | None = None  # % change since the day before filing (--prices / --hunt)
    bench_pct: float | None = None  # same period, benchmark ETF


def compare_sections(cmp: Comparison, old_text: str | None, new_text: str | None) -> Comparison:
    if not old_text or not new_text:
        cmp.note = "section missing in " + ("both filings" if not old_text and not new_text
                                            else "the prior filing" if not old_text else "the new filing")
        return cmp
    old_s, new_s = clean_sentences(old_text), clean_sentences(new_text)
    old_t = [t for s in old_s for t in tokens(s)]
    new_t = [t for s in new_s for t in tokens(s)]
    cmp.words_prior, cmp.words_now = len(old_t), len(new_t)
    cmp.cosine = round(cosine(Counter(old_t), Counter(new_t)), 4)
    cmp.jaccard = round(jaccard(set(old_t), set(new_t)), 4)
    diff = diff_sentences(old_s, new_s)
    cmp.added, cmp.removed, cmp.edited = diff.added, diff.removed, diff.edited
    if diff.n_new:
        cmp.changed_pct = round(100 * (len(diff.added) + len(diff.edited)) / diff.n_new, 1)
    notes = []
    if min(cmp.words_prior, cmp.words_now) < TINY_SECTION_WORDS:
        notes.append("tiny section (often 'see Note X' or incorporated by reference)")
    if diff.fuzzy_skipped:
        notes.append("huge rewrite: edit matching skipped")
    cmp.note = "; ".join(notes)
    return cmp


# ---------------------------------------------------------------- getting filings

class LocalFiling:
    """Lets edgartools parse a 10-K saved on disk, without any network call."""

    def __init__(self, path: str):
        self.path = Path(path)
        self._html = self.path.read_text(encoding="utf-8", errors="replace")
        self.form = "10-K"
        self.filing_date = self.path.stem
        self.company = self.path.stem
        self.accession_no = self.path.name
        self.cik = 0

    def html(self) -> str:
        return self._html

    def obj(self):
        from edgar.company_reports import TenK
        return TenK(self)


class PlainTextFiling(LocalFiling):
    """A .txt file: compared as one block of text."""

    def obj(self):
        return None


class SectionCache:
    """Parses each filing once and hands out section texts."""

    def __init__(self):
        self._reports = {}

    def clear(self) -> None:
        self._reports.clear()

    def section(self, filing, item: str) -> str | None:
        if isinstance(filing, PlainTextFiling):
            return filing.html()
        key = filing.accession_no
        if key not in self._reports:
            print(f"  parsing 10-K filed {filing.filing_date} ...", file=sys.stderr, flush=True)
            self._reports[key] = filing.obj()
        report = self._reports[key]
        if report is None:
            return None
        if item == "full":
            return report.document.text()
        return report.get(f"Item {item}")


def require_identity(identity: str | None) -> None:
    identity = identity or os.environ.get("EDGAR_IDENTITY")
    if not identity or "@" not in identity:
        sys.exit("The SEC requires scripts to identify themselves.\n"
                 "Set EDGAR_IDENTITY to 'Your Name your@email.com' (see the top of this file)\n"
                 "or pass --identity \"Your Name your@email.com\".")
    from edgar import set_identity
    set_identity(identity)


def latest_10ks(ticker: str, count: int) -> list:
    """The company's most recent `count` original 10-Ks (no amendments), newest first."""
    from edgar import Company
    filings = Company(ticker).get_filings(form="10-K", amendments=False)
    if not filings:
        return []
    picked = filings.latest(count)
    if picked is None:
        return []
    picked = [picked[i] for i in range(len(picked))] if hasattr(picked, "get_filing_at") else [picked]
    return sorted(picked, key=lambda f: str(f.filing_date), reverse=True)


# ---------------------------------------------------------------- output

def clip(text: str, n: int = 240) -> str:
    return text if len(text) <= n else text[: n - 3] + "..."


def inline_diff(old: str, new: str) -> str:
    """Word-level diff: [-removed words-] {+added words+}."""
    a, b = old.split(), new.split()
    parts = []
    for op, i1, i2, j1, j2 in SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
        if op == "equal":
            same = a[i1:i2]
            parts.append(" ".join(same if len(same) <= 12 else same[:5] + ["..."] + same[-5:]))
        if op in ("delete", "replace"):
            parts.append("[-" + " ".join(a[i1:i2]) + "-]")
        if op in ("insert", "replace"):
            parts.append("{+" + " ".join(b[j1:j2]) + "+}")
    return " ".join(parts)


def fmt(x: float | None) -> str:
    return "   n/a" if x is None else f"{x:6.3f}"


def print_pair(rows: list[Comparison], show: int, with_sentences: bool) -> None:
    r0 = rows[0]
    print(f"\n{r0.ticker}: 10-K filed {r0.filed} vs {r0.prior_filed}")
    print(f"  {'item':<5} {'cosine':>6} {'jaccard':>7} {'changed':>7}   {'words prior -> now':<20} "
          f"{'added':>5} {'removed':>7} {'edited':>6}")
    for r in rows:
        words = f"{r.words_prior:,} -> {r.words_now:,}"
        changed = "n/a" if r.changed_pct is None else f"{r.changed_pct:.1f}%"
        print(f"  {r.item:<5} {fmt(r.cosine)} {fmt(r.jaccard):>7} {changed:>7}   {words:<20} "
              f"{len(r.added):>5} {len(r.removed):>7} {len(r.edited):>6}  {r.note}")
    print("  (changed = share of this year's sentences that are new or edited)")
    if not with_sentences or show <= 0:
        return
    main = next((r for r in rows if r.cosine is not None), None)
    if main is None:
        return
    for label, sign, items in (("New", "+", main.added), ("Gone", "-", main.removed)):
        if items:
            print(f"\n  {label} sentences in Item {main.item} ({len(items)}, first {min(show, len(items))}):")
            for s in items[:show]:
                print(f"   {sign} {clip(s)}")
    if main.edited:
        print(f"\n  Edited sentences in Item {main.item} ({len(main.edited)}, first {min(show, len(main.edited))}):")
        for old, new, _ in main.edited[:show]:
            print(f"   ~ {clip(inline_diff(old, new), 320)}")


def print_ranking(latest: list[Comparison], item: str) -> None:
    ranked = sorted((r for r in latest if r.item == item and r.cosine is not None), key=lambda r: r.cosine)
    if len(ranked) < 2:
        return
    print(f"\nRanking on Item {item} (latest 10-K vs the one before), biggest changers first:")
    for i, r in enumerate(ranked):
        bucket = f"  Q{1 + (5 * i) // len(ranked)}" if len(ranked) >= 5 else ""
        changed = "n/a" if r.changed_pct is None else f"{r.changed_pct:.1f}%"
        print(f"  {i + 1:>3}. {r.ticker:<8} cosine {r.cosine:.3f}  jaccard {r.jaccard:.3f}  "
              f"changed {changed:>6}  filed {r.filed}{bucket}")
    if len(ranked) >= 5:
        print("  Q1 = biggest changers (paper: weakest returns), Q5 = least changed.")


def write_csv(path: str, rows: list[Comparison]) -> None:
    cols = ["ticker", "item", "filed", "prior_filed", "accession", "prior_accession", "cosine", "jaccard",
            "changed_pct", "words_prior", "words_now", "added", "removed", "edited", "flag_score",
            "price_since_filing_pct", "bench_since_filing_pct", "note"]
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(cols)
        for r in rows:
            w.writerow([r.ticker, r.item, r.filed, r.prior_filed, r.accession, r.prior_accession, r.cosine,
                        r.jaccard, r.changed_pct, r.words_prior, r.words_now, len(r.added), len(r.removed),
                        len(r.edited), r.flag_score, r.price_pct, r.bench_pct, r.note])


def write_json(path: str, rows: list[Comparison]) -> None:
    """Changed sentences per filing and item: the input for an LLM labeling step."""
    data = [{
        "ticker": r.ticker, "item": r.item, "filed": r.filed, "prior_filed": r.prior_filed,
        "accession": r.accession, "prior_accession": r.prior_accession,
        "cosine": r.cosine, "jaccard": r.jaccard, "changed_pct": r.changed_pct, "note": r.note,
        "added": r.added, "removed": r.removed,
        "edited": [{"old": o, "new": n, "overlap": x} for o, n, x in r.edited],
        "analysis": r.analysis,
        "flag_score": r.flag_score, "price_since_filing_pct": r.price_pct, "bench_since_filing_pct": r.bench_pct,
        "flags": [{"category": f.category, "weight": f.weight, "kind": f.kind, "item": f.item, "text": f.text}
                  for f in r.flags],
    } for r in rows]
    Path(path).write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")


# ---------------------------------------------------------------- AI analyst (--analyze)

ITEM_NAMES = {"1A": "Risk Factors", "3": "Legal Proceedings", "7": "MD&A",
              "7A": "Market Risk", "full": "the whole filing"}
DEFAULT_MODEL = "claude-sonnet-5-5"
MAX_SENTENCES = 150          # per list sent to the model, to cap cost

ANALYST_PROMPT = """You are a skeptical buy-side equity analyst. Below are the sentences that changed in \
{ticker}'s 10-K section "{section}" between the filing of {prior} and the filing of {now}. \
Research (Cohen, Malloy & Nguyen, "Lazy Prices") finds most 10-K changes carry bad news that the market \
is slow to price, so read closely for new risks, removed reassurances, and softer or firmer wording.

Ignore pure rewording. Judge only what is in the sentences; do not use outside knowledge of what \
happened to the company later.

Reply with ONLY a JSON object, no other text:
{{
  "verdict": "worse" | "better" | "mixed" | "neutral",
  "summary": ["3 short sentences: what is new, what is gone, what it suggests"],
  "key_changes": [
    {{"category": "litigation|customers|supply chain|pricing and demand|debt and liquidity|management|cyber|regulation and trade|labor|accounting|other",
      "direction": "worse" | "better" | "neutral",
      "severity": 1 | 2 | 3,
      "evidence": "a short quote (under 20 words) from the changed sentences",
      "why_it_matters": "one sentence"}}
  ],
  "questions": ["2 or 3 things an analyst should check next"]
}}
List at most 8 key changes, most important first.

NEW SENTENCES:
{added}

REMOVED SENTENCES:
{removed}

EDITED SENTENCES ([-deleted words-] {{+added words+}}):
{edited}
"""


def build_prompt(cmp: Comparison) -> str:
    def block(lines: list[str]) -> str:
        if not lines:
            return "(none)"
        extra = len(lines) - MAX_SENTENCES
        out = "\n".join(f"- {clip(s, 400)}" for s in lines[:MAX_SENTENCES])
        return out + (f"\n(... {extra} more not shown)" if extra > 0 else "")

    return ANALYST_PROMPT.format(
        ticker=cmp.ticker, section=f"Item {cmp.item} ({ITEM_NAMES.get(cmp.item, 'section')})",
        prior=cmp.prior_filed, now=cmp.filed,
        added=block(cmp.added), removed=block(cmp.removed),
        edited=block([inline_diff(o, n) for o, n, _ in cmp.edited]))


def parse_json_reply(text: str) -> dict:
    """Pull the JSON object out of the model's reply, even if it added a code fence."""
    start, end = text.find("{"), text.rfind("}")
    if start < 0 or end <= start:
        raise ValueError("no JSON object in the reply")
    return json.loads(text[start:end + 1])


def make_client():
    try:
        import anthropic
    except ImportError:
        sys.exit("--analyze needs the Anthropic library: python -m pip install anthropic")
    if not os.environ.get("ANTHROPIC_API_KEY"):
        sys.exit("--analyze needs your API key. Run once:  setx ANTHROPIC_API_KEY \"sk-ant-...\"  "
                 "then open a new PowerShell window.")
    return anthropic.Anthropic()


def analyze(cmp: Comparison, client, model: str) -> dict:
    reply = client.messages.create(model=model, max_tokens=2000,
                                   messages=[{"role": "user", "content": build_prompt(cmp)}])
    text = "".join(getattr(b, "text", "") for b in reply.content)
    return parse_json_reply(text)


def print_analysis(cmp: Comparison) -> None:
    a = cmp.analysis or {}
    print(f"\n  Analyst read of Item {cmp.item} ({ITEM_NAMES.get(cmp.item, '')}), by Claude:")
    print(f"  Verdict: {str(a.get('verdict', '?')).upper()}")
    for line in a.get("summary", []):
        print(f"   - {line}")
    changes = a.get("key_changes", [])
    if changes:
        print("  Key changes (severity 3 = most serious):")
        for c in changes:
            print(f"   [{c.get('severity', '?')}] {c.get('category', '?')} ({c.get('direction', '?')}): "
                  f"{c.get('why_it_matters', '')}")
            if c.get("evidence"):
                print(f"       \"{clip(c['evidence'], 200)}\"")
    for q in a.get("questions", []):
        print(f"   ? {q}")
    print("  (AI read of the text changes. Not financial advice; check the filing yourself.)")


def run_analysis(rows: list[Comparison], client, model: str) -> None:
    """Analyze the first item that has changes (normally Item 1A)."""
    target = next((r for r in rows if r.cosine is not None and (r.added or r.removed or r.edited)), None)
    if target is None:
        print("\n  Analyst: nothing changed, nothing to analyze.")
        return
    print(f"  asking Claude about {target.ticker} Item {target.item} ...", file=sys.stderr, flush=True)
    try:
        target.analysis = analyze(target, client, model)
        print_analysis(target)
    except Exception as exc:
        print(f"\n  Analyst skipped ({type(exc).__name__}: {clip(str(exc), 200)})")


# ---------------------------------------------------------------- red-flag detector (--flags / --hunt)
# Small wording changes that often hide bad news. Checked on NEW sentences and on the words
# INSERTED into edited sentences. Weights: 3 = serious, 2 = meaningful, 1 = mild.

BAD_PATTERNS = [
    ("liquidity", 3, r"together with (?:our |the )?existing cash|substantial doubt|going concern|insufficient to fund|"
                     r"(?:may|will|would) not be sufficient|additional sources of liquidity|forbearance|"
                     r"waivers? of (?:the |certain )?(?:financial )?covenants?|not (?:be )?in compliance with "
                     r"(?:certain |the |our )?(?:financial )?covenants?"),
    ("dilution", 2, r"number of authorized shares|authorized shares of (?:our )?common stock from|at[- ]the[- ]market|"
                    r"aggregate offering price|expect to issue additional shares|reverse (?:stock )?split|"
                    r"payable in shares|in the form of shares"),
    ("accounting", 3, r"material weakness|(?<!amended and )\brestate(?:d|ment)s?\b(?! (?:certificate|bylaws|articles|"
                      r"charter|agreement|credit|indenture|loan))|non-reliance|should no longer be relied upon|"
                      r"(?:resign|dismiss|chang)\w* .{0,40}(?:independent registered public accounting firm|auditor)|"
                      r"wells notice|subpoena|formal order of investigation"),
    ("demand", 3, r"overstat\w* (?:their |its )?(?:expected )?demand|double[- ]order|excess inventor|"
                  r"inventory (?:write-?downs?|build)|loss of (?:a|one or more|any) (?:significant|major|key|large) customers?"),
    ("legal", 2, r"class action|derivative (?:lawsuit|complaint|action)|securities litigation"),
    ("listing", 3, r"delist|minimum bid price|deficiency (?:letter|notice)"),
]
# Checked on REMOVED sentences: a reassurance that vanished (bad) or a risk that vanished (good, negative weight)
REMOVED_PATTERNS = [
    ("reassurance removed", 1, r"\bwill be sufficient|\bsufficient to (?:fund|meet|satisfy)|\badequate to (?:fund|meet)"),
    ("going concern gone", -3, r"substantial doubt|going concern"),
    ("weakness gone", -2, r"material weakness"),
    ("debt risk gone", -1, r"event of default|forbearance|substantial (?:amount of )?indebtedness|cross[- ]default"),
]
HEDGES = {"may", "might", "could", "potentially", "possibly", "if"}
CERTAIN = {"will", "has", "have", "had", "is", "are", "currently", "continue", "continues"}
INTENSIFIERS = re.compile(r"\b(?:significant(?:ly)?|substantial(?:ly)?|material(?:ly)?|severe(?:ly)?)\b", re.I)
# hedge/intensifier changes only count when the sentence is about something bad
NEG_WORDS = re.compile(r"advers|declin|\bloss|harm|fail|unable|reduc|impair|delay|disrupt|weak|negativ|decreas|"
                       r"shortfall|default|dilut|penalt|litigation|terminat|suspend|stoppage|interrupt", re.I)
CATEGORY_CAP = 6     # one noisy category can't dominate the score
DEFAULT_MIN_SCORE = 6


@dataclass
class Flag:
    category: str
    weight: int   # positive = bad news, negative = good news
    kind: str     # added / edited / removed
    item: str
    text: str


def inserted_deleted(old: str, new: str) -> tuple[str, str]:
    a, b = old.split(), new.split()
    ins, dele = [], []
    for op, i1, i2, j1, j2 in SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
        if op in ("insert", "replace"):
            ins.append(" ".join(b[j1:j2]))
        if op in ("delete", "replace"):
            dele.append(" ".join(a[i1:i2]))
    return " ".join(ins), " ".join(dele)


def find_flags(cmp: Comparison) -> list[Flag]:
    flags = []
    for s in cmp.added:
        for cat, w, pat in BAD_PATTERNS:
            if re.search(pat, s, re.I):
                flags.append(Flag(cat, w, "added", cmp.item, s))
    for old, new, _ in cmp.edited:
        ins, dele = inserted_deleted(old, new)
        if not ins:
            continue
        shown = inline_diff(old, new)
        for cat, w, pat in BAD_PATTERNS:
            if re.search(pat, ins, re.I) and not re.search(pat, dele, re.I):
                flags.append(Flag(cat, w, "edited", cmp.item, shown))
        itok, dtok = tokens(ins), tokens(dele)
        certain = CERTAIN | ({"as"} if "if" in dtok else set())
        bad_sentence = NEG_WORDS.search(new) and not re.search(r"\bsufficient\b", new, re.I)
        if bad_sentence and sum(t in HEDGES for t in dtok) > sum(t in HEDGES for t in itok) and set(itok) & certain:
            flags.append(Flag("hedge removed", 2, "edited", cmp.item, shown))
        elif INTENSIFIERS.search(ins) and not INTENSIFIERS.search(dele) and NEG_WORDS.search(ins):
            flags.append(Flag("stronger words", 1, "edited", cmp.item, shown))
    for s in cmp.removed:
        for cat, w, pat in REMOVED_PATTERNS:
            if re.search(pat, s, re.I):
                flags.append(Flag(cat, w, "removed", cmp.item, s))
    return flags


def score_flags(flags: list[Flag]) -> int:
    """Sum of weights per category, each category capped at +/-CATEGORY_CAP."""
    by_cat: dict[str, int] = {}
    for f in flags:
        by_cat[f.category] = by_cat.get(f.category, 0) + f.weight
    return sum(max(-CATEGORY_CAP, min(CATEGORY_CAP, v)) for v in by_cat.values())


def print_flags(rows: list[Comparison], show: int) -> None:
    flags = [f for r in rows for f in r.flags]
    print(f"\n  Red flags: score {score_flags(flags):+d}  (higher = more hidden bad news; negative = risks went away)")
    if not flags:
        print("   none found")
        return
    bad = sorted((f for f in flags if f.weight > 0), key=lambda f: -f.weight)
    good = [f for f in flags if f.weight < 0]
    for f in bad[:max(show, 1)]:
        print(f"   [{f.category} +{f.weight}] Item {f.item}, {f.kind}: {clip(f.text, 260)}")
    if len(bad) > max(show, 1):
        print(f"   ... {len(bad) - max(show, 1)} more red flags (see --json)")
    for f in good[:3]:
        print(f"   [{f.category} {f.weight}] Item {f.item}, {f.kind}: {clip(f.text, 200)}")


# ---------------------------------------------------------------- prices (--prices / --hunt)

def http_json(url: str, params: dict | None = None) -> dict:
    """GET a JSON URL with the standard library only (no extra packages needed)."""
    import urllib.parse
    import urllib.request
    if params:
        url += "?" + urllib.parse.urlencode(params)
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0", "Accept": "application/json"})
    with urllib.request.urlopen(req, timeout=60) as resp:
        return json.loads(resp.read().decode("utf-8"))


def price_change(ticker: str, since: str) -> float | None:
    """% change from the last close before `since` (the filing date) to the latest close (Yahoo Finance)."""
    import time
    from datetime import datetime, timezone
    start = int(datetime.strptime(since, "%Y-%m-%d").replace(tzinfo=timezone.utc).timestamp()) - 15 * 86400
    data = http_json(f"https://query1.finance.yahoo.com/v8/finance/chart/{ticker}",
                     {"period1": start, "period2": int(time.time()), "interval": "1d"})
    res = data["chart"]["result"][0]
    days = [datetime.fromtimestamp(t, timezone.utc).strftime("%Y-%m-%d") for t in res["timestamp"]]
    ind = res["indicators"]
    closes = (ind.get("adjclose") or [{}])[0].get("adjclose") or ind["quote"][0]["close"]
    i0 = next((i for i, d in enumerate(days) if d >= since), len(days))
    before = [c for c in closes[:i0] if c]
    base = before[-1] if before else next(c for c in closes if c)
    last = [c for c in closes if c][-1]
    return round(100 * (last / base - 1), 1)


def add_prices(rows: list[Comparison], bench: str, fetch=None) -> None:
    if not rows:
        return
    fetch = fetch or price_change
    filed = rows[0].filed
    try:
        pct = fetch(rows[0].ticker, filed)
        bench_pct = fetch(bench, filed)
    except Exception as exc:
        print(f"  price check skipped ({type(exc).__name__}: {clip(str(exc), 120)})")
        return
    for r in rows:
        r.price_pct, r.bench_pct = pct, bench_pct
    print(f"  price since filing: {pct:+.1f}%   ({bench} same period: {bench_pct:+.1f}%)")


def print_hunt(latest: list[Comparison], item: str, min_score: int, bench: str) -> list[tuple]:
    by_ticker: dict[str, list[Comparison]] = {}
    for r in latest:
        by_ticker.setdefault(r.ticker, []).append(r)
    table = []
    for t, rows in by_ticker.items():
        score = score_flags([f for r in rows for f in r.flags])
        main = next((r for r in rows if r.item == item), rows[0])
        p, b = rows[0].price_pct, rows[0].bench_pct
        watch = score >= min_score and p is not None and b is not None and p > b
        table.append((score, t, main.cosine, rows[0].filed, p, b, watch))
    if not table:
        return []
    table.sort(key=lambda x: (-x[0], x[1]))
    print(f"\nHidden bad news + price up (latest 10-K per ticker, highest red-flag score first):")
    print(f"  {'ticker':<8}{'score':>6}  {'cosine ' + item:>10}  {'filed':<11}{'price since':>12}  {bench + ' same':>10}")
    for score, t, cos, filed, p, b, watch in table:
        ps = "n/a" if p is None else f"{p:+.1f}%"
        bs = "n/a" if b is None else f"{b:+.1f}%"
        cs = "n/a" if cos is None else f"{cos:.3f}"
        print(f"  {t:<8}{score:>+6d}  {cs:>10}  {filed:<11}{ps:>12}  {bs:>10}{'  <-- WATCH' if watch else ''}")
    print(f"  WATCH = red-flag score >= {min_score} and the stock beat {bench} since the filing. "
          f"Read the flags before believing it.")
    return table


def write_hunt_csv(path: str, table: list[tuple], bench: str) -> None:
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["ticker", "red_flag_score", "cosine_main_item", "filed", "price_since_filing_pct",
                    f"{bench}_since_filing_pct", "watch"])
        for score, t, cos, filed, pr, b, watch in table:
            w.writerow([t, score, cos, filed, pr, b, "WATCH" if watch else ""])


# ---------------------------------------------------------------- main

def compare_filings(ticker: str, new, old, items: list[str], cache: SectionCache) -> list[Comparison]:
    rows = []
    for item in items:
        cmp = Comparison(ticker, item, str(new.filing_date), str(old.filing_date),
                         str(new.accession_no), str(old.accession_no))
        rows.append(compare_sections(cmp, cache.section(old, item), cache.section(new, item)))
    return rows


def norm_item(raw: str) -> str:
    item = re.sub(r"(?i)^item\s*", "", raw).strip().upper()
    return "full" if item == "FULL" else item


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(errors="replace")
        except (AttributeError, ValueError):
            pass

    doc = __doc__ or ""
    examples = doc.split("Examples:")[1].split("Research tool")[0] if "Examples:" in doc else None
    p = argparse.ArgumentParser(description="Compare 10-K sections with the prior year (Lazy Prices).",
                                epilog=examples, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("tickers", nargs="*", help="tickers, e.g. MU NVDA")
    p.add_argument("--scan", metavar="FILE", help="text file with one ticker per line (# for comments)")
    p.add_argument("--local", nargs=2, metavar=("OLD", "NEW"), help="compare two 10-K files saved on disk")
    p.add_argument("--items", nargs="+", default=None,
                   help="items to compare (default: 1A 3 7 7A, or 1A 7 with --hunt; 'full' = whole filing)")
    p.add_argument("--years", type=int, default=1, help="year-over-year comparisons per ticker (default 1)")
    p.add_argument("--show", type=int, default=8, help="sentences to print per list (default 8)")
    p.add_argument("--csv", metavar="FILE", help="write one row per ticker, filing pair and item")
    p.add_argument("--json", metavar="FILE", help="write the changed sentences (for an LLM step)")
    p.add_argument("--identity", help="'Your Name you@email.com' (or set EDGAR_IDENTITY)")
    p.add_argument("--cache", action="store_true", help="keep downloaded filings on disk (edgartools local storage)")
    p.add_argument("--analyze", action="store_true",
                   help="have Claude read the changes like an analyst (needs ANTHROPIC_API_KEY)")
    p.add_argument("--model", default=DEFAULT_MODEL, help=f"Claude model for --analyze (default {DEFAULT_MODEL})")
    p.add_argument("--flags", action="store_true", help="look for small wording changes that hide bad news")
    p.add_argument("--prices", action="store_true", help="add the price change since each filing (Yahoo Finance)")
    p.add_argument("--hunt", action="store_true",
                   help="= --flags --prices on Items 1A and 7, ranked: hidden bad news + price up")
    p.add_argument("--bench", default="IWM", help="benchmark ETF for --prices (default IWM, small caps)")
    p.add_argument("--min-score", type=int, default=DEFAULT_MIN_SCORE,
                   help=f"red-flag score needed for a WATCH mark (default {DEFAULT_MIN_SCORE})")
    args = p.parse_args(argv)
    if args.hunt:
        args.flags = args.prices = True
    items = [norm_item(i) for i in (args.items or (["1A", "7"] if args.hunt else DEFAULT_ITEMS))]
    client = make_client() if args.analyze else None

    def post_process(rows: list[Comparison], latest: bool) -> None:
        if args.flags:
            for r in rows:
                r.flags = find_flags(r)
                r.flag_score = score_flags(r.flags)
            if latest:
                print_flags(rows, args.show)
        if args.prices and latest and rows and rows[0].ticker != "LOCAL":
            add_prices(rows, args.bench.upper())

    all_rows: list[Comparison] = []
    latest_rows: list[Comparison] = []
    cache = SectionCache()

    if args.local:
        old_path, new_path = args.local
        kind = LocalFiling if Path(new_path).suffix.lower() in (".htm", ".html") else PlainTextFiling
        old, new = kind(old_path), kind(new_path)
        if kind is PlainTextFiling:
            items = ["full"]
        rows = compare_filings("LOCAL", new, old, items, cache)
        print_pair(rows, args.show, with_sentences=not args.hunt)
        post_process(rows, latest=True)
        if client:
            run_analysis(rows, client, args.model)
        all_rows += rows
    else:
        tickers = [t.upper() for t in args.tickers]
        if args.scan:
            for line in Path(args.scan).read_text(encoding="utf-8").splitlines():
                line = line.split("#")[0].strip()
                if line:
                    tickers.append(line.upper())
        tickers = list(dict.fromkeys(tickers))
        if not tickers:
            p.error("give at least one ticker, --scan FILE, or --local OLD NEW")
        require_identity(args.identity)
        if args.cache:
            from edgar import use_local_storage
            use_local_storage(True)

        for ticker in tickers:
            print(f"Fetching {ticker} 10-K filings ...", file=sys.stderr, flush=True)
            try:
                filings = latest_10ks(ticker, max(1, args.years) + 1)
                if len(filings) < 2:
                    print(f"\n{ticker}: need at least two 10-Ks on EDGAR (found {len(filings)}).")
                    continue
                for k, (new, old) in enumerate(zip(filings, filings[1:])):
                    rows = compare_filings(ticker, new, old, items, cache)
                    print_pair(rows, args.show, with_sentences=(k == 0 and not args.hunt))
                    post_process(rows, latest=(k == 0))
                    all_rows += rows
                    if k == 0:
                        latest_rows += rows
                        if client:
                            run_analysis(rows, client, args.model)
            except Exception as exc:  # one bad ticker shouldn't stop a scan
                print(f"\n{ticker}: skipped ({type(exc).__name__}: {clip(str(exc), 200)})")
            cache.clear()  # free memory between tickers on long scans
        print_ranking(latest_rows, items[0])
        if args.flags:
            table = print_hunt(latest_rows, items[0], args.min_score, args.bench.upper())
            if args.csv and table:
                summary = str(Path(args.csv).with_name(Path(args.csv).stem + "_summary.csv"))
                write_hunt_csv(summary, table, args.bench.upper())
                print(f"Wrote {summary} (one row per ticker, sort it in Excel)")

    if args.csv:
        write_csv(args.csv, all_rows)
        print(f"\nWrote {args.csv}")
    if args.json:
        write_json(args.json, all_rows)
        print(f"Wrote {args.json}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
