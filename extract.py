"""
Loan Agreement Extractor
------------------------
Reads a syndicated loan / credit agreement PDF and extracts the data needed to
set up a new loan asset, with the PDF page number and a verbatim quote for every
value. Each quote is then checked against the PDF text, so every value can be
verified quickly by a human.

Usage:
    python extract.py agreement.pdf
    python extract.py agreement.pdf --out results.xlsx --model gemini-3.8-flash
    python extract.py --list-models
"""

from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import json
import os
import re
import sys
import time
from pathlib import Path

import pymupdf  # PyMuPDF
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).parent
DEFAULT_MODEL = "gemini-3.8-flash"
# Used in order when the main model is overloaded (common on the free tier).
DEFAULT_FALLBACKS = "gemini-3.6-flash,gemini-3.5-flash,gemini-3.5-flash-lite"
# Rough budget per request. 1 token is ~4 characters of English text.
# Long agreements are split into chunks of pages when they exceed this.
# 150k characters is ~40k tokens (~35 pages): small enough for the free tier to answer
# reliably under load, and several chunks fit in the per-minute token limit.
DEFAULT_MAX_CHARS = 150_000
# Free tier input-token limit per minute (see AI Studio > Rate limits). Kept a little below 250k.
DEFAULT_TPM = 220_000
# Max seconds to wait for one response before retrying / switching model.
REQUEST_TIMEOUT_S = 240


# --------------------------------------------------------------------------- #
# 1. PDF -> page texts
# --------------------------------------------------------------------------- #
def read_pdf_pages(pdf_path: Path) -> list[str]:
    """Return a list with the text of each page (index 0 = PDF page 1)."""
    with pymupdf.open(pdf_path) as doc:
        pages = [page.get_text("text") for page in doc]
    if sum(len(p.strip()) for p in pages) < 200:
        raise ExtractionError(
            "Very little text found in the PDF. It is probably a scanned image; "
            "run OCR first (e.g. 'ocrmypdf in.pdf out.pdf') and try again."
        )
    return strip_headers_footers(pages)


def strip_headers_footers(pages: list[str], edge_lines: int = 4, min_share: float = 0.3) -> list[str]:
    """Remove lines that repeat at the top/bottom of many pages: running headers, footers,
    document IDs, browser print stamps ('2.12.2026, 14:30 ... https://... 34/259')."""
    if len(pages) < 5:
        return pages

    def key(line: str) -> str:
        return re.sub(r"\d+", "#", line.strip().lower())

    counts: dict[str, int] = {}
    for p in pages:
        lines = [ln for ln in p.splitlines() if ln.strip()]
        for k in {key(ln) for ln in lines[:edge_lines] + lines[-edge_lines:]}:
            counts[k] = counts.get(k, 0) + 1
    repeated = {k for k, c in counts.items() if c >= len(pages) * min_share and len(k) > 1}

    cleaned = []
    for p in pages:
        lines = p.splitlines()
        nonempty = [i for i, ln in enumerate(lines) if ln.strip()]
        edge = set(nonempty[:edge_lines] + nonempty[-edge_lines:])
        cleaned.append("\n".join(ln for i, ln in enumerate(lines) if not (i in edge and key(ln) in repeated)))
    return cleaned


def build_chunks(pages: list[str], max_chars: int, overlap: int = 1) -> list[tuple[int, int]]:
    """Split pages into (start, end) ranges (0-based, end exclusive) under max_chars."""
    chunks, start = [], 0
    while start < len(pages):
        size, end = 0, start
        while end < len(pages) and (size + len(pages[end]) <= max_chars or end == start):
            size += len(pages[end])
            end += 1
        chunks.append((start, end))
        if end >= len(pages):
            break
        start = max(end - overlap, start + 1)
    return chunks


def pages_to_prompt_text(pages: list[str], start: int, end: int) -> str:
    parts = []
    for i in range(start, end):
        parts.append(f"<<<PAGE {i + 1}>>>\n{pages[i].strip()}\n")
    return "\n".join(parts)


# --------------------------------------------------------------------------- #
# 2. Prompt + schema
# --------------------------------------------------------------------------- #
SYSTEM_INSTRUCTION = """You are a meticulous syndicated loan operations analyst.
You read credit agreements and extract the data needed to set up a new loan asset
in a loan servicing system (e.g. Loan IQ, WSO).

Rules:
- Use ONLY the agreement text provided. Never guess or use outside knowledge.
- The text is split into pages marked <<<PAGE n>>>. 'page' must be the n of the page
  where the supporting text appears.
- 'quote' must be ONE contiguous passage copied VERBATIM from that page (5-40 words) that
  proves the value. Never use ellipses ("..." or "…") to skip text, never paraphrase,
  fix typos or join text from two places. If the proof is long, quote only its key part.
- Prefer the operative definition or clause (e.g. the definition of "Applicable Margin"
  or "Maturity Date") over summaries or the table of contents.
- If a value is not in the provided text, set found=false, value="" and explain briefly
  in 'note'. Do not invent values.
- If a field does not apply to a facility (e.g. commitment fee or LC fee for a term loan,
  amortization for a revolver), set found=false, value="N/A" and note="Not applicable".
- Deal-level fields: return exactly one item with facility="Deal".
- Facility-level fields: return one item per facility/tranche, with facility set to the
  facility's name as used in the agreement (e.g. "Revolving Facility", "Term B Loans").
- confidence: "high" if the text states it directly, "medium" if it needs light
  interpretation, "low" if uncertain.
- Normalise dates to YYYY-MM-DD and amounts to e.g. "USD 500,000,000" in 'value'
  (the quote stays verbatim).
- lender_commitments: if the text contains a schedule of each Lender's Commitment
  (often "Appendix A", "Schedule 2.01" or "Schedule 1.01 - Commitments"), return one row
  per Lender per facility: the Lender's legal name, the facility, the amount exactly as
  stated (normalised like "USD 150,000,000") and its percentage share if the schedule
  states one (else ""). 'quote' is the row's verbatim text, e.g. "Truist Bank $150,000,000".
  Do NOT build this list from signature pages, notices or the definition of "Lender".
  If there is no such schedule in the text, return an empty list.
"""


RESPONSE_SCHEMA = {
    "type": "object",
    "properties": {
        "facilities": {
            "type": "array",
            "description": "Names of all facilities/tranches found in this text.",
            "items": {"type": "string"},
        },
        "fields": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "key": {"type": "string"},
                    "facility": {"type": "string"},
                    "found": {"type": "boolean"},
                    "value": {"type": "string"},
                    "page": {"type": "integer"},
                    "quote": {"type": "string"},
                    "confidence": {"type": "string", "enum": ["high", "medium", "low"]},
                    "note": {"type": "string"},
                },
                "required": ["key", "facility", "found", "value", "page", "quote", "confidence", "note"],
            },
        },
        "lender_commitments": {
            "type": "array",
            "description": "One row per Lender per facility from a commitment schedule (e.g. Appendix A, Schedule 2.01). Empty if no such schedule is in this text.",
            "items": {
                "type": "object",
                "properties": {
                    "lender": {"type": "string"},
                    "facility": {"type": "string"},
                    "amount": {"type": "string"},
                    "share_pct": {"type": "string"},
                    "page": {"type": "integer"},
                    "quote": {"type": "string"},
                },
                "required": ["lender", "facility", "amount", "share_pct", "page", "quote"],
            },
        },
    },
    "required": ["facilities", "fields", "lender_commitments"],
}


def build_user_prompt(fields: list[dict], doc_text: str, page_range: tuple[int, int], total_pages: int,
                      facilities: list[str] | None = None) -> str:
    field_lines = "\n".join(
        f'- key="{f["key"]}" ({f["level"]}-level) {f["label"]}: {f["instructions"]}' for f in fields
    )
    s, e = page_range
    scope = (
        "This is the full agreement."
        if (s, e) == (0, total_pages)
        else f"This is an EXCERPT: pages {s + 1}-{e} of {total_pages}. Only report values found in these pages."
    )
    fac = ""
    if facilities:
        fac = (
            "FACILITIES in this agreement (identified from its first pages). For facility-level fields, "
            "set 'facility' to EXACTLY one of these names, even if the text uses a variant "
            "(e.g. 'Revolving Loans' or 'Revolving Commitments' -> the revolving facility name): "
            + "; ".join(f'"{f}"' for f in facilities) + "\n\n"
        )
    return (
        f"Extract the following fields from the credit agreement below.\n{scope}\n\n"
        f"{fac}FIELDS:\n{field_lines}\n\n"
        f"AGREEMENT TEXT:\n{doc_text}"
    )


def canonical_facility(name: str, facilities: list[str]) -> str:
    """Map a facility name variant onto one of the canonical facility names."""
    name = (name or "Deal").strip()
    if not facilities or name == "Deal" or name in facilities:
        return name
    low = name.lower()
    for f in facilities:
        if f.lower() == low:
            return f
    for word in ("revolv", "swing", "letter of credit", "term"):
        if word in low:
            group = "revolv" if word in ("revolv", "swing", "letter of credit") else "term"
            matches = [f for f in facilities if group in f.lower()]
            if len(matches) == 1:
                return matches[0]
    return name


# --------------------------------------------------------------------------- #
# 3. Gemini call
# --------------------------------------------------------------------------- #
class ExtractionError(Exception):
    """A problem the user can act on (no API key, scanned PDF, all models unavailable)."""


def _log(msg: str) -> None:  # replaced by run_extraction(log=...)
    print(msg)


def get_client(api_key: str | None = None):
    if not api_key:
        try:
            from dotenv import load_dotenv

            load_dotenv(HERE / ".env")
        except ImportError:
            pass
    key = api_key or os.getenv("GEMINI_API_KEY") or os.getenv("GOOGLE_API_KEY")
    if not key:
        raise ExtractionError("No API key. Copy .env.example to .env and paste your key from https://aistudio.google.com/apikey")
    from google import genai

    from google.genai import types

    # Retries are handled below (with token pacing), so turn off the SDK's own hidden
    # retries: on the free tier each silent retry re-sends the whole chunk and burns quota.
    # timeout is in milliseconds: give up on a single request after REQUEST_TIMEOUT_S and retry.
    return genai.Client(
        api_key=key,
        http_options=types.HttpOptions(
            timeout=REQUEST_TIMEOUT_S * 1000,
            retry_options=types.HttpRetryOptions(attempts=1),
        ),
    )


class GeminiUnavailable(Exception):
    pass


class TokenPacer:
    """Keeps input tokens under a per-minute budget (free tier: 250k tokens/min per model)."""

    def __init__(self, tokens_per_minute: int):
        self.budget = tokens_per_minute
        self.sent: list[tuple[float, int]] = []

    def wait_for(self, tokens: int) -> None:
        while True:
            now = time.time()
            self.sent = [(t, n) for t, n in self.sent if now - t < 60]
            used = sum(n for _, n in self.sent)
            if used + tokens <= self.budget or not self.sent:
                self.sent.append((now, tokens))
                return
            wait = 61 - (now - self.sent[0][0])
            _log(f"  Pacing: waiting {wait:.0f}s to stay under {self.budget:,} input tokens/minute...")
            time.sleep(max(wait, 1))


def _retry_after(e) -> float | None:
    """Read 'Please retry in 16.6s' from a 429 error message, if present."""
    m = re.search(r"retry in ([\d.]+)s", str(e))
    return float(m.group(1)) + 2 if m else None


def _make_config(low_thinking: bool):
    from google.genai import types

    kwargs = dict(
        system_instruction=SYSTEM_INSTRUCTION,
        response_mime_type="application/json",
        response_json_schema=RESPONSE_SCHEMA,
    )
    if low_thinking:
        # Extraction from given text needs little reasoning; low thinking is much faster.
        kwargs["thinking_config"] = types.ThinkingConfig(thinking_level=types.ThinkingLevel.LOW)
    return types.GenerateContentConfig(**kwargs)


def _call_one_model(client, model: str, prompt: str, retries: int, pacer: TokenPacer) -> dict:
    from google.genai import errors

    tokens = len(prompt) // 4 + 2000  # rough estimate incl. instructions
    low_thinking = model.startswith("gemini-3")
    delay = 20
    timeouts = 0
    for attempt in range(1, retries + 1):
        pacer.wait_for(tokens)
        t0 = time.time()
        try:
            resp = client.models.generate_content(model=model, contents=prompt, config=_make_config(low_thinking))
            _log(f"  {model}: answered in {time.time() - t0:.0f}s")
            return json.loads(resp.text)
        except json.JSONDecodeError:
            if attempt < retries:
                _log("  Model returned invalid JSON, retrying...")
                continue
            raise GeminiUnavailable(f"{model}: invalid JSON after {retries} attempts")
        except errors.APIError as e:
            code = getattr(e, "code", None)
            msg = (getattr(e, "message", "") or str(e))[:200]
            if code == 400 and low_thinking and "think" in msg.lower():
                _log(f"  {model}: does not support thinking level, retrying without it...")
                low_thinking = False
                continue
            if code == 429 and "PerDay" in str(e):
                # Daily request quota used up: waiting will not help until it resets.
                raise GeminiUnavailable(f"{model}: daily free-tier request limit reached (resets at midnight Pacific time)")
            # 429 = free tier rate limit, 5xx = model overloaded / temporary problem
            if code in (429, 500, 502, 503, 504):
                if attempt < retries:
                    wait = (_retry_after(e) or 60) if code == 429 else delay
                    reason = "rate limit reached" if code == 429 else "model overloaded"
                    _log(f"  {model}: {reason} ({code}). Waiting {wait:.0f}s (attempt {attempt}/{retries})...")
                    time.sleep(wait)
                    delay = min(delay * 2, 90)
                    continue
                raise GeminiUnavailable(f"{model}: {code} {msg}".strip())
            if code == 404:
                raise GeminiUnavailable(f"{model}: model not found for this API key (run --list-models)")
            raise
        except Exception as e:
            # Request timeouts (httpx / socket). Retry once, then move to the next model.
            if "timeout" not in type(e).__name__.lower() and not isinstance(e, (TimeoutError, OSError)):
                raise
            timeouts += 1
            _log(f"  {model}: no answer after {time.time() - t0:.0f}s ({type(e).__name__}).")
            if timeouts >= 2 or attempt == retries:
                raise GeminiUnavailable(f"{model}: timed out")
            _log(f"  Retrying (attempt {attempt}/{retries})...")
    raise GeminiUnavailable(f"{model}: failed after retries")


def call_gemini(client, models: list[str], prompt: str, pacer: TokenPacer, retries: int = 4) -> tuple[dict, str]:
    """Try each model in order; move to the next one if a model stays overloaded."""
    problems = []
    for model in models:
        try:
            return _call_one_model(client, model, prompt, retries, pacer), model
        except GeminiUnavailable as e:
            problems.append(str(e))
            if model != models[-1]:
                _log(f"  Switching to fallback model {models[models.index(model) + 1]}...")
    raise ExtractionError("All models failed. Try again in a few minutes.\n  " + "\n  ".join(problems))


# --------------------------------------------------------------------------- #
# 4. Merge chunk results
# --------------------------------------------------------------------------- #
CONF_RANK = {"high": 3, "medium": 2, "low": 1}


def merge_results(results: list[dict]) -> list[dict]:
    """Keep the best answer per (key, facility): found > not found, then confidence, then earliest page."""
    best: dict[tuple[str, str], dict] = {}
    for res in results:
        for item in res.get("fields", []):
            k = (item.get("key", ""), (item.get("facility") or "Deal").strip())
            cur = best.get(k)
            score = (bool(item.get("found")), CONF_RANK.get(item.get("confidence", "low"), 0), -int(item.get("page") or 10**6))
            if cur is None or score > cur[0]:
                if cur is not None and cur[1].get("found") and item.get("found") and cur[1].get("value") != item.get("value"):
                    item = {**item, "note": (item.get("note", "") + f" | Other value on p.{cur[1].get('page')}: {cur[1].get('value')}").strip(" |")}
                best[k] = (score, item)
            elif item.get("found") and cur[1].get("value") != item.get("value"):
                cur[1]["note"] = (cur[1].get("note", "") + f" | Other value on p.{item.get('page')}: {item.get('value')}").strip(" |")
    return [v[1] for v in best.values()]


# --------------------------------------------------------------------------- #
# 5. Validate quotes against the PDF (catches wrong pages and hallucinations)
# --------------------------------------------------------------------------- #
def _norm(text: str) -> str:
    text = text.lower().replace("’", "'").replace("“", '"').replace("”", '"')
    text = re.sub(r"-\s*\n\s*", "", text)          # words hyphenated across lines
    return re.sub(r"[^a-z0-9%$.,]+", "", text)      # ignore spacing/punctuation differences


def parse_amount(text: str) -> float | None:
    """'USD 150,000,000' / '$150.0 million' -> 150000000.0"""
    m = re.search(r"(\d[\d,]*(?:\.\d+)?)\s*(million|mm|m|billion|bn)?\b", str(text or "").lower())
    if not m:
        return None
    num = float(m.group(1).replace(",", ""))
    mult = {"million": 1e6, "mm": 1e6, "m": 1e6, "billion": 1e9, "bn": 1e9}.get(m.group(2) or "", 1)
    return num * mult


def merge_commitments(results: list[dict], facilities: list[str]) -> list[dict]:
    rows, seen = [], set()
    for res in results:
        for r in res.get("lender_commitments", []) or []:
            r = {**r, "facility": canonical_facility(r.get("facility", ""), facilities), "found": True}
            k = (r.get("lender", "").strip().lower(), r["facility"], parse_amount(r.get("amount")))
            if k[0] and k not in seen:
                seen.add(k)
                rows.append(r)
    return rows


def reconcile_commitments(rows: list[dict], items: list[dict]) -> list[dict]:
    """Per facility: total of lender commitments vs the global commitment amount, plus % shares."""
    summary = []
    for fac in sorted({r["facility"] for r in rows}):
        fac_rows = [r for r in rows if r["facility"] == fac]
        total = sum(parse_amount(r.get("amount")) or 0 for r in fac_rows)
        for r in fac_rows:
            amt = parse_amount(r.get("amount")) or 0
            r["share_calc"] = round(amt / total * 100, 6) if total else None
        glob = next((parse_amount(it.get("value")) for it in items
                     if it.get("key") == "commitment_amount" and it.get("facility") == fac and it.get("found")), None)
        if glob is None:
            status = "Check - no global commitment to compare"
        elif abs(glob - total) < 0.5:
            status = "Total matches global commitment"
        else:
            status = "Check - total differs from global commitment"
        summary.append({"facility": fac, "lenders": len(fac_rows), "total": total, "global": glob, "status": status})
    return summary


NA_VALUES = {"n/a", "na", "not applicable", "none", "-"}
ELLIPSIS = re.compile(r"\.\s*\.\s*\.|…|\[\s*\.\.\.\s*\]")


def _window(norm_pages: list[str], p: int) -> str:
    """Text of page p plus its neighbours (quotes can run across a page break)."""
    lo, hi = max(p - 2, 0), min(p + 1, len(norm_pages))
    return "".join(norm_pages[lo:hi])


def _quote_found(quote: str, text: str) -> str | None:
    """'exact' if the quote is in text; 'abridged' if every part between ellipses is, in order."""
    q = _norm(quote)
    if q and q in text:
        return "exact"
    parts = [_norm(x) for x in ELLIPSIS.split(quote)]
    parts = [x for x in parts if len(x) >= 6]
    if len(parts) >= 2 or (parts and ELLIPSIS.search(quote)):
        pos = 0
        for part in parts:
            pos = text.find(part, pos)
            if pos < 0:
                return None
            pos += len(part)
        return "abridged"
    return None


def validate(items: list[dict], pages: list[str]) -> list[dict]:
    norm_pages = [_norm(p) for p in pages]
    for it in items:
        if not it.get("found"):
            na = str(it.get("value", "")).strip().lower() in NA_VALUES or "not applicable" in it.get("note", "").lower()
            it["status"] = "Not applicable" if na else "Not found"
            continue
        if str(it.get("value", "")).strip().lower() in NA_VALUES and len(_norm(it.get("quote", ""))) < 8:
            it["status"] = "Not applicable"
            continue
        p = int(it.get("page") or 0)
        if len(_norm(it.get("quote", ""))) < 8:
            it["status"] = "Check - no quote"
            continue
        label = {"exact": "Verified", "abridged": "Verified (abridged quote)"}
        if 1 <= p <= len(pages) and (how := _quote_found(it["quote"], norm_pages[p - 1])):
            it["status"] = label[how]
            continue
        if 1 <= p <= len(pages) and not any(_quote_found(it["quote"], norm_pages[i]) for i in (p - 2, p) if 0 <= i < len(pages)) \
                and (how := _quote_found(it["quote"], _window(norm_pages, p))):
            it["status"] = label[how]  # quote runs across a page break
            continue
        hit = next((i + 1 for i in range(len(pages)) if _quote_found(it["quote"], norm_pages[i])), None)
        if hit:
            it["note"] = (it.get("note", "") + f" | Page corrected from {p} to {hit}").strip(" |")
            it["page"] = hit
            it["status"] = "Verified (page corrected)"
        else:
            it["status"] = "Check - quote not in PDF"
    return items


# --------------------------------------------------------------------------- #
# 6. Excel + JSON output
# --------------------------------------------------------------------------- #
STATUS_FILL = {
    "Verified": "C6EFCE",
    "Verified (page corrected)": "DDEBF7",
    "Verified (abridged quote)": "E2EFDA",
    "Not applicable": "F2F2F2",
    "Total matches global commitment": "C6EFCE",
    "Check - total differs from global commitment": "FFC7CE",
    "Check - no quote": "FFEB9C",
    "Check - quote not in PDF": "FFC7CE",
    "Not found": "EDEDED",
}


def order_items(items: list[dict], fields: list[dict]) -> list[dict]:
    order = {f["key"]: i for i, f in enumerate(fields)}
    return sorted(items, key=lambda it: (it.get("facility", "Deal") != "Deal", it.get("facility", ""), order.get(it.get("key"), 999)))


def write_excel(items: list[dict], fields: list[dict], out: Path, meta: dict,
                commitments: list[dict] | None = None, summary: list[dict] | None = None) -> None:
    commitments, summary = commitments or [], summary or []
    labels = {f["key"]: f for f in fields}
    wb = Workbook()
    ws = wb.active
    ws.title = "Asset Setup"
    headers = ["Facility", "Category", "Field", "Value", "PDF page", "Status", "Confidence", "Source quote", "Note"]
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F3864")
        c.alignment = Alignment(vertical="center")
    for it in items:
        f = labels.get(it.get("key"), {"label": it.get("key"), "category": ""})
        ws.append([
            it.get("facility", "Deal"),
            f.get("category", ""),
            f.get("label", it.get("key")),
            it.get("value", ""),
            it.get("page") if it.get("found") else None,
            it.get("status", ""),
            it.get("confidence", ""),
            it.get("quote", ""),
            it.get("note", ""),
        ])
        fill = STATUS_FILL.get(it.get("status", ""))
        if fill:
            ws.cell(row=ws.max_row, column=6).fill = PatternFill("solid", fgColor=fill)
    widths = [22, 12, 28, 45, 9, 24, 11, 70, 40]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    lc = wb.create_sheet("Lender Commitments")
    lc.append(["Facility", "Lender", "Commitment", "Share % (stated)", "Share % (calculated)", "PDF page", "Status", "Source quote"])
    for c in lc[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F3864")
    if not commitments:
        lc.append(["No lender commitment schedule found in this document. Public filings often omit it (e.g. Appendix A / Schedule 2.01)."])
    for r in commitments:
        lc.append([r["facility"], r.get("lender", ""), parse_amount(r.get("amount")), r.get("share_pct", ""),
                   r.get("share_calc"), r.get("page"), r.get("status", ""), r.get("quote", "")])
        lc.cell(row=lc.max_row, column=3).number_format = "#,##0.00"
        fill = STATUS_FILL.get(r.get("status", ""))
        if fill:
            lc.cell(row=lc.max_row, column=7).fill = PatternFill("solid", fgColor=fill)
    if summary:
        lc.append([])
        lc.append(["Reconciliation", "Lenders", "Sum of lender commitments", "Global commitment", "", "", "Status"])
        for c in lc[lc.max_row]:
            c.font = Font(bold=True)
        for s in summary:
            lc.append([s["facility"], s["lenders"], s["total"], s["global"], "", "", s["status"]])
            for col in (3, 4):
                lc.cell(row=lc.max_row, column=col).number_format = "#,##0.00"
            fill = STATUS_FILL.get(s["status"], "FFEB9C")
            lc.cell(row=lc.max_row, column=7).fill = PatternFill("solid", fgColor=fill)
    for i, w in enumerate([24, 40, 18, 15, 18, 9, 34, 60], 1):
        lc.column_dimensions[get_column_letter(i)].width = w

    info = wb.create_sheet("Run info")
    for k, v in meta.items():
        info.append([k, str(v)])
    info.column_dimensions["A"].width = 22
    info.column_dimensions["B"].width = 70
    wb.save(out)


# --------------------------------------------------------------------------- #
# Main
# --------------------------------------------------------------------------- #
def main() -> None:
    ap = argparse.ArgumentParser(description="Extract loan asset setup data from a credit agreement PDF using Gemini.")
    ap.add_argument("pdf", nargs="?", type=Path, help="Credit agreement PDF")
    ap.add_argument("--out", type=Path, help="Output .xlsx (default: <pdf name>_extraction.xlsx)")
    ap.add_argument("--fields", type=Path, default=HERE / "fields.json", help="Field definitions JSON")
    ap.add_argument("--model", default=os.getenv("GEMINI_MODEL", DEFAULT_MODEL))
    ap.add_argument("--fallback-models", default=os.getenv("GEMINI_FALLBACK_MODELS", DEFAULT_FALLBACKS),
                    help="Comma-separated models to try if the main one is overloaded ('' to disable)")
    ap.add_argument("--tpm", type=int, default=int(os.getenv("GEMINI_TPM", DEFAULT_TPM)),
                    help="Max input tokens per minute to send (free tier limit is 250k)")
    ap.add_argument("--max-chars", type=int, default=DEFAULT_MAX_CHARS, help="Max characters of agreement text per request")
    ap.add_argument("--no-cache", action="store_true", help="Ignore cached chunk results and call the API again")
    ap.add_argument("--mock-response", type=Path, help="Use a saved JSON response instead of calling the API (testing)")
    ap.add_argument("--list-models", action="store_true", help="List Gemini models available to your API key")
    args = ap.parse_args()

    if args.list_models:
        client = get_client()
        for m in client.models.list():
            if "generateContent" in (getattr(m, "supported_actions", None) or []):
                print(m.name.removeprefix("models/"))
        return
    if not args.pdf:
        ap.error("give a PDF path (or --list-models)")

    fields = json.loads(args.fields.read_text(encoding="utf-8"))["fields"]
    mock = json.loads(args.mock_response.read_text(encoding="utf-8")) if args.mock_response else None
    try:
        report = run_extraction(
            args.pdf, fields=fields, model=args.model,
            fallback_models=[m.strip() for m in args.fallback_models.split(",") if m.strip()],
            tpm=args.tpm, max_chars=args.max_chars, use_cache=not args.no_cache, mock_response=mock,
        )
    except ExtractionError as e:
        sys.exit(str(e))

    out = args.out or args.pdf.with_name(args.pdf.stem + "_extraction.xlsx")
    save_outputs(report, fields, out)

    counts: dict[str, int] = {}
    for it in report["fields"]:
        counts[it["status"]] = counts.get(it["status"], 0) + 1
    print("Done. " + ", ".join(f"{k}: {v}" for k, v in sorted(counts.items())))
    if report["lender_commitments"]:
        for s in report["commitment_reconciliation"]:
            print(f"  Lender commitments - {s['facility']}: {s['lenders']} lenders, total {s['total']:,.2f} -> {s['status']}")
    else:
        print("  Lender commitments: no commitment schedule found (public filings often omit it).")
    print(f"Saved: {out}  (+ {out.with_suffix('.json').name})")


def save_outputs(report: dict, fields: list[dict], out: Path) -> None:
    """Write the Excel workbook and the JSON report."""
    write_excel(report["fields"], fields, out, report["meta"], report["lender_commitments"], report["commitment_reconciliation"])
    out.with_suffix(".json").write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding="utf-8")


def load_fields(path: Path | None = None) -> list[dict]:
    return json.loads((path or HERE / "fields.json").read_text(encoding="utf-8"))["fields"]


def run_extraction(
    pdf_path: Path,
    fields: list[dict] | None = None,
    model: str = DEFAULT_MODEL,
    fallback_models: list[str] | None = None,
    api_key: str | None = None,
    tpm: int = DEFAULT_TPM,
    max_chars: int = DEFAULT_MAX_CHARS,
    use_cache: bool = True,
    cache_dir: Path | None = None,
    mock_response: dict | None = None,
    log=print,
    on_progress=None,
) -> dict:
    """Run the whole pipeline on one PDF and return the report dict
    {meta, fields, lender_commitments, commitment_reconciliation}.
    log(msg) receives progress messages; on_progress(done, total) is called after each chunk."""
    global _log
    _log = log
    pdf_path = Path(pdf_path)
    fields = fields or load_fields()
    if fallback_models is None:
        fallback_models = DEFAULT_FALLBACKS.split(",")
    pages = read_pdf_pages(pdf_path)
    chunks = build_chunks(pages, max_chars)
    log(f"{pdf_path.name}: {len(pages)} pages, {sum(map(len, pages)):,} characters, {len(chunks)} request(s)")

    started = time.time()
    used_models: list[str] = []
    if mock_response is not None:
        results = [mock_response]
    else:
        client = get_client(api_key)
        models = [model] + [m for m in fallback_models if m != model]
        pacer = TokenPacer(tpm)
        # Each finished chunk is cached, so an interrupted run resumes where it stopped.
        cache_dir = cache_dir or pdf_path.parent / ".extract_cache"
        if use_cache:
            cache_dir.mkdir(exist_ok=True)
        results = []
        facilities: list[str] = []  # canonical names, taken from the first chunk (cover + definitions)
        for n, (s, e) in enumerate(chunks, 1):
            if on_progress:
                on_progress(n - 1, len(chunks))
            if n > 1 and not facilities and results:
                facilities = [f for f in results[0].get("facilities", []) if f and f != "Deal"]
                if facilities:
                    log(f"  Facilities: {', '.join(facilities)}")
            prompt = build_user_prompt(fields, pages_to_prompt_text(pages, s, e), (s, e), len(pages), facilities)
            # Cache key covers prompt, instructions and schema, so any change to them re-runs the chunk.
            key_src = prompt + SYSTEM_INSTRUCTION + json.dumps(RESPONSE_SCHEMA, sort_keys=True)
            cache_file = cache_dir / f"{pdf_path.stem}_{hashlib.sha256(key_src.encode()).hexdigest()[:16]}.json"
            if use_cache and cache_file.exists():
                cached = json.loads(cache_file.read_text(encoding="utf-8"))
                log(f"  [{n}/{len(chunks)}] pages {s + 1}-{e}: using cached result ({cached['model']})")
                results.append(cached["result"])
                used_models.append(cached["model"])
                continue
            log(f"  [{n}/{len(chunks)}] pages {s + 1}-{e} -> {models[0]}")
            res, used = call_gemini(client, models, prompt, pacer)
            if use_cache:
                cache_file.write_text(json.dumps({"model": used, "result": res}, ensure_ascii=False), encoding="utf-8")
            results.append(res)
            used_models.append(used)
            if used != models[0]:
                # Main model is overloaded: start the next chunks with the one that worked.
                models = [used] + [m for m in models if m != used]
        if on_progress:
            on_progress(len(chunks), len(chunks))

    canon = [f for f in results[0].get("facilities", []) if f and f != "Deal"] if results else []
    for res in results:
        for it in res.get("fields", []):
            it["facility"] = canonical_facility(it.get("facility", "Deal"), canon)
    items = order_items(validate(merge_results(results), pages), fields)
    commitments = validate(merge_commitments(results, canon), pages)
    summary = reconcile_commitments(commitments, items)

    meta = {
        "Source file": pdf_path.name,
        "Pages": len(pages),
        "Model": "mock response" if mock_response is not None else ", ".join(sorted(set(used_models))),
        "Requests": len(results),
        "Run at": dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
        "Duration (s)": round(time.time() - started, 1),
        "Facilities": ", ".join(canon) or ", ".join(sorted({it.get("facility", "") for it in items} - {"Deal"})),
    }
    return {"meta": meta, "fields": items, "lender_commitments": commitments, "commitment_reconciliation": summary}


if __name__ == "__main__":
    main()
