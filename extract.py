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
DEFAULT_FALLBACKS = "gemini-3.6-flash,gemini-3.5-flash,gemini-2.5-flash"
# Rough budget per request. 1 token is ~4 characters of English text.
# Long agreements are split into chunks of pages when they exceed this.
DEFAULT_MAX_CHARS = 600_000


# --------------------------------------------------------------------------- #
# 1. PDF -> page texts
# --------------------------------------------------------------------------- #
def read_pdf_pages(pdf_path: Path) -> list[str]:
    """Return a list with the text of each page (index 0 = PDF page 1)."""
    with pymupdf.open(pdf_path) as doc:
        pages = [page.get_text("text") for page in doc]
    if sum(len(p.strip()) for p in pages) < 200:
        sys.exit(
            "Very little text found in the PDF. It is probably a scanned image; "
            "run OCR first (e.g. 'ocrmypdf in.pdf out.pdf') and try again."
        )
    return pages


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
- 'quote' must be copied VERBATIM from that page (a short, exact passage of 5-40 words
  that proves the value). Do not paraphrase, fix typos or join text from two pages.
- Prefer the operative definition or clause (e.g. the definition of "Applicable Margin"
  or "Maturity Date") over summaries or the table of contents.
- If a value is not in the provided text, set found=false, value="" and explain briefly
  in 'note'. Do not invent values.
- Deal-level fields: return exactly one item with facility="Deal".
- Facility-level fields: return one item per facility/tranche, with facility set to the
  facility's name as used in the agreement (e.g. "Revolving Facility", "Term B Loans").
- confidence: "high" if the text states it directly, "medium" if it needs light
  interpretation, "low" if uncertain.
- Normalise dates to YYYY-MM-DD and amounts to e.g. "USD 500,000,000" in 'value'
  (the quote stays verbatim).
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
    },
    "required": ["facilities", "fields"],
}


def build_user_prompt(fields: list[dict], doc_text: str, page_range: tuple[int, int], total_pages: int) -> str:
    field_lines = "\n".join(
        f'- key="{f["key"]}" ({f["level"]}-level) {f["label"]}: {f["instructions"]}' for f in fields
    )
    s, e = page_range
    scope = (
        "This is the full agreement."
        if (s, e) == (0, total_pages)
        else f"This is an EXCERPT: pages {s + 1}-{e} of {total_pages}. Only report values found in these pages."
    )
    return (
        f"Extract the following fields from the credit agreement below.\n{scope}\n\n"
        f"FIELDS:\n{field_lines}\n\n"
        f"AGREEMENT TEXT:\n{doc_text}"
    )


# --------------------------------------------------------------------------- #
# 3. Gemini call
# --------------------------------------------------------------------------- #
def get_client():
    try:
        from dotenv import load_dotenv

        load_dotenv(HERE / ".env")
    except ImportError:
        pass
    key = os.getenv("GEMINI_API_KEY") or os.getenv("GOOGLE_API_KEY")
    if not key:
        sys.exit("No API key. Copy .env.example to .env and paste your key from https://aistudio.google.com/apikey")
    from google import genai

    return genai.Client(api_key=key)


class GeminiUnavailable(Exception):
    pass


def _call_one_model(client, model: str, prompt: str, config, retries: int) -> dict:
    from google.genai import errors

    delay = 15
    for attempt in range(1, retries + 1):
        try:
            resp = client.models.generate_content(model=model, contents=prompt, config=config)
            return json.loads(resp.text)
        except errors.APIError as e:
            code = getattr(e, "code", None)
            # 429 = free tier rate limit, 5xx = model overloaded / temporary problem
            if code in (429, 500, 502, 503, 504):
                if attempt < retries:
                    print(f"  {model}: busy or rate-limited ({code}). Waiting {delay}s (attempt {attempt}/{retries})...")
                    time.sleep(delay)
                    delay = min(delay * 2, 60)
                    continue
                raise GeminiUnavailable(f"{model}: {code} {getattr(e, 'message', '') or ''}".strip())
            if code == 404:
                raise GeminiUnavailable(f"{model}: model not found for this API key (run --list-models)")
            raise
        except json.JSONDecodeError:
            if attempt < retries:
                print("  Model returned invalid JSON, retrying...")
                continue
            raise GeminiUnavailable(f"{model}: invalid JSON after {retries} attempts")
    raise GeminiUnavailable(f"{model}: failed after retries")


def call_gemini(client, models: list[str], prompt: str, retries: int = 3) -> tuple[dict, str]:
    """Try each model in order; move to the next one if a model stays overloaded."""
    from google.genai import types

    config = types.GenerateContentConfig(
        system_instruction=SYSTEM_INSTRUCTION,
        response_mime_type="application/json",
        response_json_schema=RESPONSE_SCHEMA,
    )
    problems = []
    for model in models:
        try:
            return _call_one_model(client, model, prompt, config, retries), model
        except GeminiUnavailable as e:
            problems.append(str(e))
            if model != models[-1]:
                print(f"  Switching to fallback model {models[models.index(model) + 1]}...")
    sys.exit("All models failed. Try again in a few minutes.\n  " + "\n  ".join(problems))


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


def validate(items: list[dict], pages: list[str]) -> list[dict]:
    norm_pages = [_norm(p) for p in pages]
    for it in items:
        if not it.get("found"):
            it["status"] = "Not found"
            continue
        q = _norm(it.get("quote", ""))
        p = int(it.get("page") or 0)
        if len(q) < 8:
            it["status"] = "Check - no quote"
        elif 1 <= p <= len(pages) and q in norm_pages[p - 1]:
            it["status"] = "Verified"
        else:
            hits = [i + 1 for i, np_ in enumerate(norm_pages) if q in np_]
            if not hits and 1 < p <= len(pages):  # quote may run across a page break
                hits = [p - 1] if q in norm_pages[p - 2] + norm_pages[p - 1] else []
            if hits:
                it["note"] = (it.get("note", "") + f" | Page corrected from {p} to {hits[0]}").strip(" |")
                it["page"] = hits[0]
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
    "Check - no quote": "FFEB9C",
    "Check - quote not in PDF": "FFC7CE",
    "Not found": "EDEDED",
}


def order_items(items: list[dict], fields: list[dict]) -> list[dict]:
    order = {f["key"]: i for i, f in enumerate(fields)}
    return sorted(items, key=lambda it: (it.get("facility", "Deal") != "Deal", it.get("facility", ""), order.get(it.get("key"), 999)))


def write_excel(items: list[dict], fields: list[dict], out: Path, meta: dict) -> None:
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
    ap.add_argument("--max-chars", type=int, default=DEFAULT_MAX_CHARS, help="Max characters of agreement text per request")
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
    pages = read_pdf_pages(args.pdf)
    chunks = build_chunks(pages, args.max_chars)
    print(f"{args.pdf.name}: {len(pages)} pages, {sum(map(len, pages)):,} characters, {len(chunks)} request(s)")

    started = time.time()
    used_models: list[str] = []
    if args.mock_response:
        results = [json.loads(args.mock_response.read_text(encoding="utf-8"))]
    else:
        client = get_client()
        models = [args.model] + [m.strip() for m in args.fallback_models.split(",") if m.strip() and m.strip() != args.model]
        results = []
        for n, (s, e) in enumerate(chunks, 1):
            print(f"  [{n}/{len(chunks)}] pages {s + 1}-{e} -> {models[0]}")
            prompt = build_user_prompt(fields, pages_to_prompt_text(pages, s, e), (s, e), len(pages))
            res, used = call_gemini(client, models, prompt)
            results.append(res)
            used_models.append(used)

    items = order_items(validate(merge_results(results), pages), fields)

    out = args.out or args.pdf.with_name(args.pdf.stem + "_extraction.xlsx")
    meta = {
        "Source file": args.pdf.name,
        "Pages": len(pages),
        "Model": "mock response" if args.mock_response else ", ".join(sorted(set(used_models))),
        "Requests": len(results),
        "Run at": dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
        "Duration (s)": round(time.time() - started, 1),
        "Facilities": ", ".join(sorted({f for r in results for f in r.get("facilities", [])})),
    }
    write_excel(items, fields, out, meta)
    out.with_suffix(".json").write_text(json.dumps({"meta": meta, "fields": items}, indent=2, ensure_ascii=False), encoding="utf-8")

    counts: dict[str, int] = {}
    for it in items:
        counts[it["status"]] = counts.get(it["status"], 0) + 1
    print("Done. " + ", ".join(f"{k}: {v}" for k, v in sorted(counts.items())))
    print(f"Saved: {out}  (+ {out.with_suffix('.json').name})")


if __name__ == "__main__":
    main()
