# Loan Agreement Extractor

![Python](https://img.shields.io/badge/python-3.10%2B-blue) ![Gemini API](https://img.shields.io/badge/LLM-Gemini%20API-4285F4) ![License: MIT](https://img.shields.io/badge/license-MIT-green)

An AI agent that reads a syndicated loan **credit agreement** (often 300+ pages) and extracts the data needed to set up a new loan asset in a servicing system such as Loan IQ or WSO. It covers the parties, facilities, amounts, maturities, pricing, fees, interest terms, amortization, call protection, assignment terms and covenants.

Every value comes with the **PDF page number** and a **verbatim quote** from the agreement. The tool then checks each quote against the PDF itself, which catches wrong page numbers and made-up answers before a human relies on them.

### ▶ Live demo: **[open the web app](https://loan-agreement-extractor.streamlit.app)**

You can browse example results right away, with no installation and no API key. Click any value to see the exact passage highlighted on its page. You can also run the agent on your own PDF with your own free Gemini key.

📘 **User manuals (PDF):** [Running the agent on your computer](docs/Manual_Local_Use.pdf) · [Using the web app](docs/Manual_Web_App_Streamlit.pdf)

![Web app: extracted asset setup data with page numbers and verification status](docs/app_overview.png)

Each value links back to its source. The supporting quote is highlighted on the page it was found on:

![Supporting quote highlighted in the agreement](docs/citation_example.png)

## How it works

```
PDF ──► page text (PyMuPDF) ──► Gemini (structured JSON output)
                                     │  value + page + verbatim quote + confidence
                                     ▼
            quote validation against the PDF ──► Excel + JSON
            (Verified / page corrected / Check / Not found)
```

1. **Parsing**: text is extracted page by page and tagged `<<<PAGE n>>>`, so the model can cite pages.
2. **Extraction**: Gemini returns schema-validated JSON for every field in `fields.json`. Deal-level fields get one value. Facility-level fields get one value per tranche, e.g. Revolver and Term B.
3. **Long documents**: if the agreement is larger than `--max-chars`, it is split into overlapping page chunks. Requests are paced under the free tier's tokens-per-minute limit, and each finished chunk is cached, so an interrupted run resumes where it stopped. If a model is overloaded, the script switches to a fallback model and keeps using the one that works. The results are merged: found values beat not-found ones, then higher confidence wins, then the earliest page wins. Conflicting values are kept in the note.
4. **Validation**: each quote is searched for on its cited page. If it appears on another page, the page number is corrected automatically. A quote shortened with "…" is checked part by part. If a quote appears nowhere in the PDF, the row is flagged red for manual review.
5. **Lender commitments**: if the agreement includes a commitment schedule (e.g. Appendix A or Schedule 2.01), each Lender's commitment and % share is extracted per facility. The sum of the lender commitments is then reconciled with the facility's global commitment, and any difference is flagged. Public SEC filings often omit this schedule.
6. **Output**: an Excel workbook with an *Asset Setup* sheet colour-coded by status, a *Lender Commitments* sheet with the reconciliation, and a JSON file for loading into other systems.

Cleaning before extraction: running headers, footers, document IDs and browser print stamps that repeat on many pages are removed. Facility names are unified across chunks, so each tranche appears once, e.g. "Term Loans" and "Initial Term Loans" are both mapped to one name.

| Status | Meaning |
|---|---|
| Verified | Quote found word-for-word on the cited page |
| Verified (page corrected) | Quote found on a different page; page number fixed |
| Verified (abridged quote) | Every part of a "…"-shortened quote found in order |
| Check - quote not in PDF | Quote not found anywhere: verify manually |
| Check - no quote | A value with no supporting quote: verify manually |
| Not applicable | Field does not apply to this facility (e.g. commitment fee on a term loan) |
| Not found | Not stated in the agreement |

## Setup (Windows, free)

1. Get a free API key at <https://aistudio.google.com/apikey>.
2. In this folder:
   ```powershell
   python -m pip install -r requirements.txt
   copy .env.example .env
   ```
3. Open `.env` and paste your key after `GEMINI_API_KEY=`.

## Usage

```powershell
python extract.py "path\to\credit_agreement.pdf"
```

Result: `credit_agreement_extraction.xlsx` and `.json` next to the PDF.

Options:

| Option | What it does |
|---|---|
| `--out results.xlsx` | Output file name |
| `--model gemini-3.6-flash` | Use a different model (default `gemini-3.8-flash`, or `GEMINI_MODEL` in `.env`) |
| `--fallback-models a,b` | Models to switch to if the main one is overloaded (503), which is common on the free tier. Default: `gemini-3.6-flash,gemini-3.5-flash,gemini-2.5-flash` |
| `--list-models` | Show the models your key can use |
| `--fields my_fields.json` | Use your own field list |
| `--max-chars 150000` | Characters of agreement text per request (default 150k ≈ 35 pages). Smaller = faster, more reliable answers on the free tier |
| `--tpm 220000` | Max input tokens sent per minute (free tier limit is 250k). The script paces requests to stay under it |
| `--no-cache` | Ignore saved chunk results and call the API again |
| `--mock-response file.json` | Run without the API (testing) |

## Web app

```powershell
streamlit run app.py
```

The app is `app.py`. Example results are packaged in `demo/<name>/`: the report plus pre-rendered, highlighted page images, so the large PDF itself does not need to be in the repository. To add an example from your own run:

```powershell
python demo\build_demo.py samples\agreement_extraction.json samples\agreement.pdf my_example "Title shown in the app" "https://link-to-source"
```

## Try it without an API key

```powershell
python tests\make_sample_pdf.py
python extract.py tests\sample_credit_agreement.pdf --mock-response tests\mock_response.json
```

The mock response contains one deliberately wrong page number and one made-up quote. The validator should correct the page and flag the made-up quote.

## Where to find real agreements to test

Public companies file their credit agreements with the SEC, usually as Exhibit 10.x to an 8-K or 10-Q. Search [EDGAR full-text search](https://efts.sec.gov/LATEST/search-index?q=%22credit%20agreement%22%20%22Term%20SOFR%22&forms=8-K) for `"credit agreement"`. Most are HTML, so open one in a browser and use **Print → Save as PDF**.

## Notes and limits

- **Data privacy:** on Gemini's free tier, Google may use the content you send to improve its products. Use public documents only. Never upload confidential agreements to a free tier.
- Scanned PDFs need OCR first, e.g. `ocrmypdf`.
- Page numbers are **PDF page numbers**, which can differ from the numbers printed on the page.
- Some data, such as OID or upfront fees, is often in the fee letter rather than the credit agreement. It will show as *Not found*.
- The free tier allows only about **20 requests per day per model**; a 250-page agreement needs about 7. When a model's daily limit is reached the script switches straight to the next model. Finished chunks are cached, so a run stopped by the limit can continue the next day.
- The free tier has request and token limits per minute and per day. You can see the current limits in AI Studio. The script waits and retries automatically on rate-limit errors.
- This is a decision-support tool. Every extracted value should be reviewed by a person before it is used to set up a live asset.

## Background

This is an independent, open-source re-implementation of an approach I developed in a previous role in syndicated loan operations: using an LLM to pull asset-setup data out of long credit agreements, with page-level citations so every value can be verified. It contains no proprietary code, data or documents from any employer.

## License

[MIT](LICENSE) © 2026 Michał Sroka
