"""
Streamlit web demo for the Loan Agreement Extractor.

Run locally:   streamlit run app.py
"""

from __future__ import annotations

import io
import json
import tempfile
from pathlib import Path

import pandas as pd
import pymupdf
import streamlit as st

import extract
from pdf_view import render_page

HERE = Path(__file__).parent
DEMO_DIR = HERE / "demo"
REPO_URL = "https://github.com/Metzger86/loan-agreement-extractor"

st.set_page_config(page_title="Loan Agreement Extractor", page_icon="📄", layout="wide")

STATUS_ICON = {
    "Verified": "✅ Verified",
    "Verified (page corrected)": "✅ Verified (page corrected)",
    "Verified (abridged quote)": "✅ Verified (abridged quote)",
    "Check - quote not in PDF": "⚠️ Check: quote not in PDF",
    "Check - no quote": "⚠️ Check: no quote",
    "Not applicable": "➖ Not applicable",
    "Not found": "◻️ Not found",
    "Total matches global commitment": "✅ Total matches global commitment",
    "Check - total differs from global commitment": "⚠️ Total differs from global commitment",
    "Check - no global commitment to compare": "⚠️ No global commitment to compare",
}


# --------------------------------------------------------------------------- #
# Data helpers
# --------------------------------------------------------------------------- #
@st.cache_data
def load_demos() -> dict[str, dict]:
    demos = {}
    for d in sorted(DEMO_DIR.glob("*/report.json")):
        demos[d.parent.name] = json.loads(d.read_text(encoding="utf-8"))
    return demos


@st.cache_data
def field_info() -> dict[str, dict]:
    return {f["key"]: f for f in extract.load_fields()}


def excel_bytes(report: dict) -> bytes:
    buf = io.BytesIO()
    extract.write_excel(report["fields"], extract.load_fields(), buf, report["meta"],
                        report.get("lender_commitments", []), report.get("commitment_reconciliation", []))
    return buf.getvalue()


def page_image(row: dict, demo_slug: str | None) -> bytes | None:
    """Highlighted page image: pre-rendered for demos, rendered live for uploaded PDFs."""
    if demo_slug and row.get("image"):
        path = DEMO_DIR / demo_slug / row["image"]
        return path.read_bytes() if path.exists() else None
    pdf_bytes = st.session_state.get("pdf_bytes")
    if pdf_bytes and row.get("page"):
        with pymupdf.open(stream=pdf_bytes, filetype="pdf") as doc:
            return render_page(doc, int(row["page"]), row.get("quote", ""), zoom=1.3, clip_to_quote=True)
    return None


# --------------------------------------------------------------------------- #
# Result view
# --------------------------------------------------------------------------- #
def show_report(report: dict, demo_slug: str | None = None) -> None:
    meta, items = report["meta"], report["fields"]
    found = [i for i in items if i.get("found")]
    verified = [i for i in found if i.get("status", "").startswith("Verified")]
    review = [i for i in items if i.get("status", "").startswith("Check")]

    c = st.columns(5)
    c[0].metric("Pages read", meta.get("Pages"))
    c[1].metric("Values extracted", len(found))
    c[2].metric("Verified in the PDF", f"{len(verified)}/{len(found)}" if found else "0")
    c[3].metric("Need review", len(review))
    c[4].metric("Facilities", len([f for f in str(meta.get("Facilities", "")).split(", ") if f]))
    st.caption(f"Model: {meta.get('Model')} · Requests: {meta.get('Requests')} · "
               f"Facilities: {meta.get('Facilities')}")

    tab_setup, tab_lenders = st.tabs(["📋 Asset setup data", "🏦 Lender commitments"])

    with tab_setup:
        info = field_info()
        df = pd.DataFrame([{
            "Facility": i.get("facility", "Deal"),
            "Field": info.get(i.get("key"), {}).get("label", i.get("key")),
            "Status": STATUS_ICON.get(i.get("status", ""), i.get("status", "")).split(" ")[0],
            "Page": int(i["page"]) if i.get("found") and i.get("page") else None,
            "Value": i.get("value", ""),
        } for i in items])

        f1, f2 = st.columns([2, 1])
        facilities = f1.multiselect("Facility", sorted(df["Facility"].unique(), key=lambda x: (x != "Deal", x)),
                                    placeholder="All facilities")
        show = f2.radio("Show", ["All", "Found only", "Needs review"], horizontal=True)
        mask = pd.Series(True, index=df.index)
        if facilities:
            mask &= df["Facility"].isin(facilities)
        if show == "Found only":
            mask &= df["Page"].notna()
        elif show == "Needs review":
            mask &= df["Status"] == "⚠️"
        view = df[mask]

        left, right = st.columns([7, 5], gap="medium")
        with left:
            st.caption("Click a row to see the source passage in the agreement.")
            event = st.dataframe(
                view, hide_index=True, use_container_width=True, height=520,
                on_select="rerun", selection_mode="single-row",
                column_config={
                    "Facility": st.column_config.TextColumn(width="small"),
                    "Field": st.column_config.TextColumn(width="medium"),
                    "Value": st.column_config.TextColumn(width="large"),
                    "Page": st.column_config.NumberColumn(format="%d", width="small"),
                    "Status": st.column_config.TextColumn(width="small", help="✅ verified in the PDF · ⚠️ needs review · ➖ not applicable · ◻️ not found"),
                },
                key=f"table_{demo_slug or 'upload'}",
            )
        with right:
            sel = event.selection.rows if event and event.selection else []
            if not sel:
                st.info("👈 Select a row to see the exact quote and the highlighted page it comes from.")
            else:
                row = items[view.index[sel[0]]]
                label = info.get(row.get("key"), {}).get("label", row.get("key"))
                st.markdown(f"#### {label}")
                st.markdown(f"**{row.get('facility', 'Deal')}** · {STATUS_ICON.get(row.get('status'), row.get('status'))}"
                            + (f" · confidence: {row.get('confidence')}" if row.get("confidence") else ""))
                st.markdown(f"**Value:** {row.get('value') or '—'}")
                if row.get("quote"):
                    st.markdown(f"**Quote (page {row.get('page')}):**")
                    st.markdown(f"> {row['quote']}")
                if row.get("note"):
                    st.caption(f"Note: {row['note']}")
                img = page_image(row, demo_slug) if row.get("found") else None
                if img:
                    st.image(img, caption=f"Page {row.get('page')} of the agreement, quote highlighted",
                             use_container_width=True)

    with tab_lenders:
        rows = report.get("lender_commitments", [])
        if not rows:
            st.info("No lender commitment schedule (e.g. *Appendix A* or *Schedule 2.01*) was found in this document. "
                    "Public SEC filings often leave this schedule out.")
        else:
            ldf = pd.DataFrame([{
                "Facility": r["facility"], "Lender": r.get("lender"),
                "Commitment": extract.parse_amount(r.get("amount")),
                "Share % (stated)": r.get("share_pct"), "Share % (calculated)": r.get("share_calc"),
                "Page": r.get("page"), "Status": STATUS_ICON.get(r.get("status", ""), r.get("status")),
            } for r in rows])
            st.dataframe(ldf, hide_index=True, use_container_width=True, column_config={
                "Commitment": st.column_config.NumberColumn(format="%,.2f"),
                "Share % (calculated)": st.column_config.NumberColumn(format="%.4f"),
            })
            st.markdown("**Reconciliation with the global commitment**")
            sdf = pd.DataFrame([{
                "Facility": s["facility"], "Lenders": s["lenders"], "Sum of lender commitments": s["total"],
                "Global commitment": s["global"], "Result": STATUS_ICON.get(s["status"], s["status"]),
            } for s in report.get("commitment_reconciliation", [])])
            st.dataframe(sdf, hide_index=True, use_container_width=True, column_config={
                "Sum of lender commitments": st.column_config.NumberColumn(format="%,.2f"),
                "Global commitment": st.column_config.NumberColumn(format="%,.2f"),
            })

    st.download_button("⬇️ Download Excel", excel_bytes(report),
                       file_name=Path(meta.get("Source file", "agreement")).stem + "_extraction.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# --------------------------------------------------------------------------- #
# Run on an uploaded PDF
# --------------------------------------------------------------------------- #
def upload_view() -> None:
    st.markdown("Run the agent on your own credit agreement. You need a **free Gemini API key** "
                "from [Google AI Studio](https://aistudio.google.com/apikey).")
    st.warning("On Gemini's free tier, Google may use what you send to improve its products. "
               "**Only upload public documents** (for example agreements filed on SEC EDGAR), never confidential ones. "
               "Your key and file are used only for this session and are not stored.", icon="🔒")
    c1, c2 = st.columns(2)
    pdf = c1.file_uploader("Credit agreement (PDF)", type=["pdf"])
    key = c2.text_input("Gemini API key", type="password")
    model = c2.selectbox("Model", [extract.DEFAULT_MODEL] + extract.DEFAULT_FALLBACKS.split(","))
    st.caption("The free tier allows about 20 requests per model per day. A 250-page agreement needs about 7. "
               "If a model is busy the agent switches to the next one automatically.")

    if st.button("Run extraction", type="primary", disabled=not (pdf and key)):
        st.session_state.pdf_bytes = pdf.getvalue()
        st.session_state.pop("upload_report", None)
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / pdf.name
            path.write_bytes(st.session_state.pdf_bytes)
            bar = st.progress(0.0, text="Reading the PDF...")
            with st.status("Extracting...", expanded=True) as status:
                try:
                    report = extract.run_extraction(
                        path, model=model, api_key=key, use_cache=False,
                        log=lambda m: st.write(m.strip()),
                        on_progress=lambda d, t: bar.progress(d / t, text=f"Chunk {min(d + 1, t)} of {t}"),
                    )
                    st.session_state.upload_report = report
                    status.update(label="Done", state="complete", expanded=False)
                except extract.ExtractionError as e:
                    status.update(label="Failed", state="error")
                    st.error(str(e))
                except Exception as e:  # show API errors (e.g. invalid key) instead of a crash page
                    status.update(label="Failed", state="error")
                    st.error(f"{type(e).__name__}: {e}")

    if st.session_state.get("upload_report"):
        show_report(st.session_state.upload_report)


# --------------------------------------------------------------------------- #
# Page
# --------------------------------------------------------------------------- #
st.title("📄 Loan Agreement Extractor")
st.markdown(
    "An AI agent that reads a syndicated loan **credit agreement** (often 300+ pages) and extracts the data "
    "needed to set up a new loan asset: parties, facilities, amounts, maturities, pricing, fees, interest terms, "
    "amortization, covenants and lender commitments. **Every value comes with the page number and a verbatim quote, "
    "and every quote is checked against the PDF**, so nothing has to be taken on trust."
)

with st.expander("How it works"):
    st.markdown(
        "1. **Parse**: the PDF is read page by page; repeated headers and footers are removed.\n"
        "2. **Extract**: Gemini (Google's LLM) returns structured JSON for ~27 asset-setup fields, per facility, "
        "with a page number and a verbatim quote for each value. Long agreements are processed in chunks.\n"
        "3. **Validate**: each quote is searched for in the PDF text. Wrong page numbers are corrected; "
        "quotes that cannot be found are flagged ⚠️ for manual review, which catches hallucinations.\n"
        "4. **Reconcile**: lender commitments from the commitment schedule are summed and compared "
        "with each facility's global commitment.\n"
        "5. **Output**: this view, plus an Excel workbook and JSON for loading into a loan system.\n\n"
        f"Source code: [{REPO_URL.removeprefix('https://')}]({REPO_URL})"
    )

manuals = [("📘 User manual: web app (PDF)", "Manual_Web_App_Streamlit.pdf"),
           ("💻 User manual: run on your computer (PDF)", "Manual_Local_Use.pdf")]
for col, (label, name) in zip(st.columns([1, 1, 2]), manuals):
    path = HERE / "docs" / name
    if path.exists():
        col.download_button(label, path.read_bytes(), file_name=name, mime="application/pdf")

demos = load_demos()
options = [d["demo"]["title"] for d in demos.values()] + ["⬆️ Run on your own PDF"]
choice = st.radio("Choose an example", options, horizontal=True, label_visibility="collapsed")
st.divider()

if choice == options[-1]:
    upload_view()
else:
    slug = list(demos)[options.index(choice)]
    report = demos[slug]
    if report["demo"].get("source"):
        st.markdown(f"Source document: [{report['demo']['source']}]({report['demo']['source']})")
    show_report(report, demo_slug=slug)

st.caption("Decision-support tool: every extracted value should be reviewed by a person before it is used. "
           f"Open source, MIT licence · [GitHub]({REPO_URL})")
