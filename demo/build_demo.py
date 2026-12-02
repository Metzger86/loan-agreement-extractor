"""
Package an extraction result as a demo for the web app: copies the JSON report and
pre-renders every cited page with the quote highlighted (so the large PDF itself does
not need to be in the repository).

    python demo/build_demo.py <report.json> <agreement.pdf> <slug> "<Title>" "<source url>"
"""

import json
import shutil
import sys
from pathlib import Path

import pymupdf

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from pdf_view import render_page  # noqa: E402

DEMO_DIR = Path(__file__).resolve().parent


def main() -> None:
    report_path, pdf_path, slug, title = Path(sys.argv[1]), Path(sys.argv[2]), sys.argv[3], sys.argv[4]
    source = sys.argv[5] if len(sys.argv) > 5 else ""
    report = json.loads(report_path.read_text(encoding="utf-8"))
    out = DEMO_DIR / slug
    if out.exists():
        shutil.rmtree(out)
    (out / "pages").mkdir(parents=True)

    rows = [r for r in report["fields"] + report.get("lender_commitments", []) if r.get("found") and r.get("page")]
    with pymupdf.open(pdf_path) as doc:
        for i, r in enumerate(rows):
            png = render_page(doc, int(r["page"]), r.get("quote", ""), zoom=1.3, clip_to_quote=True)
            if png:
                name = f"{i:03d}_p{r['page']}.png"
                (out / "pages" / name).write_bytes(png)
                r["image"] = f"pages/{name}"

    report["demo"] = {"title": title, "source": source}
    (out / "report.json").write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding="utf-8")
    size = sum(f.stat().st_size for f in out.rglob("*") if f.is_file())
    print(f"Demo '{slug}': {len(rows)} cited rows, {size / 1e6:.1f} MB -> {out}")


if __name__ == "__main__":
    main()
