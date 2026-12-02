#!/usr/bin/env python3
"""Build and check the accessible formats for one submission, and write the report.

  python publish.py master.docx --meta metadata.json --out out_dir [--formats epub,pdf,html]
                    [--no-page-list] [--epub submitted.epub]

Run AFTER the Word master has been fixed (inspect_docx.py -> fix_docx.py), so the
Word check passes. Produces in out_dir:
  <name>.epub, <name>.pdf, <name>.html, ace/ (Ace report), report.md, report.json
Exit code 0 only if every automatic gate passed. The human screen-reader check
(checklist section 6) is always listed as still to do.
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from _common import Result, load_metadata, missing_metadata, find_node_bin, run, node_env  # noqa: E402


def run_ace(epub: Path, outdir: Path) -> Result:
    res = Result("EPUB - Ace by DAISY")
    ace = find_node_bin("ace")
    if not ace:
        res.add("error", "ACE-MISSING", "Ace is not installed; run scripts/setup.py (or: npm i -g @daisy/ace).")
        return res
    r = run(ace + ["-f", "-s", "-o", str(outdir), str(epub)], env=node_env())
    report = outdir / "report.json"
    if not report.exists():
        res.add("error", "ACE-FAILED", f"Ace did not produce a report: {r.stderr[-400:]}")
        return res
    data = json.loads(report.read_text(encoding="utf-8"))
    by_impact = {}
    for f in data.get("assertions", []):
        for a in f.get("assertions", []):
            imp = a["earl:test"].get("earl:impact", "unknown")
            by_impact[imp] = by_impact.get(imp, 0) + 1
            level = "error" if imp in ("critical", "serious") else "warning"
            res.add(level, a["earl:test"]["dct:title"], a["earl:result"].get("dct:description", "")[:200],
                    where=f["earl:testSubject"]["url"])
    res.info["violations_by_impact"] = by_impact
    res.info["a11y_metadata"] = data.get("a11y-metadata", {})
    res.info["report"] = str(report)
    return res


def status(results: list[Result]) -> str:
    return "PASS" if all(r.passed for r in results) else "FAIL"


def write_report(out: Path, name: str, meta: dict, results: dict, builds: dict):
    lines = [f"# Accessibility report: {meta.get('title', name)}", "",
             f"Generated {dt.datetime.now():%Y-%m-%d %H:%M} by the OpenScholar Accessible Publisher skill.", ""]
    rows = []

    def row(item, ok, note=""):
        rows.append(f"| {item} | {'PASS' if ok is True else 'FAIL' if ok is False else ok} | {note} |")

    miss = missing_metadata(meta)
    row("1. Submission details (title, authors, date, abstract, keywords, language, licence)", not miss,
        "missing: " + ", ".join(miss) if miss else "")
    w = results.get("word")
    if w:
        row("2. Word master: built-in heading styles in order", not any(f.code.startswith("HEAD-") and f.level == "error" for f in w.findings))
        row("2. Word master: alt text, table headers, language, title", w.passed,
            f"{len(w.errors)} error(s), {len(w.warnings)} warning(s)")
    if "epub" in builds:
        e = builds["epub"]
        ace = results.get("ace")
        row("3. EPUB 3: navigation TOC", True, "nav.xhtml toc + landmarks")
        row("3. EPUB 3: page list", True if e.get("pages") else "N/A", f"{e.get('pages', 0)} pages, matching the PDF" if e.get("pages") else "no print equivalent")
        row("3. EPUB 3: accessibility metadata", True, "accessMode, accessModeSufficient, features, hazards, summary, conformsTo")
        row("3. EPUB 3: maths as MathML", True if e.get("math") else "N/A",
            f"{e.get('math', 0)} equations, {e.get('math_spoken_alttext', 0)} with spoken alttext")
        row("3. EPUB 3: images have alt text", e.get("images_no_alt", 0) == 0,
            f"{e.get('images', 0)} images, {e.get('decorative_images', 0)} decorative")
        if ace:
            imp = ace.info.get("violations_by_impact", {})
            row("3. EPUB 3: passes Ace with no serious issues", ace.passed, ", ".join(f"{k}: {v}" for k, v in imp.items()) or "0 violations")
    if "pdf" in builds:
        p = results.get("pdf")
        mt = builds["pdf"].get("maths", {})
        row("4. PDF: tagged, PDF/UA identifier, title, language, bookmarks", p.passed if p else False,
            f"{len(p.errors)} error(s)" if p else "")
        row("4. PDF: no scanned image-only pages", p is not None and not any(f.code == "IMAGE-ONLY" for f in p.findings))
        if mt.get("equations"):
            row("4. PDF: maths in Formula tags with spoken /Alt", mt.get("tagged") == mt.get("equations"),
                f"{mt.get('tagged', 0)} of {mt['equations']} equations tagged" + ("" if mt.get("tagged") == mt.get("equations")
                                                                                  else " - COUNT MISMATCH: " + mt.get("note", "")))
            row("4. PDF: MathML in each Formula (Word MSFT_MathML format, verified with JAWS)",
                mt.get("with_mathml", 0) == mt["equations"], f"{mt.get('with_mathml', 0)} of {mt['equations']}")
        row("4. PDF: passes PAC with no errors", "TO DO", "run PAC 2024 on the PDF (Windows app); our PAC-style checks passed" if p and p.passed else "fix the errors below first")
    if "html" in builds:
        h, hr = builds["html"], results.get("html")
        row("5. HTML: maths as MathML with spoken alttext", True if h.get("math") else "N/A",
            f"{h.get('math', 0)} equations, {h.get('math_spoken_alttext', 0)} with spoken alttext")
        row("5. HTML: images have alt text", h.get("images_no_alt", 0) == 0,
            f"{h.get('images', 0)} images, {h.get('decorative_images', 0)} decorative")
        row("5. HTML: page markers", True if h.get("pages") else "N/A", f"{h.get('pages', 0)} pages")
        if hr:
            imp = hr.info.get("violations_by_impact", {})
            row("5. HTML: axe-core WCAG 2.1 AA, no serious issues", hr.passed, ", ".join(f"{k}: {v}" for k, v in imp.items()) or "0 violations")
    row("6. Screen-reader user check before DOI", "TO DO", "see the checklist at the end")

    lines += ["## OpenScholar checklist", "", "| Requirement | Result | Notes |", "|---|---|---|"] + rows + [""]
    for key, r in results.items():
        lines.append(f"## {r.check}: {'PASS' if r.passed else 'FAIL'}")
        lines.append("")
        shown = [f for f in r.findings if f.level != "info"]
        if not shown:
            lines.append("No issues.")
        for f in shown:
            lines.append(f"- **{f.level.upper()} {f.code}**{' (' + f.where + ')' if f.where else ''}: {f.message}"
                         + (f"  \n  Fix: {f.fix}" if f.fix else ""))
        lines.append("")
    lines += ["## Still to do by a person", "",
              "- Open the PDF in **PAC 2024** and confirm 0 errors (PAC also checks that all content is tagged or an artifact, which our script cannot).",
              "- **Screen-reader check**: the PDF in **Firefox + JAWS** (or NVDA) - equations should be announced as maths and explorable "
              "(MathML from MSFT_MathML); the PDF in **Adobe Reader + JAWS**; the **HTML in Firefox/Chrome/Edge "
              "+ JAWS** - equations explorable with Math Viewer (Insert+Space, =); the EPUB in Thorium Reader (or Apple Books). In each: headings and TOC navigation, each image's alt text makes sense in context, each equation is read "
              "correctly, table headers are announced, page navigation works.",
              "- Read the alt text and figure descriptions against the images once more; automated tools can only check that they exist.", ""]
    (out / "report.md").write_text("\n".join(lines), encoding="utf-8")
    (out / "report.json").write_text(json.dumps({"builds": builds, "results": {k: v.to_dict() for k, v in results.items()}},
                                                indent=2, ensure_ascii=False, default=str), encoding="utf-8")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("docx")
    ap.add_argument("--meta")
    ap.add_argument("--out", required=True)
    ap.add_argument("--formats", default="epub,pdf,html")
    ap.add_argument("--no-page-list", action="store_true")
    ap.add_argument("--epub", help="a submitted EPUB to optimise instead of building one from Word")
    ap.add_argument("--name", help="output file base name (default: the docx name)")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")

    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    name = a.name or Path(a.docx).stem.replace(".fixed", "")
    meta = load_metadata(a.meta, a.docx)
    formats = {f.strip() for f in a.formats.split(",")}
    results, builds = {}, {}

    import check_docx
    results["word"] = check_docx.check(a.docx, a.meta)
    results["word"].print_summary()
    if not results["word"].passed:
        print("\nWord master has blocking errors - fix them first (inspect_docx.py / fix_docx.py). Report written.")
        write_report(out, name, meta, results, builds)
        sys.exit(1)

    if "pdf" in formats:
        import build_pdf, check_pdf
        pdf = out / f"{name}.pdf"
        builds["pdf"] = build_pdf.build(a.docx, str(pdf), meta)  # never raises on maths mismatch; checked below
        results["pdf"] = check_pdf.check(str(pdf), require_mathml=True)
        mt = builds["pdf"].get("maths", {})
        if mt.get("equations") and mt.get("tagged") != mt.get("equations"):
            # Never ship a PDF whose maths screen readers would read as loose glyphs.
            results["pdf"].add("error", "MATH-COUNT-MISMATCH",
                               f"Word file has {mt['equations']} equations but {mt.get('found', mt.get('tagged', 0))} maths "
                               "regions were found in the PDF, so no Formula tags (or MathML) were added.",
                               fix="See references/maths.md, 'count-mismatch case'; fix the Word file and rebuild.")
        results["pdf"].print_summary()
    if "epub" in formats:
        import build_epub
        epub = out / f"{name}.epub"
        builds["epub"] = build_epub.build(a.epub or a.docx, str(epub), meta, page_list=not a.no_page_list)
        results["ace"] = run_ace(epub, out / "ace")
        results["ace"].print_summary()

    if "html" in formats and not a.epub:
        import build_html
        htm = out / f"{name}.html"
        builds["html"] = build_html.build(a.docx, str(htm), meta, page_list=not a.no_page_list)
        results["html"] = build_html.check(str(htm))
        results["html"].print_summary()

    write_report(out, name, meta, results, builds)
    ok = all(r.passed for r in results.values())
    print(f"\n{'ALL AUTOMATIC CHECKS PASSED' if ok else 'SOME CHECKS FAILED'} - report: {out / 'report.md'}")
    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    main()
