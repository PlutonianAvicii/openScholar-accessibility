#!/usr/bin/env python3
"""PAC-style PDF/UA checks (scriptable stand-in for PAC; run PAC itself before approval).

  python check_pdf.py item.pdf [--json out.json] [--require-mathml]

Covers the Matterhorn Protocol checkpoints PAC reports most often:
  tagged + MarkInfo, PDF/UA identifier, title & DisplayDocTitle, /Lang, bookmarks,
  heading nesting, Figure/Formula alt text, Formula /ActualText and embedded MathML (/AF), table and list structure, role mapping,
  image-only (scanned) pages, embedded fonts and ToUnicode, annotation tab order,
  link descriptions, Suspects, encryption permissions.
Not covered (needs PAC / a human): that every piece of content is tagged or an
artifact, colour contrast, meaningful alt text, logical reading order quality.
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from _common import Result  # noqa: E402

import pikepdf
from pikepdf import Name
from lxml import etree

import pdf_math  # noqa: E402

STANDARD = set("""Document Part Art Sect Div BlockQuote Caption TOC TOCI Index NonStruct Private P H H1 H2 H3 H4 H5 H6
L LI Lbl LBody Table TR TH TD THead TBody TFoot Span Quote Note Reference BibEntry Code Link Annot Ruby RB RT RP
Warichu WT WP Figure Formula Form Artifact""".split())
TEXT_OPS = {"Tj", "TJ", "'", '"'}


def name(o) -> str:
    return str(o)[1:] if isinstance(o, pikepdf.Name) else str(o)


def walk_struct(elem, rolemap, visit, depth=0, parent=None):
    if not isinstance(elem, pikepdf.Dictionary):
        return
    s = elem.get("/S")
    if s is not None:
        raw = name(s)
        std = raw
        seen = set()
        while std not in STANDARD and rolemap is not None and Name("/" + std) in rolemap and std not in seen:
            seen.add(std)
            std = name(rolemap[Name("/" + std)])
        visit(elem, raw, std, parent)
    kids = elem.get("/K")
    if kids is None:
        return
    if not isinstance(kids, pikepdf.Array):
        kids = [kids]
    for k in kids:
        if isinstance(k, pikepdf.Dictionary) and k.get("/Type") not in (Name.MCR, Name.OBJR):
            walk_struct(k, rolemap, visit, depth + 1, elem if s is not None else parent)


def has_text(resources, stream_obj, depth=0) -> tuple[bool, bool]:
    """(has text operators, has image XObjects) for a content stream, following form XObjects."""
    text = image = False
    try:
        ops = pikepdf.parse_content_stream(stream_obj)
    except Exception:  # noqa: BLE001
        return True, False  # can't parse: don't raise a false alarm
    xobjs = resources.get("/XObject", {}) if resources is not None else {}
    for operands, op in ops:
        o = str(op)
        if o in TEXT_OPS:
            text = True
        elif o == "Do" and operands:
            xo = xobjs.get(operands[0]) if xobjs else None
            if xo is None:
                continue
            st = xo.get("/Subtype")
            if st == Name.Image:
                image = True
            elif st == Name.Form and depth < 5:
                t, i = has_text(xo.get("/Resources", resources), xo, depth + 1)
                text |= t
                image |= i
        if text and image:
            break
    return text, image


def font_problems(pdf) -> tuple[set, set]:
    not_embedded, no_unicode = set(), set()
    seen = set()
    for page in pdf.pages:
        fonts = (page.get("/Resources") or {}).get("/Font") or {}
        for _, f in fonts.items():
            if f.objgen in seen:
                continue
            seen.add(f.objgen)
            sub = f.get("/Subtype")
            base = name(f.get("/BaseFont", "?"))
            if sub == Name.Type3:
                continue
            desc = None
            if sub == Name.Type0:
                df = f.DescendantFonts[0]
                desc = df.get("/FontDescriptor")
                if f.get("/ToUnicode") is None:
                    no_unicode.add(base)
            else:
                desc = f.get("/FontDescriptor")
                enc = f.get("/Encoding")
                if f.get("/ToUnicode") is None and enc is None and desc is not None and int(desc.get("/Flags", 0)) & 4:
                    no_unicode.add(base)  # symbolic font with no unicode map
            if desc is None or not any(k in desc for k in ("/FontFile", "/FontFile2", "/FontFile3")):
                not_embedded.add(base)
    return not_embedded, no_unicode


def check(pdf_path: str, require_mathml: bool = False) -> Result:
    """require_mathml: a Formula without embedded MathML (/AF) is an error, not a warning
    (publish.py sets this; for PDFs made elsewhere it is advisory)."""
    res = Result("PDF/UA (PAC-style)")
    pdf = pikepdf.open(pdf_path)
    root = pdf.Root
    res.info["pages"] = len(pdf.pages)

    # --- document level ---------------------------------------------------------
    if pdf.is_encrypted:
        p = pdf.allow
        if not p.accessibility:
            res.add("error", "ENCRYPT", "Encryption blocks assistive technology access.", fix="Remove the security restrictions.")
    mi = root.get("/MarkInfo")
    sroot = root.get("/StructTreeRoot")
    if sroot is None or mi is None or not mi.get("/Marked"):
        res.add("error", "TAGGED", "PDF is not tagged (no structure tree or MarkInfo/Marked is false).",
                fix="Export from Word with 'Document structure tags for accessibility' ticked (build_pdf.py does this).")
    if mi is not None and mi.get("/Suspects"):
        res.add("error", "SUSPECTS", "MarkInfo/Suspects is true (tagging is flagged as unreliable).")

    with pdf.open_metadata() as xmp:
        part = xmp.get("pdfuaid:part")
        xtitle = xmp.get("dc:title")
    if str(part) != "1":
        res.add("error", "PDFUA-ID", "XMP metadata has no PDF/UA identifier (pdfuaid:part=1).", fix="Run build_pdf.py --postprocess-only.")
    if not xtitle:
        res.add("error", "TITLE", "No dc:title in XMP metadata.", fix="Set the title in metadata.json and rebuild.")
    vp = root.get("/ViewerPreferences")
    if vp is None or not vp.get("/DisplayDocTitle"):
        res.add("error", "DISPLAY-TITLE", "ViewerPreferences/DisplayDocTitle is not true (window shows file name, not title).")
    lang = root.get("/Lang")
    if not lang or not str(lang).strip():
        res.add("error", "LANG", "No document language (/Lang) set.")
    res.info["lang"] = str(lang) if lang else None
    res.info["title"] = str(xtitle) if xtitle else None

    # --- structure tree ----------------------------------------------------------
    headings, figures_no_alt, formulas_no_alt, nonstd = [], 0, 0, set()
    formulas_no_actual = []
    formulas_no_mathml, formulas_bad_mathml, formulas_af, formulas_semantics = [], [], [], []
    tables = {"count": 0, "no_th": 0, "bad_rows": 0}
    lists = {"count": 0, "bad": 0}
    counts = {}
    if sroot is not None:
        rolemap = sroot.get("/RoleMap")

        def visit(el, raw, std, parent):
            nonlocal figures_no_alt, formulas_no_alt
            counts[std] = counts.get(std, 0) + 1
            if std not in STANDARD:
                nonstd.add(raw)
            if std in ("H1", "H2", "H3", "H4", "H5", "H6", "H"):
                headings.append(std)
            if std == "Figure" and not (el.get("/Alt") or el.get("/ActualText")):
                figures_no_alt += 1
            if std == "Formula" and not el.get("/Alt"):
                formulas_no_alt += 1  # PDF/UA requires /Alt specifically
            if std == "Formula" and el.get("/ActualText"):
                formulas_no_actual.append(1)  # (now: formulas WITH /ActualText)
            if std == "Formula" and "/AF" in el:
                formulas_af.append(1)
            if std == "Formula":
                mm = pdf_math.msft_mathml(el)
                if mm is None:
                    formulas_no_mathml.append(1)
                else:
                    try:
                        r = etree.fromstring(mm.encode("utf-8"))
                        if etree.QName(r).localname != "math" or etree.QName(r).namespace != pdf_math.MATHML_NS:
                            formulas_bad_mathml.append(1)
                        elif r.find(".//{%s}semantics" % pdf_math.MATHML_NS) is not None:
                            formulas_semantics.append(1)
                    except etree.XMLSyntaxError:
                        formulas_bad_mathml.append(1)
            if std == "Table":
                tables["count"] += 1
                found_th = []

                def find_th(e, r, s, p):
                    if s == "TH":
                        found_th.append(1)
                    if s == "TR":
                        kids = e.get("/K")
                        kids = kids if isinstance(kids, pikepdf.Array) else [kids]
                        for k in kids:
                            if isinstance(k, pikepdf.Dictionary) and k.get("/S") is not None:
                                ks = name(k.S)
                                ks = name(rolemap[Name("/" + ks)]) if rolemap is not None and ks not in STANDARD and Name("/" + ks) in rolemap else ks
                                if ks not in ("TH", "TD"):
                                    tables["bad_rows"] += 1
                walk_struct(el, rolemap, find_th)
                if not found_th:
                    tables["no_th"] += 1
            if std == "L":
                lists["count"] += 1
                kids = el.get("/K")
                kids = kids if isinstance(kids, pikepdf.Array) else ([kids] if kids is not None else [])
                for k in kids:
                    if isinstance(k, pikepdf.Dictionary) and k.get("/S") is not None:
                        ks = name(k.S)
                        if rolemap is not None and ks not in STANDARD and Name("/" + ks) in rolemap:
                            ks = name(rolemap[Name("/" + ks)])
                        if ks not in ("LI", "Caption", "L"):
                            lists["bad"] += 1

        walk_struct(sroot, rolemap, visit)
    res.info["structure"] = counts

    if nonstd:
        res.add("error", "ROLEMAP", f"Non-standard structure types without a role mapping: {', '.join(sorted(nonstd))}")
    if figures_no_alt:
        res.add("error", "FIGURE-ALT", f"{figures_no_alt} Figure tag(s) without alternative text.",
                fix="Add alt text in Word (or mark decorative so Word exports it as an artifact) and rebuild.")
    if formulas_no_alt:
        res.add("error", "FORMULA-ALT", f"{formulas_no_alt} Formula tag(s) without alternative text (/Alt).")
    # Locked format (verified with JAWS): Formula + /Alt + MSFT_MathML, nothing else.
    lvl = "error" if require_mathml else "warning"
    if formulas_no_mathml:
        res.add(lvl, "FORMULA-MATHML",
                f"{len(formulas_no_mathml)} of {counts.get('Formula', 0)} Formula tag(s) have no MathML in Word's format "
                "(/A << /O /MSFT_Office /MSFT_MathML ... >>); JAWS can then only speak /Alt, not explore the maths.",
                fix="Rebuild with build_pdf.py (it adds MSFT_MathML to every Formula).")
    if formulas_no_actual:
        res.add(lvl, "FORMULA-ACTUALTEXT", f"{len(formulas_no_actual)} Formula tag(s) have /ActualText; the verified format (Word's) "
                "has none, and /ActualText can replace the MathML for assistive technology.", fix="Rebuild with build_pdf.py defaults.")
    if formulas_semantics:
        res.add("error", "FORMULA-MATHML-SEMANTICS", f"{len(formulas_semantics)} Formula MathML(s) use a <semantics> wrapper; "
                "Firefox's PDF viewer leaves it empty and JAWS reads the equation as 'blank'.",
                fix="Rebuild with build_pdf.py (it writes presentation-only MathML).")
    if formulas_af:
        res.add(lvl, "FORMULA-AF", f"{len(formulas_af)} Formula tag(s) carry a PDF 2.0 /AF MathML file; Firefox prefers it "
                "over MSFT_MathML, and the verified format (Word's) has none.", fix="Rebuild with build_pdf.py defaults.")
    if formulas_bad_mathml:
        res.add("error", "FORMULA-MATHML-INVALID", f"{len(formulas_bad_mathml)} embedded MathML file(s) are not well-formed "
                "MathML (<math> in the MathML namespace).")
    if sroot is not None:
        n = pdf_math.math_mcids_outside_formula(pdf)
        res.info["formulas"] = counts.get("Formula", 0)
        if n:
            # Stricter than PAC (which passes this): untagged maths is read as loose glyphs.
            res.add("error", "MATH-UNTAGGED", f"{n} marked-content sequence(s) with maths-font text are not inside a Formula tag; "
                    "screen readers will read the glyphs linearly (fractions, powers and roots are lost).",
                    fix="Rebuild with build_pdf.py (it adds Formula tags with spoken alt text); if it reports a count "
                        "mismatch see references/maths.md.")
    if tables["no_th"]:
        res.add("error", "TABLE-TH", f"{tables['no_th']} of {tables['count']} table(s) have no header cells (TH).",
                fix="Mark the first row as a header row in Word and rebuild.")
    if tables["bad_rows"]:
        res.add("error", "TABLE-STRUCT", f"{tables['bad_rows']} table row child element(s) that are not TH/TD.")
    if lists["bad"]:
        res.add("error", "LIST-STRUCT", f"{lists['bad']} list child element(s) that are not LI.")

    if headings:
        if "H" in headings and any(h != "H" for h in headings):
            res.add("error", "HEAD-MIXED", "Both generic H and numbered H1-H6 headings are used.")
        nums = [int(h[1]) for h in headings if h != "H"]
        if nums and nums[0] != 1:
            res.add("warning", "HEAD-FIRST", f"First heading is H{nums[0]}, not H1.")
        prev = 0
        for n in nums:
            if prev and n > prev + 1:
                res.add("error", "HEAD-SKIP", f"Heading level skipped: H{prev} followed by H{n}.")
                break
            prev = n
    elif sroot is not None:
        res.add("warning", "HEAD-NONE", "No headings in the tag tree; navigation will be poor.")
    res.info["headings"] = len(headings)

    # --- bookmarks ----------------------------------------------------------------
    with pdf.open_outline() as outline:
        nb = len(outline.root)
    res.info["bookmarks_top_level"] = nb
    if headings and nb == 0:
        res.add("error", "BOOKMARKS", "Document has headings but no bookmarks.",
                fix="Export with 'Create bookmarks using: Headings' (build_pdf.py does this).")

    # --- pages ---------------------------------------------------------------------
    image_only = []
    for i, page in enumerate(pdf.pages, 1):
        t, img = has_text(page.get("/Resources"), page)
        if img and not t:
            image_only.append(i)
        annots = page.get("/Annots") or []
        if annots and page.obj.get("/Tabs") != Name.S:
            res.add("error", "TABS", f"Page {i} has annotations but tab order is not structure order (/Tabs /S).")
        for a in annots:
            st = a.get("/Subtype")
            if st in (Name.Popup,) or (a.get("/F") is not None and int(a.F) & 2):
                continue
            if st == Name.Link and not a.get("/Contents"):
                res.add("warning", "LINK-DESC", f"Link annotation on page {i} has no /Contents description.")
            if st not in (Name.Popup,) and a.get("/StructParent") is None and sroot is not None:
                res.add("error", "ANNOT-TAG", f"{name(st)} annotation on page {i} is not in the tag tree.")
    if image_only:
        res.add("error", "IMAGE-ONLY", f"Page(s) with images but no real text (scanned?): {image_only}",
                fix="Replace scans with the original text, or OCR and re-tag before submission.")
    blank = [i for i, p in enumerate(pdf.pages, 1) if not has_text(p.get("/Resources"), p)[0] and not has_text(p.get("/Resources"), p)[1]]
    if blank:
        res.add("info", "BLANK", f"Page(s) with no text or images: {blank}")

    ne, nu = font_problems(pdf)
    if ne:
        res.add("error", "FONT-EMBED", f"Font(s) not embedded: {', '.join(sorted(ne))}",
                fix="Use embeddable fonts; in Word: File > Options > Save > Embed fonts.")
    if nu:
        res.add("warning", "FONT-UNICODE", f"Font(s) without a Unicode mapping (text may not be read correctly): {', '.join(sorted(nu))}")
    return res


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pdf")
    ap.add_argument("--json")
    ap.add_argument("--require-mathml", action="store_true", help="Formula tags without embedded MathML are errors")
    a = ap.parse_args()
    res = check(a.pdf, require_mathml=a.require_mathml)
    res.print_summary()
    print("  info:", {k: v for k, v in res.info.items() if k != "structure"})
    print("  tags:", res.info.get("structure"))
    if a.json:
        res.save(a.json)
    sys.exit(0 if res.passed else 1)


if __name__ == "__main__":
    main()
