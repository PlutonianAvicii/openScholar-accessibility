#!/usr/bin/env python3
"""Audit a Word master file (.docx) before conversion.

Everything downstream (EPUB, PDF, HTML) inherits its structure from the Word file,
so problems are cheapest to fix here.

Usage: python check_docx.py master.docx [--meta metadata.json] [--json out.json]
Exit code 1 if blocking errors were found.
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from _common import Result, load_metadata, missing_metadata  # noqa: E402

import docx  # python-docx
from docx.oxml.ns import qn

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "v": "urn:schemas-microsoft-com:vml",
    "adec": "http://schemas.microsoft.com/office/drawing/2017/decorative",
}
VAGUE_LINKS = {"click here", "here", "link", "read more", "more", "this", "this link", "website"}
HEADING_RE = re.compile(r"^(heading|Ã¼berschrift|titre|tÃ­tulo|kop)\s*(\d)$", re.I)


def heading_level(p) -> int | None:
    """Built-in heading level of a paragraph, or None. 0 = Title style."""
    name = (p.style.name if p.style is not None else "") or ""
    if name.lower() == "title":
        return 0
    m = HEADING_RE.match(name.strip())
    if m:
        return int(m.group(2))
    # Custom style based on a heading / with an outline level still counts structurally.
    ppr = p._p.pPr
    if ppr is not None:
        ol = ppr.find(qn("w:outlineLvl"))
        if ol is not None and ol.get(qn("w:val")) not in (None, "9"):
            return int(ol.get(qn("w:val"))) + 1
    return None


def has(el, tag) -> bool:
    return next(el.iter(tag), None) is not None


def text_of(el) -> str:
    return "".join(t.text or "" for t in el.iter(qn("w:t"))).strip()


def looks_like_fake_heading(p) -> bool:
    txt = p.text.strip()
    if not txt or len(txt) > 90 or txt.endswith((".", ":", ";", ",")):
        return False
    runs = [r for r in p.runs if r.text.strip()]
    if not runs:
        return False
    all_bold = all(r.bold for r in runs)
    big = all(r.font.size is not None and r.font.size.pt >= 14 for r in runs)
    return all_bold or big


def check(docx_path: str, meta_path: str | None = None) -> Result:
    res = Result("Word master file")
    d = docx.Document(docx_path)
    body = d.element.body
    meta = load_metadata(meta_path, docx_path)

    # --- document properties -------------------------------------------------
    cp = d.core_properties
    if not cp.title:
        if meta.get("title"):
            res.add("warning", "DOC-TITLE", "Word 'Title' property is empty; the metadata title will be written into the outputs.",
                    fix="Set File > Info > Properties > Title (fix_docx.py --title).")
        else:
            res.add("error", "DOC-TITLE", "No document title in Word properties or metadata.",
                    fix="Set File > Info > Properties > Title, or 'title' in metadata.json.")
    lang = None
    styles_el = d.styles.element
    lang_el = styles_el.find(".//w:docDefaults//w:lang", NS)
    if lang_el is not None:
        lang = lang_el.get(qn("w:val"))
    res.info["word_default_language"] = lang
    if not (lang or meta.get("language")):
        res.add("error", "DOC-LANG", "No document language set.",
                fix="Review > Language > Set Proofing Language, or 'language' in metadata.json (e.g. en-GB).")
    elif meta.get("language") and lang and lang.split("-")[0].lower() != meta["language"].split("-")[0].lower():
        res.add("warning", "DOC-LANG", f"Word default language ({lang}) differs from metadata language ({meta['language']}).")

    for key in missing_metadata(meta):
        res.add("error", "META-" + key.upper(), f"Submission metadata is missing '{key}'.",
                fix="Ask the submitter; checklist section 1 requires it.")

    # --- headings ---------------------------------------------------------------
    paragraphs = [docx.text.paragraph.Paragraph(p, d) for p in body.iter(qn("w:p"))]
    in_table = {id(p) for tbl in body.iter(qn("w:tbl")) for p in tbl.iter(qn("w:p"))}
    levels = []
    prev = 0
    fake = 0
    for i, p in enumerate(paragraphs):
        lvl = heading_level(p)
        if lvl is None:
            if id(p._p) not in in_table and looks_like_fake_heading(p):
                fake += 1
                if fake <= 5:
                    res.add("warning", "HEAD-FAKE", f"Looks like a heading but uses style '{p.style.name}': \"{p.text.strip()[:60]}\"",
                            where=f"paragraph {i+1}", fix="Apply the built-in Heading style that matches its level.")
            continue
        if lvl == 0:
            continue
        if not p.text.strip():
            res.add("warning", "HEAD-EMPTY", "Empty heading paragraph (screen readers announce a blank heading).", where=f"paragraph {i+1}")
            continue
        levels.append(lvl)
        if prev == 0 and lvl != 1:
            res.add("error", "HEAD-FIRST", f"First heading is Heading {lvl}, should be Heading 1: \"{p.text[:60]}\"", where=f"paragraph {i+1}")
        elif prev and lvl > prev + 1:
            res.add("error", "HEAD-SKIP", f"Heading level jumps from {prev} to {lvl}: \"{p.text[:60]}\"", where=f"paragraph {i+1}",
                    fix=f"Use Heading {prev+1} here (or add the missing level).")
        prev = lvl
    if fake > 5:
        res.add("warning", "HEAD-FAKE", f"...and {fake-5} more paragraphs that look like headings.")
    if not levels:
        res.add("error", "HEAD-NONE", "No built-in headings found; the TOC, bookmarks and navigation will be empty.",
                fix="Apply Heading 1/2/3 styles to section titles.")
    res.info["headings"] = len(levels)

    # --- images -------------------------------------------------------------------
    images = 0
    for n, dp in enumerate(body.iter(f"{{{NS['wp']}}}docPr"), 1):
        images += 1
        decorative = dp.find(".//adec:decorative", NS)
        is_dec = decorative is not None and decorative.get("val") in ("1", "true")
        alt = (dp.get("descr") or "").strip()
        name = dp.get("name") or f"image {n}"
        if is_dec:
            continue
        if not alt:
            res.add("error", "IMG-ALT", f"Image has no alt text: {name}", where=f"image {n}",
                    fix="Right-click > View Alt Text, describe it, or tick 'Mark as decorative' (fix_docx.py --alt/--decorative).")
        elif re.search(r"\.(png|jpe?g|gif|emf|wmf|tiff?)$", alt, re.I) or alt.lower().startswith(("a picture containing", "image of", "picture of")) \
                or "automatically generated" in alt.lower():
            res.add("warning", "IMG-ALT-QUALITY", f"Alt text looks auto-generated or like a filename: \"{alt[:60]}\"", where=f"image {n}",
                    fix="Write alt text that conveys the image's purpose in context.")
        elif len(alt) > 250:
            res.add("warning", "IMG-ALT-LONG", f"Alt text is {len(alt)} characters; put long descriptions in the body text or a caption.", where=f"image {n}")
    for n, shape in enumerate(body.iter(f"{{{NS['v']}}}imagedata"), 1):
        images += 1
        parent = shape.getparent()
        if not (parent.get("alt") or "").strip():
            res.add("error", "IMG-ALT", "Legacy (VML) image without alt text.", where=f"legacy image {n}")
    anchors = len(list(body.iter(f"{{{NS['wp']}}}anchor")))
    if anchors:
        res.add("warning", "IMG-FLOAT", f"{anchors} floating object(s) (not 'In Line with Text'); their reading order is unreliable in PDF/EPUB.",
                fix="Set Wrap Text > In Line with Text.")
    res.info["images"] = images

    # --- text boxes ---------------------------------------------------------------
    tbx = len(list(body.iter(qn("w:txbxContent"))))
    if tbx:
        res.add("warning", "TEXTBOX", f"{tbx} text box(es); their content is often lost or out of order in EPUB/HTML and the PDF tag tree.",
                fix="Move the text into normal paragraphs.")

    # --- tables -------------------------------------------------------------------
    tables = list(body.iter(qn("w:tbl")))
    for n, tbl in enumerate(tables, 1):
        if tbl.getparent().tag == qn("w:tc"):
            res.add("warning", "TABLE-NESTED", "Nested table; screen readers handle these badly.", where=f"table {n}")
            continue
        rows = tbl.findall(qn("w:tr"))
        if not rows:
            continue
        first = rows[0]
        hdr = first.find(f"{qn('w:trPr')}/{qn('w:tblHeader')}")
        if hdr is None or hdr.get(qn("w:val")) in ("0", "false"):
            res.add("error", "TABLE-HEADER", f"Table has no header row (\"{text_of(first)[:50]}\").", where=f"table {n}",
                    fix="Select first row > Table Properties > Row > 'Repeat as header row at the top of each page' (fix_docx.py --table-headers).")
        else:
            look = tbl.find(f"{qn('w:tblPr')}/{qn('w:tblLook')}")
            first_row = look is None or look.get(qn("w:firstRow")) == "1" or (
                look.get(qn("w:firstRow")) is None and int(look.get(qn("w:val"), "0") or "0", 16) & 0x20)
            if not first_row:
                res.add("error", "TABLE-HEADER-LOOK", "Header row repeats, but the 'Header Row' table-style option is off, "
                        "so Word's PDF export tags the first row as ordinary cells (no TH).", where=f"table {n}",
                        fix="Table Design > tick 'Header Row' (fix_docx.py --table-headers does both).")
        if has(tbl, qn("w:vMerge")) or has(tbl, qn("w:gridSpan")):
            res.add("warning", "TABLE-MERGED", "Table has merged cells; check header/cell associations by hand.", where=f"table {n}")
        if len(rows) == 1 or all(len(r.findall(qn("w:tc"))) == 1 for r in rows):
            res.add("warning", "TABLE-LAYOUT", "Table looks like it is used for layout (one row or one column).", where=f"table {n}")
    res.info["tables"] = len(tables)

    # --- maths -------------------------------------------------------------------
    maths = len(list(body.iter(f"{{{NS['m']}}}oMath")))
    res.info["equations"] = maths
    ole = len(list(body.iter(qn("w:object"))))
    if ole:
        res.add("warning", "MATH-OLE", f"{ole} embedded object(s) (often old Equation Editor/MathType). These convert as images, not MathML.",
                fix="Convert to Word's built-in equations (Insert > Equation) so they become MathML.")

    # --- links -------------------------------------------------------------------
    for hl in body.iter(qn("w:hyperlink")):
        t = text_of(hl)
        if t.lower() in VAGUE_LINKS:
            res.add("warning", "LINK-TEXT", f"Link text \"{t}\" doesn't say where it goes.")
        elif re.match(r"^https?://\S{40,}$", t):
            res.add("warning", "LINK-URL", f"Long bare URL as link text: {t[:50]}...", fix="Use descriptive link text.")

    # --- lists & spacing -----------------------------------------------------------
    manual = 0
    empties = run = 0
    for p in paragraphs:
        txt = p.text
        has_num = p._p.pPr is not None and p._p.pPr.find(qn("w:numPr")) is not None
        if not has_num and heading_level(p) is None and re.match(r"^\s*([â€¢\-â€“â–ª*]|\(?\d{1,2}[.)])\s+\S", txt) and "List" not in (p.style.name or ""):
            manual += 1
        if not txt.strip() and not has(p._p, qn("w:drawing")) and not has(p._p, f"{{{NS['m']}}}oMath"):
            run += 1
            if run == 3:
                empties += 1
        else:
            run = 0
    if manual:
        res.add("warning", "LIST-MANUAL", f"{manual} paragraph(s) typed as list items (manual bullets/numbers) instead of real lists.",
                fix="Use the Bullets/Numbering buttons.")
    if empties:
        res.add("warning", "SPACING", f"{empties} run(s) of 3+ empty paragraphs used for spacing.", fix="Use paragraph spacing or page breaks.")

    # --- revisions -----------------------------------------------------------------
    revs = len(list(body.iter(qn("w:ins")))) + len(list(body.iter(qn("w:del"))))
    if revs:
        res.add("error", "TRACKED", f"{revs} tracked change(s) still in the file.", fix="Accept or reject all changes before conversion.")
    if any(rel.reltype.endswith("/comments") for rel in d.part.rels.values()):
        res.add("warning", "COMMENTS", "Document contains comments; remove them before publishing.")

    # --- pagination ----------------------------------------------------------------
    res.info["manual_page_breaks"] = sum(1 for br in body.iter(qn("w:br")) if br.get(qn("w:type")) == "page")
    res.info["metadata"] = meta
    return res


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("docx")
    ap.add_argument("--meta")
    ap.add_argument("--json")
    a = ap.parse_args()
    res = check(a.docx, a.meta)
    res.print_summary()
    if a.json:
        res.save(a.json)
    sys.exit(0 if res.passed else 1)


if __name__ == "__main__":
    main()
