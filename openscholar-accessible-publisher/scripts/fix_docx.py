#!/usr/bin/env python3
"""Apply an accessibility fix plan to a Word master and save a NEW .docx.

  python fix_docx.py master.docx --plan plan.json --out master.fixed.docx

The plan is JSON written by the reviewer (person or AI agent) after running inspect_docx.py and looking at
the images. Every key is optional:

{
  "title": "Document title", "language": "en-GB",
  "authors": ["A. Author"], "keywords": ["k1", "k2"],
  "images": [
    {"image": 1, "alt": "Short description of what the image conveys",
     "long_description": "Optional: full description of a complex chart, inserted as text after the figure/caption"},
    {"image": 2, "decorative": true},
    {"image": 3, "latex": "s = ut + \\frac{1}{2}at^{2}"}          # equation picture -> native equation
  ],
  "math": [
    {"paragraph": 14, "match": "E = mc2", "latex": "E = mc^{2}"},  # part of a paragraph -> inline equation
    {"paragraph": 18, "latex": "x = \\frac{-b \\pm \\sqrt{b^2-4ac}}{2a}"}  # no match = whole paragraph, display
  ],
  "table_headers": true,             # or a list of table numbers
  "headings": [{"paragraph": 3, "level": 1}]
}

Paragraph and image numbers come from inspect_docx.py. "match" is the paragraph's
plain text as inspect_docx.py prints it in "text" (superscripts are plain characters);
whitespace differences are ignored.
LaTeX is turned into Word equations (OMML) by pandoc, so they become MathML in
EPUB/HTML and real equations in the PDF.
"""
from __future__ import annotations

import argparse
import copy
import json
import sys
import tempfile
from pathlib import Path

import docx
from docx.oxml import parse_xml
from docx.oxml.ns import qn, nsdecls
from docx.enum.style import WD_STYLE_TYPE

NS_M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NS_WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
DECORATIVE_EXT = ('<a:extLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                  '<a:ext uri="{C183D7F6-B498-43B3-948B-1728B52AA6E4}">'
                  '<adec:decorative xmlns:adec="http://schemas.microsoft.com/office/drawing/2017/decorative" val="1"/>'
                  '</a:ext></a:extLst>')


# ------------------------------------------------------------------ LaTeX -> OMML
def latex_to_omml(items: list[tuple[str, bool]]) -> list:
    """Convert [(latex, display)] to OMML elements (m:oMathPara for display, m:oMath inline)."""
    import pypandoc
    md = []
    for k, (tex, display) in enumerate(items):
        md.append(f"@@EQ{k}@@")
        md.append(f"$${tex}$$" if display else f"${tex}$")
    tmp = Path(tempfile.mkdtemp(prefix="osa11y-omml-")) / "eq.docx"
    pypandoc.convert_text("\n\n".join(md), "docx", format="markdown", outputfile=str(tmp))
    body = docx.Document(str(tmp)).element.body
    found: dict[int, object] = {}
    current = None
    for p in body.iter(qn("w:p")):
        txt = "".join(t.text or "" for t in p.iter(qn("w:t")))
        if txt.startswith("@@EQ") and txt.endswith("@@"):
            current = int(txt[4:-2])
            continue
        if current is None:
            continue
        el = p.find(f"{{{NS_M}}}oMathPara") if items[current][1] else None
        if el is None:
            el = p.find(f".//{{{NS_M}}}oMath")
            if el is not None and items[current][1]:
                wrapper = parse_xml(f'<m:oMathPara {nsdecls("m")}/>')
                wrapper.append(copy.deepcopy(el))
                el = wrapper
        if el is not None:
            found[current] = copy.deepcopy(el)
        current = None
    missing = [items[k][0] for k in range(len(items)) if k not in found]
    if missing:
        raise SystemExit("pandoc could not convert this LaTeX (check the syntax): " + " | ".join(missing))
    return [found[k] for k in range(len(items))]


# ------------------------------------------------------------------ helpers
def in_math(el) -> bool:
    return any(a.tag in (f"{{{NS_M}}}oMath", f"{{{NS_M}}}oMathPara") for a in el.iterancestors())


def text_runs(p):
    return [r for r in p.iter(qn("w:r")) if not in_math(r)]


def run_text(r) -> str:
    return "".join(t.text or "" for t in r.iter(qn("w:t")))


def set_run_text(r, text: str):
    for t in list(r.iter(qn("w:t"))):
        t.getparent().remove(t)
    if text:
        t = r.makeelement(qn("w:t"), {})
        t.text = text
        t.set(XML_SPACE, "preserve")
        r.append(t)


def locate(p, match: str):
    """Find match (ignoring whitespace) in the paragraph's runs.
    Returns (start_run_idx, start_off, end_run_idx, end_off_exclusive, covers_all) or None."""
    runs = text_runs(p)
    chars = [(c, ri, ci) for ri, r in enumerate(runs) for ci, c in enumerate(run_text(r)) if not c.isspace()]
    hay = "".join(c for c, _, _ in chars)
    needle = "".join(match.split())
    pos = hay.find(needle)
    if pos < 0 or not needle:
        return None
    s = chars[pos]
    e = chars[pos + len(needle) - 1]
    return s[1], s[2], e[1], e[2] + 1, (pos == 0 and len(needle) == len(hay))


def replace_paragraph_with(p, omml):
    for child in list(p):
        if child.tag != qn("w:pPr"):
            p.remove(child)
    p.append(omml)


def replace_span(p, loc, omml):
    runs = text_runs(p)
    si, so, ei, eo, _ = loc
    start, end = runs[si], runs[ei]
    s_text, e_text = run_text(start), run_text(end)
    if si == ei:
        suffix = copy.deepcopy(start)
        set_run_text(start, s_text[:so])
        set_run_text(suffix, s_text[eo:])
        start.addnext(omml)
        omml.addnext(suffix)
    else:
        set_run_text(start, s_text[:so])
        set_run_text(end, e_text[eo:])
        for r in runs[si + 1:ei]:
            r.getparent().remove(r)
        start.addnext(omml)
    for r in (start, end):
        if r.getparent() is not None and not run_text(r) and r.find(qn("w:drawing")) is None and r.find(qn("w:tab")) is None:
            r.getparent().remove(r)


def ensure_heading_style(d, level: int):
    name = f"Heading {level}"
    try:
        return d.styles[name]
    except KeyError:
        st = d.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        st.base_style = d.styles["Normal"]
        ppr = st.element.get_or_add_pPr()
        ppr.append(parse_xml(f'<w:outlineLvl {nsdecls("w")} w:val="{level-1}"/>'))
        st.font.bold = True
        return st


# ------------------------------------------------------------------ main
def apply(src: str, plan: dict, out: str) -> list[str]:
    d = docx.Document(src)
    body = d.element.body
    paras = list(body.iter(qn("w:p")))   # numbering fixed BEFORE any change
    docprs = list(body.iter(f"{{{NS_WP}}}docPr"))
    log = []

    # metadata
    cp = d.core_properties
    if plan.get("title"):
        cp.title = plan["title"]; log.append("title set")
    if plan.get("authors"):
        cp.author = "; ".join(plan["authors"]); log.append("authors set")
    if plan.get("keywords"):
        cp.keywords = "; ".join(plan["keywords"]); log.append("keywords set")
    if plan.get("language"):
        cp.language = plan["language"]
        rpr = d.styles.element.find(f"{qn('w:docDefaults')}/{qn('w:rPrDefault')}/{qn('w:rPr')}")
        if rpr is not None:
            lang = rpr.find(qn("w:lang"))
            if lang is None:
                lang = parse_xml(f'<w:lang {nsdecls("w")}/>'); rpr.append(lang)
            lang.set(qn("w:val"), plan["language"])
        log.append(f"language {plan['language']}")

    # collect equations to convert (one pandoc call)
    jobs = []  # (kind, target, latex, display, match)
    text_jobs = []
    for m in plan.get("math", []):
        p = paras[m["paragraph"] - 1]
        if m.get("match"):
            loc = locate(p, m["match"])
            if loc is None:
                raise SystemExit(f"paragraph {m['paragraph']}: text {m['match']!r} not found "
                                 f"(paragraph text: {''.join(run_text(r) for r in text_runs(p))!r})")
            display = m.get("display", loc[4])
            pos = "".join("".join(run_text(r) for r in text_runs(p)).split()).find("".join(m["match"].split()))
        else:
            display, pos = m.get("display", True), 0
        text_jobs.append((m["paragraph"], -pos, ("text", p, m["latex"], display, m.get("match"))))
    # Several formulas in one paragraph: replace right-to-left so earlier positions stay valid.
    jobs = [j for _, _, j in sorted(text_jobs, key=lambda t: (t[0], t[1]))]
    for im in plan.get("images", []):
        if im.get("latex"):
            dp = docprs[im["image"] - 1]
            run = next(a for a in dp.iterancestors() if a.tag == qn("w:r"))
            p = next(a for a in run.iterancestors() if a.tag == qn("w:p"))
            alone = not "".join(run_text(r) for r in text_runs(p)).strip() and len(list(p.iter(qn("w:drawing")))) == 1
            jobs.append(("image", (p, run), im["latex"], im.get("display", alone), None))
    ommls = latex_to_omml([(j[2], j[3]) for j in jobs]) if jobs else []

    # images: alt text / decorative / long description (before structural changes)
    insert_after = []
    for im in plan.get("images", []):
        if im.get("latex"):
            continue
        dp = docprs[im["image"] - 1]
        if im.get("decorative"):
            dp.set("descr", "")
            if dp.find(".//{http://schemas.microsoft.com/office/drawing/2017/decorative}decorative") is None:
                dp.append(parse_xml(DECORATIVE_EXT))
            log.append(f"image {im['image']}: decorative")
        if im.get("alt"):
            dp.set("descr", im["alt"].strip())
            log.append(f"image {im['image']}: alt text ({len(im['alt'])} chars)")
        if im.get("long_description"):
            p = next(a for a in dp.iterancestors() if a.tag == qn("w:p"))
            nxt = p.getnext()
            anchor = p
            if nxt is not None and nxt.tag == qn("w:p"):
                st = nxt.find(f"{qn('w:pPr')}/{qn('w:pStyle')}")
                if st is not None and "caption" in (st.get(qn("w:val")) or "").lower():
                    anchor = nxt
            insert_after.append((anchor, im["long_description"], im["image"]))

    # equations
    for (kind, target, tex, display, match), omml in zip(jobs, ommls):
        loc = locate(target, match) if kind == "text" and match else None
        if kind == "text" and match and loc is None:
            raise SystemExit(f"text {match!r} no longer found (overlapping matches in one paragraph?)")
        if kind == "image":
            p, run = target
            if display:
                replace_paragraph_with(p, omml)
            else:
                run.addnext(omml); run.getparent().remove(run)
            log.append(f"equation image -> native equation: {tex}")
        elif loc is None or (display and loc[4]):
            replace_paragraph_with(target, omml if display else omml)
            log.append(f"paragraph -> {'display' if display else 'inline'} equation: {tex}")
        else:
            if omml.tag == f"{{{NS_M}}}oMathPara":
                omml = omml.find(f"{{{NS_M}}}oMath")
            replace_span(target, loc, omml)
            log.append(f"inline text -> equation: {tex}")

    for anchor, text, n in insert_after:
        newp = parse_xml(f'<w:p {nsdecls("w")}><w:r><w:t xml:space="preserve"></w:t></w:r></w:p>')
        newp.find(f".//{qn('w:t')}").text = f"Description of figure: {text}"
        anchor.addnext(newp)
        log.append(f"image {n}: long description paragraph added")

    # tables
    th = plan.get("table_headers")
    if th:
        tables = [t for t in body.iter(qn("w:tbl")) if t.getparent().tag != qn("w:tc")]
        wanted = range(1, len(tables) + 1) if th is True else th
        for n in wanted:
            tr = tables[n - 1].find(qn("w:tr"))
            trpr = tr.find(qn("w:trPr"))
            if trpr is None:
                trpr = parse_xml(f'<w:trPr {nsdecls("w")}/>'); tr.insert(0 if tr.find(qn("w:tblPrEx")) is None else 1, trpr)
            if trpr.find(qn("w:tblHeader")) is None:
                trpr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
                log.append(f"table {n}: header row repeats")
            # Word's PDF tagger makes TH cells from the "Header Row" table-style option
            # (tblLook firstRow), not from "Repeat as header row" - set both.
            tblpr = tables[n - 1].find(qn("w:tblPr"))
            look = tblpr.find(qn("w:tblLook"))
            if look is None:
                look = parse_xml(f'<w:tblLook {nsdecls("w")} w:val="0020" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>')
                tblpr.append(look)
            if look.get(qn("w:firstRow")) != "1":
                look.set(qn("w:firstRow"), "1")
                try:
                    look.set(qn("w:val"), format(int(look.get(qn("w:val"), "0"), 16) | 0x20, "04X"))
                except ValueError:
                    pass
                log.append(f"table {n}: 'Header Row' style option on (PDF TH tags)")

    # headings
    for h in plan.get("headings", []):
        p = docx.text.paragraph.Paragraph(paras[h["paragraph"] - 1], d)
        p.style = ensure_heading_style(d, h["level"])
        for r in p.runs:
            r.bold = None; r.font.size = None
        log.append(f"paragraph {h['paragraph']}: Heading {h['level']}")

    d.save(out)
    return log


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("docx")
    ap.add_argument("--plan", required=True)
    ap.add_argument("--out", required=True)
    a = ap.parse_args()
    if Path(a.out).resolve() == Path(a.docx).resolve():
        raise SystemExit("--out must be a new file; keep the submitter's original untouched")
    plan = json.loads(Path(a.plan).read_text(encoding="utf-8"))
    sys.stdout.reconfigure(encoding="utf-8")
    for line in apply(a.docx, plan, a.out):
        print(" -", line)
    print(f"saved {a.out}")


if __name__ == "__main__":
    main()
