#!/usr/bin/env python3
"""List the things in a Word master that need a reviewer's judgement before conversion:

  1. every image (saved to disk so the reviewer can look at it) with its current alt text,
     context and caption - to write alt text / decide decorative / spot equation images;
  2. "math candidates": maths that is NOT a native Word equation (typed text,
     superscript/subscript runs, Unicode maths symbols, equation images, old
     Equation Editor/MathType objects). These must become native equations so they
     convert to MathML (EPUB/HTML) and render properly in the PDF.

  python inspect_docx.py master.docx --out work/inspect

Writes work/inspect/inspect.json and work/inspect/images/img-<n>.<ext>.
Paragraph and image numbers are the ones fix_docx.py expects.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

import docx
from docx.oxml.ns import qn

NS_WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NS_ADEC = "http://schemas.microsoft.com/office/drawing/2017/decorative"

MATH_CHARS = set("∑∏∫∮√∛∞≈≠≤≥±∓×÷∂∇∆πσμλθαβγδεφωΣΠΩ∈∉⊂⊆∪∩→⇒⇔∀∃ⁿ⁰¹²³⁴⁵⁶⁷⁸⁹₀₁₂₃₄₅₆₇₈₉ᵢⱼₙ½⅓¼¾x̄")
INLINE_MATH = re.compile(
    r"([A-Za-z0-9)\]]\s*\^\s*[\w({-])"          # x^2, (a+b)^n
    r"|(\b[a-zA-Z]\s*=\s*[-\w(√]+.*[+\-*/^×÷]\s*\w)"  # x = a + b ...
    r"|(\bsqrt\s*\()|(\bfrac\b)|(\\[a-z]+\{)"   # sqrt(, LaTeX-ish
)


def marked_text(p_el) -> str:
    """Paragraph text with superscripts as ^{..} and subscripts as _{..} so formulas are readable."""
    out = []
    for r in p_el.iter(qn("w:r")):
        if r.getparent().tag == f"{{{NS_M}}}oMath" or any(a.tag == f"{{{NS_M}}}oMath" for a in r.iterancestors()):
            continue
        t = "".join(x.text or "" for x in r.iter(qn("w:t")))
        if not t:
            continue
        va = r.find(f"{qn('w:rPr')}/{qn('w:vertAlign')}")
        v = va.get(qn("w:val")) if va is not None else None
        out.append("^{" + t + "}" if v == "superscript" else "_{" + t + "}" if v == "subscript" else t)
    return "".join(out)


def plain_text(p_el) -> str:
    """Text exactly as fix_docx.py matches it (direct runs and hyperlink runs, no equations)."""
    parts = []
    for r in p_el.iter(qn("w:r")):
        if any(a.tag == f"{{{NS_M}}}oMath" for a in r.iterancestors()):
            continue
        parts.append("".join(x.text or "" for x in r.iter(qn("w:t"))))
    return "".join(parts)


def math_reasons(p_el, text: str) -> list[str]:
    reasons = []
    has_sup = any((va.get(qn("w:val")) in ("superscript", "subscript")) for va in p_el.iter(qn("w:vertAlign")))
    if has_sup and re.search(r"[=+\-×÷/<>≤≥]", text):
        reasons.append("superscript/subscript runs next to operators")
    sym = sorted({c for c in text if c in MATH_CHARS})
    if sym and (re.search(r"[=<>≤≥≈]", text) or len(sym) >= 2):
        reasons.append("maths symbols: " + "".join(sym))
    if INLINE_MATH.search(text):
        reasons.append("typed formula pattern")
    return reasons


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("docx")
    ap.add_argument("--out", required=True)
    a = ap.parse_args()
    out = Path(a.out)
    (out / "images").mkdir(parents=True, exist_ok=True)

    d = docx.Document(a.docx)
    body = d.element.body
    paras = list(body.iter(qn("w:p")))
    pindex = {id(p): i for i, p in enumerate(paras, 1)}

    def para_of(el):
        for anc in el.iterancestors():
            if anc.tag == qn("w:p"):
                return anc
        return None

    def ptext(i):
        return plain_text(paras[i - 1]).strip() if 1 <= i <= len(paras) else ""

    images = []
    for n, dp in enumerate(body.iter(f"{{{NS_WP}}}docPr"), 1):
        container = dp.getparent()  # wp:inline or wp:anchor
        blip = container.find(f".//{{{NS_A}}}blip")
        saved = None
        size = None
        if blip is not None:
            rid = blip.get(f"{{{NS_R}}}embed")
            part = d.part.related_parts.get(rid)
            if part is not None:
                ext = Path(part.partname).suffix or ".bin"
                saved = out / "images" / f"img-{n}{ext}"
                saved.write_bytes(part.blob)
        extent = container.find(f"{{{NS_WP}}}extent")
        if extent is not None:
            size = (round(int(extent.get("cx")) / 914400, 2), round(int(extent.get("cy")) / 914400, 2))
        p = para_of(dp)
        i = pindex.get(id(p), 0)
        own_text = ptext(i)
        dec = dp.find(f".//{{{NS_ADEC}}}decorative")
        caption = ""
        for j in (i + 1, i - 1):
            if 1 <= j <= len(paras):
                st = paras[j - 1].find(f"{qn('w:pPr')}/{qn('w:pStyle')}")
                if st is not None and "caption" in (st.get(qn("w:val")) or "").lower():
                    caption = ptext(j)
                elif re.match(r"^(figure|fig\.|chart|image|photo|equation|eq\.)\s*\d", ptext(j), re.I) and not caption:
                    caption = ptext(j)
        hints = []
        if size and size[1] < 1.0 and size[0] / max(size[1], 0.01) > 2.5:
            hints.append("short and wide - could be an equation image or a divider")
        if saved and saved.suffix.lower() in (".emf", ".wmf"):
            hints.append("vector EMF/WMF - may be an old equation; open the document in Word to see it")
        images.append({
            "image": n, "file": str(saved) if saved else None, "name": dp.get("name"),
            "alt": dp.get("descr") or "", "title": dp.get("title") or "",
            "decorative": dec is not None and dec.get("val") in ("1", "true"),
            "inline": container.tag.endswith("inline"), "size_in": size, "paragraph": i,
            "paragraph_text": own_text, "caption": caption,
            "before": ptext(i - 1)[:300], "after": ptext(i + 1)[:300], "hints": hints,
        })

    candidates = []
    for i, p in enumerate(paras, 1):
        t = plain_text(p)
        if not t.strip():
            continue
        r = math_reasons(p, t)
        if r:
            candidates.append({"paragraph": i, "text": t, "marked": marked_text(p), "reasons": r})
    ole = []
    for n, obj in enumerate(body.iter(qn("w:object")), 1):
        prog = obj.find(".//{urn:schemas-microsoft-com:office:office}OLEObject")
        ole.append({"object": n, "paragraph": pindex.get(id(para_of(obj)), 0),
                    "progid": prog.get("ProgID") if prog is not None else None})
    native = len(list(body.iter(f"{{{NS_M}}}oMath")))

    report = {"paragraphs": len(paras), "native_equations": native, "images": images,
              "math_candidates": candidates, "ole_objects": ole}
    (out / "inspect.json").write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding="utf-8")

    sys.stdout.reconfigure(encoding="utf-8")
    print(f"{len(images)} image(s), {native} native equation(s), {len(candidates)} math candidate paragraph(s), {len(ole)} OLE object(s)")
    for im in images:
        state = "decorative" if im["decorative"] else (f'alt="{im["alt"][:50]}"' if im["alt"] else "NO ALT")
        print(f"  image {im['image']}: {im['file']}  {state}  size={im['size_in']}  caption={im['caption'][:60]!r}  {'; '.join(im['hints'])}")
    for c in candidates:
        print(f"  paragraph {c['paragraph']}: {c['marked'][:110]!r}  [{'; '.join(c['reasons'])}]")
    for o in ole:
        print(f"  OLE object {o['object']} in paragraph {o['paragraph']}: {o['progid']}")
    print(f"details: {out / 'inspect.json'}")


if __name__ == "__main__":
    main()
