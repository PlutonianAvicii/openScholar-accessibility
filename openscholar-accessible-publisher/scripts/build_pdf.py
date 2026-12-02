#!/usr/bin/env python3
"""Build a tagged PDF/UA file from a Word master.

  python build_pdf.py master.docx --meta metadata.json --out item.pdf

Step 1 - Microsoft Word exports a tagged PDF (structure tags, heading bookmarks,
         document properties). Word's tagger knows its own document model, so it
         gets reading order, tables, lists, alt text and artifacts right in a way
         a generic converter can't.
Step 2 - pikepdf fixes what Word leaves out or gets inconsistently:
         /Lang, DisplayDocTitle, MarkInfo, PDF/UA identifier + Dublin Core in XMP,
         /Tabs /S on pages with annotations, and empty-Alt figures.
Then run check_pdf.py (PAC-style checks) and, before approval, PAC itself.
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from _common import load_metadata  # noqa: E402

import pikepdf
from pikepdf import Name, String, Dictionary, Array


def postprocess(pdf_path: str, meta: dict) -> dict:
    changes = []
    with pikepdf.open(pdf_path, allow_overwriting_input=True) as pdf:
        root = pdf.Root
        lang = meta.get("language")
        if lang and str(root.get("/Lang", "")) != lang:
            root.Lang = String(lang)
            changes.append(f"set /Lang {lang}")
        vp = root.get("/ViewerPreferences")
        if vp is None:
            root.ViewerPreferences = Dictionary()
            vp = root.ViewerPreferences
        if not vp.get("/DisplayDocTitle"):
            vp.DisplayDocTitle = True
            changes.append("DisplayDocTitle=true")
        mi = root.get("/MarkInfo")
        if mi is None:
            root.MarkInfo = Dictionary(Marked=True)
            changes.append("MarkInfo/Marked=true")
        else:
            if not mi.get("/Marked"):
                mi.Marked = True
                changes.append("MarkInfo/Marked=true")
            if mi.get("/Suspects"):
                mi.Suspects = False
                changes.append("MarkInfo/Suspects=false")
        if root.get("/PageMode") is None and root.get("/Outlines") is not None:
            root.PageMode = Name.UseOutlines  # open with bookmarks panel visible
            changes.append("PageMode=UseOutlines")

        # Pages with annotations must use structure order for tabbing (PDF/UA 7.18.3).
        for i, page in enumerate(pdf.pages, 1):
            if page.get("/Annots") and page.obj.get("/Tabs") != Name.S:
                page.obj.Tabs = Name.S
                changes.append(f"page {i} /Tabs /S")
            # Link annotations need a /Contents description (PDF/UA 7.18.5).
            for annot in page.get("/Annots") or []:
                if annot.get("/Subtype") == Name.Link and not annot.get("/Contents"):
                    uri = annot.get("/A", {}).get("/URI") if annot.get("/A") is not None else None
                    annot.Contents = String(f"Link to {uri}" if uri else "Link")

        # Word doesn't embed a font that is only used for space characters (e.g. ArialMT
        # after a list bullet); PAC reports that as "font not embedded". Point such fonts
        # at an embedded simple TrueType font that also covers the space.
        def embedded(f):
            d = f.get("/FontDescriptor")
            return d is not None and any(k in d for k in ("/FontFile", "/FontFile2", "/FontFile3"))
        donor = None
        for page in pdf.pages:
            for _, f in ((page.get("/Resources") or {}).get("/Font") or {}).items():
                if f.get("/Subtype") == Name.TrueType and embedded(f) and int(f.get("/FirstChar", 999)) <= 32 <= int(f.get("/LastChar", -1)):
                    donor = donor or f
        if donor is not None:
            for i, page in enumerate(pdf.pages, 1):
                fonts = (page.get("/Resources") or {}).get("/Font")
                if fonts is None:
                    continue
                for key in list(fonts.keys()):
                    f = fonts[key]
                    if f.get("/Subtype") == Name.TrueType and not embedded(f) \
                            and int(f.get("/FirstChar", 0)) >= 32 and int(f.get("/LastChar", 999)) <= 32:
                        changes.append(f"page {i}: space-only font {f.get('/BaseFont')} -> {donor.get('/BaseFont')}")
                        fonts[key] = donor

        # Document info + XMP (PAC checks dc:title and pdfuaid:part).
        title = meta.get("title") or str(pdf.docinfo.get("/Title", ""))
        if title:
            pdf.docinfo[Name.Title] = String(title)
        if meta.get("authors"):
            pdf.docinfo[Name.Author] = String("; ".join(meta["authors"]))
        if meta.get("keywords"):
            pdf.docinfo[Name.Keywords] = String("; ".join(meta["keywords"]))
        if meta.get("abstract"):
            pdf.docinfo[Name.Subject] = String(meta["abstract"])
        with pdf.open_metadata(set_pikepdf_as_editor=False) as xmp:
            xmp.register_xml_namespace("http://www.aiim.org/pdfua/ns/id/", "pdfuaid")
            if title:
                xmp["dc:title"] = title
            if meta.get("authors"):
                xmp["dc:creator"] = meta["authors"]
            if meta.get("abstract"):
                xmp["dc:description"] = meta["abstract"]
            if lang:
                xmp["dc:language"] = [lang]
            if meta.get("keywords"):
                xmp["pdf:Keywords"] = "; ".join(meta["keywords"])
                xmp["dc:subject"] = meta["keywords"]
            if meta.get("licence"):
                xmp["dc:rights"] = meta["licence"]
            xmp["pdfuaid:part"] = "1"
        changes.append("XMP: dc:title/creator/language, pdfuaid:part=1")
        pdf.save(pdf_path)
    return {"changes": changes}


def build(docx_path: str, out_pdf: str, meta: dict) -> dict:
    import word_com
    if not word_com.available():
        raise SystemExit("Microsoft Word (with pywin32) is required for tagged PDF export. "
                         "See references/standards.md.")
    out = Path(out_pdf)
    if out.exists():
        try:  # a PDF open in Adobe Reader is locked; Word's export would fail with an obscure COM error
            with open(out, "r+b"):
                pass
        except PermissionError:
            raise SystemExit(f"{out} is open in another program (e.g. Adobe Reader). Close it and run again.")
    word_com.export_pdf(docx_path, out_pdf, meta)
    info = postprocess(out_pdf, meta)
    info["maths"] = tag_maths(docx_path, out_pdf, meta)
    return info


def tag_maths(docx_path: str, pdf_path: str, meta: dict) -> dict:
    """Wrap Word's equations in Formula tags with spoken /Alt (see pdf_math.py)."""
    import math_speech
    import pdf_math
    eqs = math_speech.equations_in_docx(docx_path)
    if not eqs:
        return {"equations": 0}
    speech = math_speech.speech_for_mathml([e["mathml"] for e in eqs], meta.get("language", "en"))
    res = pdf_math.tag_formulas(pdf_path, speech, [e["latex"] for e in eqs], [e["mathml"] for e in eqs])
    res["equations"] = len(eqs)
    res["speech_engine"] = any(speech)
    if res.get("tagged") != len(eqs):
        res["status"] = "FAIL"
        print(f"FAIL: maths count mismatch - {res.get('note')}", file=sys.stderr)
    return res


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("docx")
    ap.add_argument("--meta")
    ap.add_argument("--out", required=True)
    ap.add_argument("--postprocess-only", action="store_true", help="only fix an existing PDF given as --out")
    a = ap.parse_args()
    meta = load_metadata(a.meta, a.docx)
    info = postprocess(a.out, meta) if a.postprocess_only else build(a.docx, a.out, meta)
    print(json.dumps(info, indent=2))
    if info.get("maths", {}).get("status") == "FAIL":
        sys.exit(1)


if __name__ == "__main__":
    main()
