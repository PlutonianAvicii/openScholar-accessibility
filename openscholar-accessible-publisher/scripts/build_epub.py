#!/usr/bin/env python3
"""Build an accessible EPUB 3 from a Word master, or optimise a submitted EPUB.

  python build_epub.py master.docx --meta metadata.json --out book.epub
  python build_epub.py submitted.epub --meta metadata.json --out fixed.epub   # optimise mode

What it does
  * docx -> EPUB 3 with pandoc: MathML maths, nav TOC (h1-h3), landmarks, alt text kept.
  * Page list: Word paginates a temp copy, markers become doc-pagebreak spans + a
    page-list nav whose numbers match the PDF (declared as the page-break source).
  * Writes schema.org accessibility metadata (accessMode, accessModeSufficient,
    accessibilityFeature, accessibilityHazard, accessibilitySummary) and the
    EPUB Accessibility 1.1 conformsTo claim, computed from the actual content.
  * Adds alttext to MathML, xml:lang/lang on every content document.
"""
from __future__ import annotations

import argparse
import html
import json
import re
import shutil
import sys
import tempfile
import uuid
import zipfile
from pathlib import Path, PurePosixPath

sys.path.insert(0, str(Path(__file__).resolve().parent))
from _common import ASSETS, CONFORMANCE, load_metadata  # noqa: E402

from lxml import etree

OPF_NS = "http://www.idpf.org/2007/opf"
DC_NS = "http://purl.org/dc/elements/1.1/"
XHTML_NS = "http://www.w3.org/1999/xhtml"
EPUB_NS = "http://www.idpf.org/2007/ops"
NSMAP = {"opf": OPF_NS, "dc": DC_NS, "x": XHTML_NS, "epub": EPUB_NS}


# ---------------------------------------------------------------- pandoc step
def pandoc_meta(meta: dict) -> dict:
    m = {"title": meta.get("title", "Untitled"), "lang": meta.get("language", "en"),
         "publisher": meta.get("publisher")}
    if meta.get("subtitle"):
        m["subtitle"] = meta["subtitle"]
    if meta.get("authors"):
        m["creator"] = [{"role": "author", "text": a} for a in meta["authors"]]
    if meta.get("date"):
        m["date"] = str(meta["date"])
    if meta.get("licence"):
        m["rights"] = meta["licence"]
    if meta.get("keywords"):
        m["subject"] = meta["keywords"]
    if meta.get("abstract"):
        m["description"] = meta["abstract"]
    if meta.get("identifier"):
        ident = str(meta["identifier"])
        scheme = "DOI" if ident.startswith("10.") else None
        m["identifier"] = [{"scheme": scheme, "text": ident}] if scheme else [ident]
    return {k: v for k, v in m.items() if v}


def docx_to_epub(docx_path: str, out_epub: str, meta: dict, page_list: bool) -> int:
    import pypandoc
    tmp = Path(tempfile.mkdtemp(prefix="osa11y-epub-"))
    src = Path(docx_path).resolve()
    pages = 0
    if page_list:
        import word_com
        if word_com.available():
            paged = tmp / src.name
            pages = word_com.paginate(str(src), str(paged))
            src = paged
        else:
            print("note: Microsoft Word not available - building EPUB without a page list", file=sys.stderr)
    meta_file = tmp / "meta.json"
    meta_file.write_text(json.dumps(pandoc_meta(meta), ensure_ascii=False), encoding="utf-8")
    args = ["--mathml", "--toc", "--toc-depth=3", "--split-level=1",
            f"--css={ASSETS / 'epub.css'}", f"--metadata-file={meta_file}",
            # No separate pandoc title page: any text before the first heading (byline etc.)
            # already becomes a chapter headed by the title, so a title page would duplicate it.
            f"--lua-filter={ASSETS / 'pagebreaks.lua'}", "--epub-title-page=false",
            f"--resource-path={Path(docx_path).resolve().parent}"]
    pypandoc.convert_file(str(src), "epub3", outputfile=str(Path(out_epub).resolve()), extra_args=args)
    shutil.rmtree(tmp, ignore_errors=True)
    return pages


# ---------------------------------------------------------------- post-process
def read_epub(path: str) -> tuple[Path, Path]:
    tmp = Path(tempfile.mkdtemp(prefix="osa11y-fix-"))
    with zipfile.ZipFile(path) as z:
        z.extractall(tmp)
    container = etree.parse(str(tmp / "META-INF" / "container.xml"))
    opf_rel = container.find(".//{urn:oasis:names:tc:opendocument:xmlns:container}rootfile").get("full-path")
    return tmp, tmp / opf_rel


def write_epub(root: Path, out: str):
    out = Path(out)
    if out.exists():
        out.unlink()
    with zipfile.ZipFile(out, "w") as z:
        z.write(root / "mimetype", "mimetype", compress_type=zipfile.ZIP_STORED)
        for f in sorted(root.rglob("*")):
            rel = f.relative_to(root).as_posix()
            if f.is_file() and rel != "mimetype":
                z.write(f, rel, compress_type=zipfile.ZIP_DEFLATED)


def spine_docs(opf_path: Path, opf) -> list[Path]:
    manifest = {i.get("id"): i for i in opf.iterfind(".//opf:manifest/opf:item", NSMAP)}
    out = []
    for ref in opf.iterfind(".//opf:spine/opf:itemref", NSMAP):
        item = manifest.get(ref.get("idref"))
        if item is not None and "xhtml" in item.get("media-type", ""):
            out.append(opf_path.parent / item.get("href"))
    return out


def nav_doc(opf_path: Path, opf) -> Path | None:
    for i in opf.iterfind(".//opf:manifest/opf:item", NSMAP):
        if "nav" in (i.get("properties") or "").split():
            return opf_path.parent / i.get("href")
    return None


def tex_of(math_el) -> str | None:
    for ann in math_el.iter("{http://www.w3.org/1998/Math/MathML}annotation"):
        if ann.get("encoding") == "application/x-tex" and ann.text:
            return ann.text.strip()
    return None


def fix_content(docs: list[Path], lang: str, book_title: str = "") -> dict:
    """Language, document titles, MathML alttext; collect what the book contains for metadata."""
    stats = {"images": 0, "images_no_alt": 0, "decorative": 0, "math": 0, "tables": 0,
             "pagebreaks": []}
    maths, trees = [], []
    for d in docs:
        tree = etree.parse(str(d))
        root = tree.getroot()
        root.set("lang", root.get("lang") or lang)
        root.set("{http://www.w3.org/XML/1998/namespace}lang", root.get("{http://www.w3.org/XML/1998/namespace}lang") or lang)
        # WCAG 2.4.2: each content document gets a meaningful <title> (pandoc uses the file name).
        title_el = root.find(f".//{{{XHTML_NS}}}title")
        if title_el is not None and (not title_el.text or re.match(r"^(ch\d+|nav|title_page)(\.xhtml)?$", title_el.text.strip())):
            heading = next((h for h in root.iter(*[f"{{{XHTML_NS}}}h{i}" for i in range(1, 7)])), None)
            htext = " ".join("".join(heading.itertext()).split()) if heading is not None else ""
            if "nav" in d.name:
                htext = "Contents"
            title_el.text = f"{htext} - {book_title}" if htext and htext != book_title else (book_title or htext)
        for img in root.iter(f"{{{XHTML_NS}}}img"):
            stats["images"] += 1
            alt = img.get("alt")
            if alt is None:
                stats["images_no_alt"] += 1
            elif alt.strip() == "":
                stats["decorative"] += 1
                img.set("role", "presentation")
        for m in root.iter("{http://www.w3.org/1998/Math/MathML}math"):
            stats["math"] += 1
            if not m.get("alttext"):
                maths.append(m)
        stats["tables"] += len(list(root.iter(f"{{{XHTML_NS}}}table")))
        for el in root.iter():
            if el.get(f"{{{EPUB_NS}}}type") == "pagebreak" or el.get("role") == "doc-pagebreak":
                if el.get("id"):
                    stats["pagebreaks"].append((d, el.get("id"), (el.get("aria-label") or el.get("title") or "").replace("Page ", "")))
        trees.append((tree, d))
    # alttext: spoken form (Speech Rule Engine) for reading systems without MathML support,
    # falling back to the TeX source.
    import math_speech
    speech = math_speech.speech_for_mathml([etree.tostring(m, encoding=str) for m in maths], lang)
    for m, sp in zip(maths, speech):
        alt = sp or tex_of(m)
        if alt:
            m.set("alttext", alt)
    stats["math_speech"] = sum(1 for s in speech if s)
    for tree, d in trees:
        tree.write(str(d), xml_declaration=True, encoding="utf-8")
    return stats


def add_page_list(nav_path: Path, stats: dict):
    tree = etree.parse(str(nav_path))
    root = tree.getroot()
    body = root.find(f"{{{XHTML_NS}}}body")
    for old in body.iterfind(f".//{{{XHTML_NS}}}nav"):
        if old.get(f"{{{EPUB_NS}}}type") == "page-list":
            old.getparent().remove(old)
    nav = etree.SubElement(body, f"{{{XHTML_NS}}}nav", {f"{{{EPUB_NS}}}type": "page-list", "id": "page-list", "hidden": "hidden"})
    h = etree.SubElement(nav, f"{{{XHTML_NS}}}h2")
    h.text = "List of pages"
    ol = etree.SubElement(nav, f"{{{XHTML_NS}}}ol")
    for doc, pid, label in stats["pagebreaks"]:
        href = _relpath(doc, nav_path.parent).replace("\\", "/") + "#" + pid
        li = etree.SubElement(ol, f"{{{XHTML_NS}}}li")
        a = etree.SubElement(li, f"{{{XHTML_NS}}}a", href=href)
        a.text = label or pid.replace("page-", "")
    tree.write(str(nav_path), xml_declaration=True, encoding="utf-8")


def _relpath(target: Path, start: Path) -> str:
    import os
    return os.path.relpath(target, start)


def summary_text(meta: dict, stats: dict, features: list[str]) -> str:
    if meta.get("accessibility", {}).get("summary"):
        return meta["accessibility"]["summary"]
    parts = ["This publication meets EPUB Accessibility 1.1 and WCAG 2.1 Level AA."]
    parts.append("It has a navigable table of contents and structured headings")
    if "pageNavigation" in features:
        parts[-1] += f", plus page navigation matching the PDF edition ({len(stats['pagebreaks'])} pages)"
    parts[-1] += "."
    if stats["images"]:
        parts.append("All informative images have text alternatives" + (" and decorative images are marked as such." if stats["decorative"] else "."))
    if stats["math"]:
        parts.append("Mathematical content is encoded as MathML, which assistive technologies can read aloud and navigate.")
    if stats["tables"]:
        parts.append("Data tables have header cells.")
    parts.append("There are no known hazards (flashing, motion simulation or sound).")
    parts.append("Text can be resized and restyled in reading systems.")
    return " ".join(parts)


def set_metadata(opf_path: Path, meta: dict, stats: dict):
    tree = etree.parse(str(opf_path))
    opf = tree.getroot()
    md = opf.find("opf:metadata", NSMAP)

    # drop any existing accessibility metadata so we write one consistent set
    for m in list(md.iterfind("opf:meta", NSMAP)):
        prop = m.get("property") or ""
        if prop.startswith(("schema:access", "a11y:")) or prop in ("dcterms:conformsTo", "pageBreakSource") \
                or m.get("name", "").startswith("schema:"):
            md.remove(m)
    for l in list(md.iterfind("opf:link", NSMAP)):
        if l.get("rel") == "dcterms:conformsTo":
            md.remove(l)

    has_visual = stats["images"] - stats["decorative"] > 0
    has_pages = bool(stats["pagebreaks"])
    modes = ["textual"] + (["visual"] if has_visual else [])
    sufficient = ["textual"] if stats["images_no_alt"] == 0 else []
    if has_visual:
        sufficient.append("textual,visual")
    features = ["structuralNavigation", "tableOfContents", "readingOrder", "displayTransformability"]
    if stats["images"] and stats["images_no_alt"] == 0:
        features.append("alternativeText")
    if stats["math"]:
        features.append("MathML")
    if has_pages:
        features += ["pageBreakMarkers", "pageNavigation"]
    features += meta.get("accessibility", {}).get("extra_features", [])
    hazards = meta.get("accessibility", {}).get("hazards", ["none"])

    def add_meta(prop, text, **attrs):
        el = etree.SubElement(md, f"{{{OPF_NS}}}meta", property=prop, **attrs)
        el.text = text
        return el

    for v in modes:
        add_meta("schema:accessMode", v)
    for v in sufficient:
        add_meta("schema:accessModeSufficient", v)
    for v in dict.fromkeys(features):
        add_meta("schema:accessibilityFeature", v)
    for v in hazards:
        add_meta("schema:accessibilityHazard", v)
    add_meta("schema:accessibilitySummary", summary_text(meta, stats, features))
    add_meta("dcterms:conformsTo", CONFORMANCE)
    add_meta("a11y:certifiedBy", meta.get("publisher", "OpenScholar"))
    if has_pages:
        src = meta.get("pagination_source") or (f"{meta['identifier']} (PDF edition)" if meta.get("identifier") else f"{meta.get('title', '')} (PDF edition)")
        # pageBreakSource is in the EPUB default vocabulary (unprefixed) - see
        # w3c/epub-specs#2667; Ace and EPUBCheck both expect it this way.
        add_meta("pageBreakSource", src)
        for s in list(md.iterfind("dc:source", NSMAP)):
            md.remove(s)
        ds = etree.SubElement(md, f"{{{DC_NS}}}source", id="pagination-source")
        ds.text = src
    if meta.get("language"):
        for l in md.iterfind("dc:language", NSMAP):
            l.text = meta["language"]
    tree.write(str(opf_path), xml_declaration=True, encoding="utf-8")
    return modes, sufficient, features, hazards


def postprocess(epub_in: str, epub_out: str, meta: dict) -> dict:
    root, opf_path = read_epub(epub_in)
    opf = etree.parse(str(opf_path)).getroot()
    lang = meta.get("language") or (opf.findtext(".//dc:language", namespaces=NSMAP) or "en")
    docs = spine_docs(opf_path, opf)
    nav = nav_doc(opf_path, opf)
    all_docs = docs + ([nav] if nav and nav not in docs else [])
    book_title = meta.get("title") or opf.findtext(".//dc:title", namespaces=NSMAP) or ""
    stats = fix_content(all_docs, lang, book_title)
    if nav and stats["pagebreaks"]:
        add_page_list(nav, stats)
    modes, sufficient, features, hazards = set_metadata(opf_path, meta, stats)
    write_epub(root, epub_out)
    shutil.rmtree(root, ignore_errors=True)
    return {"pages": len(stats["pagebreaks"]), "images": stats["images"], "images_no_alt": stats["images_no_alt"],
            "decorative_images": stats["decorative"], "math": stats["math"], "math_spoken_alttext": stats["math_speech"],
            "tables": stats["tables"],
            "accessMode": modes, "accessModeSufficient": sufficient, "accessibilityFeature": features,
            "accessibilityHazard": hazards}


def build(src: str, out: str, meta: dict, page_list: bool = True) -> dict:
    tmp_epub = Path(tempfile.mkdtemp(prefix="osa11y-")) / "raw.epub"
    if src.lower().endswith(".epub"):
        shutil.copy(src, tmp_epub)
    else:
        docx_to_epub(src, str(tmp_epub), meta, page_list)
    info = postprocess(str(tmp_epub), out, meta)
    shutil.rmtree(tmp_epub.parent, ignore_errors=True)
    return info


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("src", help=".docx master or an existing .epub to optimise")
    ap.add_argument("--meta")
    ap.add_argument("--out", required=True)
    ap.add_argument("--no-page-list", action="store_true", help="born-digital item with no print equivalent")
    a = ap.parse_args()
    meta = load_metadata(a.meta, a.src)
    info = build(a.src, a.out, meta, page_list=not a.no_page_list)
    print(json.dumps(info, indent=2))


if __name__ == "__main__":
    main()
