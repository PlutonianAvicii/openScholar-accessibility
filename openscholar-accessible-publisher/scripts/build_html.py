#!/usr/bin/env python3
"""Build an accessible single-file HTML version of a Word master, and check it.

  python build_html.py master.docx --meta metadata.json --out item.html [--no-page-list]

Why HTML: it is the format where screen readers handle maths best. MathML in a web
page is read and explored natively by JAWS (Math Viewer: Insert+Space, then =), NVDA
(+MathCAT) and VoiceOver, in every major browser. Checklist section 5 lists HTML as
an output, served alongside the EPUB.

What it does
  * pandoc docx -> HTML5, one self-contained file (images embedded), MathML maths,
    table of contents, the same page markers as the EPUB/PDF (doc-pagebreak).
  * Adds: spoken alttext on every <math> (Speech Rule Engine), a skip link and <main>
    landmark, a labelled TOC nav, role=presentation on decorative images,
    document language and title, description/keywords meta.
  * check(): axe-core (WCAG 2.1 A/AA rules, run in Chrome/Edge) plus structural checks.
"""
from __future__ import annotations

import argparse
import html as htmlmod
import json
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from _common import ASSETS, TOOLS_DIR, Result, load_metadata, node_env  # noqa: E402

MATH_RE = re.compile(r"<math\b[^>]*>.*?</math>", re.S)


def pandoc_html_meta(meta: dict) -> dict:
    m = {"title": meta.get("title", "Untitled"), "lang": meta.get("language", "en")}
    if meta.get("subtitle"):
        m["subtitle"] = meta["subtitle"]
    if meta.get("authors"):
        m["author"] = meta["authors"]
    if meta.get("date"):
        m["date"] = str(meta["date"])
    if meta.get("abstract"):
        m["description-meta"] = meta["abstract"]
    if meta.get("keywords"):
        m["keywords"] = meta["keywords"]
    return m


def docx_to_html(docx_path: str, out_html: str, meta: dict, page_list: bool) -> int:
    import pypandoc
    tmp = Path(tempfile.mkdtemp(prefix="osa11y-html-"))
    src = Path(docx_path).resolve()
    pages = 0
    if page_list:
        import word_com
        if word_com.available():
            paged = tmp / src.name
            pages = word_com.paginate(str(src), str(paged))
            src = paged
        else:
            print("note: Microsoft Word not available - building HTML without page markers", file=sys.stderr)
    meta_file = tmp / "meta.json"
    meta_file.write_text(json.dumps(pandoc_html_meta(meta), ensure_ascii=False), encoding="utf-8")
    args = ["--standalone", "--mathml", "--toc", "--toc-depth=3", "--embed-resources",
            f"--css={ASSETS / 'epub.css'}", f"--metadata-file={meta_file}",
            f"--lua-filter={ASSETS / 'pagebreaks.lua'}",
            f"--resource-path={Path(docx_path).resolve().parent}"]
    pypandoc.convert_file(str(src), "html5", outputfile=str(Path(out_html).resolve()), extra_args=args)
    shutil.rmtree(tmp, ignore_errors=True)
    return pages


def postprocess(path: str, meta: dict) -> dict:
    import math_speech
    p = Path(path)
    s = p.read_text(encoding="utf-8")
    lang = meta.get("language", "en")
    stats = {}

    # Spoken alttext on each <math> (pandoc writes none).
    maths = MATH_RE.findall(s)
    speech = math_speech.speech_for_mathml(maths, lang) if maths else []
    it = iter(speech)

    def add_alt(m):
        block = m.group(0)
        sp = next(it, None)
        if sp and "alttext=" not in block[:block.index(">")]:
            block = block.replace("<math", f'<math alttext="{htmlmod.escape(sp, quote=True)}"', 1)
        return block

    s = MATH_RE.sub(add_alt, s)
    stats["math"] = len(maths)
    stats["math_spoken_alttext"] = sum(1 for x in speech if x)

    # Images: pandoc --embed-resources rewrites <img alt> as <img role="img" aria-label> and
    # drops alt="" from decorative images. Restore plain alt; decorative -> alt="" role=presentation.
    def fix_img(m):
        tag = m.group(0)
        tag = re.sub(r'\s(role="img"|aria-label="[^"]*")', "", tag)
        if not re.search(r'\salt="[^"]+"', tag):
            tag = re.sub(r'\s(alt="[^"]*"|role="presentation")', "", tag)
            tag = tag.replace("<img", '<img alt="" role="presentation"', 1)
        return tag

    s = re.sub(r"<img\b[^>]*>", fix_img, s)
    # Page markers: axe-core prohibits aria-label on these spans in HTML; title gives the name.
    s = re.sub(r'(<span role="doc-pagebreak"[^>]*?)\saria-label=', r"\1 title=", s)
    imgs = re.findall(r"<img\b[^>]*>", s)
    stats["images"] = len(imgs)
    stats["images_no_alt"] = sum(1 for i in imgs if "alt=" not in i)
    stats["decorative_images"] = sum(1 for i in imgs if 'alt=""' in i)
    stats["pages"] = len(re.findall(r'role="doc-pagebreak"', s))

    # Landmarks: skip link, labelled TOC, <main>.
    s = s.replace('<nav id="TOC" role="doc-toc">', '<nav id="TOC" role="doc-toc" aria-label="Contents">', 1)
    if "<main" not in s:
        body_open = re.search(r"<body[^>]*>", s)
        start = s.find("</nav>", body_open.end())
        start = start + len("</nav>") if start != -1 else s.find("</header>", body_open.end()) + len("</header>")
        if start < len("</header>"):
            start = body_open.end()
        s = s[:start] + '\n<main id="main">' + s[start:]
        s = s.replace("</body>", "</main>\n</body>", 1)
        s = s.replace(body_open.group(0), body_open.group(0) + '\n<a class="skip-link" href="#main">Skip to main content</a>', 1)
    if 'class="skip-link"' in s and ".skip-link" not in s:
        s = s.replace("</head>", "<style>.skip-link{position:absolute;left:-999em}"
                                 ".skip-link:focus{left:1em;top:1em;background:#fff;color:#000;padding:.5em;z-index:9}</style>\n</head>", 1)
    p.write_text(s, encoding="utf-8")
    return stats


def build(docx_path: str, out_html: str, meta: dict, page_list: bool = True) -> dict:
    pages = docx_to_html(docx_path, out_html, meta, page_list)
    stats = postprocess(out_html, meta)
    stats["word_pages"] = pages
    return stats


# ---------------------------------------------------------------- check
def _axe_path() -> Path | None:
    for cand in (TOOLS_DIR / "node_modules" / "axe-core" / "axe.min.js",
                 TOOLS_DIR / "node_modules" / "@daisy" / "axe-core-for-ace" / "axe.min.js"):
        if cand.exists():
            return cand
    return None


def check(html_path: str) -> Result:
    res = Result("HTML - axe-core (WCAG 2.1 AA)")
    s = Path(html_path).read_text(encoding="utf-8")
    if not re.search(r'<html[^>]*\blang="[^"]+"', s):
        res.add("error", "HTML-LANG", "No lang attribute on <html>.")
    t = re.search(r"<title>(.*?)</title>", s, re.S)
    if not t or not t.group(1).strip():
        res.add("error", "HTML-TITLE", "Empty <title>.")
    maths = MATH_RE.findall(s)
    no_alt = sum(1 for m in maths if "alttext=" not in m[:m.index(">")])
    res.info["math"] = len(maths)
    if no_alt:
        res.add("warning", "HTML-MATH-ALTTEXT", f"{no_alt} <math> element(s) without alttext.")
    axe = _axe_path()
    runner = Path(__file__).with_name("axe_check.js")
    env = node_env()
    if not axe or not env.get("PUPPETEER_EXECUTABLE_PATH"):
        res.add("warning", "AXE-MISSING", "axe-core or a Chrome/Edge browser not found; run scripts/setup.py. Only basic checks ran.")
        return res
    r = subprocess.run(["node", str(runner), str(Path(html_path).resolve()), str(axe)], capture_output=True,
                       text=True, encoding="utf-8", env=env, cwd=str(TOOLS_DIR), timeout=180)
    try:
        data = json.loads(r.stdout)
    except json.JSONDecodeError:
        res.add("error", "AXE-FAILED", f"axe-core did not run: {(r.stderr or r.stdout)[-400:]}")
        return res
    by_impact = {}
    for v in data.get("violations", []):
        imp = v.get("impact") or "unknown"
        by_impact[imp] = by_impact.get(imp, 0) + 1
        res.add("error" if imp in ("critical", "serious") else "warning", v["id"],
                f"{v['help']} ({len(v['nodes'])} element(s))", where=v["nodes"][0]["target"][0] if v["nodes"] else "")
    res.info["violations_by_impact"] = by_impact
    res.info["axe_passes"] = data.get("passes", 0)
    return res


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("docx")
    ap.add_argument("--meta")
    ap.add_argument("--out", required=True)
    ap.add_argument("--no-page-list", action="store_true")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    meta = load_metadata(a.meta, a.docx)
    print(json.dumps(build(a.docx, a.out, meta, page_list=not a.no_page_list), indent=2))
    r = check(a.out)
    r.print_summary()
    sys.exit(0 if r.passed else 1)


if __name__ == "__main__":
    main()
