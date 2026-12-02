"""Spoken text for maths, used as EPUB MathML alttext and as PDF Formula /Alt.

speech_for_mathml(list_of_mathml_strings, lang) -> list[str | None]
equations_in_docx(docx) -> [{"latex", "mathml", "display"}] in document order
"""
from __future__ import annotations

import json
import re
import shutil
import subprocess
import tempfile
from pathlib import Path

from _common import TOOLS_DIR

HERE = Path(__file__).resolve().parent


def available() -> bool:
    return shutil.which("node") is not None and (TOOLS_DIR / "node_modules" / "speech-rule-engine").exists()


def speech_for_mathml(items: list[str], lang: str = "en") -> list[str | None]:
    if not items:
        return []
    if not available():
        return [None] * len(items)
    tmp = Path(tempfile.mkdtemp(prefix="osa11y-sre-")) / "in.json"
    tmp.write_text(json.dumps({"locale": lang, "items": [_prep(m) for m in items]}), encoding="utf-8")
    env = {**__import__("os").environ, "A11Y_TOOLS": str(TOOLS_DIR)}
    r = subprocess.run(["node", str(HERE / "math_speech.js"), str(tmp)], capture_output=True, text=True,
                       encoding="utf-8", env=env)
    shutil.rmtree(tmp.parent, ignore_errors=True)
    if r.returncode != 0:
        print("note: speech engine failed:", r.stderr[-300:])
        return [None] * len(items)
    speech = json.loads(r.stdout)["speech"]
    # ClearSpeak quirk: Greek capital Delta (U+0394) is spoken "triangle".
    fixed = []
    for src, s in zip(items, speech):
        if s and "Δ" in src and "△" not in src and "∆" not in src:
            s = re.sub(r"\btriangle\b", "capital delta", s)
        fixed.append(s)
    return fixed


GREEK = "".join(chr(c) for c in range(0x0391, 0x03CA))


def _prep(mathml: str) -> str:
    # pandoc/Word mark upright identifiers (Greek letters, units, function names) with
    # mathvariant="normal"; the engine then says "normal sigma" / "normal J". Speech only:
    # the MathML embedded in the outputs is not changed.
    return re.sub(r'<mi mathvariant="normal">([^<]+)</mi>', r"<mi>\1</mi>", mathml)


def equations_in_docx(docx_path: str) -> list[dict]:
    """Native Word equations in reading order, as LaTeX + MathML (via pandoc)."""
    import pypandoc
    html = pypandoc.convert_file(str(docx_path), "html", extra_args=["--mathml"])
    out = []
    for m in re.finditer(r"<math\b.*?</math>", html, re.S):
        mm = m.group(0)
        tex = re.search(r'<annotation encoding="application/x-tex">(.*?)</annotation>', mm, re.S)
        out.append({"mathml": mm, "latex": _unescape(tex.group(1)).strip() if tex else None,
                    "display": 'display="block"' in mm})
    return out


def _unescape(s: str) -> str:
    return s.replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"').replace("&amp;", "&")
