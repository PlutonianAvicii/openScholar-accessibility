#!/usr/bin/env python3
"""One-time setup: Python libraries (with a bundled pandoc) and the Node tools.

  python setup.py            # install / check everything
  python setup.py --check    # only report what is missing

Node tools go into ~/.openscholar-a11y-tools (override with A11Y_TOOLS):
  @daisy/ace (EPUB checker; brings puppeteer), speech-rule-engine (maths speech), axe-core (HTML check).
Microsoft Word (Windows) is needed for the tagged PDF export.
"""
import argparse
import importlib
import os
import shutil
import subprocess
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from _common import TOOLS_DIR, find_browser  # noqa: E402

PY = {"docx": "python-docx", "pikepdf": "pikepdf", "lxml": "lxml", "pypandoc": "pypandoc_binary"}
if sys.platform == "win32":
    PY["win32com"] = "pywin32"
NODE = {"@daisy/ace": "ace", "speech-rule-engine": "speech-rule-engine", "axe-core": "axe-core"}


def missing_python():
    out = []
    for mod, pkg in PY.items():
        try:
            importlib.import_module(mod)
        except ImportError:
            out.append(pkg)
    return out


def missing_node():
    return [p for p in NODE if not (TOOLS_DIR / "node_modules" / p).exists()]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--check", action="store_true")
    a = ap.parse_args()
    mp, mn = missing_python(), missing_node()
    node = shutil.which("node")
    print("python packages missing:", mp or "none")
    print("node:", node or "NOT FOUND (install Node.js LTS)")
    print(f"node tools in {TOOLS_DIR} missing:", mn or "none")
    import word_com
    print("Microsoft Word:", "available" if word_com.available() else "not available (PDF build needs it)")
    print("browser for Ace:", find_browser() or "none found - puppeteer will download Chromium")
    if a.check:
        sys.exit(1 if mp or mn or not node else 0)
    if mp:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "--user", *mp])
    if mn and node:
        TOOLS_DIR.mkdir(parents=True, exist_ok=True)
        npm = shutil.which("npm")
        if not (TOOLS_DIR / "package.json").exists():
            # (npm init -y rejects folder names starting with a dot)
            (TOOLS_DIR / "package.json").write_text('{"name": "openscholar-a11y-tools", "private": true}\n', encoding="utf-8")
        env = dict(os.environ)
        if find_browser():
            # Use the installed Chrome/Edge instead of puppeteer's own download.
            env["PUPPETEER_SKIP_DOWNLOAD"] = "true"
        subprocess.check_call([npm, "install", "--silent", *mn], cwd=TOOLS_DIR, env=env)
    print("setup complete" if not missing_python() and not missing_node() else "setup incomplete - see above")


if __name__ == "__main__":
    main()
