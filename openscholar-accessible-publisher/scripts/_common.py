"""Shared helpers: metadata loading, tool discovery, result objects."""
from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
from dataclasses import dataclass, field, asdict
from pathlib import Path

SKILL_DIR = Path(__file__).resolve().parent.parent
ASSETS = SKILL_DIR / "assets"

# Where setup.py installs the Node tools (Ace, axe-core, puppeteer).
TOOLS_DIR = Path(os.environ.get("A11Y_TOOLS", Path.home() / ".openscholar-a11y-tools"))

DEFAULT_PUBLISHER = "OpenScholar"
CONFORMANCE = "EPUB Accessibility 1.1 - WCAG 2.1 Level AA"


@dataclass
class Finding:
    level: str          # "error" (blocks approval), "warning", "info"
    code: str
    message: str
    where: str = ""
    fix: str = ""


@dataclass
class Result:
    check: str
    findings: list = field(default_factory=list)
    info: dict = field(default_factory=dict)

    def add(self, level, code, message, where="", fix=""):
        self.findings.append(Finding(level, code, message, where, fix))

    @property
    def errors(self):
        return [f for f in self.findings if f.level == "error"]

    @property
    def warnings(self):
        return [f for f in self.findings if f.level == "warning"]

    @property
    def passed(self):
        return not self.errors

    def to_dict(self):
        return {"check": self.check, "passed": self.passed, "info": self.info,
                "findings": [asdict(f) for f in self.findings]}

    def print_summary(self):
        status = "PASS" if self.passed else "FAIL"
        print(f"[{status}] {self.check}: {len(self.errors)} error(s), {len(self.warnings)} warning(s)")
        for f in self.findings:
            if f.level == "info":
                continue
            loc = f" ({f.where})" if f.where else ""
            print(f"  - {f.level.upper()} {f.code}{loc}: {f.message}")
            if f.fix:
                print(f"      fix: {f.fix}")

    def save(self, path):
        Path(path).write_text(json.dumps(self.to_dict(), indent=2, ensure_ascii=False), encoding="utf-8")


def load_metadata(meta_path: str | None, docx_path: str | None = None) -> dict:
    """Load submission metadata (JSON). Missing fields fall back to the Word core properties."""
    meta: dict = {}
    if meta_path:
        meta = json.loads(Path(meta_path).read_text(encoding="utf-8"))
    if docx_path and str(docx_path).lower().endswith(".docx"):
        try:
            import docx  # python-docx
            cp = docx.Document(docx_path).core_properties
            meta.setdefault("title", cp.title or None)
            if cp.author and not meta.get("authors"):
                meta["authors"] = [a.strip() for a in cp.author.replace(";", ",").split(",") if a.strip()]
            if cp.keywords and not meta.get("keywords"):
                meta["keywords"] = [k.strip() for k in cp.keywords.replace(";", ",").split(",") if k.strip()]
            if cp.language and not meta.get("language"):
                meta["language"] = cp.language
            if cp.subject and not meta.get("abstract"):
                meta["abstract"] = cp.subject
        except Exception as exc:  # noqa: BLE001
            print(f"note: could not read core properties: {exc}", file=sys.stderr)
    meta = {k: v for k, v in meta.items() if v not in (None, "", [])}
    meta.setdefault("publisher", DEFAULT_PUBLISHER)
    return meta


REQUIRED_META = ["title", "authors", "date", "abstract", "keywords", "language", "licence"]


def missing_metadata(meta: dict) -> list[str]:
    return [k for k in REQUIRED_META if not meta.get(k)]


def find_node_bin(name: str) -> list[str] | None:
    """Return a command list for a Node CLI, preferring the tools dir, then PATH, then npx."""
    exe = name + (".cmd" if os.name == "nt" else "")
    local = TOOLS_DIR / "node_modules" / ".bin" / exe
    if local.exists():
        return [str(local)]
    on_path = shutil.which(name)
    if on_path:
        return [on_path]
    return None


def find_browser() -> str | None:
    """A Chromium-based browser for Ace's puppeteer. System Chrome/Edge avoids puppeteer's
    own ~150 MB download, which is fragile behind proxies and antivirus."""
    if os.environ.get("PUPPETEER_EXECUTABLE_PATH"):
        return os.environ["PUPPETEER_EXECUTABLE_PATH"]
    candidates = [
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
        "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
    ]
    for c in candidates:
        if Path(c).exists():
            return c
    for name in ("google-chrome", "chromium", "chromium-browser", "microsoft-edge"):
        p = shutil.which(name)
        if p:
            return p
    return None


def node_env() -> dict:
    env = dict(os.environ)
    env.setdefault("A11Y_TOOLS", str(TOOLS_DIR))
    b = find_browser()
    if b:
        env["PUPPETEER_EXECUTABLE_PATH"] = b
    return env


def run(cmd, **kw):
    print("$ " + " ".join(str(c) for c in cmd), file=sys.stderr)
    return subprocess.run([str(c) for c in cmd], capture_output=True, text=True,
                          encoding="utf-8", errors="replace", **kw)
