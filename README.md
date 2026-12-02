# OpenScholar Accessibility

**OpenScholar Accessible Publisher** turns a Word (`.docx`) master into accessible
**PDF/UA**, **EPUB 3** and **HTML**, checks all three, and writes a report against the
OpenScholar Evidence Library checklist. It is part of the OpenScholar project.

It is packaged as an AI agent skill (`SKILL.md` plus scripts). The scripts do the
mechanical work: conversion, tagging, metadata and checking. The agent does the
parts that need judgement, such as describing images and recognising maths, and a
person reviews the result before publication.

## What it does

- **Audits the Word file:**
  - missing alt text and machine boilerplate ("A picture containing...");
  - skipped heading levels;
  - tables without header rows;
  - tracked changes and missing metadata.
- **Inspects images and maths.** It saves every image with its context and caption,
  and lists maths that is not a real Word equation: text typed with superscripts,
  Unicode symbols, pictures of equations and old Equation Editor objects.
- **Describes images by purpose, not appearance.**
  - Charts and diagrams get alternative text plus a visible long description.
  - Decoration is marked as decorative.
  - Descriptions go into Word's own description field, so they reach the PDF
    (Figure `/Alt`), the EPUB and the HTML (`alt`).
- **Converts maths into real equations.** LaTeX becomes a native Word equation, then MathML in every format, with spoken text from the Speech Rule Engine (ClearSpeak).
- **Writes PDF maths in the format verified with JAWS.** Each equation is a `Formula` tag with spoken
  `/Alt` and MathML in Microsoft Word's `MSFT_MathML` attribute. This is the same format Word 365 exports. JAWS in Firefox reads these
  equations and opens them in Math Viewer.
  - The PDF gets no `/AF` file, no `/ActualText` and no `<semantics>` wrapper, which made JAWS say "blank".
  - `references/maths.md` records the reasoning behind this format.
- **Checks every output:**
  - PDF: PAC-style checks;
  - EPUB: Ace by DAISY;
  - HTML: axe-core, WCAG 2.1 AA.
  - The build fails if the PDF and the Word file contain different numbers of equations.

## Requirements

- Windows with **Microsoft Word** (desktop) for the tagged PDF export. The EPUB and HTML can be built without it.
- Python 3.10+ and Node.js LTS.
- Chrome or Edge, used by Ace and axe-core.

```
python openscholar-accessible-publisher/scripts/setup.py --check
python openscholar-accessible-publisher/scripts/setup.py
```

## Usage

See [`openscholar-accessible-publisher/SKILL.md`](openscholar-accessible-publisher/SKILL.md) for the full workflow. In short:

```
python scripts/check_docx.py master.docx --meta master.metadata.json
python scripts/inspect_docx.py master.docx --out work/inspect
# review images and maths, write work/fix-plan.json
python scripts/fix_docx.py master.docx --plan work/fix-plan.json --out work/master.fixed.docx
python scripts/publish.py work/master.fixed.docx --meta master.metadata.json --out output --name master
```

A person should still test the outputs with screen readers and run PAC 2024 on the PDF.

## Tools and libraries

| Tool | Used for | Licence |
|---|---|---|
| Microsoft Word, via pywin32 | Tagged PDF export, page breaks | Proprietary; PSF |
| pandoc (pypandoc_binary) | LaTeX to Word equations; Word to EPUB and HTML | GPL-2.0+; MIT |
| python-docx, lxml | Auditing and fixing the Word file | MIT; BSD |
| pikepdf | PDF tagging, MathML, metadata | MPL-2.0 |
| Speech Rule Engine | Spoken text for equations | Apache-2.0 |
| Ace by DAISY | EPUB accessibility check | MIT |
| axe-core, Puppeteer | HTML WCAG check | MPL-2.0; Apache-2.0 |

These are installed separately by `setup.py`; none are bundled in this repository.

## Status

Verified with JAWS in Firefox on Windows: the PDF equations are readable and explorable in Math Viewer, and the HTML reads correctly.
Still to test: JAWS 2026, NVDA with MathCAT, Adobe Reader, and PAC 2024.

## Licence

MIT. See [LICENSE](LICENSE).
