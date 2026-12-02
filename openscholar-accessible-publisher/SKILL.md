---
name: openscholar-accessible-publisher
description: Turn a Word (.docx) master into an accessible EPUB 3, a tagged PDF/UA file and an accessible HTML page for the OpenScholar Evidence Library, and check them. EPUB follows EPUB Accessibility 1.1 + WCAG 2.1 AA with nav TOC, page list, schema.org accessibility metadata, MathML maths and alt text, and must pass DAISY Ace; PDF is tagged PDF/UA with reading order, bookmarks, title, language, Formula tags for maths, no image-only pages, and PAC-style checks. Use this whenever someone wants to make a document, paper, report, thesis, teaching note or submission accessible, convert Word to EPUB or accessible PDF, fix alt text, turn typed or pictured equations into MathML, add accessibility metadata, run Ace or PAC-style checks, optimise a submitted EPUB, or prepare an item for OpenScholar - even if they only say "make this docx accessible" or "get this ready for the library".
---

# OpenScholar Accessible Publisher

Turn a submitted Word master into **EPUB 3**, **PDF/UA** and **HTML** files that meet the
OpenScholar Evidence Library checklist, and produce a report of what passed and
what a person still has to check.

The scripts do the mechanical work (conversion, metadata, tagging, checking). Your
job is the part that needs judgement: describing images, recognising maths that
isn't real maths, fixing structure, and explaining the result honestly.

## Before you start

```
python scripts/setup.py --check      # installs nothing; says what's missing
python scripts/setup.py              # installs python libs (bundled pandoc) + Ace + speech engine
```
Needs Python 3.10+, Node.js, and **Microsoft Word on Windows** for the PDF (Word's
own tagger produces the best tag tree from a .docx). Without Word you can still build
the EPUB; say plainly that the PDF needs Word.

`word_com.py` drives Word through COM (pywin32). It starts its own hidden Word
instance with `DisplayAlerts = 0` and works on a temporary copy of the .docx, so
dialogs can't block it. Things that still break it:
- the output PDF is open in Adobe Reader (locked) - close it first; `build_pdf.py`
  stops with a clear message if it is;
- the .docx is in a sync folder that hasn't finished downloading, or is protected
  (IRM / "Mark as final" / password) - copy it locally or remove the protection;
- running without a signed-in desktop session (e.g. a Windows service).

Work in a `work/` folder next to the submission. **Never modify the submitter's
original .docx**; `fix_docx.py` always writes a new file.

## Workflow

### 1. Metadata
The checklist requires title, authors, date, a short plain-language abstract,
keywords, language (BCP 47, e.g. `en-GB`) and licence. Copy
`assets/metadata.template.json` to `<name>.metadata.json` and fill it from what the
user gave you and the document itself. Don't invent an abstract, licence or date:
draft from the document if useful, and ask the user to confirm. Optional:
`identifier` (DOI), `accessibility.summary`, `accessibility.hazards` (default `["none"]`).

### 2. Audit the Word master
```
python scripts/check_docx.py master.docx --meta master.metadata.json
python scripts/inspect_docx.py master.docx --out work/inspect
```
`check_docx.py` reports blocking errors (missing alt text, skipped heading levels,
no table header row, tracked changes, missing metadata...) and warnings.
`inspect_docx.py` saves every image to `work/inspect/images/` with its context and
caption, and lists **math candidates**: maths typed as text, superscript runs, Unicode
symbols, short-and-wide images that may be equations, and old OLE equation objects.

### 3. Look, decide, write a fix plan
- **Inspect every image file visually** (open it with whatever image viewing you
  have) before writing anything about it.
  Write alt text from what the image shows *in this document's context*. Follow
  `references/alt-text.md`: purpose not appearance, ~150 characters, no "image of".
  Charts and diagrams also get a `long_description` with the data or relationships
  a sighted reader gets from them. Pure decoration (rules, flourishes) gets
  `"decorative": true`.
- **Equation pictures** become real equations: give the image a `latex` value.
- **Typed maths** (from `math_candidates`): give each formula a `match` (the plain
  `text` as printed, superscripts flattened, e.g. `u2 sin2θ`) and the `latex`. A
  paragraph that is only a formula needs no `match` and becomes a display equation.
  Read `references/maths.md`: what to convert, what to leave (a lone θ in a
  sentence), and how to write LaTeX that is *spoken* well.
- Fake headings -> `headings`, tables without header rows -> `table_headers`.

The plan format is documented at the top of `scripts/fix_docx.py`. Then:
```
python scripts/fix_docx.py master.docx --plan work/fix-plan.json --out work/master.fixed.docx
python scripts/check_docx.py work/master.fixed.docx --meta master.metadata.json   # must PASS
python scripts/inspect_docx.py work/master.fixed.docx --out work/inspect-after    # images described, maths native
```
If something can't be fixed from the file (a scanned page, a chart with no source
data, a missing licence), stop and ask the user rather than guessing.

### 4. Build and check
```
python scripts/publish.py work/master.fixed.docx --meta master.metadata.json --out output --name master
```
This builds both formats and checks them:
- **PDF**: Word tagged export -> fixes (/Lang, DisplayDocTitle, PDF/UA identifier,
  XMP, tab order, space-only fonts) -> each equation wrapped in a **Formula tag**
  with spoken `/Alt` and its **MathML in Microsoft Word's format**
  (`/A << /O /MSFT_Office /MSFT_MathML (...) >>`), exactly what Word 365 exports and the
  format verified with JAWS. **Locked:** don't add `/AF` or `/ActualText`; with them JAWS
  read every equation as "blank". `check_pdf.py` enforces this.
- **EPUB 3**: pandoc (MathML, nav TOC, landmarks) -> page markers placed by Word so
  the page list matches the PDF -> spoken `alttext` on every `<math>` ->
  accessibility metadata computed from the content -> **Ace**.
- **HTML**: one self-contained page (pandoc, MathML with spoken `alttext`, TOC, the
  same page markers, skip link and `<main>`) -> **axe-core** WCAG 2.1 AA check. This is
  the format where screen-reader maths works best (JAWS Math Viewer, NVDA+MathCAT).
- `output/report.md` maps every result onto the OpenScholar checklist.

Options: `--formats epub,pdf,html` (any subset); `--no-page-list` for born-digital items with
no print equivalent; `--epub submitted.epub` to optimise an EPUB the author supplied
(adds metadata, alttext, titles, language; then runs Ace).

### 5. Verify before you claim success
- Read `output/report.md`. Any FAIL means not done: fix the cause (usually in the
  Word file) and rebuild. Don't hand-edit the outputs.
- Render a PDF page or two and look at them (e.g. `pypdfium2`: `PdfDocument(p)[0].render(scale=1.3).to_pil().save(...)`),
  especially pages with equations and figures.
- A maths **count mismatch** (Word has N equations, the PDF shows a different
  number of maths regions) is a hard FAIL: no Formula tags are added, `report.md`
  shows `MATH-COUNT-MISMATCH`, and the exit code is non-zero. Fix the Word file
  (see `references/maths.md`) and rebuild; never ship that PDF.

### 6. Report to the user
Say what was fixed (alt text written, equations converted, headings and tables
repaired), what passed, and what is still for a person:
- **Run PAC 2024** on the PDF (our checks mirror PAC's but aren't PAC; PAC also
  verifies all content is tagged or an artifact). Never say an item "passes PAC"
  unless PAC was actually run.
- **Screen-reader user check** before the DOI (checklist section 6):
  - the **PDF** with JAWS (and NVDA+MathCAT): each equation read as maths from the
    `MSFT_MathML` attribute (the locked format, see `references/maths.md`);
  - the **HTML** in a browser + JAWS: equations explorable with Math Viewer
    (Insert+Space, then =). This is the reference experience for maths;
  - the EPUB in Thorium Reader (or Apple Books): MathML, page list, TOC.
  Record viewer + screen-reader versions; support varies by version.
  Tell testers to close and reopen a PDF after a rebuild; viewers cache open files.

## Files
- `scripts/check_docx.py` – Word master audit (errors block conversion)
- `scripts/inspect_docx.py` – images + math candidates for your review
- `scripts/fix_docx.py` – applies the fix plan (alt text, LaTeX -> Word equations, headings, tables, metadata)
- `scripts/publish.py` – build + check + report (uses the modules below)
- `scripts/build_epub.py`, `build_pdf.py`, `build_html.py` (+ `axe_check.js`), `check_pdf.py`, `pdf_math.py`, `math_speech.py`, `word_com.py`
- `references/alt-text.md` – writing image descriptions
- `references/maths.md` – maths conversion, LaTeX for good speech, troubleshooting
- `references/standards.md` – what each requirement means and how it is met; known Word/pandoc quirks
- `assets/` – metadata template, EPUB CSS, pandoc page-break filter

## Project
Part of the OpenScholar project; to be released as an open-source GitHub project.
