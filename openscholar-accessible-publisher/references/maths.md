# Maths

Goal: every formula becomes a **native Word equation** (OMML). From there:
- EPUB/HTML: pandoc converts it to **MathML**; we add spoken `alttext`.
- PDF: Word typesets it; `pdf_math.py` wraps it in a **Formula** tag with spoken
  `/Alt` and the MathML in Word's `MSFT_MathML` attribute (see "PDF maths format").

Maths that stays as typed text or a picture is not accessible: a screen reader
reads "u2 sin2θ / 2g" as "u two sin two theta slash two g", and a picture as nothing.

## What to convert
Convert anything with structure: equations and expressions with operators,
powers, subscripts, fractions, roots, sums, integrals, units with exponents
(`m s−2`), and every equation image or old Equation Editor/MathType object.

Leave as text: a single variable or symbol inside a sentence ("at angle θ",
"mean μ"), degrees (45°), plain numbers. Screen readers read Unicode Greek letters
fine, and converting each one adds noise.

## Writing the plan entries
- `match` is the paragraph's **plain** text as `inspect_docx.py` prints in `text`:
  superscripts/subscripts are ordinary characters (`u2 sin2θ / 2g`). The `marked`
  field (`u^{2} sin^{2}θ`) is only there to show you what is a superscript.
  Whitespace is ignored. Each `match` must be unique within its paragraph; make it
  longer if a shorter piece appears twice.
- Several formulas in one paragraph are fine (one entry each).
- A paragraph that contains only a formula: omit `match`, it becomes a display equation.
- Equation image: `{"image": n, "latex": "..."}`. Check the picture carefully;
  transcribe exactly what it shows.

## LaTeX that is spoken well
The spoken form comes from Speech Rule Engine (ClearSpeak). It infers meaning from
structure, so write semantic LaTeX:
- Functions: `\sin`, `\cos`, `\log`, `\exp` (not `sin`), so it says "sine theta".
- Fractions: `\frac{a}{b}`, not `a/b`, so it says "a over b" / "the fraction with numerator..."
- Mean: `\bar{x}` (spoken "x overline"/"x bar").
- Units: `\mathrm` (`9.81\ \mathrm{m\,s^{-2}}`, `8.314\ \mathrm{J\,mol^{-1}\,K^{-1}}`).
  Speech strips `mathvariant="normal"`, so `mol` is spoken "mol", not "m o l".
  **Don't use `\text{}` inside equations:** Word draws it in a text font, which splits the
  equation into several maths regions in the PDF and causes a count-mismatch FAIL.
- `ln` is spoken "natural log" (ClearSpeak preference set in `math_speech.js`).
- Known engine quirk: a concentration bracket at the very start, `[A] = ...`, is spoken
  "A equals open bracket A close bracket ...". Only the spoken fallback (`/Alt`, `alttext`)
  is affected; JAWS Math Viewer reads the MathML itself.
- Brackets that scale: `\left( ... \right)`.
- Implicit products that could look like function calls ("g t squared" spoken as
  "g of t squared"): write `g\,t^{2}` or `\tfrac{1}{2} g t^{2}` and check the speech.
Known fix applied automatically: capital Delta (Δ) is spoken "capital delta"
(the engine otherwise says "triangle"), and pandoc's `mathvariant="normal"` on
Greek letters is dropped (otherwise "normal sigma").

Check the speech: after building, the EPUB `<math alttext="...">` values and the
PDF Formula `/Alt` values are the spoken forms; read a few aloud in your head.

## PDF: how Formula tagging works, and the count-mismatch case
Word puts each line's text and maths into one marked-content sequence. `pdf_math.py`
splits these at Word's per-run drawing blocks, keeps text drawn in a maths font
(Cambria Math) plus fraction bars between them together, groups consecutive maths
pieces into equations (also across line breaks), and only if the number of groups
equals the number of equations in the Word file does it add the Formula tags.
Otherwise it adds no Formula tags, and `publish.py` records a **FAIL**
(`MATH-COUNT-MISMATCH: found N maths regions but the Word file has M equations`) and
exits non-zero. Usual causes and fixes:
- An equation uses a non-maths font for some characters (a Normal Text run inside
  the equation). Retype it with Word's equation editor or via `fix_docx.py` LaTeX.
- Two equations touch with no text between them: put them in separate paragraphs
  or add words between them.
- A different maths font: add its name to `MATH_FONT_HINTS` in `pdf_math.py`.
`check_pdf.py` reports `MATH-UNTAGGED` for any maths left outside Formula tags.
PAC itself does not catch this, which is why our check is stricter.

## PDF maths format: LOCKED (verified with JAWS, 2026-12-02)
Each Formula gets exactly what Microsoft Word 365 exports (Word build >= 16.0.18526;
https://learn.microsoft.com/en-us/office/pdf/word/wordpdfaccessibility), and nothing else:
- `/Alt` = spoken form (PDF/UA-1 requirement);
- `/A << /O /MSFT_Office /MSFT_MathML (<math xmlns=...>...</math>) >>` = MathML Core as a
  string (no <semantics>/<annotation> wrapper).
Test results (skill-test/output/jaws-test/TEST-LOG.md), JAWS in Firefox: this format
(file B) reads well. A (+ `/AF`) and C (+ `/AF` + `/ActualText`) read "blank".
**Root cause (confirmed by inspecting Firefox's accessibility DOM):** Firefox prefers
`/AF` over MSFT_MathML; our `/AF` copy was pandoc MathML wrapped in `<semantics>` (with
a TeX `<annotation>`). The viewer strips the annotation, leaves an empty-looking
`<semantics>` wrapper, and JAWS reads it as "blank". B's MathML has no wrapper.
Rule: **MathML written to a PDF is always presentation-only** (`presentation_only()`),
and `check_pdf.py` fails `<semantics>` in a Formula's MathML.
`check_pdf.py` (under publish.py) fails a Formula without MSFT_MathML, or with `/AF` or
`/ActualText`. `tag_formulas(af_mathml=True, actual_text=True)` exist only for retests
(e.g. JAWS 2026 / NVDA+MathCAT with PDF 2.0 files).
Older Word (e.g. Office 2019, build 16.0.10xxx) exports equations as plain text with no
Formula tags; `pdf_math.py` adds the Formula tags itself, whatever the Word version.

## How screen readers get the maths in each format (set expectations honestly)
- **EPUB / HTML (MathML):** JAWS, NVDA (with MathCAT) and VoiceOver read MathML as
  maths and let the user explore it (JAWS Math Viewer: Insert+Space, then =). This is
  the only format with interactive maths. Point maths-heavy readers to it.
- **HTML (best for maths):** a normal web page with MathML. JAWS/NVDA/VoiceOver read and
  explore it in every browser. `build_html.py` makes it; point maths readers here first.
- **PDF (Word MSFT_MathML format):** verified with JAWS in Firefox (test file B): equations are
  read correctly and Math Viewer opens (Insert+Space, then =) - interactive, like HTML.
- History, so nobody re-tries dead ends: (1) `/Alt` only, original Mathematical Italic
  glyphs: JAWS read raw glyphs. (2) `/Alt` + `/ActualText` + PDF 2.0 `/AF` MathML: in
  Firefox 161 the viewer put `<math>` inside the page `<canvas>`, hid the visible text and
  dropped `/Alt`; JAWS said "blank". (3) Word format + `/AF` (A) or + `/AF` + `/ActualText`
  (C): "blank", because Firefox used the `/AF` copy, which had a `<semantics>` wrapper.
  Word format alone (B, no wrapper): works.
- **Visible text under the maths:** Word maps maths letters to Mathematical Italic code
  points (U+1D465 𝑥, U+1D703 𝜃), which break search and copy and which screen readers may
  read as "blank". `pdf_math.plain_math_text` rewrites the maths fonts' ToUnicode maps to
  plain letters (x, θ); glyphs and layout are unchanged.
- The file stays PDF 1.7 / PDF/UA-1, which PAC 2024 validates.
- Testers must close and reopen the PDF after a rebuild; viewers cache the open file.

## Old equation objects (Equation Editor 3.0, MathType OLE)
They convert to pictures. In Word, MathType can convert them to Office Math; or
treat them like equation images: read them (they render in the PDF) and write the
LaTeX in the plan.
