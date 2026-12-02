# Standards: what each requirement means and how the skill meets it

## EPUB 3 (EPUB Accessibility 1.1, WCAG 2.1 AA, 2.2 AA where possible)
| Requirement | How it's met |
|---|---|
| Navigation TOC | pandoc `--toc --toc-depth=3`: `nav epub:type="toc"` from the Word headings; landmarks nav. |
| Page list where relevant | Word paginates a copy; `assets/pagebreaks.lua` turns markers into `<span epub:type="pagebreak" role="doc-pagebreak" id="page-N" aria-label="Page N">`; `build_epub.py` writes `nav epub:type="page-list"`. Numbers match the PDF, declared as `pageBreakSource`. Use `--no-page-list` for born-digital items with no print equivalent. |
| Accessibility metadata | Computed from the content: `schema:accessMode` (textual, + visual if informative images), `accessModeSufficient`, `accessibilityFeature` (structuralNavigation, tableOfContents, readingOrder, displayTransformability, alternativeText, MathML, pageBreakMarkers, pageNavigation), `accessibilityHazard` (default none), `accessibilitySummary`, `dcterms:conformsTo` "EPUB Accessibility 1.1 - WCAG 2.1 Level AA", `a11y:certifiedBy`. |
| MathML | OMML -> MathML by pandoc `--mathml`; spoken `alttext`. |
| Alt text | From Word `descr`; decorative images get `alt=""` + `role="presentation"`. |
| Page titles (2.4.2), language (3.1.1) | Every content document gets `<title>` = section - book title, and `lang`/`xml:lang`. |
| Passes Ace | `publish.py` runs Ace; critical/serious = fail, moderate/minor = warning. |

Notes:
- `pageBreakSource` is **unprefixed** (EPUB default vocabulary, w3c/epub-specs#2667).
  Ace 1.4 fails `epub-pagesource` with `a11y:pageBreakSource`.
- Don't put `overflow:auto` on block maths in CSS: it creates a scrollable region
  without focusable content (axe `scrollable-region-focusable`, serious).
- Pandoc makes a chapter headed by the book title from any text before the first
  Heading 1 (bylines). We turn off pandoc's separate title page so the title
  isn't shown twice.
- EPUBCheck (needs Java) is not run; Ace checks accessibility, not every EPUB
  validity rule. If Java is available: `java -jar epubcheck.jar file.epub`.

## PDF (PDF/UA-1, checked like PAC 2024)
| Requirement | How it's met / checked |
|---|---|
| Tagged, reading order | Word export with `DocStructureTags`; order = Word's document order (inline images, no text boxes). |
| PDF/UA identifier | XMP `pdfuaid:part=1`. |
| Title | XMP `dc:title` + `DisplayDocTitle=true`. |
| Language | Catalog `/Lang`. |
| Bookmarks | `CreateBookmarks = headings`. |
| Figures | `/Alt` from Word alt text; decorative images become artifacts. |
| Tables | TH cells - see quirk below. |
| Maths | Formula tags with spoken `/Alt` + MathML in Word's `MSFT_MathML` attribute, exactly as Word 365 exports (verified with JAWS; no `/AF`, no `/ActualText`) (`pdf_math.py`); a count mismatch fails the build. |
| No image-only pages | `check_pdf.py IMAGE-ONLY`. |
| Fonts embedded, Unicode | `check_pdf.py FONT-*`. |
| Annotations | `/Tabs /S`, `/Contents` on links, in the tag tree. |

Word quirks the scripts handle:
- **TH cells come from the table-style "Header Row" option** (`tblLook firstRow`),
  not from "Repeat as header row" (`tblHeader`). `fix_docx.py table_headers` sets
  both; `check_docx.py` flags `TABLE-HEADER-LOOK`.
- Word doesn't embed a font used only for spaces (often ArialMT after a bullet);
  PAC reports it. `build_pdf.py` points it at an embedded font.
- Word tags equations as plain text: see maths.md.

What our checks can't do (PAC or a person must): confirm that *all* content is
tagged or an artifact, judge alt text quality, colour contrast, and whether the
reading order makes sense. Always finish with PAC 2024 and the screen-reader check.
