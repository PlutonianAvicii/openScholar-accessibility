# Writing image descriptions

Alt text is what a screen-reader user gets instead of the picture. It should give
them what a sighted reader takes from the image **in this place in this document**.
Always look at the image itself first; the caption and nearby text tell you why
it is there.

## Decide what kind of image it is

| Image | What to write |
|---|---|
| Informative photo or illustration | Alt text: what matters about it here. |
| Chart, graph, diagram | Alt text: chart type + the main finding. **Plus** `long_description`: the data, trends or relationships, in sentences or a short list. |
| Image of text (a quote, a table as a picture) | The text itself. A table as a picture is better rebuilt as a real Word table; tell the user. |
| Equation picture | Not alt text: convert it with `latex` (see maths.md). |
| Decoration (rules, borders, background flourishes, logos repeated on every page) | `"decorative": true`. |
| Logo that identifies an organisation once | The organisation's name ("OpenScholar logo" is fine). |
| Scanned page | Can't be fixed with alt text; ask for the source text. |

## Alt text rules of thumb
- Lead with what it is when that matters ("Line graph of...", "Photo of...") and
  then the point. Don't start with "Image of" or "Picture of": screen readers already
  announce it as an image.
- Aim for about 150 characters; 250 at most. Longer detail goes in `long_description`.
- Don't repeat the caption word for word; complement it. If the caption already
  says everything, the alt text can be short.
- Use the document's language and terms. Write numbers and units as the text does.
- Don't guess. If you can't read a label, say what you can see and tell the user.
- Never accept auto-generated alt text ("A picture containing...", "Description
  automatically generated"); `check_docx.py` flags it.

## Long descriptions
`fix_docx.py` inserts `long_description` as a visible paragraph ("Description of
figure: ...") after the image or its caption. Visible is deliberate: it helps
everyone (low vision, cognitive, print readers) and survives every format (EPUB,
PDF, HTML) without relying on reader support for hidden descriptions.
Good long descriptions give the values a sighted reader would read off the chart,
in a sensible order, and state the comparison the author wants noticed.

## Example
Chart: projectile trajectories for 30°, 45°, 60°.
- alt: "Line graph of height against horizontal distance for projectiles launched
  at 20 m/s at 30°, 45° and 60°. The 60° path rises highest and the 45° path travels furthest."
- long_description: "The 30° path peaks at about 5 m and lands at about 35 m. The 45°
  path peaks at about 10 m and lands furthest, at about 41 m. The 60° path peaks
  highest, at about 15 m, and lands at about 35 m, the same range as the 30° path."
