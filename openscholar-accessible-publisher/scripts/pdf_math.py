"""Give Word-exported equations proper Formula tags with spoken alternative text.

Why: Word exports native equations as ordinary text inside P/Span tags, drawn in the
maths font (Cambria Math), and puts a whole line - words and maths together - into
one marked-content sequence. A screen reader hears loose glyphs: the fraction in
T = 2u sin θ / g comes out as "T = 2u sin θ g". PDF/UA wants maths in a Formula
tag with /Alt.

How:
  1. Split: inside each marked-content sequence, Word draws every run in its own
     q..Q / BT..ET block. Blocks drawn only in a maths font (plus fraction bars and
     radical lines between them) become their own marked-content sequences with new
     MCIDs; the struct tree and ParentTree are updated to match.
  2. Group: consecutive maths MCIDs inside one structure element (also across line
     breaks) are one equation.
  3. Tag: if the number of groups equals the number of equations in the Word file,
     each group is wrapped in a Formula element exactly as Microsoft Word 365 exports it:
       /Alt   spoken form (Speech Rule Engine, from MathML) - PDF/UA-1 requirement;
       /A << /O /MSFT_Office /MSFT_MathML (<math>...</math>) >>  the equation's MathML.
     Verified with JAWS in Firefox. MathML is always presentation-only: a <semantics>
     wrapper (from pandoc) made JAWS say "blank" in Firefox's PDF viewer.
     Otherwise nothing is saved and the reason is reported (build_pdf/publish then FAIL)
     - it never guesses.
  4. Plain text: maths-font ToUnicode maps are rewritten so glyphs extract as x, θ
     instead of Mathematical Italic code points (𝑥, 𝜃).
The file stays PDF 1.7 + PDF/UA-1 (what PAC 2024 validates).
"""
from __future__ import annotations

import pikepdf
from pikepdf import Name, Dictionary, Array, String

MATH_FONT_HINTS = ("cambriamath", "math", "stix", "latinmodern", "xits", "asana")
TEXT_OPS = {"Tj", "TJ", "'", '"'}


def is_math_font(base: str) -> bool:
    b = base.lower().split("+")[-1].replace(" ", "").replace("-", "")
    return any(h in b for h in MATH_FONT_HINTS)


# ----------------------------------------------------------------- content split
def _classify(chunk, names):
    fonts, text = set(), False
    font = None
    for operands, op in chunk:
        o = str(op)
        if o == "Tf":
            font = names.get(str(operands[0]), "")
        elif o in TEXT_OPS:
            text = True
            fonts.add(font or "")
    if not text:
        return "neutral"
    return "math" if all(is_math_font(f) for f in fonts) else "text"


def split_page(pdf, page, next_mcid):
    """Split mixed text/maths marked content on one page.
    Returns {old_mcid: [(new_mcid, kind), ...]} for sequences that were split, and next free MCID."""
    fonts = (page.get("/Resources") or {}).get("/Font") or {}
    names = {str(k): str(v.get("/BaseFont", "")) for k, v in fonts.items()}
    ops = list(pikepdf.parse_content_stream(page))
    out_ops, splits = [], {}
    i = 0
    while i < len(ops):
        operands, op = ops[i]
        if str(op) == "BDC" and len(operands) == 2 and isinstance(operands[1], pikepdf.Dictionary) and "/MCID" in operands[1]:
            # collect this marked-content sequence (depth-aware)
            depth, j = 1, i + 1
            while j < len(ops) and depth:
                o = str(ops[j][1])
                depth += 1 if o in ("BDC", "BMC") else -1 if o == "EMC" else 0
                j += 1
            inner = ops[i + 1:j - 1]
            # chunk at points where q-depth is back to 0 and we're outside BT..ET
            chunks, cur, q, in_bt, nested = [], [], 0, False, False
            for item in inner:
                o = str(item[1])
                cur.append(item)
                if o in ("BDC", "BMC"):
                    nested = True
                q += 1 if o == "q" else -1 if o == "Q" else 0
                in_bt = True if o == "BT" else False if o == "ET" else in_bt
                if q == 0 and not in_bt and o in ("Q", "ET", "f", "f*", "S", "s", "B", "b", "n", "Do"):
                    chunks.append(cur)
                    cur = []
            if cur:
                chunks.append(cur)
            kinds = [_classify(c, names) for c in chunks]
            if nested or "math" not in kinds or "text" not in kinds:
                out_ops.extend(ops[i:j])
                i = j
                continue
            # neutral chunks (fraction bars, radicals) join maths only when inside a maths run
            resolved = list(kinds)
            for k, kd in enumerate(kinds):
                if kd == "neutral":
                    left = next((x for x in reversed(resolved[:k]) if x != "neutral"), None)
                    right = next((x for x in kinds[k + 1:] if x != "neutral"), None)
                    resolved[k] = "math" if left == "math" and right == "math" else "text"
            segments = []
            for c, kd in zip(chunks, resolved):
                if segments and segments[-1][1] == kd:
                    segments[-1][0].extend(c)
                else:
                    segments.append([list(c), kd])
            old = int(operands[1].MCID)
            mapping = []
            for n, (seg_ops, kd) in enumerate(segments):
                mcid = old if n == 0 else next_mcid
                if n:
                    next_mcid += 1
                props = Dictionary({k: v for k, v in operands[1].items()})
                props.MCID = mcid
                out_ops.append(pikepdf.ContentStreamInstruction([operands[0], props], pikepdf.Operator("BDC")))
                out_ops.extend(pikepdf.ContentStreamInstruction(list(a), b) for a, b in seg_ops)
                out_ops.append(pikepdf.ContentStreamInstruction([], pikepdf.Operator("EMC")))
                mapping.append((mcid, kd))
            splits[old] = mapping
            i = j
            continue
        out_ops.append(ops[i])
        i += 1
    if splits:
        page.obj.Contents = pdf.make_stream(pikepdf.unparse_content_stream(out_ops))
    return splits, next_mcid


def mcid_kinds(pdf) -> dict:
    """{(page_objgen, mcid): 'math'|'text'|'neutral'} after splitting."""
    out = {}
    for page in pdf.pages:
        fonts = (page.get("/Resources") or {}).get("/Font") or {}
        names = {str(k): str(v.get("/BaseFont", "")) for k, v in fonts.items()}
        stack, seqs = [], {}
        for operands, op in pikepdf.parse_content_stream(page):
            o = str(op)
            if o == "BDC":
                p = operands[1] if len(operands) > 1 else None
                stack.append(int(p.MCID) if isinstance(p, pikepdf.Dictionary) and "/MCID" in p else None)
            elif o == "BMC":
                stack.append(None)
            elif o == "EMC":
                if stack:
                    stack.pop()
            cur = next((m for m in reversed(stack) if m is not None), None)
            if cur is not None and o not in ("BDC", "BMC"):
                seqs.setdefault(cur, []).append((operands, op))
        for mcid, seq in seqs.items():
            out[(page.obj.objgen, mcid)] = _classify(seq, names)
    return out


def math_mcids_outside_formula(pdf) -> int:
    """Count marked-content sequences containing maths-font text that are not inside a
    Formula element (used by check_pdf.py)."""
    has_math = set()
    for page in pdf.pages:
        fonts = (page.get("/Resources") or {}).get("/Font") or {}
        names = {str(k): str(v.get("/BaseFont", "")) for k, v in fonts.items()}
        stack, font = [], None
        for operands, op in pikepdf.parse_content_stream(page):
            o = str(op)
            if o == "BDC":
                p = operands[1] if len(operands) > 1 else None
                stack.append(int(p.MCID) if isinstance(p, pikepdf.Dictionary) and "/MCID" in p else None)
            elif o == "BMC":
                stack.append(None)
            elif o == "EMC" and stack:
                stack.pop()
            elif o == "Tf":
                font = names.get(str(operands[0]), "")
            elif o in TEXT_OPS and font and is_math_font(font):
                cur = next((m for m in reversed(stack) if m is not None), None)
                if cur is not None:
                    has_math.add((page.obj.objgen, cur))
    if not has_math:
        return 0
    outside = 0

    def walk(elem, in_formula):
        nonlocal outside
        if not isinstance(elem, pikepdf.Dictionary):
            return
        inf = in_formula or elem.get("/S") == Name.Formula
        for kid in _kids(elem):
            key = _mcid_of(kid, elem)
            if key is not None:
                if key in has_math and not inf:
                    outside += 1
            elif isinstance(kid, pikepdf.Dictionary) and kid.get("/Type") != Name.OBJR:
                walk(kid, inf)

    walk(pdf.Root.StructTreeRoot, False)
    return outside


# ----------------------------------------------------------------- struct tree
def _kids(elem):
    k = elem.get("/K")
    if k is None:
        return []
    return list(k) if isinstance(k, pikepdf.Array) else [k]


def _mcid_of(kid, elem):
    if isinstance(kid, int):
        pg = elem.get("/Pg")
        return (pg.objgen if pg is not None else None, int(kid))
    if isinstance(kid, pikepdf.Dictionary) and kid.get("/Type") == Name.MCR:
        pg = kid.get("/Pg") or elem.get("/Pg")
        return (pg.objgen if pg is not None else None, int(kid.MCID))
    return None


def _walk_elems(root):
    stack = [root]
    while stack:
        e = stack.pop()
        if not isinstance(e, pikepdf.Dictionary):
            continue
        yield e
        for k in reversed(_kids(e)):
            if isinstance(k, pikepdf.Dictionary) and k.get("/Type") not in (Name.MCR, Name.OBJR):
                stack.append(k)


def _parent_tree_arrays(pdf):
    out = {}

    def walk(node):
        nums = node.get("/Nums")
        if nums is not None:
            for i in range(0, len(nums), 2):
                out[int(nums[i])] = nums[i + 1]
        for k in node.get("/Kids") or []:
            walk(k)

    walk(pdf.Root.StructTreeRoot.ParentTree)
    return out


def apply_splits(pdf, all_splits):
    """Replace each split MCID kid with its new MCIDs; extend ParentTree arrays."""
    ptree = _parent_tree_arrays(pdf)
    sp_of = {p.obj.objgen: int(p.obj.StructParents) for p in pdf.pages if "/StructParents" in p.obj}
    for elem in _walk_elems(pdf.Root.StructTreeRoot):
        kids = _kids(elem)
        changed, new = False, []
        for kid in kids:
            key = _mcid_of(kid, elem)
            if key and key in all_splits:
                changed = True
                for mcid, _ in all_splits[key]:
                    if isinstance(kid, int):
                        new.append(mcid)
                    else:
                        d = Dictionary({k: v for k, v in kid.items()})
                        d.MCID = mcid
                        new.append(d)
                    arr = ptree.get(sp_of.get(key[0]))
                    if arr is not None:
                        while len(arr) <= mcid:
                            arr.append(None)
                        arr[mcid] = elem
            else:
                new.append(kid)
        if changed:
            elem.K = Array(new)


def find_groups(pdf, kinds):
    """Runs of consecutive maths MCID kids in one element, in reading order."""
    groups = []
    for elem in _walk_elems(pdf.Root.StructTreeRoot):
        run = []
        for i, kid in enumerate(_kids(elem)):
            key = _mcid_of(kid, elem)
            if key is not None and kinds.get(key) == "math":
                run.append(i)
            else:
                if run:
                    groups.append((elem, run))
                run = []
        if run:
            groups.append((elem, run))
    return groups


# ----------------------------------------------------------------- plain-letter text
def _plain(ch: str) -> str:
    """Mathematical Alphanumeric Symbols (U+1D400-1D7FF: 𝑥 𝜃 ...) and U+210E (ℎ) -> the
    ordinary letter. Italic is presentation; screen readers often say "blank" or
    "mathematical italic small x" for these, and search/copy break."""
    import unicodedata
    cp = ord(ch)
    if 0x1D400 <= cp <= 0x1D7FF or cp == 0x210E:
        return unicodedata.normalize("NFKC", ch)
    return ch


def _parse_tounicode(data: bytes):
    import re
    text = data.decode("latin-1")
    cs = re.search(r"begincodespacerange(.*?)endcodespacerange", text, re.S)
    width = len(re.findall(r"<([0-9A-Fa-f]+)>", cs.group(1))[0]) // 2 if cs else 2
    mapping = {}
    for block in re.findall(r"beginbfchar(.*?)endbfchar", text, re.S):
        for src, dst in re.findall(r"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]*)>", block):
            mapping[int(src, 16)] = bytes.fromhex(dst).decode("utf-16-be", "replace")
    for block in re.findall(r"beginbfrange(.*?)endbfrange", text, re.S):
        for lo, hi, rest in re.findall(r"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*(\[[^\]]*\]|<[0-9A-Fa-f]*>)", block):
            lo, hi = int(lo, 16), int(hi, 16)
            if rest.startswith("["):
                for i, d in enumerate(re.findall(r"<([0-9A-Fa-f]*)>", rest)):
                    mapping[lo + i] = bytes.fromhex(d).decode("utf-16-be", "replace")
            else:
                base = bytes.fromhex(rest[1:-1])
                for i in range(hi - lo + 1):  # last UTF-16 code unit increments
                    b = bytearray(base)
                    v = int.from_bytes(b[-2:], "big") + i
                    b[-2:] = v.to_bytes(2, "big")
                    mapping[lo + i] = bytes(b).decode("utf-16-be", "replace")
    return width, mapping, (cs.group(0) if cs else None)


def _write_tounicode(width: int, mapping: dict, codespace: str | None) -> bytes:
    lines = ["/CIDInit /ProcSet findresource begin", "12 dict begin", "begincmap",
             "/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def",
             "/CMapName /Adobe-Identity-UCS def", "/CMapType 2 def",
             codespace or f"1 begincodespacerange\n<{'00' * width}> <{'FF' * width}>\nendcodespacerange"]
    items = sorted(mapping.items())
    for i in range(0, len(items), 100):
        chunk = items[i:i + 100]
        lines.append(f"{len(chunk)} beginbfchar")
        lines += [f"<{k:0{width * 2}X}> <{v.encode('utf-16-be').hex().upper()}>" for k, v in chunk]
        lines.append("endbfchar")
    lines += ["endcmap", "CMapName currentdict /CMap defineresource pop", "end", "end"]
    return "\n".join(lines).encode("latin-1")


def plain_math_text(pdf) -> int:
    """Rewrite the ToUnicode maps of maths fonts so their glyphs extract as ordinary
    letters (x, θ) instead of Mathematical Italic code points. Glyphs and layout are
    unchanged. Returns the number of code mappings changed."""
    changed, seen = 0, set()
    for page in pdf.pages:
        for _, font in ((page.get("/Resources") or {}).get("/Font") or {}).items():
            if font.objgen in seen or not is_math_font(str(font.get("/BaseFont", ""))):
                continue
            seen.add(font.objgen)
            tu = font.get("/ToUnicode")
            if not isinstance(tu, pikepdf.Stream):
                continue
            width, mapping, cs = _parse_tounicode(tu.read_bytes())
            new = {k: "".join(_plain(c) for c in v) for k, v in mapping.items()}
            n = sum(1 for k in mapping if mapping[k] != new[k])
            if n:
                font.ToUnicode = pdf.make_stream(_write_tounicode(width, new, cs))
                changed += n
    return changed


MATHML_NS = "http://www.w3.org/1998/Math/MathML"
MATHML_MIME = "application/mathml+xml"


def clean_mathml(mathml: str, spoken: str | None) -> str | None:
    """Standalone MathML for embedding: MathML namespace on <math>, TeX annotation kept
    inside <semantics>, spoken form as alttext. Returns None if it doesn't parse."""
    from lxml import etree
    try:
        root = etree.fromstring(mathml.strip().encode("utf-8"))
    except etree.XMLSyntaxError:
        return None
    if etree.QName(root).localname != "math":
        return None
    if etree.QName(root).namespace != MATHML_NS:
        for el in root.iter():
            if isinstance(el.tag, str):
                el.tag = "{%s}%s" % (MATHML_NS, etree.QName(el).localname)
    if spoken and not root.get("alttext"):
        root.set("alttext", spoken)
    etree.cleanup_namespaces(root, top_nsmap={None: MATHML_NS})
    return etree.tostring(root, encoding="unicode")


def mathml_filespec(pdf, mathml: str, n: int):
    """A PDF 2.0 associated file (ISO 32000-2 14.13) carrying the equation's MathML.
    This is what Firefox's PDF viewer (pdf.js) reads for a Formula element and turns into
    real MathML in the accessibility tree, so JAWS/NVDA can explore the maths there.
    Shape matches the LaTeX tagging project's PDF/UA-2 output: Filespec with F and UF
    (PDF/UA requirement), AFRelationship /Supplement, EmbeddedFile stream with
    Subtype application/mathml+xml."""
    fname = f"formula-{n}.mml"
    ef = pdf.make_stream(mathml.encode("utf-8"))
    ef.Type = Name.EmbeddedFile
    ef.Subtype = Name("/" + MATHML_MIME)
    ef.Params = Dictionary(Size=len(mathml.encode("utf-8")))
    return pdf.make_indirect(Dictionary(Type=Name.Filespec, F=String(fname), UF=String(fname),
                                        Desc=String(f"MathML for formula {n}"),
                                        AFRelationship=Name.Supplement, EF=Dictionary(F=ef, UF=ef)))


def msft_mathml(formula) -> str | None:
    """MathML stored the way Microsoft Word (build >= 16.0.18526) exports it:
    /A << /O /MSFT_Office /MSFT_MathML (MathML string) >> on the Formula."""
    a = formula.get("/A")
    for d in (a if isinstance(a, pikepdf.Array) else [a]):
        if isinstance(d, pikepdf.Dictionary) and d.get("/O") == Name.MSFT_Office and "/MSFT_MathML" in d:
            return str(d.MSFT_MathML)
    return None


def presentation_only(mathml: str) -> str:
    """Drop <semantics>/<annotation> wrappers: Word writes plain MathML Core in MSFT_MathML."""
    from lxml import etree
    root = etree.fromstring(mathml.encode("utf-8"))
    ns = "{%s}" % MATHML_NS
    for sem in list(root.iter(ns + "semantics")):
        kids = [k for k in sem if etree.QName(k).localname not in ("annotation", "annotation-xml")]
        parent = sem.getparent()
        i = parent.index(sem)
        parent.remove(sem)
        for j, k in enumerate(kids):
            parent.insert(i + j, k)
    return etree.tostring(root, encoding="unicode")


def formula_mathml(pdf, formula) -> str | None:
    """The MathML attached to a Formula element (/AF associated file, else the Microsoft
    MSFT_MathML attribute), or None."""
    afs = formula.get("/AF")
    if afs is None:
        return msft_mathml(formula)
    for af in (afs if isinstance(afs, pikepdf.Array) else [afs]):
        if not isinstance(af, pikepdf.Dictionary) or af.get("/AFRelationship") != Name.Supplement:
            continue
        ef = af.get("/EF")
        if ef is None:
            continue
        st = ef.get("/UF") if "/UF" in ef else ef.get("/F")
        if isinstance(st, pikepdf.Stream) and st.get("/Subtype") == Name("/" + MATHML_MIME):
            return st.read_bytes().decode("utf-8", "replace")
    return msft_mathml(formula)


def tag_formulas(pdf_path: str, speech: list, latex: list, mathml: list | None = None,
                 embed_mathml: bool = True, actual_text: bool = False, af_mathml: bool = False) -> dict:
    """Default = Microsoft Word's own export format, and nothing else:
        Formula + /Alt (spoken) + /A << /O /MSFT_Office /MSFT_MathML (MathML string) >>
    Verified with JAWS in Firefox (test file B, 2026-12-02).
    Root cause of the "blank" readings: MathML wrapped in <semantics> (pandoc adds it to
    carry the TeX <annotation>). Firefox's PDF viewer strips the annotation but keeps the
    empty <semantics> wrapper, and JAWS reads that as "blank". Firefox prefers /AF over
    MSFT_MathML, so files with an /AF copy (A, C) exposed the wrapped MathML.
    All MathML written to the PDF is now presentation-only (no <semantics>).
    af_mathml / actual_text exist only for retests; they are off by default."""
    mathml = mathml if (mathml and embed_mathml) else [None] * len(speech)
    with pikepdf.open(pdf_path, allow_overwriting_input=True) as pdf:
        if "/StructTreeRoot" not in pdf.Root:
            return {"tagged": 0, "note": "PDF is not tagged"}
        if not speech:
            return {"tagged": 0, "note": "no equations in the Word file"}
        # 1. split mixed marked content
        all_splits = {}
        for page in pdf.pages:
            mx = -1
            for operands, op in pikepdf.parse_content_stream(page):
                if str(op) == "BDC" and len(operands) > 1 and isinstance(operands[1], pikepdf.Dictionary) and "/MCID" in operands[1]:
                    mx = max(mx, int(operands[1].MCID))
            splits, _ = split_page(pdf, page, mx + 1)
            for old, mapping in splits.items():
                all_splits[(page.obj.objgen, old)] = mapping
        apply_splits(pdf, all_splits)
        # 2. group
        kinds = mcid_kinds(pdf)
        groups = find_groups(pdf, kinds)
        if len(groups) != len(speech):
            return {"tagged": 0, "mismatch": True, "found": len(groups), "split_sequences": len(all_splits),
                    "note": f"found {len(groups)} maths regions but the Word file has {len(speech)} equations; "
                            "PDF maths left untagged - see references/maths.md (count mismatch)"}
        # 3. wrap in Formula elements (last first, so indexes in shared K arrays stay valid)
        ptree = _parent_tree_arrays(pdf)
        sp_of = {p.obj.objgen: int(p.obj.StructParents) for p in pdf.pages if "/StructParents" in p.obj}
        with_mathml = 0
        items = list(zip(groups, speech, latex, mathml))
        for n, ((elem, idxs), sp, tex, mm) in reversed(list(enumerate(items, 1))):
            kids = _kids(elem)
            moved = [kids[i] for i in idxs]
            spoken = sp or tex or "equation"
            # /Alt satisfies PDF/UA (Matterhorn 17-002).
            formula = pdf.make_indirect(Dictionary(Type=Name.StructElem, S=Name.Formula, P=elem,
                                                   K=Array(moved), Alt=String(spoken)))
            if actual_text:
                formula.ActualText = String(" " + spoken + " ")
            clean = clean_mathml(mm, sp) if mm else None
            if clean:
                # Microsoft Word's format: MathML Core string in an MSFT_Office attribute object.
                formula.A = Dictionary(O=Name.MSFT_Office, MSFT_MathML=String(presentation_only(clean)))
                if af_mathml:  # PDF 2.0 associated file - testing only, see docstring
                    formula.AF = Array([mathml_filespec(pdf, presentation_only(clean), n)])
                with_mathml += 1
            if elem.get("/Pg") is not None:
                formula.Pg = elem.Pg
            new_k = kids[:idxs[0]] + [formula] + kids[idxs[-1] + 1:]
            elem.K = Array(new_k)
            for kid in moved:
                key = _mcid_of(kid, elem)
                arr = ptree.get(sp_of.get(key[0])) if key else None
                if arr is not None and key[1] < len(arr):
                    arr[key[1]] = formula
        plain = plain_math_text(pdf)
        pdf.save(pdf_path)
        return {"tagged": len(groups), "with_mathml": with_mathml, "plain_text_glyphs": plain, "split_sequences": len(all_splits),
                "note": f"Formula tags with spoken /Alt added; {with_mathml} with MathML (Word MSFT_MathML format)"}
