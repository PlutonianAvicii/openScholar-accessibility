-- Turn ZZOSPAGE<n>ZZ markers (inserted by Word at the start of each printed page,
-- see word_com.py) into accessible page-break markers.
--  * Markers at the start of a heading move to just before it (keeps TOC/heading text clean).
--  * Markers that landed in Title/Author/Abstract (pandoc metadata) are removed.
--  * Page 1 has no marker in Word (it would land in the Title); it is added at the top of the body.

local PAT = "ZZOSPAGE(%d+)ZZ"
local seen = false

local function marker(n)
  if FORMAT:match("epub") then
    return string.format('<span epub:type="pagebreak" role="doc-pagebreak" id="page-%s" aria-label="Page %s"></span>', n, n)
  end
  return string.format('<span role="doc-pagebreak" id="page-%s" aria-label="Page %s"></span>', n, n)
end

local function strip(s) return (s:gsub(PAT, "")) end

local function split_str(s)
  local out = pandoc.List()
  local pos = 1
  while true do
    local a, b, n = s:find(PAT, pos)
    if not a then break end
    if a > pos then out:insert(pandoc.Str(s:sub(pos, a - 1))) end
    out:insert(pandoc.RawInline("html", marker(n)))
    pos = b + 1
  end
  if pos <= #s then out:insert(pandoc.Str(s:sub(pos))) end
  return out
end

local function Header(h)
  local found = pandoc.List()
  h.content = h.content:walk({ Str = function(s)
    for n in s.text:gmatch(PAT) do found:insert(n) end
    return pandoc.Str(strip(s.text))
  end })
  if #found == 0 then return nil end
  seen = true
  h.identifier = h.identifier:gsub("zzospage%d+zz%-?", "")
  local blocks = pandoc.List()
  for _, n in ipairs(found) do blocks:insert(pandoc.RawBlock("html", marker(n))) end
  blocks:insert(h)
  return blocks
end

local function Str(el)
  if el.text:find(PAT) then
    seen = true
    return split_str(el.text)
  end
end

local function Doc(doc)
  -- clean metadata
  doc.meta = pandoc.Pandoc({}, doc.meta):walk({ Str = function(s)
    if s.text:find(PAT) then return pandoc.Str(strip(s.text)) end
  end }).meta
  -- A Word "Title" paragraph can come through as a first-level heading that repeats
  -- the title page. Drop it when it is the first heading and matches the title.
  local title = doc.meta.title and pandoc.utils.stringify(doc.meta.title) or ""
  local norm = function(s) return (s:lower():gsub("%W", "")) end
  for i, b in ipairs(doc.blocks) do
    if b.t == "Header" then
      if title ~= "" and norm(pandoc.utils.stringify(b)) == norm(title) then
        doc.blocks:remove(i)
      end
      break
    elseif b.t ~= "RawBlock" then
      break
    end
  end
  if seen then
    doc.blocks:insert(1, pandoc.RawBlock("html", marker("1")))
  end
  return doc
end

return { { Header = Header }, { Str = Str }, { Pandoc = Doc } }
