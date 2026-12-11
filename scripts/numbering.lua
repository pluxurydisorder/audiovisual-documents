-- Automatic numbering for figures, tables and displayed equations.
local figure_numbers, table_numbers = {}, {}
local figure_count, table_count, equation_count = 0, 0, 0

local function plain_text(blocks)
  if not blocks then return "" end
  return pandoc.utils.stringify(blocks)
end
local function clean_prefix(s, kind)
  if kind == "figure" then return (s:gsub("^%s*Рисунок%s+%d+%s*[—–-]%s*", "")) end
  return (s:gsub("^%s*Таблица%s+%d+%s*[—–-]%s*", ""))
end
local function caption_blocks(caption, kind, n)
  local raw = clean_prefix(plain_text(caption.long), kind)
  local prefix = kind == "figure" and ("Рисунок " .. n .. " — ") or ("Таблица " .. n .. " — ")
  return { pandoc.Plain({pandoc.Str(prefix .. raw)}) }
end

function Pandoc(doc)
  -- First pass builds ID -> current ordinal maps, so references work even when they precede objects.
  doc:walk({
    Figure = function(fig)
      figure_count = figure_count + 1
      if fig.identifier and fig.identifier ~= "" then figure_numbers[fig.identifier] = figure_count end
    end,
    Table = function(tbl)
      table_count = table_count + 1
      local cap = plain_text(tbl.caption.long)
      local id = cap:match("{#(tbl[%w%-_]+)}")
      if id then table_numbers[id] = table_count end
    end
  })
  figure_count, table_count = 0, 0
  return doc:walk({
    Figure = function(fig)
      figure_count = figure_count + 1
      fig.caption.long = caption_blocks(fig.caption, "figure", figure_count)
      return fig
    end,
    Table = function(tbl)
      table_count = table_count + 1
      local cap = plain_text(tbl.caption.long)
      local id = cap:match("{#(tbl[%w%-_]+)}")
      if id then
        tbl.attr.identifier = id
        cap = cap:gsub("%s*{#tbl[%w%-_]+}", "")
      end
      local clean = clean_prefix(cap, "table")
      tbl.caption.long = { pandoc.Plain({pandoc.Str("Таблица " .. table_count .. " — " .. clean)}) }
      return tbl
    end,
    Para = function(p)
      if #p.content == 1 and p.content[1].t == "Math" and p.content[1].mathtype == "DisplayMath" then
        equation_count = equation_count + 1
        local m = p.content[1]
        if FORMAT == "latex" then
          return pandoc.RawBlock("latex", "\\begin{equation}\n" .. m.text .. "\\tag{" .. equation_count .. "}\n\\end{equation}")
        else
          return pandoc.Div({pandoc.Para({m}), pandoc.Para({pandoc.Str("(" .. equation_count .. ")")})}, pandoc.Attr("", {"equation"}))
        end
      end
    end,
    Str = function(el)
      local id, suffix = el.text:match("^{{таблица:([%w%-_]+)}}([%.,;:]?)$")
      if id then
        local n = table_numbers["tbl-" .. id]
        if n then return pandoc.Str("таблице " .. n .. suffix) end
      end
      id, suffix = el.text:match("^{{рисунок:([%w%-_]+)}}([%.,;:]?)$")
      if id then
        local n = figure_numbers["fig-" .. id]
        if n then return pandoc.Str("рисунке " .. n .. suffix) end
      end
    end
  })
end
