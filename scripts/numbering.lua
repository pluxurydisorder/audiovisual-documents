-- Automatic numbering for figures, tables and displayed equations.
-- HTML/PDF receive recalculated static labels at every build.
-- DOCX additionally receives stable caption identifiers and Word REF placeholders,
-- which build.py converts into SEQ/REF fields so in-text references update in Word.
local figure_numbers, table_numbers = {}, {}
local figure_count, table_count, equation_count = 0, 0, 0

local function plain_text(blocks)
  if not blocks then return "" end
  return pandoc.utils.stringify(blocks)
end

local function clean_prefix(s, kind)
  if kind == "figure" then
    s = s:gsub("^%s*Рисунок%s+%d+%s*[—–%-]%s*", "")
    s = s:gsub("[%s%.]+$", "") -- figure captions have no full stop at the end
    return s
  end
  return (s:gsub("^%s*Таблица%s+%d+%s*[—–%-]%s*", ""))
end

local function word_caption_id(id)
  if FORMAT == "docx" and id and id ~= "" then
    return "[[CAPTION_ID:" .. id .. "]]"
  end
  return ""
end

local function caption_blocks(caption, kind, n, id)
  local raw = clean_prefix(plain_text(caption.long), kind)
  local prefix = kind == "figure" and ("Рисунок " .. n .. " — ") or ("Таблица " .. n .. " — ")
  return { pandoc.Plain({pandoc.Str(prefix .. raw .. word_caption_id(id))}) }
end

local function replace_table_captions(blocks)
  local result = pandoc.Blocks({})
  for _, block in ipairs(blocks) do
    if block.t == "Table" then
      table_count = table_count + 1
      local cap = plain_text(block.caption.long)
      local id = cap:match("{#(tbl[%w%-_]+)}") or (block.attr and block.attr.identifier)
      if id then
        block.attr.identifier = id
        table_numbers[id] = table_count
        cap = cap:gsub("%s*{#tbl[%w%-_]+}", "")
      end
      local clean = clean_prefix(cap, "table")
      local label = "Таблица " .. table_count .. " — " .. clean .. word_caption_id(id)
      block.caption.long = {}
      block.caption.short = nil
      -- Separate paragraph before the actual table, never part of a table cell.
      if FORMAT:match("html") then
        result:insert(pandoc.Div({pandoc.Para({pandoc.Str(label)})}, pandoc.Attr("", {"table-caption"})))
      else
        result:insert(pandoc.Para({pandoc.Str(label)}))
      end
      result:insert(block)
    else
      if block.t == "Div" or block.t == "BlockQuote" then
        block.content = replace_table_captions(block.content)
      elseif block.t == "BulletList" or block.t == "OrderedList" then
        for i, item in ipairs(block.content) do
          block.content[i] = replace_table_captions(item)
        end
      end
      result:insert(block)
    end
  end
  return result
end

local function word_ref(kind, id)
  return "[[WORDREF:" .. kind .. ":" .. id .. "]]"
end

function Pandoc(doc)
  -- First pass builds stable ID -> current ordinal maps for all cross-references.
  doc:walk({
    Figure = function(fig)
      figure_count = figure_count + 1
      if fig.identifier and fig.identifier ~= "" then
        figure_numbers[fig.identifier] = figure_count
      end
    end,
    Table = function(tbl)
      table_count = table_count + 1
      local cap = plain_text(tbl.caption.long)
      local id = cap:match("{#(tbl[%w%-_]+)}") or (tbl.attr and tbl.attr.identifier)
      if id then table_numbers[id] = table_count end
    end
  })
  figure_count, table_count = 0, 0

  -- Give tables standalone caption paragraphs and rebuild table ordinals in document order.
  doc.blocks = replace_table_captions(doc.blocks)
  table_count = 0

  return doc:walk({
    Header = function(h)
      if h.level == 1 then
        local title = pandoc.utils.stringify(h.content)
        local page_start = {
          ["Введение"] = true,
          ["Понятие и виды аудиовизуальных документов"] = true,
          ["Заключение"] = true,
          ["Список источников"] = true
        }
        if page_start[title] then
          if FORMAT:match("latex") then
            return { pandoc.RawBlock("latex", "\\clearpage"), h }
          elseif FORMAT:match("html") then
            return { pandoc.RawBlock("html", '<div class="new-page-section"></div>'), h }
          end
        end
      end
    end,
    Figure = function(fig)
      figure_count = figure_count + 1
      fig.caption.long = caption_blocks(fig.caption, "figure", figure_count, fig.identifier)
      return fig
    end,
    Para = function(p)
      -- Some sentences use a figure as their grammatical subject: "Рисунок 3 ...".
      local first = p.content[1]
      if first and first.t == "Str" then
        local id = first.text:match("^{{рисунок:([%w%-_]+)}}")
        if id then
          local full_id = "fig-" .. id
          local n = figure_numbers[full_id]
          if n then
            if FORMAT == "docx" then
              first.text = first.text:gsub("^{{рисунок:[%w%-_]+}}", word_ref("figure-subject", full_id))
            else
              first.text = first.text:gsub("^{{рисунок:[%w%-_]+}}", "Рисунок " .. n)
            end
            p.content[1] = first
          end
        end
      end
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
      local changed = el.text
      changed = changed:gsub("{{таблица:([%w%-_]+)}}", function(id)
        local key = id:match("^tbl") and id or ("tbl-" .. id)
        local n = table_numbers[key]
        if not n then return "таблице [ссылка удалена]" end
        if FORMAT == "docx" then return word_ref("table", key) end
        return "таблице " .. n
      end)
      changed = changed:gsub("{{рисунок:([%w%-_]+)}}", function(id)
        local key = id:match("^fig") and id or ("fig-" .. id)
        local n = figure_numbers[key]
        if not n then return "рисунке [ссылка удалена]" end
        if id == "metadata" then
          if FORMAT == "docx" then return word_ref("figure-subject", key) end
          return "Рисунок " .. n
        end
        if FORMAT == "docx" then return word_ref("figure-oblique", key) end
        return "рисунке " .. n
      end)
      if changed ~= el.text then return pandoc.Str(changed) end
    end
  })
end
