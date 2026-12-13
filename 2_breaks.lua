-- ============================================================
-- 2_breaks.lua
--
-- Pandoc 分页符、下一页分节符、换行符与横向页面处理
--
-- Markdown 中以 Div 类名声明（fenced_div）：
--   ::: pagebreak     → 分页符（<w:br w:type="page"/>）
--   ::: sectionbreak  → 下一页分节符（带 <w:sectPr> 的空段落）
--   ::: linebreak     → 换行符（<w:br/>）
--   ::: landscape     → 横向页节（前后自动插入纵向/横向节边界）
-- ============================================================


local pagebreak_count = 0
local sectionbreak_count = 0
local linebreak_count = 0
local landscape_count = 0


-- ============================================================
-- 页面参数（单位：twips，1 cm ≈ 567 twips）
-- 纵向页面尺寸须与 reference.docx 的页面设置一致（默认按 A4 设定）
-- ============================================================


local PAGE = {
  width  = 11906,  -- A4 纵向宽度
  height = 16838,  -- A4 纵向高度
  margin = 1440,   -- 页边距（约 2.54 cm）
  header = 708,    -- 页眉距离
  footer = 708,    -- 页脚距离
}


-- ============================================================
-- 日志（配色/分割线/格式的共用实现见 pmw_common.lua）
-- ============================================================

-- pandoc 的 package.path 不含过滤器所在目录，先注册脚本目录，
-- 才能 require 到同目录的 pmw_common.lua。
local script_dir = PANDOC_SCRIPT_FILE
  and PANDOC_SCRIPT_FILE:match("^(.*)/[^/]*$") or "."
package.path = script_dir .. "/?.lua;" .. package.path
local L = require("pmw_common")

local C = L.C
local SCRIPT_FILE = L.script_file
local separator = L.separator
local log = L.log

-- 标签配色：FILTER/DONE 红色，中间的 INFO 等信息输出绿色
local function log_filter(message) log(C.red,   "FILTER", message) end
local function log_info(message)   log(C.green, "INFO",   message) end
local function log_done(message)   log(C.red,   "DONE",   message) end


-- ============================================================
-- 逐项日志（默认关闭，保留原有功能）
-- ============================================================


local function log_break(message) log(C.green, "BREAK", message) end


-- ============================================================
-- OpenXML 节属性构造
-- ============================================================


local function pgsz_xml(landscape)
  -- 生成 <w:pgSz> 页面尺寸；横向时宽高互换并加 orient="landscape"
  if landscape then
    return string.format(
      '<w:pgSz w:w="%d" w:h="%d" w:orient="landscape"/>',
      PAGE.height, PAGE.width
    )
  end

  return string.format(
    '<w:pgSz w:w="%d" w:h="%d"/>',
    PAGE.width, PAGE.height
  )
end


local function sect_pr_xml(landscape)
  -- 生成完整 <w:sectPr>：nextPage 类型 + 页面尺寸 + 页边距
  return string.format(
    '<w:sectPr>' ..
    '<w:type w:val="nextPage"/>' ..
    '%s' ..
    '<w:pgMar w:top="%d" w:right="%d" w:bottom="%d" w:left="%d" ' ..
    'w:header="%d" w:footer="%d" w:gutter="0"/>' ..
    '</w:sectPr>',
    pgsz_xml(landscape),
    PAGE.margin, PAGE.margin, PAGE.margin, PAGE.margin,
    PAGE.header, PAGE.footer
  )
end


-- 生成承载节属性的空段落（用于结束一个节）。
-- OOXML 中节的属性记录在节最后一个段落的 pPr/sectPr 里。
local function sect_paragraph(landscape)
  return pandoc.RawBlock("openxml", string.format(
    "<w:p>\n  <w:pPr>\n    %s\n  </w:pPr>\n</w:p>\n",
    sect_pr_xml(landscape)
  ))
end


-- 将横向块内分节符的页面方向改为横向。
-- 横向块内部若再有 sectionbreak 类 Div，其 sectPr 需要横向尺寸。
local function to_landscape_raw(raw)
  if raw.format == "openxml" and raw.text:find("<w:sectPr>", 1, true) then
    local text = raw.text:gsub("<w:pgSz[^>]*/>", pgsz_xml(true))
    return pandoc.RawBlock("openxml", text)
  end

  return nil
end


-- 判断 RawBlock 是否包含指定关键字（用于识别分页符/分节符的 openxml 片段）
local function is_raw(block, keyword)
  return block ~= nil
    and block.t == "RawBlock"
    and block.format == "openxml"
    and block.text:find(keyword, 1, true) ~= nil
end


-- ============================================================
-- Pandoc 过滤器
-- ============================================================


-- ============================================================
-- Div 阶段：按类名把 pagebreak/sectionbreak/linebreak 替换为对应
-- openxml 片段；landscape 只处理块内的分节符方向，节边界交给 Blocks 阶段。
-- ============================================================

local function handle_div(div)
  local class = div.classes[1]

  if class == "pagebreak" then
    pagebreak_count = pagebreak_count + 1

    -- ======================================================
    -- 逐项分页符日志（默认关闭）
    -- ======================================================

    -- log_break("MATCH Div pagebreak ✅ 插入分页符")

    return pandoc.RawBlock("openxml", [[
<w:p>
  <w:pPr/>
  <w:r>
    <w:br w:type="page"/>
  </w:r>
</w:p>
]])


  elseif class == "sectionbreak" then
    sectionbreak_count = sectionbreak_count + 1

    -- ======================================================
    -- 逐项分节符日志（默认关闭）
    -- ======================================================

    -- log_break("MATCH Div sectionbreak ✅ 插入下一页分节符")

    return sect_paragraph(false)


  elseif class == "linebreak" then
    linebreak_count = linebreak_count + 1

    -- ======================================================
    -- 逐项换行符日志（默认关闭）
    -- ======================================================

    -- log_break("MATCH Div linebreak ✅ 插入换行符")

    return pandoc.RawBlock("openxml", [[
<w:p>
  <w:r>
    <w:br/>
  </w:r>
</w:p>
]])


  elseif class == "landscape" then
    -- ======================================================
    -- 横向块内的分节符同样需要横向页面属性
    -- 块本身的节边界在 Blocks 阶段统一处理
    -- ======================================================

    return pandoc.walk_block(div, { RawBlock = to_landscape_raw })
  end


  return div
end


-- ==========================================================
-- Blocks 阶段：处理横向块的节边界，并消除相邻分页符造成的空白页。
-- 横向节（nextPage）自动另起新页，因此：
--   - 横向块前紧邻的分页符不输出；
--   - 横向块后紧邻的分页符也不输出；
--   - 前方有纵向内容时，先插入纵向节结束标记再进入横向内容；
--   - 横向内容结束后插入横向节结束标记（回到纵向）。
-- ==========================================================

local function handle_blocks(blocks)
  local result = {}
  local skip_next_pagebreak = false

  for _, block in ipairs(blocks) do
    local dropped = skip_next_pagebreak and is_raw(block, 'w:type="page"')
    skip_next_pagebreak = false

    if dropped then
      -- 横向节自动从新页开始，紧随其后的分页符不输出，避免空白页

    elseif block.t == "Div" and block.classes[1] == "landscape" then

      -- 横向节自动从新页开始，前一个分页符不输出，避免空白页
      if is_raw(result[#result], 'w:type="page"') then
        table.remove(result)
      end

      -- 前方若为纵向内容（且不是分节符），插入纵向节结束标记
      if #result > 0 and not is_raw(result[#result], "<w:sectPr>") then
        table.insert(result, sect_paragraph(false))
      end

      for _, inner in ipairs(block.content) do
        table.insert(result, inner)
      end

      -- 横向节结束标记
      table.insert(result, sect_paragraph(true))

      landscape_count = landscape_count + 1
      skip_next_pagebreak = true

      -- ======================================================
      -- 逐项横向块日志（默认关闭）
      -- ======================================================

      -- log_break("MATCH Div landscape ✅ 插入横向节")

    else
      table.insert(result, block)
    end
  end

  return result
end


-- ==========================================================
-- Pandoc 阶段：先遍历处理（计数在遍历中累加），再输出汇总
-- ==========================================================

return {
  Pandoc = function(doc)
    separator()

    log_filter(SCRIPT_FILE .. " 开始处理")
    log_info("扫描文档标记: pagebreak / sectionbreak / linebreak / landscape")

    doc = doc:walk({
      Div = handle_div,
      Blocks = handle_blocks,
    })

    log_done(
      string.format(
        "分页符 %d 个，下一页分节符 %d 个，换行符 %d 个，横向块 %d 个  ✅ ",
        pagebreak_count,
        sectionbreak_count,
        linebreak_count,
        landscape_count
      )
    )

    separator()

    return doc
  end,
}