-- ============================================================
-- 1_fix_etal.lua
--
-- 修复英文参考文献中的 et al. 及标点格式
--
-- 原理：citeproc 生成的每条参考文献是一个 id 为 "ref-<citationId>"
-- 的 Div。本过滤器先用 pandoc.utils.references(doc) 读取文献元数据，
-- 按 citationId 建立语言映射；再遍历这些 Div：
--   1. 英文文献：把"等"替换为 "et al."，全角标点改半角；
--   2. 修复跨 run 空格丢失（见 fix_span_space）。
-- 中文文献的 Div 原样保留。
-- ============================================================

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

-- ============================================================
-- UTF-8 编码常量
-- ============================================================

local ZH_ETAL   = "\231\173\137"   -- 等
local EN_ETAL   = "et al."
local ZH_COMMA  = "\239\188\140"   -- ，
local ZH_LPAREN = "\239\188\136"   -- （
local ZH_RPAREN = "\239\188\137"   -- ）
local ZH_COLON  = "\239\188\154"   -- ：

-- ============================================================
-- 语言判断
-- ============================================================

local function is_english(langid)
  -- 判断 CSL 语言标识是否属于英文（en / en-US 等变体均视为英文）
  if not langid then return false end
  langid = langid:lower():match("^%s*(.-)%s*$")
  return langid == "english"
    or langid == "american"
    or langid == "british"
    or langid == "australian"
    or langid == "canadian"
    or langid == "newzealand"
    or langid == "usenglish"
    or langid == "ukenglish"
    or langid:match("^en$") ~= nil
    or langid:match("^en%-") ~= nil
end

-- ============================================================
-- 单个 Str 文本替换
-- ============================================================

local function fix_str(t)
  -- 单个 Str 文本的修复规则：
  --   1. 中文"等。" → 英文 "et al."（先带句点、再不带，两种写法都覆盖）
  --   2. 全角标点 → 半角（逗号/括号后补空格，冒号后补空格）
  --   3. 清理连续空格
  -- 1. "等." → "et al."
  local new_t = t:gsub(ZH_ETAL .. "%.", EN_ETAL)

  if new_t == t then
    new_t = t:gsub(ZH_ETAL, EN_ETAL)
  end

  -- 2. 全角标点 → 半角
  new_t = new_t:gsub(ZH_COMMA,  ", ")
  new_t = new_t:gsub(ZH_LPAREN, "(")
  new_t = new_t:gsub(ZH_RPAREN, ")")
  new_t = new_t:gsub(ZH_COLON,  ": ")

  -- 3. 清理连续空格
  new_t = new_t:gsub("  +", " ")

  -- 保留末尾空格，避免跨 run 空格丢失
  -- new_t = new_t:gsub("%s+$", "")

  return new_t
end

-- ============================================================
-- 修复跨 run 空格丢失问题
-- ============================================================

local function fix_span_space(inlines)
  -- 修复跨 run 空格丢失：
  -- 文档转换器（如 pandoc → docx）会把文本拆成多个 run，
  -- "xxx <强调>yyy</强调>" 中强调前的空格容易在 Word 里丢失。
  -- 这里把 Str 末尾的空格挪到后一个 Strong/Emph/Span 的开头，
  -- 保证空格始终显式存在于 run 内容中。
  local result = {}

  for i, el in ipairs(inlines) do
    if el.t == "Str" and el.text:match(" $") then
      local next_el = inlines[i + 1]

      if next_el and (
        next_el.t == "Strong" or
        next_el.t == "Emph" or
        next_el.t == "Span"
      ) then
        table.insert(
          result,
          pandoc.Str(el.text:gsub(" +$", ""))
        )

        local inner = next_el.content

        table.insert(
          inner,
          1,
          pandoc.Str(" ")
        )

        if next_el.t == "Strong" then
          table.insert(
            result,
            pandoc.Strong(inner)
          )
        elseif next_el.t == "Emph" then
          table.insert(
            result,
            pandoc.Emph(inner)
          )
        else
          table.insert(
            result,
            pandoc.Span(inner, next_el.attr)
          )
        end

        inlines[i + 1] = nil
      else
        table.insert(result, el)
      end
    elseif el ~= nil then
      table.insert(result, el)
    end
  end

  return result
end

-- ============================================================
-- 主逻辑
-- ============================================================

local function process(doc)
  -- 主逻辑：
  --   Step 1：从参考文献元数据建立 citationId → 语言 的映射；
  --   Step 2：遍历文档，对英文文献的 Div 做文本替换与跨 run 空格修复。
  local lang_map = {}
  local refs = pandoc.utils.references(doc)

  separator()

  log(C.red, "FILTER", SCRIPT_FILE .. " 开始处理")
  log(C.green, "BIB", "共加载文献 %d 条", #refs)

  -- ========================================================
  -- Step 1：建立语言映射
  -- ========================================================

  local en_count = 0

  for _, ref in ipairs(refs) do
    local lang = ref.language

    if lang then
      local lang_str = type(lang) == "string"
        and lang or pandoc.utils.stringify(lang)

      lang_map[ref.id] = lang_str

      local en = is_english(lang_str)

      if en then
        en_count = en_count + 1
      end

      -- =================================================
      -- 逐条文献日志（默认关闭）
      -- 取消注释即可恢复原有颜色及格式
      -- =================================================

      -- log(
      --   en and C.green or C.red,
      --   en and "EN" or "ZH",
      --   "%-45s lang=%s",
      --   ref.id,
      --   lang_str
      -- )

    else
      -- =================================================
      -- 缺失语言信息日志（默认关闭）
      -- =================================================

      -- log(
      --   C.red,
      --   "WARNING",
      --   "%-45s lang=nil（将跳过）",
      --   ref.id
      -- )
    end
  end

  -- ========================================================
  -- Step 2：遍历文档并替换
  -- ========================================================

  local replace_count = 0

  local result = doc:walk({
    Div = function(div)
      local key = div.identifier
        and div.identifier:match("^ref%-(.+)$")

      if not key then
        return nil
      end

      if not is_english(lang_map[key]) then
        return nil
      end

      -- 替换 Str 文本
      local new_div = div:walk({
        Str = function(s)
          local new_t = fix_str(s.text)

          if new_t ~= s.text then
            replace_count = replace_count + 1

            -- =====================================
            -- 逐条替换日志（默认关闭）
            -- =====================================

            -- log(
            --   C.green,
            --   "FIX",
            --   "%q  ->  %q",
            --   s.text,
            --   new_t
            -- )

            return pandoc.Str(new_t)
          end
        end,
      })

      -- 修复跨 run 空格
      new_div = new_div:walk({
        Para = function(para)
          local fixed = fix_span_space(
            para.content
          )

          return pandoc.Para(fixed)
        end,

        Plain = function(plain)
          local fixed = fix_span_space(
            plain.content
          )

          return pandoc.Plain(fixed)
        end,
      })

      return pandoc.Div(
        new_div.content,
        new_div.attr
      )
    end,
  })

  -- ========================================================
  -- 汇总
  -- ========================================================

  log(
    C.red,
    "DONE",
    "英文文献 %d 篇，共替换 %d 处",
    en_count,
    replace_count
  )

  separator()

  return result
end

return {
  { Pandoc = process }
}
