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
-- PANDOC_SCRIPT_FILE 在 Windows 上是反斜杠路径，UNC 时还是
-- \\?\UNC\server\share\… 这种扩展形式：先统一成 /、去掉 \\?\ 前缀，
-- 再取目录，否则 require("pmw_common") 在 Windows 上会找不到
local script_path = (PANDOC_SCRIPT_FILE or ""):gsub("\\", "/")
script_path = script_path:gsub("^//%?/UNC/", "//"):gsub("^//%?/", "")
local script_dir = script_path:match("^(.*)/[^/]*$") or "."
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
  --   1. 中文“等./等” → 英文 "et al."（先处理带句点的写法）
  --   2. 全角标点 → 半角（逗号/括号后补空格，冒号后补空格）
  --   3. 清理连续空格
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

  -- 故意不清理末尾空格：末尾空格用于跨 run 保留间隔。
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
  --
  -- 用 while 而非 ipairs：匹配到的 Str 与强调节点要一起跳过
  -- （i + 2）；若在 ipairs 循环中把 inlines[i + 1] 置 nil，
  -- 下一轮 ipairs 会读到 nil 而提前结束，丢掉后续所有节点。
  local result = {}
  local i = 1

  while i <= #inlines do
    local el = inlines[i]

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

        -- 把空格插入强调内容开头（原地修改 content 是有意的：
        -- 强调节点本身随后会被重新构造，旧引用不再使用）
        local inner = next_el.content
        table.insert(inner, 1, pandoc.Str(" "))

        if next_el.t == "Strong" then
          table.insert(result, pandoc.Strong(inner))
        elseif next_el.t == "Emph" then
          table.insert(result, pandoc.Emph(inner))
        else
          table.insert(result, pandoc.Span(inner, next_el.attr))
        end

        i = i + 2
      else
        table.insert(result, el)
        i = i + 1
      end
    else
      table.insert(result, el)
      i = i + 1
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
