-- ============================================================
-- 3_replace_nbsp.lua
--
-- 把所有 U+00A0 不间断空格（NBSP）替换为普通空格 U+0020。
--
-- 为什么需要：
--   - Markdown 中常以 &nbsp; 或从网页/PDF 复制文本时混入 NBSP；
--   - NBSP 在 Word 里是不可断行空格，会造成换行异常、
--     两端对齐时字距突兀，且中英文混排检索/复制时难以察觉；
--   - 统一替换为普通空格后，正文与参考文献的排版更可控。
--
-- 只处理 Str 节点（普通文本），Code/CodeBlock 等原样输出节点不动。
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

-- 标签配色：FILTER/DONE 红色（与其余过滤器统一）
local function log_filter(message) log(C.red,  "FILTER", message) end
local function log_done(message)   log(C.red,  "DONE",   message) end


-- ============================================================
-- 过滤器
-- ============================================================

local nbsp_count = 0


local function replace_str(el)
  -- 单个 Str 回调：把 U+00A0 替换为普通空格，并累计替换次数
  local replaced
  el.text, replaced = el.text:gsub("\u{00A0}", " ")
  nbsp_count = nbsp_count + replaced
  return el
end


return {
  -- 单 Pandoc 函数模式：先遍历替换（计数在遍历中累加），
  -- 遍历完成后才输出汇总，保证 [DONE] 里的数字是最终值。
  Pandoc = function(doc)
    separator()
    log_filter(SCRIPT_FILE .. " 开始处理")

    doc = doc:walk({ Str = replace_str })

    log_done(string.format("共替换 %d 处不间断空格", nbsp_count))
    separator()
    return doc
  end,
}
