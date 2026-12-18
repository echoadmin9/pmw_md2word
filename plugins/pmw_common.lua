-- ============================================================
-- pmw_common.lua —— 各 Lua 过滤器共用的日志与配色模块
--
-- 每个过滤器开头需要先把脚本目录注册进 package.path，
-- 再 require 本模块（pandoc 的 package.path 不含过滤器所在目录）：
--
--   -- Windows 上是反斜杠路径（UNC 时为 \\?\UNC\…），先统一成 / 再去前缀
--   local script_path = (PANDOC_SCRIPT_FILE or ""):gsub("\\", "/")
--   script_path = script_path:gsub("^//%?/UNC/", "//"):gsub("^//%?/", "")
--   local script_dir = script_path:match("^(.*)/[^/]*$") or "."
--   package.path = script_dir .. "/?.lua;" .. package.path
--   local L = require("pmw_common")
--
-- 提供：
--   L.C            配色表（reset / bold / purple / green / red）
--   L.SEPARATOR    88 字符分割线
--   L.script_file  当前过滤器脚本路径（PANDOC_SCRIPT_FILE）
--   L.separator()  输出紫色分割线
--   L.log(color, tag, fmt, ...)  标签着色加粗、消息不配色，
--                                fmt 支持 printf 风格格式化参数
--
-- 标签配色约定（全项目统一，用户指定调色板）：
--   红色 #BD0026  FILTER / DONE / WARNING / ERROR
--   绿色 #37AB78  中间的 INFO / SVG / BIB 等信息
--   紫色 #8B208A  分割线（包装层另有紫色，本模块只管插件层）
-- ============================================================

local M = {}

-- 颜色开关：调用方（core/make_word.py / pmw_md2word.sh）在 stderr 被
-- 重定向到文件/管道时设置 PMW_COLOR=0，此时所有日志输出纯文本，
-- 避免日志中出现转义序列乱码；未设置（如直接以 pandoc
-- --lua-filter 运行）时保持彩色。
if os.getenv("PMW_COLOR") == "0" then
  M.C = { reset = "", bold = "", purple = "", green = "", red = "" }
else
  M.C = {
    reset  = "\27[0m",
    bold   = "\27[1m",
    purple = "\27[38;2;139;32;138m",   -- #8B208A 分割线
    green  = "\27[38;2;55;171;120m",    -- #37AB78
    red    = "\27[38;2;189;0;38m",      -- #BD0026
  }
end

M.SEPARATOR = string.rep("─", 88)

-- 当前插件脚本的路径（PANDOC_SCRIPT_FILE 可能是绝对或相对路径）。
-- 日志里统一显示成相对包根目录的形式（如 plugins/1_fix_etal.lua），
-- 与 core/restore_svg.py、plugins/5_table_style.py 的 [FILTER] 行一致。
local _raw_script = (PANDOC_SCRIPT_FILE or "unknown.lua"):gsub("\\", "/")
M.script_file = _raw_script:match("plugins/[^/]+$") or _raw_script


function M.separator()
  -- 输出 88 字符紫色分割线
  io.stderr:write(M.C.purple .. M.SEPARATOR .. M.C.reset .. "\n")
  io.stderr:flush()
end


function M.log(color, tag, fmt, ...)
  -- 通用日志：标签着色加粗、消息不配色；fmt 支持格式化参数。
  -- 没有格式化参数时不做 string.format——消息里可能含 %（如文件名
  -- "50%.svg"），无条件格式化会抛 "invalid conversion"。
  local message = select("#", ...) > 0 and string.format(fmt, ...) or fmt

  io.stderr:write(
    color .. M.C.bold .. string.format("[%-8s]", tag) .. M.C.reset ..
    " " .. message .. "\n"
  )
  io.stderr:flush()
end


return M
