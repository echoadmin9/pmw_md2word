-- ============================================================
-- pmw_common.lua —— 各 Lua 过滤器共用的日志与配色模块
--
-- 每个过滤器开头需要先把脚本目录注册进 package.path，
-- 再 require 本模块（pandoc 的 package.path 不含过滤器所在目录）：
--
--   local script_dir = PANDOC_SCRIPT_FILE
--       and PANDOC_SCRIPT_FILE:match("^(.*)/[^/]*$") or "."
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

M.C = {
  reset  = "\27[0m",
  bold   = "\27[1m",
  purple = "\27[38;2;139;32;138m",   -- #8B208A 分割线
  green  = "\27[38;2;55;171;120m",    -- #37AB78
  red    = "\27[38;2;189;0;38m",      -- #BD0026
}

M.SEPARATOR = string.rep("─", 88)

-- pandoc 提供当前过滤器脚本路径（绝对或相对，与 "Running filter ..."
-- 行一致），日志中打印完整文件名。
M.script_file = PANDOC_SCRIPT_FILE or "unknown.lua"


function M.separator()
  -- 输出 88 字符紫色分割线
  io.stderr:write(M.C.purple .. M.SEPARATOR .. M.C.reset .. "\n")
  io.stderr:flush()
end


function M.log(color, tag, fmt, ...)
  -- 通用日志：标签着色加粗、消息不配色；fmt 支持格式化参数
  io.stderr:write(
    color .. M.C.bold .. string.format("[%-8s]", tag) .. M.C.reset ..
    " " .. string.format(fmt, ...) .. "\n"
  )
  io.stderr:flush()
end


return M
