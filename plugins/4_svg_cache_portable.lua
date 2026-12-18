-- ============================================================
-- 4_svg_cache_portable.lua
--
-- 跨平台版 Pandoc SVG → PNG 并行缓存过滤器（供 pmw / pmw.bat / core/make_word.py
-- 使用；pmw_md2word.sh 走跨平台回退路径时同样使用）
--
-- 与 4_svg_cache.lua 逻辑一致，仅把 Linux 专用命令替换为对
-- Python 辅助程序 core/helper.py 的调用（跨平台）：
--   sha256sum / rsvg-convert / GNU parallel
--     → core/helper.py sha256 <文件>
--     → core/helper.py parallel <任务文件>
--
-- Windows UTF-8 路径说明：Lua 原生 io.open/io.popen/os.execute
-- 按 ANSI 代码页解释路径，中文文件名（如 LTG-元素周期表.svg）
-- 会打不开。因此：
--   - 存在性检查用 pandoc.system.list_directory（Haskell 实现）；
--   - 文件读写/改名用 pandoc.system.read_file/write_file/rename/remove
--     （pandoc ≥ 3.7.1；旧版回退 io.open，中文路径受限）；
--   - core/helper.py 调用统一走 pandoc.pipe（宽字符 API 创建进程，
--     UTF-8 安全，且不再受 cmd 8K 命令长度限制）。
--
-- 需要的环境变量（由 pmw / pmw.bat / core/make_word.py 设置；
-- pmw_md2word.sh 退到跨平台过滤器时同样会设置）：
--   SVG_PROJECT_NAME  项目目录名
--   SVG_MD_BASENAME   Markdown 文件名（不含扩展名）
--   SVG_PYTHON        Python 解释器路径
--   SVG_HELPER        core/helper.py 路径
--   SVG_BACKEND       可选，由 core/make_word.py / pmw_md2word.sh 选定的转换后端
--                     （rsvg-convert / resvg），core/helper.py 据此转换；
--                     未设置时 core/helper.py 按平台默认顺序自动选择
--   SVG_DPI / SVG_JOBS  可选，默认 300 / 256；小于 1 的非法值回退默认
--
-- Manifest 与任务文件：
--   <项目>/tmp/<名称>_manifest.json
--   <项目>/tmp/<名称>_parallel_jobs.txt
--
-- 图片路径解析规则（./test/xxx 写法相对于 Markdown 所在目录）：
--   1. 已以“项目目录/”开头的路径（存在则直接使用）
--   2. 项目目录/原路径（项目内相对路径）
--   3. 相对于工作目录的路径（仅非 SVG）
--   4. 旧项目名映射
--
-- SVG：转换为 PNG 并写入 Manifest，由 core/restore_svg.py 恢复矢量图。
-- 非 SVG（png/jpg/gif 等）：不转换，只把路径改写为可被 Pandoc
-- 找到的绝对路径。
-- 远程链接与 data: URI：保持原样。
-- ============================================================


-- ============================================================
-- 路径与项目名识别
-- ============================================================

local function normalize_path(path)
  -- 统一路径分隔符（\ → /）并去掉开头的 ./
  local normalized = tostring(path):gsub("\\", "/")

  while normalized:sub(1, 2) == "./" do
    normalized = normalized:sub(3)
  end

  return normalized
end

local function validate_relative_path(path)
  -- 校验为安全的项目内相对路径：非空、非绝对、无换行、无 . 或 .. 段
  if path == "" or path:sub(1, 1) == "/" then
    error("不允许使用空路径或绝对路径: " .. path)
  end

  if path:find("[\r\n]") then
    error("路径不能包含换行符: " .. path)
  end

  for component in path:gmatch("[^/]+") do
    if component == "." or component == ".." then
      error("不安全的路径: " .. path)
    end
  end
end

local MARKDOWN_EXTENSIONS = {
  md = true,
  markdown = true,
  mdown = true,
  mkd = true,
  mkdn = true,
  mdwn = true,
}

local function project_from_input(path)
  -- 从 Markdown 输入路径推导项目目录名；非 Markdown 扩展名返回 nil
  local normalized = normalize_path(path)
  local extension = normalized:match("%.([^./]+)$")

  if not extension or not MARKDOWN_EXTENSIONS[extension:lower()] then
    return nil
  end

  -- 输入为绝对路径且位于当前工作目录下时，
  -- 先转换为相对于当前工作目录的路径。
  local cwd = os.getenv("PWD")

  if cwd and cwd ~= "" then
    cwd = normalize_path(cwd)

    while #cwd > 1 and cwd:sub(-1) == "/" do
      cwd = cwd:sub(1, -2)
    end

    if cwd:sub(1, 1) == "/" then
      local prefix = cwd == "/" and "/" or (cwd .. "/")

      if normalized:sub(1, #prefix) == prefix then
        normalized = normalized:sub(#prefix + 1)
      end
    end
  end

  local directory = normalized:match("^(.*)/[^/]+$")

  if not directory or directory == "" then
    return nil
  end

  -- 对于 project/subdir/file.md，优先取相对于工作目录的第一层目录 project。
  local project = directory:match("^([^/]+)")

  -- 绝对路径或 ../ 开头的路径，回退到 Markdown 所在目录的末级目录名。
  if not project or project == "." or project == ".." then
    project = directory:match("([^/]+)$")
  end

  if not project or project == "" or project == "." or project == ".." then
    return nil
  end

  return project
end

local function md_basename_from_input(path)
  -- 从 Markdown 输入路径提取文件名（不含扩展名）；非法输入返回 nil
  local normalized = normalize_path(path)
  local extension = normalized:match("%.([^./]+)$")

  if not extension or not MARKDOWN_EXTENSIONS[extension:lower()] then
    return nil
  end

  local name = normalized:match("([^/]+)%.[^./]+$")

  if not name or name == "" or name == "." or name == ".." then
    return nil
  end

  return name
end

local function detect_project()
  -- 确定项目目录名：环境变量 SVG_PROJECT_NAME 优先，
  -- 否则从 pandoc 输入文件路径推导；多个不同项目名则报错。
  -- 推荐由调用方显式传入，避免复杂输入路径导致歧义。
  local configured = os.getenv("SVG_PROJECT_NAME")

  if configured and configured ~= "" then
    local project = normalize_path(configured)

    while #project > 1 and project:sub(-1) == "/" do
      project = project:sub(1, -2)
    end

    validate_relative_path(project)

    return project
  end

  local projects = {}

  for _, path in ipairs(PANDOC_STATE.input_files or {}) do
    local project = project_from_input(path)

    if project then
      projects[project] = true
    end
  end

  local detected

  for project in pairs(projects) do
    if detected and detected ~= project then
      error("检测到多个项目目录，无法确定项目名；请设置 SVG_PROJECT_NAME")
    end

    detected = project
  end

  if not detected then
    error(
      "无法识别项目目录：请设置 SVG_PROJECT_NAME，" ..
      "或确保 Markdown 输入路径包含“项目目录/文件名.md”"
    )
  end

  return detected
end

local function detect_md_basename()
  -- 确定 Markdown 文件名（不含扩展名）：环境变量 SVG_MD_BASENAME 优先，
  -- 否则从输入路径推导；多个输入文件且名称不同则报错。
  -- 推荐由调用方显式传入。
  local configured = os.getenv("SVG_MD_BASENAME")

  if configured and configured ~= "" then
    if configured:find("[/\\\r\n]")
      or configured == "."
      or configured == ".." then
      error("SVG_MD_BASENAME 不合法: " .. configured)
    end

    return configured
  end

  local names = {}

  for _, path in ipairs(PANDOC_STATE.input_files or {}) do
    local name = md_basename_from_input(path)

    if name then
      names[name] = true
    end
  end

  local detected

  for name in pairs(names) do
    if detected and detected ~= name then
      error("检测到多个 Markdown 输入文件，无法确定 manifest 名称；请设置 SVG_MD_BASENAME")
    end

    detected = name
  end

  if not detected then
    error("无法识别 Markdown 文件名：请设置 SVG_MD_BASENAME")
  end

  return detected
end


local PROJECT = detect_project()
local MD_BASENAME = detect_md_basename()
local CACHE = PROJECT .. "/tmp"
local MANIFEST = CACHE .. "/" .. MD_BASENAME .. "_manifest.json"
local JOBFILE = CACHE .. "/" .. MD_BASENAME .. "_parallel_jobs.txt"

-- 转换参数（环境变量非法时回退默认，避免线程池/后端收到 0 或负数）
local DPI = tonumber(os.getenv("SVG_DPI")) or 300
local JOBS = tonumber(os.getenv("SVG_JOBS")) or 256
local CACHE_VERSION = "v2"

if DPI < 1 then
  DPI = 300
end

if JOBS < 1 then
  JOBS = 256
end

-- Python 辅助程序（由 pmw / pmw.bat / core/make_word.py 通过环境变量传入）
local PYTHON = os.getenv("SVG_PYTHON")
local HELPER = os.getenv("SVG_HELPER")

if not PYTHON or PYTHON == "" then
  error("缺少环境变量 SVG_PYTHON：请通过 pmw / pmw.bat 运行")
end

if not HELPER or HELPER == "" then
  error("缺少环境变量 SVG_HELPER：请通过 pmw / pmw.bat 运行")
end


local images = {}          -- source（项目内 SVG 相对路径）→ 缓存条目
local image_sources = {}   -- Markdown 中的原始 SVG 路径 → source
local other_sources = {}   -- Markdown 中的原始非 SVG 路径 → 绝对路径 / false（未找到）
local pending = {}         -- 缓存失效、待转换的 SVG
local old_manifest = {}    -- 上次转换的 Manifest（缓存有效性判断用）
local png_sources = {}     -- 缓存 PNG 路径 → source（检测路径冲突）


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
local log_impl = L.log

-- 标签配色：FILTER/DONE/WARNING 红色，中间的 SVG/INFO 等信息输出绿色
local function log(message)         log_impl(C.green,  "SVG",     message) end
local function log_filter(message)  log_impl(C.red,    "FILTER",  message) end
local function log_done(message)    log_impl(C.red,    "DONE",    message) end
local function log_warning(message) log_impl(C.red,    "WARNING", message) end
local function log_error(message)   log_impl(C.red,    "ERROR",   message) end


-- ============================================================
-- 工具函数
-- ============================================================

-- 调用 core/helper.py：经 pandoc.pipe（Haskell 侧实现），进程创建走宽字符 API，
-- 参数与 stdin/stdout 均为 UTF-8 数据，不受 Windows ANSI 代码页影响；
-- io.popen/os.execute 则会按 ANSI 解释中文路径导致乱码，不可用于含
-- 中文文件名的场景。失败时 pandoc.pipe 抛出 {command, error_code, output}。
local function pipe_helper(args, input)
  local ok, output = pcall(pandoc.pipe, PYTHON, { HELPER, table.unpack(args) }, input or "")

  if not ok then
    local detail = output

    if type(output) == "table" then
      local message = tostring(output.command or HELPER)
        .. "（退出码 " .. tostring(output.error_code) .. "）"
      local stderr_text = tostring(output.output or "")

      if stderr_text ~= "" then
        message = message .. ":\n" .. stderr_text
      end

      error("core/helper.py 调用失败: " .. message)
    end

    error("core/helper.py 调用失败: " .. tostring(detail))
  end

  return output
end

local function exists(path)
  -- 判断文件是否存在。Windows 上 Lua 的 io.open 按 ANSI 代码页解释
  -- 路径，UTF-8 中文文件名会打不开；pandoc.system.list_directory 为
  -- Haskell 侧实现（全平台 UTF-8 安全），优先使用；
  -- 旧版 pandoc 缺失该 API 时回退 io.open。
  if type(pandoc.system.list_directory) == "function" then
    local dir, name = path:match("^(.*)/+([^/]+)/?$")

    if not dir then
      dir, name = ".", path
    end

    local ok, entries = pcall(pandoc.system.list_directory, dir)

    if ok and type(entries) == "table" then
      for _, entry in ipairs(entries) do
        if entry == name then
          return true
        end
      end

      return false
    end
  end

  local file = io.open(path, "rb")

  if file then
    file:close()
    return true
  end

  return false
end

-- pandoc ≥ 3.7.1 提供 Haskell 侧实现的 read_file/write_file/rename/remove
-- （UTF-8 安全）；旧版 pandoc 回退 io.open / os.rename / os.remove，
-- 此时 Windows 上中文路径仍受 ANSI 代码页限制。
local HAS_SYSTEM_IO = type(pandoc.system.read_file) == "function"
  and type(pandoc.system.write_file) == "function"
  and type(pandoc.system.rename) == "function"
  and type(pandoc.system.remove) == "function"

local function read_file(path)
  -- 读取文件内容；HAS_SYSTEM_IO 时走 pandoc 的 UTF-8 安全实现
  if HAS_SYSTEM_IO then
    return pandoc.system.read_file(path)
  end

  local file = assert(io.open(path, "rb"))
  local content = file:read("*a")
  file:close()

  return content
end

local function write_file(path, content)
  -- pandoc.system.write_file 全平台均按二进制写入（无换行转换）
  if HAS_SYSTEM_IO then
    pandoc.system.write_file(path, content)
    return
  end

  local file = assert(io.open(path, "wb"))
  assert(file:write(content))
  assert(file:close())
end

local function remove_file(path)
  -- 删除文件；HAS_SYSTEM_IO 时走 pandoc 的 UTF-8 安全实现
  if HAS_SYSTEM_IO then
    pandoc.system.remove(path)
    return
  end

  os.remove(path)
end

local function replace_file(temporary, target)
  -- 原子替换：先写 .tmp 再 rename 覆盖目标，保证内容完整。
  -- rename 失败且目标确实存在时才“先删再改名”（Windows 不允许覆盖）；
  -- 目标不存在说明是其他错误，直接报错，避免误删或丢失旧文件。
  if HAS_SYSTEM_IO then
    if pcall(pandoc.system.rename, temporary, target) then
      return
    end

    if not exists(target) then
      error("文件替换失败: " .. target)
    end

    pandoc.system.remove(target)
    pandoc.system.rename(temporary, target)
    return
  end

  local ok, err = os.rename(temporary, target)

  if not ok and exists(target) then
    os.remove(target)
    ok, err = os.rename(temporary, target)
  end

  if not ok then
    error("文件替换失败: " .. tostring(err))
  end
end

local function working_directory()
  -- 获取 pandoc 工作目录：优先 pandoc API，回退 $PWD
  local ok, dir = pcall(function()
    return pandoc.system.get_working_directory()
  end)

  if ok and type(dir) == "string" and dir ~= "" then
    return dir
  end

  local pwd = os.getenv("PWD")

  if pwd and pwd ~= "" then
    return pwd
  end

  return nil
end

local function to_absolute(relative)
  -- 相对路径 → 绝对路径（基于 pandoc 工作目录）；已是绝对路径则原样返回
  if relative:sub(1, 1) == "/" then
    return relative
  end

  local cwd = working_directory()

  if not cwd then
    return relative
  end

  cwd = normalize_path(cwd)

  while #cwd > 1 and cwd:sub(-1) == "/" do
    cwd = cwd:sub(1, -2)
  end

  return cwd .. "/" .. relative
end

local function is_remote(path)
  -- 判断是否为远程链接 / data: URI / mailto:（这些不做本地处理）
  return path:match("^%a[%w+.-]*://") ~= nil
    or path:match("^data:") ~= nil
    or path:match("^mailto:") ~= nil
end


-- ============================================================
-- SHA-256（经 core/helper.py，批量计算）
-- ============================================================

local function sha256_many(paths)
  -- 一次 core/helper.py sha256 调用批量计算多个文件的 SHA-256，
  -- 返回 { [path] = 64 位小写十六进制摘要 }；空列表直接返回空表。
  -- 必须批量：逐文件调用会让每次缓存校验启动几十个 Python 子进程
  -- （Python 冷启动 ~50-100ms），大项目缓存命中时白白多花数秒。
  -- 路径经 pandoc.pipe 以参数传入（UTF-8 安全，无 shell 长度限制）。
  local result = {}

  if #paths == 0 then
    return result
  end

  local args = { "sha256" }

  for _, path in ipairs(paths) do
    args[#args + 1] = path
  end

  local output = pipe_helper(args)

  -- core/helper.py 输出格式：每行 "摘要<TAB>路径"（路径可含空格）。
  -- 按行解析、只在第一个 TAB 处切分，路径里即使含 TAB 也不会错位。
  for line in output:gmatch("[^\r\n]+") do
    local digest, path = line:match("^([0-9a-fA-F]+)\t(.*)$")

    if digest then
      result[path] = digest:lower()
    end
  end

  if next(result) == nil then
    error("SHA-256 输出解析失败")
  end

  return result
end


-- ============================================================
-- Manifest
-- ============================================================

local function load_manifest()
  -- 读入上次转换的 Manifest（用于缓存有效性判断）；不存在则视为空
  if not exists(MANIFEST) then
    old_manifest = {}
    return
  end

  local content = read_file(MANIFEST)

  local ok, result = pcall(pandoc.json.decode, content)

  if not ok or type(result) ~= "table" then
    -- 损坏/截断的 Manifest 视为冷缓存：重新转换全部 SVG，
    -- 不让一个临时文件阻断整个构建。
    log_warning("Manifest 无法解析，按无缓存处理: " .. MANIFEST)
    old_manifest = {}
    return
  end

  old_manifest = result
end


-- ============================================================
-- 本地图片路径解析（SVG 与非 SVG 共用）
-- ============================================================

-- 在项目目录内查找：
--   1. 已以“项目目录/”开头的路径
--   2. 相对于 Markdown 所在目录（项目目录）的路径，如 ./test/xxx
local function find_in_project(normalized)
  local prefix = PROJECT .. "/"

  if normalized:sub(1, #prefix) == prefix and exists(normalized) then
    return normalized
  end

  local candidate = PROJECT .. "/" .. normalized

  if exists(candidate) then
    return candidate
  end

  return nil
end

-- 旧写法兼容：将开头的旧项目名替换为当前项目名
local function legacy_candidate(normalized)
  local _, relative = normalized:match("^([^/]+)/(.+)$")

  if not relative then
    return nil
  end

  local candidate = PROJECT .. "/" .. relative

  if exists(candidate) then
    return candidate
  end

  return nil
end

local function resolve_svg_source(original)
  -- 把 Markdown 里的 SVG 路径解析为项目内的相对路径（找不到则报错）
  local normalized = normalize_path(original)

  validate_relative_path(normalized)

  if not normalized:lower():match("%.svg$") then
    error("Not an SVG file: " .. original)
  end

  local found = find_in_project(normalized)

  if found then
    return found
  end

  -- 已存在的其他路径不自动重定向，避免误读其他项目的文件。
  if exists(normalized) then
    error(
      "SVG 路径不属于当前项目，且该路径仍然存在，拒绝自动映射:\n" ..
      normalized .. "\n当前项目: " .. PROJECT
    )
  end

  local candidate = legacy_candidate(normalized)

  if not candidate then
    error(
      "SVG not found:\n" ..
      "原路径: " .. original .. "\n" ..
      "已尝试: " .. PROJECT .. "/" .. normalized
    )
  end

  validate_relative_path(candidate)

  log("Path mapped: " .. original .. " → " .. candidate)

  return candidate
end

-- 非 SVG 图片：返回可用的绝对路径；找不到时返回 nil。
local function resolve_raster_source(original)
  local normalized = normalize_path(original)

  -- 绝对路径：存在则直接使用。
  if normalized:sub(1, 1) == "/" then
    if exists(normalized) then
      return normalized
    end

    return nil
  end

  local ok = pcall(validate_relative_path, normalized)

  if not ok then
    log_warning("图片路径不安全，已跳过: " .. original)
    return nil
  end

  local found = find_in_project(normalized)

  -- 非 SVG 不涉及缓存与 Manifest，允许使用相对于工作目录的路径。
  if not found and exists(normalized) then
    found = normalized
  end

  if not found then
    found = legacy_candidate(normalized)
  end

  if not found then
    return nil
  end

  return to_absolute(found)
end

local function get_png_path(source)
  -- 由项目内 SVG 相对路径推导缓存 PNG 路径：<项目>/tmp/<相对路径>.png
  local prefix = PROJECT .. "/"

  if source:sub(1, #prefix) ~= prefix then
    error("SVG path must be inside project: " .. source)
  end

  local relative = source:sub(#prefix + 1)

  validate_relative_path(relative)

  local png_relative = relative:gsub("%.[sS][vV][gG]$", ".png")

  return CACHE .. "/" .. png_relative
end


-- ============================================================
-- 缓存检查
-- ============================================================

local function cache_valid(entry)
  -- 判断缓存 PNG 是否有效：上次 Manifest 中哈希/路径/dpi/版本一致 +
  -- PNG 内容哈希一致（哈希由 core/helper.py 批量计算，读不出/残缺的
  -- PNG 必然哈希缺失或不一致，无需再单独做魔数校验；
  -- 转换输出的有效性由 core/helper.py 写盘前校验）。
  local source = entry.svg
  local png = entry.png
  local digest = entry.sha256
  local png_digest = entry.png_sha256

  if not digest or not png_digest then
    return false
  end

  local previous = old_manifest[source]

  if type(previous) ~= "table" then
    return false
  end

  if previous.sha256 ~= digest then
    return false
  end

  if previous.png ~= png then
    return false
  end

  if tonumber(previous.dpi) ~= DPI then
    return false
  end

  if previous.cache_version ~= CACHE_VERSION then
    return false
  end

  if not previous.png_sha256 then
    return false
  end

  return png_digest == previous.png_sha256
end


-- ============================================================
-- 收集图片
-- ============================================================

local function collect_svg(original)
  -- 收集一个 SVG：解析源路径 → 注册到 images（先不计算哈希，
  -- 哈希由 Pandoc() 主流程统一批量计算）；缓存失效的加入 pending。
  -- 避免同一 Markdown 路径重复解析。
  if image_sources[original] then
    return
  end

  local source = resolve_svg_source(original)
  local png = get_png_path(source)

  image_sources[original] = source

  if images[source] then
    return
  end

  if png_sources[png] and png_sources[png] ~= source then
    error(
      "PNG cache path collision:\n" ..
      png_sources[png] .. "\n" ..
      source
    )
  end

  png_sources[png] = source

  images[source] = {
    svg = source,
    png = png,
    dpi = DPI,
    cache_version = CACHE_VERSION,
  }
end

local function collect_raster(original)
  -- 收集一个非 SVG 图片：只解析为可用的绝对路径，不做格式转换
  if other_sources[original] ~= nil then
    return
  end

  local absolute = resolve_raster_source(original)

  if absolute then
    other_sources[original] = absolute
    log("Image path: " .. original .. " → " .. absolute)
  else
    -- 记为 false，避免重复警告；保持原路径交给 Pandoc 处理。
    other_sources[original] = false
    log_warning("找不到图片文件，保持原路径: " .. original)
  end
end

local function collect(img)
  -- Image 节点回调：按扩展名分流到 SVG / 非 SVG 收集逻辑
  local original = img.src

  -- 远程链接、data: URI 保持原样。
  if is_remote(original) then
    return nil
  end

  if original:lower():match("%.svg$") then
    collect_svg(original)
  else
    collect_raster(original)
  end

  return nil
end


-- ============================================================
-- 并行转换（经 core/helper.py）
-- ============================================================

local function convert_pending()
  -- 把 pending 任务写成 JSON Lines 任务文件，
  -- 交给 core/helper.py parallel 子命令并行转换（跨平台）。
  local jobs = {}

  for source, png in pairs(pending) do
    jobs[#jobs + 1] = { svg = source, png = png, dpi = DPI }
  end

  log("Images to convert: " .. tostring(#jobs))

  if #jobs == 0 then
    log("All PNG images are cached.")
    return
  end

  table.sort(jobs, function(a, b) return a.svg < b.svg end)

  local lines = {}

  for _, job in ipairs(jobs) do
    lines[#lines + 1] = pandoc.json.encode(job)
  end

  write_file(JOBFILE, table.concat(lines, "\n") .. "\n")

  -- 转换失败也要删除任务文件，避免 tmp/ 留下残留
  local ok, failure = pcall(function()
    pipe_helper({ "parallel", "--jobs", tostring(JOBS), JOBFILE })
  end)

  pcall(remove_file, JOBFILE)

  if not ok then
    error(failure)
  end

  log("Successfully converted: " .. tostring(#jobs))
end


-- ============================================================
-- 写入 Manifest
-- ============================================================

local function write_manifest()
  -- 写出本次转换的 Manifest（先写 .tmp 再 rename，保证内容完整）；
  -- 供 core/restore_svg.py 恢复 SVG 矢量图。
  -- 转换后 pending 的 PNG 内容已变化，需重新批量计算其哈希；
  -- 缓存命中时 pending 为空，不会产生额外进程。
  local changed = {}

  for source in pairs(pending) do
    local entry = images[source]
    changed[#changed + 1] = entry.png
  end

  local fresh_hashes = sha256_many(changed)

  for _, entry in pairs(images) do
    if pending[entry.svg] then
      entry.png_sha256 = fresh_hashes[entry.png]

      if not entry.png_sha256 then
        error("PNG 哈希计算失败: " .. entry.png)
      end
    end
  end

  -- 没有 SVG 时明确写入 JSON 对象，而不是数组。
  local encoded

  if next(images) == nil then
    encoded = "{}"
  else
    encoded = pandoc.json.encode(images)
  end

  local temporary = MANIFEST .. ".tmp"
  write_file(temporary, encoded)
  replace_file(temporary, MANIFEST)

  log("Manifest written: " .. MANIFEST)
end


-- ============================================================
-- 替换 AST 图片路径
-- ============================================================

local function replace(img)
  -- Image 节点回调（第二遍）：SVG 换成缓存 PNG 路径，
  -- 非 SVG 换成解析出的绝对路径，交给 pandoc 嵌入。
  local original = img.src

  -- SVG：替换为 PNG 缓存路径（image_sources 与 images 同时登记，
  -- 命中 image_sources 就一定有对应条目）
  local source = image_sources[original]

  if source then
    img.src = images[source].png
    return img
  end

  -- 非 SVG：替换为绝对路径，不做格式转换
  local absolute = other_sources[original]

  if absolute then
    img.src = absolute
    return img
  end

  return nil
end


-- ============================================================
-- Pandoc 主过滤器
-- ============================================================

function Pandoc(doc)
  -- 主过滤器：
  --   1. 建缓存目录、读旧 Manifest；
  --   2. 第一遍 walk 收集全部图片（非 SVG 解析路径，SVG 稍后批量算哈希）；
  --   3. 并行转换 pending，写新 Manifest；
  --   4. 第二遍 walk 替换 AST 中图片路径；
  -- 整体用 xpcall 包裹，出错时输出完整错误信息。
  separator()

  local ok, result = xpcall(function()
    log_filter(SCRIPT_FILE .. " 开始处理")
    log("Project: " .. PROJECT)
    log("Markdown: " .. MD_BASENAME)
    log("Manifest: " .. MANIFEST)

    pandoc.system.make_directory(CACHE, true)

    load_manifest()

    doc:walk({
      Image = collect,
    })

    local svg_count = 0

    for _ in pairs(images) do
      svg_count = svg_count + 1
    end

    local raster_found = 0
    local raster_missing = 0

    for _, value in pairs(other_sources) do
      if value then
        raster_found = raster_found + 1
      else
        raster_missing = raster_missing + 1
      end
    end

    log("Total SVG images: " .. tostring(svg_count))
    log(
      "Non-SVG images: " .. tostring(raster_found) ..
      " resolved, " .. tostring(raster_missing) .. " missing"
    )

    -- 批量计算哈希（一次 core/helper.py 进程算完所有文件），
    -- 再逐条判断缓存有效性：缓存失效的加入 pending 待转换。
    local hash_targets = {}

    for _, entry in pairs(images) do
      hash_targets[#hash_targets + 1] = entry.svg

      if exists(entry.png) then
        hash_targets[#hash_targets + 1] = entry.png
      end
    end

    local hashes = sha256_many(hash_targets)

    for _, entry in pairs(images) do
      entry.sha256 = hashes[entry.svg]
      entry.png_sha256 = hashes[entry.png]

      if not cache_valid(entry) then
        pending[entry.svg] = entry.png
      end
    end

    convert_pending()
    write_manifest()

    doc = doc:walk({
      Image = replace,
    })

    log_done("SVG 处理完成")

    return doc
  end, function(err)
    return tostring(err)
  end)

  if not ok then
    log_error(result)
    separator()
    error(result, 0)
  end

  separator()

  return result
end
