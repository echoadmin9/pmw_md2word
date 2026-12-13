-- ============================================================
-- 4_svg_cache_portable.lua
--
-- 跨平台版 Pandoc SVG → PNG 并行缓存过滤器（供 pmw 命令/make_word.py 使用）
--
-- 与 4_svg_cache.lua 逻辑一致，仅把 Linux 专用命令替换为对
-- Python 辅助程序 helper.py 的调用（跨平台）：
--   sha256sum / rsvg-convert / GNU parallel
--     → helper.py sha256 <文件>
--     → helper.py parallel <任务文件>
--
-- 需要的环境变量（由 pmw 命令/make_word.py 设置）：
--   SVG_PROJECT_NAME  项目目录名
--   SVG_MD_BASENAME   Markdown 文件名（不含扩展名）
--   SVG_PYTHON        Python 解释器路径
--   SVG_HELPER        helper.py 路径
--   SVG_DPI / SVG_JOBS  可选，默认 300 / 256
--
-- Manifest 与任务文件：
--   <项目>/tmp/<名称>_manifest.json
--   <项目>/tmp/<名称>_parallel_jobs.txt
--
-- 图片路径解析规则（./test/xxx 写法相对于 Markdown 所在目录）：
--   1. 项目目录/原路径
--   2. 以项目目录开头的路径
--   3. 相对于工作目录的路径（仅非 SVG）
--   4. 旧项目名映射
--
-- SVG：转换为 PNG 并写入 Manifest，由 restore_svg.py 恢复矢量图。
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

local DPI = tonumber(os.getenv("SVG_DPI")) or 300
local JOBS = tonumber(os.getenv("SVG_JOBS")) or 256
local CACHE_VERSION = "v2"

-- Python 辅助程序（由 pmw 命令/make_word.py 通过环境变量传入）
local PYTHON = os.getenv("SVG_PYTHON")
local HELPER = os.getenv("SVG_HELPER")

if not PYTHON or PYTHON == "" then
  error("缺少环境变量 SVG_PYTHON：请通过 pmw 命令运行")
end

if not HELPER or HELPER == "" then
  error("缺少环境变量 SVG_HELPER：请通过 pmw 命令运行")
end


local images = {}          -- source(svg 相对路径) → 缓存条目
local image_sources = {}   -- Markdown 中的原始 SVG 路径 → source
local other_sources = {}   -- Markdown 中的原始非 SVG 路径 → 绝对路径
local pending = {}
local old_manifest = {}
local png_sources = {}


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
local log_impl = L.log

-- 标签配色：FILTER/DONE/WARNING 红色，中间的 SVG/INFO 等信息输出绿色
local function log(message)         log_impl(C.green,  "SVG",     message) end
local function log_filter(message)  log_impl(C.red,    "FILTER",  message) end
local function log_info(message)    log_impl(C.green,  "INFO",    message) end
local function log_done(message)    log_impl(C.red,    "DONE",    message) end
local function log_warning(message) log_impl(C.red,    "WARNING", message) end
local function log_error(message)   log_impl(C.red,    "ERROR",   message) end


-- ============================================================
-- 工具函数
-- ============================================================

-- 双引号引用：POSIX sh 与 Windows cmd 均支持；
-- 拒绝会破坏引用的字符（含 cmd 的 % 变量展开、^ 转义）。
local function quote(value)
  value = tostring(value)

  if value:find('["$`%%!^%c]') then
    error("路径包含不支持的字符: " .. value)
  end

  return '"' .. value .. '"'
end

-- 构造 helper.py 调用命令: "<python>" "<helper>" <参数...>
local function run_helper(...)
  local parts = { quote(PYTHON), quote(HELPER) }

  for i = 1, select("#", ...) do
    parts[#parts + 1] = select(i, ...)
  end

  return table.concat(parts, " ")
end

local function execute(command)
  -- 执行命令（经 os.execute 交给系统 shell），失败时带返回码报错
  local ok, reason, code = os.execute(command)

  if ok ~= true and ok ~= 0 then
    error(
      "Command failed: " .. command ..
      " (" .. tostring(reason) .. ", " .. tostring(code) .. ")"
    )
  end
end

local function exists(path)
  -- 判断文件是否存在（io.open 可跨平台）
  local file = io.open(path, "rb")

  if file then
    file:close()
    return true
  end

  return false
end

local function valid_png(path)
  -- 校验 PNG：文件头魔数正确且大小 > 100 字节（排除空文件/残缺文件）
  local file = io.open(path, "rb")

  if not file then
    return false
  end

  local signature = file:read(8)
  local size = file:seek("end")
  file:close()

  return signature == "\137PNG\r\n\26\n"
    and size ~= nil
    and size > 100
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
-- SHA-256（经 helper.py，批量计算）
-- ============================================================

local function sha256_many(paths)
  -- 一次 helper.py sha256 调用批量计算多个文件的 SHA-256，
  -- 返回 { [path] = 64 位小写十六进制摘要 }；空列表直接返回空表。
  -- 必须批量：逐文件调用会让每次缓存校验启动几十个 Python 子进程
  -- （Python 冷启动 ~50-100ms），大项目缓存命中时白白多花数秒。
  -- 注意：命令长度受 Windows cmd 约 8K 字符限制，数百张图仍安全。
  local result = {}

  if #paths == 0 then
    return result
  end

  local command = run_helper("sha256")

  for _, path in ipairs(paths) do
    command = command .. " " .. quote(path)
  end

  local pipe = assert(io.popen(command, "r"))

  local output = pipe:read("*a")
  local ok = pipe:close()

  if not ok then
    error("SHA-256 failed:\n" .. output)
  end

  -- helper.py 输出格式：每行 "摘要<TAB>路径"（路径可含空格）
  for digest, path in output:gmatch("([0-9a-fA-F]+)\t([^\r\n]+)") do
    result[path] = digest:lower()
  end

  if next(result) == nil then
    error("SHA-256 输出解析失败: " .. command)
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

  local file = assert(io.open(MANIFEST, "rb"))
  local content = file:read("*a")
  file:close()

  local ok, result = pcall(pandoc.json.decode, content)

  if not ok or type(result) ~= "table" then
    error("Invalid manifest: " .. MANIFEST)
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
  -- 判断缓存 PNG 是否有效：PNG 本身完整 + 上次 Manifest 中
  -- 哈希/路径/dpi/版本一致 + PNG 内容哈希一致。
  -- entry.sha256 / entry.png_sha256 已由批量哈希预先算好，
  -- 未算出的（PNG 不存在或哈希失败）视为缓存失效。
  local source = entry.svg
  local png = entry.png
  local digest = entry.sha256
  local png_digest = entry.png_sha256

  if not valid_png(png) then
    return false
  end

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
-- 并行转换（经 helper.py）
-- ============================================================

local function convert_pending()
  -- 把 pending 任务写成 JSON Lines 任务文件，
  -- 交给 helper.py parallel 子命令并行转换（跨平台）。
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

  local file = assert(io.open(JOBFILE, "w"))

  for _, job in ipairs(jobs) do
    assert(file:write(pandoc.json.encode(job), "\n"))
  end

  assert(file:close())

  execute(run_helper("parallel", "--jobs", tostring(JOBS), quote(JOBFILE)))

  os.remove(JOBFILE)

  for source, png in pairs(pending) do
    if not valid_png(png) then
      error("Invalid PNG after conversion: " .. source)
    end
  end

  log("Successfully converted: " .. tostring(#jobs))
end


-- ============================================================
-- 写入 Manifest
-- ============================================================

local function write_manifest()
  -- 写出本次转换的 Manifest（先写 .tmp 再 rename，保证内容完整）；
  -- 供 restore_svg.py 恢复 SVG 矢量图。
  -- 转换后 pending 的 PNG 内容已变化，需重新批量计算其哈希；
  -- 缓存命中时 pending 为空，不会产生额外进程。
  local changed = {}

  for source in pairs(pending) do
    local entry = images[source]

    if not valid_png(entry.png) then
      error("Invalid PNG before manifest write: " .. entry.png)
    end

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

  local temporary = MANIFEST .. ".tmp"
  local file = assert(io.open(temporary, "wb"))

  -- 没有 SVG 时明确写入 JSON 对象，而不是数组。
  local encoded

  if next(images) == nil then
    encoded = "{}"
  else
    encoded = pandoc.json.encode(images)
  end

  assert(file:write(encoded))
  assert(file:close())

  local ok, err = os.rename(temporary, MANIFEST)

  if not ok then
    -- Windows: rename 不覆盖已存在的目标文件
    os.remove(MANIFEST)
    ok, err = os.rename(temporary, MANIFEST)
  end

  if not ok then
    error("Manifest write failed: " .. tostring(err))
  end

  log("Manifest written: " .. MANIFEST)
end


-- ============================================================
-- 替换 AST 图片路径
-- ============================================================

local function replace(img)
  -- Image 节点回调（第二遍）：SVG 换成缓存 PNG 路径，
  -- 非 SVG 换成解析出的绝对路径，交给 pandoc 嵌入。
  local original = img.src

  -- SVG：替换为 PNG 缓存路径
  local source = image_sources[original]

  if source then
    local entry = images[source]

    if entry then
      img.src = entry.png
      return img
    end

    return nil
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
  --   2. 第一遍 walk 收集全部图片（SVG 算哈希/非 SVG 解析路径）；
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

    -- 批量计算哈希（一次 helper.py 进程算完所有文件），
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
