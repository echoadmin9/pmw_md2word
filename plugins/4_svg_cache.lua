-- ============================================================
-- 4_svg_cache.lua
--
-- Pandoc SVG → PNG 并行缓存（Linux 版，pmw_md2word.sh 使用），
-- 同时修正非 SVG 图片的路径。
-- 底层工具：sha256sum（哈希）+ rsvg-convert / GNU parallel（并行转换）。
-- 跨平台版见 4_svg_cache_portable.lua（经 core/helper.py 调用）。
--
-- SVG_BACKEND 在本文件中不生效：pmw_md2word.sh 只在选定 rsvg-convert
-- 时使用本文件，转换固定调用 rsvg-convert。
-- SVG_DPI / SVG_JOBS 可覆盖分辨率与并行数（默认 300 / 256，
-- 小于 1 的非法值回退默认）。
--
-- 优先从环境变量 SVG_PROJECT_NAME 获取项目目录名；
-- 未设置时，根据 Pandoc 输入的 Markdown 路径自动识别。
--
-- 优先从环境变量 SVG_MD_BASENAME 获取 Markdown 文件名（不含扩展名）；
-- 未设置时，根据 Pandoc 输入的 Markdown 路径自动识别。
-- Manifest 与任务文件按该名称独立命名：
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

-- 支持的 Markdown 扩展名（用于从输入路径识别项目名与文件名）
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
  -- 推荐由调用方（.sh）显式传入，避免复杂输入路径导致歧义。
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
  -- 推荐由调用方（.sh）显式传入。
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

-- 路径常量：项目目录 / 缓存目录 / Manifest / 任务文件
local PROJECT = detect_project()
local MD_BASENAME = detect_md_basename()
local CACHE = PROJECT .. "/tmp"
local MANIFEST = CACHE .. "/" .. MD_BASENAME .. "_manifest.json"
local JOBFILE = CACHE .. "/" .. MD_BASENAME .. "_parallel_jobs.txt"

-- 转换参数（可由环境变量覆盖；非法值回退默认）
local JOBS = tonumber(os.getenv("SVG_JOBS")) or 256   -- GNU parallel -j
local DPI = tonumber(os.getenv("SVG_DPI")) or 300     -- SVG → PNG 分辨率
local CACHE_VERSION = "v2"                            -- 缓存结构版本：改动缓存字段时递增

if JOBS < 1 then
  JOBS = 256
end

if DPI < 1 then
  DPI = 300
end

-- 收集阶段的状态表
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

local function quote(value)
  -- shell 单引号引用：' → '\''；防止路径中的空格/特殊字符破坏命令
  return "'" .. tostring(value):gsub("'", "'\\''") .. "'"
end

local function execute(command)
  -- 执行 shell 命令，失败时带命令与返回码报错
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
  -- 校验 PNG：魔数正确且紧跟 IHDR 块。不设大小下限——极小的 SVG
  -- 转出的 PNG 可能不足 100 字节；魔数 + IHDR 已能排除空文件与残缺文件。
  local file = io.open(path, "rb")

  if not file then
    return false
  end

  local head = file:read(16)
  file:close()

  return head ~= nil
    and #head == 16
    and head:sub(1, 8) == "\137PNG\r\n\26\n"
    and head:sub(13, 16) == "IHDR"
end

local function dirname(path)
  -- 取路径的目录部分；无目录时返回 "."
  return path:match("^(.*)/[^/]+$") or "."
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
-- SHA-256（经系统命令 sha256sum）
-- ============================================================

local function sha256_file(path)
  -- 经外部命令 sha256sum 计算文件哈希（仅取 64 位十六进制摘要）
  local pipe = assert(io.popen("sha256sum -- " .. quote(path), "r"))

  local result = pipe:read("*a")
  local ok = pipe:close()

  if not ok then
    error("SHA-256 failed: " .. path)
  end

  local digest = result:match("^([0-9a-fA-F]+)")

  if not digest or #digest ~= 64 then
    error("Invalid SHA-256: " .. path)
  end

  return digest:lower()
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

local function cache_valid(source, png, digest)
  -- 判断缓存 PNG 是否有效：PNG 本身完整 + 上次 Manifest 中
  -- 哈希/路径/dpi/版本一致 + PNG 内容哈希一致。
  -- 有效时一并返回已算好的内容哈希，供写 Manifest 时直接复用，
  -- 避免对缓存命中的 PNG 再算一遍 SHA-256（与跨平台版一致）。
  if not valid_png(png) then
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

  local png_digest = sha256_file(png)

  if png_digest ~= previous.png_sha256 then
    return false
  end

  return true, png_digest
end


-- ============================================================
-- 收集图片
-- ============================================================

local function collect_svg(original)
  -- 收集一个 SVG：解析源路径 → 计算哈希 → 注册到 images；
  -- 缓存失效的加入 pending（待转换）。
  -- 避免同一 Markdown 路径重复计算哈希。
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

  local digest = sha256_file(source)

  images[source] = {
    svg = source,
    png = png,
    sha256 = digest,
    dpi = DPI,
    cache_version = CACHE_VERSION,
  }

  local valid, png_digest = cache_valid(source, png, digest)

  if valid then
    -- 缓存命中：直接记录已验证的内容哈希，写 Manifest 时无需重算
    images[source].png_sha256 = png_digest
  else
    pending[source] = png
  end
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
-- GNU Parallel 并行转换
-- ============================================================

local function convert_pending()
  -- 把 pending 任务拼成 shell 命令写入任务文件，
  -- 交给 GNU parallel 并行执行（rsvg-convert + 原子替换）。
  local commands = {}

  for source, png in pairs(pending) do
    local temporary = png .. ".part.png"

    local command =
      "mkdir -p -- " .. quote(dirname(png)) ..
      " && rsvg-convert -f png" ..
      " -d " .. tostring(DPI) ..
      " -p " .. tostring(DPI) ..
      " -o " .. quote(temporary) ..
      " " .. quote(source) ..
      " && mv -- " .. quote(temporary) ..
      " " .. quote(png)

    commands[#commands + 1] = command
  end

  log("Images to convert: " .. tostring(#commands))

  if #commands == 0 then
    log("All PNG images are cached.")
    return
  end

  table.sort(commands)

  local file = assert(io.open(JOBFILE, "w"))

  for _, command in ipairs(commands) do
    assert(file:write(command, "\n"))
  end

  assert(file:close())

  -- 转换失败也要删除任务文件，避免 tmp/ 留下残留
  local ok, failure = pcall(function()
    execute(
      "parallel -j " .. tostring(JOBS) ..
      " --halt now,fail=1 < " .. quote(JOBFILE)
    )
  end)

  os.remove(JOBFILE)

  if not ok then
    error(failure)
  end

  -- 转换后逐个校验 PNG 完整性（魔数 + 大小），防止残缺文件进入 Manifest
  for source, png in pairs(pending) do
    if not valid_png(png) then
      error("Invalid PNG after conversion: " .. source)
    end
  end

  log("Successfully converted: " .. tostring(#commands))
end


-- ============================================================
-- 写入 Manifest
-- ============================================================

local function write_manifest()
  -- 写出本次转换的 Manifest（先写 .tmp 再 rename，保证内容完整）；
  -- 供 core/restore_svg.py 恢复 SVG 矢量图。
  -- 只需重新计算本次转换过的 PNG 的哈希；缓存命中的 PNG 已在
  -- cache_valid() 中校验并复用其哈希，不再重复读取大文件。
  for source, png in pairs(pending) do
    if not valid_png(png) then
      error("Invalid PNG before manifest write: " .. png)
    end

    images[source].png_sha256 = sha256_file(png)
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

    execute("mkdir -p -- " .. quote(CACHE))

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
