# pmw_md2word 架构与实现细节

本文档介绍 pmw_md2word 的内部实现，面向二次开发或想了解工作原理的读者。
日常使用请见 [README.md](README.md)。

## 1. 整体流程

```
main.md ──① 检查──> ──② pandoc 转换──> 中间 docx ──③ 恢复 SVG──> 最终 docx
```

- ① **检查**：校验输入 Markdown 与全部资源文件（bib / csl / yaml / docx
  模板）存在、外部命令可用，缺失项一次性列出并退出
- ② **pandoc 转换**：pandoc 依次执行 pandoc-crossref → citeproc → 4 个 Lua
  过滤器，输出中间 docx
  - Word 的 docx writer 不直接支持 SVG，4_svg_cache 过滤器把文档中的 SVG
    转为 PNG 并缓存
  - 同时记录 manifest（每个 SVG 的源路径、PNG 缓存路径与两者 SHA-256）
- ③ **恢复 SVG**：restore 脚本根据 manifest 把中间 docx 里的 PNG 还原为
  SVG 矢量图（Office 2016+ 的 `asvg:svgBlip` 嵌入结构），输出最终 docx
  - PNG、JPG 等位图保持原样

## 2. 文件树与代码结构

```
pmw_md2word/
├── pmw                         # pmw 命令包装脚本（Linux/macOS，PATH 方式）
├── pmw.bat                     # pmw 命令包装脚本（Windows）
├── pmw_md2word.sh              # Linux 原流程入口（bash，不依赖 pip 包）
├── make_word.py                # Python 驱动（MakeWord 类 + CLI）
├── __init__.py / __main__.py   # 包入口（pip 安装后 python -m pmw_md2word）
├── helper.py                   # SVG 辅助：批量 sha256 / 并行转换
├── 1_fix_etal.lua              # 修正英文文献 et al. 与全角标点
├── 2_breaks.lua                # 分页符/分节符/换行符/横向页
├── 3_replace_nbsp.lua          # 不间断空格 → 普通空格
├── 4_svg_cache.lua             # SVG→PNG 缓存（Linux 版，sha256sum + GNU parallel）
├── 4_svg_cache_portable.lua    # SVG→PNG 缓存（跨平台版，经 helper.py）
├── pmw_common.lua              # 各 Lua 过滤器共用的日志与配色模块
├── restore_svg.py              # 恢复 SVG（自动选用 lxml，无则回退标准库）
├── pyproject.toml              # 打包配置（pip install . 入口）
├── requirements.txt            # Python 依赖清单（含固定版本号）
├── ref.csl                     # 参考文献样式
├── ref.docx                    # Word 样式模板
├── ref.yaml                    # 元数据与交叉引用配置
└── dir_pmw_test/               # 示例项目
```

## 3. Python 实现

### 3.1 make_word.py —— 流程驱动

`MakeWord` 类 + 命令行入口，对应整体流程的 ①②③：

- **路径与资源解析**（三级）：
  - 命令行覆盖（`-input`/`-i`、`-bib` / `-csl` / `-yaml` / `-docx`、
    `-output`/`-o`）：相对路径相对当前目录，绝对路径直接使用，指定后
    不再走回退逻辑；输入与位置参数二选一
  - 项目目录优先：按文件名在 `*.md` 所在目录查找同名资源（保持唯一性）
  - 包内默认回退：`ref.csl` / `ref.yaml` / `ref.docx`；bib 额外回退
    `dir_pmw_test/导出的条目.bib`
- **check()**：一次性列出缺失的命令与文件并退出
- **convert()**：启动时按统一的选项行格式输出 `-encoding` 与
  `python path` 两行，以及资源行（`-input/-i` / `-bib` / `-csl` /
  `-yaml` / `-docx` / `-svg` / `-output/-o`；路径均为绝对路径，
  `-svg` 为选定的后端名，`-input/-i` 只显示 Markdown 路径，输出由
  `-output/-o` 行单独给出），并通过
  helper.resolve_backend 选定 SVG 后端（显示即所用）→ 调用 pandoc
  （含全部过滤器与参数）→ 调用 restore_svg.py 恢复 SVG → 打印总耗时。
  转换开始时还会打印 `[PYTHON]` 解释器路径与位数，便于发现 pip 安装
  与 `pmw` / `pmw.bat` 运行所用 Python 不一致的问题。
  启动阶段的警告（bib 回退、未检测到 SVG 后端、使用包内示例）暂存后
  统一在 `[OUTPUT]` 行之后输出；它们与资源行同走 stdout，即使调用方
  分开捕获 stdout/stderr，警告也不会被排到信息块开头。
  警告之后固定输出一行 `[BACKEND]`，列出 `rsvg-convert` 与 `resvg`
  各自的可用性（如 `rsvg-convert  : 可用；resvg : 不可用`）。
  `pmw_md2word.sh` 用 `WARNINGS` 数组实现同样的顺序
- **`-svg` 后端选择**：`rsvg-convert` / `resvg` 二选一，名称在 `__init__`
  校验（未知名称直接报错并列出可选值）；是否安装由 `resolve_backend()`
  按实际环境检测，不可用时抛出带安装提示的错误。
  选定后端经 `SVG_BACKEND` 环境变量传给 helper.py，保证显示与所用一致
- **选项行格式**（helper.format_option）：冒号前标签左对齐到固定 14 列
  （最长标签 `python path`），分隔符用英文 `:` 并紧跟一个空格；冒号后的值不补空格，
  说明直接跟在值后的 `；` 之后。`[BACKEND]` 行不走该函数：两段状态用
  `；` 连接，`rsvg-convert` 后固定两个空格
- **派生属性**：`project_dir`、`markdown_path`、`output_docx`、
  `cache_dir`（项目/tmp）、`intermediate_docx`、`manifest_path`

### 3.2 helper.py —— SVG 转换辅助

供 4_svg_cache_portable.lua 以子进程方式调用的辅助程序（Lua 只有标准库，
无法跨平台计算 SHA-256 或并行调用转换后端）。两个子命令：

- **`sha256 <文件>...`**：一次调用批量计算多个文件的 SHA-256（每行输出
  `摘要<TAB>路径`）
  - 批量是关键——逐文件调用会让 Lua 过滤器为每次缓存校验启动几十个
    Python 子进程（冷启动约 50-100ms），大项目白白多花数秒
- **`parallel <任务文件> [--dpi N] [--jobs N]`**：读取 JSON Lines 任务文件
  （每行 `{"svg", "png", "dpi"}`），线程池并行转换；`--dpi` 是任务
  未带 `dpi` 时的默认分辨率，`--jobs` 是线程池大小
  - 转换后端按平台默认优先级自动选择——Linux: `rsvg-convert`（可执行
    文件，**仅 Linux 默认提供**）→ `resvg`；其他系统（Windows/macOS）：
    `resvg`
  - `resvg` 来自 pip 包 `resvg-py`，wheel 自带渲染引擎（resvg），
    不需要任何系统运行库，Windows 32/64 位均可直接安装
  - 每个 PNG 先写 `.part.png` 临时文件再原子替换，保证 Lua 侧永远不会读到
    写了一半的 PNG
- **`default_backend_order()`**（Python API）：返回当前平台的后端优先级
  元组（Linux 为 `rsvg-convert` → `resvg`，其他系统只有 `resvg`）
- **`probe_backends()`**（Python API）：返回 `{后端名: None/失败原因}`；
  导入失败时保留异常文本，并在可判定时追加修复提示
  （resvg 提示 `pip install resvg-py`）
- **`detect_backends()`**（Python API）：`probe_backends()` 的布尔视图，
  返回 `{后端名: 是否可用}` 状态表；make_word.py 启动时用它取得状态表
- **`resolve_backend(requested=None, status=None)`**（Python API）：按
  `-svg` 指定或平台默认顺序选出实际后端，返回（选中后端名, 状态表）
  - 指定的后端未知或本机不可用时抛出 `ValueError`，附准确安装提示
  - make_word.py 启动时调用以显示选定的后端；转换时 `_pick_backend()`
    读取 `SVG_BACKEND` 环境变量并复用同一函数，保证"启动显示的后端"与
    "实际转换所用"完全一致

### 3.3 restore_svg.py —— SVG 恢复

单一实现，XML 库自动选择：优先 lxml（随依赖默认安装，解析与序列化更快），
未安装时回退纯标准库 xml.etree.ElementTree，两种模式下输出等价。
核心机制：

- **匹配**：按中间 docx 内 PNG 的**内容哈希**反查 manifest——命中才说明该
  PNG 是本流程由 SVG 转换而来，需要恢复矢量图；未命中的位图保持原样
  - manifest 中每个条目同时校验 SVG 与 PNG 的 SHA-256，防止错挂
- **嵌入**：给命中的 `<a:blip>` 挂 `<a:extLst><a:ext
  uri="{96DAC541-7B7A-43D3-8B79-37D633B846F7}"><asvg:svgBlip
  r:embed="...">` 结构，SVG 以内容哈希命名写入 `word/media/cached_<hash>.svg`，
  并在 `[Content_Types].xml` 声明 svg 扩展名
  - 同一 SVG 被多处引用时只读一次文件、只算一次哈希
- **写出**：ZIP 全量重写（OOXML 添加条目必须重写中央目录），沿用原条目
  顺序与元数据，只替换被修改的部件。性能优化见第 6 节
- **自检**：写盘前审计图片引用数量与处理前完全一致；写完后对本次修改/新增
  条目做 CRC 校验、确认每个 SVG 都确实嵌入，再原子替换输出
  - 未命中任何 SVG 时按字节复制原 docx，不重写 ZIP

### 3.4 输出编码协商（防乱码）

`helper.configure_stdio_encoding()` / `resolve_output_encoding()` 是三个
Python 入口共用的编码判定层（make_word.py、restore_svg.py 在导入时调用，
幂等）。乱码的本质是"写出的字节编码"与"终端解释字节的方式"不一致，
因此不强行使用 UTF-8，而是让代码页与输出字节始终一致：

| 运行环境 | 输出编码 | 代码页 |
|---|---|---|
| `-encoding` 参数（其次 `PMW_ENCODING`、`PYTHONIOENCODING`） | 用户指定 | 仅 UTF-8 时切 65001 |
| 真实控制台（cmd / PowerShell / ConPTY） | UTF-8 | 切 65001 |
| Git Bash / MSYS2（`MSYSTEM`）/ VS Code（`TERM_PROGRAM`） | UTF-8 | 切 65001 |
| MobaXterm / Cygwin 伪终端、管道、重定向 | 系统 ANSI 代码页（如 GBK） | 不切换 |
| 非 Windows（Linux / macOS） | UTF-8 | — |

- 真实控制台由 `GetConsoleMode` 判断：伪终端给原生程序的是管道，判定失败
- 每次启动打印一行 `[ENCODING]`，统一为 `标签(14列): 值；说明`
  （如 `-encoding     : utf-8；环境：真实控制台`）；判定为伪终端/管道时
  额外提示覆盖方法（`-encoding utf-8`）
- `-encoding`（`MakeWord(encoding=...)`）在参数解析时校验、`convert()` 开始时
  生效，优先级高于环境变量；编码名经 `helper.normalize_encoding()` 规范化
- `pmw.bat` 不再执行 `chcp 65001`、不再设置 `PYTHONIOENCODING`——
  强行 UTF-8 正是 MobaXterm / Cygwin 伪终端乱码的原因
- helper.py 自身的 stdout 是供 Lua 读取的协议通道（`摘要<TAB>路径`），
  始终 UTF-8，不参与协商（否则中文路径哈希匹配失败、缓存失效）
- `_run_pandoc` 的管道泵用增量解码器解码 pandoc 的 UTF-8 输出
  （4096 字节切块不会截断汉字），并把 CRLF 归一为 LF（避免 Windows
  文本流二次翻译产生 `\r\r\n`）
- 传统 `pmw_md2word.sh` 流程的日志与 pandoc 输出以 UTF-8 产生；目标
  编码非 UTF-8 时经 `iconv` 转码，并导出 `PMW_ENCODING` 供
  restore_svg.py 使用

## 4. Shell 实现

### 4.1 pmw_md2word.sh —— Linux 原流程（bash）

与 make_word.py 职责与行为一致，但用 bash + 系统工具实现，不依赖 pip 包：

- **参数解析**：`-input/-i`、`-bib/-csl/-yaml/-docx`、`-output/-o`、
  `-svg`、`-encoding`，顺序无关；输入与位置参数二选一；未知选项/
  缺值/多余参数/非法后端/非法编码的报错文本与 make_word.py 逐字一致
- **路径规则**：与 make_word.py 相同——相对路径相对当前目录，绝对路径
  直接使用；包内示例 `dir_pmw_test/test.md` 在任意目录下可用；
  项目目录 = Markdown 文件所在目录（输出也写在这里）
- **资源解析**：`-bib/-csl/-yaml/-docx` 指定时相对当前目录；未指定时
  项目目录同名文件优先、缺失回退包目录；参考文献再回退
  `dir_pmw_test/`，警告与缺失列表和 make_word.py 一致
- **SVG 后端**：与 `helper.resolve_backend` 一致，`-svg` 支持
  `rsvg-convert` / `resvg`；Linux 默认 `rsvg-convert` → `resvg`，其他
  系统只有 `resvg`；指定后端不可用、全部缺失时的提示与 Python 相同
- **第 4 个过滤器按环境选择**：选定后端为 `rsvg-convert`，GNU
  `parallel` + `sha256sum` 均可用且 `4_svg_cache.lua` 存在时用
  **4_svg_cache.lua**（Linux 原流程
  加速：哈希用 `sha256sum`、并行转换用 GNU `parallel` 直调
  `rsvg-convert`）；否则用 **4_svg_cache_portable.lua**（经 helper.py，
  与 pmw 完全一致，`-svg resvg` 也走这条）。两种路径的缓存与输出等价
- **输出与 pmw 对齐**：同样的 `[ENCODING]` / `[PYTHON]` 启动行、资源行、
  `[OUTPUT]`、`[BACKEND]`（两个后端可用性）、`[TIME]` 与分隔线结构；
  颜色按 stdout/stderr 是否 TTY 决定，并经 `PMW_COLOR` 传给 Lua 过滤器
- **编码协商**：优先级与 pmw 相同（`-encoding` > `PMW_ENCODING` >
  `PYTHONIOENCODING` > 自动）；编码名规范化委托
  `helper.normalize_encoding`（别名与 Python 的 codecs.lookup 完全一致）；
  非 UTF-8 时用 `iconv` 转码本脚本日志与 pandoc 输出，并导出
  `PMW_ENCODING` 给 restore_svg.py
- **依赖检查**：与 make_word.py 一样检查 `pandoc`、`pandoc-crossref`
  （`python3` 用于后端探测与恢复）；Linux 加速工具缺失不报错，而是
  回退跨平台过滤器
- **pandoc 调用**：工作目录为项目目录的父目录（与 make_word.py 相同），
  参数一致，过滤器一律传**绝对路径**（与 pmw 的
  `[INFO] Running filter ...` / `[FILTER]` 输出一致）；pandoc 失败时
  输出 `pandoc 执行失败（返回码 N）` 并返回 1，与 make_word.py 相同；
  中断（返回码 130）静默返回 130，对应 make_word.py 的 KeyboardInterrupt
- **恢复**：调用 `restore_svg.py --no-banner`（自动选用 lxml，未安装则
  回退标准库，输出等价）；`--no-banner` 让子进程不再重复打印编码行与
  首尾分隔线，由本脚本统一输出，保证与 pmw 流程逐行一致

### 4.2 pmw / pmw.bat —— 命令包装

- Linux / macOS 使用 `pmw`；Windows 使用 `pmw.bat`（两者启动命令不同）
- 均定位包目录并在同目录调用 `make_word.py`，把全部参数原样转交，
  无其他逻辑：`pmw` 优先 `python3`、缺失时回退 `python`；`pmw.bat`
  优先 `python`、不可用时回退 `py -3`
- 包装层不输出任何转换信息：`[INPUT]` / `[BACKEND]` 等启动行全部由
  `make_word.py` 生成，因此 Linux / macOS / Windows 的包装入口逐行一致；
  `pmw_md2word.sh` 是独立实现，但启动行格式与 `make_word.py` 相同

## 5. Lua 过滤器（pandoc 执行顺序）

- `1_fix_etal.lua` —— 修正英文文献 et al. 与全角标点（按文献语言处理
  citeproc 生成的参考文献 Div）
- `2_breaks.lua` —— 分页符 / 下一页分节符 / 换行符 / 横向页
- `3_replace_nbsp.lua` —— 不间断空格 → 普通空格
- `4_svg_cache.lua` —— SVG→PNG 并行缓存 + manifest（Linux 版）
- `4_svg_cache_portable.lua` —— 同上（跨平台版，经 helper.py）
- `pmw_common.lua` —— 各过滤器共用的日志与配色模块（require 引入，
  配色表 / 分割线 / 日志格式只维护一份）

两个 svg_cache 版本逻辑一致，仅底层工具不同：Linux 版用 `sha256sum` 与
GNU `parallel`，跨平台版经 helper.py 批量哈希 + 线程池转换。

## 6. 加速实现方法

按引入顺序：

- **PNG 转换缓存**：SVG→PNG 转换结果缓存在 `项目/tmp/`，以 SVG 内容哈希
  校验有效性。第二次转换起，SVG 未变的图片直接复用 PNG，不再转换
- **并行转换**：需要转换的 SVG 交给 helper.py 线程池（跨平台流程）或
  GNU parallel（Linux 原流程）批量转 PNG（默认 256 并发），而不是逐个
  串行调用转换后端
- **批量 SHA-256**：跨平台流程的缓存校验与 manifest 写入，一次 helper.py
  进程批量计算全部文件的哈希（Linux 原流程用 `sha256sum`）。此前逐文件
  启动子进程，每次冷启动约 50-100ms
- **复用缓存哈希**：缓存命中的 PNG 在有效性校验时已算出内容哈希，写入
  manifest 时直接复用，不再对全部 PNG 重新读取计算（两个过滤器一致）
- **ZIP 重写优化**（restore 阶段，收益最大）：
  - 已压缩格式的媒体（PNG/JPG 等，按扩展名白名单）写出时用 `ZIP_STORED`
    直接存储——PNG 本身已是压缩数据，zlib 再压一遍压缩率仅 0.96-0.99，
    却要重压全部图片数据（docx 体积相应增加约 2-3%，为不再二次压缩的差额）
  - 其余文本部件（XML/SVG）压缩级别 6 → 1：压缩率仅低约 5-10%，速度快数倍
  - 同一 SVG 多处引用时只读一次文件、只算一次哈希；嵌入自检复用已算哈希，
    不再重读全部 SVG 源文件重算
  - 写出后 CRC 校验只覆盖本次修改/新增的条目（未修改条目在读入中间 docx
    时已全量解压校验过），不再对全部条目做第二次全量解压校验

## 7. 时间对比

同一测试项目的耗时对比：

- 纯 pandoc 转换（无任何插件，仅 pandoc 运行）：约 34s
- 当前最终版（pandoc + 全部插件 + SVG 恢复）：约 5.4s
