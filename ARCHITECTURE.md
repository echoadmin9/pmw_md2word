# pmw_md2word 架构与实现细节

本文档介绍 pmw_md2word 的内部实现，面向二次开发或想了解工作原理的读者。
日常使用请见 [README.md](README.md)。

## 1. 整体流程

```
main.md ──① 检查──> ──② pandoc 转换──> 中间 docx ──③ 恢复 SVG──> docx
        ──④ 后处理插件（5_table_style → 6_symbol_font）──> 最终 docx
```

- ① **检查**：校验输入 Markdown 与全部资源文件（bib / csl / yaml / docx
  模板）、核心脚本、**启用的**插件与外部命令，缺失项一次性列出并退出
  - 开始前先读可选配置 `config.py`（项目目录 > 包根 > 内置默认，两处都缺
    也能跑）：插件开关、插件参数、`SVG_DPI` / `SVG_JOBS`（见 §3.8）
- ② **pandoc 转换**：pandoc 依次执行 pandoc-crossref → citeproc → 4 个
  Lua 插件（`plugins/`），输出中间 docx
  - Word 的 docx writer 不直接支持 SVG，`4_svg_cache` 插件把文档中的
    SVG 转为 PNG 并缓存，同时记录 manifest（每个 SVG 的源路径、PNG
    缓存路径与两者 SHA-256）
- ③ **恢复 SVG**：`core/restore_svg.py` 按 manifest 把中间 docx 里的 PNG
  还原为 SVG 矢量图（Office 2016+ 的 `asvg:svgBlip` 嵌入结构），输出 docx
  - PNG、JPG 等位图保持原样
- ④ **docx 后处理**：两个插件各管一件事，按插件清单顺序依次原地改写 docx
  - `plugins/5_table_style.py` **经典三线表 + 行距**：清空边框 → 上 1.5 pt
    / 表头 0.75 pt / 下 1.5 pt → 自适应窗口 100%、表格居中、单元格与段落
    居中、行距 1.25 倍，保留 pandoc 的跨页重复表头
  - `plugins/6_symbol_font.py` **科学符号字体**：97 个符号码位（希腊字母、
    数学 / 单位 / 箭头 / 文献标注）所在的 run 设为 Times New Roman +
    校对语言 en-US
  - 两者都只处理正文主文档 `word/document.xml`，其余部件逐字节保留

## 2. 代码结构（入口 → 核心 → 插件）

```
pmw_md2word/
├── pmw                         # 入口：Linux/macOS 启动包装（bash）
├── pmw.bat                     # 入口：Windows 启动包装（cmd）
├── pmw_md2word.sh              # 入口：Linux 原流程（bash，不依赖 pip 包）
├── make_word.py                # 入口：兼容入口（python make_word.py / pip 的 pmw 命令）
├── __main__.py                 # 入口：python -m pmw_md2word
├── __init__.py                 # 包导出：MakeWord / MakeWordError
├── config.py                   # 可选配置（包自带默认 + 示例注释；项目目录同名文件优先）
├── core/                       # ── 核心 ──
│   ├── cli.py                  #   命令行：参数解析、错误输出、退出码
│   ├── config.py               #   读 config.py：合并（项目 > 包根 > 内置）、校验、输出 shell 变量
│   ├── make_word.py            #   流程：MakeWord（check / convert / 步骤 ②③④ 编排）
│   ├── console.py              #   包装层终端输出（信息行 / 警告 / 错误 / 分割线）
│   ├── helper.py               #   公共辅助：编码协商 / 选项行 / 日志 / SVG 后端 / sha256 / 并行转换
│   └── restore_svg.py          #   步骤 ③：恢复 SVG（lxml 优先，回退标准库）
├── plugins/                    # ── 插件（平铺，数字前缀 = 逻辑/执行顺序）──
│   ├── __init__.py             #   插件清单 PLUGINS + 启用解析 + 参数映射
│   ├── 1_fix_etal.lua          #   修正英文文献 et al. 与全角标点          （Lua）
│   ├── 2_breaks.lua            #   分页符/分节符/换行符/横向页              （Lua）
│   ├── 3_replace_nbsp.lua      #   不间断空格 → 普通空格                   （Lua）
│   ├── 4_svg_cache_portable.lua#   SVG→PNG 并行缓存 + manifest             （Lua）
│   ├── 4_svg_cache.lua         #   同上，Linux 加速版（pmw_md2word.sh 选用）（Lua）
│   ├── 5_table_style.py        #   经典三线表 1.5/0.75/1.5 pt + 1.25 倍行距（docx）
│   ├── 6_symbol_font.py        #   科学符号字体 Times New Roman + en-US   （docx）
│   ├── pmw_common.lua          #   Lua 插件共用的日志与配色（公共模块）
│   └── docx_common.py          #   两个 docx 插件共用的 XML/ZIP/日志（公共模块）
├── tests/                      # 自检（临时目录内运行，不碰外部文件）
│   ├── fixture.py              #   两个插件自检共用的测试夹具
│   ├── table_style_selftest.py #   5_table_style.py 自检
│   ├── symbol_font_selftest.py #   6_symbol_font.py 自检
│   ├── makeword_plugin_selftest.py  # 插件开关 / 参数 / [PLUGIN] 信息行
│   └── config_selftest.py      #   config.py 读取 / 合并 / 校验 / main() 输出
├── pyproject.toml              # 打包配置（子包与插件数据）
├── requirements.txt            # Python 依赖清单（含固定版本号）
├── ref.csl / ref.yaml / ref.docx
├── prompt1.md                  # 论文写作与润色规范
└── dir_pmw_test/               # 示例项目
```

分层约定：

- **入口文件**只做启动（定位解释器、定位包、把参数原样转交），
  不含任何转换逻辑；全部入口最终都汇入 `core/cli.py`。
- **核心**不含具体插件的实现细节；它按 `plugins/__init__.py` 的清单
  加载插件（Lua 插件以 `--lua-filter` 交给 pandoc；docx 插件以模块方式
  在步骤 ④ 调用，参数由 `Plugin.config` 的「插件关键字参数 → MakeWord
  属性」映射取得）。
- **插件**一个只做一件事（`5_table_style` 只管三线表 + 行距，
  `6_symbol_font` 只管符号字体），彼此不依赖，只依赖公共层
  （`core/helper.py`、`plugins/docx_common.py`）。

## 3. 核心实现

### 3.1 core/cli.py —— 命令行

- 解析 `-input/-i`、`-bib`、`-csl`、`-yaml`、`-docx`、`-output/-o`、
  `-svg`、`-encoding`（顺序不限，空格分隔取值；与位置参数二选一）
- 校验：未知选项、缺值、多余的第二个输入、输入同时出现两次
- 调用 `MakeWord(...).convert()`，统一处理异常并给出返回码：
  `0` 成功、`1` 转换/校验失败、`130` 用户中断（对应 pandoc 返回码 130）
- 也可用 `python -m pmw_md2word.core.cli` 运行（入口文件非必需）

### 3.2 core/make_word.py —— 流程驱动

`MakeWord` 类对应整体流程的 ①②③④：

- **路径与资源解析**（三级）：
  - 命令行覆盖（`-input`/`-i`、`-bib` / `-csl` / `-yaml` / `-docx`、
    `-output`/`-o`）：相对路径相对当前目录，绝对路径直接使用，指定后
    不再走回退逻辑；输入与位置参数二选一
  - 项目目录优先：按文件名在 `*.md` 所在目录查找同名资源（保持唯一性）
  - 包内默认回退：`ref.csl` / `ref.yaml` / `ref.docx`；bib 额外回退
    `dir_pmw_test/导出的条目.bib`
- **check()**：一次性列出缺失的命令与文件并退出。检查清单包含核心脚本
  （`core/restore_svg.py`、`core/helper.py`）与**启用的插件**的文件
  （Lua 插件 + `pmw_common.lua`、两个 docx 插件）；被关闭的插件即使缺
  文件也不报错
- **插件开关与参数**（类属性 / 构造参数）：
  - `plugins=None`（默认，全部启用）/ `["table_style"]`（只启用列出的）/
    `{"symbol_font": False}`（逐个指定）；构造后 `plugin_enabled[短名]`
    与 `set_plugin_enabled(短名, False)` 也可改，未知短名抛 `MakeWordError`
  - `table_top_border_pt` / `table_header_border_pt` /
    `table_bottom_border_pt` / `table_line_spacing` 是类属性（默认
    1.5 / 0.75 / 1.5 / 1.25），子类、实例或构造参数同名覆盖；
    `_plugin_options(plugin)` 按 `Plugin.config` 映射成插件的关键字参数
- **`_print_plugin_info()`**：输出 `[PLUGIN  ] 短名 : 启用` / `未启用`
  （`format_option` 对齐到 14 列；不带文件名与参数摘要——文件名见步骤 ④ 的
  `[FILTER]` 行，参数见 `[DONE]` 行的括号摘要）
- **配置读取（`_settings = core/config.py:load(project_dir)`）**：构造时按
  「项目目录 > 包根 > 内置默认」读 `config.py`；`dpi/jobs` 的构造参数默认
  `None` 表示沿用配置里的 `SVG_DPI / SVG_JOBS`；插件的取值优先级是
  「类属性（内置默认）< config.py < 构造参数」，映射关系来自
  `Plugin.config`（`table_style` 四条 + `symbol_font` 四条）
- **`[CONFIG]` 行**：`print_info("CONFIG", format_option("config.py", display))`，
  `display` 由 `core/config.py` 给出（见 §3.8）
- **convert()**：按统一格式输出 `-encoding` / `python path` 两行与资源行
  （`-input/-i` / `-bib` / `-csl` / `-yaml` / `-docx` / `-svg` /
  `-output/-o`）→ `[CONFIG  ] config.py` 行（读到哪份配置，见 §3.8）→
  警告（config.py 的提醒排在最前）→ `[PLUGIN]` 行（逐个插件：
  `短名 : 启用/未启用`）→ `[BACKEND]` 行；随后通过
  `helper.resolve_backend` 选定
  SVG 后端（显示即所用）→ `_run_pandoc()` →（`svg_cache` 启用时）
  `_restore_svg()` → `_apply_docx_plugins()` → 打印总耗时
  - 启动阶段的警告（bib 回退、未检测到 SVG 后端、使用包内示例）暂存后
    统一在 `[OUTPUT]` 行之后输出
  - `-svg` 后端经 `SVG_BACKEND` 环境变量传给 helper，保证显示与所用一致
  - `_run_pandoc()` 只把启用的 Lua 插件以 `--lua-filter` 传给 pandoc，
    并把 pandoc 与 Lua 插件的输出经管道捕获后由本进程重新写出（增量解码、
    换行归一）
  - `_apply_docx_plugins()` 按清单顺序 `import` 启用的 docx 插件并调用
    `process()` 原地改写输出 docx：`pmw` 与 `pmw_md2word.sh` 调用的是
    同一份实现；`svg_cache` 关闭时步骤 ③ 的恢复 SVG 一并跳过并给出警告
- **选项行格式**（`helper.format_option`）：冒号前标签左对齐到固定 14 列
  （最长标签 `python path`），分隔符用英文 `:` 并紧跟一个空格
- **派生属性**：`project_dir`、`markdown_path`、`output_docx`、
  `cache_dir`（项目/tmp）、`intermediate_docx`、`manifest_path`

### 3.3 core/console.py —— 包装层终端输出

`C`（ANSI 配色）/ `print_info` / `print_warn` / `print_error` /
`print_error_item` / `print_separator`。包装层的启动与结束信息统一紫色
（#8B208A）；插件层的 `FILTER`/`DONE` 红色（#BD0026）、中间 `INFO` 绿色
（#37AB78）由 `core/helper.py` 的 `log` 输出。导入时即调用一次
`helper.configure_stdio_encoding()`，保证任何输出之前编码已就位。

### 3.4 core/helper.py —— 公共辅助（核心与插件共用）

两类用途：

1. **命令行子命令**（供 `plugins/4_svg_cache_portable.lua` 调用）
   - `sha256 <文件>...`：一次调用批量计算多个文件的 SHA-256
     （每行 `摘要<TAB>路径`）——逐文件调用会让 Lua 过滤器为每次缓存校验
     启动几十个 Python 进程（冷启动约 50-100ms），大项目白白多花数秒
   - `parallel <任务文件> [--dpi N] [--jobs N]`：读取 JSON Lines 任务文件
     （每行 `{"svg", "png", "dpi"}`），线程池并行转换；每个 PNG 先写
     `.part.png` 再原子替换，保证 Lua 侧永远不会读到写了一半的 PNG
   - 转换后端按平台默认优先级自动选择——Linux: `rsvg-convert`（可执行
     文件，**仅 Linux 默认提供**）→ `resvg`；其他系统：`resvg`
   - `resvg` 来自 pip 包 `resvg-py`，wheel 自带渲染引擎，不需要任何系统
     运行库，Windows 32/64 位均可直接安装

2. **被核心与插件导入的公共函数**
   - `format_option()`：选项行统一格式（14 列标签对齐）
   - `stream_supports_color()` / `log()` / `log_warning()` / `log_error()`
     / `separator()`：Lua 插件、`restore_svg.py`、两个 docx 插件共用同一
     套日志格式与配色（88 字符分割线、`[TAG     ] 消息`；标签配色见
     `TAG_COLORS`，`INFO`/`TABLE`/`SYMBOL` 绿、`FILTER`/`DONE` 红）
   - `script_label()`：把脚本/插件路径显示成相对包根目录的形式
     （`[FILTER]` 行统一用它）
   - `configure_stdio_encoding()` / `resolve_output_encoding()` /
     `normalize_encoding()`：输出编码协商（三节见 §3.7）
   - `probe_backends()` / `detect_backends()` / `default_backend_order()` /
     `resolve_backend()` / `_pick_backend()`：SVG 后端探测与选择；
     指定的后端未知或不可用时抛出带安装提示的错误，`SVG_BACKEND`
     保证「启动显示的后端」与「实际转换所用」完全一致

### 3.5 core/restore_svg.py —— SVG 恢复（步骤 ③）

单一实现，XML 库自动选择：优先 lxml（随依赖默认安装，解析与序列化更快），
未安装时回退纯标准库 `xml.etree.ElementTree`，两种模式下输出等价。
核心机制：

- **匹配**：按中间 docx 内 PNG 的**内容哈希**反查 manifest——命中才说明
  该 PNG 是本流程由 SVG 转换而来；未命中的位图保持原样；manifest 中每个
  条目同时校验 SVG 与 PNG 的 SHA-256，防止错挂
- **嵌入**：给命中的 `<a:blip>` 挂 `<a:extLst><a:ext
  uri="{96DAC541-7B7A-43D3-8B79-37D633B846F7}"><asvg:svgBlip
  r:embed="...">` 结构，SVG 以内容哈希命名写入 `word/media/cached_<hash>.svg`，
  并在 `[Content_Types].xml` 声明 svg 扩展名
- **写出**：ZIP 全量重写（OOXML 添加条目必须重写中央目录），沿用原条目
  顺序与元数据，只替换被修改的部件；已压缩媒体（PNG/JPG 等）`ZIP_STORED`
  直接存储，文本部件压缩级别 1
- **自检**：写盘前审计图片引用数量与处理前完全一致；写完后对本次修改/
  新增条目做 CRC 校验、确认每个 SVG 都确实嵌入，再原子替换输出
  - 未命中任何 SVG 时按字节复制原 docx，不重写 ZIP

### 3.6 plugins/5_table_style.py —— 插件 table_style（步骤 ④-1）

只做一件事：经典三线表 + 单元格段落行距。

`process(输入 docx, 输出 docx=None, *, top_border_pt, header_border_pt,
bottom_border_pt, line_spacing)`：输出省略时原地写回。只处理正文主文档
`word/document.xml`，其余部件逐字节保留；写盘走 `plugins/docx_common.py`
的 `DocxArchive`（临时文件 + 原子替换 + 写后 CRC 自检，无改动按字节复制）。

- **三线表**（`style_tables`）：遍历 `w:tbl`（含嵌套表），逐表 try/except
  （单表失败只影响该表，错误按「第 N 个表格在“某环节”失败：…」报出）
  - 清空单元格级 `w:tcBorders` 与表级边框
  - `w:tblBorders`：`top` / `bottom` `single`、`color=000000`；
    `left` / `right` / `insideH` / `insideV` 为 `none`
  - 表头行每格 `w:tcBorders/w:bottom` = 表头线
  - `w:tblW` = `pct 5000`（100%）+ `w:tblLayout` = `autofit`；`w:jc` = `center`
  - 每格 `w:vAlign` = `center`；格内每段 `w:jc` = `center`、
    `w:spacing line = 行距倍数×240 lineRule=auto`（保留原 before/after）
  - 子元素按 schema 顺序插入（`tblPr` / `pPr` / `tcPr` 各有一张顺序表），
    否则 Word 会报错或忽略
  - 跨页重复表头 `w:trPr/w:tblHeader` **保持原样**（pandoc 写入，不动）
- **四个参数**（构造参数名 = 插件关键字参数名；对应 MakeWord 属性）：
  - `top_border_pt`（`table_top_border_pt`，默认 1.5）上边框粗细，pt
  - `header_border_pt`（`table_header_border_pt`，默认 0.75）表头行下边框
  - `bottom_border_pt`（`table_bottom_border_pt`，默认 1.5）下边框
  - `line_spacing`（`table_line_spacing`，默认 1.25）单元格段落行距倍数
  - 换算：`pt → w:sz`（1/8 pt，`pt_to_sz`，0 = 该线不画）；
    `倍数 → w:line`（1/240 行，`multiple_to_line`）
- **日志**（每处理一个表格给出一行位置，参考 `restore_svg.py` 的行文风格）：
  - 块首分隔线 + `[FILTER  ] plugins/5_table_style.py 开始处理`
    （相对包根目录的路径）
  - 每处理完一个表格输出一行位置：`[TABLE   ] 第 1 个表格：3 行 × 2 列
    （第 57 段之后）`——行列数按该表最长一行计，「第 N 段之后」= 文档中该表
    之前有多少个 `w:p`（含表格单元格内段落），即它在 Word 正文里的位置
  - `[DONE    ] 三线表：共 1 个表格（上 1.5 pt / 表头 0.75 pt / 下 1.5 pt，
    行距 1.25 倍）`（参数摘要由 `summary(**options)` 生成）
  - 单表失败：`[ERROR   ] 第 N 个表格在“某环节”失败：…`

### 3.7 plugins/6_symbol_font.py —— 插件 symbol_font（步骤 ④-2）

只做一件事：让希腊字母与常用数学 / 单位 / 箭头符号按西文字体显示。

`process(输入 docx, 输出 docx=None, *, font, lang)`：同上，只处理
`word/document.xml`。

- 按 `SYMBOLS`（默认 97 个码位：希腊字母 Α-Ω / α-ω、`µ ± ∓ × ÷ ∑ ∏ √ ∝
  ∞ ∂ ∫ ∮ ∇ ∠ ⊥ ∥ ∈ ∉ ⊂ ⊃ ∪ ∩ ≤ ≥ ≠ ≈ ≡ ≅ ∼ ∆ −`、`Å ° ‰ ′ ″ ℃ † ‡`、
  `→ ← ↑ ↓ ↔ ⇒ ⇔`）逐字符切分 run（`split_segments`）：
  命中字符单独成 run，写 `w:rFonts ascii/hAnsi="Times New Roman"`（并去掉
  `w:hint="eastAsia"`——它会强制 Word 用中文字体槽）、
  `w:lang val="en-US" eastAsia="en-US"`（默认 `font` / `lang`，可传参改）
- 其余片段与 `w:br` / 超链接 / 上下标 / 斜体等原属性一并保留，文本零改动
- 数学公式（OMML，`m:oMath`）不在 `w:r` 命名空间内，天然不受影响
- **日志**（每处理一个符号给出一行位置）：
  - 块首分隔线 + `[FILTER  ] plugins/6_symbol_font.py 开始处理`
  - 每个符号一行位置：`[SYMBOL  ] Δ：第 23 段第 4 列`——段号 = 全文第几个
    `w:p`（含表格单元格内段落，按文档顺序），列号 = 该段可见文本中的第几个
    字符（按该段 `w:t` 拼接计算，1 起算）
  - `[DONE    ] 符号字体：共 6 个符号（Times New Roman + en-US）`
    （`summary(**options)` → `Times New Roman + en-US`）

### 3.8 core/config.py —— 可选配置文件 config.py

`config.py` 让「不改代码、不改命令行」也能按项目调插件。**两处都没有也能
正常运行**（落回内置默认，不报错）。

- **位置与优先级**：项目目录（输入 md 所在目录）的 `config.py`
  > 包根（与 `pmw` 同级）的 `config.py` > 代码内置默认；
  命令行选项与 `MakeWord(...)` 构造参数仍然最高。
  项目级只覆盖它写了的键（如 `TABLE_STYLE = {"line_spacing": 1.5}`
  就只改行距）
- **只认 4 块**（其余全大写名 → 一行 `[WARNING] 未知配置项: X（来自 <文件>）`；
  小写名忽略）：
  - `PLUGINS`：`{短名: bool}` 或 `[短名, …]`（只启用列出的）；按层叠加
  - `TABLE_STYLE`：`top_border_pt / header_border_pt / bottom_border_pt /
    line_spacing`（非负 pt，行距 > 0）
  - `SYMBOL_FONT`：`font / lang / extra_symbols / symbols`
    （`symbols` 给了就完全替换内置清单，否则内置 + `extra_symbols`）
  - `SVG_DPI`（默认 300）、`SVG_JOBS`（默认 256）—— 正整数
- **加载方式**：`importlib` 按文件路径读（不污染 `sys.path`），只收全大写
  常量；语法错误 / 非法值抛 `ConfigError`（消息带文件名与项名），
  `MakeWord` 包成 `MakeWordError` → `[ERROR]` 并退出
- **`[CONFIG]` 行的显示文本**（`Settings.display`）：
  项目 `config.py` 生效 → 该文件绝对路径；只有包根 → `<包目录名>/config.py`；
  两处都没有 → `使用内置默认`
- **命令行入口 `python core/config.py <项目目录>`**：`pmw_md2word.sh` 用它拿同一份
  结果（`CFG_CONFIG_DISPLAY`、`CFG_SVG_DPI/JOBS`、`CFG_PLUGIN_<短名>=0|1`、
  `CFG_WARNINGS=(…)`）；出错时把原因写 stderr 并返回 1（由 shell 按 `[ERROR]`
  格式输出），从而两个入口的配置行为与日志逐行一致
- 插件短名取自 `plugins/__init__.py` 的 `PLUGIN_NAMES`（唯一数据源，不重复维护）；
  脚本方式运行（没有包上下文）时按文件路径加载同一份 `plugins/__init__.py`
- **同一份文件只读一次**：md 恰好放在包根目录里时，「项目目录的 config.py」与
  「包根的 config.py」是同一份，按包根处理（`[CONFIG]` 显示 `<包目录名>/config.py`，
  提醒也不会重复）
- 插件的命令行入口（`5_table_style.py` / `6_symbol_font.py` 单独运行，也是
  `pmw_md2word.sh` 的子进程）同样用 `core/config.py:load(输入 docx 所在目录)`
  取本插件参数（经 `plugins/docx_common.py` 暴露的 `config` 模块）

### 3.9 插件框架（plugins/__init__.py）

- `PLUGINS`：插件清单，列表顺序就是逻辑 / 执行顺序；每个 `Plugin`
  （dataclass）只有四个字段：短名 `name`、文件名 `filename`、类型
  `kind`（`lua` = pandoc 插件 / `docx` = 后处理插件）、参数映射
  `config`（`{插件关键字参数: MakeWord 属性名}`，仅 docx 插件用：
  `table_style` 映射 `top/header/bottom_border_pt + line_spacing`，
  `symbol_font` 映射 `font / lang / extra_symbols / symbols`）；
  `path` 属性给出相对包根目录的路径
- `resolve_enabled(spec)`：把 `MakeWord(plugins=...)` 的三种写法规范化为
  `{短名: bool}`，未知短名抛 `ValueError`（MakeWord 包成 `MakeWordError`）
- `Plugin.module()`：按 `{包名}.plugins.{文件主名}` 导入 docx 插件模块
  （importlib 支持数字开头的模块名）；Lua 插件没有模块，直接以
  `--lua-filter=<绝对路径>` 交给 pandoc
- 公共模块不参与执行顺序也不在开关之列：`plugins/pmw_common.lua`（Lua
  插件的日志与配色）与 `plugins/docx_common.py`（两个 docx 插件共用的
  XML 工具、schema 顺序表、`DocxArchive`、单位换算与日志入口 `log_start`）
- **输出块与分隔线（全项目一致）**：每个步骤 / 插件独占一块输出，块首一条
  88 字符紫色分隔线（`helper.separator()`）——
  Lua 插件：`separator()` + `[FILTER]` … `[DONE]` + `separator()`；
  `core/restore_svg.py` 的 `restore()` 与 `plugins/docx_common.log_start()`
  在块首打印 `separator()`；`make_word.convert()` 在 `[DONE] pandoc done!`
  前、`[DONE] all done!` 前后以及 `TIME` 前打印分隔线。
  由于“块首自打、块尾由下一块或收尾提供”，任何两行之间都不会出现相邻的
  两条分隔线（两个入口都校验过：`连续分隔线: 0`）
- **`[FILTER]` 行的路径一律相对包根目录**：`core/helper.py` 的
  `script_label()` 把 `__file__` 转成 `core/restore_svg.py` /
  `plugins/5_table_style.py` 这样的相对路径；Lua 插件在
  `plugins/pmw_common.lua` 里用 `PANDOC_SCRIPT_FILE:match("plugins/[^/]+$")`
  取同样形式的相对路径；包外路径原样显示
- **Windows 路径归一化（Lua 侧）**：`PANDOC_SCRIPT_FILE` 在 Windows 上是
  反斜杠路径（UNC 时还是 `\\?\UNC\server\share\…` 这样的扩展形式），
  各 Lua 插件注册 `package.path` 前先统一成 `/` 并去掉 `\\?\` 前缀
  （`gsub("\\", "/")`、`gsub("^//%?/UNC/", "//")`、`gsub("^//%?/", "")`），
  否则 `require("pmw_common")` 会在 Windows 上找不到——这是一次实机
  Windows 验证中修掉的问题
- `helper.TAG_COLORS` 里 `FILTER`/`DONE`/`WARNING`/`ERROR` 红色、
  `INFO`/`TABLE`/`SYMBOL` 绿色，其余标签紫色（消息本身不配色）

### 3.10 输出编码协商（防乱码）

`helper.configure_stdio_encoding()` / `resolve_output_encoding()` 是所有
Python 入口共用的编码判定层（`core/console.py`、`core/restore_svg.py`、
两个 docx 插件的 `docx_common.py` 在导入时调用，幂等）。乱码的本质是「写出的字节编码」
与「终端解释字节的方式」不一致，因此不强行使用 UTF-8，而是让代码页与
输出字节始终一致：

| 运行环境 | 输出编码 | 代码页 |
|---|---|---|
| `-encoding` 参数（其次 `PMW_ENCODING`、`PYTHONIOENCODING`） | 用户指定 | 仅 UTF-8 时切 65001 |
| 真实控制台（cmd / PowerShell / ConPTY） | UTF-8 | 切 65001 |
| Git Bash / MSYS2（`MSYSTEM`）/ VS Code（`TERM_PROGRAM`） | UTF-8 | 切 65001 |
| MobaXterm / Cygwin 伪终端、管道、重定向 | 系统 ANSI 代码页（如 GBK） | 不切换 |
| 非 Windows（Linux / macOS） | UTF-8 | — |

- 每次启动打印一行 `[ENCODING]`，统一为 `标签(14列): 值；说明`
- `-encoding`（`MakeWord(encoding=...)`）在参数解析时校验、`convert()` 开始时
  生效，优先级高于环境变量
- `helper.py` 自身在 `sha256`/`parallel` 子命令下的 stdout 是供 Lua 读取的
  协议通道（`摘要<TAB>路径`），始终 UTF-8，不参与协商
- `_run_pandoc` 的管道泵用增量解码器解码 pandoc 的 UTF-8 输出，并把 CRLF
  归一为 LF
- `pmw_md2word.sh` 的日志与 pandoc 输出以 UTF-8 产生；目标编码非 UTF-8 时
  经 `iconv` 转码，并导出 `PMW_ENCODING` 给 `restore_svg.py` 与两个
  docx 插件
- `pmw.bat` 不再执行 `chcp 65001`、不再设置 `PYTHONIOENCODING`

## 4. 入口文件

### 4.1 pmw_md2word.sh —— Linux 原流程（bash，入口）

与 `core/make_word.py` 职责与行为一致，但用 bash + 系统工具实现，不依赖
pip 包：

- **参数解析**：`-input/-i`、`-bib/-csl/-yaml/-docx`、`-output/-o`、
  `-svg`、`-encoding`，顺序无关；未知选项/缺值/多余参数/非法后端/
  非法编码的报错文本与 `core/cli.py` 逐字一致
- **路径与资源规则**：同 `core/make_word.py`（相对当前目录 / 绝对路径、
  项目目录优先、包内回退、bib 再回退 `dir_pmw_test/`）
- **SVG 后端**：与 `helper.resolve_backend` 一致，Linux 默认
  `rsvg-convert` → `resvg`，其他系统只有 `resvg`
- **第 4 个 Lua 插件按环境选择**：选定后端为 `rsvg-convert`，GNU
  `parallel` + `sha256sum` 均可用且 `plugins/4_svg_cache.lua` 存在时用
  **4_svg_cache.lua**（Linux 加速：`sha256sum` 哈希 + `parallel` 直调
  `rsvg-convert`）；否则用 **4_svg_cache_portable.lua**（经
  `core/helper.py`）。两条路径的缓存与输出等价
- **输出与 pmw 对齐**：同样的 `[ENCODING]` / `[PYTHON]` 启动行、资源行、
  `[OUTPUT]`、`[BACKEND]`、`[TIME]` 与分隔线结构；颜色按 stdout/stderr
  是否 TTY 决定，并经 `PMW_COLOR` 传给 Lua 插件
- **配置读取**：启动时（打印 `[ENCODING]` / `[PYTHON]` 之前）调用
  `python3 core/config.py <项目目录>` 取同一份结果并 `eval`（与 Python 入口
  一致：`config.py` 出错时只打一行 `[ERROR]` 就退出，不先输出启动信息）；
  `[CONFIG  ]` 行、`[PLUGIN  ]` 的启用/未启用、按开关过滤的 `--lua-filter`
  列表与必需文件检查、`SVG_DPI/SVG_JOBS` 环境变量、是否跑步骤 ③④
  （`svg_cache` 关闭时打同一行 `[WARNING]`）都以此为准；
  配置出错时用 `print_error` 输出与 Python 入口相同的一行并返回 1
- **插件信息行**：与 Python 入口同格式的 6 行 `[PLUGIN  ] 短名 : 启用/未启用`
- **步骤 ③④**：`python3 core/restore_svg.py --no-banner …`，随后
  `python3 plugins/5_table_style.py --no-banner 输出.docx`、
  `python3 plugins/6_symbol_font.py --no-banner 输出.docx`（与核心调用同一份
  实现；`--no-banner` 只关掉 `[ENCODING]` 说明行与块尾分隔线，块首分隔线
  仍由各步骤自己打印，因此两入口的分隔线结构一致）
- **依赖检查**：与 `core/make_word.py` 的 `check()` 一致（含
  `plugins/pmw_common.lua` 与两个 docx 插件）
- **pandoc 调用**：工作目录为项目目录的父目录，参数与核心一致，插件一律
  传**绝对路径**

### 4.2 pmw / pmw.bat —— 启动包装（入口）

- `pmw`（Linux / macOS，bash）优先 `python3`、缺失时回退 `python`；
  `pmw.bat`（Windows）优先 `python`、回退 `py -3`
- 两者都定位包目录并执行入口脚本 `make_word.py`，把全部参数原样转交，
  不含任何其他逻辑（`make_word.py` 再转给 `core/cli.py`）
- 包装层不输出任何转换信息：`[INPUT]` / `[BACKEND]` 等启动行全部由核心
  生成，因此三个平台的包装入口逐行一致

### 4.3 make_word.py / __main__.py —— Python 入口

- 只做启动：把「包目录的上级」插入 `sys.path`，按包名导入
  `core.cli:main`（包名取自目录名，克隆成其它名字也可用）
- `make_word.py` 同时是 pip 入口 `pmw_md2word.make_word:main` 的落地模块
- `python -m pmw_md2word` 等价于 `python make_word.py`

## 5. 插件清单（plugins/__init__.py 的 PLUGINS）

| 顺序 | 文件 | 短名 | 类型 | 做什么 |
|---|---|---|---|---|
| 1 | `1_fix_etal.lua` | `fix_etal` | lua | 修正英文文献 et al. 与全角标点 |
| 2 | `2_breaks.lua` | `breaks` | lua | 分页符 / 分节符 / 换行符 / 横向页 |
| 3 | `3_replace_nbsp.lua` | `replace_nbsp` | lua | 不间断空格 → 普通空格 |
| 4 | `4_svg_cache_portable.lua` | `svg_cache` | lua | SVG→PNG 并行缓存 + manifest（关闭则跳过步骤 ③） |
| 5 | `5_table_style.py` | `table_style` | docx | 经典三线表 1.5/0.75/1.5 pt + 1.25 倍行距 |
| 6 | `6_symbol_font.py` | `symbol_font` | docx | 科学符号字体 Times New Roman + en-US |

- 插件开关与参数：`config.py`（`PLUGINS` / `TABLE_STYLE` / `SYMBOL_FONT`，
  见 §3.8）或 `MakeWord(...)`；两个 docx 插件单独运行时也自己读 config.py
- `4_svg_cache.lua` 是 `svg_cache` 的 Linux 加速版，仅 `pmw_md2word.sh`
  在 rsvg-convert + GNU parallel + sha256sum 齐全时选用（Python 流程恒用
  `4_svg_cache_portable.lua`）
- `LUA_COMMON` = `plugins/pmw_common.lua`（Lua 插件的日志与配色；各插件通过
  `PANDOC_SCRIPT_FILE` 注册脚本目录后 `require`）
- 新增插件：放进 `plugins/` 并按顺序把数字前缀编好，在 `PLUGINS` 里登记
  （docx 插件还要在 `config=` 里给出参数映射）；同时在 `pmw_md2word.sh`
  的 `LUA_FILTER_FILENAMES` / `REQUIRED_FILES` / `[PLUGIN]` 行里同步，
  要配参数的再加到 `MakeWord` 的类属性与构造参数上

## 6. 加速实现方法

按引入顺序：

- **PNG 转换缓存**：SVG→PNG 转换结果缓存在 `项目/tmp/`，以 SVG 内容哈希
  校验有效性
- **并行转换**：需要转换的 SVG 交给 `helper.py` 线程池（跨平台）或 GNU
  parallel（Linux 原流程）批量转 PNG（默认 256 并发）
- **批量 SHA-256**：一次 `helper.py` 进程批量计算全部文件的哈希（Linux
  原流程用 `sha256sum`）
- **复用缓存哈希**：缓存命中的 PNG 写入 manifest 时直接复用已算出的哈希
- **ZIP 重写优化**：已压缩媒体 `ZIP_STORED` 直接存储、文本部件压缩级别
  6 → 1、同一 SVG 多处引用只读一次文件、写后 CRC 只覆盖本次改动条目
- **docx 后处理**：单趟解析 `document.xml`，两个 docx 插件只做加法与覆盖
  写入，2.9 MB 的真实文档约 0.1 s；输出 docx 的其余部件不重写

## 7. 时间对比

同一测试项目的耗时对比：

- 纯 pandoc 转换（无任何插件，仅 pandoc 运行）：约 34s
- 当前最终版（pandoc + 全部插件 + SVG 恢复 + docx 后处理）：约 0.6-5.4s
  （视环境是否有 rsvg-convert / GNU parallel 而变）
