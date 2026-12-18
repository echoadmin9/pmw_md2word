# pmw_md2word (**P**andoc + **M**arkdown + ... = **W**ord)

> - Use **P**andoc Convert **M**arkdown to **W**ord

- 用 Pandoc 把 Markdown 论文转成 Word（.docx）
- 自动处理：交叉引用、参考文献、分页符 / 分节符
- SVG 矢量图以 Word 原生矢量格式嵌入，缩放无损
- 输出自动排版（两个 docx 后处理插件，一个插件只做一件事）：
  - `5_table_style.py` —— **经典三线表**（上 1.5 pt / 表头 0.75 pt /
    下 1.5 pt，表格居中、100% 版心、单元格与段落居中、跨页重复表头保留）
    + **1.25 倍行距**
  - `6_symbol_font.py` —— **科学符号字体**（97 个符号码位统一
    Times New Roman + 校对语言 en-US）
- 插件可开关、参数可在 `MakeWord` 上配置（默认全部启用）
- 支持 Linux / macOS / Windows

> 实现细节见 [ARCHITECTURE.md](ARCHITECTURE.md)。
>
> 代码结构为「入口 → 核心 → 插件」：入口文件（`pmw`、`pmw.bat`、
> `pmw_md2word.sh`、`make_word.py`、`__main__.py`）只负责启动；
> 核心在 `core/`（命令行 `cli.py`、流程 `make_word.py`、恢复 SVG
> `restore_svg.py`、公共辅助 `helper.py` / `console.py`）；
> 插件全部平铺在 `plugins/`（`1_…`～`6_…`，数字前缀即执行顺序）。

## Linux 安装与使用

### 环境依赖（需自行安装）

- `pandoc` —— 转换核心，安装官方安装包即可
- `pandoc-crossref` —— 图表、公式交叉引用，需能在 PATH 中找到
- `Python ≥ 3.10` —— 运行转换脚本

SVG → PNG 转换后端（自动检测，Linux 默认按下列顺序选用，有一个即可）：

- `rsvg-convert` —— 由 librsvg 提供，多数桌面发行版已预装；Arch 需
  `pacman -S librsvg`，Debian/Ubuntu 需 `apt install librsvg2-bin`
  （**Linux 默认首选**）
- `resvg` —— pip 包 `resvg-py`，**推荐**：wheel 自带渲染引擎（resvg），
  不需要任何系统运行库

前一个不可用时自动回退到下一个；也可用 `-svg 后端名` 显式指定。

### 安装

```sh
git clone https://github.com/echoadmin9/pmw_md2word.git
```

- 方式一 pip 安装：在包目录下执行 `pip install .`（自动安装 resvg-py 与 lxml），装好后 `pmw` 命令直接可用
- 方式二 PATH 方式（免安装）：`export PATH="<包目录>:$PATH"`

### 使用

- 转换自己的项目：`pmw test/main.md`（项目目录为 `test/`，输出 `test/main.docx`）
- 用选项指定输入：`pmw -i test/main.md`（等价于 `pmw -input test/main.md`）
- 转换内置测试项目：`pmw dir_pmw_test/test.md`
- 不带参数运行：`pmw`（默认转换内置测试项目）
- 带全部参数示例：

```bash
pmw -input test/main.md -bib ref.bib -csl ref.csl -yaml ref.yaml -docx ref.docx -output paper.docx
pmw test/main.md -svg resvg          # 显式指定 SVG→PNG 转换后端
pmw test/main.md -encoding utf-8     # 强制终端输出编码（乱码时排查用）
```

选项（均可省略，顺序不限）：

- `-input 路径`（或 `-i`）—— 输入 Markdown；与位置参数二选一
- `-bib 路径` —— 参考文献文件，默认 `项目目录/导出的条目.bib`；
  缺失时回退包内 `dir_pmw_test/导出的条目.bib`
- `-csl 路径` —— 参考文献样式，默认 `项目目录/ref.csl`
- `-yaml 路径` —— 元数据（标题、交叉引用前缀等），默认 `项目目录/ref.yaml`
- `-docx 路径` —— Word 样式模板，默认 `项目目录/ref.docx`
- `-output 名字.docx`（或 `-o`）—— 输出文件名，默认与输入 md 同名
- `-svg 后端` —— SVG→PNG 转换后端：`rsvg-convert` / `resvg`
  - 默认：Linux 按 `rsvg-convert` → `resvg` 自动选择；其他系统用 `resvg`
  - `resvg` 即 pip 包 `resvg-py`，wheel 自带渲染引擎，**无需系统运行库**
  - `rsvg-convert` **仅 Linux 默认提供**（Windows/macOS 需自行安装且须用
    `-svg rsvg-convert` 显式指定）
  - 指定的后端未安装或名称错误时直接报错，并给出安装/可选值提示
- `-encoding 编码` —— 终端输出编码，如 `utf-8` / `gbk`
  - 默认自动识别（启动时打印一行 `[ENCODING]` 说明当前环境与编码）
  - 优先级：`-encoding` > 环境变量 `PMW_ENCODING` > `PYTHONIOENCODING` > 自动识别
  - 显示乱码时优先尝试 `pmw -encoding utf-8`（或 `-encoding gbk`）

启动时会打印实际使用的资源行，带别名的选项显示完整写法：
`[INPUT] -input/-i`（只显示 Markdown 路径，输出见下一行 `[OUTPUT]`）、
`[OUTPUT] -output/-o`，其余为
`[BIB] -bib`、`[CSL] -csl`、`[YAML] -yaml`、`[DOCX] -docx`、`[SVG] -svg`。
随后一行 `[CONFIG  ] config.py` 说明读到的是哪份 `config.py`
（`pmw_md2word/config.py` = 包内默认、项目目录的绝对路径 = 项目配置、
`使用内置默认` = 两处都没有，见下文「配置文件 config.py」）。
信息块最后还会输出一行 `[BACKEND]`，直接列出两个后端是否可用，
例如 `rsvg-convert  : 可用；resvg : 不可用`。

资源查找顺序：

- 先看命令行指定的路径
- 再看项目目录（md 所在目录）下的同名文件
- 最后回退包内默认版本

### 原流程（pmw_md2word.sh，免 pip 安装）

- `./pmw_md2word.sh test/main.md`（不带参数则默认转换内置测试项目）
- 与 pmw 行为一致：相对路径相对当前目录，也支持绝对路径；选项、资源
  查找回退、错误信息、编码协商、`-svg`（`rsvg-convert` / `resvg`）与
  输出结构全部相同
- 依赖：`pandoc`、`pandoc-crossref`、`python3`；Linux 加速路径可选
  `rsvg-convert` + GNU `parallel` + `sha256sum`（选定 rsvg-convert 且
  缺任一工具时自动改用跨平台过滤器 `plugins/4_svg_cache_portable.lua`，
  经 `core/helper.py`，结果一致）；`resvg` 需 `pip install resvg-py`；
  非 UTF-8 输出（如 `-encoding gbk`）需要 `iconv`；lxml 可选，自动选用
- 与 pmw 一样，在恢复 SVG 之后依次调用同两个 docx 后处理插件
  （`plugins/5_table_style.py`、`plugins/6_symbol_font.py`，命令行方式
  `--no-banner`），因此两个入口的输出文档与日志逐行一致
- 走 Linux 加速路径时第 4 个过滤器文件名不同（本流程
  `plugins/4_svg_cache.lua`，pmw 为 `plugins/4_svg_cache_portable.lua`），
  耗时数值自然不同；其余输出逐行一致

## macOS 安装与使用

### 环境依赖（需自行安装）

- `pandoc` —— `brew install pandoc` 或官方安装包
- `pandoc-crossref` —— `brew install pandoc-crossref` 或官方发布包放入 PATH
- `Python ≥ 3.10` —— 系统自带即可

SVG → PNG 转换后端（macOS 自动检测）：

- `resvg` —— pip 包 `resvg-py`（**默认首选**）：wheel 自带渲染引擎，
  无需任何系统运行库
- `rsvg-convert` —— 如需使用，`brew install librsvg` 后再加参数
  `-svg rsvg-convert` 显式指定（不在默认顺序中）

### 安装

- 方式一 pip 安装：在包目录下执行 `pip install .`（自动安装 resvg-py 与 lxml），装好后 `pmw` 命令直接可用
- 方式二 PATH 方式（免安装）：`export PATH="<包目录>:$PATH"`（写入 `~/.zshrc` 或 `~/.bash_profile`）

### 使用

- 与 Linux 完全一致：`pmw test/main.md`、`pmw dir_pmw_test/test.md`、`pmw`
- 选项与资源查找顺序同 Linux 章节

## Windows 安装与使用

### 环境依赖（需自行安装）

- `pandoc` —— 官方安装包（pandoc.org）；**建议 3.7.1 及以上**（低于 3.7.1 时中文文件名/中文路径下的 SVG 缓存功能受限，其余功能不受影响）
- `pandoc-crossref` —— 下载 exe，放入 PATH 中的目录
- `Python ≥ 3.10` —— 官方安装包，安装时勾选 "Add Python to PATH"

SVG → PNG 转换后端（Windows 自动检测）：

- `resvg` —— pip 包 `resvg-py`（**默认，推荐**）：wheel 自带渲染引擎
  （resvg），Windows 32/64 位均无需任何系统运行库，`pip install resvg-py`
  即可
- `rsvg-convert` **仅 Linux 默认提供**；Windows 一般无需安装。如需使用，
  可装 MSYS2 的 `mingw-w64-x86_64-librsvg`（提供 `rsvg-convert.exe`，需其
  mingw64 DLL 在 PATH 中），再加参数 `-svg rsvg-convert` 显式指定
  （不在默认顺序中）

### 安装

- 方式一 pip 安装：在包目录下执行 `pip install .`，装好后用包目录下的
  `pmw.bat`（或 pip 生成的 `pmw` 命令）启动
  - 会自动安装 `resvg-py` 与 `lxml`，**无需再补任何运行库**
- 方式二 PATH 方式（免安装）：`set PATH=<包目录>;%PATH%`，之后直接运行 `pmw.bat`
- 注意：`pip install` 与启动命令（`pmw.bat` 调用的 `python`，或 pip 生成的
  `pmw`）必须使用同一个 Python（启动时会打印 `[PYTHON]` 解释器路径，
  可与 `pip -V` 对照排查）

### 使用

- Windows 推荐启动命令是 `pmw.bat`；pip 安装后也可直接用生成的
  `pmw`（即 `pmw.exe`），Linux / macOS 为 `pmw`
- `pmw.bat test\main.md` 或 `pmw.bat test/main.md` 均可
- 用选项指定输入/输出：`pmw.bat -i test\main.md -output paper.docx`
- 选项与资源查找顺序同 Linux 章节
- 输出编码自动协商（代码页与输出字节始终一致，不再依赖 `chcp 65001`）：

  | 运行环境 | 输出编码 |
  |---|---|
  | cmd / PowerShell 等真实控制台 | UTF-8，控制台代码页自动切 65001 |
  | Git Bash / MSYS2 / VS Code 终端 | UTF-8，控制台代码页自动切 65001 |
  | MobaXterm / Cygwin 伪终端、管道、重定向到文件 | 系统代码页（中文 Windows 为 GBK） |
  | `-encoding 编码`、`PMW_ENCODING`（其次 `PYTHONIOENCODING`） | 按指定值（如 `utf-8` / `gbk`） |

  - 每次启动都会打印一行 `[ENCODING]`，统一为
    `标签(14列): 值；说明`（如 `-encoding     : utf-8；环境：真实控制台`）
  - 显示乱码时优先加参数：`pmw.bat -encoding utf-8`（或 `-encoding gbk`）；
    也可设置环境变量（参数优先于环境变量）：
    - PowerShell：`$env:PMW_ENCODING="utf-8"`（仅当前窗口）或
      `setx PMW_ENCODING utf-8`（永久，重开终端生效）
    - cmd：`set PMW_ENCODING=utf-8`（仅当前窗口）或
      `setx PMW_ENCODING utf-8`（永久）
    - Git Bash / Cygwin：`export PMW_ENCODING=utf-8`
  - pandoc 与过滤器的输出统一经本进程转发（增量解码，多字节汉字不会被
    截断），换行不会重复；输出重定向到文件时自动去掉颜色代码

## Python 接口

- `python -m pmw_md2word test/main.md`（包目录的上级目录下运行）
- `python make_word.py test/main.md`（直接运行脚本）
- 代码调用：

```python
from pmw_md2word import MakeWord

# 默认：全部插件启用，经典三线表 1.5 / 0.75 / 1.5 pt、行距 1.25 倍
MakeWord("test/main.md").convert()   # 检查 → pandoc → 恢复 SVG → docx 后处理插件

# 插件开关（短名见下表）：列表 = 只启用列出的；映射 = 逐个指定
MakeWord("test/main.md", plugins=["table_style"]).convert()
MakeWord("test/main.md", plugins={"symbol_font": False}).convert()

# 插件参数（MakeWord 的类属性，也是同名构造参数）：
MakeWord(
    "test/main.md",
    table_top_border_pt=1.5,      # 三线表：上边框（pt）
    table_header_border_pt=0.75,  # 三线表：表头行下边框（pt）
    table_bottom_border_pt=1.5,   # 三线表：下边框（pt）
    table_line_spacing=1.25,      # 三线表：单元格段落行距（倍）
).convert()

# 构造后也可以改
mw = MakeWord("test/main.md")
mw.set_plugin_enabled("symbol_font", False)   # 关掉某个插件（默认全部启用）
mw.table_line_spacing = 1.5                   # 改插件参数
mw.convert()

# SVG→PNG 的分辨率 / 并行数（默认取自 config.py 的 SVG_DPI / SVG_JOBS）
MakeWord("test/main.md", dpi=600, jobs=8).convert()
```

## 配置文件 config.py（可选）

不想改命令行、也不想改代码时，放一个 `config.py` 就能调插件：

- **位置**：包根（与 `pmw` 同级）那份是包自带默认配置；
  输入 md 所在**项目目录**里若有 `config.py`，那份优先（只覆盖它写了的项）。
  **两处都没有也能正常运行**（使用内置默认值，不报错）。
- **优先级**：命令行选项 > `MakeWord(...)` 参数 > 项目 `config.py` > 包根 `config.py` > 内置默认
- **只认这 4 块**（其余全大写名会给一行 `[WARNING] 未知配置项: …`）：

```python
PLUGINS = {                 # 插件开关：默认全部启用；也可写 list 只启用列出的
    "fix_etal": True, "breaks": True, "replace_nbsp": True,
    "svg_cache": True, "table_style": True, "symbol_font": True,
}

TABLE_STYLE = {             # 5_table_style 的参数
    "top_border_pt": 1.5, "header_border_pt": 0.75,
    "bottom_border_pt": 1.5, "line_spacing": 1.25,
}

SYMBOL_FONT = {             # 6_symbol_font 的参数
    "font": "Times New Roman", "lang": "en-US",
    "extra_symbols": [],    # 追加到内置 97 个码位之外；"symbols": [...] 则整体替换
}

SVG_DPI = 300               # SVG→PNG 分辨率（命令行没有的两个量放这里）
SVG_JOBS = 256              # SVG 并行转换线程数
```

启动日志里的 `[CONFIG  ]` 行会说明读到了哪份：
`pmw_md2word/config.py` = 包内默认，项目目录的绝对路径 = 项目配置，
`使用内置默认` = 两处都没有。
取值非法（负数、非正整数、未知插件名、符号非单字符等）会直接报错退出，
并指明文件与项名；`pmw` 与 `pmw_md2word.sh` 读的是同一份配置、同一套逻辑。

## 输出与缓存

- 输出：`项目目录/文件名.docx`（已包含三线表与符号字体的后处理结果）
- 临时文件：全部位于 `项目目录/tmp/`（中间 docx、SVG 缓存、manifest），可随时删除

## 输出文档的自动排版（插件 `5_table_style.py` + `6_symbol_font.py`）

| 插件（短名） | 做什么 | 默认参数（MakeWord 属性） |
|---|---|---|
| `5_table_style.py`（`table_style`） | 清空边框 → 经典三线表；表格居中、100% 版心、单元格垂直居中、段落居中；跨页重复表头保留 | `table_top_border_pt=1.5`、`table_header_border_pt=0.75`、`table_bottom_border_pt=1.5`、`table_line_spacing=1.25`（倍数，`line=300`/`lineRule=auto`） |
| `6_symbol_font.py`（`symbol_font`） | 97 个符号码位（希腊字母、数学 / 单位 / 箭头 / 文献标注）所在 run → Times New Roman + 校对语言 en-US | 清单见 `SYMBOLS`（改 `plugins/6_symbol_font.py` 顶部即可增删） |

- 处理范围：仅正文主文档 `word/document.xml`（页眉 / 页脚 / 脚注 / 公式不动）
- 任一边框给 `0` 表示该线不画；`table_line_spacing` 为正数（倍数）
- 启动信息块里会有 `[PLUGIN  ]` 行，逐个插件标明启用 / 未启用（排在警告之后）：

```
[PLUGIN  ] fix_etal      : 启用
[PLUGIN  ] breaks        : 启用
[PLUGIN  ] replace_nbsp  : 启用
[PLUGIN  ] svg_cache     : 启用
[PLUGIN  ] table_style   : 启用
[PLUGIN  ] symbol_font   : 启用
```

- 步骤 ③④ 的日志用相对包根目录的路径，并逐项给出位置；每个步骤 / 插件
  独占一块输出，块首一条 88 字符分隔线（与 Lua 插件同一风格）：

```
────────────────────────────────────────────────────────────────────────────────────────
[FILTER  ] core/restore_svg.py 开始处理
...
[DONE    ] DOCX 已生成: 项目目录/文件名.docx
────────────────────────────────────────────────────────────────────────────────────────
[FILTER  ] plugins/5_table_style.py 开始处理
[TABLE   ] 第 1 个表格：3 行 × 2 列（第 57 段之后）
[DONE    ] 三线表：共 1 个表格（上 1.5 pt / 表头 0.75 pt / 下 1.5 pt，行距 1.25 倍）
────────────────────────────────────────────────────────────────────────────────────────
[FILTER  ] plugins/6_symbol_font.py 开始处理
[SYMBOL  ] ×：第 18 段第 9 列
[SYMBOL  ] Δ：第 23 段第 4 列
[DONE    ] 符号字体：共 6 个符号（Times New Roman + en-US）
────────────────────────────────────────────────────────────────────────────────────────
[DONE    ] all done!
────────────────────────────────────────────────────────────────────────────────────────
```

  - `[TABLE]`：每处理一个表格一行，给出行 × 列与「第 N 段之后」
    （Word 里表格不属于某个段落，用它表示表格在正文里的位置）；
  - `[SYMBOL]`：每处理一个符号一行，段号 = 全文第几段（含表格单元格内的
    段落），列号 = 该段可见文本里的第几个字符；
  - 块首分隔线由步骤/插件自己打印，块尾分隔线则由下一步（或收尾的
    `[DONE] all done!` 块）提供，因此任意两行之间不会出现相邻重复的分隔线。

- 插件短名与开关：`fix_etal` / `breaks` / `replace_nbsp` / `svg_cache` /
  `table_style` / `symbol_font`；开关与参数既可以写在项目目录的
  `config.py`（见上文），也可以用 `MakeWord(..., plugins=...)` 等参数合并。
  关闭 `svg_cache` 时步骤 ③ 的恢复 SVG 会一并跳过（manifest 由该插件生成）。
- 自检（各一个，全部在临时目录里跑）：

```sh
python3 tests/table_style_selftest.py
python3 tests/symbol_font_selftest.py
python3 tests/makeword_plugin_selftest.py
python3 tests/config_selftest.py
```

## 全部入口一览

所有命令行入口的参数、路径规则、资源查找、输出编码、启动信息行格式
与错误提示完全一致，可互换使用：

```
<入口> [选项] [项目目录/文件名.md]
```

`pmw`（Linux / macOS）与 `pmw.bat`（Windows）都只是启动包装：最终执行的
都是包根的入口脚本 `make_word.py`（pip 安装的 `pmw` 命令指向同一入口
`pmw_md2word.make_word:main`；`pmw.bat` 在 `python` 不可用时回退 `py -3`）。
全部入口只做启动，不含任何转换逻辑：

```
入口（pmw / pmw.bat / pmw_md2word.sh / make_word.py / __main__.py）
  → 核心（core/cli.py 命令行 → core/make_word.py 流程 → core/restore_svg.py）
  → 插件（plugins/1..4_*.lua 的 Lua 过滤器、plugins/5_table_style.py、
          plugins/6_symbol_font.py）
```

`pmw_md2word.sh` 是独立的 Shell 原流程（Linux 专用，用于免 pip 安装场景）：
它自己编排 pandoc，但 SVG 恢复与两个 docx 后处理插件调用的是核心与插件的
同一份实现（`core/restore_svg.py`、`plugins/5_table_style.py`、
`plugins/6_symbol_font.py`）。

### Linux

| 入口 | 前置条件 | 说明 |
|---|---|---|
| `pmw` | `pip install .`，或把包目录加入 `PATH` | 推荐入口；入口脚本 → `core/cli.py` |
| `./pmw_md2word.sh` | 脚本可执行；`pandoc`、`pandoc-crossref`、`python3` | 免 pip 安装的原流程；可选 Linux 加速工具 |
| `python -m pmw_md2word` | 包已安装，或在包目录的上级目录运行 | 与 `pmw` 等价 |
| `python make_word.py` | 在包目录下运行，或使用脚本绝对路径 | 与 `pmw` 等价（同一入口脚本） |

### macOS

| 入口 | 前置条件 | 说明 |
|---|---|---|
| `pmw` | `pip install .`，或把包目录加入 `PATH` | 推荐入口；入口脚本 → `core/cli.py` |
| `python -m pmw_md2word` | 包已安装，或在包目录的上级目录运行 | 与 `pmw` 等价 |
| `python make_word.py` | 在包目录下运行，或使用脚本绝对路径 | 与 `pmw` 等价（同一入口脚本） |

`pmw_md2word.sh` 依赖 GNU 工具（如 `realpath -m`），仅作为 Linux 原流程提供。

### Windows

| 入口 | 前置条件 | 说明 |
|---|---|---|
| `pmw.bat` | `pip install .`（推荐），或把包目录加入 `PATH`；与 `pip` 使用同一 Python | 推荐入口；入口脚本 → `core/cli.py` |
| `pmw`（pip 生成的 `pmw.exe`） | `pip install .` | 与 `pmw.bat` 等价（同一 `pmw_md2word.make_word:main`） |
| `python -m pmw_md2word` | 包已安装，或在包目录的上级目录运行 | 与 `pmw.bat` 等价 |
| `python make_word.py` | 在包目录下运行，或使用脚本绝对路径 | 与 `pmw.bat` 等价（同一入口脚本） |

Windows 上包内的 `pmw` 是 bash 脚本，不能直接运行；请用 `pmw.bat`，
或 pip 安装后生成的 `pmw.exe`。代码内调用见上方
“Python 接口”：`MakeWord(...).convert()`。
