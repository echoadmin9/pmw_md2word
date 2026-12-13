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
  - 命令行覆盖（`-bib` / `-csl` / `-yaml` / `-docx` / `-o`）：相对路径相对
    当前目录，绝对路径直接使用，指定后不再走回退逻辑
  - 项目目录优先：按文件名在 `*.md` 所在目录查找同名资源（保持唯一性）
  - 包内默认回退：`ref.csl` / `ref.yaml` / `ref.docx`；bib 额外回退
    `dir_pmw_test/导出的条目.bib`
- **check()**：一次性列出缺失的命令与文件并退出
- **convert()**：启动时输出全部资源文件路径（INPUT / BIB / CSL / YAML /
  DOCX）与 SVG 转换后端检测结果（各后端可用性 + 实际选用项，复用
  helper.detect_backends，显示即所用）→ 调用 pandoc（含全部过滤器与参数）
  → 调用 restore_svg.py 恢复 SVG → 打印总耗时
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
  （每行 `{"svg", "png", "dpi"}`），线程池并行转换
  - 转换后端按可用性自动选择：`rsvg-convert`（可执行文件）→ `cairosvg` →
    `svglib`
  - 每个 PNG 先写 `.part.png` 临时文件再原子替换，保证 Lua 侧永远不会读到
    写了一半的 PNG
- **`detect_backends()`**（Python API）：检测全部后端的可用性并返回
  （选中后端名, 状态表）
  - make_word.py 启动时调用以显示检测结果，转换时 `_pick_backend()` 复用
    同一检测，保证"启动显示的后端"与"实际转换所用"完全一致

### 3.3 restore_svg.py —— SVG 恢复

单一实现，XML 库自动选择：优先 lxml（解析与序列化更快），未安装时回退
纯标准库 xml.etree.ElementTree，两种模式下输出等价（原
5_restore_svg.py 已与本文件合并）。核心机制：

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

## 4. Shell 实现

### 4.1 pmw_md2word.sh —— Linux 原流程（bash）

与 make_word.py 职责对应，但全部用 bash + 系统工具实现，不依赖 pip 包：

- **参数解析**：`-bib/-csl/-yaml/-docx/-o` 顺序无关，未知选项/缺值/多余
  参数报错
- **依赖检查**：`pandoc`、`pandoc-crossref`、`rsvg-convert`、`parallel`
  （GNU）、`sha256sum`、`python3`，缺失一次性列出
- **资源解析**：覆盖优先，否则项目目录同名文件优先、回退脚本目录
- **pandoc 调用**：与 pmw 命令参数一致，其中 SVG 缓存用 **4_svg_cache.lua**
  （Linux 版：哈希用 `sha256sum`、并行转换用 GNU `parallel` 直调
  `rsvg-convert`，不经 helper.py）
- **恢复**：调用 `restore_svg.py`（自动选用 lxml，未安装则回退标准库，
  输出等价）

### 4.2 pmw / pmw.bat —— 命令包装

- 把 `python3 make_word.py "$@"` 封装为可放入 PATH 的命令
- pmw.bat 为 Windows 等效实现
- 定位包目录、转交参数，无其他逻辑

## 5. Lua 过滤器（pandoc 执行顺序）

- `1_fix_etal.lua` —— 修正英文文献 et al. 与全角标点（读取 .bib 处理）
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
- **并行转换**：需要转换的 SVG 交给 helper.py 线程池（默认 256 并发）
  批量转 PNG，而不是逐个串行调用转换后端
- **批量 SHA-256**：缓存校验与 manifest 写入时，一次 helper.py 进程批量
  计算全部文件的哈希。此前逐文件启动子进程，每次冷启动约 50-100ms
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
