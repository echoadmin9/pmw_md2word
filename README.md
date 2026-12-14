# pmw_md2word —— Markdown → Word 转换包

- 用 Pandoc 把 Markdown 论文转成 Word（.docx）
- 自动处理：交叉引用、参考文献、分页符 / 分节符
- SVG 矢量图以 Word 原生矢量格式嵌入，缩放无损
- 支持 Linux / macOS / Windows

> 实现细节见 [ARCHITECTURE.md](ARCHITECTURE.md)。

## Linux 安装与使用

### 环境依赖（需自行安装）

- `pandoc` —— 转换核心，安装官方安装包即可
- `pandoc-crossref` —— 图表、公式交叉引用，需能在 PATH 中找到，正常情况下pandoc自带，不用重复安装
- `Python ≥ 3.9` —— 运行转换脚本

SVG → PNG 转换后端三选一（自动检测，按顺序选用，有一个即可）：

- `rsvg-convert` —— Linux 一般自带，无需安装
- `cairosvg` —— Python 包，`pip install cairosvg`
- `svglib` —— Python 包，`pip install svglib`

### 安装

```sh
git clone https://github.com/echoadmin9/pmw_md2word.git
```

- 方式一 pip 安装：在包目录下执行 `pip install .`（自动安装 cairosvg / svglib），装好后 `pmw` 命令直接可用
- 方式二 PATH 方式（免安装）：`export PATH="<包目录>:$PATH"`

### 使用

- 转换自己的项目：`pmw test/main.md`（项目目录为 `test/`，输出 `test/main.docx`）
- 转换内置测试项目：`pmw dir_pmw_test/test.md`
- 不带参数运行：`pmw`（默认转换内置测试项目）
- 带全部参数示例：

```bash
pmw test/main.md -bib ref.bib -csl ref.csl -yaml ref.yaml -docx ref.docx -o paper.docx
```

选项（均可省略，顺序不限）：

- `-bib 路径` —— 参考文献文件，默认 `项目目录/导出的条目.bib`
- `-csl 路径` —— 参考文献样式，默认 `项目目录/ref.csl`
- `-yaml 路径` —— 元数据（标题、交叉引用前缀等），默认 `项目目录/ref.yaml`
- `-docx 路径` —— Word 样式模板，默认 `项目目录/ref.docx`
- `-o 名字.docx` —— 输出文件名，默认与输入 md 同名

资源查找顺序：

- 先看命令行指定的路径
- 再看项目目录（md 所在目录）下的同名文件
- 最后回退包内默认版本

### 原流程（pmw_md2word.sh，免 pip 安装）

- `./pmw_md2word.sh test/main.md`（不带参数则默认转换内置测试项目）
- 额外依赖（相对 pmw 命令）：`rsvg-convert`、`parallel`（GNU）、`sha256sum`、`python3`（lxml 可选，自动选用）
- 选项与 pmw 命令一致

## macOS 安装与使用

### 环境依赖（需自行安装）

- `pandoc` —— `brew install pandoc` 或官方安装包
- `pandoc-crossref` —— `brew install pandoc-crossref` 或官方发布包放入 PATH，正常情况下pandoc自带，不用重复安装
- `Python ≥ 3.9` —— 系统自带即可

SVG → PNG 转换后端三选一（自动检测，按顺序选用，有一个即可）：

- `rsvg-convert` —— `brew install librsvg`
- `cairosvg` —— Python 包，`pip install cairosvg`
- `svglib` —— Python 包，`pip install svglib`

### 安装

- 方式一 pip 安装：在包目录下执行 `pip install .`（自动安装 cairosvg / svglib），装好后 `pmw` 命令直接可用
- 方式二 PATH 方式（免安装）：`export PATH="<包目录>:$PATH"`（写入 `~/.zshrc` 或 `~/.bash_profile`）

### 使用

- 与 Linux 完全一致：`pmw test/main.md`、`pmw dir_pmw_test/test.md`、`pmw`
- 选项与资源查找顺序同 Linux 章节

## Windows 安装与使用

### 环境依赖（需自行安装）

- `pandoc` —— 官方安装包（pandoc.org）
- `pandoc-crossref` —— 下载 exe，放入 PATH 中的目录，正常情况下pandoc自带，不用重复安装
- `Python ≥ 3.9` —— 官方安装包，安装时勾选 "Add Python to PATH"

SVG → PNG 转换后端（自动检测，按顺序选用，有一个即可）：

- `cairosvg` —— Python 包，`pip install cairosvg`
- `svglib` —— Python 包，`pip install svglib`
- Windows 一般没有 `rsvg-convert`，用上面两个即可（pip 安装包时会自动装上）

### 安装

- 方式一 pip 安装：在包目录下执行 `pip install .`，装好后 `pmw` 命令直接可用
- 方式二 PATH 方式（免安装）：`set PATH=<包目录>;%PATH%`（使用 pmw.bat）

### 使用

- 与 Linux 完全一致：`pmw test\main.md` 或 `pmw test/main.md` 均可
- 选项与资源查找顺序同 Linux 章节

## Python 接口

- `python -m pmw_md2word test/main.md`（包目录的上级目录下运行）
- `python make_word.py test/main.md`（直接运行脚本）
- 代码调用：

```python
from pmw_md2word import MakeWord

MakeWord("test/main.md").convert()   # 完整流程：检查 → pandoc → 恢复 SVG
```

## 输出与缓存

- 输出：`项目目录/文件名.docx`
- 临时文件：全部位于 `项目目录/tmp/`，可随时删除
