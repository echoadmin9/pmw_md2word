#!/usr/bin/env bash
# ============================================================
# pmw_md2word.sh
#
# 介绍:
#   使用 Pandoc 将 Markdown 论文转换为 Word 文档:
#     1. Pandoc 转换 Markdown，依次执行 pandoc-crossref → citeproc → 4 个 Lua 过滤器，
#        其中 4_svg_cache.lua 把 SVG 并行转为 PNG 并缓存，输出 *_intermediate.docx。
#     2. restore_svg.py 根据 manifest 把中间文件里的 PNG 还原为 SVG，输出最终 docx。
#   运行前会检查所有需要的命令和文件，缺失时一次性列出并退出。
#
# 用法:
#   ./pmw_md2word.sh [选项] [项目目录/文件名.md]
#
# 选项（顺序不限，均可省略；相对路径相对脚本所在目录）:
#   -bib 路径      参考文献文件（默认：项目目录/导出的条目.bib，缺失回退 dir_pmw_test）
#   -csl 路径      CSL 样式文件（默认：项目目录/ref.csl，缺失回退脚本目录）
#   -yaml 路径     元数据文件（默认：项目目录/ref.yaml，缺失回退脚本目录）
#   -docx 路径     Word 样式模板（默认：项目目录/ref.docx，缺失回退脚本目录）
#   -o 名字.docx   输出 Word 文件名（默认：输入文件基名.docx；无 .docx 后缀时自动补上）
#
# 示例:
#   ./pmw_md2word.sh                                # 默认输入 test/test.md
#   ./pmw_md2word.sh test/test.md                   # 指定输入，开头的 ./ 可省略
#   ./pmw_md2word.sh test/test.md -bib test/导出的条目.bib -csl ref.csl -o paper.docx
#
# 说明:
#   - 输入路径相对于脚本所在目录；脚本目录下的绝对路径自动转为相对路径，其余绝对路径报错。
#   - 路径不允许出现 ..、//、/./，且必须包含项目目录。
#   - 最终输出:   项目目录/文件名.docx
#   - 缓存文件:   项目目录/tmp/文件名_intermediate.docx、项目目录/tmp/文件名_manifest.json
#   - .bib 优先使用项目目录下的文件，不存在时回退到 test/ 目录下的同名文件。
#
# 依赖:
#   pandoc、pandoc-crossref、rsvg-convert、GNU parallel、sha256sum、python3
# ============================================================
set -euo pipefail


# ------------------------------------------------------------
# 配置: 默认输入、固定资源文件名与依赖列表
# ------------------------------------------------------------
DEFAULT_MARKDOWN_INPUT="dir_pmw_test/test.md"

BIBLIOGRAPHY_FILENAME="导出的条目.bib"
FALLBACK_BIBLIOGRAPHY_DIR="dir_pmw_test"

CSL_STYLE_FILENAME="ref.csl"
REFERENCE_DOC_FILENAME="ref.docx"
METADATA_FILENAME="ref.yaml"
RESTORE_SVG_SCRIPT_FILENAME="restore_svg.py"

# Lua 过滤器: 数组顺序即 Pandoc 的执行顺序
LUA_FILTER_FILENAMES=(
    "1_fix_etal.lua"
    "2_breaks.lua"
    "3_replace_nbsp.lua"
    "4_svg_cache.lua"
)

REQUIRED_COMMANDS=(
    "pandoc"
    "pandoc-crossref"
    "rsvg-convert"
    "parallel"
    "sha256sum"
    "python3"
)


# ------------------------------------------------------------
# 日志函数: 统一的彩色输出
# ------------------------------------------------------------
print_error() { printf '\033[1;38;2;189;0;38m[%-8s]\033[0m \033[38;2;189;0;38m%s\033[0m\n' "ERROR" "$1" >&2; }
print_error_item() { printf '\033[38;2;189;0;38m    - %s\033[0m\n' "$1" >&2; }
print_warn() { printf '\033[1;38;2;139;32;138m[%-8s]\033[0m \033[38;2;139;32;138m%s\033[0m\n' "WARNING" "$1" >&2; }
# 包装层的启动/结束信息、警告与分割线统一紫色（#8B208A），错误统一红色（#BD0026）；
# 插件层的 FILTER/DONE 红、中间 INFO 绿由各插件自己控制
print_info() { printf '\033[1;38;2;139;32;138m[%-8s]\033[0m \033[38;2;139;32;138m%s\033[0m\n' "$1" "$2"; }
print_separator() { printf '\033[38;2;139;32;138m%s\033[0m\n' "$(printf '─%.0s' {1..88})"; }

# 输出错误并退出: die "信息"
die() {
    print_error "$1"
    exit 1
}

# 列出缺失项并退出，没有缺失项则什么也不做: exit_if_missing "标题" 条目...
exit_if_missing() {
    local title="$1" item
    shift
    if [[ $# -gt 0 ]]; then
        print_error "$title"
        for item in "$@"; do
            print_error_item "$item"
        done
        exit 1
    fi
}


# ------------------------------------------------------------
# 参数解析: 选项与位置参数顺序不限
# 覆盖值先初始化为空串（set -u 下安全）；-bib/-csl/-yaml/-docx/-o
# 均需后跟非空取值，未知选项与多余位置参数报错退出。
# ------------------------------------------------------------
MARKDOWN_INPUT=""
BIB_OVERRIDE=""
CSL_OVERRIDE=""
YAML_OVERRIDE=""
DOCX_OVERRIDE=""
OUTPUT_OVERRIDE=""

while [[ $# -gt 0 ]]; do
    case "$1" in
        -bib|-csl|-yaml|-docx|-o)
            [[ $# -ge 2 && -n "$2" ]] || die "选项 $1 缺少参数值"
            case "$1" in
                -bib)  BIB_OVERRIDE="$2" ;;
                -csl)  CSL_OVERRIDE="$2" ;;
                -yaml) YAML_OVERRIDE="$2" ;;
                -docx) DOCX_OVERRIDE="$2" ;;
                -o)    OUTPUT_OVERRIDE="$2" ;;
            esac
            shift 2
            ;;
        -*)
            die "未知选项: $1"
            ;;
        *)
            [[ -z "$MARKDOWN_INPUT" ]] \
                || die "参数过多，用法: $0 [选项] [项目目录/文件名.md]"
            MARKDOWN_INPUT="$1"
            shift
            ;;
    esac
done

MARKDOWN_INPUT="${MARKDOWN_INPUT:-$DEFAULT_MARKDOWN_INPUT}"

SCRIPT_DIR="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
cd -- "$SCRIPT_DIR"


# ------------------------------------------------------------
# 输入路径: 规范化 → 格式检查 → 拆分项目目录与文件名
# ------------------------------------------------------------

# 去掉开头的 ./，并把脚本目录下的绝对路径转为相对路径
MARKDOWN_RELATIVE_PATH="$MARKDOWN_INPUT"

while [[ "$MARKDOWN_RELATIVE_PATH" == ./* ]]; do
    MARKDOWN_RELATIVE_PATH="${MARKDOWN_RELATIVE_PATH#./}"
done

MARKDOWN_RELATIVE_PATH="${MARKDOWN_RELATIVE_PATH#"$SCRIPT_DIR"/}"

# 规范化后仍是绝对路径，说明不在脚本目录下
[[ "$MARKDOWN_RELATIVE_PATH" != /* ]] \
    || die "只能输入脚本目录下的相对路径: $MARKDOWN_INPUT"

# 前后补 / 后统一匹配，可拦住开头、中间、结尾的 ..、. 以及 // 和末尾的 /
if [[ "/$MARKDOWN_RELATIVE_PATH/" == *//* \
    || "/$MARKDOWN_RELATIVE_PATH/" == */./* \
    || "/$MARKDOWN_RELATIVE_PATH/" == */../* ]]; then
    die "路径不能包含 ..、多余的 ./ 或 //: $MARKDOWN_INPUT"
fi

# 必须形如 项目目录/文件名.md
[[ "$MARKDOWN_RELATIVE_PATH" == */* ]] \
    || die "路径格式应为 项目目录/文件名.md: $MARKDOWN_INPUT"

# 拆分（test/test.md -> test + test.md）
PROJECT_NAME="${MARKDOWN_RELATIVE_PATH%/*}"
MARKDOWN_FILENAME="${MARKDOWN_RELATIVE_PATH##*/}"


# ------------------------------------------------------------
# 文件名与路径: 由输入文件名派生输出、缓存、参考文献的完整路径
# ------------------------------------------------------------

# 输出文件名（main-si.md -> main-si.docx；-o 指定时取 basename 并自动补 .docx 后缀）
MARKDOWN_BASENAME="${MARKDOWN_FILENAME%.*}"

if [[ -n "$OUTPUT_OVERRIDE" ]]; then
    WORD_OUTPUT_FILENAME="${OUTPUT_OVERRIDE##*/}"
    [[ "$WORD_OUTPUT_FILENAME" == *.docx ]] || WORD_OUTPUT_FILENAME+=".docx"
else
    WORD_OUTPUT_FILENAME="${MARKDOWN_BASENAME}.docx"
fi

INTERMEDIATE_DOCX_FILENAME="${MARKDOWN_BASENAME}_intermediate.docx"
SVG_MANIFEST_FILENAME="${MARKDOWN_BASENAME}_manifest.json"

# 项目目录下的输入与最终输出
PROJECT_DIR="$SCRIPT_DIR/$PROJECT_NAME"
MARKDOWN_PATH="$PROJECT_DIR/$MARKDOWN_FILENAME"
FINAL_DOCX_PATH="$PROJECT_DIR/$WORD_OUTPUT_FILENAME"

# 缓存目录下的中间文件与 SVG manifest
CACHE_DIR="$PROJECT_DIR/tmp"
INTERMEDIATE_DOCX_PATH="$CACHE_DIR/$INTERMEDIATE_DOCX_FILENAME"
SVG_MANIFEST_PATH="$CACHE_DIR/$SVG_MANIFEST_FILENAME"

# 参考文献: 优先项目目录，缺失时回退到 FALLBACK_BIBLIOGRAPHY_DIR
BIBLIOGRAPHY_PATH="$PROJECT_DIR/$BIBLIOGRAPHY_FILENAME"
FALLBACK_BIBLIOGRAPHY_PATH="$SCRIPT_DIR/$FALLBACK_BIBLIOGRAPHY_DIR/$BIBLIOGRAPHY_FILENAME"


# ------------------------------------------------------------
# 命令检查: 缺失的命令一次性列出并退出
# ------------------------------------------------------------
MISSING_COMMANDS=()

for REQUIRED_COMMAND in "${REQUIRED_COMMANDS[@]}"; do
    command -v "$REQUIRED_COMMAND" > /dev/null 2>&1 || MISSING_COMMANDS+=("$REQUIRED_COMMAND")
done

exit_if_missing "缺少以下命令，请先安装:" "${MISSING_COMMANDS[@]}"


# ------------------------------------------------------------
# 参考文献: -bib 指定时直接使用（相对路径相对脚本目录）；
# 否则项目目录优先，项目目录下没有 .bib 时，改用 FALLBACK_BIBLIOGRAPHY_DIR/ 下的同名文件。
# 注意 exit_if_missing 的调用方式：只有当回退文件也不存在时才会收到
# 两个路径并报错退出；回退文件存在则列表为空、不报错，继续走下面的替换逻辑。
if [[ -n "$BIB_OVERRIDE" ]]; then
    BIBLIOGRAPHY_PATH="$BIB_OVERRIDE"
elif [[ ! -f "$BIBLIOGRAPHY_PATH" ]]; then
    exit_if_missing "项目目录和 $FALLBACK_BIBLIOGRAPHY_DIR/ 目录下均不存在 $BIBLIOGRAPHY_FILENAME" \
        $([[ -f "$FALLBACK_BIBLIOGRAPHY_PATH" ]] || printf '%s\n' "$BIBLIOGRAPHY_PATH" "$FALLBACK_BIBLIOGRAPHY_PATH")
    print_warn "项目目录下不存在 $BIBLIOGRAPHY_FILENAME，改用: $FALLBACK_BIBLIOGRAPHY_DIR/$BIBLIOGRAPHY_FILENAME"
    BIBLIOGRAPHY_PATH="$FALLBACK_BIBLIOGRAPHY_PATH"
fi


# ------------------------------------------------------------
# 资源文件（CSL / 元数据 / 模板）：-csl / -yaml / -docx 指定时直接使用
# （相对路径相对脚本目录）；否则优先项目目录下的同名文件
# （按文件名匹配），缺失时回退脚本目录下的包内默认版本。
# 注意 set -e 下 [[ -f ]] || 赋值 是安全写法：整个复合命令退出码为 0。
# ------------------------------------------------------------
if [[ -n "$CSL_OVERRIDE" ]]; then
    CSL_STYLE_PATH="$CSL_OVERRIDE"
else
    CSL_STYLE_PATH="$PROJECT_DIR/$CSL_STYLE_FILENAME"
    [[ -f "$CSL_STYLE_PATH" ]] || CSL_STYLE_PATH="$SCRIPT_DIR/$CSL_STYLE_FILENAME"
fi

if [[ -n "$YAML_OVERRIDE" ]]; then
    METADATA_PATH="$YAML_OVERRIDE"
else
    METADATA_PATH="$PROJECT_DIR/$METADATA_FILENAME"
    [[ -f "$METADATA_PATH" ]] || METADATA_PATH="$SCRIPT_DIR/$METADATA_FILENAME"
fi

if [[ -n "$DOCX_OVERRIDE" ]]; then
    REFERENCE_DOC_PATH="$DOCX_OVERRIDE"
else
    REFERENCE_DOC_PATH="$PROJECT_DIR/$REFERENCE_DOC_FILENAME"
    [[ -f "$REFERENCE_DOC_PATH" ]] || REFERENCE_DOC_PATH="$SCRIPT_DIR/$REFERENCE_DOC_FILENAME"
fi


# ------------------------------------------------------------
# 文件检查: 缺失的文件一次性列出并退出（相对路径均相对于脚本目录）
# ------------------------------------------------------------
REQUIRED_FILES=(
    "$MARKDOWN_PATH"
    "$BIBLIOGRAPHY_PATH"
    "$CSL_STYLE_PATH"
    "$METADATA_PATH"
    "$REFERENCE_DOC_PATH"
    "$RESTORE_SVG_SCRIPT_FILENAME"
    "${LUA_FILTER_FILENAMES[@]}"
)

MISSING_FILES=()

for REQUIRED_FILE in "${REQUIRED_FILES[@]}"; do
    [[ -f "$REQUIRED_FILE" ]] || MISSING_FILES+=("$REQUIRED_FILE")
done

exit_if_missing "缺少以下文件:" "${MISSING_FILES[@]}"

print_info "INPUT" "$PROJECT_NAME/$MARKDOWN_FILENAME -> $PROJECT_NAME/$WORD_OUTPUT_FILENAME"
print_info "BIB" "$BIBLIOGRAPHY_PATH"
print_info "CSL" "$CSL_STYLE_PATH"
print_info "YAML" "$METADATA_PATH"
print_info "DOCX" "$REFERENCE_DOC_PATH"
print_info "SVG" "转换后端: rsvg-convert（本流程固定使用，已检查存在）"


# ------------------------------------------------------------
# 运行准备: 环境变量、缓存目录、Lua 过滤器参数
# 注意：两个环境变量名由 4_svg_cache.lua 读取，不可随意改名
# ------------------------------------------------------------
export SVG_PROJECT_NAME="$PROJECT_NAME"
export SVG_MD_BASENAME="$MARKDOWN_BASENAME"

mkdir -p -- "$CACHE_DIR"

# 按 LUA_FILTER_FILENAMES 的顺序生成 --lua-filter=xxx 参数。
# 数组元素逐个加前缀：${数组[@]/#/前缀} 中的 # 表示锚定在元素开头。
LUA_FILTER_ARGS=("${LUA_FILTER_FILENAMES[@]/#/--lua-filter=}")


# ------------------------------------------------------------
# 步骤 1: Pandoc 转换 Markdown -> 中间 docx
#   ref.yaml           元数据文件（标题、交叉引用前缀等）
#   --from             启用下标、原始 HTML，并允许转义所有符号
#   --filter           pandoc-crossref 处理图表公式的交叉引用
#   --citeproc         按 CSL 样式处理参考文献
#   --lua-filter       依次执行 1_fix_etal / 2_breaks / 3_replace_nbsp / 4_svg_cache
#   --reference-doc    使用 ref.docx 作为 Word 样式模板
# 注意：bash 的续行反斜杠后不能接注释，所以说明统一写在命令上方
# ------------------------------------------------------------
time pandoc \
    "$METADATA_PATH" \
    --metadata link-citations=true \
    --metadata subtitle="" \
    --metadata author="" \
    --metadata reference-section-title="References" \
    "$MARKDOWN_PATH" \
    --output="$INTERMEDIATE_DOCX_PATH" \
    --bibliography="$BIBLIOGRAPHY_PATH" \
    --csl="$CSL_STYLE_PATH" \
    --table-of-contents=false \
    --verbose \
    --from=markdown+subscript+raw_html+all_symbols_escapable \
    --filter=pandoc-crossref \
    --citeproc \
    "${LUA_FILTER_ARGS[@]}" \
    --reference-doc="$REFERENCE_DOC_PATH"

print_separator
print_info "DONE" "pandoc done!"
print_separator


# ------------------------------------------------------------
# 步骤 2: 根据 manifest 把中间 docx 中的 PNG 还原为 SVG，输出最终 docx
# restore_svg.py 只处理 Manifest 中匹配到的 PNG，其余图片保持原样
# ------------------------------------------------------------
time python3 "$RESTORE_SVG_SCRIPT_FILENAME" \
    "$INTERMEDIATE_DOCX_PATH" \
    "$FINAL_DOCX_PATH" \
    "$SVG_MANIFEST_PATH"

print_separator
print_info "DONE" "all done!"
print_separator