#!/usr/bin/env bash
# ============================================================
# pmw_md2word.sh
#
# 介绍:
#   使用 Pandoc 将 Markdown 论文转换为 Word 文档（本脚本是 Linux 原流程入口）:
#     ① 检查：外部命令与全部文件（核心脚本 + 启用的插件），缺失一次性列出并退出。
#     ② Pandoc 转换 Markdown，依次执行 pandoc-crossref → citeproc → 4 个 Lua 插件
#        （plugins/1..4_*.lua），其中 SVG 缓存插件把 SVG 并行转为 PNG 并缓存，
#        输出 *_intermediate.docx。
#     ③ core/restore_svg.py 根据 manifest 把中间文件里的 PNG 还原为 SVG。
#     ④ plugins/5_table_style.py（经典三线表 + 1.25 倍行距）与
#        plugins/6_symbol_font.py（科学符号字体）依次对输出 docx 做后处理，
#        每处理一个表格 / 一个符号就输出一行 [TABLE] / [SYMBOL] 位置信息。
#
#   结构与 pmw / pmw.bat 相同：入口（本脚本）→ 核心（core/）→ 插件（plugins/）。
#   入口只负责启动与排版流程；步骤 ③④ 与 Python 流程调用的是同一份实现。
#   可选配置文件 config.py（项目目录 > 包根 > 内置默认，两处都缺也能跑）：
#   插件开关 / 插件参数 / SVG_DPI / SVG_JOBS 由 core/config.py 读出，
#   与 core/make_word.py 走同一份逻辑（含 [CONFIG] 行与 [PLUGIN] 开关状态）。
#
#   本脚本与 pmw / pmw.bat（core/cli.py → core/make_word.py）行为一致：参数、
#   路径规则、资源回退、SVG 后端选择、输出编码与日志格式均相同（含 [PLUGIN]
#   行、步骤 ③④ 的 [FILTER]/[TABLE]/[SYMBOL]/[DONE] 行）；区别仅在 Linux 上
#   优先使用 rsvg-convert + GNU parallel 的原流程加速。
#
# 用法:
#   ./pmw_md2word.sh [选项] [项目目录/文件名.md]
#
# 选项（顺序不限，均可省略；相对路径相对当前目录）:
#   -input 路径    输入 Markdown（也可用 -i；与位置参数二选一，
#                  默认：包内示例 dir_pmw_test/test.md）
#   -bib 路径      参考文献文件（默认：项目目录/导出的条目.bib，缺失回退 dir_pmw_test）
#   -csl 路径      CSL 样式文件（默认：项目目录/ref.csl，缺失回退包内）
#   -yaml 路径     元数据文件（默认：项目目录/ref.yaml，缺失回退包内）
#   -docx 路径     Word 样式模板（默认：项目目录/ref.docx，缺失回退包内）
#   -output 名字.docx
#                  输出 Word 文件名（也可用 -o；默认：输入文件基名.docx；
#                  无 .docx 后缀时自动补上）
#   -svg 后端      SVG→PNG 转换后端：rsvg-convert / resvg
#                  （默认：Linux 按 rsvg-convert → resvg 自动选择；
#                  其他系统用 resvg。rsvg-convert 仅 Linux 默认提供；
#                  resvg 即 pip 包 resvg-py，自带渲染引擎，无需系统运行库）
#   -encoding 编码 终端输出编码（默认自动识别；如 utf-8 / gbk）
#                  优先级与 pmw 命令一致：-encoding > PMW_ENCODING >
#                  PYTHONIOENCODING > 自动（Linux 自动为 utf-8）
#
# 示例:
#   ./pmw_md2word.sh                                # 默认输入 dir_pmw_test/test.md
#   ./pmw_md2word.sh test/main.md                   # 相对路径：相对当前目录
#   ./pmw_md2word.sh -i /任意目录/项目/main.md      # 绝对路径：项目可位于任意位置
#   ./pmw_md2word.sh test/main.md -o paper.docx     # 指定输出（等价于 -output）
#   ./pmw_md2word.sh test/main.md -svg resvg        # 指定 SVG→PNG 后端
#   ./pmw_md2word.sh test/main.md -encoding gbk     # 强制终端输出编码
#
# 说明:
#   - 输入可以是相对当前目录的路径，也可以是绝对路径；
#     包内示例 dir_pmw_test/test.md 在任意目录下运行都可直接使用。
#   - 最终输出:   项目目录/文件名.docx（始终与输入 Markdown 同目录，
#                 已含三线表与符号字体的后处理结果）
#   - 缓存文件:   项目目录/tmp/文件名_intermediate.docx、项目目录/tmp/文件名_manifest.json
#   - .bib 优先使用项目目录下的文件，不存在时回退到 dir_pmw_test/ 下的同名文件。
#   - SVG 缓存通常使用 Linux 版 plugins/4_svg_cache.lua（rsvg-convert +
#     GNU parallel + sha256sum）；缺少这些工具或选择 resvg 时，自动改用跨平台版
#     plugins/4_svg_cache_portable.lua（经 core/helper.py），结果一致。
#
# 依赖:
#   pandoc、pandoc-crossref、python3
#   Linux 加速路径（可选）：rsvg-convert、GNU parallel、sha256sum
#   resvg 后端：pip install resvg-py（wheel 自带渲染引擎）
#   非 UTF-8 输出（-encoding gbk 等）额外需要 iconv
# ============================================================
set -euo pipefail

# 脚本目录（包根目录）与调用时的工作目录：
# 资源默认在包目录中查找；命令行相对路径以调用时的当前目录为基准，
# 与 core/make_word.py 的“相对路径相对当前目录”完全一致。
SCRIPT_DIR="$(cd -P -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd -P)"
INVOCATION_DIR="$(pwd -P)"

# ------------------------------------------------------------
# 输出编码与终端配色
#
# 编码在参数解析后确定；这里先初始化，保证解析阶段出错也能正常输出。
# 颜色只在对应流是终端时启用（与 core/helper.py 的 isatty 判定一致），
# 重定向到文件/管道时输出纯文本，避免日志中出现 ANSI 转义序列。
# ------------------------------------------------------------
ICONV_TARGET=""
OUTPUT_ENCODING="utf-8"
ENCODING_NOTE="环境：Linux/macOS"

if [[ -t 1 ]]; then
    # 与 core/console.py 的 C.PURPLE + C.BOLD 顺序一致（先颜色、后加粗），
    # 保证两入口在终端下的转义字节完全相同
    OUT_INFO=$'\033[38;2;139;32;138m\033[1m'    # 紫色加粗标签（#8B208A）
    OUT_MSG=$'\033[38;2;139;32;138m'
    OUT_RESET=$'\033[0m'
else
    OUT_INFO=""
    OUT_MSG=""
    OUT_RESET=""
fi

if [[ -t 2 ]]; then
    # 与 core/console.py 一致：错误先加粗、后红色；
    # 警告复用启动信息的紫色配色（见 print_warn）
    ERR_INFO=$'\033[1m\033[38;2;189;0;38m'      # 红色加粗标签（#BD0026）
    ERR_MSG=$'\033[38;2;189;0;38m'
    ERR_RESET=$'\033[0m'
    export PMW_COLOR=1                     # Lua 过滤器据此决定是否着色
else
    ERR_INFO=""
    ERR_MSG=""
    ERR_RESET=""
    export PMW_COLOR=0
fi

# 非 UTF-8 输出时，把本脚本产生的中文日志经 iconv 转码；
# UTF-8 下为空、直接透传（不启动多余进程）。
encode_out() {
    if [[ -n "$ICONV_TARGET" ]]; then
        # -c：无法转码的字符（如 GBK 下的 emoji）直接忽略，
        # 与 Python 侧 errors="replace" 一样保证整行仍能输出。
        # GNU iconv 在丢弃字符后仍返回 1，这里容忍该返回码
        # （否则 set -e + pipefail 会让日志行变成致命错误）。
        iconv -c -f UTF-8 -t "$ICONV_TARGET" || true
    else
        cat
    fi
}

encode_err() {
    if [[ -n "$ICONV_TARGET" ]]; then
        iconv -c -f UTF-8 -t "$ICONV_TARGET" >&2 || true
    else
        cat >&2
    fi
}


# ------------------------------------------------------------
# 配置: 默认输入、固定资源文件名与依赖列表
# ------------------------------------------------------------
DEFAULT_MARKDOWN_INPUT="dir_pmw_test/test.md"

BIBLIOGRAPHY_FILENAME="导出的条目.bib"
FALLBACK_BIBLIOGRAPHY_DIR="dir_pmw_test"

CSL_STYLE_FILENAME="ref.csl"
REFERENCE_DOC_FILENAME="ref.docx"
METADATA_FILENAME="ref.yaml"
# 核心脚本与插件（相对包根目录；与 core/make_word.py 的常量、
# plugins/__init__.py 的插件清单保持一致）
CORE_DIR="$SCRIPT_DIR/core"

RESTORE_SVG_SCRIPT_FILENAME="core/restore_svg.py"
HELPER_FILENAME="core/helper.py"

# 插件（全部平铺在 plugins/ 下，数字前缀即执行顺序；与 plugins/__init__.py 一致）
TABLE_STYLE_PLUGIN_FILENAME="plugins/5_table_style.py"
SYMBOL_FONT_PLUGIN_FILENAME="plugins/6_symbol_font.py"
LUA_COMMON_FILENAME="plugins/pmw_common.lua"

# 前 3 个 Lua 插件固定；第 4 个按 SVG 后端与可用工具选择：
#   rsvg-convert + GNU parallel + sha256sum 可用 → plugins/4_svg_cache.lua
#   否则                                        → plugins/4_svg_cache_portable.lua
LUA_FILTER_FILENAMES=(
    "plugins/1_fix_etal.lua"
    "plugins/2_breaks.lua"
    "plugins/3_replace_nbsp.lua"
)
SVG_FILTER_LINUX="plugins/4_svg_cache.lua"
SVG_FILTER_PORTABLE="plugins/4_svg_cache_portable.lua"

# 与 core/make_word.py 的 check() 一致：检查 pandoc、pandoc-crossref；
# python3 用于 SVG 后端探测、restore_svg 与 docx 后处理插件，也在此一并检查。
# 非 UTF-8 输出时还会追加 iconv（见编码协商部分）。
REQUIRED_COMMANDS=(
    "pandoc"
    "pandoc-crossref"
    "python3"
)


# ------------------------------------------------------------
# 日志函数: 统一格式与配色（与 core/console.py 完全一致）
# ------------------------------------------------------------
print_error() {
    printf '%s[%-8s]%s %s%s%s\n' \
        "$ERR_INFO" "ERROR" "$ERR_RESET" "$ERR_MSG" "$1" "$ERR_RESET" \
        | encode_err
}
print_error_item() {
    printf '%s    - %s%s\n' "$ERR_MSG" "$1" "$ERR_RESET" | encode_err
}
print_warn() {
    # 警告与启动信息同走 stdout、同用紫色：即使调用方分开捕获
    # stdout/stderr，警告也始终排在信息块最后（与 core/make_word.py 一致）
    print_info "WARNING" "$1"
}
# 包装层的启动/结束信息、警告与分割线统一紫色（#8B208A），错误统一红色（#BD0026）；
# 插件层的 FILTER/DONE 红、中间 INFO 绿由各插件自己控制
print_info() {
    printf '%s[%-8s]%s %s%s%s\n' \
        "$OUT_INFO" "$1" "$OUT_RESET" "$OUT_MSG" "$2" "$OUT_RESET" \
        | encode_out
}
print_separator() {
    printf '%s%s%s\n' "$OUT_MSG" "$(printf '─%.0s' {1..88})" "$OUT_RESET" \
        | encode_out
}

# 选项行: 冒号前标签固定 14 列、英文冒号，冒号后加一个空格；
# 值本身不补空格，需要说明时直接接全角分号与说明
format_option() {
    local option="$1" value="$2" note="${3-}"
    if [[ -n "$note" ]]; then
        printf '%-14s: %s；%s' "$option" "$value" "$note"
    else
        printf '%-14s: %s' "$option" "$value"
    fi
}

# 启动阶段的警告先收集，等资源行全部打印完再统一输出
# （与 core/make_word.py 的 _warnings 行为一致，保证两入口输出顺序相同）
WARNINGS=()
add_warning() {
    WARNINGS+=("$1")
}
print_warnings() {
    local warning
    for warning in "${WARNINGS[@]}"; do
        print_warn "$warning"
    done
}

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

# 缺失文件列表的显示路径：能相对包目录表示时显示相对路径，否则显示原路径
# （与 core/make_word.py 的 _display_path 一致：以 .. 开头的相对结果仍用原路径）
display_path() {
    local path="$1" relative=""
    if command -v realpath > /dev/null 2>&1; then
        relative="$(realpath -m -s --relative-to="$SCRIPT_DIR" -- "$path" 2>/dev/null || true)"
    fi
    if [[ -z "$relative" ]]; then
        # 没有 realpath 时的回退：只剥离包目录前缀
        if [[ "$path" == "$SCRIPT_DIR/"* ]]; then
            relative="${path#"$SCRIPT_DIR"/}"
        else
            printf '%s' "$path"
            return
        fi
    fi
    # 包目录之外（相对结果以 .. 开头）时保留原路径，与 Python 一致
    if [[ "$relative" == ".."* ]]; then
        printf '%s' "$path"
    else
        printf '%s' "$relative"
    fi
}


# ------------------------------------------------------------
# 参数解析: 选项与位置参数顺序不限
# 所有选项均需后跟非空取值；-input/-i 与位置参数二选一；
# 未知选项与多余位置参数报错退出。错误信息与 core/cli.py 相同。
# ------------------------------------------------------------
MARKDOWN_INPUT=""
MARKDOWN_INPUT_SET=0
BIB_OVERRIDE=""
CSL_OVERRIDE=""
YAML_OVERRIDE=""
DOCX_OVERRIDE=""
OUTPUT_OVERRIDE=""
SVG_OVERRIDE=""
ENCODING_OVERRIDE=""

while [[ $# -gt 0 ]]; do
    case "$1" in
        -input|-i)
            [[ $# -ge 2 && -n "$2" ]] || die "选项 $1 缺少参数值"
            [[ "$MARKDOWN_INPUT_SET" -eq 0 ]] \
                || die "输入已指定（位置参数与 -input 不能同时使用）"
            MARKDOWN_INPUT="$2"
            MARKDOWN_INPUT_SET=1
            shift 2
            ;;
        -bib|-csl|-yaml|-docx|-output|-o)
            [[ $# -ge 2 && -n "$2" ]] || die "选项 $1 缺少参数值"
            case "$1" in
                -bib)       BIB_OVERRIDE="$2" ;;
                -csl)       CSL_OVERRIDE="$2" ;;
                -yaml)      YAML_OVERRIDE="$2" ;;
                -docx)      DOCX_OVERRIDE="$2" ;;
                -output|-o) OUTPUT_OVERRIDE="$2" ;;
            esac
            shift 2
            ;;
        -svg)
            [[ $# -ge 2 && -n "$2" ]] || die "选项 $1 缺少参数值"
            SVG_OVERRIDE="$2"
            shift 2
            ;;
        -encoding)
            [[ $# -ge 2 && -n "$2" ]] || die "选项 $1 缺少参数值"
            ENCODING_OVERRIDE="$2"
            shift 2
            ;;
        -*)
            die "未知选项: $1"
            ;;
        *)
            [[ "$MARKDOWN_INPUT_SET" -eq 0 ]] \
                || die "参数过多，用法: pmw / pmw.bat / pmw_md2word.sh [选项] [项目目录/文件名.md]"
            MARKDOWN_INPUT="$1"
            MARKDOWN_INPUT_SET=1
            shift
            ;;
    esac
done

# ------------------------------------------------------------
# -svg: 只校验名称（与 MakeWord.__init__ 一致）；
# 是否安装由后面的 backend_available() 检测并给出准确提示。
# ------------------------------------------------------------
case "$SVG_OVERRIDE" in
    ""|rsvg-convert|resvg)
        ;;
    *)
        die "未知的 SVG 后端: $SVG_OVERRIDE（可选: rsvg-convert / resvg）"
        ;;
esac

# ------------------------------------------------------------
# 输出编码: 优先级与 core/cli.py + core/helper.py 一致
#   -encoding > PMW_ENCODING > PYTHONIOENCODING > 自动（Linux 为 utf-8）
# 规范化委托 helper.normalize_encoding（与 Python 的 codecs.lookup 完全
# 一致，如 cp936 → gbk）；python3/helper 不可用时回退到内置别名表。
# 非 UTF-8 时用 iconv 转码本脚本与 pandoc 的 UTF-8 输出，
# core/restore_svg.py 与 plugins/5_table_style.py、6_symbol_font.py 则由导出的
# PMW_ENCODING 直接输出目标编码。
# ------------------------------------------------------------
normalize_output_encoding() {
    local value="$1" result=""
    local fallback_name

    if command -v python3 > /dev/null 2>&1 \
        && [[ -f "$SCRIPT_DIR/$HELPER_FILENAME" ]]; then
        result="$(python3 -c '
import sys
sys.path.insert(0, sys.argv[1])
import helper
name = helper.normalize_encoding(sys.argv[2])
if name is None:
    sys.exit(1)
sys.stdout.write(name)
' "$CORE_DIR" "$value" 2>/dev/null)" || return 1
        [[ -n "$result" ]] || return 1
        printf '%s' "$result"
        return 0
    fi

    fallback_name="${value%%:*}"
    fallback_name="${fallback_name//[[:space:]]/}"
    fallback_name="${fallback_name,,}"
    case "$fallback_name" in
        utf-8|utf8|utf_8|cp65001)        printf 'utf-8' ;;
        gbk|cp936|ms936|936)             printf 'gbk' ;;
        gb2312|euc-cn)                   printf 'gb2312' ;;
        gb18030)                         printf 'gb18030' ;;
        *) return 1 ;;
    esac
}

if [[ -n "$ENCODING_OVERRIDE" ]]; then
    OUTPUT_ENCODING="$(normalize_output_encoding "$ENCODING_OVERRIDE")" \
        || die "未知的输出编码: $ENCODING_OVERRIDE（例如 utf-8 / gbk）"
    ENCODING_NOTE="来源：命令行"
elif [[ -n "${PMW_ENCODING-}" ]]; then
    if OUTPUT_ENCODING="$(normalize_output_encoding "$PMW_ENCODING")"; then
        ENCODING_NOTE="来源：环境变量 PMW_ENCODING"
    else
        OUTPUT_ENCODING="utf-8"
        ENCODING_NOTE="PMW_ENCODING 值无效；环境：Linux/macOS"
    fi
elif [[ -n "${PYTHONIOENCODING-}" ]]; then
    if OUTPUT_ENCODING="$(normalize_output_encoding "$PYTHONIOENCODING")"; then
        ENCODING_NOTE="来源：环境变量 PYTHONIOENCODING"
    else
        OUTPUT_ENCODING="utf-8"
        ENCODING_NOTE="PYTHONIOENCODING 值无效；环境：Linux/macOS"
    fi
else
    OUTPUT_ENCODING="utf-8"
    ENCODING_NOTE="环境：Linux/macOS"
fi

# 步骤 2/3 的 python 脚本按 PMW_ENCODING 输出；本脚本的日志与 pandoc 输出交给 iconv
export PMW_ENCODING="$OUTPUT_ENCODING"
if [[ "$OUTPUT_ENCODING" == "utf-8" ]]; then
    ICONV_TARGET=""
else
    # iconv 的目标编码名不区分大小写（gbk / GBK 均可）
    ICONV_TARGET="${OUTPUT_ENCODING^^}"
    REQUIRED_COMMANDS+=("iconv")
fi


# ------------------------------------------------------------
# 输入路径: 与 core/make_word.py 的 _normalize_input 一致
#   - 绝对路径直接使用（项目目录 = 文件所在目录）；
#   - 相对路径相对当前目录，只检查该文件是否存在；
#   - 包内示例 dir_pmw_test/test.md 在任意目录下均使用包内文件；
#   - 相对路径拒绝 // 与 /.；.. 允许（由真实路径解析消解）。
# ------------------------------------------------------------
if [[ "$MARKDOWN_INPUT_SET" -eq 0 ]]; then
    MARKDOWN_INPUT="$DEFAULT_MARKDOWN_INPUT"
fi

MARKDOWN_RELATIVE_PATH="${MARKDOWN_INPUT//\\//}"

while [[ "$MARKDOWN_RELATIVE_PATH" == ./* ]]; do
    MARKDOWN_RELATIVE_PATH="${MARKDOWN_RELATIVE_PATH#./}"
done

[[ -n "$MARKDOWN_RELATIVE_PATH" ]] \
    || die "路径不能为空: $MARKDOWN_INPUT"

USING_TEST_EXAMPLE=0

if [[ "$MARKDOWN_RELATIVE_PATH" == /* \
    || "$MARKDOWN_RELATIVE_PATH" =~ ^[A-Za-z]:/ ]]; then
    # 绝对路径（含 Windows 盘符写法）直接使用，不要求文件已存在；
    # 缺失时由后面的文件检查统一列出。
    MARKDOWN_PATH="$(realpath -m -- "$MARKDOWN_RELATIVE_PATH")"
else
    if [[ "/$MARKDOWN_RELATIVE_PATH/" == *//* \
        || "/$MARKDOWN_RELATIVE_PATH/" == */./* ]]; then
        die "路径不能包含多余的 ./ 或 //: $MARKDOWN_INPUT"
    fi

    if [[ "$MARKDOWN_RELATIVE_PATH" == "$DEFAULT_MARKDOWN_INPUT" ]]; then
        # 包内示例：任意目录下都使用包里的文件
        MARKDOWN_PATH="$SCRIPT_DIR/$DEFAULT_MARKDOWN_INPUT"
        USING_TEST_EXAMPLE=1
    else
        MARKDOWN_CANDIDATE="$INVOCATION_DIR/$MARKDOWN_RELATIVE_PATH"
        [[ -f "$MARKDOWN_CANDIDATE" ]] \
            || die "找不到 Markdown 文件（相对当前目录）: $(display_path "$MARKDOWN_CANDIDATE")"
        MARKDOWN_PATH="$(realpath -m -- "$MARKDOWN_CANDIDATE")"
    fi
fi

# 项目目录 = Markdown 文件所在目录；项目名取末级目录名
PROJECT_DIR="${MARKDOWN_PATH%/*}"
PROJECT_NAME="${PROJECT_DIR##*/}"

[[ -n "$PROJECT_NAME" ]] || die "无法确定项目目录: $MARKDOWN_INPUT"

MARKDOWN_FILENAME="${MARKDOWN_PATH##*/}"

# 与 Python 的 Path.stem 一致：'.md' 这类以点开头且无其他扩展名的
# 文件名整体视为基名（Path('.md').stem == '.md'）
if [[ "$MARKDOWN_FILENAME" == .* && "$MARKDOWN_FILENAME" != *?.* ]]; then
    MARKDOWN_BASENAME="$MARKDOWN_FILENAME"
else
    MARKDOWN_BASENAME="${MARKDOWN_FILENAME%.*}"
fi

# Pandoc 的工作目录 = 项目目录的父目录（与 core/make_word.py 相同），
# Lua 过滤器据此用“项目名/相对路径”定位缓存与图片。
PROJECT_PARENT="${PROJECT_DIR%/*}"
[[ -n "$PROJECT_PARENT" ]] || PROJECT_PARENT="/"


# ------------------------------------------------------------
# 文件名与路径: 由输入文件名派生输出、缓存、参考文献的完整路径
# ------------------------------------------------------------

# 输出文件名（main-si.md -> main-si.docx；-output/-o 指定时取 basename 并自动补 .docx 后缀）
if [[ -n "$OUTPUT_OVERRIDE" ]]; then
    # 与 Python 的 Path(...).name 一致：先去掉末尾的 /（可能有多层），
    # 使 -o out/ 得到 out.docx 而不是 ".docx"
    OUTPUT_NAME="$OUTPUT_OVERRIDE"
    while [[ "$OUTPUT_NAME" == */ ]]; do
        OUTPUT_NAME="${OUTPUT_NAME%/}"
    done
    WORD_OUTPUT_FILENAME="${OUTPUT_NAME##*/}"
    [[ "${WORD_OUTPUT_FILENAME,,}" == *.docx ]] || WORD_OUTPUT_FILENAME+=".docx"
else
    WORD_OUTPUT_FILENAME="${MARKDOWN_BASENAME}.docx"
fi

INTERMEDIATE_DOCX_FILENAME="${MARKDOWN_BASENAME}_intermediate.docx"
SVG_MANIFEST_FILENAME="${MARKDOWN_BASENAME}_manifest.json"

# 项目目录下的输入与最终输出
FINAL_DOCX_PATH="$PROJECT_DIR/$WORD_OUTPUT_FILENAME"

# 缓存目录下的中间文件与 SVG manifest
CACHE_DIR="$PROJECT_DIR/tmp"
INTERMEDIATE_DOCX_PATH="$CACHE_DIR/$INTERMEDIATE_DOCX_FILENAME"
SVG_MANIFEST_PATH="$CACHE_DIR/$SVG_MANIFEST_FILENAME"


# ------------------------------------------------------------
# 资源路径: 与 core/make_word.py 的解析规则一致
#   -bib/-csl/-yaml/-docx 指定时：相对路径相对当前目录，绝对路径直接使用
#   未指定时：项目目录同名文件优先，缺失回退包目录
# ------------------------------------------------------------
resolve_cli_resource() {
    local value="$1"
    if [[ "$value" == /* ]]; then
        printf '%s' "$value"
    else
        printf '%s/%s' "$INVOCATION_DIR" "$value"
    fi
}

resolve_project_resource() {
    local value="$1" candidate
    candidate="$PROJECT_DIR/${value##*/}"
    if [[ -f "$candidate" ]]; then
        printf '%s' "$candidate"
    else
        printf '%s/%s' "$SCRIPT_DIR" "$value"
    fi
}

if [[ -n "$BIB_OVERRIDE" ]]; then
    BIBLIOGRAPHY_PATH="$(resolve_cli_resource "$BIB_OVERRIDE")"
    BIB_FROM_CLI=1
else
    BIBLIOGRAPHY_PATH="$PROJECT_DIR/$BIBLIOGRAPHY_FILENAME"
    BIB_FROM_CLI=0
fi

FALLBACK_BIBLIOGRAPHY_PATH="$SCRIPT_DIR/$FALLBACK_BIBLIOGRAPHY_DIR/$BIBLIOGRAPHY_FILENAME"

if [[ -n "$CSL_OVERRIDE" ]]; then
    CSL_STYLE_PATH="$(resolve_cli_resource "$CSL_OVERRIDE")"
else
    CSL_STYLE_PATH="$(resolve_project_resource "$CSL_STYLE_FILENAME")"
fi

if [[ -n "$YAML_OVERRIDE" ]]; then
    METADATA_PATH="$(resolve_cli_resource "$YAML_OVERRIDE")"
else
    METADATA_PATH="$(resolve_project_resource "$METADATA_FILENAME")"
fi

if [[ -n "$DOCX_OVERRIDE" ]]; then
    REFERENCE_DOC_PATH="$(resolve_cli_resource "$DOCX_OVERRIDE")"
else
    REFERENCE_DOC_PATH="$(resolve_project_resource "$REFERENCE_DOC_FILENAME")"
fi


# ------------------------------------------------------------
# 配置: 读可选 config.py（项目目录 > 包根 > 内置默认；两处都缺也能跑）
# 由 core/config.py 算出变量（与 core/make_word.py 同一份逻辑）：
#   CFG_CONFIG_DISPLAY        [CONFIG] 行的显示文本
#   CFG_SVG_DPI/CFG_SVG_JOBS  SVG→PNG 的分辨率与并行数
#   CFG_PLUGIN_<短名>=0|1     各插件开关
#   CFG_WARNINGS=(…)          config.py 的提醒（未知配置项等）
# 放在 [ENCODING]/[PYTHON] 之前，与 Python 入口一致：
#   config.py 出错时只打那一行 [ERROR] 就退出，不先输出启动信息。
#   python3 还不存在时先跳过，由下面的命令检查统一报错。
# ------------------------------------------------------------
if command -v python3 > /dev/null 2>&1; then
    CFG_CONFIG_OUTPUT="$(python3 "$SCRIPT_DIR/core/config.py" "$PROJECT_DIR" 2>&1)" \
        && CFG_CONFIG_STATUS=0 || CFG_CONFIG_STATUS=$?
    if [[ "$CFG_CONFIG_STATUS" -ne 0 ]]; then
        print_error "$CFG_CONFIG_OUTPUT"
        exit 1
    fi
    eval "$CFG_CONFIG_OUTPUT"
else
    CFG_CONFIG_DISPLAY="使用内置默认"
    CFG_SVG_DPI=300
    CFG_SVG_JOBS=256
    CFG_WARNINGS=()
fi

# config.py 的提醒先入队（与 Python 入口一样排在其它启动警告之前）
for CFG_WARNING in "${CFG_WARNINGS[@]}"; do
    add_warning "$CFG_WARNING"
done


# ------------------------------------------------------------
# 编码 / 解释器信息: 与 core/make_word.py 相同的选项行与说明
# 总耗时起点与 core/make_word.py 一样，在打印启动信息之前开始计时。
# ------------------------------------------------------------
START_NS="$(date +%s%N)"

print_info "ENCODING" \
    "$(format_option "-encoding" "$OUTPUT_ENCODING" "$ENCODING_NOTE")"

# python3 存在才打印解释器行（缺失时由下面的命令检查统一报错）
if command -v python3 > /dev/null 2>&1; then
    PYTHON_INFO="$(python3 -c 'import sys, struct; print(sys.executable); print(sys.version.split()[0] + "-" + str(struct.calcsize("P") * 8) + "bit")')"
    PYTHON_EXEC="${PYTHON_INFO%%$'\n'*}"
    PYTHON_VER="${PYTHON_INFO#*$'\n'}"
    print_info "PYTHON" \
        "$(format_option "python path" "$PYTHON_EXEC" "版本：$PYTHON_VER")"
fi


# ------------------------------------------------------------
# 命令检查: 缺失的命令一次性列出并退出
# ------------------------------------------------------------
MISSING_COMMANDS=()

for REQUIRED_COMMAND in "${REQUIRED_COMMANDS[@]}"; do
    command -v "$REQUIRED_COMMAND" > /dev/null 2>&1 || MISSING_COMMANDS+=("$REQUIRED_COMMAND")
done

exit_if_missing "缺少以下命令，请先安装:" "${MISSING_COMMANDS[@]}"


# ------------------------------------------------------------
# 参考文献: -bib 指定时直接检查存在性；
# 否则项目目录优先，缺失时回退 dir_pmw_test/ 下的同名文件。
# 回退文件存在则记录警告（信息块末尾统一输出）；两个都不存在时
# 列出两个候选路径并退出。
# 检查顺序与 core/make_word.py 的 check() 一致。
# ------------------------------------------------------------
if [[ "$BIB_FROM_CLI" -eq 1 ]]; then
    if [[ ! -f "$BIBLIOGRAPHY_PATH" ]]; then
        exit_if_missing "缺少以下文件:" \
            "$(display_path "$BIBLIOGRAPHY_PATH")"
    fi
elif [[ ! -f "$BIBLIOGRAPHY_PATH" ]]; then
    if [[ ! -f "$FALLBACK_BIBLIOGRAPHY_PATH" ]]; then
        exit_if_missing \
            "项目目录和 $FALLBACK_BIBLIOGRAPHY_DIR/ 目录下均不存在 $BIBLIOGRAPHY_FILENAME" \
            "$(display_path "$BIBLIOGRAPHY_PATH")" \
            "$(display_path "$FALLBACK_BIBLIOGRAPHY_PATH")"
    fi
    add_warning "项目目录下不存在 $BIBLIOGRAPHY_FILENAME，改用: $FALLBACK_BIBLIOGRAPHY_DIR/$BIBLIOGRAPHY_FILENAME"
    BIBLIOGRAPHY_PATH="$FALLBACK_BIBLIOGRAPHY_PATH"
fi


# ------------------------------------------------------------
# 文件检查: 缺失的文件一次性列出并退出
# 列表与 core/make_word.py 的 check() 完全一致：核心脚本总是要，
# 插件文件只查「启用的插件」（被 config.py 关掉的插件缺文件也不报错）
# ------------------------------------------------------------
REQUIRED_FILES=(
    "$MARKDOWN_PATH"
    "$BIBLIOGRAPHY_PATH"
    "$CSL_STYLE_PATH"
    "$METADATA_PATH"
    "$REFERENCE_DOC_PATH"
    "$SCRIPT_DIR/$RESTORE_SVG_SCRIPT_FILENAME"
    "$SCRIPT_DIR/$HELPER_FILENAME"
)

# add_required_plugin <开关值 0/1> <相对包根的路径>
add_required_plugin() {
    [[ "${1:-1}" == "1" ]] || return 0
    REQUIRED_FILES+=("$SCRIPT_DIR/$2")
}
add_required_plugin "${CFG_PLUGIN_fix_etal:-1}"     "${LUA_FILTER_FILENAMES[0]}"
add_required_plugin "${CFG_PLUGIN_breaks:-1}"       "${LUA_FILTER_FILENAMES[1]}"
add_required_plugin "${CFG_PLUGIN_replace_nbsp:-1}" "${LUA_FILTER_FILENAMES[2]}"
add_required_plugin "${CFG_PLUGIN_svg_cache:-1}"    "$SVG_FILTER_PORTABLE"
add_required_plugin "${CFG_PLUGIN_table_style:-1}"  "$TABLE_STYLE_PLUGIN_FILENAME"
add_required_plugin "${CFG_PLUGIN_symbol_font:-1}"  "$SYMBOL_FONT_PLUGIN_FILENAME"

# Lua 公共模块：只要启用了任一 Lua 插件就需要（与 check() 相同）
if [[ "${CFG_PLUGIN_fix_etal:-1}${CFG_PLUGIN_breaks:-1}${CFG_PLUGIN_replace_nbsp:-1}${CFG_PLUGIN_svg_cache:-1}" == *1* ]]; then
    REQUIRED_FILES+=("$SCRIPT_DIR/$LUA_COMMON_FILENAME")
fi

MISSING_FILES=()

for REQUIRED_FILE in "${REQUIRED_FILES[@]}"; do
    [[ -f "$REQUIRED_FILE" ]] || MISSING_FILES+=("$(display_path "$REQUIRED_FILE")")
done

exit_if_missing "缺少以下文件:" "${MISSING_FILES[@]}"

# 输入行只显示 Markdown 路径，输出由下一行 [OUTPUT] 单独给出
print_info "INPUT" "$(format_option "-input/-i" "$MARKDOWN_PATH")"
print_info "BIB" "$(format_option "-bib" "$BIBLIOGRAPHY_PATH")"
print_info "CSL" "$(format_option "-csl" "$CSL_STYLE_PATH")"
print_info "YAML" "$(format_option "-yaml" "$METADATA_PATH")"
print_info "DOCX" "$(format_option "-docx" "$REFERENCE_DOC_PATH")"

# ------------------------------------------------------------
# SVG 后端: 与 core/helper.py 的 resolve_backend 一致
#   - 指定：必须可用，否则给出与 Python 相同的安装提示；
#   - 未指定：Linux 按 rsvg-convert → resvg，其他系统只有 resvg；
#   - 全部不可用：与 Python 一样只警告，转换阶段再由过滤器报错。
# ------------------------------------------------------------
backend_available() {
    case "$1" in
        rsvg-convert)
            command -v rsvg-convert > /dev/null 2>&1
            ;;
        resvg)
            # 把包目录设为 sys.path 首位，避免当前目录下的同名模块
            # 造成“本脚本认为可用、pmw 认为不可用”的误判。
            command -v python3 > /dev/null 2>&1 \
                && python3 -c '
import sys
sys.path[0] = sys.argv[1]
import resvg_py
' "$SCRIPT_DIR" > /dev/null 2>&1
            ;;
        *)
            return 1
            ;;
    esac
}

# 平台默认顺序与 helper.default_backend_order() 相同
if [[ "$(uname -s)" == "Linux" ]]; then
    BACKEND_ORDER=("rsvg-convert" "resvg")
else
    BACKEND_ORDER=("resvg")
fi

# 两个后端的可用性各探测一次：既用于自动选择，也用于信息块末尾的
# [BACKEND] 行，保证“显示的状态”与“实际选择”来自同一次探测。
declare -A SVG_BACKEND_AVAILABLE=()

for BACKEND_NAME in "rsvg-convert" "resvg"; do
    if backend_available "$BACKEND_NAME"; then
        SVG_BACKEND_AVAILABLE[$BACKEND_NAME]=1
    else
        SVG_BACKEND_AVAILABLE[$BACKEND_NAME]=0
    fi
done

# 可用性文本：1 → 可用，其余 → 不可用
backend_state_text() {
    if [[ "${SVG_BACKEND_AVAILABLE[$1]:-0}" -eq 1 ]]; then
        printf '可用'
    else
        printf '不可用'
    fi
}

SELECTED_SVG_BACKEND=""

if [[ -n "$SVG_OVERRIDE" ]]; then
    if [[ "${SVG_BACKEND_AVAILABLE[$SVG_OVERRIDE]:-0}" -eq 0 ]]; then
        case "$SVG_OVERRIDE" in
            rsvg-convert)
                die "rsvg-convert 不可用（该后端仅 Linux 默认提供）：Linux 用包管理器安装（Arch: pacman -S librsvg，Debian/Ubuntu: apt install librsvg2-bin，Fedora: dnf install librsvg2-tools）；Windows 可用 MSYS2 的 mingw-w64-x86_64-librsvg 提供 rsvg-convert.exe"
                ;;
            resvg)
                die "resvg 不可用：pip install resvg-py（wheel 自带渲染引擎，无需任何系统运行库）"
                ;;
        esac
    fi
    SELECTED_SVG_BACKEND="$SVG_OVERRIDE"
else
    for BACKEND_CANDIDATE in "${BACKEND_ORDER[@]}"; do
        if [[ "${SVG_BACKEND_AVAILABLE[$BACKEND_CANDIDATE]:-0}" -eq 1 ]]; then
            SELECTED_SVG_BACKEND="$BACKEND_CANDIDATE"
            break
        fi
    done
fi

# 第 4 个过滤器：rsvg-convert 且 Linux 工具链齐全时用 plugins/4_svg_cache.lua，
# 否则用跨平台版 plugins/4_svg_cache_portable.lua（经 core/helper.py，结果一致）。
if [[ "$SELECTED_SVG_BACKEND" == "rsvg-convert" ]] \
    && command -v parallel > /dev/null 2>&1 \
    && command -v sha256sum > /dev/null 2>&1 \
    && [[ -f "$SCRIPT_DIR/$SVG_FILTER_LINUX" ]]; then
    SVG_FILTER_FILENAME="$SVG_FILTER_LINUX"
else
    SVG_FILTER_FILENAME="$SVG_FILTER_PORTABLE"
fi

if [[ -z "$SELECTED_SVG_BACKEND" ]]; then
    add_warning "未检测到 SVG→PNG 后端：pip install resvg-py（自带渲染引擎，无需系统运行库）"
else
    if [[ -n "$SVG_OVERRIDE" ]]; then
        SVG_NOTE="-svg 指定"
    else
        SVG_NOTE="自动选择"
    fi
    print_info "SVG" \
        "$(format_option "-svg" "$SELECTED_SVG_BACKEND" "$SVG_NOTE")"
fi

if [[ "$USING_TEST_EXAMPLE" -eq 1 ]]; then
    # “使用包内示例”为 6 个汉字，占 12 个终端显示列；
    # 补 2 个空格凑满 14 列，使冒号与资源选项行的冒号对齐
    add_warning "使用包内示例  : $DEFAULT_MARKDOWN_INPUT"
fi

print_info "OUTPUT" "$(format_option "-output/-o" "$FINAL_DOCX_PATH")"

# 配置文件来源一行：读到哪份 config.py（或「使用内置默认」），与 Python 入口一致
print_info "CONFIG" "$(format_option "config.py" "$CFG_CONFIG_DISPLAY")"

# 所有启动阶段警告统一放在信息块最后
print_warnings

# 警告之后输出插件信息：与 core/make_word.py 的 _print_plugin_info 同格式
# （每个插件一行：`[PLUGIN  ] 短名 : 启用/未启用`，开关取自 config.py）
plugin_state() {
    [[ "${1:-1}" == "1" ]] && printf '启用' || printf '未启用'
}
print_info "PLUGIN" "$(format_option "fix_etal"     "$(plugin_state "${CFG_PLUGIN_fix_etal:-1}")")"
print_info "PLUGIN" "$(format_option "breaks"       "$(plugin_state "${CFG_PLUGIN_breaks:-1}")")"
print_info "PLUGIN" "$(format_option "replace_nbsp" "$(plugin_state "${CFG_PLUGIN_replace_nbsp:-1}")")"
print_info "PLUGIN" "$(format_option "svg_cache"    "$(plugin_state "${CFG_PLUGIN_svg_cache:-1}")")"
print_info "PLUGIN" "$(format_option "table_style"  "$(plugin_state "${CFG_PLUGIN_table_style:-1}")")"
print_info "PLUGIN" "$(format_option "symbol_font"  "$(plugin_state "${CFG_PLUGIN_symbol_font:-1}")")"

# 两个后端的可用性一并列出；rsvg-convert 后固定两个空格，与 Python 入口一致
print_info "BACKEND" \
    "rsvg-convert  : $(backend_state_text rsvg-convert)；resvg : $(backend_state_text resvg)"


# ------------------------------------------------------------
# 运行准备: 环境变量、缓存目录、Lua 过滤器参数
# 环境变量名由 SVG 缓存过滤器读取，不可随意改名。
# ------------------------------------------------------------
export SVG_PROJECT_NAME="$PROJECT_NAME"
export SVG_MD_BASENAME="$MARKDOWN_BASENAME"
export SVG_PYTHON="$(command -v python3)"
export SVG_HELPER="$SCRIPT_DIR/$HELPER_FILENAME"
export SVG_DPI="$CFG_SVG_DPI"
export SVG_JOBS="$CFG_SVG_JOBS"

# 与 core/make_word.py 一样：选定后端才写入 SVG_BACKEND，helper 据此转换
if [[ -n "$SELECTED_SVG_BACKEND" ]]; then
    export SVG_BACKEND="$SELECTED_SVG_BACKEND"
fi

mkdir -p -- "$CACHE_DIR"

# 启用的 Lua 插件依次作为 --lua-filter（4_svg_cache 按后端选定）；
# 使用绝对路径，pandoc 的 "Running filter ..." 行与各插件的
# [FILTER] 脚本路径才会与 pmw 流程完全一致。
LUA_FILTER_ARGS=()
add_lua_filter() {
    [[ "${1:-1}" == "1" ]] || return 0
    LUA_FILTER_ARGS+=("--lua-filter=$SCRIPT_DIR/$2")
}
add_lua_filter "${CFG_PLUGIN_fix_etal:-1}"     "${LUA_FILTER_FILENAMES[0]}"
add_lua_filter "${CFG_PLUGIN_breaks:-1}"       "${LUA_FILTER_FILENAMES[1]}"
add_lua_filter "${CFG_PLUGIN_replace_nbsp:-1}" "${LUA_FILTER_FILENAMES[2]}"
add_lua_filter "${CFG_PLUGIN_svg_cache:-1}"    "$SVG_FILTER_FILENAME"

# Pandoc 在项目目录的父目录中运行，与 core/make_word.py 的 cwd 一致，
# 保证 Lua 过滤器解析“项目名/相对路径”的方式完全相同。
cd -- "$PROJECT_PARENT"


# ------------------------------------------------------------
# 步骤 1: Pandoc 转换 Markdown -> 中间 docx
#   ref.yaml           元数据文件（标题、交叉引用前缀等）
#   --from             启用下标、原始 HTML，并允许转义所有符号
#   --filter           pandoc-crossref 处理图表公式的交叉引用
#   --citeproc         按 CSL 样式处理参考文献
#   --lua-filter       依次执行 plugins/ 下的 1_fix_etal / 2_breaks / 3_replace_nbsp / SVG 缓存
#   --reference-doc    使用 ref.docx 作为 Word 样式模板
# 注意：bash 的续行反斜杠后不能接注释，所以说明统一写在命令上方
# ------------------------------------------------------------
run_pandoc() {
    pandoc \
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
}

# pandoc 与 Lua 过滤器始终输出 UTF-8；非 UTF-8 终端下把 stderr 经 iconv
# 转码后仍写回 stderr（pandoc 的 stdout 不使用：DOCX 由 --output 直写文件）。
# 管道会等待 iconv 退出，PIPESTATUS[0] 保存 pandoc 的真实返回码。
if [[ -n "$ICONV_TARGET" ]]; then
    # iconv -c 丢弃不可转码字符后仍返回 1：临时关闭 errexit/pipefail，
    # 否则整条管道会被判定失败；pandoc 的真实返回码仍从 PIPESTATUS 取。
    set +e
    set +o pipefail
    run_pandoc 2>&1 1> /dev/null | iconv -c -f UTF-8 -t "$ICONV_TARGET" >&2
    PANDOC_STATUS=${PIPESTATUS[0]}
    set -o pipefail
    set -e
else
    set +e
    run_pandoc
    PANDOC_STATUS=$?
    set -e
fi

# 与 core/make_word.py 的 CalledProcessError 处理一致：输出统一的错误行并返回 1
# 中断（Ctrl-C，返回码 130）与 Python 的 KeyboardInterrupt 一致：静默返回 130
if [[ "$PANDOC_STATUS" -eq 130 ]]; then
    exit 130
fi
if [[ "$PANDOC_STATUS" -ne 0 ]]; then
    print_error "pandoc 执行失败（返回码 $PANDOC_STATUS）"
    exit 1
fi

print_separator
print_info "DONE" "pandoc done!"

# ------------------------------------------------------------
# 步骤 2: 根据 manifest 把中间 docx 中的 PNG 还原为 SVG，输出最终 docx
# core/restore_svg.py 只处理 Manifest 中匹配到的 PNG，其余图片保持原样；
# 其输出编码由已导出的 PMW_ENCODING 决定（无需再经 iconv）。
# --no-banner：只关掉子进程的 [ENCODING] 说明行与块尾分隔线；块首分隔线
# 由脚本自己打印（与 pmw 流程的分隔线结构逐行一致）。
# ------------------------------------------------------------
if [[ "${CFG_PLUGIN_svg_cache:-1}" == "1" ]]; then
    python3 "$SCRIPT_DIR/$RESTORE_SVG_SCRIPT_FILENAME" --no-banner \
        "$INTERMEDIATE_DOCX_PATH" \
        "$FINAL_DOCX_PATH" \
        "$SVG_MANIFEST_PATH"
else
    # 与 core/make_word.py 相同的提示（manifest 由 svg_cache 插件生成）
    print_warn "插件 svg_cache 已关闭，跳过步骤 ③ 的恢复 SVG。"
fi

# ------------------------------------------------------------
# 步骤 4: docx 后处理插件（按插件清单顺序依次执行）
#   5_table_style.py  经典三线表（1.5 / 0.75 / 1.5 pt）+ 1.25 倍行距
#   6_symbol_font.py  科学符号字体（Times New Roman + en-US）
# 两者都原地改写最终 docx（先整体读入内存再原子替换）；与 pmw 流程调用的
# 是同一份实现（core/make_word.py 的 _apply_docx_plugins）。
# --no-banner 约定同 core/restore_svg.py（块首分隔线仍由插件自己打印）。
# ------------------------------------------------------------
# 只运行启用的插件；插件自己会读 config.py 取本插件参数（与核心调用同一份实现）
if [[ "${CFG_PLUGIN_table_style:-1}" == "1" ]]; then
    python3 "$SCRIPT_DIR/$TABLE_STYLE_PLUGIN_FILENAME" --no-banner \
        "$FINAL_DOCX_PATH"
fi
if [[ "${CFG_PLUGIN_symbol_font:-1}" == "1" ]]; then
    python3 "$SCRIPT_DIR/$SYMBOL_FONT_PLUGIN_FILENAME" --no-banner \
        "$FINAL_DOCX_PATH"
fi

print_separator
print_info "DONE" "all done!"
print_separator

# 总耗时（与 core/make_word.py 的 [TIME] 行同格式，保留两位小数）
ELAPSED_NS=$(( $(date +%s%N) - START_NS ))
print_info "TIME" "$(awk -v ns="$ELAPSED_NS" 'BEGIN { printf "%.2fs", ns / 1e9 }')"
