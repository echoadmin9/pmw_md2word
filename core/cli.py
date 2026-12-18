# -*- coding: utf-8 -*-
"""
core/cli.py —— 命令行：参数解析、错误输出与退出码

入口文件只负责启动（定位解释器、把参数原样转交），命令行逻辑在这里：

  入口（pmw / pmw.bat / make_word.py / __main__.py）
    → core/cli.py（本模块）
    → core/make_word.py（MakeWord：转换流程）
    → plugins/（Lua 过滤器 + docx 后处理插件）

选项（顺序不限，空格分隔取值）：-input/-i、-bib、-csl、-yaml、
-docx、-output/-o、-svg、-encoding。
返回码：0 成功；1 转换/校验失败；130 用户中断（Ctrl-C）。

插件开关与插件参数只在 MakeWord 类上配置（默认全部插件启用、
table_top_border_pt=1.5 / table_header_border_pt=0.75 /
table_bottom_border_pt=1.5 / table_line_spacing=1.25）；命令行入口
使用默认值。
"""

import subprocess
import sys

from .console import print_error, print_error_item
from .make_word import DEFAULT_MARKDOWN_INPUT, MakeWord, MakeWordError


def main(argv=None):
    """CLI 入口：pmw / pmw.bat [选项] [项目目录/文件名.md]；无位置参数时用包内示例。

    选项（顺序不限，空格分隔取值）：-input/-i、-bib、-csl、-yaml、
    -docx、-output/-o、-svg、-encoding。
    返回码：0 成功；1 转换/校验失败；130 用户中断（Ctrl-C）。
    """
    argv = list(sys.argv[1:] if argv is None else argv)

    option_keys = {
        "-input": "input",
        "-i": "input",
        "-bib": "bib",
        "-csl": "csl",
        "-yaml": "yaml",
        "-docx": "docx",
        "-output": "output",
        "-o": "output",
        "-svg": "svg",
        "-encoding": "encoding",
    }

    md_input = None
    overrides = {}

    i = 0
    while i < len(argv):
        arg = argv[i]

        if arg in option_keys:
            if i + 1 >= len(argv) or not argv[i + 1]:
                print_error(f"选项 {arg} 缺少参数值")
                return 1
            key = option_keys[arg]
            if key == "input":
                if md_input is not None:
                    print_error(
                        "输入已指定（位置参数与 -input 不能同时使用）"
                    )
                    return 1
                md_input = argv[i + 1]
            else:
                overrides[key] = argv[i + 1]
            i += 2
        elif arg.startswith("-"):
            print_error(f"未知选项: {arg}")
            return 1
        else:
            if md_input is not None:
                print_error(
                    "参数过多，用法: pmw / pmw.bat / pmw_md2word.sh "
                    "[选项] [项目目录/文件名.md]"
                )
                return 1
            md_input = arg
            i += 1

    if md_input is None:
        md_input = DEFAULT_MARKDOWN_INPUT

    try:
        MakeWord(md_input, **overrides).convert()
    except MakeWordError as exc:
        print_error(str(exc))
        for item in exc.items:
            print_error_item(item)
        return 1
    except subprocess.CalledProcessError as exc:
        print_error(f"pandoc 执行失败（返回码 {exc.returncode}）")
        return 1
    except KeyboardInterrupt:
        return 130
    except Exception as exc:
        print_error(str(exc))
        return 1

    return 0


if __name__ == "__main__":
    sys.exit(main())
