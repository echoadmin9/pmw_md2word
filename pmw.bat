@echo off
rem ============================================================
rem pmw.bat - Markdown -> Word (Windows)
rem
rem Add this directory to PATH, then run:
rem   set PATH=<package dir>;%PATH%
rem   pmw.bat [project dir / file.md]
rem
rem This wrapper is an entry only: it launches the package entry
rem make_word.py -> core/cli.py -> core/make_word.py -> plugins/.
rem Same behavior as the pip-installed entry point (same core).
rem
rem Output encoding is negotiated by core/make_word.py / core/helper.py:
rem   real console (cmd / PowerShell)        -> UTF-8 + codepage 65001
rem   Git Bash / MSYS2 / VS Code terminal    -> UTF-8 + codepage 65001
rem   MobaXterm / Cygwin pty, pipes, files   -> system ANSI codepage (GBK)
rem Do NOT add "chcp 65001" or PYTHONIOENCODING here: forcing UTF-8
rem is exactly what garbles MobaXterm / Cygwin pseudo terminals.
rem Override per run with:  pmw.bat -encoding utf-8   (or set PMW_ENCODING=utf-8)
rem
rem NOTE: keep everything above the python call ASCII-only.
rem cmd.exe reads the first block of this file with the system
rem codepage (GBK on Chinese Windows), so non-ASCII bytes there
rem get misdecoded and may even be executed as commands.
rem Chinese comments live at the bottom, after the last
rem "exit /b", where they are never read.
rem ============================================================

rem Use "python" when it works; fall back to the "py -3" launcher
rem when python is missing or is the Microsoft Store placeholder
rem (which exits non-zero instead of running Python).
where python >nul 2>nul
if errorlevel 1 goto try_py

python -c "import sys" >nul 2>nul
if errorlevel 1 goto try_py

rem %~dp0 = directory of this script (with trailing backslash)
rem %*    = all command-line arguments passed through unchanged
python "%~dp0make_word.py" %*
exit /b %ERRORLEVEL%

:try_py
py -3 "%~dp0make_word.py" %*
exit /b %ERRORLEVEL%

rem ============================================================
rem 中文说明（位于 exit /b 之后，cmd 不会读取，仅作文档）：
rem
rem pmw.bat —— Markdown -> Word (Windows)
rem
rem 将本脚本所在目录加入 PATH 后即可使用:
rem   set PATH=<包目录>;%PATH%
rem   pmw.bat [项目目录/文件名.md]
rem
rem 本文件只是入口：启动包内入口脚本 make_word.py，再交由核心
rem core/cli.py → core/make_word.py → 插件 plugins/
rem （1..4_*.lua、5_table_style.py、6_symbol_font.py）。
rem 与 pip install 生成的入口行为一致（同一条链路）。
rem
rem 输出编码由 core/make_word.py / core/helper.py 自动协商：
rem   cmd / PowerShell 等真实控制台           → UTF-8，代码页切 65001
rem   Git Bash / MSYS2 / VS Code 终端         → UTF-8，代码页切 65001
rem   MobaXterm / Cygwin 伪终端、管道、重定向 → 系统代码页（中文为 GBK）
rem 本文件不再设置 chcp 65001 / PYTHONIOENCODING——强行 UTF-8 正是
rem MobaXterm / Cygwin 伪终端乱码的原因。需要强制时用:
rem   pmw.bat -encoding utf-8（单次）或 set PMW_ENCODING=utf-8（当前窗口）
rem
rem 解释器优先用 python；缺失或为 Microsoft Store 占位符（运行即
rem 非零退出）时回退到 py -3 启动器。
rem
rem 注意：python 调用之前的文本必须为纯 ASCII——cmd 在读取首个
rem 数据块时按系统代码页（中文 Windows 为 GBK）解释，该区域出现
rem UTF-8 中文会乱码甚至被拆成命令执行。
rem 本文件必须保存为 UTF-8 无 BOM、CRLF 换行。
rem ============================================================
