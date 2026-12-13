@echo off
rem ============================================================
rem pmw.bat —— Markdown -> Word (Windows)
rem
rem 将本脚本所在目录加入 PATH 后即可使用:
rem   set PATH=<包目录>;%PATH%
rem   pmw [项目目录/文件名.md]
rem
rem 与 pip install 生成的 pmw 命令行为一致（均调用 make_word.py）。
rem ============================================================

rem 重定向/管道下避免中文输出乱码或编码错误
set PYTHONIOENCODING=utf-8

rem %~dp0 = 本脚本所在目录（含末尾反斜杠）；
rem %*    = 全部命令行参数原样透传；
rem exit /b %ERRORLEVEL% 把 python 的退出码返回给调用方
python "%~dp0make_word.py" %*

exit /b %ERRORLEVEL%
