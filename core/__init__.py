# -*- coding: utf-8 -*-
"""
core —— pmw_md2word 的核心包（不含命令行入口）

  core.cli          命令行逻辑：参数解析、错误输出、退出码（由入口文件调用）
  core.make_word    MakeWord：Markdown → Word 转换流程（步骤 ①②③ 的编排）
  core.console      包装层终端输出（信息行 / 警告 / 错误 / 分割线）
  core.helper       核心与插件共用的辅助层（编码协商 / 选项行 / 日志 / 后端探测）
  core.restore_svg  步骤 ②：按 manifest 把中间 docx 的 PNG 还原为 SVG

这里刻意不预导入任何子模块：core.helper 会被插件（plugins/docx_common.py）
在核心初始化过程中引用，若在此预导入 core.make_word 会形成循环导入。
"""
