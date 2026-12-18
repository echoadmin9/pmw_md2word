# -*- coding: utf-8 -*-
"""
core/config.py —— 可选配置文件 config.py 的读取、合并与校验

配置文件位置与优先级（逐项覆盖，只写要改的项即可）：

  1. 项目目录（输入 md 所在目录）的 config.py   ← 优先
  2. 包根（与 pmw 同级）的 config.py            ← 包自带默认配置
  3. 两处都没有                                ← 使用内置默认值（照常运行，不报错）

命令行选项与 MakeWord 构造参数仍然优先于 config.py。

config.py 只认下面这几个全大写常量（其余全大写名 → WARNING，小写名忽略）：

  PLUGINS      插件开关：{短名: True/False}，或 [短名, ...] 只启用列出的
  TABLE_STYLE  5_table_style 的参数：
                 top_border_pt / header_border_pt / bottom_border_pt（pt，>= 0）
                 line_spacing（倍数，> 0）
  SYMBOL_FONT  6_symbol_font 的参数：
                 font（西文字体）、lang（校对语言）
                 extra_symbols（追加到内置清单的符号）
                 symbols（给了就完全替换内置清单）
  SVG_DPI      SVG→PNG 分辨率（正整数，默认 300）
  SVG_JOBS     SVG 并行转换线程数（正整数，默认 256）

对外接口：
  load(project_dir, root=None) -> Settings   读两层 config.py 并合并、校验
  shell_lines(settings) -> [str]             给 pmw_md2word.sh 用的 KEY=值 行
  python core/config.py [项目目录]           打印上面这些行（出错时原因写 stderr 并返回 1）

同一份文件只读一次：md 恰好放在包根目录里时，「项目目录的 config.py」
与「包根的 config.py」其实是同一个文件，按包根那份处理。

[CONFIG] 日志行的显示文本（Settings.display）：
  项目 config.py 生效 → 该文件的绝对路径
  只有包根 config.py  → "<包目录名>/config.py"
  两处都没有          → "使用内置默认"
"""

from __future__ import annotations

import argparse
import importlib.util
import shlex
import sys
from dataclasses import dataclass, field
from pathlib import Path

# 包根目录（core/ 的上一级）：包根 config.py 与相对显示都以它为准
ROOT = Path(__file__).resolve().parent.parent


def _plugin_registry():
    """取插件注册表（plugins/__init__.py）。

    正常导入（作为包内模块）走相对导入；以脚本方式运行（pmw_md2word.sh 调
    core/config.py 时没有包上下文）则按文件路径加载同一份文件。
    """
    try:
        from .. import plugins as registry
        return registry
    except ImportError:
        spec = importlib.util.spec_from_file_location(
            "_pmw_plugins", ROOT / "plugins" / "__init__.py"
        )
        module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)
        return module


# 插件短名取自注册表（唯一数据源，不在这里重复维护一份）
PLUGIN_NAMES = tuple(_plugin_registry().PLUGIN_NAMES)

# 内置默认值（与各插件文件里的默认参数一致；tests/config_selftest 有断言）
DEFAULT_SVG_DPI = 300
DEFAULT_SVG_JOBS = 256

# config.py 认的顶层常量名
KNOWN_KEYS = ("PLUGINS", "TABLE_STYLE", "SYMBOL_FONT", "SVG_DPI", "SVG_JOBS")

# 两个插件参数块里认的键
TABLE_KEYS = ("top_border_pt", "header_border_pt", "bottom_border_pt", "line_spacing")
TABLE_PT_KEYS = ("top_border_pt", "header_border_pt", "bottom_border_pt")
SYMBOL_KEYS = ("font", "lang", "extra_symbols", "symbols")


class ConfigError(Exception):
    """config.py 读取 / 校验失败（消息里带着文件名与出错的项）。"""


# ============================================================
# 结果对象
# ============================================================

@dataclass
class Settings:
    """合并后的配置结果。"""

    display: str = "使用内置默认"        # [CONFIG] 行冒号后的文本
    warnings: list = field(default_factory=list)   # 未知项等提醒（[WARNING] 行）
    plugins: dict = field(default_factory=dict)    # {短名: 是否启用}
    table_style: dict = field(default_factory=dict)  # 只含 config 里写了的项
    symbol_font: dict = field(default_factory=dict)  # 只含 config 里写了的项
    svg_dpi: int = DEFAULT_SVG_DPI
    svg_jobs: int = DEFAULT_SVG_JOBS

    def plugin_overrides(self):
        """{插件短名: {插件关键字参数: 值}}（只含 config 里显式写了的项）。"""
        overrides = {}
        if self.table_style:
            overrides["table_style"] = dict(self.table_style)
        if self.symbol_font:
            overrides["symbol_font"] = dict(self.symbol_font)
        return overrides


# ============================================================
# 小工具：显示名与数值校验
# ============================================================

def _label(path, root):
    """报错/提醒里的文件称呼：包根那份用「包目录名/config.py」，其余用绝对路径。"""
    path = Path(path)
    if path == Path(root) / "config.py":
        return f"{Path(root).name}/config.py"
    try:
        return str(path.resolve())
    except OSError:
        return str(path)


def _is_number(value):
    """数值判定（排除 bool，因为 True 也是 int）。"""
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def _error(label, detail):
    """统一的报错文本：`config.py 配置错误: <文件>: <原因>`。"""
    return ConfigError(f"config.py 配置错误: {label}: {detail}")


def _positive_int(value, key, path, root):
    """校验正整数（SVG_DPI / SVG_JOBS）。"""
    if not isinstance(value, int) or isinstance(value, bool) or value <= 0:
        raise _error(_label(path, root), f"{key} 必须为正整数: {value!r}")
    return value


def _symbol_chars(value, key, path, root):
    """校验符号清单：None，或由单个字符组成的列表/元组。"""
    label = _label(path, root)
    if value is None:
        return None
    if isinstance(value, str) or not isinstance(value, (list, tuple)):
        raise _error(label, f"{key} 必须是单字符字符串的列表: {value!r}")
    for item in value:
        if not isinstance(item, str) or len(item) != 1:
            raise _error(label, f"{key} 里有非单字符项: {item!r}")
    return list(value)


# ============================================================
# 读取单个 config.py
# ============================================================

def _read_config(path):
    """按文件路径读取一个 config.py，返回其中的全大写常量 {名: 值}。

    用 importlib 按路径加载（不依赖 sys.path，也不受同名模块干扰）；
    只收全大写名，文件里的普通变量、函数等一律忽略。
    """
    module_name = "_pmw_config_" + format(abs(hash(str(path))), "x")
    spec = importlib.util.spec_from_file_location(module_name, path)
    module = importlib.util.module_from_spec(spec)
    try:
        spec.loader.exec_module(module)
    except Exception as exc:   # 语法错误 / 运行期异常
        raise _error(str(path), str(exc))
    return {key: value for key, value in vars(module).items() if key.isupper()}


# ============================================================
# 各自配置块的校验与合并
# ============================================================

def _apply_plugins(enabled, spec, path, root):
    """应用一层 PLUGINS：dict 逐项改，list 只启用列出的（其余关闭）。"""
    label = _label(path, root)
    if isinstance(spec, str):
        spec = [spec]

    if isinstance(spec, dict):
        names = list(spec)
    elif isinstance(spec, (list, tuple, set)):
        names = list(spec)
    else:
        raise _error(
            label,
            f"PLUGINS 必须是 {{插件名: True/False}} 或插件名列表: {spec!r}",
        )

    for name in names:
        if name not in enabled:
            raise _error(
                label,
                f"未知插件 {name!r}（可选: {' / '.join(PLUGIN_NAMES)}）",
            )

    if isinstance(spec, dict):
        for name, flag in spec.items():
            enabled[name] = bool(flag)
        return enabled
    chosen = set(spec)
    return {name: name in chosen for name in PLUGIN_NAMES}


def _check_table(spec, path, root, warnings):
    """校验 TABLE_STYLE 并返回只含写了的键的 dict（未知键 → 提醒）。"""
    label = _label(path, root)
    if not isinstance(spec, dict):
        raise _error(label, f"TABLE_STYLE 必须是字典: {spec!r}")

    checked = {}
    for key, value in spec.items():
        if key not in TABLE_KEYS:
            warnings.append(f"未知配置项: TABLE_STYLE.{key}（来自 {label}）")
            continue
        if not _is_number(value):
            raise _error(label, f"TABLE_STYLE.{key} 必须是数字: {value!r}")
        if key in TABLE_PT_KEYS:
            if value < 0:      # 边框粗细：非负 pt（0 = 不画）
                raise _error(
                    label, f"TABLE_STYLE.{key} 必须为非负数（pt）: {value!r}"
                )
        elif value <= 0:       # line_spacing：正数倍
            raise _error(
                label, f"TABLE_STYLE.line_spacing 必须为正数（倍数）: {value!r}"
            )
        checked[key] = float(value)
    return checked


def _check_symbol(spec, path, root, warnings):
    """校验 SYMBOL_FONT 并返回只含写了的键的 dict（未知键 → 提醒）。"""
    label = _label(path, root)
    if not isinstance(spec, dict):
        raise _error(label, f"SYMBOL_FONT 必须是字典: {spec!r}")

    checked = {}
    for key, value in spec.items():
        if key not in SYMBOL_KEYS:
            warnings.append(f"未知配置项: SYMBOL_FONT.{key}（来自 {label}）")
            continue
        if key in ("font", "lang"):
            if not isinstance(value, str) or not value.strip():
                raise _error(
                    label, f"SYMBOL_FONT.{key} 必须为非空字符串: {value!r}"
                )
            checked[key] = value
        else:   # extra_symbols / symbols
            checked[key] = _symbol_chars(value, f"SYMBOL_FONT.{key}", path, root)
    return checked


# ============================================================
# 对外接口
# ============================================================

def load(project_dir, root=None):
    """读取并合并 config.py，返回 Settings。

    project_dir：输入 md 所在的项目目录（会找该目录下的 config.py）。
    root：包根（默认 ROOT；测试时可指向临时目录）。
    """
    root = Path(root) if root is not None else ROOT
    package_cfg = root / "config.py"
    project_cfg = Path(project_dir) / "config.py"

    # 读哪些文件：包根 → 项目目录；同一个文件只读一次
    #（md 就放在包根目录里时，两者其实是同一份）
    layers = []
    seen = set()
    for path in (package_cfg, project_cfg):
        if not path.is_file():
            continue
        resolved = path.resolve()
        if resolved in seen:
            continue
        seen.add(resolved)
        layers.append((path, _read_config(path)))

    project_layer = (
        project_cfg.is_file()
        and project_cfg.resolve() != package_cfg.resolve()
    )

    warnings = []
    enabled = {name: True for name in PLUGIN_NAMES}
    table_style = {}
    symbol_font = {}
    svg_dpi = DEFAULT_SVG_DPI
    svg_jobs = DEFAULT_SVG_JOBS

    for path, values in layers:
        label = _label(path, root)
        for key in values:
            if key not in KNOWN_KEYS:
                warnings.append(f"未知配置项: {key}（来自 {label}）")

        if "PLUGINS" in values:
            enabled = _apply_plugins(enabled, values["PLUGINS"], path, root)
        if "TABLE_STYLE" in values:
            table_style.update(
                _check_table(values["TABLE_STYLE"], path, root, warnings)
            )
        if "SYMBOL_FONT" in values:
            symbol_font.update(
                _check_symbol(values["SYMBOL_FONT"], path, root, warnings)
            )
        if "SVG_DPI" in values:
            svg_dpi = _positive_int(values["SVG_DPI"], "SVG_DPI", path, root)
        if "SVG_JOBS" in values:
            svg_jobs = _positive_int(values["SVG_JOBS"], "SVG_JOBS", path, root)

    # [CONFIG] 行的显示文本：项目 > 包根 > 内置默认
    if project_layer:
        display = str(project_cfg.resolve())
    elif package_cfg.is_file():
        display = f"{root.name}/config.py"
    else:
        display = "使用内置默认"

    return Settings(
        display=display,
        warnings=warnings,
        plugins=enabled,
        table_style=table_style,
        symbol_font=symbol_font,
        svg_dpi=svg_dpi,
        svg_jobs=svg_jobs,
    )


def shell_lines(settings):
    """把 Settings 变成可被 bash `eval` 的 KEY=值 行（给 pmw_md2word.sh 用）。"""
    lines = [
        f"CFG_CONFIG_DISPLAY={shlex.quote(settings.display)}",
        f"CFG_SVG_DPI={settings.svg_dpi}",
        f"CFG_SVG_JOBS={settings.svg_jobs}",
    ]
    for name in PLUGIN_NAMES:
        flag = "1" if settings.plugins.get(name, True) else "0"
        lines.append(f"CFG_PLUGIN_{name}={flag}")

    # 配置提醒交给 shell 放进它的警告队列（与 Python 入口在同一位置打印）
    if settings.warnings:
        quoted = " ".join(shlex.quote(w) for w in settings.warnings)
        lines.append(f"CFG_WARNINGS=({quoted})")
    else:
        lines.append("CFG_WARNINGS=()")
    return lines


def main(argv=None):
    """命令行入口（pmw_md2word.sh 调用）：打印 shell 可 eval 的 KEY=值 行。

    出错时把原因（不带 [ERROR] 前缀）写到 stderr 并返回 1，
    由调用方按自己的日志格式输出。
    """
    parser = argparse.ArgumentParser(
        description="读取 config.py，输出 shell 变量（供 pmw_md2word.sh 用）"
    )
    parser.add_argument(
        "project_dir", nargs="?", default=None,
        help="项目目录（输入 md 所在目录；默认当前目录）",
    )
    args = parser.parse_args(argv)

    project_dir = Path(args.project_dir).resolve() if args.project_dir else Path.cwd()
    try:
        settings = load(project_dir)
    except ConfigError as exc:
        print(str(exc), file=sys.stderr)
        return 1

    print("\n".join(shell_lines(settings)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
