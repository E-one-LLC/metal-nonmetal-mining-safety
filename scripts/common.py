#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
通用 CLI 工具模块（metal-nonmetal-mining-safety 技能）
为所有 gen_*.py 生成脚本提供统一的：
  · 分级日志（info / ok / warn）
  · 友好报错并退出（error_exit，附"建议"指引）
  · 矿名校验（validate_mine_name：空/过长/Windows 非法字符）
  · 输出目录预检（ensure_out_dir：自动创建 + 可写校验）
  · 文件名安全清洗（safe_filepath）
  · 第三方依赖检查（check_dependency：缺失时提示 pip install）
  · 统一 CLI 入口（run_cli：版本检查 / 依赖检查 / -h --help / --debug / 参数校验 / try-except 兜底）

用法：在脚本的 main() 中调用
    from common import run_cli
    def main():
        run_cli(build, dependency="openpyxl")
或含额外位置参数时：
    run_cli(build, dependency="openpyxl", parse_extra=_parse, extra_hint="[露天/地下] [年产矿石量] [提取标准]")
"""
import os
import sys
from pathlib import Path

# Windows 文件名非法字符
ILLEGAL_CHARS = set('\\/:*?"<>|')


# ---------- 分级日志 ----------
def info(msg):
    print(f"[ℹ] {msg}")


def ok(msg):
    print(f"[✓] {msg}")


def warn(msg):
    print(f"[!] {msg}")


def error_exit(msg, hint=None, code=1):
    """以友好方式报错并退出；hint 给出下一步可执行建议。"""
    print(f"[✗] {msg}", file=sys.stderr)
    if hint:
        print(f"    建议：{hint}", file=sys.stderr)
    sys.exit(code)


# ---------- 校验 ----------
def validate_mine_name(name):
    """校验矿名，返回清洗后的矿名；不合法直接报错退出。"""
    if name is None:
        error_exit(
            "缺少必填参数：矿名。",
            hint="命令第一个参数为矿名，例如：python gen_x.py 示例矿",
        )
    name = str(name).strip()
    if not name:
        error_exit(
            "矿名不能为空。",
            hint="请在命令第一个参数填写矿名，例如：python gen_x.py 示例矿",
        )
    if len(name) > 60:
        error_exit(
            f"矿名过长（{len(name)} 字，上限 60 字）。",
            hint="请使用简洁矿名，如：示例矿",
        )
    bad = sorted(ILLEGAL_CHARS & set(name))
    if bad:
        error_exit(
            f"矿名包含 Windows 文件名非法字符：{''.join(bad)}。",
            hint="文件名不支持这些字符，请移除后重试。",
        )
    return name


def ensure_out_dir(out_dir):
    """创建（如不存在）并校验可写，返回绝对路径 Path；失败则友好报错退出。"""
    try:
        d = Path(out_dir).expanduser().resolve()
    except Exception as e:  # noqa: BLE001
        error_exit(
            f"输出目录路径无效：{out_dir}（{e}）",
            hint="请检查路径是否包含非法字符或过长的嵌套层级。",
        )
    try:
        d.mkdir(parents=True, exist_ok=True)
    except PermissionError:
        error_exit(
            f"无权限创建输出目录：{d}",
            hint="请更换为有权限的目录，例如 D:/out。",
        )
    except OSError as e:
        error_exit(
            f"无法创建输出目录：{d}（{e}）",
            hint="路径可能过长或包含非法字符；Windows 建议总长度 < 260。",
        )
    if not os.access(d, os.W_OK):
        error_exit(
            f"输出目录不可写：{d}",
            hint="请更换为可写目录，例如 D:/out。",
        )
    return d


def safe_filepath(out_dir, filename):
    """对文件名做安全清洗，返回 Path（避免矿名中的非法字符破坏保存）。"""
    clean = "".join(c if c not in ILLEGAL_CHARS else "_" for c in str(filename))
    return Path(out_dir) / clean


# ---------- 依赖检查 ----------
def check_dependency(import_name, pip_name):
    """检查第三方库是否可导入；缺失时提示 pip install 并退出。"""
    try:
        __import__(import_name)
    except ImportError:
        error_exit(
            f"缺少依赖库：{import_name}",
            hint=f"请先安装：pip install {pip_name}",
        )
    except Exception as e:  # noqa: BLE001
        error_exit(
            f"依赖库 {import_name} 加载异常：{e}",
            hint=f"请重新安装：pip install {pip_name}",
        )


# ---------- 通用入口 ----------
def run_cli(build_func, *, dependency=None, dependency_pip=None,
            parse_extra=None, extra_hint=""):
    """
    统一 CLI 入口。

    build_func(mine_name, out_dir) -> 输出路径(字符串) 或 (路径, 附加信息字符串)
    dependency / dependency_pip : 需检查的第三方库导入名与 pip 包名
                                   （如 openpyxl / python-docx 的导入名 'docx'）
    parse_extra                  : 可选回调 parse(args)->tuple，解析 build_func 的额外位置参数
    extra_hint                   : 额外参数的用法提示（用于 -h 展示）

    支持：
      -h / --help  打印脚本模块 docstring 作为用法说明
      --debug      生成异常时打印完整堆栈（便于远程排障）
    """
    raw = sys.argv[1:]

    if raw and raw[0] in ("-h", "--help"):
        _print_help()
        return None

    if sys.version_info < (3, 8):
        error_exit(
            f"需要 Python 3.8 及以上，当前为 {sys.version.split()[0]}",
            hint="请升级 Python 后重试。",
        )

    if dependency:
        check_dependency(dependency, dependency_pip or dependency)

    debug = "--debug" in raw
    if debug:
        raw = [a for a in raw if a != "--debug"]

    usage = f"用法：python {Path(sys.argv[0]).name} <矿名> [输出目录]{(' ' + extra_hint) if extra_hint else ''}"

    if len(raw) < 1:
        error_exit("缺少必填参数：矿名", hint=usage)

    mine_name = validate_mine_name(raw[0])
    out_dir = ensure_out_dir(raw[1]) if len(raw) > 1 else ensure_out_dir(os.getcwd())

    try:
        if parse_extra:
            extras = parse_extra(raw[2:])
            result = build_func(mine_name, out_dir, *extras)
        else:
            result = build_func(mine_name, out_dir)
    except Exception as e:  # noqa: BLE001
        if debug:
            raise
        error_exit(
            f"生成失败：{e}",
            hint="可加 --debug 查看完整错误栈；常见原因：参数错误、依赖缺失、磁盘已满、目标文件被占用。",
        )

    if isinstance(result, tuple):
        out_path, extra_info = result[0], result[1]
    else:
        out_path, extra_info = result, None

    if extra_info is not None:
        ok(f"已生成：{out_path}（{extra_info}）")
    else:
        ok(f"已生成：{out_path}")
    return out_path


def _print_help():
    mod = sys.modules.get("__main__")
    doc = (getattr(mod, "__doc__", "") or "").strip()
    print(doc if doc else f"用法：python {Path(sys.argv[0]).name} <矿名> [输出目录]")
