#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
本技能生成脚本自检工具（第三层：运行稳定性保障）。
对全部 gen_*.py / init_regulation_library.py 做：
  1) 正常生成：用占位矿名生成到临时目录，校验退出码 0 且产出文件
  2) 边界用例：空矿名 / 含非法字符矿名 —— 必须"优雅报错"（退出码≠0 且不抛 Traceback）
  3) --help：打印用法且不崩溃
用法：
    python test_all.py            # 完整自检
    python test_all.py --quiet    # 仅输出失败项
依赖：openpyxl / python-docx（与生成脚本一致）
"""
import subprocess
import sys
import tempfile
import shutil
from pathlib import Path

HERE = Path(__file__).resolve().parent
PY = sys.executable
QUIET = "--quiet" in sys.argv

MINE = "测试矿"
MINE_ILLEGAL = '测试/矿'
MINE_EMPTY = ""
SKIP = {"common.py", "test_all.py"}


def run(script, *args, timeout=40):
    try:
        r = subprocess.run(
            [PY, str(script), *args],
            capture_output=True, text=True, timeout=timeout, cwd=str(HERE),
        )
        return r.returncode, r.stdout, r.stderr
    except subprocess.TimeoutExpired:
        return -1, "", "timeout"


def has_traceback(out, err):
    return "Traceback" in out or "Traceback" in err


def test_normal():
    fails = []
    for p in sorted(HERE.glob("gen_*.py")):
        if p.name in SKIP:
            continue
        tmp = Path(tempfile.mkdtemp(prefix="skilltest_"))
        try:
            code, out, err = run(p, MINE, str(tmp))
            produced = any(tmp.iterdir())
            ok = (code == 0) and produced and not has_traceback(out, err)
            detail = ""
            if not ok:
                detail = (err.strip() or out.strip())[-240:]
            if not QUIET or not ok:
                print(f"  [{'✓' if ok else '✗'}] 正常生成 {p.name}  exit={code} 产出={'有' if produced else '无'}")
            if not ok:
                fails.append((p.name, "normal", detail))
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
    return fails


def test_boundary():
    fails = []
    for p in sorted(HERE.glob("gen_*.py")):
        if p.name in SKIP:
            continue
        # 空矿名
        code, out, err = run(p, MINE_EMPTY)
        graceful = (code != 0) and not has_traceback(out, err)
        if not QUIET or not graceful:
            print(f"  [{'✓' if graceful else '✗'}] 空矿名 {p.name}  exit={code} 优雅={'是' if graceful else '否'}")
        if not graceful:
            fails.append((p.name, "empty-name", (err.strip() or out.strip())[-200:]))
        # 非法字符矿名
        code, out, err = run(p, MINE_ILLEGAL)
        graceful = (code != 0) and not has_traceback(out, err)
        if not QUIET or not graceful:
            print(f"  [{'✓' if graceful else '✗'}] 非法字符矿名 {p.name}  exit={code} 优雅={'是' if graceful else '否'}")
        if not graceful:
            fails.append((p.name, "illegal-char", (err.strip() or out.strip())[-200:]))
    return fails


def test_help():
    fails = []
    for p in sorted(HERE.glob("gen_*.py")):
        if p.name in SKIP:
            continue
        code, out, err = run(p, "--help")
        ok = (code == 0) and not has_traceback(out, err)
        if not QUIET or not ok:
            print(f"  [{'✓' if ok else '✗'}] --help {p.name}  exit={code}")
        if not ok:
            fails.append((p.name, "--help", (err.strip() or out.strip())[-200:]))
    return fails


def test_init():
    fails = []
    p = HERE / "init_regulation_library.py"
    if not p.exists():
        return fails
    tmp = Path(tempfile.mkdtemp(prefix="libtest_"))
    try:
        code, out, err = run(p, str(tmp))
        ok = (code == 0) and (tmp / "矿山文件库").exists() and not has_traceback(out, err)
        if not QUIET or not ok:
            print(f"  [{'✓' if ok else '✗'}] init_regulation_library  exit={code}")
        if not ok:
            fails.append(("init_regulation_library.py", "normal", (err.strip() or out.strip())[-200:]))
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    return fails


def main():
    print("=" * 56)
    print("金属非金属矿山安全管理技能 · 生成脚本自检")
    print("=" * 56)
    print("【1/4】正常生成（占位矿名 → 临时目录）")
    f1 = test_normal()
    print("【2/4】边界用例（空矿名 / 非法字符矿名）")
    f2 = test_boundary()
    print("【3/4】--help 用法输出")
    f3 = test_help()
    print("【4/4】法规库目录初始化")
    f4 = test_init()

    all_fail = f1 + f2 + f3 + f4
    print("=" * 56)
    if not all_fail:
        print(f"✅ 全部通过：正常 {'OK' if not f1 else 'FAIL'} / 边界 {'OK' if not f2 else 'FAIL'} / help {'OK' if not f3 else 'FAIL'} / init {'OK' if not f4 else 'FAIL'}")
        print("自检结论：无崩溃、报错均友好。")
        sys.exit(0)
    else:
        print(f"❌ 失败 {len(all_fail)} 项：")
        for name, case, detail in all_fail:
            print(f"  - {name} [{case}] {detail}")
        sys.exit(1)


if __name__ == "__main__":
    main()
