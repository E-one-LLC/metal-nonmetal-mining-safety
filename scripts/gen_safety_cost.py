#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
安全生产费用台账生成脚本（Excel）
功能：生成金属非金属矿山安全生产费用（安措费）台账——年度计提计算表 + 使用明细台账，去企业化空白模板。
用法（与其余脚本一致，矿名 + 可选输出目录）：
    python gen_safety_cost.py <矿名> [输出目录]
    python gen_safety_cost.py <矿名> D:/out
可选覆盖（开采方式 / 年度产量(吨) / 提取标准(元/吨)），按顺序放在输出目录之后：
    python gen_safety_cost.py <矿名> [输出目录] [露天/地下] [年产矿石量] [提取标准]
依赖：openpyxl  (pip install openpyxl)
设计依据：财资〔2022〕136号《企业安全生产费用提取和使用管理办法》
"""
import os
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from common import check_dependency, validate_mine_name, ensure_out_dir, error_exit, ok

hdr_font = Font(name="仿宋", size=11, bold=True, color="FFFFFF")
hdr_fill = PatternFill("solid", fgColor="1F4E78")
title_font = Font(name="仿宋", size=14, bold=True)
cell_font = Font(name="仿宋", size=10)
thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
left = Alignment(horizontal="left", vertical="center", wrap_text=True)


def _is_path(s):
    return (
        os.path.sep in s
        or "/" in s
        or "\\" in s
        or s in (".", "..")
        or os.path.isdir(s)
    )


def build(mine_name, out_dir=None, method="地下", annual_tons=None, std=8.0):
    """生成安措费台账 Excel。

    - mine_name:   矿名（必填）
    - out_dir:     输出目录；为 None 时仅返回 wb 不保存
    - method:      开采方式（露天/地下），默认 地下
    - annual_tons: 年度计划产量（吨），None 表示留空由企业填写
    - std:         提取标准（元/吨），默认 8.0（地下非金属矿山，财资〔2022〕136号）
    返回 (out_path 或 wb, total_estimate)；total_estimate 在产量/标准缺失时为 None。
    """
    wb = Workbook()

    # ---- Sheet1 计提计算表 ----
    ws1 = wb.active
    ws1.title = "计提计算表"
    total_estimate = (annual_tons * std) if (annual_tons is not None and std is not None) else None

    ws1["A1"] = f"{mine_name}安全生产费用年度计提计算表"
    ws1["A1"].font = title_font
    ws1.merge_cells("A1:C1")
    ws1["A1"].alignment = center

    # (项目, 内容/说明, 数值列C) ；数值缺失时留空由企业填写
    rows = [
        ("项目", "内容", "数值"),
        ("矿名", mine_name, ""),
        ("矿种 / 开采方式", f"非煤矿山 / {method}", ""),
        ("提取标准（元/吨）", "财资〔2022〕136号规定（地下非金属矿山 8元/吨）", std if std is not None else ""),
        ("年度计划产量（吨）", "按年度生产计划填写", annual_tons if annual_tons is not None else ""),
        ("年度应计提总额（元）", "提取标准 × 年度计划产量", "=C5*C6"),
        ("月均计提额（元）", "年度应计提总额 ÷ 12", "=C7/12"),
        ("1月实际提取（元）", "按月填写", ""),
        ("2月实际提取（元）", "按月填写", ""),
        ("3月实际提取（元）", "按月填写", ""),
        ("4月实际提取（元）", "按月填写", ""),
        ("5月实际提取（元）", "按月填写", ""),
        ("6月实际提取（元）", "按月填写", ""),
        ("7月实际提取（元）", "按月填写", ""),
        ("8月实际提取（元）", "按月填写", ""),
        ("9月实际提取（元）", "按月填写", ""),
        ("10月实际提取（元）", "按月填写", ""),
        ("11月实际提取（元）", "按月填写", ""),
        ("12月实际提取（元）", "按月填写", ""),
        ("年度实际提取合计（元）", "1—12月实际提取汇总", "=SUM(C9:C20)"),
        ("年度实际使用合计（元）", "取自使用明细台账金额列", "=SUM(使用明细台账!E3:E100)"),
        ("年末结余（元）", "年度实际提取合计 − 年度实际使用合计", "=C21-C22"),
        ("编制人 / 审核人 / 日期", "", ""),
    ]
    for i, (a, b, c) in enumerate(rows, start=2):
        is_header = (i == 2)
        ws1.cell(row=i, column=1, value=a).font = hdr_font if is_header else cell_font
        ws1.cell(row=i, column=2, value=b).font = cell_font
        ws1.cell(row=i, column=3, value=c).font = cell_font
        for col in (1, 2, 3):
            cell = ws1.cell(row=i, column=col)
            cell.border = border
            cell.alignment = left if col == 2 else center
            if is_header:
                cell.fill = hdr_fill
    for col, w in [("A", 26), ("B", 34), ("C", 18)]:
        ws1.column_dimensions[col].width = w

    # ---- Sheet2 使用明细台账 ----
    ws2 = wb.create_sheet("使用明细台账")
    cols = [("序号", 6), ("日期", 12), ("使用类别", 22), ("用途说明", 34),
            ("金额(元)", 12), ("凭证号", 14), ("审批人", 10), ("所属项目/系统", 16), ("备注", 14)]
    ws2.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cols))
    t = ws2.cell(row=1, column=1, value=f"{mine_name}安全生产费用使用明细台账")
    t.font = title_font
    t.alignment = center
    ws2.row_dimensions[1].height = 26
    for i, (name, w) in enumerate(cols, start=1):
        cell = ws2.cell(row=2, column=i, value=name)
        cell.font = hdr_font
        cell.fill = hdr_fill
        cell.alignment = center
        cell.border = border
        ws2.column_dimensions[get_column_letter(i)].width = w
    ws2.row_dimensions[2].height = 28
    for r in range(3, 45):
        for i in range(1, len(cols) + 1):
            cell = ws2.cell(row=r, column=i)
            cell.font = cell_font
            cell.border = border
            cell.alignment = left if i in (3, 4) else center
    ws2.freeze_panes = "A3"

    if out_dir is not None:
        os.makedirs(out_dir, exist_ok=True)
        out = os.path.join(out_dir, f"{mine_name}安全生产费用台账.xlsx")
        wb.save(out)
        return out, total_estimate
    return wb, total_estimate


def main():
    check_dependency("openpyxl", "openpyxl")

    raw = sys.argv[1:]
    if raw and raw[0] in ("-h", "--help"):
        print(__doc__)
        return
    debug = "--debug" in raw
    if debug:
        raw = [a for a in raw if a != "--debug"]

    usage = "用法：python gen_safety_cost.py <矿名> [输出目录] [露天/地下] [年产矿石量] [提取标准]"
    if len(raw) < 1:
        error_exit("缺少必填参数：矿名", hint=usage)

    mine_name = validate_mine_name(raw[0])
    args = raw[1:]

    # 第一个额外参数若是路径则视为输出目录，否则默认当前目录并视首参数为 method 覆盖
    if args and _is_path(args[0]):
        out_dir = str(ensure_out_dir(args[0]))
        rest = args[1:]
    else:
        out_dir = str(ensure_out_dir(os.getcwd()))
        rest = args

    method = "地下"
    annual_tons = None
    std = 8.0
    if len(rest) > 0:
        method = rest[0]
    if len(rest) > 1 and rest[1] not in ("", "-"):
        try:
            annual_tons = float(rest[1])
        except ValueError:
            error_exit(f"年产矿石量应为数字，收到：{rest[1]}", hint="示例：python gen_safety_cost.py 示例矿 D:/out 地下 500000")
    if len(rest) > 2 and rest[2] not in ("", "-"):
        try:
            std = float(rest[2])
        except ValueError:
            error_exit(f"提取标准应为数字，收到：{rest[2]}", hint="示例：python gen_safety_cost.py 示例矿 D:/out 地下 500000 8.0")

    try:
        out, total = build(mine_name, out_dir, method, annual_tons, std)
    except Exception as e:  # noqa: BLE001
        if debug:
            raise
        error_exit(
            f"生成失败：{e}",
            hint="可加 --debug 查看完整错误栈；常见原因：参数错误、依赖缺失、磁盘已满、文件被占用。",
        )

    if total is None:
        ok(f"已生成：{out}（年度应计提：产量/标准未填，请在计提计算表填写）")
    else:
        ok(f"已生成：{out}（年度应计提≈{total:,.0f}元）")


if __name__ == "__main__":
    main()
