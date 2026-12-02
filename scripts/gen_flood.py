#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
汛期防汛管理台账生成脚本（Excel，多工作表）
功能：生成金属非金属矿山汛期防汛台账包（隐患排查/物资储备/值班值守）。
用法：
    python gen_flood.py <矿名> [输出目录]
    python gen_flood.py <矿名>
依赖：openpyxl  (pip install openpyxl)
设计依据：矿安〔2024〕75、矿安〔2026〕67、渝应急发〔2024〕79
"""
import os
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

hdr_font = Font(name="仿宋", size=11, bold=True, color="FFFFFF")
hdr_fill = PatternFill("solid", fgColor="1F4E78")
title_font = Font(name="仿宋", size=14, bold=True)
cell_font = Font(name="仿宋", size=10)
thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
left = Alignment(horizontal="left", vertical="center", wrap_text=True)


def build_sheet(ws, mine_name, sheet_title, headers, widths, nrows=30, left_cols=()):
    ncol = len(headers)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    c = ws.cell(row=1, column=1, value=f"{mine_name} {sheet_title}")
    c.font = title_font; c.alignment = center
    ws.row_dimensions[1].height = 26
    for i, (name, w) in enumerate(zip(headers, widths), start=1):
        cell = ws.cell(row=2, column=i, value=name)
        cell.font = hdr_font; cell.fill = hdr_fill; cell.alignment = center; cell.border = border
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[2].height = 28
    for r in range(3, 3 + nrows):
        for i in range(1, ncol + 1):
            cell = ws.cell(row=r, column=i)
            cell.font = cell_font; cell.border = border
            cell.alignment = left if i in left_cols else center
    ws.freeze_panes = "A3"


def build(mine_name, out_dir):
    wb = Workbook()
    ws1 = wb.active
    ws1.title = "防汛隐患排查台账"
    build_sheet(ws1, mine_name, "汛期防汛隐患排查台账",
                ["序号", "排查日期", "排查类别", "隐患描述", "位置", "等级", "整改措施", "责任人", "完成期限", "整改状态", "验证"],
                [6, 12, 16, 28, 16, 8, 28, 10, 14, 12, 10], left_cols=(4, 5, 7))

    ws2 = wb.create_sheet("防汛物资储备台账")
    build_sheet(ws2, mine_name, "防汛物资储备台账",
                ["序号", "物资名称", "规格型号", "数量", "单位", "存放地点", "保管人", "有效期/状态", "备注"],
                [6, 18, 14, 8, 8, 18, 10, 16, 14], left_cols=(2, 6, 9))

    ws3 = wb.create_sheet("汛期值班值守表")
    build_sheet(ws3, mine_name, "汛期值班值守表",
                ["日期", "带班领导", "值班人员", "调度室电话", "气象预警等级", "是否撤人", "备注"],
                [14, 12, 12, 16, 14, 12, 18], left_cols=(7,), nrows=40)

    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, f"{mine_name}汛期防汛管理台账.xlsx")
    wb.save(out)
    return out


from common import run_cli


def main():
    run_cli(build, dependency="openpyxl", dependency_pip="openpyxl")


if __name__ == "__main__":
    main()
