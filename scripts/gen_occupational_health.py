#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
职业卫生管理台账生成脚本（Excel）
功能：生成职业病危害因素检测台账 + 职业健康监护档案，去企业化空白模板。
用法：
    python gen_occupational_health.py <矿名> [输出目录]
    python gen_occupational_health.py <矿名>
依赖：openpyxl  (pip install openpyxl)
设计依据：职业病防治法、工作场所职业卫生管理规定、DB37/T 4407-2021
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


def build_sheet(ws, title, cols, rows=30, left_cols=()):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cols))
    c = ws.cell(row=1, column=1, value=title); c.font = title_font
    c.alignment = center
    ws.row_dimensions[1].height = 26
    for i, (name, w) in enumerate(cols, start=1):
        cell = ws.cell(row=2, column=i, value=name)
        cell.font = hdr_font; cell.fill = hdr_fill; cell.alignment = center; cell.border = border
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[2].height = 28
    for r in range(3, 3 + rows):
        for i in range(1, len(cols) + 1):
            cell = ws.cell(row=r, column=i)
            cell.font = cell_font; cell.border = border
            cell.alignment = left if i in left_cols else center
    ws.freeze_panes = "A3"


def build(mine_name, out_dir):
    wb = Workbook()
    ws1 = wb.active; ws1.title = "危害因素检测台账"
    build_sheet(ws1, f"{mine_name}职业病危害因素检测台账",
        [("序号", 6), ("检测日期", 12), ("检测点/作业场所", 18), ("危害因素", 12),
         ("检测项目", 16), ("检测结果", 12), ("接触限值", 12), ("是否超标", 10),
         ("检测机构", 16), ("整改情况", 14)],
        rows=30, left_cols=(3, 9, 10))
    ws2 = wb.create_sheet("职业健康监护档案")
    build_sheet(ws2, f"{mine_name}职业健康监护档案",
        [("姓名", 10), ("工号", 10), ("工种/接触危害", 18), ("岗前体检/结论", 16),
         ("在岗体检/结论", 16), ("离岗体检/结论", 16), ("职业禁忌证", 10), ("档案编号", 14)],
        rows=40, left_cols=(3,))
    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, f"{mine_name}职业卫生管理台账.xlsx")
    wb.save(out)
    return out


from common import run_cli


def main():
    run_cli(build, dependency="openpyxl", dependency_pip="openpyxl")


if __name__ == "__main__":
    main()
