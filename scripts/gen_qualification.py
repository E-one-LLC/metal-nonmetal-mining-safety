#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
资质持证人员台账生成脚本（Excel）
功能：生成金属非金属矿山资质持证人员台账（通用空白模板）。
用法：
    python gen_qualification.py <矿名> [输出目录]
    python gen_qualification.py <矿名>
依赖：openpyxl  (pip install openpyxl)
设计依据：安全生产法、矿安渝〔2023〕15号（能力评估参考）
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
    ws = wb.active
    ws.title = "资质持证台账"
    build_sheet(ws, mine_name, "资质持证人员台账",
                ["序号", "姓名", "岗位/类别", "证书名称", "证书编号", "发证机关", "初领日期",
                 "有效期至", "复审/换证日期", "到期预警", "备注"],
                [6, 10, 16, 22, 18, 16, 12, 12, 14, 12, 14], left_cols=(3, 4, 11))
    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, f"{mine_name}资质持证人员台账.xlsx")
    wb.save(out)
    return out


from common import run_cli


def main():
    run_cli(build, dependency="openpyxl", dependency_pip="openpyxl")


if __name__ == "__main__":
    main()
