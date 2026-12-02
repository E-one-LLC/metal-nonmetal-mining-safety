#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
应急演练台账生成脚本（Excel，多工作表）
功能：生成金属非金属矿山应急演练台账包（年度计划/演练记录/评估整改）。
用法：
    python gen_drill.py <矿名> [输出目录]
    python gen_drill.py <矿名>
依赖：openpyxl  (pip install openpyxl)
设计依据：应急部2号令、AQ/T 9007、AQ/T 9009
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
    ws1.title = "年度演练计划"
    build_sheet(ws1, mine_name, "年度应急演练计划",
                ["序号", "演练名称", "类型", "计划时间", "范围/参与", "责任部门", "备注"],
                [6, 24, 12, 14, 18, 14, 16], left_cols=(2, 5, 7))

    ws2 = wb.create_sheet("演练记录台账")
    build_sheet(ws2, mine_name, "应急演练记录台账",
                ["序号", "演练名称", "类型", "日期", "地点", "参与人数", "时长", "演练概况", "评估结论", "记录人"],
                [6, 22, 12, 12, 14, 10, 8, 26, 20, 12], left_cols=(2, 8, 9))

    ws3 = wb.create_sheet("评估与问题整改")
    build_sheet(ws3, mine_name, "演练评估与问题整改台账",
                ["序号", "关联演练", "存在问题", "整改措施", "责任人", "完成期限", "验证结果"],
                [6, 22, 30, 30, 12, 14, 14], left_cols=(2, 3, 4))

    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, f"{mine_name}应急演练台账.xlsx")
    wb.save(out)
    return out


from common import run_cli


def main():
    run_cli(build, dependency="openpyxl", dependency_pip="openpyxl")


if __name__ == "__main__":
    main()
