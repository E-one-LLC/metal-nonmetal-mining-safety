#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
全员安全生产责任制清单生成脚本（Excel）
功能：生成金属非金属矿山全员安全生产责任制清单（通用空白模板）。
用法：
    python gen_accountability.py <矿名> [输出目录]
    python gen_accountability.py <矿名>
依赖：openpyxl  (pip install openpyxl)
设计依据：安全生产法、矿安〔2026〕77号、重庆全员安全生产责任参考模板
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


def build(mine_name, out_dir):
    wb = Workbook()
    ws = wb.active
    ws.title = "责任制清单"
    cols = [("序号", 6), ("岗位名称", 20), ("责任人", 10), ("责任范围摘要", 34),
            ("考核标准", 26), ("签发日期", 12), ("公示", 10), ("考核周期", 10), ("备注", 14)]
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cols))
    c = ws.cell(row=1, column=1, value=f"{mine_name}全员安全生产责任制清单")
    c.font = title_font; c.alignment = center
    ws.row_dimensions[1].height = 26
    for i, (name, w) in enumerate(cols, start=1):
        cell = ws.cell(row=2, column=i, value=name)
        cell.font = hdr_font; cell.fill = hdr_fill; cell.alignment = center; cell.border = border
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[2].height = 28
    samples = [
        [1, "矿长（主要负责人）", "", "全面负责，第一责任人", "年度履职合格", "", "□已公示", "年度", ""],
        [2, "总工程师", "", "技术管理、灾害治理", "技术方案合规", "", "□已公示", "年度", ""],
        [3, "分管安全负责人", "", "安全管理、隐患排查", "隐患闭环率", "", "□已公示", "年度", ""],
        [4, "安全科科长", "", "安全监督、教育培训", "培训覆盖率", "", "□已公示", "季度", ""],
        [5, "工区负责人", "", "本辖区安全", "辖区零事故", "", "□已公示", "月度", ""],
        [6, "班组长", "", "班组安全、现场管控", "班组无违章", "", "□已公示", "月度", ""],
        [7, "岗位工", "", "本岗安全操作", "规范操作", "", "□已公示", "月度", ""],
    ]
    for r, row in enumerate(samples, start=3):
        for i, v in enumerate(row, start=1):
            cell = ws.cell(row=r, column=i, value=v)
            cell.font = cell_font; cell.border = border
            cell.alignment = left if i in (4, 5) else center
    for r in range(3 + len(samples), 3 + len(samples) + 10):
        for i in range(1, len(cols) + 1):
            cell = ws.cell(row=r, column=i)
            cell.font = cell_font; cell.border = border
            cell.alignment = left if i in (4, 5) else center
    ws.freeze_panes = "A3"
    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, f"{mine_name}全员安全生产责任制清单.xlsx")
    wb.save(out)
    return out


from common import run_cli


def main():
    run_cli(build, dependency="openpyxl", dependency_pip="openpyxl")


if __name__ == "__main__":
    main()
