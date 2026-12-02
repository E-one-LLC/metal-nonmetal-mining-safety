#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
隐蔽致灾因素普查清单生成脚本（Excel）
功能：生成金属非金属地下矿山隐蔽致灾因素普查清单（通用空白模板）。
用法：
    python gen_hidden_hazard.py <矿名> [输出目录]
    python gen_hidden_hazard.py <矿名>
依赖：openpyxl  (pip install openpyxl)
设计依据：矿安综函〔2024〕259号、矿安综〔2025〕18号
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
    ws.title = "隐蔽致灾因素清单"
    cols = [("序号", 6), ("致灾因素类型", 16), ("位置/标高", 16),
            ("规模与特征", 22), ("威胁对象", 14), ("风险等级", 12),
            ("管控措施", 22), ("现状(已治/在治/未治)", 16), ("责任人", 12), ("备注", 14)]
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cols))
    c = ws.cell(row=1, column=1, value=f"{mine_name}隐蔽致灾因素普查清单")
    c.font = title_font; c.alignment = center
    ws.row_dimensions[1].height = 26
    for i, (name, w) in enumerate(cols, start=1):
        cell = ws.cell(row=2, column=i, value=name)
        cell.font = hdr_font; cell.fill = hdr_fill; cell.alignment = center; cell.border = border
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[2].height = 28
    for r in range(3, 45):
        for i in range(1, len(cols) + 1):
            cell = ws.cell(row=r, column=i)
            cell.font = cell_font; cell.border = border
            cell.alignment = left if i in (3, 4, 7, 10) else center
    ws.freeze_panes = "A3"
    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, f"{mine_name}隐蔽致灾因素普查清单.xlsx")
    wb.save(out)
    return out


from common import run_cli


def main():
    run_cli(build, dependency="openpyxl", dependency_pip="openpyxl")


if __name__ == "__main__":
    main()
