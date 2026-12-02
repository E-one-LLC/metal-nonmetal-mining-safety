#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
相关方（外包/采掘施工队伍）管理台账生成脚本（Excel）
功能：生成外包单位资质审查表 + 外包人员入矿登记台账，去企业化空白模板。
用法：
    python gen_outsourcing.py <矿名> [输出目录]
    python gen_outsourcing.py <矿名>
依赖：openpyxl  (pip install openpyxl)
设计依据：矿安〔2026〕78号《关于规范金属非金属生产矿山采掘（剥）施工队伍的意见》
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
    # 资质审查表
    ws1 = wb.active; ws1.title = "资质审查表"
    build_sheet(ws1, f"{mine_name}外包单位资质审查表",
        [("序号", 6), ("承包单位名称", 22), ("统一社会信用代码", 20), ("施工资质等级/类别", 18),
         ("安全生产许可证号", 20), ("有效期至", 12), ("项目负责人/资质", 16),
         ("技术负责人/职称", 16), ("专职安全员/数量", 14), ("特种作业人数/工种", 16),
         ("近三年事故记录", 18), ("审查结论", 12), ("审查人/日期", 16)],
        rows=15, left_cols=(2, 11))
    # 人员入矿台账
    ws2 = wb.create_sheet("人员入矿台账")
    build_sheet(ws2, f"{mine_name}外包人员入矿登记台账",
        [("序号", 6), ("姓名", 10), ("身份证号", 20), ("工种/岗位", 14),
         ("特种作业证号", 18), ("有效期", 12), ("三级教育", 10), ("工伤保险/安责险", 14),
         ("所属承包单位", 20), ("入矿日期", 12), ("离矿日期", 12), ("备注", 14)],
        rows=40, left_cols=(3, 9))
    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, f"{mine_name}外包队伍管理台账.xlsx")
    wb.save(out)
    return out


from common import run_cli


def main():
    run_cli(build, dependency="openpyxl", dependency_pip="openpyxl")


if __name__ == "__main__":
    main()
