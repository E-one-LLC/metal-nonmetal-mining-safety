#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
安全教育培训台账生成脚本（Excel，多工作表）
功能：生成金属非金属矿山安全教育培训台账包（年度计划/培训记录/三级教育卡/一人一档）。
用法：
    python gen_safety_training.py <矿名> [输出目录]
    python gen_safety_training.py <矿名>
依赖：openpyxl  (pip install openpyxl)
设计依据：安监总局3号令《生产经营单位安全培训规定》、GB 16423、安委〔2024〕1号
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
    ws1.title = "年度培训计划"
    build_sheet(ws1, mine_name, "年度安全培训计划",
                ["序号", "培训主题", "培训对象", "计划时间", "学时", "形式", "责任部门", "备注"],
                [6, 22, 16, 14, 8, 10, 14, 16], left_cols=(2, 3, 8))

    ws2 = wb.create_sheet("培训记录台账")
    build_sheet(ws2, mine_name, "安全培训记录台账",
                ["序号", "培训主题", "日期", "地点", "讲师", "参培人数", "学时", "考核方式", "合格率", "档案编号"],
                [6, 22, 12, 14, 10, 10, 8, 12, 10, 14], left_cols=(2, 4))

    ws3 = wb.create_sheet("三级安全教育卡")
    build_sheet(ws3, mine_name, "三级安全教育卡（一人一卡）",
                ["姓名/工种", "厂（矿）级 学时/成绩/教师/日期", "车间（工区）级 学时/成绩/教师/日期",
                 "班组级 学时/成绩/教师/日期", "是否准予上岗"],
                [16, 34, 34, 34, 14], left_cols=(1, 2, 3, 4), nrows=20)

    ws4 = wb.create_sheet("员工培训档案目录")
    build_sheet(ws4, mine_name, "员工培训档案（一人一档）目录",
                ["序号", "员工姓名", "工种", "档案编号", "三级教育卡", "年度记录", "证书复印件", "转岗/复工记录", "备注"],
                [6, 14, 12, 14, 12, 12, 14, 16, 14], left_cols=(2, 3, 9), nrows=20)

    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, f"{mine_name}安全教育培训台账.xlsx")
    wb.save(out)
    return out


from common import run_cli


def main():
    run_cli(build, dependency="openpyxl", dependency_pip="openpyxl")


if __name__ == "__main__":
    main()
