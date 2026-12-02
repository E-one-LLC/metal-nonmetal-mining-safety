#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
危险作业许可票生成脚本（Excel，多工作表）
功能：生成金属非金属矿山危险作业许可票模板包（动火/受限空间/高处/临时用电/爆破）。
用法：
    python gen_work_permits.py <矿名> [输出目录]
    python gen_work_permits.py <矿名>
依赖：openpyxl  (pip install openpyxl)
设计依据：矿安〔2023〕149号《地下矿山动火作业安全管理规定》
"""
import os
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

hdr_font = Font(name="仿宋", size=11, bold=True, color="FFFFFF")
hdr_fill = PatternFill("solid", fgColor="1F4E78")
title_font = Font(name="仿宋", size=14, bold=True)
sub_font = Font(name="仿宋", size=11, bold=True)
cell_font = Font(name="仿宋", size=10)
thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
left = Alignment(horizontal="left", vertical="center", wrap_text=True)


def build_form(ws, mine_name, sheet_title, fields):
    """通用表单：A列项目，B列空白待填。fields 为 [(项目, 提示), ...]"""
    ncol = 2
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    c = ws.cell(row=1, column=1, value=f"{mine_name} {sheet_title}")
    c.font = title_font; c.alignment = center
    ws.row_dimensions[1].height = 26

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncol)
    h = ws.cell(row=2, column=1, value="项目 / 内容")
    h.font = sub_font; h.fill = hdr_fill; h.alignment = center
    h.border = border

    r = 3
    for label, hint in fields:
        a = ws.cell(row=r, column=1, value=label)
        a.font = cell_font; a.alignment = left; a.border = border
        b = ws.cell(row=r, column=2, value=hint)
        b.font = cell_font; b.alignment = left; b.border = border
        r += 1

    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 56
    ws.freeze_panes = "A3"


def build(mine_name, out_dir):
    wb = Workbook()

    # 1. 动火作业票
    ws1 = wb.active
    ws1.title = "动火作业票"
    build_form(ws1, mine_name, "动火作业票（依据矿安〔2023〕149号）", [
        ("票证编号", "DB-YYYY-NNN"),
        ("申请单位 / 申请人", ""),
        ("动火级别", "□一级 □二级"),
        ("动火地点 / 部位", ""),
        ("动火方式", "焊接 / 切割 / 其他"),
        ("动火人 / 特种作业证号", ""),
        ("监护人", ""),
        ("动火时间", "起：    止："),
        ("可燃气体检测值", "（合格方可作业）"),
        ("安全措施（清理/消防/通风）", ""),
        ("审批人", ""),
        ("关闭确认（监护人签字）", ""),
    ])

    # 2. 受限空间作业票
    ws2 = wb.create_sheet("受限空间作业票")
    build_form(ws2, mine_name, "受限空间作业票", [
        ("票证编号", "SS-YYYY-NNN"),
        ("作业地点", ""),
        ("作业内容", ""),
        ("气体检测（O₂/有毒/可燃）", ""),
        ("通风 / 监护措施", ""),
        ("作业人 / 监护人", ""),
        ("审批人", ""),
        ("关闭确认", ""),
    ])

    # 3. 高处作业票
    ws3 = wb.create_sheet("高处作业票")
    build_form(ws3, mine_name, "高处作业票", [
        ("票证编号", "GC-YYYY-NNN"),
        ("作业地点 / 高度", ""),
        ("作业内容", ""),
        ("防坠落措施", ""),
        ("作业人 / 监护人", ""),
        ("审批人", ""),
        ("关闭确认", ""),
    ])

    # 4. 临时用电作业票
    ws4 = wb.create_sheet("临时用电作业票")
    build_form(ws4, mine_name, "临时用电作业票", [
        ("票证编号", "TD-YYYY-NNN"),
        ("用电地点", ""),
        ("线路敷设方式", ""),
        ("漏电保护 / 配电箱", ""),
        ("作业人 / 监护人", ""),
        ("审批人", ""),
        ("关闭确认", ""),
    ])

    # 5. 爆破作业票
    ws5 = wb.create_sheet("爆破作业票")
    build_form(ws5, mine_name, "爆破作业票", [
        ("票证编号", "BP-YYYY-NNN"),
        ("爆破地点 / 区段", ""),
        ("爆破方式 / 药量", ""),
        ("警戒范围与岗哨", ""),
        ("爆破作业人员 / 证号", ""),
        ("起爆时间", ""),
        ("审批人", ""),
        ("爆后检查确认", ""),
    ])

    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, f"{mine_name}危险作业许可票模板包.xlsx")
    wb.save(out)
    return out


from common import run_cli


def main():
    run_cli(build, dependency="openpyxl", dependency_pip="openpyxl")


if __name__ == "__main__":
    main()
