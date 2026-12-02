#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
巷道检查记录表生成脚本（Excel）
功能：生成金属非金属地下矿山巷道检查记录表（预填典型巷道检查点，通用模板）。
用法：
    python gen_roadway_inspection.py <矿名> [输出目录]
    python gen_roadway_inspection.py <矿名>
依赖：openpyxl  (pip install openpyxl)
设计依据：GB 16423《金属非金属矿山安全规程》、矿安〔2026〕65号
检查重点：主要运输巷/回风巷/人行巷道、支护完整性及变形、顶板离层/片帮/底鼓、断面通行通风要求
"""
import os
import sys
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

hdr_font = Font(name="仿宋", size=11, bold=True, color="FFFFFF")
hdr_fill = PatternFill("solid", fgColor="1F4E78")
title_font = Font(name="仿宋", size=14, bold=True)
sub_font = Font(name="仿宋", size=9, color="666666")
cell_font = Font(name="仿宋", size=10)
warn_fill = PatternFill("solid", fgColor="FFF2CC")
thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
left = Alignment(horizontal="left", vertical="center", wrap_text=True)


# ---------- 预填典型巷道检查点 ----------
# 格式: (巷道名称, 巷道类型, 起点, 终点, 支护方式, 设计断面宽m, 设计断面高m)
TYPICAL_ROADWAYS = [
    ("+820m水平主运输巷", "运输巷", "+820m井口车场", "+820m采区", "锚喷支护", 2.8, 2.6),
    ("+820m水平回风巷", "回风巷", "+820m采区回风井", "+820m主运输巷交叉口", "锚网支护", 2.4, 2.2),
    ("+820m水平人行巷道", "人行巷", "+820m主运输巷", "+820m采区入口", "素混凝土支护", 1.8, 2.0),
    ("+780m水平主运输巷", "运输巷", "+780m井底车场", "+780m采区", "锚喷支护", 2.8, 2.6),
    ("+780m水平回风巷", "回风巷", "+780m采区回风井", "+780m主运输巷交叉口", "锚网支护", 2.4, 2.2),
    ("+780m水平人行巷道", "人行巷", "+780m主运输巷", "+780m采区入口", "素混凝土支护", 1.8, 2.0),
    ("+720m水平主运输巷", "运输巷", "+720m井底车场", "+720m采区", "锚喷支护", 2.8, 2.6),
    ("+720m水平回风巷", "回风巷", "+720m采区回风井", "+720m主运输巷交叉口", "锚网支护", 2.4, 2.2),
    ("井底车场联络巷", "联络巷", "+780m井底车场", "+780m主运输巷", "混凝土砌碹", 2.6, 2.4),
    ("+820m~+780m通风天井", "天井", "+820m回风巷", "+780m回风巷", "锚喷支护", 2.0, 2.0),
]


def _style_header_row(ws, row, ncol):
    for i in range(1, ncol + 1):
        cell = ws.cell(row=row, column=i)
        cell.font = hdr_font
        cell.fill = hdr_fill
        cell.alignment = center
        cell.border = border
    ws.row_dimensions[row].height = 28


def _style_data_cell(cell, is_left=False, warn=False):
    cell.font = cell_font
    cell.border = border
    cell.alignment = left if is_left else center
    if warn:
        cell.fill = warn_fill


def _build_inspection_sheet(ws, mine_name):
    """Sheet 1: 巷道检查记录表（预填检查点，空白待填）"""
    headers = [
        "序号", "检查日期", "巷道名称", "巷道类型", "起点", "终点",
        "支护方式", "设计断面(宽×高/m)", "支护状况", "断面变形",
        "顶板情况", "片帮冒顶", "底鼓", "通行/通风",
        "隐患描述", "处理措施", "检查人", "备注",
    ]
    widths = [5, 11, 18, 8, 14, 14, 12, 14, 10, 10, 10, 10, 8, 10, 24, 20, 10, 12]
    ncol = len(headers)

    # 标题行
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    c = ws.cell(row=1, column=1, value=f"{mine_name} 巷道检查记录表")
    c.font = title_font
    c.alignment = center
    ws.row_dimensions[1].height = 30

    # 检查信息行
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=4)
    info_cell = ws.cell(row=2, column=1, value=f"检查月份：{datetime.now().year}年{datetime.now().month}月    检查日期：____年____月____日")
    info_cell.font = sub_font
    info_cell.alignment = left
    ws.merge_cells(start_row=2, start_column=5, end_row=2, end_column=ncol)
    info_cell2 = ws.cell(row=2, column=5, value="检查人：________    记录人：________    矿长审核：________")
    info_cell2.font = sub_font
    info_cell2.alignment = Alignment(horizontal="right", vertical="center")
    ws.row_dimensions[2].height = 20

    # 表头
    for i, (name, w) in enumerate(zip(headers, widths), start=1):
        ws.cell(row=3, column=i, value=name)
        ws.column_dimensions[get_column_letter(i)].width = w
    _style_header_row(ws, 3, ncol)

    # 预填数据行
    for idx, (name, rtype, start, end, support, dw, dh) in enumerate(TYPICAL_ROADWAYS, start=1):
        r = 3 + idx
        ws.cell(row=r, column=1, value=idx)
        ws.cell(row=r, column=2, value="")  # 检查日期待填
        ws.cell(row=r, column=3, value=name)
        ws.cell(row=r, column=4, value=rtype)
        ws.cell(row=r, column=5, value=start)
        ws.cell(row=r, column=6, value=end)
        ws.cell(row=r, column=7, value=support)
        ws.cell(row=r, column=8, value=f"{dw}×{dh}")
        # 列9-18 留空待填
        for i in range(1, ncol + 1):
            _style_data_cell(ws.cell(row=r, column=i), is_left=(i in (3, 5, 6, 15, 16, 18)))
        ws.row_dimensions[r].height = 32

    # 补充空白行
    blank_start = 3 + len(TYPICAL_ROADWAYS) + 1
    blank_rows = 15
    for r in range(blank_start, blank_start + blank_rows):
        for i in range(1, ncol + 1):
            _style_data_cell(ws.cell(row=r, column=i), is_left=(i in (3, 5, 6, 15, 16, 18)))
        ws.row_dimensions[r].height = 32

    # 填写说明行
    note_row = blank_start + blank_rows
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=ncol)
    note = ws.cell(row=note_row, column=1,
                   value='填写说明：支护状况填"完好/局部变形/严重变形"；断面变形填"无/轻微/明显/严重"；'
                         '顶板情况填"稳定/离层/裂缝/掉渣"；片帮冒顶填"无/片帮/冒顶"；底鼓填"无/轻微/明显"；'
                         '通行/通风填"满足/不满足"。发现隐患须在"隐患描述"栏详细记录并上报。')
    note.font = sub_font
    note.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[note_row].height = 36

    ws.freeze_panes = "A4"


def _build_roadway_register(ws, mine_name):
    """Sheet 2: 巷道台账（矿井巷道基础信息一览）"""
    headers = [
        "序号", "巷道名称", "巷道类型", "起点", "终点", "长度(m)",
        "支护方式", "设计断面(宽×高/m)", "掘进日期", "最近维修日期",
        "使用状态", "备注",
    ]
    widths = [5, 18, 8, 14, 14, 8, 12, 14, 12, 12, 10, 14]
    ncol = len(headers)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    c = ws.cell(row=1, column=1, value=f"{mine_name} 巷道台账")
    c.font = title_font
    c.alignment = center
    ws.row_dimensions[1].height = 26

    for i, (name, w) in enumerate(zip(headers, widths), start=1):
        ws.cell(row=2, column=i, value=name)
        ws.column_dimensions[get_column_letter(i)].width = w
    _style_header_row(ws, 2, ncol)

    for idx, (name, rtype, start, end, support, dw, dh) in enumerate(TYPICAL_ROADWAYS, start=1):
        r = 2 + idx
        ws.cell(row=r, column=1, value=idx)
        ws.cell(row=r, column=2, value=name)
        ws.cell(row=r, column=3, value=rtype)
        ws.cell(row=r, column=4, value=start)
        ws.cell(row=r, column=5, value=end)
        ws.cell(row=r, column=6, value="")  # 长度待填
        ws.cell(row=r, column=7, value=support)
        ws.cell(row=r, column=8, value=f"{dw}×{dh}")
        for i in range(1, ncol + 1):
            _style_data_cell(ws.cell(row=r, column=i), is_left=(i in (2, 4, 5, 12)))
        ws.row_dimensions[r].height = 28

    # 空白行
    for r in range(3 + len(TYPICAL_ROADWAYS), 3 + len(TYPICAL_ROADWAYS) + 10):
        for i in range(1, ncol + 1):
            _style_data_cell(ws.cell(row=r, column=i), is_left=(i in (2, 4, 5, 12)))
        ws.row_dimensions[r].height = 28

    ws.freeze_panes = "A3"


def _build_hazard_tracking(ws, mine_name):
    """Sheet 3: 隐患处理跟踪表（检查发现的隐患闭环管理）"""
    headers = [
        "序号", "发现日期", "巷道名称", "隐患描述", "隐患等级",
        "处理措施", "责任人", "整改期限", "验收日期", "验收人", "状态",
    ]
    widths = [5, 11, 18, 28, 8, 22, 10, 12, 12, 10, 8]
    ncol = len(headers)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    c = ws.cell(row=1, column=1, value=f"{mine_name} 巷道检查隐患处理跟踪表")
    c.font = title_font
    c.alignment = center
    ws.row_dimensions[1].height = 26

    for i, (name, w) in enumerate(zip(headers, widths), start=1):
        ws.cell(row=2, column=i, value=name)
        ws.column_dimensions[get_column_letter(i)].width = w
    _style_header_row(ws, 2, ncol)

    # 20行空白
    for r in range(3, 23):
        for i in range(1, ncol + 1):
            _style_data_cell(ws.cell(row=r, column=i), is_left=(i in (3, 4, 6)))
        ws.row_dimensions[r].height = 30

    # 说明
    ws.merge_cells(start_row=23, start_column=1, end_row=23, end_column=ncol)
    note = ws.cell(row=23, column=1,
                   value='隐患等级填"一般/重大"；状态填"待整改/整改中/已销号"。重大隐患须按矿安〔2022〕88号上报并动态清零。')
    note.font = sub_font
    note.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[23].height = 28

    ws.freeze_panes = "A3"


def _build_inspection_notes(ws, mine_name):
    """Sheet 4: 检查说明（检查依据、重点、标准）"""
    ws.column_dimensions["A"].width = 5
    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 70

    ws.merge_cells("A1:C1")
    c = ws.cell(row=1, column=1, value=f"{mine_name} 巷道检查说明")
    c.font = title_font
    c.alignment = center
    ws.row_dimensions[1].height = 30

    sections = [
        ("一", "检查依据", "1. GB 16423《金属非金属矿山安全规程》\n2. 矿安〔2026〕65号《关于加强非煤矿山安全生产工作的通知》\n3. 矿安〔2022〕88号《金属非金属矿山重大事故隐患判定标准》\n4. 渝应急发〔2025〕42号 重庆市应急管理局相关要求"),
        ("二", "检查频次", "每月至少开展一次全面巷道检查；雨季及汛期加密检查频次至每半月一次；遇地质灾害预警后立即开展专项检查。"),
        ("三", "检查重点", "1. 主要运输巷、回风巷、人行巷道的支护完整性及变形情况\n2. 顶板离层、片帮、底鼓等隐患排查\n3. 巷道断面是否满足通行和通风要求\n4. 支护构件（锚杆、锚索、喷层、支架）有无失效\n5. 巷道积水、排水沟畅通情况\n6. 安全标志、警示标识完好情况"),
        ("四", "检查方法", "1. 目视检查：观察巷道表面变形、裂缝、渗水等\n2. 敲帮问顶：用长柄工具敲击顶板和帮壁，听声判断松动\n3. 量测检查：使用断面测量仪或钢尺量测巷道断面尺寸\n4. 仪器监测：顶板离层仪、收敛计等监测数据复核"),
        ("五", "隐患分级", "一般隐患：支护局部开裂、断面轻微变形、排水沟堵塞等，限期整改。\n重大隐患：按矿安〔2022〕88号判定标准执行，如巷道严重变形影响安全通行、大面积冒顶征兆等，须立即撤人、上报、动态清零。"),
        ("六", "处理要求", "1. 发现隐患立即记录并上报矿长/安全副矿长\n2. 一般隐患由安全科下达整改通知单，限期整改并验收销号\n3. 重大隐患须按规定上报属地监管部门，制定专项治理方案\n4. 隐患治理实行闭环管理：发现→记录→督办→整改→验收→销号"),
        ("七", "记录要求", "1. 检查记录须现场填写，不得事后补造\n2. 隐患描述应具体、客观，注明位置和严重程度\n3. 检查人、记录人、审核人签字齐全\n4. 记录表归档保存，保存期限不少于3年"),
    ]

    r = 3
    for num, title, content in sections:
        ws.cell(row=r, column=1, value=num)
        ws.cell(row=r, column=2, value=title)
        ws.cell(row=r, column=3, value=content)
        for i in range(1, 4):
            cell = ws.cell(row=r, column=i)
            cell.font = Font(name="仿宋", size=10, bold=(i <= 2))
            cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            cell.border = border
        lines = content.count("\n") + 1
        ws.row_dimensions[r].height = max(28, lines * 16)
        r += 1

    ws.freeze_panes = "A3"


def build(mine_name, out_dir):
    wb = Workbook()

    ws1 = wb.active
    ws1.title = "巷道检查记录表"
    _build_inspection_sheet(ws1, mine_name)

    ws2 = wb.create_sheet("巷道台账")
    _build_roadway_register(ws2, mine_name)

    ws3 = wb.create_sheet("隐患处理跟踪")
    _build_hazard_tracking(ws3, mine_name)

    ws4 = wb.create_sheet("检查说明")
    _build_inspection_notes(ws4, mine_name)

    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, f"{mine_name}巷道检查记录表.xlsx")
    wb.save(out)
    return out


from common import run_cli


def main():
    run_cli(build, dependency="openpyxl", dependency_pip="openpyxl")


if __name__ == "__main__":
    main()
