#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
四机制配套台账生成脚本（Excel）
功能：生成金属非金属矿山"四机制"配套台账（5个sheet含统计看板），去企业化空白模板。
用法：
    python gen_sijizhi_ledgers.py <矿名> [输出目录]
    python gen_sijizhi_ledgers.py <矿名>
    python gen_sijizhi_ledgers.py <矿名> D:/output
依赖：openpyxl  (pip install openpyxl)

台账清单：排查计划、检查记录、督办销号、举报奖励、统计看板
设计依据：见 references/risk-grading-sijizhi.md
"""
import os
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

hdr_font = Font(name="仿宋", size=11, bold=True, color="FFFFFF")
hdr_fill = PatternFill("solid", fgColor="1F4E78")
title_font = Font(name="仿宋", size=14, bold=True)
cell_font = Font(name="仿宋", size=10)
thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
left = Alignment(horizontal="left", vertical="center", wrap_text=True)


def build_sheet(ws, title, cols, sample=None, rows=40, left_cols=()):
    """构建带表头与空行的台账 sheet。"""
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cols))
    c = ws.cell(row=1, column=1, value=title); c.font = title_font
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 26
    for i, (name, w) in enumerate(cols, start=1):
        cell = ws.cell(row=2, column=i, value=name)
        cell.font = hdr_font; cell.fill = hdr_fill; cell.alignment = center; cell.border = border
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[2].height = 28
    if sample:
        for i, v in enumerate(sample, start=1):
            cell = ws.cell(row=3, column=i, value=v)
            cell.font = cell_font; cell.border = border
            cell.alignment = left if i in left_cols else center
    start = 4 if sample else 3
    for r in range(start, start + rows):
        for i in range(1, len(cols) + 1):
            cell = ws.cell(row=r, column=i)
            cell.font = cell_font; cell.border = border
            cell.alignment = left if i in left_cols else center
    ws.freeze_panes = "A3"


def build_ledger(mine_name: str, out_dir: str) -> str:
    """生成四机制配套台账 Excel，返回输出路径。"""
    wb = Workbook()

    # 1 排查计划
    ws1 = wb.active; ws1.title = "排查计划"
    build_sheet(ws1, f"{mine_name}隐患排查计划表",
        [("序号", 6), ("排查项目/系统", 18), ("排查层级", 12), ("排查频次", 12),
         ("责任人", 10), ("上次排查日期", 14), ("下次计划日期", 14), ("备注", 16)],
        sample=[1, "主提升系统", "矿级", "每月1次", "机电科长", "2026-07-01", "2026-08-01", ""],
        left_cols=(2, 8))

    # 2 检查记录
    ws2 = wb.create_sheet("检查记录")
    build_sheet(ws2, f"{mine_name}现场安全检查记录台账",
        [("序号", 6), ("检查日期", 12), ("检查类别", 12), ("检查地点/系统", 16), ("检查人", 10),
         ("发现问题描述", 34), ("是否重大隐患", 12), ("是否入库(编号)", 14),
         ("现场处置要求", 24), ("被查单位签字", 12)],
        sample=[1, "2026-07-10", "月查", "-180m中段", "张××", "主井首绳断丝超限", "是", "YH-2026-001", "停用并更换首绳", ""],
        left_cols=(4, 6, 9))
    dv = DataValidation(type="list", formula1='"是,否"', allow_blank=True)
    ws2.add_data_validation(dv); dv.add("G3:G60")

    # 3 督办销号
    ws3 = wb.create_sheet("督办销号")
    build_sheet(ws3, f"{mine_name}隐患整改督办销号台账",
        [("督办单号", 12), ("隐患数据库编号", 14), ("隐患部位/系统", 16), ("风险等级", 10),
         ("整改措施", 28), ("责任人", 10), ("整改资金(元)", 12), ("整改期限", 12),
         ("整改状态", 14), ("验收人", 10), ("销号日期", 12), ("备注", 14)],
        sample=["DB-2026-001", "YH-2026-001", "主提升系统", "重大", "更换全部首绳并检测",
                "张××", 180000, "2026-07-25", "整改中", "李××", "", ""],
        left_cols=(3, 5, 12))
    dv2 = DataValidation(type="list", formula1='"重大,较大,一般"', allow_blank=True)
    ws3.add_data_validation(dv2); dv2.add("D3:D60")
    dv3 = DataValidation(type="list", formula1='"整改中,已整改待验收,已销号,延期"', allow_blank=True)
    ws3.add_data_validation(dv3); dv3.add("I3:I60")

    # 4 举报奖励
    ws4 = wb.create_sheet("举报奖励")
    build_sheet(ws4, f"{mine_name}隐患举报受理与奖励台账",
        [("序号", 6), ("受理日期", 12), ("举报方式", 12), ("隐患内容摘要", 30), ("核实结果", 14),
         ("是否属实", 10), ("是否入库(编号)", 14), ("奖励金额(元)", 12),
         ("审批人", 10), ("发放日期", 12), ("受理人", 10)],
        sample=[1, "2026-07-12", "电话", "采场顶板未及时支护", "属实,一般隐患",
                "是", "YH-2026-005", 200, "矿长", "2026-07-15", "王××"],
        left_cols=(4, 5))
    dv4 = DataValidation(type="list", formula1='"是,否"', allow_blank=True)
    ws4.add_data_validation(dv4); dv4.add("F3:F60")

    # 5 统计看板
    ws5 = wb.create_sheet("统计看板")
    for col, w in [("A", 22), ("B", 16), ("C", 34)]:
        ws5.column_dimensions[col].width = w
    t = ws5.cell(row=1, column=1, value=f"{mine_name}四机制运行统计看板"); t.font = title_font
    ws5.merge_cells("A1:C1")
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws5.row_dimensions[1].height = 26
    data = [
        ("指标", "数值", "说明"),
        ("检查记录条数", '=COUNTA(检查记录!B3:B60)', "自查自改机制活跃度"),
        ("自查发现重大隐患", '=COUNTIF(检查记录!G3:G60,"是")', "自查发现的重大隐患"),
        ("督办单总数", '=COUNTA(督办销号!A3:A60)', "治理跟踪督办机制"),
        ("整改中", '=COUNTIF(督办销号!I3:I60,"整改中")', ""),
        ("已销号", '=COUNTIF(督办销号!I3:I60,"已销号")', "闭环完成"),
        ("延期未整改", '=COUNTIF(督办销号!I3:I60,"延期")', "需预警升级"),
        ("整改资金合计(元)", '=SUM(督办销号!G3:G60)', ""),
        ("举报受理总数", '=COUNTA(举报奖励!A3:A60)', "报告奖励机制"),
        ("举报属实数", '=COUNTIF(举报奖励!F3:F60,"是")', ""),
        ("奖励发放合计(元)", '=SUM(举报奖励!H3:H60)', ""),
    ]
    for i, row in enumerate(data, start=3):
        for j, v in enumerate(row, start=1):
            cell = ws5.cell(row=i, column=j, value=v)
            if i == 3:
                cell.font = hdr_font; cell.fill = hdr_fill
            else:
                cell.font = cell_font
            cell.alignment = center if j == 2 else left
            cell.border = border
    ws5.row_dimensions[3].height = 26

    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, f"{mine_name}四机制配套台账.xlsx")
    wb.save(out)
    return out


from common import run_cli


def main():
    run_cli(build_ledger, dependency="openpyxl", dependency_pip="openpyxl")


if __name__ == "__main__":
    main()
