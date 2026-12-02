#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
矿井涌水量测定记录表生成脚本（Excel，多工作表）
功能：生成金属非金属矿山涌水量测定记录包（测定记录/趋势分析/测水点台账）。
用法：
    python gen_water_inflow.py <矿名> [输出目录]
    python gen_water_inflow.py <矿名>
依赖：openpyxl  (pip install openpyxl)
设计依据：
    · 《金属非金属矿山安全规程》(GB 16423-2020) 第6章 防排水
    · 《矿井水文地质规程》(GB/T 12719-2021)
    · 矿安〔2024〕75号 关于加强非煤矿山水害防治工作的通知
    （注：涉煤文件如《煤矿防治水细则》不适用于非煤矿山，本脚本不予引用）
测定方法：容积法、堰测法、流速仪法、浮标法
"""
import os
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

# ---------- 样式 ----------
hdr_font = Font(name="仿宋", size=11, bold=True, color="FFFFFF")
hdr_fill = PatternFill("solid", fgColor="1F4E78")
title_font = Font(name="仿宋", size=14, bold=True)
sub_font = Font(name="仿宋", size=10, color="666666")
cell_font = Font(name="仿宋", size=10)
warn_fill = PatternFill("solid", fgColor="FFF2CC")  # 异常行浅黄底
thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
left = Alignment(horizontal="left", vertical="center", wrap_text=True)

# 预设典型测水点（地下矿山）
TYPICAL_POINTS = [
    ("WS-01", "+780m水平主出水点", "+780m", "出水点", "容积法"),
    ("WS-02", "+780m水平排水沟", "+780m", "排水沟", "堰测法"),
    ("WS-03", "+780m水平水仓进水口", "+780m", "水仓进水口", "堰测法"),
    ("WS-04", "+720m水平主出水点", "+720m", "出水点", "容积法"),
    ("WS-05", "+720m水平排水沟", "+720m", "排水沟", "堰测法"),
    ("WS-06", "+720m水平水仓进水口", "+720m", "水仓进水口", "堰测法"),
    ("WS-07", "主斜井井底水窝", "井底", "出水点", "容积法"),
    ("WS-08", "风井井底排水沟", "井底", "排水沟", "堰测法"),
]


def build_sheet(ws, mine_name, sheet_title, headers, widths, nrows=25, left_cols=()):
    ncol = len(headers)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    c = ws.cell(row=1, column=1, value=f"{mine_name} {sheet_title}")
    c.font = title_font
    c.alignment = center
    ws.row_dimensions[1].height = 28
    for i, (name, w) in enumerate(zip(headers, widths), start=1):
        cell = ws.cell(row=2, column=i, value=name)
        cell.font = hdr_font
        cell.fill = hdr_fill
        cell.alignment = center
        cell.border = border
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[2].height = 30
    for r in range(3, 3 + nrows):
        for i in range(1, ncol + 1):
            cell = ws.cell(row=r, column=i)
            cell.font = cell_font
            cell.border = border
            cell.alignment = left if i in left_cols else center
    ws.freeze_panes = "A3"


def build(mine_name, out_dir):
    wb = Workbook()

    # ---- Sheet 1: 涌水量测定记录表 ----
    ws1 = wb.active
    ws1.title = "涌水量测定记录表"
    headers1 = [
        "序号", "测定日期", "测定时间",
        "测点编号", "测点位置", "所在水平/中段", "测点类型",
        "测定方法", "涌水量(m³/h)", "水温(℃)",
        "水质观察（颜色/浑浊度/气味）",
        "测定人", "记录人", "备注",
    ]
    widths1 = [6, 12, 10, 10, 20, 14, 12, 12, 14, 10, 28, 10, 10, 18]
    build_sheet(ws1, mine_name, "矿井涌水量测定记录表", headers1, widths1,
                nrows=30, left_cols=(5, 11, 14))

    # ---- Sheet 2: 涌水量变化趋势分析表 ----
    ws2 = wb.create_sheet("涌水量变化趋势分析")
    headers2 = [
        "序号", "测点编号", "测点位置",
        "上月涌水量(m³/h)", "本月涌水量(m³/h)",
        "变化量(m³/h)", "变化率(%)",
        "变化趋势", "是否异常",
        "原因分析", "应对措施",
        "责任人", "完成期限",
    ]
    widths2 = [6, 10, 20, 16, 16, 14, 12, 12, 10, 28, 28, 10, 14]
    build_sheet(ws2, mine_name, "涌水量变化趋势分析表", headers2, widths2,
                nrows=20, left_cols=(3, 10, 11))

    # 预填测点编号和位置（趋势分析表）
    for idx, (code, loc, _, _, _) in enumerate(TYPICAL_POINTS):
        r = 3 + idx
        ws2.cell(row=r, column=1, value=idx + 1)
        ws2.cell(row=r, column=2, value=code)
        ws2.cell(row=r, column=3, value=loc)

    # ---- Sheet 3: 测水点台账 ----
    ws3 = wb.create_sheet("测水点台账")
    headers3 = [
        "序号", "测点编号", "测点位置", "所在水平/中段",
        "测点类型", "测定方法",
        "正常涌水量参考值(m³/h)", "建立日期", "备注",
    ]
    widths3 = [6, 10, 22, 14, 12, 12, 22, 14, 18]
    build_sheet(ws3, mine_name, "矿井测水点台账", headers3, widths3,
                nrows=20, left_cols=(3, 9))

    # 预填典型测水点
    for idx, (code, loc, level, ptype, method) in enumerate(TYPICAL_POINTS):
        r = 3 + idx
        ws3.cell(row=r, column=1, value=idx + 1)
        ws3.cell(row=r, column=2, value=code)
        ws3.cell(row=r, column=3, value=loc)
        ws3.cell(row=r, column=4, value=level)
        ws3.cell(row=r, column=5, value=ptype)
        ws3.cell(row=r, column=6, value=method)

    # ---- Sheet 4: 测定说明与依据 ----
    ws4 = wb.create_sheet("测定说明")
    ws4.merge_cells("A1:F1")
    c = ws4.cell(row=1, column=1, value=f"{mine_name} 涌水量测定说明")
    c.font = title_font
    c.alignment = center
    ws4.row_dimensions[1].height = 28

    notes = [
        "",
        "一、测定依据",
        "  1. 《金属非金属矿山安全规程》(GB 16423-2020) 第6章 防排水",
        "  2. 《矿井水文地质规程》(GB/T 12719-2021)",
        "  3. 矿安〔2024〕75号 关于加强非煤矿山水害防治工作的通知",
        "",
        "二、测定方法",
        "  1. 容积法：适用于涌水量较小（<1 m³/h）的出水点，用已知容积容器接水计时",
        "  2. 堰测法：适用于排水沟、水仓进水口，通过三角堰/矩形堰过流水位计算流量",
        "  3. 流速仪法：适用于排水沟断面规则、水流较均匀的测点",
        "  4. 浮标法：适用于断面不规则或流速较大的明渠，浮标系数取0.7~0.9",
        "",
        "三、测定频率",
        "  · 正常生产期间：每月至少测定1次（每月26日前完成）",
        "  · 雨季（5月~9月）：每月至少测定2次，暴雨后加测",
        "  · 发现涌水量异常增大时：立即加测并报告",
        "",
        "四、水质观察要点",
        "  · 颜色：正常为无色或浅灰；变黄/变红可能含铁锰；变白可能含石灰岩溶蚀",
        "  · 浑浊度：突然变浑浊可能为顶板冒落或溃砂前兆",
        "  · 气味：异常腥臭可能为老空水；硫化氢味可能为含硫矿层水",
        "  · 温度：水温骤升可能为深部热水或采空区积水",
        "",
        "五、异常处置",
        "  1. 涌水量较上月增大≥20%：分析原因，加强观测，报告矿调度室",
        "  2. 涌水量较上月增大≥50%：立即停止受影响区域作业，撤出人员，启动应急响应",
        "  3. 水质异常（变浑浊/变色/异味）：立即取样化验，排查水源，评估水害风险",
        "  4. 新增出水点：及时编录，补充测水点台账，纳入定期监测",
        "",
        "六、记录要求",
        "  · 测定数据现场记录，不得事后补填；测定人、记录人须签字",
        "  · 测定记录表每月归档，保存期不少于3年",
        "  · 趋势分析表需附简要文字分析，经矿技术负责人审核签字",
    ]
    for i, text in enumerate(notes, start=2):
        ws4.merge_cells(start_row=i, start_column=1, end_row=i, end_column=6)
        cell = ws4.cell(row=i, column=1, value=text)
        if text and text[0] in "一二三四五六" and text[1] == "、":
            cell.font = Font(name="仿宋", size=11, bold=True)
        else:
            cell.font = Font(name="仿宋", size=10)
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws4.column_dimensions["A"].width = 12
    for col in "BCDEF":
        ws4.column_dimensions[col].width = 18

    # 生成文件
    now = datetime.now()
    date_str = f"{now.year}年{now.month}月"
    os.makedirs(out_dir, exist_ok=True)
    filename = f"{mine_name}{date_str}涌水量测定记录表.xlsx"
    # 安全文件名
    illegal = set('\\/:*?"<>|')
    filename = "".join(c if c not in illegal else "_" for c in filename)
    out = os.path.join(out_dir, filename)
    wb.save(out)
    return out


from common import run_cli


def main():
    run_cli(build, dependency="openpyxl", dependency_pip="openpyxl")


if __name__ == "__main__":
    main()
