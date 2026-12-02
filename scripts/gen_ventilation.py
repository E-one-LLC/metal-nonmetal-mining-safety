#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
矿井测风记录与报表生成脚本（Excel，多工作表）
功能：生成金属非金属矿山测风工作包（测风记录表/测风报表/测风点台账/通风系统分析/测风说明）。
用法：
    python gen_ventilation.py <矿名> [输出目录]
    python gen_ventilation.py <矿名>
依赖：openpyxl  (pip install openpyxl)
设计依据：
    · 《金属非金属矿山安全规程》(GB 16423-2020) 第6章 通风
    · 《金属非金属地下矿山通风技术规范》(KA 30-2026，2026-03-01 实施，代替 AQ 2013-2008 系列)
    · 《金属非金属矿山在用通风机系统安全检测检验规范》(AQ 2054-2016)
    · 矿安〔2024〕41号 关于加强非煤矿山安全生产工作的指导意见
测风方法：机械风表法、热式风速仪法、皮托管压差法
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
ok_fill = PatternFill("solid", fgColor="E2EFDA")    # 正常行浅绿底
thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
left = Alignment(horizontal="left", vertical="center", wrap_text=True)

# 预设典型测风点（地下矿山）
# (编号, 位置, 所在水平, 类型[进风/用风/回风/硐室], 断面形状, 参考断面积m², 参考风速m/s, 测定方法)
TYPICAL_POINTS = [
    ("W-01", "主斜井口", "井口", "进风", "半圆拱", 7.0, 2.5, "机械风表法"),
    ("W-02", "+780m水平进风巷", "+780m", "进风", "梯形", 5.5, 2.0, "机械风表法"),
    ("W-03", "+780m水平回采工作面", "+780m", "用风", "矩形", 4.0, 0.5, "热式风速仪法"),
    ("W-04", "+780m水平掘进工作面", "+780m", "用风", "矩形", 4.0, 0.4, "热式风速仪法"),
    ("W-05", "+780m水平回风巷", "+780m", "回风", "梯形", 5.0, 2.2, "机械风表法"),
    ("W-06", "+720m水平进风巷", "+720m", "进风", "梯形", 5.0, 1.8, "机械风表法"),
    ("W-07", "+720m水平掘进工作面", "+720m", "用风", "矩形", 3.8, 0.4, "热式风速仪法"),
    ("W-08", "+720m水平回风巷", "+720m", "回风", "梯形", 4.5, 2.0, "机械风表法"),
    ("W-09", "炸药库", "+780m", "硐室", "半圆拱", 4.0, 0.5, "热式风速仪法"),
    ("W-10", "绞车硐室", "+780m", "硐室", "半圆拱", 3.5, 0.4, "热式风速仪法"),
    ("W-11", "水泵房", "+720m", "硐室", "矩形", 4.0, 0.4, "热式风速仪法"),
    ("W-12", "风井回风口", "井口", "回风", "圆形", 4.5, 3.0, "机械风表法"),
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
    ws.row_dimensions[2].height = 32
    for r in range(3, 3 + nrows):
        for i in range(1, ncol + 1):
            cell = ws.cell(row=r, column=i)
            cell.font = cell_font
            cell.border = border
            cell.alignment = left if i in left_cols else center
    ws.freeze_panes = "A3"


def build(mine_name, out_dir):
    wb = Workbook()

    # ---- Sheet 1: 测风记录表 ----
    ws1 = wb.active
    ws1.title = "测风记录表"
    headers1 = [
        "序号", "测定日期", "测定时间",
        "测点编号", "测点位置", "所在水平/中段", "测点类型",
        "巷道断面形状", "断面积(m²)",
        "风速(m/s)", "风量(m³/s)", "风量(m³/min)",
        "温度(℃)", "湿度(%)", "大气压力(kPa)",
        "测定方法", "测定人", "记录人", "备注",
    ]
    widths1 = [6, 12, 10, 10, 20, 14, 10, 12, 12, 10, 12, 12, 10, 10, 14, 14, 10, 10, 20]
    build_sheet(ws1, mine_name, "矿井测风记录表", headers1, widths1,
                nrows=30, left_cols=(5, 19))

    # ---- Sheet 2: 测风报表（月度汇总分析） ----
    ws2 = wb.create_sheet("测风报表")
    headers2 = [
        "序号", "测点编号", "测点位置", "所在水平", "测点类型",
        "断面积(m²)", "实测风速(m/s)", "实测风量(m³/s)", "实测风量(m³/min)",
        "设计/标准风量(m³/min)", "风量满足情况",
        "温度(℃)", "湿度(%)",
        "风速合格性", "是否异常", "异常说明",
        "测定人", "测定日期",
    ]
    widths2 = [6, 10, 20, 12, 10, 12, 12, 12, 12, 16, 14, 10, 10, 12, 10, 24, 10, 12]
    build_sheet(ws2, mine_name, "矿井月度测风报表", headers2, widths2,
                nrows=25, left_cols=(3, 16))

    # 预填测点编号、位置等信息
    for idx, (code, loc, level, ptype, shape, area, ref_spd, _) in enumerate(TYPICAL_POINTS):
        r = 3 + idx
        ws2.cell(row=r, column=1, value=idx + 1)
        ws2.cell(row=r, column=2, value=code)
        ws2.cell(row=r, column=3, value=loc)
        ws2.cell(row=r, column=4, value=level)
        ws2.cell(row=r, column=5, value=ptype)
        ws2.cell(row=r, column=6, value=area)

    # 报表底部汇总行
    summary_row = 3 + len(TYPICAL_POINTS) + 1
    ws2.merge_cells(start_row=summary_row, start_column=1, end_row=summary_row, end_column=5)
    c = ws2.cell(row=summary_row, column=1, value="矿井通风汇总")
    c.font = Font(name="仿宋", size=11, bold=True)
    c.alignment = center
    c.border = border
    ws2.cell(row=summary_row, column=6, value="总进风量(m³/min):").font = Font(name="仿宋", size=10, bold=True)
    ws2.cell(row=summary_row, column=8, value="总回风量(m³/min):").font = Font(name="仿宋", size=10, bold=True)
    ws2.cell(row=summary_row, column=10, value="有效风量(m³/min):").font = Font(name="仿宋", size=10, bold=True)
    ws2.cell(row=summary_row, column=12, value="漏风率(%):").font = Font(name="仿宋", size=10, bold=True)
    ws2.cell(row=summary_row, column=14, value="风量供需比:").font = Font(name="仿宋", size=10, bold=True)
    for col in range(6, 19):
        ws2.cell(row=summary_row, column=col).border = border

    # 报表分析说明区域
    analysis_start = summary_row + 2
    analysis_items = [
        "通风系统分析说明：",
        "  1. 矿井总进风量与总回风量比较：两者差值应≤10%，超过则说明存在严重漏风或短路。",
        "  2. 有效风量率：用风地点实际风量之和与主扇风量的比值，应≥60%。",
        "  3. 风量供需比：矿井实际总进风量与设计需风量的比值，应在1.0~1.2之间。",
        "  4. 各用风地点风量不得低于设计需风量；掘进工作面风量不得低于4 m³/s（240 m³/min）。",
        "  5. 回采工作面风量不得低于2 m³/s（120 m³/min）。",
        "  6. 硐室风量：炸药库≥2 m³/s，机电硐室按设备散热量计算且≥1.5 m³/s。",
        "  7. 井下风速限值（GB 16423-2020）：",
        "     · 进风巷：0.25~6 m/s；回风巷：0.25~8 m/s",
        "     · 回采工作面：0.25~4 m/s；掘进工作面：0.15~4 m/s",
        "     · 硐室：0.15~4 m/s",
        "  8. 异常情况处理：风量不足或超标的地点须立即报告，查明原因并采取措施。",
    ]
    for i, text in enumerate(analysis_items):
        r = analysis_start + i
        ws2.merge_cells(start_row=r, start_column=1, end_row=r, end_column=18)
        cell = ws2.cell(row=r, column=1, value=text)
        if text.endswith("："):
            cell.font = Font(name="仿宋", size=11, bold=True)
        else:
            cell.font = Font(name="仿宋", size=10)
        cell.alignment = left

    # ---- Sheet 3: 测风点台账 ----
    ws3 = wb.create_sheet("测风点台账")
    headers3 = [
        "序号", "测点编号", "测点位置", "所在水平/中段",
        "测点类型", "巷道断面形状", "断面积(m²)",
        "设计风速(m/s)", "设计风量(m³/min)",
        "测定方法", "建立日期", "备注",
    ]
    widths3 = [6, 10, 22, 14, 10, 12, 12, 12, 14, 14, 14, 18]
    build_sheet(ws3, mine_name, "矿井测风点台账", headers3, widths3,
                nrows=20, left_cols=(3, 12))

    # 预填典型测风点
    for idx, (code, loc, level, ptype, shape, area, ref_spd, method) in enumerate(TYPICAL_POINTS):
        r = 3 + idx
        ref_flow = round(area * ref_spd * 60, 1)  # m³/min
        ws3.cell(row=r, column=1, value=idx + 1)
        ws3.cell(row=r, column=2, value=code)
        ws3.cell(row=r, column=3, value=loc)
        ws3.cell(row=r, column=4, value=level)
        ws3.cell(row=r, column=5, value=ptype)
        ws3.cell(row=r, column=6, value=shape)
        ws3.cell(row=r, column=7, value=area)
        ws3.cell(row=r, column=8, value=ref_spd)
        ws3.cell(row=r, column=9, value=ref_flow)
        ws3.cell(row=r, column=10, value=method)

    # ---- Sheet 4: 通风系统分析 ----
    ws4 = wb.create_sheet("通风系统分析")
    ws4.merge_cells("A1:F1")
    c = ws4.cell(row=1, column=1, value=f"{mine_name} 矿井通风系统分析表")
    c.font = title_font
    c.alignment = center
    ws4.row_dimensions[1].height = 28

    analysis_headers = ["序号", "分析项目", "标准/设计值", "实测值", "评价", "备注/措施"]
    analysis_widths = [6, 24, 18, 16, 12, 28]
    for i, (name, w) in enumerate(zip(analysis_headers, analysis_widths), start=1):
        cell = ws4.cell(row=2, column=i, value=name)
        cell.font = hdr_font
        cell.fill = hdr_fill
        cell.alignment = center
        cell.border = border
        ws4.column_dimensions[get_column_letter(i)].width = w
    ws4.row_dimensions[2].height = 30

    analysis_data = [
        (1, "矿井总进风量", "≥设计需风量", "", "", "根据生产规模计算需风量"),
        (2, "矿井总回风量", "≈总进风量(差≤10%)", "", "", ""),
        (3, "有效风量率", "≥60%", "", "", "用风地点实际风量/主扇风量"),
        (4, "风量供需比", "1.0~1.2", "", "", ""),
        (5, "矿井漏风率", "≤15%", "", "", "外部漏风率≤5%"),
        (6, "主通风机工况", "在设计工况点运行", "", "", "检查风压、风量、效率"),
        (7, "局部通风机运行", "连续运转、双风机自动切换", "", "", '掘进面实行"三专两闭锁"'),
        (8, "风流短路/串联通风", "禁止", "", "", "检查是否存在不合理通风"),
        (9, "通风构筑物完好性", "风门/风窗/密闭墙完好", "", "", "检查是否有损坏漏风"),
        (10, "进风井空气温度", "≤2℃(寒冷区)或设计值", "", "", "寒冷地区需设空气加热设施"),
        (11, "采掘面空气温度", "≤28℃", "", "", "超温应采取降温措施"),
        (12, "反风设施", "每年至少反风1次", "", "", "反风后风量≥正常风量40%"),
    ]
    for row_data in analysis_data:
        for col_idx, val in enumerate(row_data, start=1):
            cell = ws4.cell(row=2 + row_data[0], column=col_idx, value=val)
            cell.font = cell_font
            cell.border = border
            cell.alignment = left if col_idx in (2, 6) else center

    # ---- Sheet 5: 测风说明与依据 ----
    ws5 = wb.create_sheet("测风说明")
    ws5.merge_cells("A1:F1")
    c = ws5.cell(row=1, column=1, value=f"{mine_name} 测风工作说明")
    c.font = title_font
    c.alignment = center
    ws5.row_dimensions[1].height = 28

    notes = [
        "",
        "一、测定依据",
        "  1. 《金属非金属矿山安全规程》(GB 16423-2020) 第6章 通风",
        "  2. 《金属非金属地下矿山通风技术规范》(KA 30-2026，2026-03-01 实施，代替 AQ 2013-2008 系列)",
        "  3. 《金属非金属矿山在用通风机系统安全检测检验规范》(AQ 2054-2016)",
        "  4. 矿安〔2024〕41号 关于加强非煤矿山安全生产工作的指导意见",
        "",
        "二、测定方法",
        "  1. 机械风表法：适用于巷道断面规则、风速0.1~10 m/s的测点，采用路线法测量",
        "     · 迎面法：测风员面对风流，手持风表在断面内按线路移动",
        "     · 侧身法：测风员侧身站立，减少人体对风流的阻挡",
        "  2. 热式风速仪法：适用于低风速(0.1~5 m/s)测点，精度高但需稳定读数",
        "  3. 皮托管压差法：适用于高风速测点或通风机工况测定",
        "",
        "三、测定频率",
        "  · 正常生产期间：每月至少全面测风1次（每月26日前完成）",
        "  · 主要通风机工况：每季度至少测定1次",
        "  · 反风设施检查：每年至少1次反风演习",
        "  · 通风系统发生变化（改建/扩建/风量调节）时：及时加测",
        "",
        "四、风速限值（GB 16423-2020）",
        "  · 专用进风巷：0.25 ~ 6 m/s",
        "  · 回风巷：0.25 ~ 8 m/s",
        "  · 回采工作面：0.25 ~ 4 m/s",
        "  · 掘进工作面：0.15 ~ 4 m/s",
        "  · 硐室：0.15 ~ 4 m/s",
        "  · 通风良好区域最低风速：0.15 m/s",
        "",
        "五、风量计算",
        "  · 风量 Q = 断面积 S × 风速 V (m³/s)",
        "  · 断面积测定：丈量巷道断面尺寸，按几何形状计算",
        "    - 矩形：S = 宽 × 高",
        "    - 梯形：S = (上底 + 下底) × 高 / 2",
        "    - 半圆拱：S = (宽 ×直墙高) + π ×(宽/2)² / 2",
        "    - 圆形：S = π × r²",
        "  · 风量单位换算：1 m³/s = 60 m³/min",
        "",
        "六、异常处置",
        "  1. 风量不足（低于设计需风量）：立即查明原因（风机故障/风路堵塞/漏风增大），",
        "     采取调节风窗、增开局部通风机、修复通风构筑物等措施，必要时停止作业撤出人员。",
        "  2. 风速超标（超过上限）：可能造成粉尘飞扬、影响作业，应扩大断面或增加并联风路。",
        "  3. 风流短路/串联通风：立即停产整改，调整通风系统，消除不合理通风。",
        "  4. 温度超标（采掘面>28℃）：采取增加风量、局部降温、缩短作业时间等措施。",
        "  5. 有毒有害气体异常：配合风质检测，立即撤离人员并加强通风，排除后方可恢复作业。",
        "",
        "七、记录要求",
        "  · 测风数据现场记录，不得事后补填；测定人、记录人须签字确认",
        "  · 测风记录表每月归档，保存期不少于3年",
        "  · 测风报表须经矿技术负责人审核签字后方可归档",
        "  · 发现的重大通风问题应及时报告矿调度室并跟踪整改闭环",
    ]
    for i, text in enumerate(notes, start=2):
        ws5.merge_cells(start_row=i, start_column=1, end_row=i, end_column=6)
        cell = ws5.cell(row=i, column=1, value=text)
        if text and text[0] in "一二三四五六七" and text[1] == "、":
            cell.font = Font(name="仿宋", size=11, bold=True)
        else:
            cell.font = Font(name="仿宋", size=10)
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws5.column_dimensions["A"].width = 12
    for col in "BCDEF":
        ws5.column_dimensions[col].width = 18

    # 生成文件
    now = datetime.now()
    date_str = f"{now.year}年{now.month}月"
    os.makedirs(out_dir, exist_ok=True)
    illegal = set('\\/:*?"<>|')
    filename = f"{mine_name}{date_str}测风记录与报表.xlsx"
    filename = "".join(c if c not in illegal else "_" for c in filename)
    out = os.path.join(out_dir, filename)
    wb.save(out)
    return out


from common import run_cli


def main():
    run_cli(build, dependency="openpyxl", dependency_pip="openpyxl")


if __name__ == "__main__":
    main()
