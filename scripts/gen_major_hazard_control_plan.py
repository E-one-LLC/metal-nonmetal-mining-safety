# -*- coding: utf-8 -*-
"""
生成《生产安全重大事故隐患治理方案》固定模板（金属非金属矿山 / 非煤矿山）。

用法（遵循技能包 build(mine_name, out_dir) 约定）：
    python gen_major_hazard_control_plan.py <矿名> [输出目录] [--vars 变量.json] [--asset]

说明：
- 不传 --vars：生成“去企业化”空白模板，变量处以红色〔……〕占位，使用时逐项填写。
- 传 --vars：按 JSON 填入变量（企业/矿山/排查来源/排查日期/主要负责人及各副矿长姓名/
  矿山基本情况各批复文号/隐患条数/完成期限/编制部门与时间等），其余未给变量保留红色占位。
- --asset：生成技能包内置空白模板 major-hazard-control-plan-template.docx（去企业化，红色占位）。

与一般隐患方案的区别（重大事故隐患法定要求更高）：
- 必须成立治理领导小组（16号令第十五条：重大隐患由主要负责人组织制定并实施治理方案，
  明确负责治理的机构与人员）；
- 实行挂牌督办、治理情况公示（矿安渝〔2024〕22号 闭环管理）；
- 治理完成后应当进行治理后评估（16号令第十八条：可组织技术论证或委托安评机构）；
- 销号须经属地监管部门复查同意（矿安渝〔2024〕22号）；
- 发现重大事故隐患应及时报告（16号令第十四条）。
- 经费依据纠正为《企业安全生产费用提取和使用管理办法》（财资〔2022〕136号）第五条 使用范围
  （原方案误引第十二条，第十二条为提取标准而非使用范围）。
- 通风类整改执行标准优先引用 KA 30-2026《金属非金属地下矿山通风技术规范》
  （2026-03-01 实施，替代 AQ 2013-2008），并与 GB 16423-2020 配套。

格式约定（与一般隐患模板一致）：
- 封面标题：方正小标宋_GBK 22pt 居中
- 正文标题：16pt 加粗 左对齐
- 正文：16pt 左对齐
- 每次排查须填写的变量：红色（EE0000）
"""
import sys
import os
import json
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

FONT_TITLE = "方正小标宋_GBK"
FONT_BODY = "Times New Roman"
RED = RGBColor(0xEE, 0x00, 0x00)

# 变量占位（去企业化，红色填写）
PLACE = {
    "COMPANY": "〔企业全称，如：某某矿业有限公司〕",
    "MINE": "〔矿山全称，如：XX矿区XX一井〕",
    "SOURCE": "〔排查来源，如：2026年4月自查 / 接（X）应急责改〔2026〕（矿山）×号 检查发现〕",
    "INSPECT_DATE": "〔排查日期，如：2026年4月9日〕",
    "MAIN_PERSON": "〔主要负责人姓名〕",
    "CHIEF_ENG": "〔总工程师姓名〕",
    "SAFE_VICE": "〔安全副矿长姓名〕",
    "PROD_VICE": "〔生产副矿长姓名〕",
    "ELEC_VICE": "〔机电副矿长姓名〕",
    "HAZARD_N": "〔隐患条数〕",
    "MINE_TYPE": "〔建设/生产〕",
    "MINE_METHOD": "〔地下/露天〕",
    "ORE_TYPE": "〔矿种，如：毒重石矿〕",
    "SCALE": "〔规模，如：3〕",
    "APPROVE_ORG1": "〔批复机关，如：重庆市应急管理局〕",
    "APPROVE_FILE1": "〔批复文件名称，如：关于××矿（扩建）安全设施设计的批复〕",
    "APPROVE_NO1": "〔批复文号，如：渝应急非煤复〔2025〕9号〕",
    "APPROVE_DATE1": "〔批复日期〕",
    "BUILD_TERM": "〔施工期限，如：12个月〕",
    "DELAY_DATE": "〔延期日期〕",
    "DELAY_ORG": "〔延期机关，如：XX县应急管理局〕",
    "DELAY_FILE": "〔延期文件名称〕",
    "DELAY_NO": "〔延期文号，如：城应急发〔2026〕5号〕",
    "DELAY_LEN": "〔延期时长，如：3个月〕",
    "DELAY_DEADLINE": "〔工期截止日，如：2026年6月20日〕",
    "HAZARD_DESC": "〔隐患名称，如：现有自备电源不能正常启动〕",
    "HAZARD_DESC2": "〔隐患名称二，如：201矿房回风天井转弯位置未设置平台〕",
    "HAZARD_DETAIL": "〔隐患具体情形、违反的法规标准条款、可能导致后果，并依据矿安〔2022〕88号 第×条 判定为重大事故隐患〕",
    "HAZARD_DETAIL2": "〔隐患二具体情形、违反条款、后果及88号判定条款〕",
    "GOAL1": "〔治理目标一，如：修复自备电源，确保外部断电时能迅速启动，容量满足全部一级负荷〕",
    "GOAL2": "〔治理目标二，如：在××位置修筑通行平台及扶手，确保该安全出口畅通〕",
    "RISK1": "〔主要风险一，如：供电不可靠导致淹井〕",
    "RISK2": "〔主要风险二，如：通道不畅导致逃生受阻〕",
    "TASK1": "〔治理任务一，如：组织专业技术人员全面检修自备电源并带负荷试运行〕",
    "TASK2": "〔治理任务二，如：按规范修筑通行平台并安装防护栏杆及扶手〕",
    "STD_REF": "〔相关标准/规范，如：《金属非金属矿山安全规程》（GB 16423-2020）；通风类优先执行 KA 30-2026《金属非金属地下矿山通风技术规范》〕",
    "MEASURE1": "〔整改措施一，含执行标准，如：更换损坏配件、储备燃油、定期空载及带负荷试运行〕",
    "MEASURE2": "〔整改措施二，含执行标准，如：修筑混凝土/钢结构平台，宽×满足通行，边缘设≥1.2m防护栏杆及扶手〕",
    "ITEM1": "〔经费项目一，如：自备电源维修保养〕",
    "COST1": "〔费用构成，如：配件0.8万元、燃油及调试0.2万元〕",
    "AMT1": "〔金额，如：1.0〕",
    "ITEM2": "〔经费项目二，如：回风天井转弯平台修筑〕",
    "COST2": "〔费用构成，如：清堵0.3万元、材料0.5万元、人工0.7万元〕",
    "AMT2": "〔金额，如：1.5〕",
    "MAT1": "〔物资一，如：发电机组维修配件〕",
    "MAT2": "〔物资二，如：钢材、混凝土〕",
    "COMPLETE_DEADLINE": "〔完成期限，如：2026年5月10日〕",
    "REQ1": "〔治理要求一，如：自备电源随时可正常启动，带负荷试运行指标正常〕",
    "REQ2": "〔治理要求二，含执行标准，如：平台牢固稳定，栏杆≥1.2m，满足安全出口要求〕",
    "PROJ1": "〔施工/整改项目，如：天井平台施工质量与检修质量管控〕",
    "SCENE1": "〔封闭/施工区域，如：201矿房回风天井转弯处施工区域〕",
    "SCENE2": "〔检修区域，如：自备电源检修区域〕",
    "ACCIDENT": "〔事故类型，如：触电/高处坠落〕",
    "RESCUE_EQ": "〔救援装备，如：绝缘工具、担架〕",
    "DEPTS": "〔相关部门，如：安全环保科、生产技术科〕",
    "COMPILE_DEPT": "〔编制部门，如：安全环保科〕",
    "REVIEWER": "〔审核人〕",
    "APPROVER": "〔审批人〕",
    "COMPILE_DATE": "〔编制时间，如：2026年4月9日〕",
    "ATTACH": "〔附件：重大事故隐患整改情况验收表〕",
}

VARS = {}


def set_run_font(run, size_pt, bold=False, font=FONT_BODY, red=False):
    run.font.name = font
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.append(rf)
    rf.set(qn("w:ascii"), font)
    rf.set(qn("w:hAnsi"), font)
    rf.set(qn("w:eastAsia"), font)
    if red:
        run.font.color.rgb = RED


def add_para(doc, segments, size_pt, bold, align, font=FONT_BODY):
    """segments: list of (raw_text, red, token_or_None)"""
    p = doc.add_paragraph()
    p.alignment = align
    for raw, red, token in segments:
        if token:
            text = PLACE[token] if token not in VARS else VARS[token]
        else:
            text = raw
        run = p.add_run(text)
        set_run_font(run, size_pt, bold, font, red)
    return p


def add_empty(doc, align=WD_ALIGN_PARAGRAPH.LEFT):
    p = doc.add_paragraph()
    p.alignment = align
    return p


def add_table_borders(tbl):
    tblPr = tbl._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement("w:%s" % edge)
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "4")
        e.set(qn("w:space"), "0")
        e.set(qn("w:color"), "#888888")
        borders.append(e)
    tblPr.append(borders)


def style_cell(cell, size_pt=10.5, bold=False):
    for p in cell.paragraphs:
        for run in p.runs:
            run.font.size = Pt(size_pt)
            run.font.name = "Times New Roman"
            run.font.bold = bold
            rpr = run._element.get_or_add_rPr()
            rf = rpr.find(qn("w:rFonts"))
            if rf is None:
                rf = OxmlElement("w:rFonts")
                rpr.append(rf)
            rf.set(qn("w:ascii"), "Times New Roman")
            rf.set(qn("w:hAnsi"), "Times New Roman")
            rf.set(qn("w:eastAsia"), "Times New Roman")


def add_citation_table(doc):
    """附录：主要法规标准依据（重大隐患治理方案引用备查）。"""
    doc.add_paragraph()
    h = doc.add_paragraph("附录：重大事故隐患治理方案 主要法规标准依据")
    for run in h.runs:
        run.bold = True
        run.font.size = Pt(13)
    rows = [
        ["法规 / 标准", "文号 / 编号", "在方案中的用途"],
        ["安全生产事故隐患排查治理暂行规定", "安监总局令第16号（现行有效）", "重大隐患治理方案、后评估（第十八条）、发现即报（第十四条）"],
        ["金属非金属矿山重大事故隐患判定标准", "矿安〔2022〕88号", "隐患判定与逐条对应（二、隐患基本情况）"],
        ["金属非金属矿山重大事故隐患判定标准补充情形", "矿安〔2024〕41号", "88号补充，新增地下/露天/尾矿库8种重大隐患情形"],
        ["企业安全生产费用提取和使用管理办法", "财资〔2022〕136号 第五条", "治理经费列支依据（使用范围，含事故隐患排查治理支出）"],
        ["重庆矿山安全生产闭环管理要求", "矿安渝〔2024〕22号", "挂牌督办、公示、五落实、监管复查销号"],
        ["进一步强化非煤矿山重大事故隐患动态清零工作的通知", "矿安〔2024〕116号", "一库三机制总要求；挂牌督办与警示牌（六）、整改闭环（三）、验收销号（七）"],
        ["关于进一步加强矿山企业安全生产主体责任落实的指导意见", "矿安〔2026〕77号（2026-06）", "主体责任纲领；一库四机制、主要负责人每月排查、五落实（五到位）、每季度报告"],
        ["金属非金属地下矿山通风技术规范", "KA 30-2026（2026-03-01 实施）", "通风类整改执行标准（替代 AQ 2013-2008）"],
        ["金属非金属矿山安全规程", "GB 16423-2020", "通用安全整改执行标准"],
    ]
    tbl = doc.add_table(rows=len(rows), cols=3)
    for ri, row in enumerate(rows):
        for ci, val in enumerate(row):
            cell = tbl.cell(ri, ci)
            cell.text = val
            style_cell(cell, 10.5, ri == 0)
    add_table_borders(tbl)
    note = doc.add_paragraph(
        "注：引用前请核对上述法规标准是否已被替代或修订；重大隐患治理应同步执行“一患一策、"
        "挂牌督办、治理后评估、监管复查销号”闭环要求。本方案配套落实矿安〔2024〕116号“一库三机制”，"
        "并衔接矿安〔2026〕77号升级的“一库四机制”（增加报告奖励机制）："
        "企业应同步建立重大事故隐患内部报告奖励制度、包含外包单位的隐患排查治理制度、逐级排查治理责任制并考核"
        "（116号（一）、77号）；将治理情况纳入季度统计分析报告，于下一季度15日前报属地非煤矿山安全监管部门（116号（四））；"
        "对反复发生或长期存在且具有现实危险性的重大事故隐患，按116号（八）~（十）组织调查并追责。"
    )
    for run in note.runs:
        run.font.size = Pt(9)
        run.font.name = "Times New Roman"


def build(out_path):
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = FONT_BODY
    normal.font.size = Pt(16)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), FONT_BODY)

    C = WD_ALIGN_PARAGRAPH.CENTER
    L = WD_ALIGN_PARAGRAPH.LEFT

    # ===== 封面 =====
    add_para(doc, [("", False, "COMPANY")], 22, False, C, FONT_TITLE)
    add_para(doc, [("", False, "MINE")], 22, False, C, FONT_TITLE)
    for _ in range(2):
        add_empty(doc, C)
    add_para(doc, [("", True, "SOURCE")], 18, False, C, FONT_TITLE)
    add_para(doc, [("生产安全重大事故隐患治理方案", False, None)], 22, False, C, FONT_TITLE)
    add_empty(doc, C)
    for _ in range(4):
        add_empty(doc, L)
    # 编制信息块
    add_para(doc, [("编制部门：   ", False, None), ("", True, "COMPILE_DEPT")], 16, False, L)
    add_para(doc, [("审    核：   ", False, None), ("", True, "REVIEWER")], 16, False, L)
    add_para(doc, [("审    批：   ", False, None), ("", True, "APPROVER")], 16, False, L)
    add_empty(doc, L)
    add_para(doc, [("编制时间： ", False, None), ("", True, "COMPILE_DATE")], 16, False, L)
    add_empty(doc, L)

    # ===== 会审意见 =====
    add_para(doc, [("隐患治理方案会审意见", False, None)], 16, True, L)
    for _ in range(5):
        add_empty(doc, L)
    add_para(doc, [("会审人员签字", False, None)], 16, True, L)
    rows = [
        ["会 审 人 员", "签     字", "日   期"],
        ["总工程师", "", ""],
        ["安全副矿长", "", ""],
        ["生产副矿长", "", ""],
        ["机电副矿长", "", ""],
        ["矿      长", "", ""],
        ["主要负责人", "", ""],
    ]
    tbl = doc.add_table(rows=len(rows), cols=3)
    for ri, row in enumerate(rows):
        for ci, val in enumerate(row):
            cell = tbl.cell(ri, ci)
            cell.text = val
            style_cell(cell, 11, ri == 0)
    add_table_borders(tbl)
    for _ in range(2):
        add_empty(doc, L)

    # ===== 前言 =====
    add_para(doc, [("前言", False, None)], 16, True, L)
    add_para(doc, [
        ("为深入贯彻落实习近平总书记关于安全生产重要指示批示精神，坚持“人民至上、生命至上”，"
         "严格执行《中华人民共和国安全生产法》《金属非金属矿山安全规程》（GB 16423-2020）等法律法规，"
         "全面落实《安全生产事故隐患排查治理暂行规定》（安监总局令第16号）、《金属非金属矿山重大事故隐患判定标准》"
         "（矿安〔2022〕88号）及其补充情形（矿安〔2024〕41号），对标《安全生产治本攻坚三年行动方案（2024—2026年）》"
         "和《国务院安委会关于防范遏制矿山领域重特大生产安全事故的硬措施》（“八条硬措施”）部署，"
         "落实《国家矿山安全监察局关于进一步强化非煤矿山重大事故隐患动态清零工作的通知》（矿安〔2024〕116号）"
         "关于重大事故隐患“一库三机制”，以及《关于进一步加强矿山企业安全生产主体责任落实的指导意见》"
         "（矿安〔2026〕77号）关于“一库四机制”、主要负责人每月牵头排查重大隐患、整改“五落实（五到位）”的要求，"
         "强化红线意识和底线思维，从根本上消除事故隐患、从根本上解决问题，全力防范非煤矿山重特大事故。", False, None),
    ], 16, False, L)
    add_para(doc, [
        ("", True, "INSPECT_DATE"),
        ("，", False, None),
        ("", True, "COMPANY"),
        ("", True, "MINE"),
        ("由主要负责人", False, None),
        ("", True, "MAIN_PERSON"),
        ("组织总工程师", False, None),
        ("", True, "CHIEF_ENG"),
        ("、安全副矿长", False, None),
        ("", True, "SAFE_VICE"),
        ("、生产副矿长", False, None),
        ("", True, "PROD_VICE"),
        ("、机电副矿长", False, None),
        ("", True, "ELEC_VICE"),
        ("，对全矿范围内开展了一次全系统、全流程、各环节、各岗位的重大事故隐患排查工作（排查来源：", False, None),
        ("", True, "SOURCE"),
        ("）。本次排查共发现重大事故隐患", False, None),
        ("", True, "HAZARD_N"),
        ("条。为加快隐患治理、尽快消除重大事故隐患、严防治理过程发生事故，确保整改责任、措施、资金、"
         "时限、预案“五落实”（即“五到位”），并严格落实重大事故隐患挂牌督办、治理后评估与监管复查销号要求，"
         "特编制本生产安全重大事故隐患治理方案。", False, None),
    ], 16, False, L)

    # ===== 一、矿山基本情况 =====
    add_para(doc, [("一、矿山基本情况", False, None)], 16, True, L)
    add_para(doc, [
        ("", True, "COMPANY"),
        ("", True, "MINE"),
        ("为", False, None),
        ("", True, "MINE_TYPE"),
        ("矿井，开采方式为", False, None),
        ("", True, "MINE_METHOD"),
        ("开采，开采矿种为", False, None),
        ("", True, "ORE_TYPE"),
        ("，生产规模为", False, None),
        ("", True, "SCALE"),
        ("万吨/年。", False, None),
        ("", True, "APPROVE_DATE1"),
        ("，", False, None),
        ("", True, "APPROVE_ORG1"),
        ("以《", False, None),
        ("", True, "APPROVE_FILE1"),
        ("》（", False, None),
        ("", True, "APPROVE_NO1"),
        ("）文件同意", False, None),
        ("", True, "MINE_TYPE"),
        ("施工，施工期限为", False, None),
        ("", True, "BUILD_TERM"),
        ("。", False, None),
        ("", True, "DELAY_DATE"),
        ("，", False, None),
        ("", True, "DELAY_ORG"),
        ("以《", False, None),
        ("", True, "DELAY_FILE"),
        ("》（", False, None),
        ("", True, "DELAY_NO"),
        ("）文件同意建设工期延期", False, None),
        ("", True, "DELAY_LEN"),
        ("，施工工期至", False, None),
        ("", True, "DELAY_DEADLINE"),
        ("止。", False, None),
    ], 16, False, L)

    # ===== 二、隐患的基本情况 =====
    add_para(doc, [("二、隐患的基本情况", False, None)], 16, True, L)
    add_para(doc, [
        ("本次治理涉及", False, None),
        ("", True, "HAZARD_N"),
        ("项重大事故隐患（依据《金属非金属矿山重大事故隐患判定标准》（矿安〔2022〕88号）及其补充情形（矿安〔2024〕41号））：", False, None),
    ], 16, False, L)
    add_para(doc, [("（一）", False, None), ("", True, "HAZARD_DESC")], 16, False, L)
    add_para(doc, [("", True, "HAZARD_DETAIL")], 16, False, L)
    add_para(doc, [("（二）", False, None), ("", True, "HAZARD_DESC2")], 16, False, L)
    add_para(doc, [("", True, "HAZARD_DETAIL2")], 16, False, L)
    add_para(doc, [
        ("（注：以上为示例两条，据实隐患条数逐项对应增删；每条均应写明情形、违反条款与88号判定依据，"
         "做到“一患一策”。）", False, None),
    ], 16, False, L)

    # ===== 三、治理的目标和任务 =====
    add_para(doc, [("三、治理的目标和任务", False, None)], 16, True, L)
    add_para(doc, [("（一）治理目标", False, None)], 16, False, L)
    add_para(doc, [("1.", False, None), ("", True, "GOAL1")], 16, False, L)
    add_para(doc, [("2.", False, None), ("", True, "GOAL2")], 16, False, L)
    add_para(doc, [("3.消除因", False, None), ("", True, "RISK1"), ("、", False, None),
                   ("", True, "RISK2"), ("等安全风险，提升矿山遏制生产安全事故的能力。", False, None)], 16, False, L)
    add_para(doc, [("（二）治理任务", False, None)], 16, False, L)
    add_para(doc, [("1.", False, None), ("", True, "TASK1")], 16, False, L)
    add_para(doc, [("2.", False, None), ("", True, "TASK2")], 16, False, L)
    add_para(doc, [
        ("3.治理完成后组织验收与治理后评估，确认隐患彻底消除、风险可控后方可申请销号。", False, None),
    ], 16, False, L)

    # ===== 四、采取的方法和措施 =====
    add_para(doc, [("四、采取的方法和措施", False, None)], 16, True, L)
    add_para(doc, [("（一）设备检修与技术测定", False, None)], 16, False, L)
    add_para(doc, [
        ("对照", False, None), ("", True, "STD_REF"),
        ("，对涉及的设备、系统进行全面排查、检修与技术测定，查明问题原因并修复。", False, None),
    ], 16, False, L)
    add_para(doc, [("（二）安装施工与整改措施", False, None)], 16, False, L)
    add_para(doc, [("1.", False, None), ("", True, "MEASURE1")], 16, False, L)
    add_para(doc, [("2.", False, None), ("", True, "MEASURE2")], 16, False, L)
    add_para(doc, [("（三）安全防护措施", False, None)], 16, False, L)
    add_para(doc, [
        ("1.施工及检修前准备：清理作业区域周边杂物，确保作业环境安全，对作业人员进行专项安全技术交底和培训；",
        False, None),
    ], 16, False, L)
    add_para(doc, [
        ("2.检修电气设备时，必须严格执行停电、验电、挂牌上锁制度；高处作业（如天井平台施工）时，"
         "作业人员必须佩戴合格的安全带、安全帽，并设置可靠的防坠锚点；", False, None),
    ], 16, False, L)
    add_para(doc, [
        ("3.使用工具、材料时应有防坠落措施，严禁上下抛掷。", False, None),
    ], 16, False, L)

    # ===== 五、治理经费和物资保障 =====
    add_para(doc, [("五、治理经费和物资保障", False, None)], 16, True, L)
    add_para(doc, [("（一）经费预算", False, None)], 16, False, L)
    add_para(doc, [
        ("1.", False, None), ("", True, "ITEM1"),
        ("：包括", False, None), ("", True, "COST1"),
        ("，小计", False, None), ("", True, "AMT1"), ("万元；", False, None),
    ], 16, False, L)
    add_para(doc, [
        ("2.", False, None), ("", True, "ITEM2"),
        ("：包括", False, None), ("", True, "COST2"),
        ("，小计", False, None), ("", True, "AMT2"), ("万元；", False, None),
    ], 16, False, L)
    add_para(doc, [
        ("3.经费来源：从企业安全生产费用中列支（依据《企业安全生产费用提取和使用管理办法》"
         "（财资〔2022〕136号）第五条 使用范围，重大事故隐患排查治理相关支出列入安全生产费用）。", False, None),
    ], 16, False, L)
    add_para(doc, [("（二）物资保障", False, None)], 16, False, L)
    add_para(doc, [
        ("提前采购", False, None), ("", True, "MAT1"),
        ("、", False, None), ("", True, "MAT2"),
        ("等材料，确保施工期间材料供应充足。", False, None),
    ], 16, False, L)

    # ===== 六、负责治理的机构和人员 =====
    add_para(doc, [("六、负责治理的机构和人员", False, None)], 16, True, L)
    add_para(doc, [("（一）治理机构", False, None)], 16, False, L)
    add_para(doc, [
        ("成立生产安全重大事故隐患治理领导小组，由矿山主要负责人任组长，安全副矿长任副组长，"
         "成员包括分管副矿长、安全环保科、生产技术科。重大事故隐患治理依法应当明确负责治理的机构与人员，"
         "并予以挂牌督办（依据矿安渝〔2024〕22号、矿安〔2024〕116号（六））。", False, None),
    ], 16, False, L)
    add_para(doc, [
        ("被挂牌督办的重大事故隐患，应按矿安〔2024〕116号（六）制作重大事故隐患警示牌并公示，"
         "警示牌标明：存在场所、主要内容、治理措施、治理目标和任务、治理期限、治理资金、责任人"
         "（本方案二~七节已分别对应上述要素）。", False, None),
    ], 16, False, L)
    add_para(doc, [("（二）人员职责", False, None)], 16, False, L)
    add_para(doc, [
        ("1.组长（主要负责人）：全面负责治理工作的统筹协调、资源保障及验收审批；", False, None),
    ], 16, False, L)
    add_para(doc, [
        ("2.副组长（安全副矿长）：监督治理过程中的安全措施落实，协调解决施工中的问题；", False, None),
    ], 16, False, L)
    add_para(doc, [
        ("3.安全环保科：负责现场安全监督，制定施工安全方案，检查作业人员防护用品佩戴情况；", False, None),
    ], 16, False, L)
    add_para(doc, [
        ("4.生产技术科：负责", False, None), ("", True, "PROJ1"),
        ("。", False, None),
    ], 16, False, L)

    # ===== 七、治理的时限和要求 =====
    add_para(doc, [("七、治理的时限和要求", False, None)], 16, True, L)
    add_para(doc, [("（一）治理时限", False, None)], 16, False, L)
    add_para(doc, [
        ("各项整改均于", False, None), ("", True, "COMPLETE_DEADLINE"),
        ("前完成（不得超过监管指令或自查承诺的限定期限）。", False, None),
    ], 16, False, L)
    add_para(doc, [("（二）治理要求", False, None)], 16, False, L)
    add_para(doc, [("1.", False, None), ("", True, "REQ1")], 16, False, L)
    add_para(doc, [("2.", False, None), ("", True, "REQ2")], 16, False, L)

    # ===== 八、安全措施和应急预案以及其他相关事项 =====
    add_para(doc, [("八、安全措施和应急预案以及其他相关事项", False, None)], 16, True, L)
    add_para(doc, [("（一）安全措施", False, None)], 16, False, L)
    add_para(doc, [
        ("1.施工前由安全环保科对作业人员进行安全培训（内容包括电气作业安全、高空作业防坠、应急救援等），方可上岗；",
        False, None),
    ], 16, False, L)
    add_para(doc, [
        ("2.天井平台施工时设置警戒区域（范围≥5m），严禁无关人员上下出入；电气检修作业必须由持证电工操作，严格落实停送电制度；",
        False, None),
    ], 16, False, L)
    add_para(doc, [
        ("3.施工期间每班对临时防护设施、用电安全及平台基础稳定性进行检查，发现异常立即停止施工并处理。",
        False, None),
    ], 16, False, L)
    add_para(doc, [("（二）应急预案", False, None)], 16, False, L)
    add_para(doc, [
        ("按照《", False, None), ("", True, "COMPANY"), ("", True, "MINE"),
        ("", True, "ACCIDENT"),
        ("现场处置方案》，明确相应事故的处置流程：事故发生后，现场人员立即切断电源、疏散人员，"
         "严禁盲目施救，同时启动应急救援小组，使用", False, None), ("", True, "RESCUE_EQ"),
        ("进行救援，并视情况拨打外部救援电话（医疗急救120、消防119、报警110）。", False, None),
    ], 16, False, L)
    add_para(doc, [("（三）其他相关事项", False, None)], 16, False, L)
    add_para(doc, [
        ("1.治理期间，", False, None), ("", True, "SCENE1"),
        ("暂时封闭，并在封闭区域设置明显警示标志（“前方施工，禁止通行”）；", False, None),
        ("", True, "SCENE2"), ("做好外部供电保障及应急准备；", False, None),
    ], 16, False, L)
    add_para(doc, [
        ("2.隐患治理严把质量关，对整改质量不过关的隐患不得验收；", False, None),
    ], 16, False, L)
    add_para(doc, [
        ("3.治理完成后，由领导小组组织", False, None), ("", True, "DEPTS"),
        ("进行验收，验收合格后形成《重大事故隐患治理验收报告》；", False, None),
    ], 16, False, L)
    add_para(doc, [
        ("4.建立隐患治理台账，记录治理过程资料，长期留存备查；", False, None),
    ], 16, False, L)
    add_para(doc, [
        ("5.重大事故隐患治理情况应当在矿区显著位置公示，接受从业人员监督（依据矿安渝〔2024〕22号）。",
        False, None),
    ], 16, False, L)
    add_para(doc, [
        ("6.重大事故隐患排除前或者排除过程中无法保证安全的，应从危险区域撤出作业人员、设置警戒标志，"
         "停产治理或者停止使用不符合安全要求的设施设备（依据矿安〔2024〕116号（三））。", False, None),
    ], 16, False, L)

    # ===== 九、治理验收、后评估与销号 =====
    add_para(doc, [("九、治理验收、后评估与销号", False, None)], 16, True, L)
    add_para(doc, [("（一）内部验收", False, None)], 16, False, L)
    add_para(doc, [
        ("治理完成后，由矿长组织总工程师、安全副矿长、机电副矿长、生产副矿长等进行初步验收。",
        False, None),
    ], 16, False, L)
    add_para(doc, [("（二）治理后评估", False, None)], 16, False, L)
    add_para(doc, [
        ("重大事故隐患治理完成后，应当进行评估（依据《安全生产事故隐患排查治理暂行规定》"
         "（安监总局令第16号）第十八条）：可由本单位技术部门组织技术论证，或委托具备资质的安全评价机构进行；"
         "评估确认隐患已消除、风险可控后，方可申请销号。", False, None),
    ], 16, False, L)
    add_para(doc, [("（三）申请销号", False, None)], 16, False, L)
    add_para(doc, [
        ("1.验收与评估通过后，形成重大隐患治理报告，由矿长签字，并向属地应急管理部门报告"
         "（重大事故隐患发现后应及时报告，依据16号令第十四条）；", False, None),
    ], 16, False, L)
    add_para(doc, [
        ("2.申请销号须经属地监管部门复查同意后方可销号（依据矿安渝〔2024〕22号 闭环管理要求）；"
         "销号后及时更新隐患台账与公示信息。", False, None),
    ], 16, False, L)

    # ===== 附：验收表 =====
    add_para(doc, [("附：", False, None), ("", True, "ATTACH")], 16, False, L)
    add_empty(doc, L)
    add_para(doc, [
        ("", True, "COMPANY"), ("", True, "MINE"),
        ("重大事故隐患整改情况验收表", False, None),
    ], 16, True, L)
    head = ["序号", "隐患名称", "整改措施", "隐患分级", "整改部门", "整改责任人",
            "整改时限", "整改情况", "验收人", "验收时间", "评估结论", "复查销号意见"]
    tbl = doc.add_table(rows=1, cols=len(head))
    tbl.cell(0, 0).text = ""
    for ci, h in enumerate(head):
        cell = tbl.cell(0, ci)
        cell.text = h
        style_cell(cell, 9, True)
    # 示例两行（与二、隐患对应，红字占位）
    for r in range(2):
        row = tbl.add_row()
        vals = [
            str(r + 1),
            PLACE["HAZARD_DESC"] if r == 0 else PLACE["HAZARD_DESC2"],
            PLACE["MEASURE1"] if r == 0 else PLACE["MEASURE2"],
            "重大",
            "〔整改部门〕",
            "〔责任人〕",
            PLACE["COMPLETE_DEADLINE"],
            "",
            "",
            "",
            "〔评估结论〕",
            "〔复查销号意见〕",
        ]
        for ci, v in enumerate(vals):
            cell = row.cells[ci]
            cell.text = v
            style_cell(cell, 9, False)
            # 红字占位
            for p in cell.paragraphs:
                for run in p.runs:
                    if run.text.startswith("〔") or run.text.startswith("(") and "〕" in run.text:
                        pass
                    if "〔" in run.text:
                        run.font.color.rgb = RED
    add_table_borders(tbl)

    # ===== 附录：法规依据 =====
    add_citation_table(doc)

    doc.save(out_path)
    return out_path


def main():
    global VARS
    args = sys.argv[1:]
    positionals = []
    vars_path = None
    out_dir = "."
    asset = False
    i = 0
    while i < len(args):
        a = args[i]
        if a == "--vars":
            vars_path = args[i + 1]
            i += 2
            continue
        elif a == "--asset":
            asset = True
            i += 1
            continue
        elif a == "--out":
            out_dir = args[i + 1]
            i += 2
            continue
        else:
            positionals.append(a)
            i += 1

    mine = positionals[0] if positionals else "（示例矿）"

    if vars_path and os.path.exists(vars_path):
        with open(vars_path, encoding="utf-8") as f:
            VARS = json.load(f)

    os.makedirs(out_dir, exist_ok=True)
    if asset:
        out = os.path.join(out_dir, "major-hazard-control-plan-template.docx")
    else:
        out = os.path.join(out_dir, f"{mine} 重大隐患治理方案 模板.docx")
    build(out)
    print("SAVED", out)


if __name__ == "__main__":
    main()
