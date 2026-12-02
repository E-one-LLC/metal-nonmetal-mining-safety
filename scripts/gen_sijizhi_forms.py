#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
四机制配套表单包生成脚本（Word）
功能：生成金属非金属矿山"四机制"配套表单包（7类表单），去企业化空白模板。
用法：
    python gen_sijizhi_forms.py <矿名> [输出目录]
    python gen_sijizhi_forms.py <矿名>
    python gen_sijizhi_forms.py <矿名> D:/output
依赖：python-docx  (pip install python-docx)

四机制：自查自改、治理跟踪督办、报告奖励、调查处理
表单清单：隐患排查计划表、现场安全检查记录表、隐患整改督办单、
         隐患整改验收销号单、隐患成因分析报告、举报受理登记台账、举报奖励审批发放表
设计依据：见 references/risk-grading-sijizhi.md
"""
import os
import sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BODY = "仿宋_GB2312"
HEAD = "黑体"
HD = "DCE6F1"   # 表头浅蓝


def set_font(run, font, size=None, bold=None):
    run.font.name = font
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts'); rPr.append(rFonts)
    for a in ('w:eastAsia', 'w:ascii', 'w:hAnsi'):
        rFonts.set(qn(a), font)
    if size is not None: run.font.size = Pt(size)
    if bold is not None: run.bold = bold


def set_cell(cell, text, font=BODY, size=10.5, bold=False,
             align=WD_ALIGN_PARAGRAPH.CENTER, valign=WD_ALIGN_VERTICAL.CENTER, shade=None):
    cell.vertical_alignment = valign
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.line_spacing = Pt(18)
    for r in list(p.runs):
        r.text = ""
    run = p.add_run(text)
    set_font(run, font, size, bold)
    if shade:
        tcPr = cell._tc.get_or_add_tcPr()
        sh = OxmlElement('w:shd')
        sh.set(qn('w:val'), 'clear'); sh.set(qn('w:fill'), shade)
        tcPr.append(sh)


def set_col_widths(table, widths):
    table.autofit = False
    for row in table.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = Cm(w)


def title(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(6)
    run = p.add_run(text)
    set_font(run, "方正小标宋简体", 18, True)


def note(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.line_spacing = Pt(18)
    run = p.add_run(text)
    set_font(run, BODY, 9)
    run.font.color.rgb = RGBColor(0x80, 0x80, 0x80)


def sign_line(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.paragraph_format.space_before = Pt(8)
    run = p.add_run(text)
    set_font(run, BODY, 10.5)


def new_page(doc):
    doc.add_page_break()


def base_doc():
    doc = Document()
    st = doc.styles['Normal']
    st.font.name = BODY; st.font.size = Pt(10.5)
    st.element.rPr.rFonts.set(qn('w:eastAsia'), BODY)
    sec = doc.sections[0]
    sec.top_margin = Cm(2.2); sec.bottom_margin = Cm(2.0)
    sec.left_margin = Cm(2.0); sec.right_margin = Cm(1.8)
    return doc


def fill_grid(table):
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        e = OxmlElement(f'w:{edge}')
        e.set(qn('w:val'), 'single'); e.set(qn('w:sz'), '6')
        e.set(qn('w:space'), '0'); e.set(qn('w:color'), '000000')
        borders.append(e)
    tblPr.append(borders)


def add_table(doc, rows, cols):
    t = doc.add_table(rows=rows, cols=cols)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    fill_grid(t)
    return t


def kv(table, row, k1, v1, k2="", v2=""):
    set_cell(table.rows[row].cells[0], k1, BODY, 10.5, True, shade=HD)
    set_cell(table.rows[row].cells[1], v1, align=WD_ALIGN_PARAGRAPH.LEFT)
    if k2:
        set_cell(table.rows[row].cells[2], k2, BODY, 10.5, True, shade=HD)
        set_cell(table.rows[row].cells[3], v2, align=WD_ALIGN_PARAGRAPH.LEFT)


def build_forms(mine_name: str, out_dir: str) -> str:
    """生成四机制配套表单包 Word 文档，返回输出路径。"""
    doc = base_doc()

    # ---------- 表1：隐患排查计划表 ----------
    title(doc, f"{mine_name}隐患排查计划表")
    note(doc, "填表单位：            年度/月份：          填表人：            ")
    t = add_table(doc, 8, 6)
    set_col_widths(t, [1.6, 4.0, 3.0, 3.2, 3.2, 2.5])
    heads = ["序号", "排查项目/系统", "排查层级(班/周/月)", "排查频次", "责任人", "备注"]
    for i, h in enumerate(heads):
        set_cell(t.rows[0].cells[i], h, HEAD, 10.5, True, shade=HD)
    samples = ["1", "主提升系统", "矿级/月", "每月1次", "机电科长", ""]
    for i, v in enumerate(samples):
        set_cell(t.rows[1].cells[i], v)
    for r in range(2, 8):
        set_cell(t.rows[r].cells[0], str(r - 0))
    note(doc, "说明：本表由安全科于每年初/每月初排定，明确“查什么、谁来查、多久查一次”，作为常态化自查依据。")
    sign_line(doc, "编制：            审核：            批准(主要负责人)：            ")

    new_page(doc)
    # ---------- 表2：现场安全检查记录表 ----------
    title(doc, f"{mine_name}现场安全检查记录表")
    t = add_table(doc, 9, 4)
    set_col_widths(t, [3.0, 6.0, 3.0, 5.5])
    kv(t, 0, "检查时间", "", "检查类别", "日查/周查/月查/专项")
    kv(t, 1, "检查地点/系统", "", "检查人员", "")
    set_cell(t.rows[2].cells[0], "发现问题及隐患描述", BODY, 10.5, True, shade=HD)
    t.rows[2].cells[1].merge(t.rows[2].cells[3])
    for r in range(3, 6):
        t.rows[r].cells[0].merge(t.rows[r].cells[3])
        set_cell(t.rows[r].cells[0], "", align=WD_ALIGN_PARAGRAPH.LEFT)
    set_cell(t.rows[6].cells[0], "是否构成重大隐患", BODY, 10.5, True, shade=HD)
    set_cell(t.rows[6].cells[1], "□是  □否（构成重大隐患须即时录入隐患数据库）", align=WD_ALIGN_PARAGRAPH.LEFT)
    t.rows[6].cells[1].merge(t.rows[6].cells[3])
    set_cell(t.rows[7].cells[0], "现场处置/整改要求", BODY, 10.5, True, shade=HD)
    t.rows[7].cells[1].merge(t.rows[7].cells[3])
    set_cell(t.rows[7].cells[1], "", align=WD_ALIGN_PARAGRAPH.LEFT)
    set_cell(t.rows[8].cells[0], "检查人签字", BODY, 10.5, True, shade=HD)
    set_cell(t.rows[8].cells[1], "")
    set_cell(t.rows[8].cells[2], "被查单位签字", BODY, 10.5, True, shade=HD)
    set_cell(t.rows[8].cells[3], "")
    note(doc, "说明：发现即记录、影像留存；构成重大事故隐患的立即录入“重大事故隐患数据库”。")

    new_page(doc)
    # ---------- 表3：隐患整改督办单 ----------
    title(doc, f"{mine_name}隐患整改督办单")
    note(doc, "督办单编号：DB-2026-        （对应隐患数据库编号：YH-2026-        ）")
    t = add_table(doc, 10, 4)
    set_col_widths(t, [3.2, 6.0, 3.0, 5.3])
    kv(t, 0, "隐患部位/系统", "", "风险等级", "□重大 □较大 □一般")
    kv(t, 1, "发现日期", "", "责任单位", "")
    set_cell(t.rows[2].cells[0], "隐患描述", BODY, 10.5, True, shade=HD)
    t.rows[2].cells[1].merge(t.rows[2].cells[3]); set_cell(t.rows[2].cells[1], "", align=WD_ALIGN_PARAGRAPH.LEFT)
    set_cell(t.rows[3].cells[0], "整改措施(五落实)", BODY, 10.5, True, shade=HD)
    t.rows[3].cells[1].merge(t.rows[3].cells[3]); set_cell(t.rows[3].cells[1], "措施、责任、资金、时限、预案：", align=WD_ALIGN_PARAGRAPH.LEFT)
    kv(t, 4, "责任人", "", "整改期限", "")
    kv(t, 5, "整改资金(元)", "", "临时管控措施", "")
    set_cell(t.rows[6].cells[0], "整改进度反馈", BODY, 10.5, True, shade=HD)
    t.rows[6].cells[1].merge(t.rows[6].cells[3]); set_cell(t.rows[6].cells[1], "", align=WD_ALIGN_PARAGRAPH.LEFT)
    set_cell(t.rows[7].cells[0], "整改状态", BODY, 10.5, True, shade=HD)
    set_cell(t.rows[7].cells[1], "□整改中 □已整改待验收 □已销号 □延期", align=WD_ALIGN_PARAGRAPH.LEFT)
    t.rows[7].cells[1].merge(t.rows[7].cells[3])
    set_cell(t.rows[8].cells[0], "挂牌督办", BODY, 10.5, True, shade=HD)
    set_cell(t.rows[8].cells[1], "重大隐患由主要负责人挂牌督办：____________", align=WD_ALIGN_PARAGRAPH.LEFT)
    t.rows[8].cells[1].merge(t.rows[8].cells[3])
    set_cell(t.rows[9].cells[0], "发单(安全科)", BODY, 10.5, True, shade=HD); set_cell(t.rows[9].cells[1], "")
    set_cell(t.rows[9].cells[2], "分管负责人", BODY, 10.5, True, shade=HD); set_cell(t.rows[9].cells[3], "")
    note(doc, "说明：安全科发单→责任人整改反馈→定期调度→超期预警升级，状态同步更新至隐患数据库。")

    new_page(doc)
    # ---------- 表4：隐患整改验收销号单 ----------
    title(doc, f"{mine_name}隐患整改验收销号单")
    note(doc, "对应隐患数据库编号：YH-2026-        督办单编号：DB-2026-        ")
    t = add_table(doc, 8, 4)
    set_col_widths(t, [3.2, 6.0, 3.0, 5.3])
    kv(t, 0, "隐患部位/系统", "", "风险等级", "")
    set_cell(t.rows[1].cells[0], "整改措施完成情况", BODY, 10.5, True, shade=HD)
    t.rows[1].cells[1].merge(t.rows[1].cells[3]); set_cell(t.rows[1].cells[1], "", align=WD_ALIGN_PARAGRAPH.LEFT)
    set_cell(t.rows[2].cells[0], "验收标准/依据", BODY, 10.5, True, shade=HD)
    t.rows[2].cells[1].merge(t.rows[2].cells[3]); set_cell(t.rows[2].cells[1], "", align=WD_ALIGN_PARAGRAPH.LEFT)
    set_cell(t.rows[3].cells[0], "验收结论", BODY, 10.5, True, shade=HD)
    set_cell(t.rows[3].cells[1], "□合格，同意销号  □不合格，退回整改", align=WD_ALIGN_PARAGRAPH.LEFT)
    t.rows[3].cells[1].merge(t.rows[3].cells[3])
    kv(t, 4, "验收人", "", "验收日期", "")
    kv(t, 5, "分管负责人", "", "销号日期", "")
    set_cell(t.rows[6].cells[0], "主要负责人(重大隐患)", BODY, 10.5, True, shade=HD)
    t.rows[6].cells[1].merge(t.rows[6].cells[3]); set_cell(t.rows[6].cells[1], "签字：", align=WD_ALIGN_PARAGRAPH.LEFT)
    set_cell(t.rows[7].cells[0], "影像/附件", BODY, 10.5, True, shade=HD)
    t.rows[7].cells[1].merge(t.rows[7].cells[3]); set_cell(t.rows[7].cells[1], "整改前后照片、检测报告等：", align=WD_ALIGN_PARAGRAPH.LEFT)
    note(doc, "说明：验收合格方可销号，重大隐患须主要负责人签字确认；不合格退回并升级督办。")

    new_page(doc)
    # ---------- 表5：隐患成因分析报告(模板) ----------
    title(doc, f"{mine_name}隐患成因分析报告")
    note(doc, "适用于反复出现、整改不力或涉险隐患的调查处理（调查处理机制）")
    t = add_table(doc, 7, 2)
    set_col_widths(t, [3.6, 13.7])
    labels = [
        ("隐患基本情况", "隐患编号、部位、发现经过、涉及风险等级："),
        ("重复/涉险情况", "是否反复出现、出现次数、是否发生涉险事件："),
        ("直接原因", "设备、环境、作业行为等直接因素："),
        ("根本原因", "制度、工艺、管理、培训、责任落实等深层因素："),
        ("责任认定与处理", "责任单位/人、处理及考核意见："),
        ("根源整改措施", "制度修订、工艺改进、培训强化等治本措施："),
        ("举一反三", "对同类隐患的排查与预防要求："),
    ]
    for i, (k, v) in enumerate(labels):
        set_cell(t.rows[i].cells[0], k, BODY, 10.5, True, shade=HD)
        set_cell(t.rows[i].cells[1], v, align=WD_ALIGN_PARAGRAPH.LEFT, valign=WD_ALIGN_VERTICAL.TOP)
    sign_line(doc, "分析组织(安全科)：        分管负责人：        矿长审批：        日期：      ")

    new_page(doc)
    # ---------- 表6：举报受理登记台账 ----------
    title(doc, f"{mine_name}隐患举报受理登记台账")
    t = add_table(doc, 7, 7)
    set_col_widths(t, [1.4, 2.6, 2.6, 4.6, 2.0, 2.2, 1.9])
    heads = ["序号", "受理日期", "举报方式", "隐患内容摘要", "核实结果", "是否入库", "受理人"]
    for i, h in enumerate(heads):
        set_cell(t.rows[0].cells[i], h, HEAD, 10, True, shade=HD)
    for r in range(1, 7):
        set_cell(t.rows[r].cells[0], str(r))
    note(doc, "说明：举报方式含电话/信箱/线上等；对举报人信息严格保密；查实隐患须录入数据库并挂钩奖励。")

    new_page(doc)
    # ---------- 表7：举报奖励审批发放表 ----------
    title(doc, f"{mine_name}隐患举报奖励审批发放表")
    t = add_table(doc, 8, 2)
    set_col_widths(t, [3.6, 13.7])
    labels = [
        ("对应举报登记序号", ""),
        ("举报隐患内容", ""),
        ("核实情况(是否属实、风险等级)", ""),
        ("拟奖励金额(元)/方式", ""),
        ("安全科意见", "经办：            日期："),
        ("财务审核", "审核：            日期："),
        ("主要负责人审批", "签字：            日期："),
        ("领取确认", "领取人(可匿名代领)：        日期："),
    ]
    for i, (k, v) in enumerate(labels):
        set_cell(t.rows[i].cells[0], k, BODY, 10.5, True, shade=HD)
        set_cell(t.rows[i].cells[1], v, align=WD_ALIGN_PARAGRAPH.LEFT, valign=WD_ALIGN_VERTICAL.TOP)
    note(doc, "说明：报告奖励机制的兑现凭证，做到有受理、有核实、有审批、有发放、有签领，全程留痕。")

    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, f"{mine_name}四机制配套表单包.docx")
    doc.save(out)
    return out


from common import run_cli


def main():
    run_cli(build_forms, dependency="docx", dependency_pip="python-docx")


if __name__ == "__main__":
    main()
