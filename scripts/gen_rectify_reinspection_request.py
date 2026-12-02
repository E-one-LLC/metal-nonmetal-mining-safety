# -*- coding: utf-8 -*-
"""
责令限期整改指令书「整改完成情况及申请复查验收」请示（上行文）生成器
文种：请示（批件，一文一事，不得夹带请示事项之外内容）
依据：《安全生产事故隐患排查治理暂行规定》（安监总局令第16号）
      第十六条 生产经营单位在接到责令限期整改指令后，应按期整改并申请复查。
适用：收到属地应急管理局《责令限期整改指令书》后，按期完成整改、申请复查验收。
格式参照本矿已印发范本：某司发〔2026〕19号《…复查验收暨…复工验收申请的请示》。

用法：python gen_rectify_reinspection_request.py [输出目录]
默认输出：当前目录下生成 docx
"""
import sys, os
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ============ 本矿参数（按需修改） ============
COMPANY      = "某某矿业有限公司"          # 公司全称（落款/版头）
FILE_HEADER  = "某某矿业有限公司文件"       # 红头
DOC_NO       = "某司发〔2026〕〔  〕号"         # 文号（序号由办公室填，红字）
ISSUER       = "签发人：〔  〕"                    # 签发人（主要负责人，红字）
BUREAU       = "XX县应急管理局"                 # 主送机关
COPY_TO      = "XX乡（镇）人民政府"                   # 抄送
PRINT_OFFICE = "某某矿业有限公司办公室"     # 印发机关

INSPECTION_DATE = "2026年6月9日"                  # 检查/下达指令书日期
INS_NO          = "（X）应急责改〔2026〕（矿山）26号"  # 指令书文号
FINISH_DATE     = "2026年6月20日"                  # 整改完成日期
APPLY_DATE      = "2026年6月21日"                  # 申请复查日期（落款）
LEADER          = "〔主要负责人 姓名〕"            # 整改工作牵头人（红字可填）

# 整改完成情况：逐条对应指令书 1~N 项
# (指令序号, 指令书原文问题, 整改措施+验收结论)
ITEMS = [
    ("1", "混合气体检测记录表应补充采掘回风中的测定数据",
     "已按《金属非金属矿山安全规程》（GB 16423-2020）及检测规范，对采掘工作面、回风巷补测混合气体（CH₄、CO、CO₂、O₂、NO₂等）浓度数据，"
     "完善《混合气体检测记录表》，做到每班检测、数据真实、记录完整，并与原记录合并归档，经矿验收合格。"),
    ("2", "+850m 密闭墙未建立台账",
     "已对+850m 密闭墙建立《密闭墙管理台账》，载明砌筑时间、墙体厚度、质量状况、观测孔及放水管设置、日常巡查与气体观测记录，"
     "明确管理责任人，落实定期巡查，经矿验收合格。"),
    ("3", "主斜井风速传感器数据与实际数据误差较大，未调校",
     "已对主斜井风速传感器进行调校/检定〔委托有资质机构/由矿监测监控维护人员按规程校准〕，调校后传感器示值误差符合规定，"
     "留存调校记录及合格证（编号«  »），经矿验收合格。"),
    ("4", "密闭墙观测孔、放水管安设管理不规范",
     "已按密闭墙管理规范对观测孔、放水管进行整改：观测孔位置、规格、封堵及标识符合要求，放水管安设坡度、引出及放水标识规范，"
     "做到便于观测、放水、防漏风，并建立管理记录，经矿验收合格。"),
    ("5", "+850m 中段、人行天井风门只有一正一反，应增加一正一反两道风门",
     "已按通风系统安全要求，在+850m 中段、人行天井增设风门，做到两道“一正一反”风门齐全、开闭灵活、连锁可靠，"
     "满足风流控制与反风要求，经矿验收合格。"),
    ("6", "测风记录台账中只记录了一次，应为三次取平均值",
     "已按《金属非金属矿山安全规程》每旬测风一次、每次测风取三次读数取平均值的要求，补充完善《测风记录台账》，"
     "做到测风频次、取值方法符合规定，数据可追溯，经矿验收合格。"),
]

ATTACHMENTS = [
    "《（X）应急责改〔2026〕（矿山）26号 隐患整改验收记录》",
    "整改佐证材料（整改前后对比照片、检测/测风/密闭墙台账复印件、风速传感器调校合格证等）",
]

# ============ 字体 / 版式 ============
F_TITLE = "方正小标宋_GBK"
F_BODY  = "方正仿宋_GBK"
F_H1    = "黑体"
F_H2    = "楷体_GB2312"
RED = RGBColor(0xFF, 0, 0)
RED_VAR = RGBColor(0xEE, 0x00, 0x00)   # 红字变量（待填）

def set_font(run, ea, asc, size, bold=False, color=None):
    run.font.size = Pt(size)
    run.bold = bold
    run.font.name = asc
    if color is not None:
        run.font.color.rgb = color
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.append(rFonts)
    rFonts.set(qn('w:eastAsia'), ea)
    rFonts.set(qn('w:ascii'), asc)
    rFonts.set(qn('w:hAnsi'), asc)

import re
def body_para(doc, text, font=F_BODY, size=16, bold=False, indent_chars=2,
              align=WD_ALIGN_PARAGRAPH.JUSTIFY, space=30, color=None):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = Pt(space)
    pf.line_spacing_rule = 4
    pf.alignment = align
    if indent_chars:
        pf.first_line_indent = Pt(size * indent_chars)
    if text:
        r = p.add_run(text)
        set_font(r, font, font, size, bold, color)
    return p

def render_mixed(p, text, font=F_BODY, size=16, bold=False, color=None):
    """将文本中的 «…» 段渲染为红字（待填变量），其余黑色。
    注意：指令书文号（X）应急责改〔2026〕（矿山）26号 中的 〔〕 为固定引用，保持黑字。"""
    for part in re.split(r'(«[^»]*»)', text):
        if not part:
            continue
        is_red = part.startswith('«') and part.endswith('»')
        txt = part[1:-1] if is_red else part
        r = p.add_run(txt)
        set_font(r, font, font, size, bold, RED_VAR if is_red else color)

def red_line(doc):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = Pt(6)
    pPr = p._p.get_or_add_pPr()
    pbdr = OxmlElement('w:pBdr')
    b = OxmlElement('w:bottom')
    b.set(qn('w:val'), 'single'); b.set(qn('w:sz'), '12')
    b.set(qn('w:space'), '1');     b.set(qn('w:color'), 'FF0000')
    pbdr.append(b); pPr.append(pbdr)
    return p

def build():
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin, sec.bottom_margin = Cm(3.7), Cm(3.5)
    sec.left_margin, sec.right_margin = Cm(2.8), Cm(2.6)

    # 红头
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = Pt(30)
    set_font(p.add_run(FILE_HEADER), F_TITLE, F_TITLE, 22, False, RED)

    # 文号 / 签发人（红字变量）
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = Pt(30)
    p.paragraph_format.tab_stops.add_tab_stop(Cm(15.4), WD_TAB_ALIGNMENT.RIGHT)
    set_font(p.add_run(DOC_NO + "\t" + ISSUER), F_BODY, F_BODY, 16, False, RED_VAR)
    red_line(doc)

    # 标题（三行）
    for line in ["某某矿业有限公司",
                 f"关于{INS_NO}责令限期整改指令书",
                 "整改完成情况及申请复查验收的请示"]:
        p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = Pt(32)
        set_font(p.add_run(line), F_TITLE, F_TITLE, 22)

    doc.add_paragraph().paragraph_format.line_spacing = Pt(6)

    # 主送
    body_para(doc, BUREAU + "：", indent_chars=0)

    # 引言
    p = body_para(doc, "", indent_chars=2)
    render_mixed(p,
        f"{INSPECTION_DATE}，{BUREAU}对我矿开展安全检查，下达《责令限期整改指令书》{INS_NO}，"
        f"指出{FINISH_DATE}前须整改的{len(ITEMS)}项安全问题。我矿成立隐患整改工作领导小组（牵头人«主要负责人 姓名»），"
        "制定整改方案，落实资金与材料，明确整改责任与时限，逐项组织整改。现将整改完成情况报告如下。")

    # 一、整改完成情况（逐条对应指令书 1~N）
    body_para(doc, "一、整改完成情况", font=F_H1, bold=True)
    cn = "一二三四五六七八九十"
    for idx, (no, problem, measure) in enumerate(ITEMS):
        p = body_para(doc, "", indent_chars=2)
        r1 = p.add_run(f"（{cn[idx]}）第{no}项 {problem}：")
        set_font(r1, F_H2, F_H2, 16, True)
        render_mixed(p, measure, F_BODY, 16)

    # 二、佐证材料
    body_para(doc, "二、佐证材料", font=F_H1, bold=True)
    for i, a in enumerate(ATTACHMENTS, 1):
        body_para(doc, f"（{cn[i-1]}）{a}", font=F_H2)

    # 三、申请复查验收
    body_para(doc, "三、申请复查验收", font=F_H1, bold=True)
    body_para(doc,
        f"上述{len(ITEMS)}项问题已于{FINISH_DATE}前按期完成整改，并经我矿自查验收合格、确认符合有关法律法规规章和标准规定要求。"
        f"特申请{BUREAU}到我矿对整改情况进行复查验收。")
    body_para(doc, "特此申请！")

    # 附件
    body_para(doc, "附件：", indent_chars=2)
    for i, a in enumerate(ATTACHMENTS, 1):
        body_para(doc, f"{'一二三四五六七八九十'[i-1]}、{a}", indent_chars=2)

    # 落款
    for t in [COMPANY, APPLY_DATE]:
        p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.line_spacing = Pt(30)
        p.paragraph_format.right_indent = Cm(0.8)
        set_font(p.add_run(t), F_BODY, F_BODY, 16)

    # 抄送 / 印发
    for t in [f"抄送：{COPY_TO}", f"{PRINT_OFFICE}      {APPLY_DATE}印发"]:
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = Pt(24)
        set_font(p.add_run(t), F_BODY, F_BODY, 12)
    return doc

if __name__ == "__main__":
    outdir = sys.argv[1] if len(sys.argv) > 1 else os.getcwd()
    os.makedirs(outdir, exist_ok=True)
    out = os.path.join(outdir, "关于（X）应急责改〔2026〕（矿山）26号责令限期整改指令书整改完成情况及申请复查验收的请示.docx")
    build().save(out)
    print("SAVED:", out)
