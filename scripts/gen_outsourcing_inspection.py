#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
矿安〔2026〕86号《关于开展矿山外包工程专项检查的通知》落地资料生成脚本
产出（文件名自动带矿名与生成日期）：
  1) <矿名>矿山外包工程专项检查自查工作方案_YYYYMMDD.docx
  2) <矿名>矿山外包工程专项检查自查表单包_YYYYMMDD.xlsx（20 个 sheet）
  3) <矿名>外包工程安全生产管理协议（范本）_YYYYMMDD.docx
  4) <矿名>矿山外包工程专项检查自查报告（模板）_YYYYMMDD.docx
格式：方正公文小标宋22pt标题 / 黑体16pt一级 / 楷体_GB2312 16pt二级 / 方正仿宋_GBK 16pt正文 /
      固定行距30pt / 首行缩进2字符 / A4 上3.7 下3.5 左2.8 右2.6 cm
用法：python gen_outsourcing_inspection.py <矿名> [公司名] [输出目录]
"""
import os
import sys
import datetime

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

MINE = sys.argv[1] if len(sys.argv) > 1 else "××矿山"
COMPANY = sys.argv[2] if len(sys.argv) > 2 else "××矿业有限公司"
OUT_DIR = sys.argv[3] if len(sys.argv) > 3 else os.getcwd()
_T = datetime.date.today()
DATE_CN = "%d年%d月%d日" % (_T.year, _T.month, _T.day)
DATE_TAG = _T.strftime("%Y%m%d")

FS_TITLE = "方正公文小标宋"
FS_H1 = "黑体"
FS_H2 = "楷体_GB2312"
FS_BODY = "方正仿宋_GBK"
SZ = Pt(16)


# ---------------------------------------------------------------- docx helpers
def set_font(run, name, size=SZ, bold=False, color=None):
    run.font.name = name
    run.font.size = size
    run.bold = bold
    if color is not None:
        run.font.color.rgb = color
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = rPr.makeelement(qn('w:rFonts'), {})
        rPr.append(rFonts)
    rFonts.set(qn('w:eastAsia'), name)
    rFonts.set(qn('w:ascii'), name)
    rFonts.set(qn('w:hAnsi'), name)


def setup_page(section, landscape=False):
    if landscape:
        section.orientation = WD_ORIENT.LANDSCAPE
        section.page_width, section.page_height = Cm(29.7), Cm(21.0)
        section.top_margin, section.bottom_margin = Cm(2.2), Cm(2.0)
        section.left_margin, section.right_margin = Cm(2.0), Cm(1.8)
    else:
        section.page_width, section.page_height = Cm(21.0), Cm(29.7)
        section.top_margin, section.bottom_margin = Cm(3.7), Cm(3.5)
        section.left_margin, section.right_margin = Cm(2.8), Cm(2.6)


def _p(doc, align=WD_ALIGN_PARAGRAPH.JUSTIFY, indent=True, before=0, after=0):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    p.paragraph_format.line_spacing = Pt(30)
    if indent:
        p.paragraph_format.first_line_indent = Pt(32)
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    return p


def title(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    p.paragraph_format.line_spacing = Pt(34)
    p.paragraph_format.space_after = Pt(6)
    set_font(p.add_run(text), FS_TITLE, Pt(22))
    return p


def h1(doc, text):
    p = _p(doc, before=6)
    set_font(p.add_run(text), FS_H1, Pt(16))
    return p


def h2(doc, text):
    p = _p(doc)
    set_font(p.add_run(text), FS_H2, Pt(16))
    return p


def body(doc, text, indent=True):
    p = _p(doc, indent=indent)
    set_font(p.add_run(text), FS_BODY, Pt(16))
    return p


def sign(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    p.paragraph_format.line_spacing = Pt(30)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.right_indent = Pt(48)
    set_font(p.add_run(text), FS_BODY, Pt(16))
    return p


def set_cell(cell, text, size=Pt(10.5), bold=False, align=WD_ALIGN_PARAGRAPH.CENTER):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    set_font(p.add_run(text), FS_BODY, size, bold)


def build_table(doc, headers, rows, widths=None, size=Pt(10.5)):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = 'Table Grid'
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    for i, h in enumerate(headers):
        set_cell(t.rows[0].cells[i], h, size, True)
    for r in rows:
        cells = t.add_row().cells
        for i, v in enumerate(r):
            set_cell(cells[i], v, size,
                     align=WD_ALIGN_PARAGRAPH.LEFT if (i > 0 and len(str(v)) > 22) else WD_ALIGN_PARAGRAPH.CENTER)
    if widths:
        for i, w in enumerate(widths):
            t.columns[i].width = Cm(w)
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Cm(w)
    return t


def new_doc(landscape=False):
    doc = Document()
    setup_page(doc.sections[0], landscape)
    st = doc.styles['Normal']
    st.font.name = FS_BODY
    st.font.size = SZ
    st.element.rPr.rFonts.set(qn('w:eastAsia'), FS_BODY)
    return doc


# --------------------------------------------------------------- 86号文检查内容
GENERAL = [
    "1.发包方、承包方是否签订专门安全生产管理协议，是否在合同中明确双方安全生产职责。承包方是否存在不履行协议、不落实安全生产责任的行为。",
    "2.发包方是否落实主体责任，对外包单位是否实行管理、培训、检查、考核、奖惩“五统一”。发包方是否发包给不具备安全生产条件或者相应资质的单位或者个人。",
    "3.发包方是否对承包方的安全生产工作统一协调、管理，定期进行安全检查，发现安全问题的，是否及时督促整改。",
    "4.发包方是否存在压缩合理工期、违章指挥、强令承包方冒险作业等行为。",
    "5.发包方是否按规定足额提取、拨付外包工程安全生产费用。承包方是否及时将发包方投入的安全资金落实到位，是否存在挪作他用的行为。",
    "6.发包方是否督促承包方编制生产安全事故应急预案，并将其纳入本单位应急预案体系，定期组织演练。",
    "7.发包方是否存在技术交底不清。",
    "8.承包方项目部负责人是否兼任其他项目负责人、是否到岗履职。",
    "9.承包方新入职人员是否经培训合格后上岗，特种作业人员是否持证上岗。",
    "10.承包方法定代表人（实际控制人或者主要负责人）是否对其项目部每半年至少进行一次安全生产现场检查。承包方是否定期对项目部人员进行安全生产教育培训与考核。",
    "11.井下是否存在劳务派遣用工。",
    "12.地下矿山工程项目是否执行领导带班下井制度。",
    "13.监管监察部门认为需要重点检查的其他内容。",
]

NONCOAL = [
    "1.金属非金属地下矿山是否将一个生产系统承包给超过3家单位，或者将主通风、主提升、供排水、供配电、主供风系统及其设备设施的运行管理进行分项发包。",
    "2.金属非金属地下矿山是否将爆破作业专项外包；金属非金属地下基建矿山掘进工程承包单位数量是否超过3家；大中型金属非金属地下生产矿山采掘工程承包单位数量是否超过2家，小型金属非金属地下生产矿山采掘工程承包单位数量是否超过1家，承包单位是否存在转包和分包采掘工程项目的行为。",
    "3.金属非金属矿山发包方是否建立对承包方的考核机制；每年是否至少对承包方考核1次；主要负责人每月至少对外包工程现场监督检查1次。",
    "4.金属非金属地下矿山承包方是否取得矿山安全生产许可证和相应等级的施工资质，或者在资质等级范围外承揽工程。",
    "5.承包方是否按工程规模健全安全生产责任体系、管理制度，是否设立专门安全管理机构或者配备专职安全生产管理人员。项目部负责人、安全生产管理人员、专业技术人员、特种作业人员配备是否符合要求，是否属于承包单位正式职工。",
    "6.金属非金属地下矿山承包方是否转包其承揽的外包工程，分项承包方是否将其承揽的外包工程再次分包。",
    "7.金属非金属地下矿山承包方是否以转让、出租、出借资质证书等方式允许他人以本单位的名义承揽工程。",
    "8.金属非金属矿山承包方新开工项目施工营地是否提前开展危险源辨识与风险评估，组织专家开展现场勘察；营地是否设在危崖、塌陷区、行洪河道、低洼易涝区及滑坡泥石流威胁区域。",
]

# 附件2「自查重点问题隐患分类」11列（原文照录）
ATT2_COLS = [
    "将工程项目发包给不具有法定资质和条件的单位，或者承包单位数量超过国家规定数量",
    "承包单位项目部负责人、安全生产管理人员、专业技术人员、特种作业人员不符合国家规定的数量、条件或者不属于承包单位正式职工",
    "金属非金属地下矿山将主通风、主提升、供排水、供配电、主供风系统及其设备设施的运行管理进行分项发包",
    "金属非金属地下矿山承包方转包其承揽的外包工程或分项承包方将其承揽的外包工程再次分包",
    "金属非金属地下矿山承包方以转让、出租、出借资质证书等方式允许他人以本单位的名义承揽工程",
    "发包方未建立对承包方考核机制",
    "金属非金属地下矿山承包方未取得矿山安全生产许可证和相应等级的施工资质，或者在资质等级范围外承揽工程",
    "营地设在危崖、塌陷区、行洪河道、低洼易涝区及滑坡泥石流威胁区域",
    "发包方不落实安全生产主体责任",
    "承包方（含上级公司）不落实安全生产管理责任",
    "其他",
]


# ================================================================= A 工作方案
def build_plan():
    doc = new_doc()
    title(doc, COMPANY + MINE)
    title(doc, "矿山外包工程专项检查自查工作方案")

    body(doc, "2026年9月20日，国家矿山安全监察局印发《关于开展矿山外包工程专项检查的通知》"
              "（矿安〔2026〕86号），决定于即日起至2026年10月底在全国范围内组织开展矿山外包工程专项检查。"
              "为贯彻落实通知要求，按照《中共中央办公厅 国务院办公厅关于进一步加强矿山安全生产工作的意见》"
              "关于规范非煤矿山外包工程管理的规定，依据《非煤矿山外包工程安全管理暂行办法》"
              "（原国家安全生产监督管理总局令第62号）、《关于加强金属非金属地下矿山外包工程安全管理的若干规定》"
              "（矿安〔2021〕55号）、《关于加强非煤矿山安全生产工作的指导意见》（矿安〔2022〕4号）、"
              "《国家矿山安全监察局关于规范金属非金属生产矿山采掘（剥）施工队伍的意见》"
              "（矿安〔2026〕78号）和"
              "《重庆市应急管理局关于开展非煤矿山外包工程安全检查执法的通知》（渝应急发〔2025〕82号），"
              "结合本矿实际，制定本方案。")

    h1(doc, "一、工作目标")
    body(doc, "深刻汲取近期矿山事故教训，落实矿山企业安全生产主体责任，推进“八条硬措施”硬落实，"
              "全面排查整治外包工程安全管理中责任不清、以包代管、违法发包、转包分包、资质挂靠、"
              "人员无证上岗等突出问题。通过自查做到底数清、协议全、资质真、人员实、考核严、资料齐，"
              "确保外包工程安全管理符合法律法规规章和强制性标准要求，实现自查问题隐患全部登记建档、"
              "闭环整改销号，坚决防范遏制生产安全事故。")

    h1(doc, "二、自查范围")
    body(doc, "本矿为金属非金属地下生产矿山，开采矿种毒重石（钡矿），生产规模3万吨/年，"
              "开采方式为地下开采。按《金属非金属矿山生产建设规模分类一览表》（矿安〔2021〕55号附件）"
              "中重晶石（钡矿）类别的划分标准，本矿属小型矿山。")
    body(doc, "本次自查覆盖本矿矿区范围内全部与矿产资源开采活动有关的工程、作业活动及技术服务项目，"
              "包括井下采掘工程、井巷维修工程、提升运输、通风、供排水、供配电、爆破作业等环节，"
              "以及承揽上述工程的承包单位及其项目部；同时覆盖地面生产系统、施工营地、"
              "发包方与承包方安全管理资料档案。本矿未发生外包的环节，应当逐项说明并留存说明材料。")

    h1(doc, "三、组织领导")
    h2(doc, "（一）自查工作组组成")
    body(doc, "组　长：矿长（主要负责人）")
    body(doc, "副组长：总工程师、安全副矿长、生产副矿长、机电副矿长")
    body(doc, "成　员：安全环保科、生产技术科、地测科、机电科、通风科、调度室、财务科、"
              "综合办公室主要负责人及采区负责人")
    h2(doc, "（二）自查工作组办公室")
    body(doc, "自查工作组办公室设在安全环保科，安全环保科科长兼任办公室主任，"
              "承担自查工作的统筹协调、任务交办、资料汇总、进度通报和材料报送工作。"
              "各科室、采区主要负责人为本单位自查工作第一责任人。")
    h2(doc, "（三）职责分工")
    body(doc, "1.安全环保科：牵头组织自查，负责安全生产管理协议、考核机制、教育培训、"
              "应急预案衔接与演练、劳动用工形式等事项的核查；负责汇总形成自查报告和统计表。")
    body(doc, "2.生产技术科：负责采掘工程发包范围、承包单位数量、技术交底、施工方案等事项的核查。")
    body(doc, "3.机电科：负责主提升、供排水、供配电、主供风系统及其设备设施运行管理是否分项发包的核查。")
    body(doc, "4.通风科：负责主通风系统运行管理是否分项发包的核查。")
    body(doc, "5.财务科：负责外包工程安全生产费用提取、测算、拨付及使用监督台账的核查。")
    body(doc, "6.综合办公室：负责承包方法定代表人或上级企业履职检查记录、资质证件等资料的收集归档。")

    h1(doc, "四、自查内容")
    body(doc, "对照矿安〔2026〕86号文确定的重点检查内容，逐条逐项核查，做到有台账、有记录、有依据。")
    h2(doc, "（一）矿山通用事项（13项）")
    for s in GENERAL:
        body(doc, s)
    h2(doc, "（二）非煤矿山事项（8项）")
    for s in NONCOAL:
        body(doc, s)

    h2(doc, "（三）结合本矿实际须重点核定的关键事项")
    body(doc, "1.爆破作业专项外包。按照《中共中央办公厅 国务院办公厅关于进一步加强矿山安全生产工作的意见》"
              "关于金属非金属地下矿山严禁将爆破作业专项外包的规定，核查本矿井下爆破作业实施主体，"
              "确认是否存在将爆破作业专项外包的情形。已自行取得爆破作业单位许可证的，核查许可证有效期、"
              "爆破作业人员持证情况；未取得爆破作业单位许可的，核查是否已将采掘工程整体承包给"
              "具有相应爆破资质的采掘施工企业，并核查该整体承包单位是否同时具备矿山工程施工总承包资质、"
              "非煤矿山安全生产许可证和爆破作业单位许可证。")
    body(doc, "2.采掘工程承包单位数量。本矿属小型金属非金属地下生产矿山，井下采矿、掘进工程发包的，"
              "除爆破承包单位外，承包单位不得超过1家，且严禁对采掘工程进行转包。")
    body(doc, "3.一个生产系统承包单位数量。对地下矿山一个生产系统进行分项发包的，承包单位原则上不得超过3家。")
    body(doc, "4.系统运行管理不得分项发包。地下矿山正常生产期间，不得将主通风、主提升、供排水、"
              "供配电、主供风系统及其设备设施的运行管理进行分项发包。")
    body(doc, "5.井下劳动用工形式。井下不得存在劳务派遣用工；承包单位及其项目部的管理人员、技术人员、"
              "特种作业人员必须是承包单位上级法人单位的正式职工，不得使用劳务派遣人员、临时人员。")
    body(doc, "6.资质与许可。承包单位应当依法取得非煤矿山安全生产许可证和相应等级的施工资质，"
              "并在资质范围内承包工程，严禁资质挂靠、转让、出租、出借。")
    body(doc, "7.考核与监督检查频次。发包方建立外包工程安全生产考核机制，每年至少对承包方考核1次；"
              "主要负责人每月至少对外包工程现场监督检查1次；承包方法定代表人（实际控制人或者主要负责人）"
              "对其项目部每半年至少进行1次安全生产现场检查，并定期对项目部人员进行安全生产教育培训与考核。")

    h1(doc, "五、时间安排")
    h2(doc, "（一）自查摸底阶段")
    body(doc, "即日起至2026年10月15日。摸清本矿外包工程和承包单位及其项目部基本情况，"
              "建立外包工程基础信息台账；对照自查内容逐条核查，形成问题隐患清单。")
    h2(doc, "（二）整改落实阶段")
    body(doc, "2026年10月16日至10月25日。对自查发现的问题隐患，按照“五定”原则"
              "（定整改措施、定责任人、定整改资金、定整改时限、定应急预案）制定整改措施并落实到位，"
              "逐一验收销号，留存整改前后影像资料。")
    h2(doc, "（三）汇总报送阶段")
    body(doc, "2026年10月31日前，形成自查自改报告，填报《非煤矿山外包自查情况统计表》，"
              "连同问题隐患整改清单一并报送属（驻）地矿山安全监管监察部门；具体报送时限和报送方式"
              "按属地监管部门要求执行。")
    body(doc, "专项整治期间，迎接各级矿山安全监管监察部门将专项检查内容纳入执法计划的现场检查，"
              "以及国家矿山安全监察局的现场抽查，按本方案附件清单备齐迎检资料。")

    h1(doc, "七、采掘（剥）施工队伍规范化推进")
    body(doc, "按照《国家矿山安全监察局关于规范金属非金属生产矿山采掘（剥）施工队伍的意见》"
              "（矿安〔2026〕78号），非煤地下生产矿山应当于2027年5月1日前完成自建采掘（剥）施工队伍"
              "或者委托具备相应条件的企业整体托管；逾期未完成的，依法依规责令停产整顿。"
              "本矿为金属非金属地下生产矿山，适用上述时限要求，一并纳入本次专项工作统筹推进。")
    h2(doc, "（一）明确组织方式")
    body(doc, "本矿采掘（剥）施工队伍组织方式确定为：□自招采掘（剥）施工人员；"
              "□整建制接收采掘（剥）施工单位人员；□与采掘（剥）施工单位共同出资组建由本矿控股的、"
              "具有法人资格的专业化公司；□使用同属一家上级公司的专业化施工队伍；□整体托管。"
              "组织方式确定后形成书面结论，报属（驻）地矿山安全监管监察部门。")
    h2(doc, "（二）倒排时间节点")
    body(doc, "2026年10月底前完成现状摸底和组织方式论证；2026年12月底前完成方案制定、"
              "资金测算和人员招聘（接收）计划报批；2027年3月底前完成人员到位、劳动合同签订、"
              "保险缴纳、教育培训和考核；2027年4月底前完成安全生产管理机构和人员配备、"
              "制度规程修订、安全生产许可证等证照手续办理；2027年5月1日前达到规定要求。")
    h2(doc, "（三）风险防控")
    body(doc, "推进过程中充分考虑人员供给不足、队伍磨合不力、工资总额受限、事故反弹回潮等问题，"
              "制定过渡期安全管理措施，科学排定生产计划，强化人员实操培训，确保平稳有序过渡。")
    body(doc, "采掘（剥）施工队伍组织方式论证、推进和完成情况，填入《采掘（剥）施工队伍组织方式"
              "推进台账》，作为本次专项工作的必备资料。")

    h1(doc, "八、工作要求")
    h2(doc, "（一）主要负责人靠前组织")
    body(doc, "矿长（主要负责人）对本次自查工作负总责，亲自部署、亲自过问，按矿安〔2026〕86号"
              "和矿安〔2021〕55号要求落实每月至少1次的外包工程现场监督检查并形成记录。"
              "自查工作纳入月度安全生产例会调度事项。")
    h2(doc, "（二）如实自查、主动报告")
    body(doc, "自查应当如实反映情况，不得瞒报、漏报、以无充有。按照矿安〔2026〕86号第四条第（二）项"
              "关于“对矿山自查自报的问题隐患，督促矿山认真整改到位，原则上不予处罚”的规定，"
              "对自查发现的问题隐患，一律纳入“五定”清单整改并主动报告，不得隐瞒不报、拒不整改。")
    h2(doc, "（三）严禁以包代管、包而不管")
    body(doc, "发包方对外包工程实行统一管理，做到管理、培训、检查、考核、奖惩“五统一”，"
              "严禁以包代管、包而不管；严禁将工程发包给不具备安全生产条件或者相应资质的单位或者个人；"
              "严禁压缩合理工期、违章指挥、强令承包方冒险作业。")
    h2(doc, "（四）资料同步归档")
    body(doc, "自查过程形成的记录、照片、台账、报告等资料，按本方案附件表单格式同步填写归档，"
              "做到一项内容对应一份佐证材料，签字齐全、日期准确、可追溯。")
    h2(doc, "（五）严格信息填报")
    body(doc, "承包单位及其项目部按属地和行业要求，及时更新完善全国采掘施工企业信息管理系统"
              "（网址：https://www.ksaq.org.cn:3015/）中的资质、人员、设备等信息，"
              "杜绝长期不填报、跨省不报备情形。")

    h1(doc, "九、附件表单")
    body(doc, "本次自查统一使用《" + MINE + "矿山外包工程专项检查自查表单包》，包括："
              "自查对照表、五定整改清单、非煤矿山外包自查情况统计表、外包工程基础信息台账、"
              "承包单位资质与项目部审查表、项目部人员配备核查表、安全生产管理协议及备案登记台账、"
              "安全技术交底记录表、外包工程安全生产费用台账、发包方主要负责人月度现场监督检查记录表、"
              "承包方安全生产绩效考核表、外包工程安全生产委员会会议记录、外包人员入矿登记与培训持证台账、"
              "领导带班下井记录表、应急预案衔接与演练记录表、施工营地选址风险评估与专家勘察记录表、"
              "无外包工程情形说明、迎检资料清单、采掘（剥）施工队伍组织方式推进台账。")

    sign(doc, COMPANY + MINE)
    sign(doc, DATE_CN)

    p = os.path.join(OUT_DIR, "%s矿山外包工程专项检查自查工作方案_%s.docx" % (MINE, DATE_TAG))
    doc.save(p)
    return p


# ================================================================= B 表单包 xlsx
THIN = Side(style='thin', color='7F7F7F')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
H_FILL = PatternFill("solid", fgColor="D9E2F3")
T_FILL = PatternFill("solid", fgColor="FFF2CC")
H_FONT = Font(name="微软雅黑", size=10, bold=True)
B_FONT = Font(name="微软雅黑", size=10)
T_FONT = Font(name="微软雅黑", size=13, bold=True)
WRAP = Alignment(horizontal="center", vertical="center", wrap_text=True)
WRAPL = Alignment(horizontal="left", vertical="center", wrap_text=True)


def _ws(wb, name):
    ws = wb.create_sheet(name)
    ws.sheet_view.showGridLines = False
    return ws


def _title_row(ws, text, ncol):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    c = ws.cell(row=1, column=1, value=text)
    c.font = T_FONT
    c.alignment = WRAP
    c.fill = T_FILL
    ws.row_dimensions[1].height = 30


def _header(ws, row, headers, widths=None, height=42):
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=row, column=i, value=h)
        c.font = H_FONT
        c.alignment = WRAP
        c.fill = H_FILL
        c.border = BORDER
    ws.row_dimensions[row].height = height
    if widths:
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w


def _blank_rows(ws, start_row, nrow, ncol, height=26):
    for r in range(start_row, start_row + nrow):
        ws.row_dimensions[r].height = height
        for cidx in range(1, ncol + 1):
            c = ws.cell(row=r, column=cidx, value=None)
            c.font = B_FONT
            c.alignment = WRAPL
            c.border = BORDER


def build_forms():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # ---------------- 00 使用说明
    ws = _ws(wb, "00 使用说明")
    ws.column_dimensions['A'].width = 6
    ws.column_dimensions['B'].width = 132
    _title_row(ws, MINE + "矿山外包工程专项检查自查表单包 · 使用说明", 2)
    notes = [
        ("1", "本表单包依据《国家矿山安全监察局关于开展矿山外包工程专项检查的通知》（矿安〔2026〕86号）编制，"
              "同时对照《非煤矿山外包工程安全管理暂行办法》（原国家安全生产监督管理总局令第62号）、"
              "《关于加强金属非金属地下矿山外包工程安全管理的若干规定》（矿安〔2021〕55号）、"
              "《关于加强非煤矿山安全生产工作的指导意见》（矿安〔2022〕4号）和"
              "《重庆市应急管理局关于开展非煤矿山外包工程安全检查执法的通知》（渝应急发〔2025〕82号）。"),
        ("2", "本矿为金属非金属地下生产矿山，开采矿种毒重石，生产规模3万吨/年，"
              "按矿安〔2021〕55号附件《金属非金属矿山生产建设规模分类一览表》属小型矿山。"
              "涉及数量的口径：小型金属非金属地下生产矿山采掘工程承包单位不得超过1家；"
              "一个生产系统分项发包承包单位不得超过3家；金属非金属地下基建矿山掘进工程承包单位不得超过3家。"),
        ("3", "填表总要求：一处内容对应一份佐证材料；签字、日期齐全；不得空项。"
              "本矿确无该项业务的，在“自查情况”栏填写“不适用”并在“存在问题”栏说明理由，不得留空。"),
        ("4", "自查发现的问题隐患一律填入“02 五定整改清单”，按定措施、定责任人、定资金、定时限、定预案"
              "“五定”原则整改销号；整改前后留存影像资料。"),
        ("5", "“03 非煤矿山外包自查情况统计表”按矿安〔2026〕86号附件2原表口径填报，"
              "报送属（驻）地矿山安全监管监察部门；报送时限按属地监管部门要求执行。"),
        ("6", "外包工程安全生产费用应当在外包工程安全生产管理协议中明确使用范围、额度或者单价比例，"
              "不得作为工程竞标费用内容。"),
        ("7", "井下不得存在劳务派遣用工；承包单位项目部的管理人员、技术人员、特种作业人员"
              "必须是承包单位上级法人单位的正式职工。"),
        ("8", "按照《中共中央办公厅 国务院办公厅关于进一步加强矿山安全生产工作的意见》，"
              "金属非金属地下矿山严禁将爆破作业专项外包。本矿自行组织爆破的，"
              "应当取得爆破作业单位许可证并配备持证爆破作业人员；"
              "将采掘工程整体承包的，承包单位应当同时具备矿山工程施工总承包资质、"
              "非煤矿山安全生产许可证和相应爆破资质。"),
        ("9", "本矿为金属非金属地下生产矿山，还应当执行《国家矿山安全监察局关于规范金属非金属"
              "生产矿山采掘（剥）施工队伍的意见》（矿安〔2026〕78号）：2027年5月1日前完成"
              "自建采掘（剥）施工队伍或者委托具备相应条件的企业整体托管，逾期未完成的"
              "依法依规责令停产整顿。组织方式推进情况填入“19 采掘队伍规范化推进”。"),
        ("10", "本矿以矿安〔2026〕86号文确定的重点检查内容为主线开展自查，"
               "同时对照渝应急发〔2025〕82号第三条第（一）（二）项10目逐项核查，"
               "两者内容互为补充，不得只查其一。"),
    ]
    ws.cell(row=2, column=1, value="序号").font = H_FONT
    ws.cell(row=2, column=2, value="说明内容").font = H_FONT
    for i, (a, b) in enumerate(notes, start=3):
        ws.cell(row=i, column=1, value=a).font = B_FONT
        c = ws.cell(row=i, column=2, value=b)
        c.font = B_FONT
        c.alignment = WRAPL
        ws.row_dimensions[i].height = 46

    # ---------------- 01 自查对照表
    ws = _ws(wb, "01 自查对照表")
    heads = ["序号", "类别", "检查内容（矿安〔2026〕86号原文）", "本矿自查情况\n（符合/不符合/不适用）",
             "佐证材料名称及编号", "是否存在问题\n（是/否）", "问题简述与整改要求",
             "责任科室", "责任人", "完成时限"]
    widths = [6, 12, 62, 16, 22, 10, 30, 12, 10, 12]
    _title_row(ws, "%s矿山外包工程专项检查自查对照表（矿安〔2026〕86号）" % MINE, len(heads))
    _header(ws, 2, heads, widths, height=46)
    r = 3
    idx = 1
    for s in GENERAL:
        ws.cell(row=r, column=1, value=idx)
        ws.cell(row=r, column=2, value="矿山通用")
        ws.cell(row=r, column=3, value=s)
        for cidx in range(1, len(heads) + 1):
            c = ws.cell(row=r, column=cidx)
            c.font = B_FONT
            c.border = BORDER
            c.alignment = WRAPL if cidx in (3, 5, 7) else WRAP
        ws.row_dimensions[r].height = 48
        r += 1
        idx += 1
    for s in NONCOAL:
        ws.cell(row=r, column=1, value=idx)
        ws.cell(row=r, column=2, value="非煤矿山")
        ws.cell(row=r, column=3, value=s)
        for cidx in range(1, len(heads) + 1):
            c = ws.cell(row=r, column=cidx)
            c.font = B_FONT
            c.border = BORDER
            c.alignment = WRAPL if cidx in (3, 5, 7) else WRAP
        ws.row_dimensions[r].height = 64
        r += 1
        idx += 1
    ws.freeze_panes = "C3"
    ws.cell(row=r + 1, column=1, value="填表说明：本表“检查内容”栏照录矿安〔2026〕86号文原文，不得改动；"
                                       "“本矿自查情况”逐条填写符合、不符合或不适用，并注明依据或证据。").font = B_FONT

    # ---------------- 02 五定整改清单
    ws = _ws(wb, "02 五定整改清单")
    heads = ["序号", "问题隐患描述", "问题类别\n（一般/重大）", "定整改措施", "定责任人\n（姓名/职务）",
             "定整改资金\n（万元）", "定整改时限", "定应急预案", "验收人/验收日期", "销号日期", "备注"]
    widths = [6, 40, 12, 36, 16, 12, 14, 26, 16, 12, 14]
    _title_row(ws, "%s矿山外包工程专项检查自查问题隐患“五定”整改清单" % MINE, len(heads))
    _header(ws, 2, heads, widths, height=46)
    _blank_rows(ws, 3, 20, len(heads), 32)
    ws.freeze_panes = "C3"

    # ---------------- 03 非煤矿山外包自查情况统计表（附件2原表）
    ws = _ws(wb, "03 外包自查情况统计表")
    heads = (["序号", "省份",
              "正常生产建设非煤矿山总数（处）", "",
              "本地区颁发安全生产许可证的采掘施工企业及其项目部数量（处）", "",
              "涉及外包的非煤矿山及项目部数量（处）", "", "", "",
              "自查问题数量（条）", ""] + ATT2_COLS + ["备注"])
    widths = [6, 8, 10, 10, 14, 10, 10, 10, 10, 10, 10, 12] + [14] * len(ATT2_COLS) + [14]
    assert len(heads) == len(widths), (len(heads), len(widths))
    _title_row(ws, "非煤矿山外包自查情况统计表（矿安〔2026〕86号 附件2）", len(heads))
    c = ws.cell(row=2, column=1, value="填报单位（盖章）：" + COMPANY + MINE)
    c.font = H_FONT
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=4)
    c2 = ws.cell(row=2, column=len(heads) - 2, value="填报时间：      年    月    日")
    c2.font = H_FONT
    ws.merge_cells(start_row=2, start_column=len(heads) - 2, end_row=2, end_column=len(heads))
    # 分组表头
    grp = [(3, 4, "正常生产建设非煤矿山总数（处）"),
           (5, 6, "本地区颁发安全生产许可证的采掘施工企业及其项目部数量（处）"),
           (7, 10, "涉及外包的非煤矿山及项目部数量（处）"),
           (11, 12, "自查问题数量（条）"),
           (13, 13 + len(ATT2_COLS) - 1, "自查重点问题隐患分类（条）")]
    for a, b, t in grp:
        ws.merge_cells(start_row=3, start_column=a, end_row=3, end_column=b)
        cc = ws.cell(row=3, column=a, value=t)
        cc.font = H_FONT
        cc.alignment = WRAP
        cc.fill = H_FILL
        cc.border = BORDER
    for a in (1, 2, len(heads)):
        ws.merge_cells(start_row=3, start_column=a, end_row=4, end_column=a)
        cc = ws.cell(row=3, column=a, value={1: "序号", 2: "省份", len(heads): "备注"}[a])
        cc.font = H_FONT
        cc.alignment = WRAP
        cc.fill = H_FILL
        cc.border = BORDER
    sub = ["地下矿山", "露天矿山", "采掘施工企业", "项目部",
           "地下矿山\n矿山", "地下矿山\n项目部", "露天矿山\n矿山", "露天矿山\n项目部",
           "总数", "其中重大隐患"]
    for i, t in enumerate(sub):
        cc = ws.cell(row=4, column=3 + i, value=t)
        cc.font = H_FONT
        cc.alignment = WRAP
        cc.fill = H_FILL
        cc.border = BORDER
    for i, t in enumerate(ATT2_COLS):
        cc = ws.cell(row=4, column=13 + i, value=t)
        cc.font = H_FONT
        cc.alignment = WRAP
        cc.fill = H_FILL
        cc.border = BORDER
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[3].height = 34
    ws.row_dimensions[4].height = 120
    _blank_rows(ws, 5, 4, len(heads), 30)
    c = ws.cell(row=10, column=1, value="填表人：")
    c.font = B_FONT
    c2 = ws.cell(row=10, column=14, value="联系电话：")
    c2.font = B_FONT
    c3 = ws.cell(row=12, column=1,
                 value="备注：1.填报范围为正常生产建设的非煤矿山；本矿为金属非金属地下生产矿山，"
                       "开采矿种毒重石，生产规模3万吨/年。2.“涉及外包”情形、承包单位及项目部数量、"
                       "自查问题数量按实际核查结果填写；无相应情形的填“0”，不得留空。")
    c3.font = B_FONT
    c3.alignment = WRAPL

    # ---------------- 04 外包工程基础信息台账
    ws = _ws(wb, "04 外包工程基础信息台账")
    heads = ["序号", "外包工程（作业）名称", "作业地点\n（井口/中段/水平）", "发包方式\n（总发包/分项发包）",
             "承包单位名称", "项目部名称及所在地", "合同名称及编号", "合同工期\n（起止日期）",
             "承包金额\n（万元）", "安全费用\n（万元）", "安全生产管理协议\n签订日期及编号",
             "是否抄送属地监管\n（日期）", "开工/完工日期", "现状\n（在建/在用/已完成）", "备注"]
    widths = [6, 24, 18, 14, 24, 22, 22, 16, 12, 12, 20, 16, 16, 12, 14]
    _title_row(ws, "%s外包工程基础信息台账" % MINE, len(heads))
    _header(ws, 2, heads, widths, height=48)
    _blank_rows(ws, 3, 15, len(heads), 32)
    ws.freeze_panes = "C3"

    # ---------------- 05 承包单位资质与项目部审查表
    ws = _ws(wb, "05 承包单位资质审查")
    heads = ["序号", "承包单位名称", "统一社会信用代码", "矿山工程施工总承包资质等级及证书号",
             "资质有效期至", "非煤矿山安全生产许可证号", "许可证有效期至",
             "爆破作业单位许可证号\n（涉及爆破的填写）", "许可证有效期至",
             "法定代表人/实际控制人", "近三年安全生产业绩及事故记录", "审查结论\n（合格/不合格）",
             "审查人/审查日期", "备注"]
    widths = [6, 26, 22, 26, 14, 24, 14, 22, 14, 18, 26, 14, 16, 14]
    _title_row(ws, "%s外包工程承包单位资质审查表" % MINE, len(heads))
    _header(ws, 2, heads, widths, height=56)
    _blank_rows(ws, 3, 8, len(heads), 34)
    ws.cell(row=12, column=1,
            value="审查要求：发包方应当审查承包单位的非煤矿山安全生产许可证和相应资质，"
                  "不得将外包工程发包给不具备安全生产许可证和相应资质的承包单位；"
                  "项目部承担施工作业的，还应当审查项目部的安全生产管理机构、规章制度和操作规程、"
                  "工程技术人员、主要设备设施、安全教育培训和负责人、安全生产管理人员、"
                  "特种作业人员持证上岗等情况。依据：原国家安全生产监督管理总局令第62号第七条。").font = B_FONT

    # ---------------- 06 项目部人员配备核查表
    ws = _ws(wb, "06 项目部人员配备核查")
    heads = ["序号", "承包单位/项目部", "姓名", "岗位/职务", "专业", "学历/职称",
             "安全资格证号", "特种作业操作证号及工种", "证件有效期至",
             "是否承包单位正式职工\n（是/否）", "社保缴纳单位", "是否存在其他矿山兼职",
             "是否执行领导带班下井", "备注"]
    widths = [6, 22, 10, 16, 12, 12, 18, 22, 14, 16, 16, 16, 16, 12]
    _title_row(ws, "%s外包工程项目部人员配备及身份核查表" % MINE, len(heads))
    _header(ws, 2, heads, widths, height=56)
    _blank_rows(ws, 3, 30, len(heads), 28)
    ws.freeze_panes = "C3"
    ws.cell(row=35, column=1,
            value="核查口径：①承包单位项目部应当配备与工程施工作业相适应的采矿、机电、通风、地测（防治水）等"
                  "专业专职工程技术人员，至少配备1名注册安全工程师或者具有5年以上井下工作经验的"
                  "专职安全生产管理人员；专职安全生产管理人员不少于从业人数的百分之一且不少于3人；"
                  "②项目部负责人和专职技术人员应当具有矿山相关专业中专及以上学历或者中级及以上技术职称，"
                  "且不得在其他矿山兼职；③管理人员、技术人员、特种作业人员必须是承包单位上级法人单位的"
                  "正式职工，不得使用劳务派遣人员、临时人员；④项目部具备初中以上文化程度的从业人员"
                  "比例不低于50%。依据：原国家安全生产监督管理总局令第62号第二十一条、"
                  "矿安〔2021〕55号第八条、矿安〔2022〕4号第（十九）项。").font = B_FONT

    # ---------------- 07 协议及备案登记台账
    ws = _ws(wb, "07 协议签订与备案台账")
    heads = ["序号", "承包单位名称", "工程（作业）名称", "安全生产管理协议名称及编号",
             "协议签订日期", "协议约定安全投入金额（万元）", "协议约定使用范围/单价比例",
             "合同签订日期", "协议抄送属地监管日期", "接收部门及经办人",
             "协议是否覆盖安全投入保障、安全设施和施工条件、隐患排查与治理、安全教育与培训、"
             "事故应急救援、安全检查与考评、违约责任七项内容", "备注"]
    widths = [6, 24, 22, 26, 14, 18, 22, 14, 18, 18, 46, 14]
    _title_row(ws, "%s外包工程安全生产管理协议签订与备案登记台账" % MINE, len(heads))
    _header(ws, 2, heads, widths, height=60)
    _blank_rows(ws, 3, 10, len(heads), 40)
    ws.cell(row=14, column=1,
            value="依据：原国家安全生产监督管理总局令第62号第八条、矿安〔2021〕55号第七条"
                  "（发包单位与承包单位在签订工程承包合同时，应当进行安全技术交底，"
                  "签订安全生产管理协议，并在10日内抄送发包工程所在地矿山安全监管部门）。").font = B_FONT

    # ---------------- 08 安全技术交底记录表
    ws = _ws(wb, "08 安全技术交底记录")
    heads = ["序号", "交底日期", "交底地点", "工程（作业）名称", "承包单位/项目部",
             "交底人（职务）", "被交底人（姓名/岗位/签字）", "交底内容要点",
             "提供资料清单（勘察、设计、风险评价、检测检验、应急救援等）",
             "交底方式\n（会议/现场）", "参加人数", "备注"]
    widths = [6, 14, 14, 22, 22, 16, 30, 40, 40, 12, 10, 12]
    _title_row(ws, "%s外包工程安全技术交底记录表" % MINE, len(heads))
    _header(ws, 2, heads, widths, height=56)
    _blank_rows(ws, 3, 12, len(heads), 46)
    ws.cell(row=16, column=1,
            value="要求：发包单位应当向承包单位进行外包工程的技术交底，并按照合同约定提供与外包工程"
                  "安全生产相关的勘察、设计、风险评价、检测检验和应急救援等资料，保证资料的真实性、"
                  "完整性和有效性。交底不清的，不得开工。依据：原国家安全生产监督管理总局令第62号第十三条、"
                  "矿安〔2021〕55号第七条。").font = B_FONT

    # ---------------- 09 安全生产费用台账
    ws = _ws(wb, "09 安全生产费用台账")
    heads = ["序号", "日期", "承包单位/项目部", "工程（作业）名称", "费用类别",
             "计提依据/测算方式", "协议约定金额（万元）", "本期拨付金额（万元）",
             "累计拨付金额（万元）", "承包方本期使用金额（万元）", "使用内容及票据编号",
             "是否挪作他用", "审核人", "备注"]
    widths = [6, 12, 22, 22, 16, 22, 16, 16, 16, 18, 26, 12, 10, 14]
    _title_row(ws, "%s外包工程安全生产费用提取、拨付与使用台账" % MINE, len(heads))
    _header(ws, 2, heads, widths, height=56)
    _blank_rows(ws, 3, 24, len(heads), 28)
    ws.freeze_panes = "C3"
    ws.cell(row=29, column=1,
            value="要求：发包单位是外包工程安全投入的责任主体，应当按照国家有关规定和合同约定及时、足额"
                  "向承包单位提供保障施工作业安全所需的资金，明确安全投入项目和金额，并监督承包单位落实到位；"
                  "对合同约定以外发生的隐患排查治理和地下矿山通风、支护、防治水等所需费用，"
                  "应当提供合同价款以外的资金。承包单位应当制定年度安全生产费用使用计划，"
                  "不得将发包单位投入的安全资金挪作他用。依据：原国家安全生产监督管理总局令第62号第九条、"
                  "第二十二条，矿安〔2021〕55号第六条、第十条，矿安〔2022〕4号第（十六）项。").font = B_FONT

    # ---------------- 10 月度现场监督检查记录
    ws = _ws(wb, "10 主要负责人月度检查记录")
    heads = ["序号", "检查日期", "组织人\n（发包方主要负责人）", "参加人员及职务", "受检单位/项目部",
             "检查方式", "检查内容（法律法规执行、隐患排查治理、教育培训等）",
             "发现问题隐患", "整改要求及完成时限", "复查日期", "复查结论及签字", "备注"]
    widths = [6, 14, 20, 24, 22, 12, 42, 30, 26, 14, 20, 12]
    _title_row(ws, "%s发包方主要负责人对外包工程月度现场监督检查记录表" % MINE, len(heads))
    _header(ws, 2, heads, widths, height=56)
    _blank_rows(ws, 3, 12, len(heads), 46)
    ws.cell(row=16, column=1,
            value="依据：发包单位主要负责人（实际控制人或者法定代表人）应当每月组织相关人员对承包单位"
                  "执行安全生产法律法规、隐患排查治理、教育培训等情况至少进行一次监督检查"
                  "（矿安〔2021〕55号第四条；矿安〔2026〕86号第三条非煤矿山第3项）。").font = B_FONT

    # ---------------- 11 考核表
    ws = _ws(wb, "11 承包方安全生产绩效考核")
    heads = ["序号", "被考核单位/项目部", "考核周期\n（月度/年度）", "考核日期",
             "考核项目", "考核内容要点", "标准分", "实得分", "扣分原因", "考核结论",
             "整改要求及期限", "考核人", "被考核方签字"]
    widths = [6, 24, 14, 14, 20, 46, 10, 10, 26, 12, 26, 12, 14]
    _title_row(ws, "%s对承包方安全生产绩效考核表" % MINE, len(heads))
    _header(ws, 2, heads, widths, height=46)
    items = [
        ("一、资质与人员", "安全生产许可证、施工资质在有效期内并在资质范围内施工；项目部管理人员、技术人员、特种作业人员为承包单位正式职工且持证上岗，无其他矿山兼职。", 15),
        ("二、责任体系与制度", "全员安全生产责任制、安全生产管理制度、岗位安全操作规程健全并有效执行；按规定设置安全生产管理机构、配备专职安全生产管理人员。", 10),
        ("三、安全投入", "安全生产费用使用计划、使用台账健全；发包方投入的安全资金及时落实到位、无挪用。", 10),
        ("四、风险管控与隐患治理", "风险分级管控措施落实到岗到人；隐患排查治理实现闭环，排查记录、整改验收记录齐全。", 20),
        ("五、现场安全管理", "按施工方案和设计组织施工；特种作业、动火作业、交叉作业等高风险作业审批与监护到位。", 20),
        ("六、领导带班下井", "发包方与承包方领导双带班下井制度执行到位，带班记录真实完整、交接清楚。", 10),
        ("七、教育培训", "新入职人员经培训合格后上岗；定期对项目部人员进行安全生产教育培训与考核，档案“一人一档”齐全。", 10),
        ("八、应急管理与事故报告", "现场应急处置方案与发包方应急预案衔接，定期组织演练；事故、隐患信息报告及时真实。", 5),
    ]
    r = 3
    for name, cont, sc in items:
        ws.cell(row=r, column=1, value=r - 2)
        ws.cell(row=r, column=5, value=name)
        ws.cell(row=r, column=6, value=cont)
        ws.cell(row=r, column=7, value=sc)
        for cidx in range(1, len(heads) + 1):
            c = ws.cell(row=r, column=cidx)
            c.font = B_FONT
            c.border = BORDER
            c.alignment = WRAPL if cidx == 6 else WRAP
        ws.row_dimensions[r].height = 40
        r += 1
    ws.cell(row=r, column=5, value="合计")
    ws.cell(row=r, column=7, value=100)
    for cidx in range(1, len(heads) + 1):
        c = ws.cell(row=r, column=cidx)
        c.font = H_FONT
        c.border = BORDER
        c.alignment = WRAP
    ws.cell(row=r + 2, column=1,
            value="依据：发包单位应当建立健全外包工程安全生产考核机制，对承包单位每年至少进行一次"
                  "安全生产考核（原国家安全生产监督管理总局令第62号第十四条）；"
                  "应当建立外包工程安全生产绩效考核机制，制定考核细则，对承包单位及其项目部"
                  "每月进行一次安全生产绩效考核（矿安〔2021〕55号第四条）。考核结论分为优良、合格、不合格，"
                  "90分及以上为优良，70分至89分为合格，低于70分为不合格。").font = B_FONT

    # ---------------- 12 安全生产委员会会议记录
    ws = _ws(wb, "12 协同机制会议记录")
    heads = ["序号", "会议日期", "会议地点", "主持人", "参加单位及人员",
             "会议议题", "议定事项", "责任单位/责任人", "完成时限", "落实情况", "备注"]
    widths = [6, 14, 16, 12, 30, 30, 40, 20, 14, 24, 12]
    _title_row(ws, "%s外包工程安全生产委员会（协同工作机制）会议记录" % MINE, len(heads))
    _header(ws, 2, heads, widths, height=46)
    _blank_rows(ws, 3, 12, len(heads), 40)
    ws.cell(row=16, column=1,
            value="依据：发包单位应当组织承包单位及其项目部建立健全外包工程协同工作机制，"
                  "共同成立安全生产委员会，定期研究安全生产问题，将外包工程风险分级管控、隐患排查治理、"
                  "安全教育培训、领导带班下井、事故报告与快速处置等工作纳入协同工作范围"
                  "（矿安〔2021〕55号第五条）。").font = B_FONT

    # ---------------- 13 人员入矿与培训持证
    ws = _ws(wb, "13 人员入矿与培训台账")
    heads = ["序号", "姓名", "身份证号", "所属承包单位/项目部", "工种/岗位",
             "是否新入职人员", "入矿三级安全教育培训日期及学时", "培训考核成绩",
             "特种作业操作证号/工种", "证件有效期至", "工伤保险/安责险参保情况",
             "体检情况", "入矿日期", "离矿日期", "是否劳务派遣", "备注"]
    widths = [6, 10, 22, 24, 14, 12, 22, 12, 22, 14, 20, 14, 12, 12, 12, 12]
    _title_row(ws, "%s外包人员入矿登记与培训持证台账" % MINE, len(heads))
    _header(ws, 2, heads, widths, height=56)
    _blank_rows(ws, 3, 30, len(heads), 28)
    ws.freeze_panes = "C3"
    ws.cell(row=35, column=1,
            value="要求：承包方新入职人员必须经培训合格后上岗，特种作业人员必须持证上岗；"
                  "井下不得存在劳务派遣用工（“是否劳务派遣”栏填“是”的，须立即清退并整改）。"
                  "依据：原国家安全生产监督管理总局令第62号第二十一条、矿安〔2021〕55号第八条、"
                  "矿安〔2026〕86号第三条通用第9项、第11项。").font = B_FONT

    # ---------------- 14 领导带班下井
    ws = _ws(wb, "14 领导带班下井记录")
    heads = ["序号", "带班日期", "班次", "发包方带班领导（姓名/职务）",
             "承包方带班领导（姓名/职务）", "下井时间", "升井时间",
             "巡查路线及重点部位", "发现的问题隐患", "现场处置及整改措施",
             "入井人数", "交接班情况", "带班领导签字", "备注"]
    widths = [6, 14, 10, 22, 22, 12, 12, 30, 30, 30, 10, 22, 14, 12]
    _title_row(ws, "%s（发包方与承包方）领导双带班下井记录表" % MINE, len(heads))
    _header(ws, 2, heads, widths, height=56)
    _blank_rows(ws, 3, 20, len(heads), 34)
    ws.freeze_panes = "C3"
    ws.cell(row=25, column=1,
            value="依据：《金属非金属地下矿山企业领导带班下井及监督检查暂行规定》"
                  "（原国家安全生产监督管理总局令第34号）；矿安〔2022〕4号第（八）项"
                  "（实行发包单位和承包单位领导双带班下井制度）；"
                  "矿安〔2026〕86号第三条通用第12项（地下矿山工程项目是否执行领导带班下井制度）。").font = B_FONT

    # ---------------- 15 应急预案衔接与演练
    ws = _ws(wb, "15 应急预案衔接与演练")
    heads = ["序号", "承包单位/项目部", "现场应急处置方案名称及编制日期",
             "是否纳入发包方应急预案体系（纳入日期及文件编号）", "预案备案情况",
             "演练名称", "演练类型\n（综合/专项/现场处置）", "演练日期",
             "参演人数", "演练发现问题及整改情况", "评估人/评估日期", "备注"]
    widths = [6, 24, 28, 30, 18, 26, 16, 14, 10, 36, 16, 12]
    _title_row(ws, "%s外包工程应急预案衔接与演练记录表" % MINE, len(heads))
    _header(ws, 2, heads, widths, height=56)
    _blank_rows(ws, 3, 12, len(heads), 34)
    ws.cell(row=16, column=1,
            value="要求：发包方应当督促承包方编制生产安全事故应急预案，并将其纳入本单位应急预案体系，"
                  "定期组织演练；分项承包单位编制的现场应急处置方案应当纳入发包单位应急预案体系。"
                  "承包单位每年至少组织一次综合应急预案演练或者专项应急预案演练，"
                  "每半年至少组织一次现场处置方案演练。依据：原国家安全生产监督管理总局令第62号第十五条、"
                  "第二十五条，矿安〔2021〕55号第十三条。").font = B_FONT

    # ---------------- 16 施工营地选址风险评估
    ws = _ws(wb, "16 营地选址风险评估")
    heads = ["序号", "项目名称", "施工营地位置", "营地与危崖、塌陷区、行洪河道、低洼易涝区、"
             "滑坡泥石流威胁区域的关系", "危险源辨识与风险评估开展日期",
             "专家现场勘察日期及专家名单", "勘察论证结论", "是否满足安全要求",
             "整改措施及完成日期", "编制人", "审核人/日期", "备注"]
    widths = [6, 22, 24, 42, 22, 24, 30, 12, 22, 14, 16, 12, 12]
    _title_row(ws, "%s外包工程新开工项目施工营地选址风险评估与专家勘察记录表" % MINE, len(heads))
    _header(ws, 2, heads, widths, height=60)
    _blank_rows(ws, 3, 8, len(heads), 40)
    ws.cell(row=12, column=1,
            value="依据：承包方新开工项目施工营地应当提前开展危险源辨识与风险评估，组织专家开展现场勘察；"
                  "营地不得设在危崖、塌陷区、行洪河道、低洼易涝区及滑坡泥石流威胁区域"
                  "（矿安〔2026〕86号第三条非煤矿山第8项；渝应急发〔2025〕82号第三条第（二）项第9、10目）。").font = B_FONT

    # ---------------- 17 无外包情形说明
    ws = _ws(wb, "17 无外包情形说明")
    _title_row(ws, MINE + "未发生外包的工程（作业）环节情形说明", 4)
    ws.column_dimensions['A'].width = 6
    ws.column_dimensions['B'].width = 30
    ws.column_dimensions['C'].width = 60
    ws.column_dimensions['D'].width = 24
    _header(ws, 2, ["序号", "工程（作业）环节", "本矿实施方式及依据（是否外包、实施主体、审批情况）",
                    "佐证材料及编号"], [6, 30, 60, 24], height=40)
    items = [
        "井下采矿（落矿、铲装、运输）", "井下掘进（含井巷维修）", "爆破作业",
        "主通风系统运行管理", "主提升系统运行管理", "供排水系统运行管理",
        "供配电系统运行管理", "主供风系统运行管理", "六大系统维护",
        "地面生产系统（筛分、装载）", "设备安装、检修", "地质勘探及技术服务",
        "其他",
    ]
    r = 3
    for i, it in enumerate(items, start=1):
        ws.cell(row=r, column=1, value=i)
        ws.cell(row=r, column=2, value=it)
        for cidx in range(1, 5):
            c = ws.cell(row=r, column=cidx)
            c.font = B_FONT
            c.border = BORDER
            c.alignment = WRAPL if cidx == 3 else WRAP
        ws.row_dimensions[r].height = 28
        r += 1
    ws.cell(row=r + 1, column=1,
            value="说明：本矿确无外包的环节，应当在本表逐项填明实施方式（本单位自行组织），"
                  "并附内部审批、人员配备、资质证件等佐证材料；不得以本表替代应当填报的"
                  "《非煤矿山外包自查情况统计表》。").font = B_FONT

    # ---------------- 18 迎检资料清单
    ws = _ws(wb, "18 迎检资料清单")
    heads = ["序号", "资料名称", "对应检查内容", "责任科室", "责任人", "是否齐备", "存放位置/编号", "备注"]
    widths = [6, 46, 30, 14, 12, 12, 20, 16]
    _title_row(ws, "%s矿山外包工程专项检查迎检资料清单" % MINE, len(heads))
    _header(ws, 2, heads, widths, height=40)
    docs = [
        ("有效期内采矿许可证、安全生产许可证、营业执照副本复印件", "发包方主体资格", "综合办公室"),
        ("矿山外包工程专项检查自查工作方案及自查工作组文件", "组织方式·企业自查", "安全环保科"),
        ("矿山外包工程专项检查自查对照表（逐条）", "重点检查内容全部条目", "安全环保科"),
        ("自查问题隐患“五定”整改清单及整改前后影像资料", "问题隐患整改落实", "安全环保科"),
        ("非煤矿山外包自查情况统计表（附件2口径）", "材料报送", "安全环保科"),
        ("外包工程基础信息台账", "涉及外包工程及项目部底数", "生产技术科"),
        ("承包单位资质审查表及营业执照、施工资质、安全生产许可证、"
         "爆破作业单位许可证复印件", "通用第2项；非煤第4项", "综合办公室"),
        ("安全生产管理协议原件及抄送属地监管部门的证明（10日内）", "通用第1项", "安全环保科"),
        ("外包工程安全技术交底记录及提供资料清单", "通用第7项", "生产技术科"),
        ("外包工程安全生产费用测算、拨付与使用台账及票据", "通用第5项", "财务科"),
        ("项目部人员配备及身份核查表，含劳动合同、社保缴纳凭证、"
         "学历职称证书、注册安全工程师证书", "非煤第5项", "综合办公室"),
        ("特种作业人员操作证台账及证书复印件", "通用第9项", "安全环保科"),
        ("安全教育培训档案（一人一档）、新入职人员培训考核记录", "通用第9项、第10项", "安全环保科"),
        ("承包方法定代表人（实际控制人或者主要负责人）"
         "对项目部每半年至少1次现场检查的记录及台账", "通用第10项", "综合办公室"),
        ("发包方主要负责人每月对外包工程现场监督检查记录", "非煤第3项", "安全环保科"),
        ("外包工程安全生产绩效考核制度、考核细则及月度、年度考核记录", "非煤第3项", "安全环保科"),
        ("外包工程安全生产委员会（协同工作机制）成立文件及会议记录", "统一协调管理", "安全环保科"),
        ("领导带班下井制度、双带班下井记录及考核台账", "通用第12项", "调度室"),
        ("井下劳动用工形式说明及劳动合同台账（证明无劳务派遣用工）", "通用第11项", "综合办公室"),
        ("外包工程现场应急处置方案、纳入本单位应急预案体系的证明、演练记录", "通用第6项", "安全环保科"),
        ("新开工项目施工营地选址危险源辨识、风险评估及专家勘察记录", "非煤第8项", "生产技术科"),
        ("采掘工程发包审批文件、承包单位数量说明及无转包分包承诺书", "非煤第2项、第6项", "生产技术科"),
        ("主通风、主提升、供排水、供配电、主供风系统运行管理未分项发包的说明",
         "非煤第1项", "机电科、通风科"),
        ("全国采掘施工企业信息管理系统（https://www.ksaq.org.cn:3015/）填报截图", "信息填报", "综合办公室"),
        ("自查自改报告及报送属（驻）地监管部门的报送凭证", "材料报送", "安全环保科"),
        ("采掘（剥）施工队伍组织方式论证结论、实施方案及推进台账（矿安〔2026〕78号，"
         "2027年5月1日前完成自建队伍或整体托管）", "队伍规范化推进", "生产技术科、综合办公室"),
    ]
    r = 3
    for i, (name, src, dept) in enumerate(docs, start=1):
        ws.cell(row=r, column=1, value=i)
        ws.cell(row=r, column=2, value=name)
        ws.cell(row=r, column=3, value=src)
        ws.cell(row=r, column=4, value=dept)
        for cidx in range(1, len(heads) + 1):
            c = ws.cell(row=r, column=cidx)
            c.font = B_FONT
            c.border = BORDER
            c.alignment = WRAPL if cidx in (2, 3) else WRAP
        ws.row_dimensions[r].height = 32
        r += 1

    # ---------------- 19 采掘（剥）施工队伍组织方式推进台账
    ws = _ws(wb, "19 采掘队伍规范化推进")
    heads = ["序号", "推进事项", "内容要点（按矿安〔2026〕78号）", "责任人/责任科室", "计划完成时间",
             "实际完成时间", "完成情况/佐证材料", "备注"]
    widths = [6, 30, 66, 20, 16, 16, 30, 16]
    _title_row(ws, "%s采掘（剥）施工队伍组织方式推进台账（矿安〔2026〕78号）" % MINE, len(heads))
    _header(ws, 2, heads, widths, height=40)
    rows = [
        ("一、确定组织方式", "在自招采掘（剥）施工人员、整建制接收采掘（剥）施工单位人员、"
                             "与采掘（剥）施工单位共同出资组建由本矿控股且具有法人资格的专业化公司、"
                             "使用同属一家上级公司的专业化施工队伍、整体托管五种方式中确定一种，"
                             "形成书面论证结论并报属地监管监察部门。", "", "2026-10-31", "", "", ""),
        ("二、整体托管（如适用）", "整体托管以独立的生产系统为最小单元，范围包括所有生产系统和调度室、安全监控室、"
                                   "提升机房、通（压）风机房、充填站（场）、排土场、供配电场所、运输系统等"
                                   "设备设施的运行管理；承托方原则上为大型非煤矿山企业或者具有矿山工程施工"
                                   "总承包一级及以上资质的企业；实施整体托管须按规定办理安全生产许可证后方可"
                                   "组织生产，不得分包、转包。", "", "2026-12-31", "", "", ""),
        ("三、方案制定", "编制采掘（剥）施工队伍自建（或整体托管）实施方案，明确实施路径、"
                         "资金测算、人员招聘（接收）计划、过渡期安全管理措施。", "", "2026-12-31", "", "", ""),
        ("四、人员合同与保险", "与新招（接收）从业人员依法签订劳动合同、按规定缴纳保险；"
                               "整建制接收的，将人员全面纳入本矿生产调度、安全管理、技能培训与劳动管理体系；"
                               "井下不得使用劳务派遣工。", "", "2027-03-31", "", "", ""),
        ("五、教育培训", "组织集中安全教育培训，保证从业人员熟悉安全生产条件、风险灾害、避灾路线、"
                         "自救互救等内容，经安全生产教育和培训合格后方可上岗。", "", "2027-03-31", "", "", ""),
        ("六、机构与人员配备", "按规定建立安全生产管理机构，配备“五职”矿长、“五科”专业技术人员、"
                               "特种作业人员和技能熟练的员工队伍。", "", "2027-04-30", "", "", ""),
        ("七、制度规程", "建立健全全员安全生产责任制和安全生产制度，制定各岗位安全操作规程。", "", "2027-04-30", "", "", ""),
        ("八、证照手续", "按规定办理（变更）安全生产许可证等相关证照手续。", "", "2027-04-30", "", "", ""),
        ("九、过渡期安全措施", "针对人员供给不足、队伍磨合不力、工资总额受限、事故反弹回潮等风险，"
                               "制定并落实过渡期安全管理措施，科学排定生产计划，强化人员实操培训。", "", "全过程", "", "", ""),
        ("十、完成时限", "非煤地下生产矿山应当于2027年5月1日前完成自建队伍或者整体托管；"
                         "逾期未完成的，依法依规责令停产整顿。", "", "2027-05-01", "", "", ""),
    ]
    r = 3
    for i, (a, b, who, when, act, mat, note) in enumerate(rows, start=1):
        vals = [i, a, b, who, when, act, mat, note]
        for cidx, v in enumerate(vals, start=1):
            c = ws.cell(row=r, column=cidx, value=v)
            c.font = B_FONT
            c.border = BORDER
            c.alignment = WRAPL if cidx in (2, 3, 7) else WRAP
        ws.row_dimensions[r].height = 58
        r += 1
    ws.cell(row=r + 1, column=1,
            value="依据：《国家矿山安全监察局关于规范金属非金属生产矿山采掘（剥）施工队伍的意见》"
                  "（矿安〔2026〕78号，2026年6月25日印发，自印发之日起施行）第一条、第二条第（一）项、"
                  "第三条、第四条、第五条第（十）项、第（十一）项。").font = B_FONT

    p = os.path.join(OUT_DIR, "%s矿山外包工程专项检查自查表单包_%s.xlsx" % (MINE, DATE_TAG))
    wb.save(p)
    return p

# ============================================================ C 安全生产管理协议
def build_agreement():
    doc = new_doc()
    title(doc, "外包工程安全生产管理协议")
    title(doc, "（范本）")

    body(doc, "发包单位（甲方）：" + COMPANY + MINE)
    body(doc, "承包单位（乙方）：______________________")
    body(doc, "工程（作业）名称：______________________")
    body(doc, "工程（作业）地点：______________________")
    body(doc, "协议签订地点：__________________________")

    body(doc, "为加强外包工程安全生产管理，明确双方安全生产管理职责，有效防范和遏制生产安全事故，"
              "依据《中华人民共和国安全生产法》《中华人民共和国矿山安全法》、"
              "《非煤矿山外包工程安全管理暂行办法》（原国家安全生产监督管理总局令第62号）、"
              "《关于加强金属非金属地下矿山外包工程安全管理的若干规定》（矿安〔2021〕55号）、"
              "《关于加强非煤矿山安全生产工作的指导意见》（矿安〔2022〕4号）等法律、法规、规章和"
              "规范性文件的规定，经甲乙双方协商一致，签订本协议。")

    h1(doc, "第一条　协议效力")
    body(doc, "本协议作为双方签订的《______________________》工程承包合同的附件，"
              "与承包合同具有同等法律效力。本协议与承包合同约定不一致的，以本协议约定的"
              "安全生产管理职责为准。本协议自双方签字盖章之日起生效，至工程（作业）竣工验收合格"
              "并办结相关手续之日止。")

    h1(doc, "第二条　安全生产责任划分")
    body(doc, "外包工程的安全生产由甲方负主体责任，乙方对其施工现场的安全生产负责。"
              "外包工程有多个承包单位的，甲方对多个承包单位的安全生产工作实施统一协调、管理。"
              "乙方有权拒绝甲方的违章指挥和强令冒险作业。")

    h1(doc, "第三条　安全投入保障")
    body(doc, "一、甲方是外包工程安全投入的责任主体，应当按照国家有关规定和合同约定及时、足额"
              "向乙方提供保障施工作业安全所需的资金，明确安全投入项目和金额，并监督乙方落实到位。")
    body(doc, "二、本外包工程安全生产费用额度为人民币________万元，或者按合同价款的______%"
              "（单价比例）计提，并明确使用范围：______________________。安全生产费用不得作为"
              "工程竞标费用内容。")
    body(doc, "三、对合同约定以外发生的隐患排查治理和地下矿山通风、支护、防治水等所需费用，"
              "由甲方提供合同价款以外的资金，保障安全生产需要。")
    body(doc, "四、乙方应当制定年度安全生产费用使用计划，建立健全安全生产费用使用制度和台账，"
              "及时将甲方投入的安全资金落实到位，不得挪作他用。")

    h1(doc, "第四条　安全设施和施工条件")
    body(doc, "一、甲方应当向乙方提供与外包工程安全生产相关的勘察、设计、风险评价、检测检验和"
              "应急救援等资料，并保证资料的真实性、完整性和有效性。")
    body(doc, "二、甲方负责提供符合安全生产条件要求的供风、供水、供电、提升运输、通风、排水等"
              "基础条件和主要设备设施，并按规定进行检测检验。")
    body(doc, "三、乙方应当依据有关规定制定施工方案，按设计组织施工，加强现场作业安全管理，"
              "落实各项规章制度和安全操作规程；配备与工程施工作业相适应的设备设施、"
              "安全防护用品并保证其处于安全状态。")
    body(doc, "四、甲方不得要求乙方使用应当淘汰的危及生产安全的工艺、设备，"
              "不得强行提供存在严重质量问题、影响安全生产的设备、材料。")

    h1(doc, "第五条　隐患排查与治理")
    body(doc, "一、甲方对乙方的安全生产工作统一协调、管理，定期进行安全检查，"
              "发现安全问题及时督促乙方整改，并实行闭环管理。")
    body(doc, "二、乙方应当依照有关规定推进风险分级管控和隐患排查治理工作，定期排查并及时治理"
              "事故隐患，并建立台账。乙方发现事故隐患后应当立即治理；不能立即治理的，"
              "应当采取必要的防范措施，并及时书面报告甲方协商解决。")
    body(doc, "三、甲方建立健全外包工程安全生产考核机制，对乙方每年至少进行1次"
              "安全生产考核；对乙方及其项目部每月进行1次安全生产绩效考核。"
              "甲方主要负责人每月至少组织相关人员对乙方执行安全生产法律法规、隐患排查治理、"
              "教育培训等情况进行1次监督检查。")
    body(doc, "四、双方共同成立外包工程安全生产委员会，建立协同工作机制，定期研究安全生产问题，"
              "将风险分级管控、隐患排查治理、安全教育培训、领导带班下井、事故报告与快速处置等工作"
              "纳入协同工作范围。")

    h1(doc, "第六条　安全教育与培训")
    body(doc, "一、甲方对乙方实行管理、培训、检查、考核、奖惩“五统一”，将乙方及其项目部"
              "纳入本单位安全管理体系，实行统一管理；乙方从业人员的安全培训档案与甲方同步建立，"
              "实行“一人一档”。")
    body(doc, "二、乙方新入职人员必须经培训合格后上岗，特种作业人员必须持证上岗；"
              "乙方应当接受甲方组织的安全生产培训与指导，加强对本单位从业人员的安全生产教育和培训，"
              "保证从业人员掌握必需的安全生产知识和操作技能；定期对项目部人员进行安全生产教育培训"
              "与考核。")
    body(doc, "三、乙方项目部的管理人员、技术人员、特种作业人员必须是乙方上级法人单位的正式职工，"
              "不得使用劳务派遣人员、临时人员；井下不得存在劳务派遣用工。")

    h1(doc, "第七条　事故应急救援")
    body(doc, "一、甲方应当督促乙方编制外包工程生产安全事故应急预案，并将其纳入本单位应急预案体系，"
              "定期组织演练。分项承包的，乙方应当编制现场应急处置方案，并纳入甲方应急预案体系，"
              "配合甲方定期进行演练。")
    body(doc, "二、乙方每年至少组织1次综合应急预案演练或者专项应急预案演练，"
              "每半年至少组织1次现场处置方案演练。")
    body(doc, "三、外包工程发生生产安全事故后，事故现场有关人员应当立即向乙方及其项目部负责人报告；"
              "乙方及其项目部负责人接到事故报告后，应当立即如实向甲方报告，并启动相应应急预案，"
              "采取有效措施组织抢救，防止事故扩大。甲方接到事故报告后，立即启动相关事故应急预案，"
              "并依照《生产安全事故报告和调查处理条例》的规定，立即如实向事故发生地县级以上人民政府"
              "负有安全生产监督管理职责的有关部门报告。外包工程发生事故的，事故数据纳入甲方统计范围。")

    h1(doc, "第八条　安全检查与考评")
    body(doc, "一、甲方依法设置安全生产管理机构或者配备专职安全生产管理人员，"
              "对乙方外包工程的安全生产实施管理和监督；配备专职安全生产管理人员和采矿、机电、通风、"
              "地测（防治水）等工程技术人员。")
    body(doc, "二、甲方审查乙方的非煤矿山安全生产许可证和相应资质，审查项目部的安全生产管理机构、"
              "规章制度和操作规程、工程技术人员、主要设备设施、安全教育培训和负责人、"
              "安全生产管理人员、特种作业人员持证上岗等情况；不得将外包工程发包给不具备安全生产许可证"
              "和相应资质的承包单位。")
    body(doc, "三、乙方应当在登记注册地以外的省、自治区、直辖市从事施工作业的，"
              "向作业所在地县级人民政府负有安全生产监督管理职责的部门书面报告外包工程概况和"
              "本单位资质等级、主要负责人、安全生产管理人员、特种作业人员、主要安全设施设备等情况，"
              "并接受其监督检查。")
    body(doc, "四、乙方应当加强对所属项目部的安全管理，每半年至少进行1次安全生产检查，"
              "对项目部人员每年至少进行1次安全生产教育培训与考核。")
    body(doc, "五、甲方和乙方应当严格执行领导带班下井制度，实行发包方和承包方领导双带班下井，"
              "并按要求填写带班记录。")

    h1(doc, "第九条　禁止性约定")
    body(doc, "一、甲方不得擅自压缩外包工程合同约定的工期，不得违章指挥或者强令乙方及其从业人员"
              "冒险作业。")
    body(doc, "二、甲方不得将地下矿山一个生产系统分项发包给超过3家承包单位；"
              "在地下矿山正常生产期间，不得将主通风、主提升、供排水、供配电、主供风系统及其"
              "设备设施的运行管理进行分项发包。")
    body(doc, "三、金属非金属地下矿山严禁将爆破作业专项外包。乙方为采掘工程整体承包单位的，"
              "应当同时具备矿山工程施工总承包资质、非煤矿山安全生产许可证和相应爆破资质。")
    body(doc, "四、小型金属非金属地下生产矿山井下采矿、掘进工程发包的，除爆破承包单位外，"
              "承包单位不得超过1家。")
    body(doc, "五、乙方不得转包其承揽的外包工程，分项承包单位不得将其承揽的外包工程再次分包；"
              "不得以转让、出租、出借资质证书等方式允许他人以本单位的名义承揽工程。")

    h1(doc, "第十条　违约责任")
    body(doc, "一、一方未履行本协议约定的安全生产管理职责，导致发生生产安全事故或者造成损失的，"
              "依法承担相应的赔偿责任。")
    body(doc, "二、乙方存在转包、违法分包、资质挂靠，或者项目部人员不符合规定、不属于本单位正式职工，"
              "或者其从业人员未经培训上岗、特种作业人员未持证上岗等情形的，甲方有权要求乙方限期整改；"
              "逾期未整改或者情节严重的，甲方有权解除承包合同并清退违规外包队伍，由此造成的损失由"
              "乙方承担。")
    body(doc, "三、甲方存在未按约定提供安全生产费用、未进行安全技术交底、违章指挥或者强令冒险作业等"
              "情形的，乙方有权拒绝并报告属地负有安全生产监督管理职责的部门。")
    body(doc, "四、双方有严重违法失信行为的，依据有关规定纳入安全生产领域严重失信名单管理，"
              "实施联合惩戒。")

    h1(doc, "第十一条　其他约定")
    body(doc, "一、本协议未尽事宜，双方另行签订补充协议，补充协议与本协议具有同等效力。")
    body(doc, "二、本协议一式____份，甲乙双方各持____份，报属地负有安全生产监督管理职责的部门"
              "备案____份。")
    body(doc, "三、双方在签订工程承包合同时进行安全技术交底，并在本协议签订后10日内"
              "抄送外包工程所在地矿山安全监管部门。")

    body(doc, "")
    t = doc.add_table(rows=4, cols=2)
    t.style = 'Table Grid'
    data = [("发包单位（甲方）：" + COMPANY + MINE, "承包单位（乙方）："),
            ("法定代表人（或委托代理人）：", "法定代表人（或委托代理人）："),
            ("安全生产管理人员（签字）：", "项目部负责人（签字）："),
            ("签订日期：　　年　　月　　日", "签订日期：　　年　　月　　日")]
    for i, (a, b) in enumerate(data):
        set_cell(t.rows[i].cells[0], a, Pt(12), align=WD_ALIGN_PARAGRAPH.LEFT)
        set_cell(t.rows[i].cells[1], b, Pt(12), align=WD_ALIGN_PARAGRAPH.LEFT)
    for row in t.rows:
        row.cells[0].width = Cm(7.8)
        row.cells[1].width = Cm(7.8)

    p = os.path.join(OUT_DIR, "%s外包工程安全生产管理协议（范本）_%s.docx" % (MINE, DATE_TAG))
    doc.save(p)
    return p


# ============================================================== D 自查报告模板
def build_report():
    doc = new_doc()
    title(doc, COMPANY + MINE)
    title(doc, "矿山外包工程专项检查自查报告")
    title(doc, "（模板）")

    body(doc, "国家矿山安全监察局重庆局、XX县应急管理局：")
    body(doc, "按照《国家矿山安全监察局关于开展矿山外包工程专项检查的通知》（矿安〔2026〕86号）、"
              "《国家矿山安全监察局关于规范金属非金属生产矿山采掘（剥）施工队伍的意见》"
              "（矿安〔2026〕78号）和《重庆市应急管理局关于开展非煤矿山外包工程安全检查执法的通知》"
              "（渝应急发〔2025〕82号）要求，本矿自即日起组织开展了矿山外包工程专项检查自查自改工作。"
              "现将自查情况报告如下。")

    h1(doc, "一、矿山基本情况")
    body(doc, "本矿隶属于" + COMPANY + "，位于________，开采矿种为________，"
              "开采方式为地下开采，生产规模3万吨/年，采矿许可证号________，有效期至________；"
              "安全生产许可证号________，有效期至________。按《金属非金属矿山生产建设规模分类一览表》"
              "（矿安〔2021〕55号附件）属____型矿山。本矿现有职工____人，"
              "其中井下作业人员____人。")

    h1(doc, "二、自查工作开展情况")
    body(doc, "一、组织领导。本矿印发《" + MINE + "矿山外包工程专项检查自查工作方案》，"
              "成立以矿长（主要负责人）为组长的自查工作组，明确职责分工。")
    body(doc, "二、自查时间。即日起至2026年10月31日，分自查摸底、整改落实、汇总报送三个阶段推进。")
    body(doc, "三、自查方式。对照矿安〔2026〕86号文确定的矿山通用13项、非煤矿山8项重点检查内容"
              "逐条核查，采取查阅资料、现场检查、人员问询、账物核对等方式进行，"
              "形成《矿山外包工程专项检查自查对照表》和《外包工程基础信息台账》。")

    h1(doc, "三、外包工程基本情况")
    body(doc, "经自查摸底，本矿外包工程（作业）情况如下：")
    body(doc, "（一）发包范围。______________________。")
    body(doc, "（二）承包单位情况。共____家，分别为：______________________；"
              "项目部____个，项目部名称及所在地：______________________。")
    body(doc, "（三）承包单位数量控制情况。本矿属小型金属非金属地下生产矿山，井下采矿、掘进工程"
              "发包的，除爆破承包单位外，承包单位____家，符合不超过1家的规定；"
              "地下矿山一个生产系统分项发包的承包单位共____家，符合不超过3家的规定。")
    body(doc, "（四）爆破作业实施主体。本矿井下爆破作业由______________________实施，"
              "（□本单位自行组织，已取得爆破作业单位许可证，证号________，有效期至________；"
              "□由采掘工程整体承包单位实施，该单位具备矿山工程施工总承包____级资质、"
              "非煤矿山安全生产许可证号________、爆破作业单位许可证号________），"
              "不存在将爆破作业专项外包的情形。")
    body(doc, "（五）系统运行管理。主通风、主提升、供排水、供配电、主供风系统及其设备设施的"
              "运行管理由本矿统一负责，未进行分项发包。")
    body(doc, "（六）劳动用工形式。本矿及承包单位井下作业人员均为本单位正式职工，"
              "不存在劳务派遣用工，未使用临时人员。")
    body(doc, "本矿未发生外包的工程（作业）环节为：______________________，"
              "相关实施方式及佐证材料见《未发生外包的工程（作业）环节情形说明》。")

    h1(doc, "四、逐条自查情况")
    body(doc, "按矿安〔2026〕86号文重点检查内容逐条自查，结果如下。")
    h2(doc, "（一）矿山通用事项13项")
    for s in GENERAL:
        body(doc, s + "　自查情况：______________________。")
    h2(doc, "（二）非煤矿山事项8项")
    for s in NONCOAL:
        body(doc, s + "　自查情况：______________________。")

    h1(doc, "五、自查发现的问题隐患及整改情况")
    body(doc, "本次自查共发现问题隐患____项（条），其中重大事故隐患____项（条）。"
              "已全部纳入“五定”整改清单，按定整改措施、定责任人、定整改资金、定整改时限、"
              "定应急预案的要求落实整改。具体情况如下：")
    body(doc, "（一）______________________。整改措施：______________________；"
              "责任人：______；整改资金：______万元；整改时限：______；应急预案：______；"
              "整改情况：□已整改完成　□正在整改（计划完成时间：______）。")
    body(doc, "（二）______________________。整改措施：______________________；"
              "责任人：______；整改资金：______万元；整改时限：______；应急预案：______；"
              "整改情况：□已整改完成　□正在整改（计划完成时间：______）。")
    body(doc, "（三）其他问题隐患及整改情况见附件《自查问题隐患“五定”整改清单》。")
    body(doc, "截至本报告报送之日，已整改完成____项（条），整改完成率____%；"
              "未整改完成的____项（条）已明确整改责任、措施、资金、时限和应急预案，"
              "在整改期间采取____________安全防范措施，确保整改期间安全生产。")

    h1(doc, "六、下一步工作措施")
    body(doc, "一、严格落实外包工程安全生产主体责任，对承包单位及其项目部实行统一管理，"
              "做到管理、培训、检查、考核、奖惩“五统一”，严禁以包代管、包而不管。")
    body(doc, "二、坚持矿长（主要负责人）每月至少1次对外包工程现场监督检查，"
              "持续开展外包工程安全生产绩效考核，考核结果与工程款拨付、后续合作挂钩。")
    body(doc, "三、严格执行领导带班下井制度，落实发包方与承包方领导双带班下井要求。")
    body(doc, "四、加强承包单位项目部人员身份和持证核查，杜绝劳务派遣用工和人员无证上岗；"
              "配合属地监管部门核实全国采掘施工企业信息管理系统填报信息，确保真实准确。")
    body(doc, "五、把外包工程安全管理纳入日常隐患排查治理体系，实现问题隐患动态清零、闭环销号。")
    body(doc, "六、按照矿安〔2026〕78号要求，加快推进采掘（剥）施工队伍自建或者整体托管，"
              "确保2027年5月1日前完成规定任务，过渡期严格落实安全管控措施，确保平稳有序过渡。")

    h1(doc, "七、采掘（剥）施工队伍规范化推进情况")
    body(doc, "按照《国家矿山安全监察局关于规范金属非金属生产矿山采掘（剥）施工队伍的意见》"
              "（矿安〔2026〕78号）关于非煤地下生产矿山应当于2027年5月1日前完成自建采掘（剥）"
              "施工队伍或者委托具备相应条件的企业整体托管的要求，本矿已明确采掘（剥）施工队伍"
              "组织方式为：______________________。")
    body(doc, "本矿已倒排时间节点：2026年10月底前完成现状摸底和组织方式论证；"
              "2026年12月底前完成方案制定、资金测算和人员招聘（接收）计划报批；"
              "2027年3月底前完成人员到位、劳动合同签订、保险缴纳、教育培训和考核；"
              "2027年4月底前完成机构人员配备、制度规程修订和证照手续办理；"
              "2027年5月1日前达到规定要求。推进情况见附件《采掘（剥）施工队伍组织方式推进台账》。")

    h1(doc, "八、附件")
    body(doc, "附件1：矿山外包工程专项检查自查对照表")
    body(doc, "附件2：自查问题隐患“五定”整改清单")
    body(doc, "附件3：非煤矿山外包自查情况统计表")
    body(doc, "附件4：外包工程基础信息台账")
    body(doc, "附件5：承包单位资质审查表及证件复印件")
    body(doc, "附件6：项目部人员配备及身份核查表")
    body(doc, "附件7：外包工程安全生产费用台账")
    body(doc, "附件8：发包方主要负责人月度现场监督检查记录")
    body(doc, "附件9：外包工程安全生产绩效考核记录")
    body(doc, "附件10：采掘（剥）施工队伍组织方式推进台账")
    body(doc, "附件11：其他佐证材料")

    body(doc, "")
    sign(doc, COMPANY + MINE)
    sign(doc, "　　　　年　　月　　日")

    p = os.path.join(OUT_DIR, "%s矿山外包工程专项检查自查报告（模板）_%s.docx" % (MINE, DATE_TAG))
    doc.save(p)
    return p


if __name__ == "__main__":
    os.makedirs(OUT_DIR, exist_ok=True)
    for f in (build_plan, build_forms, build_agreement, build_report):
        print("OK", f())
