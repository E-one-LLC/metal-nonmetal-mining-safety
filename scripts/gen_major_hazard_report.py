# -*- coding: utf-8 -*-
"""
重大事故隐患上报报告（报属地应急管理局）生成器
依据：《安全生产事故隐患排查治理暂行规定》（安监总局令第16号）第十四条
      —— 重大事故隐患应当及时向安全监管监察部门报告，报告内容包括：
         隐患的现状及其产生原因；隐患的危害程度和整改难易程度分析；隐患的治理方案。
      矿安〔2024〕116号（动态清零·一库三机制）、矿安〔2026〕77号（一库四机制）。

用法：python gen_major_hazard_report.py [输出目录]
默认输出：当前目录下生成 docx
"""
import sys, os
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ============ 本矿参数（按需修改） ============
COMPANY      = "某某矿业有限公司"          # 公司全称（落款/版头）
MINE         = "XX矿区XX一井"      # 矿山全称
FILE_HEADER  = "某某矿业有限公司文件"       # 红头
DOC_NO       = "某司发〔2026〕  号"             # 文号（序号由办公室填）
ISSUER       = "签发人："                         # 签发人
BUREAU       = "XX县应急管理局"                 # 主送机关
COPY_TO      = "XX乡（镇）人民政府"                   # 抄送
PRINT_OFFICE = "某某矿业有限公司办公室"     # 印发机关

FIND_DATE    = "2026年9月21日"                    # 排查发现日期
REPORT_DATE  = "2026年9月21日"                    # 报告日期
LEADER       = "亢志辽"                           # 主要负责人

# 隐患条目（可多条；本例 1 条）
HAZARDS = [
    {
        "name": "人员定位系统运行不正常（安全检查人员携带入井的人员标识卡，系统未显示）",
        "desc": "在进行月度排查时，发现安全检查人员携带入井的人员标识卡，系统未显示，人员定位系统运行不正常。人员定位系统运行不正常，导致井下人员位置失联、无法实时监测，一旦发生冒顶、中毒窒息、火灾等险情，救援人员无法快速准确判定遇险人员位置与人数，将严重延误撤人与救援，极易造成事故扩大和群死群伤，构成重大生产安全事故隐患。",
        "measure": "更换或维修故障设备：失效标识卡更换并重新注册绑定；定位分站、读卡器、电源模块、损坏线缆更换或维修；服务器及客户端软件修复。增补信号薄弱区分站或中继，校验备用电源续航（断电后持续供电≥2h），完成系统带负荷联调与试运行，确保所有入井人员标识卡实时显示、轨迹连续、报警功能正常。",
        "deadline": "2026年12月31日前",
    },
]

PLAN_NAME = "《XX矿区XX一井2026年9月自查人员定位系统运行不正常重大事故隐患治理方案》"

# ============ 字体 / 版式 ============
F_TITLE = "方正小标宋_GBK"   # 标题
F_BODY  = "方正仿宋_GBK"     # 正文
F_H1    = "黑体"             # 一级标题
F_H2    = "楷体_GB2312"      # 二级标题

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

def body_para(doc, text, font=F_BODY, size=16, bold=False, indent_chars=2,
              align=WD_ALIGN_PARAGRAPH.JUSTIFY, space=30, color=None):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = Pt(space)
    pf.line_spacing_rule = 4  # EXACT 固定值
    pf.alignment = align
    if indent_chars:
        pf.first_line_indent = Pt(size * indent_chars)
    r = p.add_run(text)
    set_font(r, font, font, size, bold, color)
    return p

def red_line(doc):
    """公文红色反线"""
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
    set_font(p.add_run(FILE_HEADER), F_TITLE, F_TITLE, 22, False, RGBColor(0xFF, 0, 0))

    # 文号 / 签发人
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = Pt(30)
    p.paragraph_format.tab_stops.add_tab_stop(Cm(15.4), WD_TAB_ALIGNMENT.RIGHT)
    set_font(p.add_run(DOC_NO + "\t" + ISSUER), F_BODY, F_BODY, 16)
    red_line(doc)

    # 标题
    for line in ["某某矿业有限公司",
                 "关于上报我司XX矿区XX一井",
                 "2026年9月份自查重大事故隐患的报告"]:
        p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = Pt(32)
        set_font(p.add_run(line), F_TITLE, F_TITLE, 22)

    doc.add_paragraph().paragraph_format.line_spacing = Pt(6)

    # 主送
    body_para(doc, BUREAU + "：", indent_chars=0)

    # 引言
    body_para(doc,
        "为贯彻落实《中共中央办公厅 国务院办公厅关于进一步加强矿山安全生产工作的意见》精神，"
        "严格执行《国家矿山安全监察局关于进一步强化非煤矿山重大事故隐患动态清零工作的通知》（矿安〔2024〕116号）等文件要求，"
        f"我司XX地下矿山主要负责人{LEADER}于{FIND_DATE}组织安全生产管理人员开展了覆盖全系统、全流程、各环节、各岗位的重大事故隐患排查治理工作，"
        f"现将自查发现的{len(HAZARDS)}项重大事故隐患及治理计划报告如下。")

    # 一、矿山基本情况
    body_para(doc, "一、矿山基本情况", font=F_H1, bold=True)
    body_para(doc,
        f"{COMPANY}{MINE}为扩建矿井，开采方式为地下开采，开采矿种为毒重石矿，生产规模为3万吨/年。"
        "2025年3月21日，重庆市应急管理局以《重庆市应急管理局关于某某矿业有限公司XX矿区XX一井毒重石矿（扩建）安全设施设计的批复》"
        "（渝应急非煤复〔2025〕9号）文件同意建设施工，施工期限为12个月。"
        "2026年1月29日，XX县应急管理局以《关于同意某某矿业有限公司XX钡矿区XX地下矿山建设项目工期延期的批复》"
        "（城应急发〔2026〕5号）文件同意建设工期延期3个月。")

    # 二、隐患基本情况
    body_para(doc, "二、隐患基本情况", font=F_H1, bold=True)
    body_para(doc,
        "本次治理涉及%d项重大事故隐患（依据《金属非金属矿山重大事故隐患判定标准》（矿安〔2022〕88号））。" % len(HAZARDS))
    if len(HAZARDS) == 1:
        body_para(doc, HAZARDS[0]["desc"])
    else:
        for i, h in enumerate(HAZARDS, 1):
            body_para(doc, f"（{'一二三四五六七八九十'[i-1]}）{h['name']}：", font=F_H2)
            body_para(doc, h["desc"])

    # 三、隐患治理计划
    body_para(doc, "三、隐患治理计划", font=F_H1, bold=True)
    tbl = doc.add_table(rows=1, cols=4)
    tbl.style = "Table Grid"
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = ["序号", "隐患名称", "治理措施", "治理时限"]
    for i, h in enumerate(hdr):
        c = tbl.rows[0].cells[i]
        c.text = ""
        r = c.paragraphs[0].add_run(h)
        set_font(r, F_H1, F_H1, 12, True)
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    for i, h in enumerate(HAZARDS, 1):
        row = tbl.add_row()
        for j, v in enumerate([str(i), h["name"], h["measure"], h["deadline"]]):
            c = row.cells[j]
            c.text = ""
            r = c.paragraphs[0].add_run(v)
            set_font(r, F_BODY, F_BODY, 12)
            if j in (0, 3):
                c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph().paragraph_format.line_spacing = Pt(6)
    body_para(doc,
        "针对上述隐患，我矿已按照责任、措施、资金、时限、预案“五落实”原则制定重大事故隐患治理方案。详见附件。")

    # 四、闭环管理承诺
    body_para(doc, "四、闭环管理承诺", font=F_H1, bold=True)
    body_para(doc, "（一）现场警示：现已在矿山醒目位置悬挂重大事故隐患警示牌，"
                   "标明隐患内容、治理措施、治理目标和任务、治理期限、治理资金及责任人。", font=F_H2)
    body_para(doc, "（二）销号申请：整改完成后，我矿将由主要负责人组织开展复查验收，"
                   "并依据《安全生产事故隐患排查治理暂行规定》（安监总局令第16号）第十八条开展治理后评估，"
                   "确认隐患已消除、风险可控后提交销号申请，经贵局复查同意后销号。", font=F_H2)
    body_para(doc, "特此报告！")

    # 附件
    body_para(doc, "附件：" + PLAN_NAME, indent_chars=2)

    # 落款
    for t in [COMPANY, REPORT_DATE]:
        p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.line_spacing = Pt(30)
        p.paragraph_format.right_indent = Cm(0.8)
        set_font(p.add_run(t), F_BODY, F_BODY, 16)

    # 抄送 / 印发
    for t in [f"抄送：{COPY_TO}", f"{PRINT_OFFICE}       {REPORT_DATE}印发"]:
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = Pt(24)
        set_font(p.add_run(t), F_BODY, F_BODY, 12)
    return doc

if __name__ == "__main__":
    outdir = sys.argv[1] if len(sys.argv) > 1 else os.getcwd()
    os.makedirs(outdir, exist_ok=True)
    out = os.path.join(outdir, "关于上报我司XX地下矿山2026年9月自查重大事故隐患的报告.docx")
    build().save(out)
    print("SAVED:", out)
