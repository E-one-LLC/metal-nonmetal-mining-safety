# -*- coding: utf-8 -*-
"""
事故警示教育 制度 + 工作检查清单 生成器

依据：
  《国家矿山安全监察局关于加强矿山生产安全事故警示教育工作的通知》（矿安〔2024〕67号）
    —— 矿山专项主依据：一般事故即触发、3个月内开展、较大及以上须制作警示教育片、
       "应当"设立警示教育日并每年开展一次集中全员警示教育、纳入日常检查。
  《国务院安委会办公室关于进一步健全完善生产安全事故警示教育工作机制的意见》
    （安委办〔2026〕8号）
    —— 上位通用机制：调查报告公开后30日内、六类人员覆盖、
       增加风腐问题/政绩观偏差/谎报瞒报/干预事故认定等内容。
  《中华人民共和国安全生产法》、《生产安全事故报告和调查处理条例》（国务院令第493号）、
  《安全生产事故隐患排查治理暂行规定》（安监总局令第16号）、GB 16423-2020。

用法：python gen_accident_warning_education.py [矿名] [公司名] [输出目录]
默认：矿名=XX矿区XX一井，公司名=某某矿业有限公司，输出=当前目录
产出：
  1) <公司名><矿名>事故警示教育管理制度.docx
  2) <矿名>事故警示教育工作检查清单.xlsx（6 sheet）
"""
import sys, os
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

# ============ 参数 ============
MINE     = sys.argv[1] if len(sys.argv) > 1 else "XX矿区XX一井"
COMPANY  = sys.argv[2] if len(sys.argv) > 2 else "某某矿业有限公司"
OUT_DIR  = sys.argv[3] if len(sys.argv) > 3 else os.getcwd()

# ============ 字体 ============
F_TITLE = "方正小标宋_GBK"
F_BODY  = "方正仿宋_GBK"
F_H1    = "黑体"
F_H2    = "楷体_GB2312"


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


def para(doc, text, font=F_BODY, size=16, bold=False, indent=2,
         align=WD_ALIGN_PARAGRAPH.JUSTIFY, space=30, color=None, before=0):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = Pt(space)
    pf.line_spacing_rule = 4
    pf.alignment = align
    pf.space_before = Pt(before)
    if indent:
        pf.first_line_indent = Pt(size * indent)
    r = p.add_run(text)
    set_font(r, font, font, size, bold, color)
    return p


def build_docx(path):
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin, sec.bottom_margin = Cm(3.7), Cm(3.5)
    sec.left_margin, sec.right_margin = Cm(2.8), Cm(2.6)

    # 标题
    for line in [COMPANY, MINE, "事故警示教育管理制度"]:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = Pt(34)
        p.paragraph_format.space_after = Pt(0)
        set_font(p.add_run(line), F_TITLE, F_TITLE, 22)

    para(doc, "（〔2026〕  号  印发）", F_BODY, 14, align=WD_ALIGN_PARAGRAPH.CENTER,
         indent=0, space=28, before=6)

    def h1(t):
        para(doc, t, F_H1, 16, indent=2, before=6)

    def tiao(t):
        para(doc, t, F_BODY, 16, indent=2, bold=False)

    def xiang(t):
        para(doc, t, F_BODY, 16, indent=2)

    h1("第一章  总  则")

    tiao("第一条  为深刻吸取生产安全事故教训，充分发挥事故警示教育作用，推动全体从业人员受警醒、守底线，从源头防范生产安全事故，根据《中华人民共和国安全生产法》《生产安全事故报告和调查处理条例》（国务院令第493号），按照《国家矿山安全监察局关于加强矿山生产安全事故警示教育工作的通知》（矿安〔2024〕67号）、《国务院安委会办公室关于进一步健全完善生产安全事故警示教育工作机制的意见》（安委办〔2026〕8号）等规定，结合本矿实际，制定本制度。")

    tiao("第二条  本制度适用于本矿各科室、工区（队）、班组及全体从业人员。承包、承租本矿工程和场所的单位及其从业人员，纳入本矿统一管理，依照本制度执行。")

    tiao("第三条  本制度所称：")
    xiang("（一）事故警示教育，是指以生产安全事故（含涉险事故）案例为教材，剖析事故原因、暴露的突出问题和主要教训，对照查找本单位安全隐患和管理不足，制定并落实防范整改措施的活动。")
    xiang("（二）涉险事故，是指未造成人员伤亡但已出现险情、险些造成事故的事件。")
    xiang("（三）警示教育日，是指本矿结合本企业历史上发生的典型生产安全事故设立的年度集中警示教育日。")

    tiao("第四条  事故警示教育应当遵循下列原则：")
    xiang("（一）以案示警、以案促改、以案促治，做到警钟长鸣；")
    xiang("（二）常态化、长效化，与安全生产教育培训、安全例会、班前会相结合；")
    xiang("（三）全员覆盖，突出主要负责人、安全生产管理人员和特种作业人员；")
    xiang("（四）闭环留痕，过程可追溯、结果可核查，严禁走过场、弄虚作假。")

    h1("第二章  组织机构与职责")

    tiao("第五条  主要负责人是事故警示教育工作第一责任人，履行下列职责：")
    xiang("（一）批准年度事故警示教育计划和所需经费；")
    xiang("（二）主持本矿发生的生产安全事故、涉险事故警示教育会；")
    xiang("（三）确保警示教育日年度集中全员警示教育活动开展；")
    xiang("（四）督促警示教育发现问题的整改闭环。")

    tiao("第六条  分管安全负责人履行下列职责：")
    xiang("（一）组织编制年度事故警示教育计划；")
    xiang("（二）审核事故案例教材、警示教育片；")
    xiang("（三）组织对照排查并督办整改；")
    xiang("（四）在每月安全例会上通报警示教育开展情况。")

    tiao("第七条  安全管理机构（安全科）履行下列职责：")
    xiang("（一）收集、整理上级通报的事故案例和事故调查报告，建立事故案例库；")
    xiang("（二）建立并维护外部事故警示教育台账、本矿历史事故与涉险事件台账、警示教育日年度活动记录；")
    xiang("（三）组织警示教育活动，留存方案、签到、影像、总结等资料；")
    xiang("（四）对警示教育对照排查发现的问题跟踪整改、组织验收、予以销号。")

    tiao("第八条  工区（队）、班组履行下列职责：")
    xiang("（一）在班前会开展事故案例警示提示；")
    xiang("（二）组织本工区（队）、班组人员参加警示教育；")
    xiang("（三）对照排查本区域安全隐患并组织整改。")

    tiao("第九条  承包单位及其项目部应当同步参加本矿组织的事故警示教育，承担本单位从业人员全覆盖的责任，并留存本单位记录备查。")

    h1("第三章  触发情形与时限")

    tiao("第十条  有下列情形之一的，应当组织开展事故警示教育：")
    xiang("（一）本矿发生生产安全事故或者涉险事故；")
    xiang("（二）本县、本市、本自治区（省）发生矿山生产安全事故；")
    xiang("（三）全国其他地区发生金属非金属矿山典型事故；")
    xiang("（四）上级安全生产委员会、矿山安全监管部门部署的专项警示教育。")

    tiao("第十一条  事故警示教育按照下列时限要求开展：")
    xiang("（一）本矿发生事故的，应当及时组织开展警示教育，用身边事教育身边人；")
    xiang("（二）按照分级属地原则，参加属地矿山安全监管部门组织的警示教育，原则上在事故发生后三个月内开展；")
    xiang("（三）较大及以上事故调查报告公开后三十日内，对照调查报告完成本矿警示教育；")
    xiang("（四）收到上级事故通报、警示信息后十个工作日内组织传达学习；")
    xiang("（五）警示教育日每年至少开展一次集中全员警示教育。")

    h1("第四章  警示教育内容")

    tiao("第十二条  事故警示教育应当包含下列内容：")
    xiang("（一）事故基本情况、经过，直接原因和间接原因；")
    xiang("（二）事故暴露出的突出问题和主要教训；")
    xiang("（三）事故报告、应急救援情况，是否存在迟报、漏报、谎报、瞒报；")
    xiang("（四）行政审批、执法检查、事故报告和调查中的风腐问题、政绩观偏差；")
    xiang("（五）本矿存在的同类隐患、管理差距和薄弱环节；")
    xiang("（六）针对性防范措施和整改要求。")

    tiao("第十三条  每次警示教育应当宣讲事故报告纪律：依法依规、及时准确上报事故信息，严禁迟报、漏报、谎报、瞒报；严禁干预事故认定、帮助逃避责任；坚决抵制不正之风，严守廉洁自律底线。")

    tiao("第十四条  结合本矿地下矿山实际，重点对照下列危险因素开展剖析：冒顶片帮、中毒窒息、透水突水、火灾、提升运输、爆破作业、触电、高处坠落、物体打击、机械伤害、粉尘与职业病危害等。")

    h1("第五章  实施形式与警示教育日")

    tiao("第十五条  事故警示教育可以采取下列形式：")
    xiang("（一）召开警示教育会，通报事故情况、剖析原因、安排反思发言；")
    xiang("（二）开展安全教育培训，进行案例解析和互动交流；")
    xiang("（三）开展现场警示，通过实物和档案资料展示、事故复盘推演；")
    xiang("（四）组织观看事故警示教育片；")
    xiang("（五）班前会事故案例提示、安全例会专题学习；")
    xiang("（六）利用展板、广播、宣传栏、新媒体平台开展宣传。")

    tiao("第十六条  本矿应当结合本企业历史上发生的典型生产安全事故设立警示教育日，报安全科备案并向全体从业人员公布。每年结合本矿灾害特点和安全生产薄弱环节、突出问题，利用警示教育日开展一次集中全员警示教育，剖析典型事故案例教训、宣讲安全法律法规、培训安全技能。")

    h1("第六章  人员覆盖与培训档案")

    tiao("第十七条  事故警示教育应当覆盖下列人员：")
    xiang("（一）主要负责人、实际控制人；")
    xiang("（二）分管安全、生产、技术、机电的负责人；")
    xiang("（三）各职能部门负责人；")
    xiang("（四）安全生产管理人员；")
    xiang("（五）特种作业人员，包括井下爆破、通风、排水、提升运输、支柱、电气、焊接等工种；")
    xiang("（六）新入职员工、转岗员工、复岗员工以及承包单位从业人员。")

    tiao("第十八条  事故警示教育纳入年度安全生产教育和培训计划，计入安全培训学时，建立一人一档。")

    h1("第七章  台账与档案")

    tiao("第十九条  建立下列三本台账：")
    xiang("（一）《外部事故警示教育台账》，登记上级通报和全国典型事故的学习传达、对照排查情况；")
    xiang("（二）《本矿历史事故与涉险事件台账》，登记本矿历年事故和涉险事件及年度警示安排；")
    xiang("（三）《警示教育日年度活动记录》，登记每年集中全员警示教育开展情况。")
    para(doc, "配套留存活动方案、签到表、照片或影像资料、对照排查表、整改闭环单和活动总结。",
         F_BODY, 16, indent=2)

    tiao("第二十条  警示教育记录、签到表、影像资料保存不少于三年；本矿事故警示教育档案长期保存。")

    h1("第八章  监督检查与考核")

    tiao("第二十一条  安全科每季度至少检查一次事故警示教育开展情况，矿级每月安全例会通报；检查结果纳入安全目标考核。")

    tiao("第二十二条  未按规定开展事故警示教育的，纳入安全目标考核扣分；弄虚作假、走过场的，责令重新组织并追究相关人员责任；因警示教育不落实导致同类事故发生的，从严追究责任。")

    tiao("第二十三条  接受矿山安全监管监察部门的监督检查，如实提供台账与记录。对监管部门指出的问题，按照隐患排查治理闭环要求立行立改。")

    h1("第九章  附  则")

    tiao("第二十四条  本制度由安全科负责解释。")
    tiao("第二十五条  本制度自发布之日起施行。此前有关规定与本制度不一致的，以本制度为准。")

    para(doc, "附件：1. 事故警示教育工作检查清单", F_BODY, 16, indent=2, before=6)
    for t in ["2. 外部事故警示教育台账",
              "3. 本矿历史事故与涉险事件台账",
              "4. 警示教育日活动记录表",
              "5. 事故警示教育签到表",
              "6. 对照排查与整改闭环表"]:
        para(doc, "      " + t, F_BODY, 16, indent=0)

    # 落款
    para(doc, "", F_BODY, 16, indent=0, space=20)
    para(doc, COMPANY, F_BODY, 16, indent=0, align=WD_ALIGN_PARAGRAPH.RIGHT, space=30)
    para(doc, "2026年    月    日", F_BODY, 16, indent=0,
         align=WD_ALIGN_PARAGRAPH.RIGHT, space=30)

    doc.save(path)
    return path


# ============ Excel ============
THIN = Side(style='thin', color='999999')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HDR_FILL = PatternFill('solid', fgColor='D9E2F3')
CAT_FILL = PatternFill('solid', fgColor='F2F2F2')


def style_header(ws, ncol, row=1):
    for c in range(1, ncol + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = Font(name='微软雅黑', size=10, bold=True)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.fill = HDR_FILL
        cell.border = BORDER


def set_widths(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def body_style(ws, r1, r2, ncol, center_cols=()):
    for r in range(r1, r2 + 1):
        for c in range(1, ncol + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = Font(name='微软雅黑', size=9)
            cell.alignment = Alignment(horizontal='center' if c in center_cols else 'left',
                                       vertical='center', wrap_text=True)
            cell.border = BORDER


def title_row(ws, text, ncol):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    c = ws.cell(row=1, column=1, value=text)
    c.font = Font(name='微软雅黑', size=13, bold=True)
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 26


CHECKS = [
    ("一、制度与计划", "1", "制度建立", "已制定事故警示教育管理制度，正式印发并组织学习", "矿安〔2024〕67号 二", "查文件、查发放记录"),
    ("一、制度与计划", "2", "纳入年度计划", "警示教育已纳入年度安全生产教育和培训计划", "矿安〔2024〕67号 三", "查培训计划"),
    ("一、制度与计划", "3", "责任体系", "已明确主要负责人第一责任、分管负责人、安全科、工区（队）班组职责", "矿安〔2024〕67号 一；安委办〔2026〕8号（十三）", "查制度、查责任制"),
    ("一、制度与计划", "4", "经费保障", "警示教育片采购制作、教材、场地器材费用列入安全生产费用", "财资〔2022〕136号", "查安措费台账"),
    ("一、制度与计划", "5", "警示教育日设立", "已结合本矿历史典型事故设立警示教育日，向全员公布并报安全科备案", "矿安〔2024〕67号 四（硬性）", "查文件、查公示"),
    ("一、制度与计划", "6", "年度集中活动", "每年至少开展一次集中全员警示教育，有方案、有记录", "矿安〔2024〕67号 四", "查年度记录"),
    ("二、触发与响应", "7", "通报接收", "指定专人接收上级事故通报、警示信息，建立收发登记", "矿安〔2024〕67号 二", "查收发登记"),
    ("二、触发与响应", "8", "传达时限", "收到上级通报后十个工作日内组织传达学习", "安委办〔2026〕8号（一）（二）", "查会议记录"),
    ("二、触发与响应", "9", "本矿事故响应", "本矿发生事故或涉险事件后及时组织警示教育，用身边事教育身边人", "矿安〔2024〕67号 二", "查记录"),
    ("二、触发与响应", "10", "属地组织参与", "按要求参加属地矿山安全监管部门组织的警示教育（原则上事故后三个月内）", "矿安〔2024〕67号 二", "查通知、查参会记录"),
    ("二、触发与响应", "11", "调查报告对照", "较大及以上事故调查报告公开后三十日内完成对照警示教育", "安委办〔2026〕8号（一）", "查台账、查记录"),
    ("三、内容与质量", "12", "内容六要素", "涵盖原因剖析、暴露问题、主要教训、报告与瞒报、风腐问题、防范措施", "安委办〔2026〕8号（五）（六）", "查课件、查记录"),
    ("三、内容与质量", "13", "事故报告纪律", "宣讲依法依规及时准确上报，严禁迟报漏报谎报瞒报，严禁干预事故认定", "安委办〔2026〕8号（七）（十三）；国务院令第493号", "查课件、问询"),
    ("三、内容与质量", "14", "本矿灾害对照", "对照剖析冒顶片帮、中毒窒息、透水突水、火灾、提升运输、爆破等本矿危险因素", "GB 16423-2020", "查对照排查表"),
    ("三、内容与质量", "15", "责任人反思", "本矿发生事故的，责任单位负责人作反思发言", "安委办〔2026〕8号（六）", "查会议记录"),
    ("三、内容与质量", "16", "警示教育片", "组织观看矿山类事故警示教育片，片源与事故类型匹配", "矿安〔2024〕67号 三", "查片源目录、签到"),
    ("三、内容与质量", "17", "案例库更新", "事故案例库定期更新，含近三年金属非金属矿山典型事故", "矿安〔2024〕67号 二", "查案例库"),
    ("四、人员覆盖", "18", "主要负责人", "主要负责人（实际控制人）参加警示教育", "安委办〔2026〕8号（十三）", "查签到表"),
    ("四、人员覆盖", "19", "分管负责人", "分管安全、生产、技术、机电负责人参加", "安委办〔2026〕8号（十三）", "查签到表"),
    ("四、人员覆盖", "20", "职能部门负责人", "各职能部门负责人参加", "安委办〔2026〕8号（十三）", "查签到表"),
    ("四、人员覆盖", "21", "安全管理人员", "安全生产管理人员全员参加", "安委办〔2026〕8号（十三）", "查签到表"),
    ("四、人员覆盖", "22", "特种作业人员", "井下爆破、通风、排水、提升运输、支柱、电气、焊接等工种全覆盖", "安委办〔2026〕8号（十三）", "查特种作业台账比对"),
    ("四、人员覆盖", "23", "新员工与外包", "新入职、转岗、复岗人员及承包单位从业人员纳入", "安委办〔2026〕8号（十三）", "查三级教育卡"),
    ("五、形式与频次", "24", "班前会提示", "班前会开展事故案例警示提示（每日一例）", "矿安〔2024〕67号 三", "查班前会记录"),
    ("五、形式与频次", "25", "安全例会专题", "每月安全例会安排警示教育专题", "矿安〔2024〕67号 三", "查例会记录"),
    ("五、形式与频次", "26", "现场警示复盘", "开展现场警示、事故复盘推演或实物档案展示", "安委办〔2026〕8号（八）", "查记录、照片"),
    ("五、形式与频次", "27", "宣传阵地", "利用展板、广播、宣传栏、新媒体开展警示宣传", "矿安〔2024〕67号 四", "查现场、截图"),
    ("六、台账与档案", "28", "三本台账", "外部事故台账、本矿历史事故台账、警示教育日记录齐备", "本制度第十九条", "查台账"),
    ("六、台账与档案", "29", "签到与影像", "每次活动留存签到表、照片或影像资料", "矿安〔2024〕67号 五", "查档案"),
    ("六、台账与档案", "30", "学时归档", "警示教育计入安全培训学时，建立一人一档", "本制度第十八条", "查培训档案"),
    ("六、台账与档案", "31", "保存期限", "记录保存不少于三年，本矿事故档案长期保存", "本制度第二十条", "查档案柜"),
    ("七、闭环与考核", "32", "对照排查", "警示教育后开展对照隐患排查，形成隐患清单", "矿安〔2024〕67号 三", "查排查表"),
    ("七、闭环与考核", "33", "整改五落实", "隐患治理落实措施、责任、资金、时限、预案并验收销号", "安监总局令第16号", "查闭环单"),
    ("七、闭环与考核", "34", "纳入考核", "警示教育开展情况纳入安全目标考核", "本制度第二十一条", "查考核表"),
    ("七、闭环与考核", "35", "迎检准备", "监管监察部门检查时能即时提供完整台账与记录", "矿安〔2024〕67号 五", "现场抽查"),
]


def build_xlsx(path):
    wb = Workbook()

    # ---- Sheet1 检查清单 ----
    ws = wb.active
    ws.title = "工作检查清单"
    hdr = ["序号", "检查类别", "检查项目", "检查内容与标准", "主要依据", "检查方式",
           "检查结论", "问题描述", "整改要求", "责任人", "完成期限", "验收销号"]
    title_row(ws, MINE + "  事故警示教育工作检查清单", len(hdr))
    ws.cell(row=2, column=1, value="检查日期：        年    月    日      检查人：                    检查类别：自查 / 上级检查")
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(hdr))
    ws.cell(row=2, column=1).font = Font(name='微软雅黑', size=10)
    ws.cell(row=2, column=1).alignment = Alignment(horizontal='left', vertical='center')
    ws.row_dimensions[2].height = 22

    for i, h in enumerate(hdr, start=1):
        ws.cell(row=3, column=i, value=h)
    style_header(ws, len(hdr), row=3)

    r = 4
    for cat, no, item, content, basis, method in CHECKS:
        ws.cell(row=r, column=1, value=no)
        ws.cell(row=r, column=2, value=cat)
        ws.cell(row=r, column=3, value=item)
        ws.cell(row=r, column=4, value=content)
        ws.cell(row=r, column=5, value=basis)
        ws.cell(row=r, column=6, value=method)
        for c in range(7, 13):
            ws.cell(row=r, column=c, value="")
        r += 1
    body_style(ws, 4, r - 1, len(hdr), center_cols=(1, 2, 7, 10, 11, 12))
    for rr in range(4, r):
        ws.row_dimensions[rr].height = 30
    set_widths(ws, [6, 14, 16, 46, 26, 14, 10, 20, 20, 10, 12, 10])
    ws.freeze_panes = "A4"

    # ---- Sheet2 外部事故警示教育台账 ----
    ws2 = wb.create_sheet("外部事故警示教育台账")
    h2 = ["序号", "事故名称", "事故发生单位", "发生时间", "事故等级", "死亡/重伤人数",
          "事故类型", "通报来源及文号", "收到日期", "本矿组织学习日期", "参加人数",
          "对照排查出的隐患", "整改措施", "责任人", "完成期限", "验收销号", "备注"]
    title_row(ws2, MINE + "  外部事故警示教育台账", len(h2))
    for i, h in enumerate(h2, start=1):
        ws2.cell(row=2, column=i, value=h)
    style_header(ws2, len(h2), row=2)
    for rr in range(3, 33):
        ws2.cell(row=rr, column=1, value=rr - 2)
        for c in range(2, len(h2) + 1):
            ws2.cell(row=rr, column=c, value="")
        ws2.row_dimensions[rr].height = 22
    body_style(ws2, 3, 32, len(h2), center_cols=(1, 4, 5, 6, 9, 10, 11, 15, 16))
    set_widths(ws2, [6, 22, 18, 12, 10, 12, 14, 20, 12, 14, 10, 24, 24, 10, 12, 10, 14])
    ws2.freeze_panes = "A3"

    # ---- Sheet3 本矿历史事故与涉险台账 ----
    ws3 = wb.create_sheet("本矿历史事故台账")
    h3 = ["序号", "发生日期", "地点/中段", "事件性质", "事故类型", "伤亡情况",
          "直接原因", "处理与整改情况", "是否设为警示教育日", "年度警示安排", "责任人", "备注"]
    title_row(ws3, MINE + "  本矿历史事故与涉险事件台账", len(h3))
    for i, h in enumerate(h3, start=1):
        ws3.cell(row=2, column=i, value=h)
    style_header(ws3, len(h3), row=2)
    for rr in range(3, 23):
        ws3.cell(row=rr, column=1, value=rr - 2)
        for c in range(2, len(h3) + 1):
            ws3.cell(row=rr, column=c, value="")
        ws3.row_dimensions[rr].height = 22
    body_style(ws3, 3, 22, len(h3), center_cols=(1, 2, 4, 6, 9))
    set_widths(ws3, [6, 12, 14, 12, 14, 12, 26, 28, 16, 18, 10, 14])
    ws3.freeze_panes = "A3"

    # ---- Sheet4 警示教育日活动记录 ----
    ws4 = wb.create_sheet("警示教育日活动记录")
    h4 = ["年度", "警示教育日（月/日）", "设立依据（本矿历史事故）", "活动主题",
          "活动形式", "活动时间", "活动地点", "应到人数", "实到人数",
          "宣讲内容摘要", "对照排查问题数", "整改完成数", "主持人", "资料留存（方案/签到/照片/总结）", "备注"]
    title_row(ws4, MINE + "  警示教育日年度活动记录", len(h4))
    for i, h in enumerate(h4, start=1):
        ws4.cell(row=2, column=i, value=h)
    style_header(ws4, len(h4), row=2)
    for rr in range(3, 13):
        for c in range(1, len(h4) + 1):
            ws4.cell(row=rr, column=c, value="")
        ws4.row_dimensions[rr].height = 24
    body_style(ws4, 3, 12, len(h4), center_cols=(1, 2, 6, 8, 9, 11, 12))
    set_widths(ws4, [8, 16, 26, 24, 18, 14, 14, 10, 10, 34, 14, 12, 10, 26, 12])
    ws4.freeze_panes = "A3"

    # ---- Sheet5 签到表 ----
    ws5 = wb.create_sheet("警示教育签到表")
    title_row(ws5, MINE + "  事故警示教育签到表", 7)
    ws5.cell(row=2, column=1, value="活动主题：                                    活动时间：        年    月    日    时")
    ws5.merge_cells(start_row=2, start_column=1, end_row=2, end_column=7)
    ws5.cell(row=2, column=1).font = Font(name='微软雅黑', size=10)
    ws5.cell(row=2, column=1).alignment = Alignment(horizontal='left', vertical='center')
    ws5.cell(row=3, column=1, value="活动地点：                                    主 持 人：                    宣讲人：")
    ws5.merge_cells(start_row=3, start_column=1, end_row=3, end_column=7)
    ws5.cell(row=3, column=1).font = Font(name='微软雅黑', size=10)
    ws5.cell(row=3, column=1).alignment = Alignment(horizontal='left', vertical='center')
    h5 = ["序号", "姓名", "部门/工区（队）", "岗位（工种）", "是否特种作业", "签名", "备注"]
    for i, h in enumerate(h5, start=1):
        ws5.cell(row=4, column=i, value=h)
    style_header(ws5, len(h5), row=4)
    for rr in range(5, 45):
        ws5.cell(row=rr, column=1, value=rr - 4)
        for c in range(2, len(h5) + 1):
            ws5.cell(row=rr, column=c, value="")
        ws5.row_dimensions[rr].height = 20
    body_style(ws5, 5, 44, len(h5), center_cols=(1, 3, 5, 7))
    set_widths(ws5, [6, 12, 18, 18, 14, 14, 14])

    # ---- Sheet6 对照排查与整改闭环表 ----
    ws6 = wb.create_sheet("对照排查整改闭环表")
    h6 = ["序号", "警示教育活动名称及日期", "对照剖析的事故案例", "排查出的隐患/问题",
          "隐患等级", "整改措施", "责任人", "资金（元）", "完成期限", "应急预案/防范措施",
          "整改完成情况", "验收人", "验收日期", "销号", "备注"]
    title_row(ws6, MINE + "  警示教育对照排查与整改闭环表", len(h6))
    for i, h in enumerate(h6, start=1):
        ws6.cell(row=2, column=i, value=h)
    style_header(ws6, len(h6), row=2)
    for rr in range(3, 33):
        ws6.cell(row=rr, column=1, value=rr - 2)
        for c in range(2, len(h6) + 1):
            ws6.cell(row=rr, column=c, value="")
        ws6.row_dimensions[rr].height = 24
    body_style(ws6, 3, 32, len(h6), center_cols=(1, 2, 5, 8, 9, 12, 13, 14))
    set_widths(ws6, [6, 22, 22, 28, 10, 28, 10, 10, 12, 22, 20, 10, 12, 8, 12])
    ws6.freeze_panes = "A3"

    wb.save(path)
    return path


def main():
    os.makedirs(OUT_DIR, exist_ok=True)
    p1 = os.path.join(OUT_DIR, COMPANY + MINE + "事故警示教育管理制度.docx")
    p2 = os.path.join(OUT_DIR, MINE + "事故警示教育工作检查清单.xlsx")
    build_docx(p1)
    build_xlsx(p2)
    print("OK")
    print(p1)
    print(p2)


if __name__ == "__main__":
    main()
