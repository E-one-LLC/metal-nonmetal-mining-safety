# -*- coding: utf-8 -*-
"""
生成《一般隐患治理方案》固定模板（金属非金属矿山 / 非煤矿山）。

用法（遵循技能包 build(mine_name, out_dir) 约定）：
    python gen_hazard_control_plan.py <矿名> [输出目录] [--vars 变量.json] [--asset]

说明：
- 不传 --vars：生成“去企业化”空白模板，变量处以红色〔……〕占位，使用时逐项填写。
- 传 --vars：按 JSON 填入变量（企业全称/矿山全称/指令书文号/编制年月/检查日期/检查部门/
  检查说法/隐患措辞/文书名称/隐患条数/专题会议日期/隐患清单/附件说明），其余未给变量保留红色占位。
- --asset：生成技能包内置空白模板 hazard-control-plan-template.docx（去企业化，红色占位）。
- 引言中“检查部门/检查说法/隐患措辞/文书名称”四处随实际检查部门变化（如应急管理局→
  安全生产监督检查/生产安全事故隐患/《责令限期整改指令书》；国家矿山安监局重庆局→安全监察/
  事故隐患/《责令限期整改指令书》等），模板末附对照表供填写参考。

格式约定（与现行模板一致，未改动字体/字号/间距）：
- 封面标题/正文标题：方正小标宋_GBK 22pt 居中
- 封面副标题（企业全称、编制年月）：方正小标宋_GBK 14pt 居中
- 章节标题（一、二、…）：Times New Roman 16pt 加粗 左对齐
- 正文：Times New Roman 16pt 左对齐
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

# 变量占位（去企业化）
PLACE = {
    "COMPANY": "〔企业全称〕",
    "MINE": "〔矿山全称〕",
    "DOC_NO": "〔（ ）应急责改〔 〕（ ） 号〕",
    "COMPILE_YM": "〔编制年月，如二〇二六年二月〕",
    "INSPECT_DATE": "〔检查日期，如2026年6月9日〕",
    "DEPT": "〔检查部门，如XX县应急管理局〕",
    "CHECK_ACTION": "〔检查说法，如：安全生产监督检查〕",
    "HAZARD_TERM": "〔隐患/问题措辞，如：生产安全事故隐患〕",
    "DOC_NAME": "〔文书名称，如：《责令限期整改指令书》〕",
    "HAZARD_N": "〔隐患条数〕",
    "MEETING_DATE": "〔专题会议日期，如6月10日〕",
    "HAZARD_LIST": "（一）〔隐患一〕；（二）〔隐患二〕；（三）〔隐患三〕；（四）〔隐患四〕；（五）〔隐患五〕；（六）〔隐患六〕。",
    "ATTACH": "〔附件：隐患整改情况验收表〕",
}


def add_comparison_table(doc):
    """附录：检查部门—检查说法—隐患/问题措辞—文书名称 对照表。"""
    doc.add_paragraph()
    h = doc.add_paragraph("附录：检查部门—检查说法—隐患/问题措辞—文书名称 对照表")
    for run in h.runs:
        run.bold = True
        run.font.size = Pt(13)
    rows = [
        ["检查部门", "检查说法", "隐患/问题措辞", "文书名称"],
        ["XX县应急管理局", "安全生产监督检查", "生产安全事故隐患", "《责令限期整改指令书》"],
        ["国家矿山安全监察局重庆局", "安全监察", "事故隐患", "《责令限期整改指令书》"],
        ["XX县规划自然资源局", "矿产资源开发利用与生态保护修复监督检查", "问题（超层越界、生态修复等）", "《责令限期改正通知书》"],
        ["XX县生态环境局", "环境保护现场检查", "环境问题", "《责令改正违法行为决定书》"],
        ["XX县水利局", "水土保持监督检查", "水土保持问题", "《责令限期改正通知书》"],
        ["XX县公安局", "民用爆炸物品安全检查", "民爆安全隐患", "《责令改正通知书》"],
        ["XX县市场监管局", "特种设备安全监督检查", "特种设备事故隐患", "《特种设备安全监察指令书》"],
        ["XX县卫健委", "职业卫生监督检查", "职业卫生隐患", "《卫生监督意见书》/《责令改正通知书》"],
    ]
    tbl = doc.add_table(rows=len(rows), cols=4)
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
    for ri, row in enumerate(rows):
        for ci, val in enumerate(row):
            cell = tbl.cell(ri, ci)
            cell.text = val
            for p in cell.paragraphs:
                for run in p.runs:
                    run.font.size = Pt(10.5)
                    run.font.name = "Times New Roman"
                    rpr = run._element.get_or_add_rPr()
                    rf = rpr.find(qn("w:rFonts"))
                    if rf is None:
                        rf = OxmlElement("w:rFonts")
                        rpr.append(rf)
                    rf.set(qn("w:ascii"), "Times New Roman")
                    rf.set(qn("w:hAnsi"), "Times New Roman")
                    rf.set(qn("w:eastAsia"), "Times New Roman")
                    if ri == 0:
                        run.font.bold = True
    note = doc.add_paragraph(
        "注：金属非金属地下矿山的主要检查部门为属地应急管理局（安全监管）与国家矿山安全监察局重庆局（监察）；"
        "其余为专项检查部门。文书名称以各部门现行执法文书为准，使用前请与对应部门核实。"
    )
    for run in note.runs:
        run.font.size = Pt(9)
        run.font.name = "Times New Roman"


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


def add_empty(doc, align):
    p = doc.add_paragraph()
    p.alignment = align
    return p


VARS = {}


def build(out_path):
    doc = Document()
    # 默认正文样式字体（避免继承 Normal 的其它字体）
    normal = doc.styles["Normal"]
    normal.font.name = FONT_BODY
    normal.font.size = Pt(16)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), FONT_BODY)

    C = WD_ALIGN_PARAGRAPH.CENTER
    L = WD_ALIGN_PARAGRAPH.LEFT

    # ===== 封面 =====
    add_para(doc, [("", False, "COMPANY")], 22, False, C, FONT_TITLE)   # 企业全称
    add_para(doc, [("", False, "MINE")], 22, False, C, FONT_TITLE)      # 矿山全称
    for _ in range(3):
        add_empty(doc, C)
    # 封面标题（红色文号变量）
    add_para(doc, [
        ("关于落实", False, None),
        ("", True, "DOC_NAME"),
        ("的隐患治理方案", False, None),
    ], 22, False, C, FONT_TITLE)
    add_empty(doc, C)
    for _ in range(6):
        add_empty(doc, L)
    add_para(doc, [("", False, "COMPANY")], 14, False, C, FONT_TITLE)   # 封面副标题企业全称
    add_empty(doc, L)
    add_para(doc, [("", True, "COMPILE_YM")], 14, False, C, FONT_TITLE)  # 编制年月（红）
    add_empty(doc, C)

    # ===== 正文 =====
    for _ in range(2):
        add_empty(doc, L)
    add_para(doc, [
        ("关于落实", False, None),
        ("", True, "DOC_NAME"),
        ("的隐患治理方案", False, None),
    ], 22, False, C, FONT_TITLE)
    add_empty(doc, L)

    # 引言（混合红/黑，红色为每次排查的变量；部门相关四处随检查部门变化）
    add_para(doc, [
        ("", True, "INSPECT_DATE"),
        ("，", False, None),
        ("", True, "DEPT"),
        ("对我矿开展", False, None),
        ("", True, "CHECK_ACTION"),
        ("，发现", False, None),
        ("", True, "HAZARD_TERM"),
        ("", True, "HAZARD_N"),
        ("项，并下达", False, None),
        ("", True, "DOC_NAME"),
        ("（", False, None),
        ("", True, "DOC_NO"),
        ("）。针对指令书责令限期整改的", False, None),
        ("", True, "HAZARD_N"),
        ("项隐患，我矿于", False, None),
        ("", True, "MEETING_DATE"),
        ("召开隐患整改专题会议，逐条梳理问题、分解整改责任、明确完成时限。为彻底消除安全风险，严格落实整改要求，确保整改措施、责任、资金、时限和预案“五落实”，特制定本隐患治理方案。", False, None),
    ], 16, False, L)

    # 一、查出的隐患情况
    add_para(doc, [("一、查出的隐患情况", False, None)], 16, True, L)
    add_para(doc, [("", True, "HAZARD_LIST")], 16, False, L)

    # 二、治理的目标任务
    add_para(doc, [("二、治理的目标任务", False, None)], 16, True, L)
    add_para(doc, [("（一）以构建矿山“双重预防机制”为引领，将指令书所列隐患全部纳入风险管控清单，逐项整改销号，防范所列隐患对应的事故发生，保障作业人员生命安全。", False, None)], 16, False, L)
    add_para(doc, [("（二）通过隐患治理，让全矿员工受到警示教育，达到“举一反三”的效果，让同类隐患不再重复出现。", False, None)], 16, False, L)

    # 三、整改工作领导小组
    add_para(doc, [("三、整改工作领导小组", False, None)], 16, True, L)
    add_para(doc, [("组  长：〔矿长姓名〕（主要负责人/矿长）", False, None)], 16, False, L)
    add_para(doc, [("副组长：〔总工程师姓名〕（总工程师）", False, None)], 16, False, L)
    add_para(doc, [("成  员：〔成员姓名列表〕", False, None)], 16, False, L)

    # 四、领导小组职责
    add_para(doc, [("四、领导小组职责", False, None)], 16, True, L)
    add_para(doc, [("（一）领导小组：在组长的领导下制定隐患治理方案，严格按照治理方案落实整改，达到闭环管理的要求。", False, None)], 16, False, L)
    add_para(doc, [("（二）组长：负责隐患整改、验收工作的全面实施监督管理工作，包括资金组织、安排材料采购等。", False, None)], 16, False, L)
    add_para(doc, [("（三）副组长：配合组长工作，负责将各项工作落到实处，组织安排相关人员具体实施隐患整改，按期保质完成；组织制定治理方案并提供技术指导。", False, None)], 16, False, L)
    add_para(doc, [("（四）成员：负责整改期间的现场管理与巡查，督促各项工程落实安全措施、保证工程质量达到整改要求，并在施工现场督查工作到位情况，确保安全整改到位。", False, None)], 16, False, L)
    add_para(doc, [("（五）领导小组下设办公室，设在安全环保科，由安全环保科科长兼任办公室主任，负责整改监督、资料整理、上报及归档工作。", False, None)], 16, False, L)

    # 五、治理措施
    add_para(doc, [("五、治理措施", False, None)], 16, True, L)
    add_para(doc, [("针对本方案第一条查出的各项隐患，逐项制定治理措施，落实整改措施、责任、资金、时限、预案“五落实”。各项隐患治理措施及执行标准如下：", False, None)], 16, False, L)
    add_para(doc, [("（一）……；（二）……；（三）……；（四）……；（五）……；（六）……（逐项对应第一条隐患，写明具体整改措施、执行标准和责任部门）。", True, None)], 16, False, L)
    add_para(doc, [("详见附件《隐患整改验收表》。", False, None)], 16, False, L)

    # 六、整改资金和物资
    add_para(doc, [("六、整改资金和物资", False, None)], 16, True, L)
    add_para(doc, [("本次隐患整改所需资金从企业安全生产费用中列支，由财务科统筹保障；所需物资、设备由综合办公室（供应部门）按程序采购，满足整改需要。", False, None)], 16, False, L)

    # 七、整改时限及进度安排
    add_para(doc, [("七、整改时限及进度安排", False, None)], 16, True, L)
    add_para(doc, [("各项隐患整改须在", False, None), ("", True, "DOC_NAME"), ("规定的期限内完成，具体进度安排如下：", False, None)], 16, False, L)
    add_para(doc, [("（一）……，计划完成时限：……；（二）……，计划完成时限：……；（三）……，计划完成时限：……（逐项明确每项隐患整改开始与完成时间，不得超过指令书限定期限）。", True, None)], 16, False, L)
    add_para(doc, [("详见附件《隐患整改验收表》。", False, None)], 16, False, L)

    # 八、安全保障措施和应急预案
    add_para(doc, [("八、安全保障措施和应急预案", False, None)], 16, True, L)
    add_para(doc, [("整改施工期间须落实以下安全保障措施，并制定相应应急处置预案，确保整改过程安全可控：", False, None)], 16, False, L)
    add_para(doc, [("（一）通用安全保障措施", False, None)], 16, False, L)
    add_para(doc, [("1. 通风与有毒有害气体：整改作业前及作业中持续检测作业地点风量、风速及有毒有害气体浓度，检测合格后方可作业；密闭、盲巷等区域严格执行“先检测、后作业”，作业人员随身携带便携式气体检测报警仪。", False, None)], 16, False, L)
    add_para(doc, [("2. 支护与顶板：涉及井巷工程、密闭墙拆建、支护整改的，作业前先检查顶帮、敲帮问顶、加固支护，严禁空顶作业。", False, None)], 16, False, L)
    add_para(doc, [("3. 用电安全：整改用电由持证电工操作，执行停电、验电、挂牌、闭锁制度，严禁私拉乱接，设备金属外壳可靠接地。", False, None)], 16, False, L)
    add_para(doc, [("4. 提升运输：利用提升、运输系统转运材料设备时，信号齐全可靠，严格执行“行车不行人”，严禁人货混装、超载运行。", False, None)], 16, False, L)
    add_para(doc, [("5. 高处作业与防坠落：登高整改系安全带、设安全绳，作业点下方设警戒，工具材料绑扎牢固防止坠落。", False, None)], 16, False, L)
    add_para(doc, [("6. 动火作业：需动火的办理作业许可，清除周边可燃物，配齐灭火器材，设专人监护。", False, None)], 16, False, L)
    add_para(doc, [("7. 现场管理：每项整改设现场安全监护人，作业前交底风险与措施，作业中巡查管控，收工清理现场。", False, None)], 16, False, L)
    add_para(doc, [("（二）应急处置", False, None)], 16, False, L)
    add_para(doc, [("1. 整改现场配备必要的应急物资（自救器、通讯、照明、急救包等），保持安全出口与撤离路线畅通。", False, None)], 16, False, L)
    add_para(doc, [("2. 发生透水、冒顶、中毒窒息、火灾、提升运输等险情，立即撤出人员、切断相关电源（气源），按程序报告矿调度室，启动相应现场处置方案。", False, None)], 16, False, L)
    add_para(doc, [("3. 矿调度室接报后立即下达撤人指令、通知应急小组按预案响应，必要时请求外部救援，保护现场并如实报告。", False, None)], 16, False, L)

    # 九、整改要求及验收销号
    add_para(doc, [("九、整改要求及验收销号", False, None)], 16, True, L)
    add_para(doc, [("（一）隐患整改必须严格按本治理方案组织实施，严禁擅自降低标准或压缩整改工序；", False, None)], 16, False, L)
    add_para(doc, [("（二）隐患整改严把质量关。每条隐患整改完成后，由责任部门自验，安全环保科组织复查，确认合格后方可销号；整改质量不合格的，不得通过验收、不得销号，并限期重新整改。", False, None)], 16, False, L)
    add_para(doc, [("（三）整改完成后，及时整理隐患治理台账、验收记录及影像等佐证材料，按“一患一档”归档，并按规定报属地应急管理部门销号。", False, None)], 16, False, L)

    # 附件
    add_para(doc, [("附件：", False, None), ("", True, "ATTACH")], 16, False, L)

    # 附录：检查部门—检查说法—隐患/问题措辞—文书名称 对照表
    add_comparison_table(doc)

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
        out = os.path.join(out_dir, "hazard-control-plan-template.docx")
    else:
        out = os.path.join(out_dir, f"{mine} 一般隐患治理方案.docx")
    build(out)
    print("SAVED", out)


if __name__ == "__main__":
    main()
