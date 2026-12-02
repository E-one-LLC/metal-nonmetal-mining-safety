#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
金属非金属地下矿山 反风试验配套资料生成器（metal-nonmetal-mining-safety 技能）

依据：
  · KA 30-2026《金属非金属地下矿山通风技术规范》（2026-03-01 实施，代替 AQ 2013-2008 系列）
    —— 4.1.15 反风试验频次：每年至少 1 次反风试验，并测定主要风路风量；通风系统发生较大变化
       （主要通风机更换、数量或规格变化、进回风井井筒数量变化）时应当进行 1 次反风试验；
    —— 4.5.4.5 主通风设施反风能力要求：主通风设施应能使矿井风流在 10 min 内反向；
       反风量不小于正常运转时风量的 60%。
  · GB 16423-2020《金属非金属矿山安全规程》第 6.6 节（通风）。
  · 矿井生产安全事故应急预案——通风中断/火灾专项预案。

生成三件套（去企业化，矿名参数化，其余字段为占位符待现场填写）：
  1. <矿名> 反风试验方案.docx        —— 公文格式方案（目的依据/组织/准备/步骤/判定/安全措施/应急/记录报告）
  2. <矿名> 反风试验记录表.xlsx      —— 5 个工作表（基本信息/测风点前后对比/操作时间轴/反风率判定/异常备注）
  3. <矿名> 反风试验报告.docx        —— 公文格式报告（概况/过程/数据/判定/问题整改/结论/签字）

用法：
  python gen_reverse_ventilation_test.py <矿名> [输出目录]
示例：
  python gen_reverse_ventilation_test.py XX地下矿山
  python gen_reverse_ventilation_test.py XX地下矿山 D:/out

说明：本脚本生成空白可填写模板，所有实测数据字段为待填占位符（___），
      须由现场测定人员填写实测值并签字确认后归档。
"""
import os
import sys
from datetime import datetime

from common import run_cli, info, ok, warn, safe_filepath

# ---------- 规范依据与硬指标（KA 30-2026） ----------
REG_KA30 = "KA 30-2026《金属非金属地下矿山通风技术规范》"
REG_GB = "GB 16423-2020《金属非金属矿山安全规程》"

REVERSE_TIME_LIMIT_MIN = 10          # 反向时间上限（分钟）
REVERSE_FLOW_RATIO_MIN = 0.60        # 反风量下限（占正常风量比）
TEST_FREQ = "每年至少 1 次；通风系统发生重大变化后应及时补做"

# ---------- 预填测风点（按XX地下矿山真实通风系统图 2026.03 布置：+880/+850/+820 中段） ----------
DEFAULT_POINTS = [
    "主斜井井口（总进风，+880m）",
    "+880m 回风平硐（总回风）",
    "+850m 中段回风巷",
    "+820m 中段运输巷",
    "201 矿房工作面（+820m）",
    "+820m 水泵房",
    "+850m-+880m 回风天井",
    "201 矿房回风天井",
    "+820m 车场",
    "+850m 绕道",
]


# ============================================================
# 1. 反风试验方案（Word）
# ============================================================
def build_plan(mine_name, out_dir):
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
    from docx.oxml.ns import qn

    doc = Document()

    # 页面：A4，公文页边距
    sec = doc.sections[0]
    sec.top_margin = Cm(3.7)
    sec.bottom_margin = Cm(3.5)
    sec.left_margin = Cm(2.8)
    sec.right_margin = Cm(2.6)

    # 默认正文样式：仿宋三号、首行缩进2字符
    normal = doc.styles["Normal"]
    normal.font.name = "仿宋"
    normal.font.size = Pt(16)  # 三号
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "仿宋_GB2312")

    def set_cn_font(run, font="仿宋", size=16, bold=False):
        run.font.name = font
        run.font.size = Pt(size)
        run.bold = bold
        r = run._element
        r.rPr.rFonts.set(qn("w:eastAsia"), font == "仿宋" and "仿宋_GB2312" or font)

    def body(text, indent=True, after=0):
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(28)
        pf.space_after = Pt(after)
        if indent:
            pf.first_line_indent = Pt(32)  # 2字符
        r = p.add_run(text)
        set_cn_font(r, "仿宋", 16)
        return p

    def h1(text):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf = p.paragraph_format
        pf.space_before = Pt(6)
        pf.space_after = Pt(12)
        r = p.add_run(text)
        set_cn_font(r, "方正小标宋简体", 22)  # 二号标题
        return p

    def h2(text):
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(28)
        pf.space_before = Pt(6)
        pf.space_after = Pt(3)
        r = p.add_run(text)
        set_cn_font(r, "黑体", 16)  # 三号黑体
        return p

    # 标题
    h1(f"{mine_name}反风试验方案")

    # 文头（试验编号/拟定日期占位）
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = p.add_run(f"试验编号：________    拟定日期：{datetime.now().strftime('%Y年%m月%d日')}")
    set_cn_font(r, "仿宋", 14)

    # 一、试验目的与依据
    h2("一、试验目的与依据")
    body("为检验本矿主要通风机反风系统的可靠性，验证反风设施在规定时间内实现风流反向"
         "且反风量满足规范要求，提升井下火灾、有毒有害气体蔓延等灾变情况下的应急处置能力，"
         "依据《中华人民共和国安全生产法》《金属非金属矿山安全规程》"
         f"（{REG_GB}）及{REG_KA30}（2026年3月1日实施）关于主要通风机反风系统的规定，"
         "结合本矿《生产安全事故应急预案》通风中断专项预案，制定本方案。")
    body(f"反风试验频次：{TEST_FREQ}。")
    body(f"判定指标：反风设施应在 {REVERSE_TIME_LIMIT_MIN} 分钟内使矿井风流实现反向；"
         f"反风量不小于正常通风量的 {int(REVERSE_FLOW_RATIO_MIN*100)}%。")

    # 二、试验组织机构
    h2("二、试验组织机构")
    body("成立反风试验领导小组，统一指挥试验全过程。")
    body("组  长：________（主要负责人/矿长，全面负责试验组织与安全决策）；")
    body("副组长：________（总工程师/技术负责人，负责试验技术方案审定与现场指挥）；")
    body("成  员：________（安全副矿长）、________（机电副矿长）、________（通风负责人）、"
         "________（安全科长）、________（测风员）、________（机电班长）、________（矿山救护队队长）。")
    body("领导小组下设现场指挥组、通风测定组、机电操作组、安全警戒组、应急救援组，"
         "各组职责分工如下：")
    body("1. 现场指挥组：由总工程师任组长，负责试验统一调度、指令下达与异常处置决策；", indent=False)
    body("2. 通风测定组：由通风负责人任组长，负责测风点布置、风量/风向/风压/气体浓度测定与记录；", indent=False)
    body("3. 机电操作组：由机电副矿长任组长，负责主要通风机反风操作、备用电机切换试验、设备状态监测；", indent=False)
    body("4. 安全警戒组：由安全副矿长任组长，负责井下人员清点撤离、井口及要害区域警戒、通讯联络；", indent=False)
    body("5. 应急救援组：由矿山救护队队长任组长，待命应对试验过程中可能出现的突发情况。", indent=False)

    # 三、试验时间与范围
    h2("三、试验时间与范围")
    body("试验时间：________年____月____日 ____时____分至____时____分（避开生产高峰，建议安排在检修班或停产期间）。")
    body("试验范围：本矿全矿井通风系统，覆盖主要通风机、专用进回风井巷、各中段进回风巷、"
         "采掘工作面及主要硐室。")
    body("试验工况：正常通风工况测定 → 反风工况测定 → 恢复正常通风。")

    # 四、试验前准备
    h2("四、试验前准备")
    body("1. 编制并审批本方案，明确组织、分工与安全措施；试验前组织全体参演人员交底培训；")
    body("2. 对主要通风机、反风设施（反风道、反风门、风门绞车、控制开关等）进行全面检查维护，"
         "确保动作灵活、密封良好、到位可靠；")
    body("3. 校验测风仪表（风速仪、风压计、气体检测仪）并处于检定有效期内；")
    body("4. 在进风井口、回风井口、各中段进回风巷及关键用风点布置测风点（见记录表），"
         "标注测点编号并清理测点前后 10 m 巷道；")
    body("5. 检查井下通讯、人员定位、安全监测系统正常运行；")
    body("6. 试验前清点井下所有作业人员，全部撤离至进风侧安全区域或升井，"
         "确认井下无其他作业人员（仅留测定与操作人员并明确位置）；")
    body("7. 通知相邻作业单位、地面要害岗位，做好协调；")
    body("8. 应急救援组及救护队进入待命状态，医疗、物资就位。")

    # 五、试验方法与步骤
    h2("五、试验方法与步骤")
    body("（一）正常通风工况测定", indent=False)
    body("反风操作前，各测风点同步测定正常通风时的风向、风量、风压及进回风气体浓度"
         "（CO、NO₂、SO₂、H₂S、O₂、CO₂），记录于《反风试验记录表》。")
    body("（二）反风操作", indent=False)
    body("现场指挥下达反风指令，机电操作组按操作规程启动反风设施（反风门切换/风机反转方式），"
         "记录反风指令下达时刻、反风设施动作时刻、风流反向确认时刻，"
         f"计算实际反向时间（应 ≤ {REVERSE_TIME_LIMIT_MIN} 分钟）。")
    body("（三）反风工况测定", indent=False)
    body("风流稳定后（一般反风 10～15 分钟），各测风点同步测定反风工况下的风向、风量、风压及气体浓度，"
         "记录于《反风试验记录表》，计算各测点及总进/总回反风量占正常风量的比值（反风率）。")
    body("（四）恢复正常通风", indent=False)
    body("测定完成后，现场指挥下达恢复正风指令，机电操作组恢复反风设施至正常通风位置，"
         "确认风流恢复正常方向并稳定后，各测风点复测一次，确认系统恢复正常。")
    body("（五）反风持续时间", indent=False)
    body("反风工况持续时间不少于 30 分钟，以满足测定与观察需要；如遇异常立即中止试验并恢复正风。")

    # 六、判定标准
    h2("六、判定标准")
    body(f"1. 反向时间：从反风指令下达到风流实现反向的时间应 ≤ {REVERSE_TIME_LIMIT_MIN} 分钟；")
    body(f"2. 反风量：反风后总进风量（或总回风量）应 ≥ 正常通风量的 {int(REVERSE_FLOW_RATIO_MIN*100)}%；")
    body("3. 反风后井下风流方向应整体反向，无局部风流短路或停滞；")
    body("4. 反风过程中主要通风机运行平稳，无异常振动、异响、过热；")
    body("5. 反风设施动作灵活、到位可靠，恢复正风后密封良好。")
    body("以上五项全部满足判定为反风试验合格；任一项不满足判定为不合格，"
         "应分析原因、整改后重新组织试验。")

    # 七、安全技术措施
    h2("七、安全技术措施")
    body("1. 试验前井下所有与试验无关人员必须全部撤离，由安全警戒组逐人清点确认；"
         "测定与操作人员必须佩戴自救器、便携式气体检测仪，并保持通讯畅通；")
    body("2. 反风操作前切断井下非试验电源（防爆电气除外），防止反风期间瓦斯/有毒气体异常涌动遇火源；")
    body("3. 反风期间严禁井下动火作业、爆破作业及机电设备检修；")
    body("4. 持续监测井下有害气体浓度，一旦 CO、NO₂、SO₂、H₂S 等浓度超限或 O₂ 低于 20%，"
         "立即中止试验、恢复正风、撤出人员并按预案处置；")
    body("5. 反风操作过程中，机电操作人员必须在主要通风机硐室值守，"
         "发现风机异常立即停机并报告现场指挥；")
    body("6. 井口、风井口、主要进回风巷设置警戒，禁止无关人员进入；")
    body("7. 试验全过程保持通讯畅通（井下电话 + 人员定位 + 对讲机），"
         "建立现场指挥—测定组—操作组—警戒组四方通话机制；")
    body("8. 试验前与试验后均须由安全警戒组对井下人员再次清点，确保全员安全。")

    # 八、应急保障
    h2("八、应急保障")
    body("1. 矿山救护队全程待命，装备齐全，接警后 5 分钟内可入井救援；")
    body("2. 井下避难硐室/紧急避险设施处于备用状态，应急物资（自救器、急救包、照明）就位；")
    body("3. 医疗救护人员在井口待命，车辆就位；")
    body("4. 制定试验中断与恢复正风的应急操作流程，明确各类异常的处置决策人与决策权限；")
    body("5. 试验过程中如发生主要通风机故障、风流异常、人员伤亡等突发情况，"
         "立即启动《生产安全事故应急预案》相应专项预案。")

    # 九、记录与报告
    h2("九、记录与报告")
    body("1. 试验全过程由通风测定组如实填写《反风试验记录表》，"
         "不得事后补填、涂改；记录表由测定人、审核人签字；")
    body("2. 试验结束后由通风负责人组织编制《反风试验报告》，"
         "经总工程师审核、主要负责人审批后归档；")
    body("3. 试验方案、记录表、报告及相关影像资料一并归入矿井通风技术档案，保存期限不少于 5 年；")
    body("4. 反风试验结果应纳入矿井通风系统年度评估，"
         "对不合格项及暴露问题纳入隐患排查四机制闭环整改。")

    # 十、附则
    h2("十、附则")
    body("1. 本方案自主要负责人审批之日起执行；")
    body("2. 本方案未尽事宜按国家现行法律法规、标准规范及本矿安全生产管理制度执行；")
    body("3. 试验过程中如发现规范条款与本矿实际不符，以现行规范为准并及时修订本方案。")

    # 落款
    doc.add_paragraph()
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = p.add_run("编制人：________    审核人：________    审批人：________")
    set_cn_font(r, "仿宋", 16)
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = p.add_run(f"{mine_name}")
    set_cn_font(r, "仿宋", 16)
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = p.add_run(f"{datetime.now().strftime('%Y年%m月%d日')}")
    set_cn_font(r, "仿宋", 16)

    out_path = safe_filepath(out_dir, f"{mine_name} 反风试验方案.docx")
    doc.save(str(out_path))
    return str(out_path), "公文格式方案，含目的依据/组织/准备/步骤/判定/安全措施/应急/记录报告"


# ============================================================
# 2. 反风试验记录表（Excel）
# ============================================================
def build_record(mine_name, out_dir):
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()

    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    title_font = Font(name="宋体", size=14, bold=True)
    head_font = Font(name="宋体", size=10, bold=True)
    cell_font = Font(name="宋体", size=10)
    head_fill = PatternFill("solid", fgColor="D9E1F2")
    note_fill = PatternFill("solid", fgColor="FFF2CC")
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)

    def set_widths(ws, widths):
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w

    def style_row(ws, row, ncol, font=cell_font, fill=None, align=center):
        for c in range(1, ncol + 1):
            cell = ws.cell(row=row, column=c)
            cell.font = font
            cell.alignment = align
            cell.border = border
            if fill:
                cell.fill = fill

    # ---- Sheet 1: 试验基本信息 ----
    ws1 = wb.active
    ws1.title = "试验基本信息"
    set_widths(ws1, [22, 28, 22, 28])
    ws1.merge_cells("A1:D1")
    ws1["A1"] = f"{mine_name} 反风试验基本信息"
    ws1["A1"].font = title_font
    ws1["A1"].alignment = center
    ws1.row_dimensions[1].height = 28

    info_rows = [
        ("试验日期", "____年__月__日", "试验编号", "________"),
        ("试验开始时间", "__时__分", "试验结束时间", "__时__分"),
        ("主要通风机型号", "________", "风机台数", "____台"),
        ("反风方式", "□反风道  □风机反转  □其他：____", "反风设施型式", "________"),
        ("正常通风风机风量", "____ m³/min", "正常通风风机风压", "____ Pa"),
        ("试验组织组长", "________", "现场指挥", "________"),
        ("通风测定组", "________", "机电操作组", "________"),
        ("安全警戒组", "________", "应急救援组", "________"),
        ("天气情况", "□晴 □阴 □雨 □其他：____", "井下作业状态", "□停产检修 □其他：____"),
        ("试验依据", f"{REG_KA30}；{REG_GB}第6.6节", "判定标准",
         f"反向≤{REVERSE_TIME_LIMIT_MIN}分钟；反风量≥{int(REVERSE_FLOW_RATIO_MIN*100)}%"),
        ("测风仪表及编号", "风速仪____ 风压计____ 气体检测仪____", "仪表检定有效期", "至____年__月__日"),
        ("备  注", "________________________________________", "", ""),
    ]
    r = 2
    for row in info_rows:
        for c, val in enumerate(row, 1):
            cell = ws1.cell(row=r, column=c, value=val)
            cell.border = border
            cell.font = cell_font
            cell.alignment = left if c in (2, 4) else center
        # 合并备注行
        if row[0] == "备  注":
            ws1.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        r += 1

    # 判定结论行
    r += 1
    ws1.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    ws1.cell(row=r, column=1, value="判定结论：  □合格   □不合格（原因：________________）")
    ws1.cell(row=r, column=1).font = head_font
    ws1.cell(row=r, column=1).fill = note_fill
    ws1.cell(row=r, column=1).alignment = left
    ws1.cell(row=r, column=1).border = border
    ws1.row_dimensions[r].height = 24
    r += 2
    ws1.cell(row=r, column=1, value="测定人：________")
    ws1.cell(row=r, column=2, value="审核人：________")
    ws1.cell(row=r, column=3, value="审批人（主要负责人）：________")
    ws1.cell(row=r, column=4, value="____年__月__日")
    for c in range(1, 5):
        ws1.cell(row=r, column=c).font = cell_font
        ws1.cell(row=r, column=c).alignment = left

    # ---- Sheet 2: 测风点反风前后对比 ----
    ws2 = wb.create_sheet("测风点前后对比")
    headers = ["测点编号", "测风点名称", "正常通风时", "", "", "", "反风时", "", "", "", "反风率(%)", "是否反向", "备注"]
    sub_headers = ["", "", "风向", "风量(m³/min)", "风压(Pa)", "气体浓度", "风向", "风量(m³/min)", "风压(Pa)", "气体浓度"]
    set_widths(ws2, [8, 22, 8, 12, 10, 16, 8, 12, 10, 16, 12, 10, 18])
    # 合并表头
    ws2.merge_cells("A1:A2"); ws2["A1"] = "测点编号"
    ws2.merge_cells("B1:B2"); ws2["B1"] = "测风点名称"
    ws2.merge_cells("C1:F1"); ws2["C1"] = "正常通风时"
    ws2.merge_cells("G1:J1"); ws2["G1"] = "反风时"
    ws2.merge_cells("K1:K2"); ws2["K1"] = "反风率(%)"
    ws2.merge_cells("L1:L2"); ws2["L1"] = "是否反向"
    ws2.merge_cells("M1:M2"); ws2["M1"] = "备注"
    for c, v in enumerate(sub_headers, 1):
        if v:
            ws2.cell(row=2, column=c, value=v)
    for c in range(1, 14):
        for rr in (1, 2):
            cell = ws2.cell(row=rr, column=c)
            cell.font = head_font
            cell.fill = head_fill
            cell.alignment = center
            cell.border = border
    ws2.row_dimensions[1].height = 20
    ws2.row_dimensions[2].height = 20

    # 预填测点
    rr = 3
    for i, name in enumerate(DEFAULT_POINTS, 1):
        ws2.cell(row=rr, column=1, value=f"测点{i:02d}")
        ws2.cell(row=rr, column=2, value=name)
        for c in range(3, 11):
            ws2.cell(row=rr, column=c, value="___")
        # 反风率公式 = 反风风量/正常风量*100（H列/D列）
        ws2.cell(row=rr, column=11, value=f"=IFERROR(H{rr}/D{rr}*100,\"\")")
        ws2.cell(row=rr, column=12, value="□是 □否")
        ws2.cell(row=rr, column=13, value="")
        style_row(ws2, rr, 13)
        ws2.row_dimensions[rr].height = 22
        rr += 1

    # 汇总行：总进风(测点01)/总回风(测点02)
    rr_sum = rr
    ws2.merge_cells(start_row=rr_sum, start_column=1, end_row=rr_sum, end_column=2)
    ws2.cell(row=rr_sum, column=1, value="总进风（测点01）反风率")
    ws2.cell(row=rr_sum, column=11, value=f"=IFERROR(H3/D3*100,\"\")")
    ws2.cell(row=rr_sum, column=12, value="□是 □否")
    ws2.cell(row=rr_sum, column=13, value=f"应≥{int(REVERSE_FLOW_RATIO_MIN*100)}%")
    style_row(ws2, rr_sum, 13, font=head_font, fill=note_fill)
    rr += 1
    ws2.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=2)
    ws2.cell(row=rr, column=1, value="总回风（测点02）反风率")
    ws2.cell(row=rr, column=11, value=f"=IFERROR(H4/D4*100,\"\")")
    ws2.cell(row=rr, column=12, value="□是 □否")
    ws2.cell(row=rr, column=13, value=f"应≥{int(REVERSE_FLOW_RATIO_MIN*100)}%")
    style_row(ws2, rr, 13, font=head_font, fill=note_fill)
    rr += 2

    ws2.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=13)
    ws2.cell(row=rr, column=1,
             value="说明：① 气体浓度栏填 CO/NO₂/SO₂/H₂S/O₂/CO₂ 实测值（多气体以分号分隔）；"
                   f"② 反风率=反风时风量÷正常通风时风量×100%；③ 判定标准：反风率≥{int(REVERSE_FLOW_RATIO_MIN*100)}%且风流反向为合格；"
                   "④ 测点01/02为总进风/总回风，判定以二者为准。")
    ws2.cell(row=rr, column=1).font = Font(name="宋体", size=9, italic=True)
    ws2.cell(row=rr, column=1).alignment = left
    ws2.cell(row=rr, column=1).fill = note_fill
    ws2.row_dimensions[rr].height = 32

    # ---- Sheet 3: 反风操作时间轴 ----
    ws3 = wb.create_sheet("操作时间轴")
    set_widths(ws3, [8, 26, 18, 18, 12, 28])
    heads = ["序号", "操作节点", "计划时刻", "实际时刻", "用时(分钟)", "操作人/记录人"]
    for c, v in enumerate(heads, 1):
        cell = ws3.cell(row=1, column=c, value=v)
        cell.font = head_font; cell.fill = head_fill; cell.alignment = center; cell.border = border
    ws3.row_dimensions[1].height = 20
    nodes = [
        "下达反风指令",
        "切断井下非试验电源",
        "反风设施开始动作",
        "风流反向确认（总进风测点）",
        "反风工况稳定",
        "反风工况测定开始",
        "反风工况测定结束",
        "下达恢复正风指令",
        "反风设施恢复动作",
        "风流恢复正常方向确认",
        "正常通风复测完成",
        "试验结束",
    ]
    rr = 2
    for i, node in enumerate(nodes, 1):
        ws3.cell(row=rr, column=1, value=i)
        ws3.cell(row=rr, column=2, value=node)
        ws3.cell(row=rr, column=3, value="__:__")
        ws3.cell(row=rr, column=4, value="__:__")
        ws3.cell(row=rr, column=5, value="___")
        ws3.cell(row=rr, column=6, value="________")
        style_row(ws3, rr, 6)
        rr += 1
    # 反向时间判定行
    rr += 1
    ws3.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=5)
    ws3.cell(row=rr, column=1,
             value=f"反向时间判定：从\"下达反风指令\"到\"风流反向确认\"的实际用时 = ____ 分钟  "
                   f"（判定标准 ≤ {REVERSE_TIME_LIMIT_MIN} 分钟：□合格 □不合格）")
    ws3.cell(row=rr, column=1).font = head_font
    ws3.cell(row=rr, column=1).fill = note_fill
    ws3.cell(row=rr, column=1).alignment = left
    ws3.cell(row=rr, column=1).border = border
    ws3.cell(row=rr, column=6, value="")
    ws3.cell(row=rr, column=6).border = border
    ws3.row_dimensions[rr].height = 28

    # ---- Sheet 4: 反风率判定汇总 ----
    ws4 = wb.create_sheet("反风率判定汇总")
    set_widths(ws4, [8, 30, 16, 16, 16, 14, 24])
    heads = ["序号", "判定项目", "规范要求", "实测值", "判定", "依据条款", "备注"]
    for c, v in enumerate(heads, 1):
        cell = ws4.cell(row=1, column=c, value=v)
        cell.font = head_font; cell.fill = head_fill; cell.alignment = center; cell.border = border
    ws4.row_dimensions[1].height = 20
    items = [
        (1, "反向时间", f"≤{REVERSE_TIME_LIMIT_MIN}分钟", "___分钟", "□合格 □不合格",
         f"{REG_KA30} 4.1.15/4.5.4.5", "从下达反风指令到风流反向确认"),
        (2, "总进风反风率", f"≥{int(REVERSE_FLOW_RATIO_MIN*100)}%", "___%", "□合格 □不合格",
         f"{REG_KA30} 4.1.15/4.5.4.5", "反风量/正常风量"),
        (3, "总回风反风率", f"≥{int(REVERSE_FLOW_RATIO_MIN*100)}%", "___%", "□合格 □不合格",
         f"{REG_KA30} 4.1.15/4.5.4.5", "反风量/正常风量"),
        (4, "风流整体反向", "整体反向无短路", "□是 □否", "□合格 □不合格",
         f"{REG_KA30} 4.1.15/4.5.4.5", "各测点逐项核对"),
        (5, "主要通风机运行", "平稳无异常", "□是 □否", "□合格 □不合格",
         f"{REG_GB} 第6.6节", "振动/异响/温升"),
        (6, "反风设施动作", "灵活到位可靠", "□是 □否", "□合格 □不合格",
         f"{REG_KA30} 4.1.15/4.5.4.5", "恢复正风后密封良好"),
    ]
    rr = 2
    for it in items:
        for c, v in enumerate(it, 1):
            cell = ws4.cell(row=rr, column=c, value=v)
            cell.font = cell_font; cell.alignment = center if c != 7 else left; cell.border = border
        rr += 1
    # 综合判定
    ws4.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=4)
    ws4.cell(row=rr, column=1,
             value="综合判定：六项全部合格为反风试验合格；任一项不合格即判定为不合格。")
    ws4.cell(row=rr, column=1).font = head_font
    ws4.cell(row=rr, column=1).fill = note_fill
    ws4.cell(row=rr, column=1).alignment = left
    ws4.cell(row=rr, column=1).border = border
    ws4.cell(row=rr, column=5, value="□合格 □不合格")
    ws4.cell(row=rr, column=6, value=""); ws4.cell(row=rr, column=7, value="")
    for c in range(5, 8):
        ws4.cell(row=rr, column=c).border = border
        ws4.cell(row=rr, column=c).font = head_font
        ws4.cell(row=rr, column=c).fill = note_fill
        ws4.cell(row=rr, column=c).alignment = center
    ws4.row_dimensions[rr].height = 28

    # ---- Sheet 5: 异常与备注 ----
    ws5 = wb.create_sheet("异常与备注")
    set_widths(ws5, [6, 14, 18, 22, 40])
    heads = ["序号", "发生时刻", "异常类别", "异常描述", "处置情况"]
    for c, v in enumerate(heads, 1):
        cell = ws5.cell(row=1, column=c, value=v)
        cell.font = head_font; cell.fill = head_fill; cell.alignment = center; cell.border = border
    ws5.row_dimensions[1].height = 20
    for i in range(1, 11):
        ws5.cell(row=i + 1, column=1, value=i)
        for c in range(2, 6):
            ws5.cell(row=i + 1, column=c, value="")
        style_row(ws5, i + 1, 5, align=left)
    rr = 12
    ws5.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=5)
    ws5.cell(row=rr, column=1,
             value="异常类别参考：风机异常 / 风流异常 / 气体超限 / 设施故障 / 通讯中断 / 人员异常 / 其他。"
                   "发生异常应立即报告现场指挥，按预案处置并记录。")
    ws5.cell(row=rr, column=1).font = Font(name="宋体", size=9, italic=True)
    ws5.cell(row=rr, column=1).alignment = left
    ws5.cell(row=rr, column=1).fill = note_fill
    ws5.row_dimensions[rr].height = 28

    out_path = safe_filepath(out_dir, f"{mine_name} 反风试验记录表.xlsx")
    wb.save(str(out_path))
    return str(out_path), "5个工作表：基本信息/测风点前后对比/操作时间轴/反风率判定/异常备注"


# ============================================================
# 3. 反风试验报告（Word）
# ============================================================
def build_report(mine_name, out_dir):
    from docx import Document
    from docx.shared import Pt, Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
    from docx.oxml.ns import qn

    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(3.7); sec.bottom_margin = Cm(3.5)
    sec.left_margin = Cm(2.8); sec.right_margin = Cm(2.6)
    normal = doc.styles["Normal"]
    normal.font.name = "仿宋"; normal.font.size = Pt(16)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "仿宋_GB2312")

    def set_cn_font(run, font="仿宋", size=16, bold=False):
        run.font.name = font; run.font.size = Pt(size); run.bold = bold
        run._element.rPr.rFonts.set(qn("w:eastAsia"), font == "仿宋" and "仿宋_GB2312" or font)

    def body(text, indent=True):
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY; pf.line_spacing = Pt(28)
        if indent: pf.first_line_indent = Pt(32)
        r = p.add_run(text); set_cn_font(r, "仿宋", 16)
        return p

    def h1(text):
        p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(12)
        r = p.add_run(text); set_cn_font(r, "方正小标宋简体", 22)
        return p

    def h2(text):
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY; pf.line_spacing = Pt(28)
        pf.space_before = Pt(6); pf.space_after = Pt(3)
        r = p.add_run(text); set_cn_font(r, "黑体", 16)
        return p

    h1(f"{mine_name}反风试验报告")

    # 文头
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = p.add_run(f"报告编号：________    试验日期：____年__月__日    编制日期：{datetime.now().strftime('%Y年%m月%d日')}")
    set_cn_font(r, "仿宋", 14)

    # 一、试验概况
    h2("一、试验概况")
    body(f"{mine_name}于____年__月__日__时至__时，组织开展本年度反风试验。"
         "试验依据" + REG_KA30 + "（2026年3月1日实施）及" + REG_GB + "第6.6节相关要求，"
         "结合本矿《生产安全事故应急预案》通风中断专项预案实施。")
    body("试验组织：组长________（主要负责人），副组长________（总工程师），"
         "下设现场指挥组、通风测定组、机电操作组、安全警戒组、应急救援组。")
    body("主要通风机型号________，共____台；反风方式：□反风道 □风机反转 □其他：____；"
         "反风设施型式：________。")
    body("试验范围覆盖全矿井通风系统，设测风点____个（详见《反风试验记录表》）。")

    # 二、试验过程
    h2("二、试验过程")
    body("1. 试验前完成主要通风机及反风设施检查维护、测风仪表校验、测风点布置、"
         "井下人员清点撤离、非试验电源切断、救护队待命等准备工作；")
    body("2. __时__分下达反风指令，__时__分反风设施动作，__时__分确认风流反向，"
         f"实际反向时间____分钟（判定标准 ≤ {REVERSE_TIME_LIMIT_MIN} 分钟）；")
    body("3. 反风工况稳定后，各测风点同步测定风向、风量、风压及气体浓度；")
    body("4. 反风持续____分钟后，__时__分下达恢复正风指令，__时__分风流恢复正常方向，"
         "复测确认系统恢复正常；")
    body("5. 试验全过程由通风测定组如实记录，无人员伤亡及设备损坏。")

    # 三、数据汇总与分析
    h2("三、数据汇总与分析")
    body("（一）正常通风工况", indent=False)
    body("总进风量：____ m³/min；总回风量：____ m³/min；"
         "主要通风机风压：____ Pa；进回风气体浓度均符合限值要求。")
    body("（二）反风工况", indent=False)
    body("总进风量：____ m³/min；总回风量：____ m³/min；"
         "主要通风机风压：____ Pa；反风后井下风流整体反向，无局部短路或停滞。")
    body("（三）反风率计算", indent=False)
    body("总进风反风率 = 反风时总进风量 ÷ 正常通风总进风量 × 100% = ____%（"
         f"判定标准 ≥ {int(REVERSE_FLOW_RATIO_MIN*100)}%）；")
    body("总回风反风率 = 反风时总回风量 ÷ 正常通风总回风量 × 100% = ____%（"
         f"判定标准 ≥ {int(REVERSE_FLOW_RATIO_MIN*100)}%）。")
    body("各测风点详细数据见《反风试验记录表》——测风点反风前后对比表。")

    # 四、判定结果
    h2("四、判定结果")
    body(f"依据{REG_KA30}（4.1.15 反风试验频次；4.5.4.5 主通风设施反风能力要求）及本矿判定标准，逐项判定如下：")
    body(f"1. 反向时间：实测____分钟，规范要求 ≤ {REVERSE_TIME_LIMIT_MIN}分钟，判定 □合格 □不合格；", indent=False)
    body(f"2. 总进风反风率：实测____%，规范要求 ≥ {int(REVERSE_FLOW_RATIO_MIN*100)}%，判定 □合格 □不合格；", indent=False)
    body(f"3. 总回风反风率：实测____%，规范要求 ≥ {int(REVERSE_FLOW_RATIO_MIN*100)}%，判定 □合格 □不合格；", indent=False)
    body("4. 风流整体反向：□是 □否，判定 □合格 □不合格；", indent=False)
    body("5. 主要通风机运行：□平稳 □异常，判定 □合格 □不合格；", indent=False)
    body("6. 反风设施动作：□灵活到位 □故障，判定 □合格 □不合格。", indent=False)
    body("综合判定：六项全部合格为反风试验合格。本次试验综合判定结果为 □合格 □不合格。")

    # 五、问题与整改
    h2("五、问题与整改")
    body("本次试验发现的问题：________________________________________________；")
    body("原因分析：__________________________________________________________；")
    body("整改措施（措施/责任/资金/时限/预案五落实）：________________________；")
    body("整改完成后应重新组织反风试验验证，并纳入隐患排查四机制闭环管理。")

    # 六、结论与建议
    h2("六、结论与建议")
    body(f"1. 本次反风试验是否达到{REG_KA30}关于反向时间"
         f"（≤{REVERSE_TIME_LIMIT_MIN}分钟）与反风量（≥{int(REVERSE_FLOW_RATIO_MIN*100)}%）的硬性要求，"
         "反风系统____（可靠/需整改）,综合判定 □合格 □不合格；")
    body("2. 建议下次反风试验安排在____年__月（每年至少1次）；"
         "通风系统发生重大变化（如风机更换、风网改造、新增采区）后应及时补做试验；")
    body("3. 建议结合本次试验成果，修订完善本矿《生产安全事故应急预案》通风中断/火灾专项预案；")
    body("4. 建议加强反风设施日常维护与定期检查，确保随时可用。")

    # 七、签字
    h2("七、签字")
    body("测定人：________    日期：____年__月__日", indent=False)
    body("审核人（通风负责人）：________    日期：____年__月__日", indent=False)
    body("审核人（总工程师）：________    日期：____年__月__日", indent=False)
    body("审批人（主要负责人）：________    日期：____年__月__日", indent=False)

    body("（本报告及《反风试验方案》《反风试验记录表》一并归入矿井通风技术档案，保存期限不少于5年。）")

    out_path = safe_filepath(out_dir, f"{mine_name} 反风试验报告.docx")
    doc.save(str(out_path))
    return str(out_path), "公文格式报告，含概况/过程/数据/判定/问题整改/结论/签字"


# ============================================================
# 主入口
# ============================================================
def build(mine_name, out_dir):
    info(f"开始生成 {mine_name} 反风试验配套资料三件套 ...")
    # 检查依赖（双库）
    try:
        import docx  # noqa: F401
        import openpyxl  # noqa: F401
    except ImportError as e:
        return None, f"依赖缺失：{e}"

    p1 = build_plan(mine_name, out_dir)
    ok(p1[0])
    p2 = build_record(mine_name, out_dir)
    ok(p2[0])
    p3 = build_report(mine_name, out_dir)
    ok(p3[0])
    info(f"三件套已生成至：{out_dir}")
    return str(out_dir), "反风试验方案.docx + 反风试验记录表.xlsx + 反风试验报告.docx"


def main():
    run_cli(build, dependency="docx", dependency_pip="python-docx openpyxl")


if __name__ == "__main__":
    main()
