#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
应急处置卡生成脚本（Word，多岗位卡片）
功能：生成金属非金属矿山岗位/场所应急处置卡模板文档（依据 YJ/T 32-2025）。
用法：
    python gen_response_card.py <矿名> [输出目录]
    python gen_response_card.py <矿名>
依赖：python-docx  (pip install python-docx)
设计依据：《生产安全事故应急处置卡编制指南》（YJ/T 32-2025）
"""
import os
import sys
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH

CJK = "仿宋"

DEFAULT_CARDS = [
    ("掘进工作面", "透水、冒顶片帮、中毒窒息",
     "涌水增大、地压声响、岩帮开裂、异味/烟雾",
     "1.立即停产撤人 2.断电/停风 3.报告调度室 4.沿避灾路线撤至安全地点",
     "严禁盲目进入；严禁无防护施救", "调度室/急救/外部救援", "最近避险硐室方向"),
    ("支护/顶板管理", "冒顶片帮、片帮伤人",
     "顶板掉渣、响煤炮、支架变形",
     "1.停止作业撤离 2.设置警戒 3.报告 4.待支护稳定后处理",
     "严禁空顶作业；严禁单人进入", "调度室/急救", "中段安全出口"),
    ("主扇风机房", "中毒窒息、火灾",
     "风机停转、风量骤减、烟感报警",
     "1.立即报告调度室 2.启动备用风机/应急通风 3.井下撤人 4.查明原因",
     "严禁盲目重启；先通风后作业", "调度室/急救", "地面安全区"),
    ("提升机房", "坠罐、断绳、过卷",
     "异常声响、钢丝绳断丝、制动失灵",
     "1.立即停止提升 2.锁死闸瓦 3.报告 4.人员撤至安全处",
     "严禁带病运行；严禁超载", "调度室/急救", "井筒安全区"),
    ("爆破作业", "爆炸、飞石、炮烟中毒",
     "盲炮、拒爆、炮烟浓度超标",
     "1.撤离警戒 2.报告 3.按规程处理盲炮 4.通风后排炮烟",
     "严禁提前进入；严禁私存炸药", "调度室/急救", "警戒外安全区"),
    ("调度室", "各类事故信息接报与指挥",
     "各岗位报警、监测报警",
     "1.接报记录 2.启动预案/撤人 3.上报 4.协调救援",
     "信息准确畅通；先撤人后处置", "矿领导/急救/外部救援", "调度室"),
]


def set_font(run, size=11, bold=False):
    run.font.name = CJK
    run.font.size = Pt(size)
    run.font.bold = bold
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn('w:rFonts'))
    if rfonts is None:
        rfonts = rpr.makeelement(qn('w:rFonts'), {})
        rpr.append(rfonts)
    rfonts.set(qn('w:eastAsia'), CJK)


def build(mine_name, out_dir):
    doc = Document()
    for sec in doc.sections:
        sec.left_margin = Pt(56)
        sec.right_margin = Pt(56)
        sec.top_margin = Pt(56)
        sec.bottom_margin = Pt(56)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(f"{mine_name}岗位应急处置卡")
    set_font(r, size=16, bold=True)
    add = doc.add_paragraph()
    ra = add.add_run("依据 YJ/T 32-2025《生产安全事故应急处置卡编制指南》。每张卡“一事一卡、贴在岗位、随身可查”。")
    set_font(ra, size=9)

    for place, risk, sign, steps, forbid, contact, route in DEFAULT_CARDS:
        ph = doc.add_paragraph()
        rh = ph.add_run(f"【{place}】应急处置卡")
        set_font(rh, size=13, bold=True)
        t = doc.add_table(rows=0, cols=2)
        t.style = 'Table Grid'
        for label, val in [("主要事故风险", risk),
                           ("事故征兆", sign),
                           ("应急处置步骤", steps),
                           ("禁止事项", forbid),
                           ("应急联系方式", contact),
                           ("避险路线", route)]:
            row = t.add_row().cells
            row[0].text = ''
            rl = row[0].paragraphs[0].add_run(label)
            set_font(rl, size=10, bold=True)
            row[1].text = ''
            rv = row[1].paragraphs[0].add_run(val)
            set_font(rv, size=10)
        doc.add_paragraph()

    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, f"{mine_name}岗位应急处置卡.docx")
    doc.save(out)
    return out


from common import run_cli


def main():
    run_cli(build, dependency="docx", dependency_pip="python-docx")


if __name__ == "__main__":
    main()
