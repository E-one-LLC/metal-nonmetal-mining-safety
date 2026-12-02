#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
应急预案体系框架生成脚本（Word）
功能：生成金属非金属矿山生产安全事故应急预案体系框架文档（综合预案目录/专项预案清单/现场处置方案模板）。
用法：
    python gen_emergency_plan.py <矿名> [输出目录]
    python gen_emergency_plan.py <矿名>
依赖：python-docx  (pip install python-docx)
设计依据：应急部2号令、GB/T 29639、GB 16423
"""
import os
import sys
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH

CJK = "仿宋"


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


def add_title(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    set_font(r, size=16, bold=True)


def add_h(doc, text, size=13):
    p = doc.add_paragraph()
    r = p.add_run(text)
    set_font(r, size=size, bold=True)


def add_para(doc, text, size=10):
    p = doc.add_paragraph()
    r = p.add_run(text)
    set_font(r, size=size)


def add_table(doc, headers, rows):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = 'Table Grid'
    hdr = t.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = ''
        run = hdr[i].paragraphs[0].add_run(h)
        set_font(run, size=10, bold=True)
    for row in rows:
        cells = t.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = ''
            run = cells[i].paragraphs[0].add_run(str(val))
            set_font(run, size=9)
    return t


def build(mine_name, out_dir):
    doc = Document()
    for sec in doc.sections:
        sec.left_margin = Pt(56)
        sec.right_margin = Pt(56)
        sec.top_margin = Pt(56)
        sec.bottom_margin = Pt(56)

    add_title(doc, f"{mine_name}生产安全事故应急预案体系（框架）")
    add_para(doc, "依据：《生产安全事故应急预案管理办法》（应急部令第2号）、《生产经营单位生产安全事故应急预案编制导则》（GB/T 29639）、《金属非金属矿山安全规程》（GB 16423）。本框架供编制与备案使用。", size=9)

    # 一、预案体系清单
    add_h(doc, "一、应急预案体系清单")
    add_table(doc,
              ["层级", "预案名称", "状态", "备案号", "最近修订"],
              [["综合", f"{mine_name}生产安全事故综合应急预案", "", "", ""],
               ["专项", "透水（突水）事故专项预案", "", "", ""],
               ["专项", "冒顶片帮事故专项预案", "", "", ""],
               ["专项", "中毒窒息事故专项预案", "", "", ""],
               ["专项", "火灾事故专项预案", "", "", ""],
               ["专项", "爆炸（爆破）事故专项预案", "", "", ""],
               ["专项", "坠罐（提升）事故专项预案", "", "", ""],
               ["现场", "各岗位/场所现场处置方案", "", "", ""]])

    # 二、综合应急预案目录
    add_h(doc, "二、综合应急预案目录")
    for item in ["1. 总则（目的、依据、适用范围、工作原则）",
                 "2. 事故风险描述",
                 "3. 应急组织机构及职责",
                 "4. 预警及信息报告",
                 "5. 应急响应（分级、程序、指挥协调）",
                 "6. 信息公开",
                 "7. 后期处置",
                 "8. 保障措施（通信、物资、队伍、经费）",
                 "9. 应急预案管理（培训、演练、修订、备案）"]:
        add_para(doc, item)

    # 三、专项应急预案清单
    add_h(doc, "三、专项应急预案（要点）")
    for name in ["透水（突水）", "冒顶片帮", "中毒窒息", "火灾", "爆炸（爆破）", "坠罐（提升）", "边坡滑坡（露天）", "尾矿库溃坝（如有）"]:
        add_para(doc, f"· {name}事故专项预案：风险描述 + 应急指挥 + 处置措施 + 救援保障")

    # 四、现场处置方案模板
    add_h(doc, "四、现场处置方案模板（单页）")
    add_table(doc,
              ["要素", "内容"],
              [["事故风险", "岗位/场所、风险描述"],
               ["应急工作职责", "现场人员分工"],
               ["应急处置", "程序、措施、注意事项"],
               ["注意事项", "个体防护、自救互救、警戒"],
               ["应急联系方式", "调度室 / 急救 / 外部救援"]])

    add_para(doc, "编制→评审→公布→备案→培训演练→定期评估修订（至少每3年1次，或事故/法规变化及时修订）。", size=9)

    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, f"{mine_name}应急预案体系框架.docx")
    doc.save(out)
    return out


from common import run_cli


def main():
    run_cli(build, dependency="docx", dependency_pip="python-docx")


if __name__ == "__main__":
    main()
