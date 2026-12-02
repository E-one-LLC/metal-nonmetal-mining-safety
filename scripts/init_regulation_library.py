#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
法规库目录结构初始化脚本
功能：在指定位置创建「矿山文件库」目录骨架（仅创建空目录，不移动/修改任何现有文件）
用法：
    python init_regulation_library.py [目标根目录] [--name 库名]
    默认在脚本所在目录下创建 "矿山文件库"；可传参指定其他根目录与库名。
示例：
    python init_regulation_library.py
    python init_regulation_library.py D:/某矿/法规库
    python init_regulation_library.py D:/某矿 --name 非煤法规库

设计依据：见 references/regulation-library.md
"""
import os
import sys
import argparse
from common import error_exit, ok

# 嵌套字典：键为文件夹名，值为其子文件夹（空 dict 表示无子文件夹）
STRUCTURE = {
    "00 索引台账": {},
    "01 法律": {},
    "02 行政法规": {},
    "03 部门规章": {},
    "04 地方性法规规章": {},
    "05 规范性文件": {
        "05-01 国家级": {
            # 矿安/矿安综/矿安综函/矿安委 归入此夹；应急部/安委/厅字/财资 平铺于 05-01 国家级/ 本级
            "国家矿山安全监察局": {}
        },
        "05-02 省市级": {
            "煤矿专用": {
                "重庆": {}   # 煤矿地方级主体，内部可按年份再分
            },
            "通用与非煤": {
                "重庆": {},
                "四川": {},   # 非煤省市示例，实际按需增减
                "甘肃": {}
            }
        },
        "05-03 县级": {},        # 区县政府 / 部门
        "05-04 部门级": {}       # 自然资源 / 生态环境 / 住建 / 发改 等其他专业部门
    },
    "06 标准": {
        "煤矿专用": {
            "MT标准": {}        # 煤炭行业标准
        },
        "通用与金属非金属": {
            "AQ标准": {},       # 安全生产行业标准（通用安全，跨煤/非煤）
            "KA标准": {},       # 矿山安全行业标准（金属非金属矿山专用，2023新代号）
            "GB标准": {},
            "YJ-T标准": {},
            "DB标准": {},
            "团标": {}
        }
    },
    "07 工作指南与参考": {},     # 指南 / 解读 / 明白卡 / 参考模板
    "_专题索引": {}              # .lnk 快捷方式聚合层（空，待建）
}

# 需预留 _历史版本 子目录的主分类（放被替代/废止的旧版）
HISTORY_FOLDERS = [
    "01 法律", "02 行政法规", "03 部门规章", "04 地方性法规规章",
    "05 规范性文件", "06 标准", "07 工作指南与参考",
]


def build(node: dict, path: str) -> None:
    for name, child in node.items():
        p = os.path.join(path, name)
        os.makedirs(p, exist_ok=True)
        if isinstance(child, dict) and child:
            build(child, p)


def _subtree(node: dict, prefix: str) -> list:
    lines = []
    items = list(node.items())
    for i, (name, child) in enumerate(items):
        last = (i == len(items) - 1)
        conn = "└── " if last else "├── "
        lines.append(prefix + conn + name)
        if isinstance(child, dict) and child:
            ext = "    " if last else "│   "
            lines.extend(_subtree(child, prefix + ext))
    return lines


def print_tree(node: dict, root_name: str = "") -> str:
    lines = [root_name] if root_name else []
    lines.extend(_subtree(node, ""))
    return "\n".join(lines)


def main() -> None:
    parser = argparse.ArgumentParser(description="创建矿山法规库目录骨架")
    parser.add_argument("root", nargs="?", default=None, help="目标根目录（默认脚本所在目录）")
    parser.add_argument("--name", default="矿山文件库", help="法规库名称（默认: 矿山文件库）")
    args = parser.parse_args()

    try:
        base = args.root if args.root else os.path.dirname(os.path.abspath(__file__))
        root = os.path.join(base, args.name)
        os.makedirs(root, exist_ok=True)
        build(STRUCTURE, root)
        for hf in HISTORY_FOLDERS:
            os.makedirs(os.path.join(root, hf, "_历史版本"), exist_ok=True)
            # 05 规范性文件的子级也预留 _历史版本
            if hf == "05 规范性文件":
                for sub in ["05-01 国家级", "05-02 省市级", "05-03 县级", "05-04 部门级"]:
                    os.makedirs(os.path.join(root, hf, sub, "_历史版本"), exist_ok=True)
            # 06 标准的子级也预留 _历史版本
            if hf == "06 标准":
                for sub in ["煤矿专用", "通用与金属非金属"]:
                    os.makedirs(os.path.join(root, hf, sub, "_历史版本"), exist_ok=True)
    except PermissionError as e:
        error_exit(
            f"无权限在 {base} 创建目录：{e}",
            hint="请更换为目标根目录，例如：python init_regulation_library.py D:/法规库",
        )
    except OSError as e:
        error_exit(
            f"创建目录失败：{e}",
            hint="路径可能过长或包含非法字符；Windows 建议总长度 < 260。",
        )

    ok(f"目录骨架已创建于：{root}")
    print("=" * 48)
    print(print_tree(STRUCTURE, root_name=args.name))
    print("=" * 48)
    print("说明：")
    print("  · 仅创建空目录，未迁移任何文件。")
    print("  · 05-01 国家级/ 本级平铺应急部/安委/厅字/财资等文件，矿安局文件入子夹。")
    print("  · 省市级非煤侧省市(四川/甘肃)为示例，按实际增减；煤矿侧重庆内部可按年份再分。")
    print("  · 待建：_专题索引/ 下用 .lnk 快捷方式聚合跨层级专题。")
    print("  · 分类判定规则与命名规范见 references/regulation-library.md")


if __name__ == "__main__":
    main()
