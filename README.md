# 金属非金属矿山安全管理（metal-nonmetal-mining-safety）

[![Version](https://img.shields.io/badge/version-1.1.0-green.svg)](SKILL.md)

面向**金属非金属矿山（非煤矿山）**的安全生产管理与技术管理技能。内置现行核心法规依据速查、工作要点指引、可复用台账表单模板与生成脚本，可直接用于编制各类安全管理文档与台账，覆盖风险分级管控、隐患排查治理、重大事故隐患动态清零、复工复产、法规标准查询与合规自查等核心业务。

---

## ✨ 核心能力（六类工作流 · 43 模块）

| 工作流 | 覆盖内容 |
|---|---|
| A 风险分级管控 | 风险点辨识、风险分级（LEC/矩阵）、风险 TOP10、明责卡、风险点报送字段 |
| B 隐患排查治理（四机制） | 自查自改、治理跟踪督办、报告奖励、调查处理；排查计划/检查记录/整改督办/验收销号/成因分析/举报奖励 |
| C 重大事故隐患动态清零 | 判定标准（88号+41号补充）、动态清零（116号）、隐患数据库台账、清零方案、八条硬措施对标 |
| D 复工复产安全管理 | 复工前风险辨识、复工条件确认、复工方案、复工验收 |
| E 法规标准查询与合规检查 | 法规库建设、索引台账、法规速查、合规自查、追新与查废止 |
| F 安全管理体系建设 | 安全生产责任制、规章制度、操作规程、台账表格目录 |

模块含：`references/`（44 份工作要点）+ `assets/`（36 份模板）+ `scripts/`（39 个生成脚本 + `common.py` 公共模块 + `init_regulation_library.py` + `test_all.py` 自检脚本），覆盖安全生产目标、机构人员、全员责任制、安措费、安全文化、制度、操作规程、文档记录、培训、特种作业、资质持证、明责卡、设备检测、危险作业许可、外包、职业卫生、警示标志、六大系统、带班、安责险、事故、三同时、隐蔽致灾、应急预案/处置卡/演练、防汛、反三违、顶板、尾矿库、露天、智能化，以及矿井测风、涌水量测定、巷道检查、反风试验等。

---

## 📦 安装

在 WorkBuddy 中通过 SkillHub 安装本技能，或在用户级/项目级 `skills/` 目录放入本技能文件夹即可启用。

## 🚀 发布到 SkillHub（含 Pay Skill 付费调用）

### 一、SKILL.md frontmatter 要求

依据 SkillHub 官方发布规范（`https://skillhub.cn/ai/release.md`）：

| 字段 | 必需性 | 本技能取值 |
|---|---|---|
| `slug` | **必填**，kebab-case，2–128 字符，全网唯一 | `metal-nonmetal-mining-safety` |
| `version` | **必填**，合法 SemVer | `1.1.0` |
| `displayName` | **必填** | `金属非金属矿山安全管理` |
| `summary` | 建议 | 已填 |
| `description` | 建议 | 已填 |
| `tags` | 建议 | 已填（8 个） |
| `license` | 建议 | `MIT` |

> ⚠️ `slug` 全网唯一。若发布时返回 `409 slug 已被其他用户占用`，请在 slug 后追加你的 handle，
> 例如 `metal-nonmetal-mining-safety-yourhandle`，并同步修改 `SKILL.md` 的 `slug`。

### 二、发布命令

```bash
# 1. 登录（API Key 请在 skillhub.cn 个人中心 → API keys 创建，不要提交到代码库）
skillhub login --key "$SKILLHUB_KEY" --host "https://api.skillhub.cn"
skillhub auth whoami

# 2. 本地预检（不真正发布）
skillhub publish ./metal-nonmetal-mining-safety --host "https://api.skillhub.cn" --dry-run
# 期望输出：✓ Dry-run passed: metal-nonmetal-mining-safety@1.1.0

# 3. 正式发布
skillhub publish ./metal-nonmetal-mining-safety --host "https://api.skillhub.cn" \
  --changelog "v1.1.0 补齐 SkillHub 发布必填字段 slug/displayName/summary/tags，新增服务边界与交付物约定"
```

> CLI 当前不会自动上传头像；若无 `iconUrl`，发布后使用默认占位图。本技能根目录已备 `icon.png`（512×512 / 231KB），
> 如需自定义头像，发布后在 SkillHub 详情页手动上传。

### 三、升级为 Pay Skill（付费按次调用）

技能包侧无法完成支付配置，需在 SkillHub 后台操作：

1. **完成认证与收款渠道**：个人需实名认证；企业需企业认证。绑定支付宝（或微信支付）收款渠道并入驻 SkillPay。
2. **将 Skill 升级为 Pay Skill**：在 SkillHub 后台按「简易改造」指引配置支付确认链路，设定单次价格（平台按次计费，价格由商家自主设定）。
3. **发布**：完成改造后发布，用户调用时在对话内完成支付确认，支付后继续执行。

> 本技能为纯本地脚本 + 模板型技能（可离线独立运行）。转为 Pay Skill 时建议以"成文交付"作为计费单元
> （例如：生成一套完整的四机制表单包 + 台账 = 1 次调用），交付物边界见 `SKILL.md` 的「服务边界与交付物」章节。

## 🛠 使用方法

**方式一：自然语言触发**。直接对 AI 说，例如：
- "帮我们矿编制风险点 TOP10 和明责卡"
- "生成一份复工复产安全检查方案"
- "查一下重大事故隐患判定标准，做个合规自查表"

**典型调用对照（输入 → 交付物）**，便于判断一次调用能拿到什么：

| 你对 AI 说 | 交付物 |
|---|---|
| "给 XX 矿做一套风险分级管控清单，含 TOP10 和明责卡" | 风险点清单 xlsx + 风险 TOP10 + 岗位明责卡 |
| "生成四机制配套表单包和台账" | 排查计划/检查记录/整改督办/验收销号等 7 类表单 docx + 5 表台账 xlsx（含统计看板） |
| "按 88 号和 41 号判定标准做一次重大隐患自查" | 判定对照表 + 隐患数据库台账 xlsx + 整改清单 |
| "编制复工复产方案" | 复工风险辨识清单 + 条件确认表 + 复工方案 + 验收表 |
| "做反风试验资料" | 反风试验方案 docx + 记录表 xlsx（5 表）+ 报告 docx |

**方式二：调用生成脚本**（需 Python + `openpyxl` / `python-docx`）：

```bash
# 生成某矿的安措费台账（去企业化空白模板，填入矿名即可）
python scripts/gen_safety_cost.py <矿名> [输出目录]

# 生成四机制配套表单包（Word）与台账（Excel）
python scripts/gen_sijizhi_forms.py <矿名> [输出目录]
python scripts/gen_sijizhi_ledgers.py <矿名> [输出目录]

# 一键生成法规库目录骨架
python scripts/init_regulation_library.py [目标根目录]
```

全部 36 个脚本统一接口：`python scripts/gen_xxx.py <矿名> [输出目录]`。

每个脚本还支持 `--help`（打印用法）与 `--debug`（异常时打印完整堆栈便于排障）。

### 🛡 稳定性与异常处理（v1.0.3 强化）

针对批量评测反馈（异常处理 3.8→目标 4.5+、运行稳定性 4.0→目标 4.5+）所做的加固：

- **统一 CLI 入口**：所有生成脚本经 `scripts/common.py` 的 `run_cli()` 入口，行为一致。
- **友好报错**：参数错误、缺依赖、目录不可写、磁盘满、文件被占用等，均输出 `[✗]` 中文原因 + `建议：` 下一步，不再只甩命令行用法。
- **输入校验**：矿名为空 / 超长（>60 字）/ 含 Windows 非法字符（`\ / : * ? " < > |`）会被拦截并提示。
- **依赖自检**：缺 `openpyxl` / `python-docx` 时提示 `pip install xxx`，而非抛出原始 ImportError。
- **输出目录预检**：自动创建并按需校验可写，提示换目录。
- **一键自检**：`python scripts/test_all.py` 跑全部 39 脚本的正常生成 + 边界用例（空矿名 / 非法字符）+ `--help` + 法规库初始化，无崩溃即通过。

> 自检命令：`cd scripts && python test_all.py`（或 `python test_all.py --quiet` 仅看失败项）。

---

## 📚 关键法规依据速查

| 专题 | 核心依据文号 |
|---|---|
| 重大事故隐患判定 | 矿安〔2022〕88号 + 矿安〔2024〕41号 |
| 重大隐患动态清零 | 矿安〔2024〕116号 |
| 八条硬措施 | 安委〔2024〕1号 + 矿安〔2025〕13号 |
| 三同时 | 安监总局36号令（2015年77号令修正）＋75号令《安全设施目录（试行）》 |
| 动火作业 | 矿安〔2023〕149号 |
| 顶板管理（重庆） | 渝应急发〔2025〕42号 |
| 矿井通风（测风/反风） | KA 30-2026（2026-03-01 实施，代替 AQ 2013-2008 系列） |
| 隐蔽致灾普查 | 矿安综函〔2024〕259号 + 矿安综〔2025〕18号 |
| 反三违 | 矿安〔2026〕63号 |
| 防汛 | 矿安〔2026〕67号 |
| 安全生产费用 | 财资〔2022〕136号 |
| 安责险 | 应急〔2025〕27号 + AQ 9010.4 |
| 特种作业 | 应急〔2026〕45号 + 应急管理部19号令 |
| 采掘施工队伍 | 矿安〔2026〕78号 |

> 完整法规清单与文件路径索引见 `references/law-key-catalog.md`。法规状态以最新发布为准，使用前应核对是否被替代或废止。

---

## 🧹 去企业化说明

本技能为**通用模板**，默认不含具体企业信息；使用时由用户填入矿名、县乡村地址、责任人等。以国家级法规为主，地方性要求以重庆（矿安渝/渝应急发/渝安办）为主要参考，其他省市使用时请补充本地规范性文件。

## ⚠️ 免责声明

本技能提供的法规条文引用、工作要点与模板**仅供参考与辅助**，不替代现行法律法规原文，也不构成专业法律或安全技术意见。使用者应自行核对法规的现行有效性，并结合本矿实际与属地监管要求执行；因依赖本技能内容产生的任何后果，作者与贡献者不承担责任。

## 📦 发版与打包（维护者专用）

本技能通过 `build_dist.py` 统一打包，**产物带版本号、源目录永不删除、历史版本全部保留**。

```bash
# 1. 升级版本号：同时修改以下三处，保持一致的语义化版本
#    - workbuddy.json       的 "version"
#    - SKILL.md  前置元数据  的 version
#    - README.md 版本徽章    的 version-1.0.x
# 2. 运行打包（脚本在 .workbuddy/skills/ 下，与技能源目录同级）
python build_dist.py
#    → 读 workbuddy.json 的版本号，输出：
#      dist/metal-nonmetal-mining-safety_vX.Y.Z.zip
#      dist/metal-nonmetal-mining-safety_vX.Y.Z.skill
#    → 仅压缩源目录，不删除源；已存在的同版本/旧版本 zip 均保留
```

约定：
- 压缩文件后缀必须带版本号（`_vX.Y.Z`），便于 SkillHub 上传与回滚追溯。
- 源目录 `metal-nonmetal-mining-safety/` 任何情况下不被删除；重发新版只新增带版本号产物，不覆盖历史。
- 变更说明写入 `dist/vX.Y.Z-变更说明.md`。

## 📄 License

MIT License

Copyright (c) 2026 湘北高中-PJJ

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
