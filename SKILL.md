---
name: metal-nonmetal-mining-safety
description: >-
  金属非金属矿山（非煤矿山）安全管理与技术管理专用技能。当用户涉及非煤矿山的安全管理、
  技术管理工作时使用——包括风险分级管控与隐患排查治理（双重预防机制、四机制、日周月排查）、
  重大事故隐患判定与动态清零、复工复产安全检查、安全生产法规标准查询与合规自查、
  法规库建设与台账表单编制、安全生产责任制、矿井通风测风、反风试验、涌水量测定、
  巷道与支护检查、动火作业、防汛、反三违、安全验收评价等场景。
  触发词：金属非金属矿山、非煤矿山、地下矿山、露天矿山、尾矿库、矿山安全、风险分级、
  风险点TOP10、隐患排查、隐患治理、重大事故隐患、动态清零、四机制、日周月、复工复产、
  八条硬措施、三同时、隐蔽致灾普查、顶板管理、动火作业、防汛、反三违、安全验收评价、
  矿山法规、矿安、安全生产责任制、台账表格、矿井通风、测风、测风报表、反风试验、
  反风率、矿井涌水量、涌水量测定、巷道检查、支护检查。
  本技能提供法规依据速查、工作要点、可复用模板与生成脚本，适用于矿山企业技术负责人、
  安全管理部门及为矿山提供安全技术服务的人员。
---

# 金属非金属矿山安全管理与技术管理

## 概述

本技能面向金属非金属矿山（非煤矿山）企业的安全生产管理与技术管理工作，覆盖风险分级管控、隐患排查治理、重大事故隐患动态清零、复工复产安全管理、法规标准查询与合规检查等核心业务。技能内置现行核心法规依据速查、工作要点指引、可复用台账表单模板与生成脚本，可直接用于编制各类安全管理文档与台账。

适用对象：矿山企业主要负责人、技术负责人（总工程师）、安全管理部门，以及为矿山提供安全技术服务、评价、咨询的人员。

## 服务边界与交付物

单次调用应产出**可直接使用的成文成果**，而非思路或建议清单。执行前先与用户确认最少必要输入，再一次性交付。

**输入（尽量一次问清，避免反复追问）**
- 矿名（用于文件命名与表头）
- 矿山类型：地下矿 / 露天矿 / 尾矿库（影响适用条款与模板）
- 所在省市（地方性要求差异大，重庆以外的省市需补充本地文件）
- 具体任务与交付格式偏好（Word / Excel / Markdown）

**交付物形态**

| 请求类型 | 交付物 | 格式 |
|---|---|---|
| 风险辨识/分级 | 风险点清单、风险 TOP10、管控措施表、明责卡 | xlsx / md |
| 隐患排查治理 | 排查计划、检查记录、整改督办单、验收销号单、成因分析 | xlsx / docx |
| 重大隐患清零 | 判定对照表、隐患数据库台账、清零工作方案 | xlsx / docx |
| 复工复产 | 复工风险辨识清单、复工条件确认表、复工方案、验收表 | docx / xlsx |
| 法规合规 | 法规适用清单、合规自查表、整改建议 | xlsx |
| 体系建设 | 责任制、制度目录、操作规程目录、台账目录 | xlsx / md |
| 技术管理 | 测风报表、涌水量记录、巷道检查表、反风试验三件套 | xlsx / docx |

**交付前自检**
1. 用户提供的矿名、矿山类型、属地信息是否已体现到成果中；
2. 引用的法规文号是否为现行有效，是否已注明"以最新发布为准"；
3. 表格字段是否完整（编号、日期、责任人、验收/销号列）；
4. 是否附带免责说明（模板仅供参考，需结合本矿实际与属地监管要求）。

**不提供**：法律意见书、代签代章、现场实测数据、需要资质单位出具的评价/检测报告结论。

## 任务路由

收到用户请求后，先按以下路由判断属于哪类任务，再进入对应工作流。多数请求会明确落在某一类；若跨类，按主要意图归入最贴近的一类，其余作为附带要求处理。

| 用户意图关键词 | 任务类型 | 进入工作流 |
|---|---|---|
| 风险点、风险辨识、风险分级、TOP10、风险管控清单、明责卡、风险点导入 | 风险分级管控 | 工作流 A |
| 隐患排查、排查计划、现场检查、日查周查月查、日周月、四机制、整改督办、验收销号、举报奖励、调查处理 | 隐患排查治理（四机制） | 工作流 B |
| 重大事故隐患、隐患判定、判定标准、补充情形、动态清零、清零方案、隐患数据库、挂牌督办 | 重大事故隐患动态清零 | 工作流 C |
| 复工复产、复产复工、复工方案、复工检查、复工条件确认 | 复工复产安全管理 | 工作流 D |
| 法规、法律、标准、规范性文件、矿安、应急、合规检查、适用性判断、法规库、索引台账 | 法规标准查询与合规检查 | 工作流 E |
| 安全生产责任制、规章制度、操作规程、台账表格目录、安全标准化 | 安全管理体系建设 | 工作流 F |

## 工作流 A：风险分级管控

编制风险点清单与 TOP10、风险分级管控台账时执行以下步骤。

1. **确定风险辨识范围**。覆盖金属非金属矿山全系统：采掘系统、提升运输、通风、排水、供电、供风、爆破器材、井巷工程、地表工业场地、尾矿库（若有）。地下矿山重点辨识冒顶片帮、透水/突水、中毒窒息、火灾、提升运输、爆破、粉尘噪声等危险因素。
2. **选择辨识依据**。优先依据《金属非金属矿山安全规程》（GB 16423）、《矿井风流流动规律》等标准，结合本矿安全验收评价报告、安全现状评价报告中的危险有害因素辨识章节。
3. **风险分级**。采用 LEC 法或风险矩阵法（事故发生可能性 × 后果严重度）。金属非金属矿山通常分为重大（红）、较大（橙）、一般（黄）、低（蓝）四级，与企业风险点报送上级系统的"重大/较大/一般"三档对应。
4. **编制 TOP10**。参照 `assets/risk-top10-template.md` 模板。两种典型编制场景：
   - **验收/现状评价报告提取版**：从评价报告危险有害因素辨识章节按风险显著程度排序，附报告对应章节定位与"现存问题/缺项"补充提示。
   - **复工复产风险辨识版**：从复工复产前风险辨识清单按风险等级排序（先"较大"后后果最严重的"一般"），含所属系统、可能导致事故、主要管控措施。
5. **编制管控清单与明责卡**。风险点须落实"措施、责任、资金、时限、预案"五落实；一线岗位按《矿山一线员工岗位风险管控"明责卡"》（矿安渝〔2023〕54号）制作明责卡。
6. **风险点报送上级系统**。报送字段含：风险点名称、是否重大、风险等级、风险描述、所属子系统、风险点当前值/阈值、县/乡/村/矿名、地址、经纬度（CGCS2000）、标高、责任人及电话、应急联系人及电话等（参见 `assets/risk-top10-template.md` 字段说明）。

## 工作流 B：隐患排查治理（四机制）

"四机制"指围绕隐患排查治理闭环建立的四个机制：自查自改机制、治理跟踪督办机制、报告奖励机制、调查处理机制。编制四机制配套表单与台账时执行以下步骤。

1. **排查计划表**。每年初/每月初排定"查什么、谁来查、多久查一次"，明确排查项目/系统、排查层级（班/周/月）、排查频次、责任人。
2. **现场安全检查记录表**。发现即记录、影像留存；记录检查时间、类别（日查/周查/月查/专项）、地点/系统、问题描述、是否重大隐患、是否入库（编号）、现场处置要求。
3. **隐患整改督办单**。落实"五落实"（措施、责任、资金、时限、预案）；重大隐患由主要负责人挂牌督办；状态含整改中/已整改待验收/已销号/延期，超期预警升级。
4. **隐患整改验收销号单**。验收合格方可销号，重大隐患须主要负责人签字确认；不合格退回并升级督办。
5. **隐患成因分析报告**。适用于反复出现、整改不力或涉险隐患；分析直接原因、根本原因（制度/工艺/管理/培训/责任）、责任认定、根源整改措施、举一反三。
6. **举报受理与奖励**。举报方式含电话/信箱/线上；对举报人信息严格保密；查实隐患入库并挂钩奖励，做到有受理、有核实、有审批、有发放、有签领。

生成四机制配套表单包（Word）与台账（Excel）时，使用 `scripts/gen_sijizhi_forms.py` 与 `scripts/gen_sijizhi_ledgers.py`，传入矿名参数即可生成去企业化的空白模板。台账含统计看板（COUNTA/COUNTIF/SUM 公式自动汇总运行指标）。详细机制说明参见 `references/risk-grading-sijizhi.md`。

**日周月排查**：按重庆市非煤矿山"日周月"隐患排查治理工作实施方案，班组日查、车间（工区）周查、矿级月查，三级排查频次与内容有别，详见 `references/daily-weekly-monthly.md`。

**一般隐患治理方案**：依据《安全生产事故隐患排查治理暂行规定》（安监总局16号令）及"五落实"要求，使用 `scripts/gen_hazard_control_plan.py` 生成符合要求的治理方案模板（九章节，覆盖措施、责任、资金、时限、预案"五落实"；红色〔〕为每次排查须填写的变量），传入矿名与变量 JSON 即可生成草案。固定空白模板见 `assets/hazard-control-plan-template.docx`。

## 工作流 C：重大事故隐患动态清零

判定与治理重大事故隐患时，严格依据现行判定标准，执行以下步骤。

1. **判定依据**。现行有效依据为《金属非金属矿山重大事故隐患判定标准》（矿安〔2022〕88号）及《金属非金属矿山重大事故隐患判定标准补充情形》（矿安〔2024〕41号），两者配合使用。判定标准按地下矿山、露天矿山、尾矿库分章节列明具体情形。
2. **动态清零要求**。依据矿安〔2024〕116号《关于进一步强化非煤矿山重大事故隐患动态清零工作的通知》，做到"发现即录入、治理即督办、销号即验收"，建立重大事故隐患数据库台账，实行清单化、闭环式管理。
3. **隐患数据库台账字段**。参见 `assets/major-hazard-ledger-fields.md`，含隐患编号、发现日期、隐患描述、判定依据条款、风险等级、整改措施（五落实）、责任人、整改期限、整改进度、验收销号、挂牌督办级别等。
4. **清零方案编制**。重大事故隐患动态清零工作方案应含：指导思想与目标、组织机构（主要负责人任组长）、隐患现状与成因分析、分类施策（立行立改/限期整改/停产整改）、整改清单（一隐患一档案）、保障措施（资金/物资/技术/人员）、销号验收程序、长效防范。
5. **八条硬措施对标**。依据《关于防范遏制矿山领域重特大生产安全事故的硬措施》（安委〔2024〕1号）及矿安〔2025〕13号持续强力推进硬落实通知，逐条对标自查。

**重大事故隐患治理方案**：使用 `scripts/gen_major_hazard_control_plan.py` 生成（封面+会审+前言+一~九+验收表+依据附录；前言引全 16号令/88号+41号/116号/77号，含治理后评估、监管复查销号、挂牌督办警示牌、排除前撤人停产等强制项）。空白模板见 `assets/major-hazard-control-plan-template.docx`。

**上报属地监管部门的报告**：依据安监总局16号令第十四条（重大隐患应及时报告，报告内容须含隐患现状及产生原因、危害程度和整改难易程度分析、治理方案），使用 `scripts/gen_major_hazard_report.py` 生成公文格式报告（红头+文号+标题+主送+矿山基本情况/隐患基本情况/治理计划表/闭环管理承诺+落款+抄送印发；字体：标题方正小标宋_GBK、正文方正仿宋_GBK 16pt、一级黑体、二级楷体_GB2312）。文号序号、签发人、报告日期、抄送为每次填报项。

**责令限期整改指令书·整改完成情况及申请复查验收的请示（上行文）**：收到属地应急管理局《责令限期整改指令书》后，按期完成整改、申请复查时使用。文种为**请示**（批件，一文一事，不得夹带请示事项之外内容；结语用"特此申请！"对齐本矿已用范本某司发〔2026〕19号，非教科书"妥否请批示"）。使用 `scripts/gen_rectify_reinspection_request.py` 生成（红头+文号（红字待填）+签发人（红字待填）+三行标题+主送+引言(检查日期/指令书文号)+一、整改完成情况(逐条对应指令1~N)+二、佐证材料+三、申请复查验收+特此申请！+附件+落款+抄送印发；字体同上）。指令书6项问题、整改完成日期、申请日期、牵头人、调校合格证编号为每次填报项。正文内指令书文号（X）应急责改〔2026〕（矿山）XX号 为固定引用（黑字），仅真·待填字段用 «» 标记渲染红字。

详细判定要点与动态清零工作流程参见 `references/major-hazard-criteria.md`。

## 工作流 D：复工复产安全管理

编制复工复产方案与开展复工安全检查时，执行以下步骤。

1. **复工前风险辨识**。覆盖全系统，重点辨识停产期间变化：顶板稳定性、积水情况、通风系统、提升运输设备、供电系统、爆破器材、边坡/挡墙。参照 `assets/risk-top10-template.md` 复工复产版编制复工风险 TOP10。
2. **复工条件确认**。依据《金属非金属矿山安全规程》及地方要求，逐项确认：主要负责人/技术负责人/安全员到岗、特种作业人员持证、设备检测试验合格、通风排水正常、隐患整改闭环、培训交底完成。
3. **复工方案内容**。含复工范围与时间、组织机构、风险辨识与管控措施、隐患排查与整改、人员培训、设备设施检查试运行、应急保障、复工验收程序。
4. **复工验收**。由企业自验后报属地监管部门，验收合格方可恢复生产；未经验收或验收不合格不得复工。

## 工作流 E：法规标准查询与合规检查

> ⚠️ 涉及查文件 / 读标准 / 引法规前，**必须先读 `references/anti-error-guide.md`**（防检索误判——中文路径 Glob 递归失效；防解读张冠李戴、以偏概全）。

查询法规、建设法规库、开展合规自查时，执行以下步骤。

1. **法规库建设**。参照 `references/regulation-library.md` 的目录结构方案建库：按效力层级主分类（法律→行政法规→规章→地方性法规规章→规范性文件→标准），规范性文件按发布主体层级（国家级/省市级/县级/部门级）细分，标准按代号（AQ/KA/GB/YJ-T/DB/团标）专夹。用 `scripts/init_regulation_library.py` 一键生成目录骨架。
2. **法规索引台账**。用 `assets/regulation-index-template.xlsx` 建立全库总索引，字段含效力层级、分类目录、文号、发布机关、发布日期、标题、关键字、适用对象、状态（现行/已被替代/废止）、专题归属等。
3. **法规查询**。核心法规速查参见 `references/law-key-catalog.md`，按专题（重大事故隐患、八条硬措施、三同时、汛期、动火、顶板、隐蔽致灾普查、培训特种作业、费用提取、安责险、反三违、采掘施工队伍）归类。
4. **合规自查**。对照适用法规逐条自查，形成合规自查表；发现不合规项录入隐患数据库按四机制闭环治理。
5. **追新与查废止**。每周关注国家矿山安全监察局、应急管理部、省市应急管理局官网；每年至少一次比对国务院政策文件库废止公告，废止文件加后缀迁入 `_历史版本/`。

## 工作流 F：安全管理体系建设

编制安全生产责任制、规章制度、操作规程、台账表格目录时，参照《非煤地下矿山工作指南》目录体系：

- **安全生产责任制目录**：覆盖主要负责人、分管负责人、各职能部门、各岗位人员，做到"一岗一责"。
- **安全生产管理规章制度目录**：含目标职责、制度化管理、教育培训、现场管理、安全风险管控及隐患排查治理、应急管理、事故管理、持续改进等。
- **台账表格目录**：含排查计划、检查记录、整改督办、验收销号、举报奖励、培训、应急演练、设备检测等台账。

## 模块总索引（44 编号位 · 43 已实现 · 按 GB/T 33000 要素 + 矿山专项）

> 本技能逐模块提供 `references/` 工作要点 + `assets/` 模板 + `scripts/` 生成脚本。P0 已纳入，P1/P2 按批次补充（文件名已规划，状态见末列）。
> 注：41–44 号（矿井测风、涌水量测定、巷道检查、反风试验）为 v1.0.6 补齐登记的既有脚本，其表单结构与判定指标内置于脚本本身，暂不单列 reference/asset。

| 编号 | 模块 | 优先级 | reference | asset | script | 状态 |
|---|---|---|---|---|---|---|
| 1 | 安全生产目标与指标分解 | P2 | references/safety-objectives.md | assets/safety-objectives-template.md | scripts/gen_safety_objectives.py | ✅ |
| 2 | 安全管理机构与人员配备 | P1 | references/org-staffing.md | assets/org-staffing-template.md | scripts/gen_org_staffing.py | ✅ |
| 3 | 全员安全生产责任制 | P0 | references/accountability-system.md | assets/accountability-template.md | scripts/gen_accountability.py | ✅ |
| 4 | 安全生产费用提取与使用 | P0 | references/safety-production-cost.md | assets/safety-production-cost-template.md | scripts/gen_safety_cost.py | ✅ |
| 5 | 安全文化建设 | P2 | references/safety-culture.md | assets/safety-culture-template.md | scripts/gen_safety_culture.py | ✅ |
| 6 | 法规标准识别与管理 | — | references/regulation-library.md | (见 E) | scripts/init_regulation_library.py | ✅ 已覆盖 |
| 7 | 安全生产管理制度体系 | P1 | references/management-systems.md | assets/management-systems-template.md | scripts/gen_management_systems.py | ✅ |
| 8 | 岗位安全操作规程 | P1 | references/operating-procedures.md | assets/operating-procedures-template.md | scripts/gen_procedures.py | ✅ |
| 9 | 文档与记录管理 | P2 | references/document-records.md | assets/document-records-template.md | scripts/gen_doc_records.py | ✅ |
| 10 | 安全教育培训 | P0 | references/safety-training.md | assets/safety-training-template.md | scripts/gen_safety_training.py | ✅ |
| 11 | 特种作业人员管理 | P0 | references/special-work-management.md | assets/special-work-template.md | scripts/gen_special_work.py | ✅ |
| 12 | 资质持证（主要负责人/安管/技术） | P1 | references/qualification.md | assets/qualification-template.md | scripts/gen_qualification.py | ✅ |
| 13 | 岗位风险管控明责卡 | P1 | references/mingze-card.md | assets/mingze-card-template.md | scripts/gen_mingze_card.py | ✅ |
| 14 | 设备设施检测检验 | P1 | references/equipment-inspection.md | assets/equipment-inspection-template.md | scripts/gen_equipment_inspection.py | ✅ |
| 15 | 危险作业许可 | P0 | references/hazardous-work-permit.md | assets/work-permit-template.md | scripts/gen_work_permits.py | ✅ |
| 16 | 相关方/外包队伍管理（含矿安〔2026〕86号专项检查） | P0 | references/outsourcing-management.md | assets/outsourcing-template.md | scripts/gen_outsourcing.py、gen_outsourcing_inspection.py | ✅ |
| 17 | 职业卫生与职业健康 | P0 | references/occupational-health.md | assets/occupational-health-template.md | scripts/gen_occupational_health.py | ✅ |
| 18 | 安全警示标志管理 | P2 | references/warning-signs.md | assets/warning-signs-template.md | scripts/gen_warning_signs.py | ✅ |
| 19 | 安全避险"六大系统" | P1 | references/six-systems.md | assets/six-systems-template.md | scripts/gen_six_systems.py | ✅ |
| 20 | 领导下井带班 | P1 | references/leadership-onboard.md | assets/leadership-onboard-template.md | scripts/gen_leadership_onboard.py | ✅ |
| 21 | 风险分级管控 | — | references/risk-grading-sijizhi.md | assets/risk-top10-template.md | scripts/gen_sijizhi_forms.py / gen_sijizhi_ledgers.py | ✅ 已覆盖(A) |
| 22 | 隐患排查治理四机制 | — | references/risk-grading-sijizhi.md | (见 B) | scripts/gen_sijizhi_forms.py / gen_sijizhi_ledgers.py | ✅ 已覆盖(B) |
| 23 | 重大事故隐患动态清零 | — | references/major-hazard-criteria.md | assets/major-hazard-ledger-fields.md | (见 C) | ✅ 已覆盖(C) |
| 24 | 隐蔽致灾因素普查 | P0 | references/hidden-hazard-survey.md | assets/hidden-hazard-template.md | scripts/gen_hidden_hazard.py | ✅ |
| 25 | 安全生产责任保险 | P1 | references/liability-insurance.md | assets/liability-insurance-template.md | scripts/gen_liability_insurance.py | ✅ |
| 26 | 应急预案体系 | P0 | references/emergency-plan.md | assets/emergency-plan-template.md | scripts/gen_emergency_plan.py | ✅ |
| 27 | 应急处置卡 | P0 | references/response-card.md | assets/response-card-template.md | scripts/gen_response_card.py | ✅ |
| 28 | 应急演练与评估 | P0 | references/emergency-drill.md | assets/emergency-drill-template.md | scripts/gen_drill.py | ✅ |
| 29 | 事故报告与调查处理 | P1 | references/accident-investigation.md | assets/accident-investigation-template.md | scripts/gen_accident_investigation.py | ✅ |
| 30 | 事故警示教育（制度/检查清单/三本台账） | P0 | — | — | scripts/gen_accident_warning_education.py | ✅ |
| 31 | 安全生产标准化建设与自评 | P1 | references/standardization-selfassess.md（法条定位、政策暂停/重启状态、依据链、十大要素、落地六步、自评清单、常见坑） | — | — | ✅ |
| 32 | 绩效评定与持续改进 | P2 | references/performance.md | assets/performance-template.md | scripts/gen_performance.py | ✅ |
| 33 | 复工复产安全管理 | — | (见 D) | assets/risk-top10-template.md | (见 D) | ✅ 已覆盖(D) |
| 34 | 建设项目"三同时" | P1 | references/three-simultaneities.md | assets/three-simultaneities-template.md | scripts/gen_three_simultaneities.py | ✅ |
| 35 | 汛期/防汛安全 | P0 | references/flood-control.md | assets/flood-control-template.md | scripts/gen_flood.py | ✅ |
| 36 | 反"三违" | P1 | references/three-violations.md | assets/three-violations-template.md | scripts/gen_three_violations.py | ✅ |
| 37 | 顶板管理 | P1 | references/roof-management.md | assets/roof-management-template.md | scripts/gen_roof_management.py | ✅ |
| 38 | 尾矿库专项 | P2 | references/tailings.md | assets/tailings-template.md | scripts/gen_tailings.py | ✅ |
| 39 | 露天矿山专项 | P2 | references/surface-mine.md | assets/surface-mine-template.md | scripts/gen_surface_mine.py | ✅ |
| 40 | 智能化/重大灾害风险防控 | P2 | references/intelligent-safety.md | assets/intelligent-safety-template.md | scripts/gen_intelligent_safety.py | ✅ |
| 41 | 矿井测风与通风管理 | P1 | references/ventilation.md | —（模板见脚本内置字段） | scripts/gen_ventilation.py | ✅ |
| 42 | 矿井涌水量测定 | P1 | references/water-inflow.md | —（模板见脚本内置字段） | scripts/gen_water_inflow.py | ✅ |
| 43 | 巷道检查（支护/变形/断面） | P1 | references/roadway-inspection.md | —（模板见脚本内置字段） | scripts/gen_roadway_inspection.py | ✅ |
| 44 | 反风试验（方案/记录/报告） | P0 | references/reverse-ventilation-test.md | —（模板见脚本内置字段） | scripts/gen_reverse_ventilation_test.py | ✅ |

## 资源清单

### references/（工作要点，按需加载）

| 文件 | 内容 | 何时加载 |
|---|---|---|
| `anti-error-guide.md` | 标准检索与解读防错指南（中文路径递归失效陷阱、防张冠李戴/以偏概全、法规时效性核对） | ⚠️ 凡查文件 / 读标准 / 引法规前**必读** |
| `regulation-library.md` | 法规库目录结构方案、分类判定规则、命名规范、索引台账字段设计 | 建库、整理法规、命名归类时 |
| `major-hazard-criteria.md` | 重大事故隐患判定标准要点（88号+41号补充）、动态清零工作流程（116号）、八条硬措施对标 | 判定隐患、编制清零方案时 |
| `risk-grading-sijizhi.md` | 风险分级管控方法、四机制（自查自改/治理督办/报告奖励/调查处理）详解、台账表单字段 | 编制风险清单、四机制表单台账时 |
| `daily-weekly-monthly.md` | 日周月隐患排查治理工作要点（班组日查/工区周查/矿级月查） | 编制排查计划、日周月台账时 |
| `law-key-catalog.md` | 核心法规速查目录，按专题归类索引71份现行文件 | 查法规依据、合规自查时 |
| `safety-production-cost.md` | 安全生产费用提取标准、计提计算、使用范围（财资〔2022〕136号） | 编制安措费计划、核算计提时 |
| `outsourcing-management.md` | 采掘施工队伍（外包）管理要求、资质审查、协议、现场管理、承包单位数量红线、爆破作业专项外包禁令、采掘队伍规范化时限（中办国办意见、62号令、矿安〔2021〕55号、矿安〔2022〕4号、矿安〔2026〕78号、矿安〔2026〕86号） | 审核外包队伍、签订协议时 |
| `occupational-health.md` | 职业卫生与职业健康管理要点、危害因素检测、监护档案 | 职业卫生管理、危害检测时 |
| `accountability-system.md` | 全员安全生产责任制编制要点（矿安〔2026〕77号） | 编制责任制、明确责任时 |
| `special-work-management.md` | 特种作业人员管理（应急〔2026〕45号、19号令） | 特种作业台账、复审预警时 |
| `hazardous-work-permit.md` | 危险作业许可管理（动火/受限/高处/临时用电/爆破，矿安〔2023〕149号） | 办理作业票、审批时 |
| `hidden-hazard-survey.md` | 隐蔽致灾因素普查对象、方法、成果管控（矿安综函〔2024〕259号） | 开展普查、编制清单时 |
| `safety-training.md` | 三级安全教育、学时、档案（安监总局3号令） | 编制培训计划、建档时 |
| `emergency-plan.md` | 三级预案体系、专项预案、编制备案（应急部2号令、GB/T 29639） | 编制/修订预案时 |
| `response-card.md` | 应急处置卡编制（YJ/T 32-2025） | 编制岗位处置卡时 |
| `emergency-drill.md` | 应急演练分类、流程、评估（AQ/T 9007/9009） | 演练计划、评估时 |
| `flood-control.md` | 汛期防汛责任、排查、应急（矿安〔2024〕75、〔2026〕67、渝应急发〔2024〕79） | 汛期排查、值守时 |
| `org-staffing.md` | 安全管理机构与人员配备（安委会/机构/注安师，安全生产法、GB 16423、矿安渝〔2023〕15号） | 设机构、配人员时 |
| `management-systems.md` | 安全生产管理制度体系（GB/T 33000 八要素、核心制度清单） | 建制度目录、编制度时 |
| `operating-procedures.md` | 岗位安全操作规程（各工种风险与规程要点，GB 16423） | 编操作规程时 |
| `qualification.md` | 资质持证（主要负责人/安管/技术，矿安渝〔2023〕15号 能力评估） | 建持证台账、能力评估时 |
| `mingze-card.md` | 岗位风险管控明责卡（矿安渝〔2023〕54/31号） | 编明责卡、落岗位责任时 |
| `equipment-inspection.md` | 设备设施检测检验与维护（GB 16423、检测周期） | 排检测计划、建设备台账时 |
| `six-systems.md` | 安全避险"六大系统"（监测/定位/避险/压风/供水/通信） | 建/维六大系统时 |
| `leadership-onboard.md` | 领导下井带班（安监总局34号令） | 排带班计划、填记录时 |
| `liability-insurance.md` | 安全生产责任保险（应急〔2025〕27号、AQ 9010.4） | 投保、建台账时 |
| `accident-investigation.md` | 事故报告与调查处理（国务院493号令、四不放过） | 事故报告、调查时 |
| `three-simultaneities.md` | 建设项目"三同时"（36号令管程序＋75号令管安全设施范围） | 建设项目安全设施流程时 |
| `three-violations.md` | 反"三违"（矿安〔2026〕63号） | 建反三违机制、查纠时 |
| `roof-management.md` | 顶板管理（矿安〔2026〕65号、渝应急发〔2025〕42号） | 顶板隐患排查、支护时 |
| `safety-objectives.md` | 安全生产目标与指标分解（GB/T 33000 目标职责要素） | 定目标、分解指标、考核时 |
| `safety-culture.md` | 安全文化建设（矿安〔2025〕66号 指导意见） | 策划安全文化活动时 |
| `document-records.md` | 文档与记录管理（格式统一、编号、保存期限） | 建台账目录、归档时 |
| `warning-signs.md` | 安全警示标志管理（GB 2894、GB 14161） | 设置、维护警示标志时 |
| `standardization-selfassess.md` | 安全生产标准化建设与自评（法条定位、2025-08 定级暂停/2026 稳妥重启、依据链与废止件预警、GB/T 33000-2025 十大要素、千分制评分构成、落地六步、自评清单、常见坑） | 建设标准化体系、自评、准备评审、回答"标准化如何开展"时 |
| `performance.md` | 绩效评定与持续改进（GB/T 33000 持续改进要素） | 年度绩效评定、改进时 |
| `tailings.md` | 尾矿库专项（GB 39496、安监总局38号令、头顶库） | 尾矿库安全管理、排查时 |
| `surface-mine.md` | 露天矿山专项（边坡/爆破/运输，GB 16423 露天部分） | 露天矿山专项管理时 |
| `intelligent-safety.md` | 智能化与重大灾害风险防控（矿安〔2022〕128号） | 智能化建设规划时 |
| `ventilation.md` | 矿井测风与通风管理（GB 16423-2020 第6章、KA 30-2026、AQ 2054-2016） | 测风计划、通风系统分析、风量核查时 |
| `water-inflow.md` | 矿井涌水量测定与防治水（GB 16423-2020 第6章、GB/T 12719-2021、矿安〔2024〕75号） | 测水点布置、涌水记录、异常处置、汛期备战时 |
| `roadway-inspection.md` | 巷道检查（GB 16423-2020、矿安〔2026〕65号、渝应急发〔2025〕42号） | 顶板/支护/断面检查、隐患排查时 |
| `reverse-ventilation-test.md` | 反风试验（KA 30-2026 第 4.1.15 / 4.5.4.5 条） | 编制反风试验方案/记录/报告、年度反风试验时 |

### assets/（模板，直接用于输出）

| 文件 | 用途 |
|---|---|
| `risk-top10-template.md` | 风险点 TOP10 编制模板（验收评价报告版 + 复工复产版 + 报送字段说明） |
| `major-hazard-ledger-fields.md` | 重大事故隐患数据库台账字段说明 |
| `regulation-index-template.xlsx` | 法规索引台账空白模板 |
| `safety-production-cost-template.md` | 安全生产费用提取与使用模板（计提计算表 + 使用范围台账） |
| `outsourcing-template.md` | 采掘施工队伍（外包）管理模板（资质审查/协议/现场管理） |
| `occupational-health-template.md` | 职业卫生管理模板（危害因素/监护档案/设施） |
| `accountability-template.md` | 全员安全生产责任制模板（岗位责任清单） |
| `special-work-template.md` | 特种作业人员管理模板（台账字段） |
| `work-permit-template.md` | 危险作业许可票模板（动火/受限/高处/临时用电/爆破） |
| `hidden-hazard-template.md` | 隐蔽致灾因素普查清单模板 |
| `safety-training-template.md` | 安全教育培训模板（计划/三级卡/档案） |
| `emergency-plan-template.md` | 应急预案体系模板（清单/综合目录/现场方案） |
| `response-card-template.md` | 应急处置卡模板（单卡字段） |
| `emergency-drill-template.md` | 应急演练模板（计划/记录/评估） |
| `flood-control-template.md` | 汛期防汛管理模板（排查/物资/值班） |
| `org-staffing-template.md` | 安全管理机构与人员配备模板 |
| `management-systems-template.md` | 安全生产管理制度目录模板（八要素分类） |
| `operating-procedures-template.md` | 岗位安全操作规程目录模板 |
| `qualification-template.md` | 资质持证管理模板（持证类别速查） |
| `mingze-card-template.md` | 岗位风险管控明责卡模板（与 TOP10 对应） |
| `equipment-inspection-template.md` | 设备设施检测检验模板（周期速查） |
| `six-systems-template.md` | 安全避险"六大系统"建设台账模板 |
| `leadership-onboard-template.md` | 领导下井带班模板（月度计划 + 记录） |
| `liability-insurance-template.md` | 安全生产责任险投保模板 |
| `accident-investigation-template.md` | 事故报告与调查处理模板（四不放过） |
| `three-simultaneities-template.md` | 建设项目"三同时"流程与资料清单模板 |
| `three-violations-template.md` | 反"三违"排查与处理模板 |
| `roof-management-template.md` | 顶板管理隐患排查模板 |
| `safety-objectives-template.md` | 安全生产目标与指标分解模板 |
| `safety-culture-template.md` | 安全文化建设活动计划模板 |
| `document-records-template.md` | 文档与记录管理台账目录模板 |
| `warning-signs-template.md` | 安全警示标志设置台账模板 |
| `performance-template.md` | 绩效评定与持续改进模板 |
| `tailings-template.md` | 尾矿库专项台账模板（排查重点速查） |
| `surface-mine-template.md` | 露天矿山专项台账模板（管理重点速查） |
| `intelligent-safety-template.md` | 智能化/重大灾害风险防控建设台账模板 |
| `hazard-control-plan-template.docx` | 一般隐患治理方案固定模板（去企业化，红色〔〕占位，九章节覆盖"五落实"） |

### scripts/（生成脚本，可直接执行）

| 文件 | 功能 | 用法 |
|---|---|---|
| `init_regulation_library.py` | 生成法规库目录骨架（空目录，不动现有文件） | `python init_regulation_library.py [目标根目录]` |
| `gen_sijizhi_forms.py` | 生成四机制配套表单包（Word，7类表单） | `python gen_sijizhi_forms.py <矿名> [输出目录]` |
| `gen_sijizhi_ledgers.py` | 生成四机制配套台账（Excel，5个sheet含统计看板） | `python gen_sijizhi_ledgers.py <矿名> [输出目录]` |
| `gen_safety_cost.py` | 生成安措费用提取与使用台账（Excel，含计提计算） | `python gen_safety_cost.py <矿名> [输出目录]` |
| `gen_outsourcing.py` | 生成外包队伍管理台账（Excel） | `python gen_outsourcing.py <矿名> [输出目录]` |
| `gen_outsourcing_inspection.py` | 生成外包工程专项检查自查全套资料：20 sheet 表单包（对照表/五定清单/附件2统计表/19类台账）+ 自查工作方案 docx + 安全生产管理协议范本 docx + 自查报告模板 docx | `python gen_outsourcing_inspection.py <矿名> [公司名] [输出目录]` |
| `gen_occupational_health.py` | 生成职业卫生管理台账（Excel） | `python gen_occupational_health.py <矿名> [输出目录]` |
| `gen_accountability.py` | 生成全员安全生产责任制台账（Excel） | `python gen_accountability.py <矿名> [输出目录]` |
| `gen_special_work.py` | 生成特种作业人员台账（Excel） | `python gen_special_work.py <矿名> [输出目录]` |
| `gen_work_permits.py` | 生成危险作业许可票模板包（Excel，5类票证） | `python gen_work_permits.py <矿名> [输出目录]` |
| `gen_hidden_hazard.py` | 生成隐蔽致灾因素普查清单（Excel） | `python gen_hidden_hazard.py <矿名> [输出目录]` |
| `gen_safety_training.py` | 生成安全教育培训台账包（Excel，4表） | `python gen_safety_training.py <矿名> [输出目录]` |
| `gen_emergency_plan.py` | 生成应急预案体系框架（Word） | `python gen_emergency_plan.py <矿名> [输出目录]` |
| `gen_response_card.py` | 生成岗位应急处置卡（Word，6岗位） | `python gen_response_card.py <矿名> [输出目录]` |
| `gen_drill.py` | 生成应急演练台账包（Excel，3表） | `python gen_drill.py <矿名> [输出目录]` |
| `gen_flood.py` | 生成汛期防汛管理台账包（Excel，3表） | `python gen_flood.py <矿名> [输出目录]` |
| `gen_org_staffing.py` | 生成安全管理机构与人员配备台账（Excel） | `python gen_org_staffing.py <矿名> [输出目录]` |
| `gen_management_systems.py` | 生成安全生产管理制度目录（Excel） | `python gen_management_systems.py <矿名> [输出目录]` |
| `gen_procedures.py` | 生成岗位安全操作规程目录（Excel） | `python gen_procedures.py <矿名> [输出目录]` |
| `gen_qualification.py` | 生成资质持证人员台账（Excel） | `python gen_qualification.py <矿名> [输出目录]` |
| `gen_mingze_card.py` | 生成岗位风险管控明责卡台账（Excel） | `python gen_mingze_card.py <矿名> [输出目录]` |
| `gen_equipment_inspection.py` | 生成设备设施检测检验台账（Excel） | `python gen_equipment_inspection.py <矿名> [输出目录]` |
| `gen_six_systems.py` | 生成安全避险"六大系统"台账（Excel） | `python gen_six_systems.py <矿名> [输出目录]` |
| `gen_leadership_onboard.py` | 生成领导下井带班台账（Excel，2表） | `python gen_leadership_onboard.py <矿名> [输出目录]` |
| `gen_liability_insurance.py` | 生成安全生产责任险投保台账（Excel） | `python gen_liability_insurance.py <矿名> [输出目录]` |
| `gen_accident_investigation.py` | 生成事故报告与调查处理台账（Excel） | `python gen_accident_investigation.py <矿名> [输出目录]` |
| `gen_three_simultaneities.py` | 生成"三同时"流程与资料清单（Excel） | `python gen_three_simultaneities.py <矿名> [输出目录]` |
| `gen_three_violations.py` | 生成反"三违"排查与处理台账（Excel） | `python gen_three_violations.py <矿名> [输出目录]` |
| `gen_roof_management.py` | 生成顶板管理隐患排查台账（Excel） | `python gen_roof_management.py <矿名> [输出目录]` |
| `gen_safety_objectives.py` | 生成安全生产目标与指标分解表（Excel） | `python gen_safety_objectives.py <矿名> [输出目录]` |
| `gen_safety_culture.py` | 生成安全文化建设活动计划（Excel） | `python gen_safety_culture.py <矿名> [输出目录]` |
| `gen_doc_records.py` | 生成文档与记录管理台账目录（Excel） | `python gen_doc_records.py <矿名> [输出目录]` |
| `gen_warning_signs.py` | 生成安全警示标志设置台账（Excel） | `python gen_warning_signs.py <矿名> [输出目录]` |
| `gen_performance.py` | 生成绩效评定与持续改进台账（Excel） | `python gen_performance.py <矿名> [输出目录]` |
| `gen_tailings.py` | 生成尾矿库安全管理台账（Excel） | `python gen_tailings.py <矿名> [输出目录]` |
| `gen_surface_mine.py` | 生成露天矿山专项安全管理台账（Excel） | `python gen_surface_mine.py <矿名> [输出目录]` |
| `gen_intelligent_safety.py` | 生成智能化/重大灾害风险防控台账（Excel） | `python gen_intelligent_safety.py <矿名> [输出目录]` |
| `gen_ventilation.py` | 生成矿井测风工作包（Excel，测风记录/报表/测风点台账/通风系统分析/测风说明） | `python gen_ventilation.py <矿名> [输出目录]` |
| `gen_water_inflow.py` | 生成矿井涌水量测定记录包（Excel，测定记录/趋势分析/测水点台账） | `python gen_water_inflow.py <矿名> [输出目录]` |
| `gen_roadway_inspection.py` | 生成巷道检查记录表（Excel，预填典型巷道检查点） | `python gen_roadway_inspection.py <矿名> [输出目录]` |
| `gen_reverse_ventilation_test.py` | 生成反风试验三件套（方案 docx + 记录表 xlsx + 报告 docx） | `python gen_reverse_ventilation_test.py <矿名> [输出目录]` |
| `gen_hazard_control_plan.py` | 生成一般隐患治理方案模板（Word，九章节含"五落实"，支持变量 JSON 填充） | `python gen_hazard_control_plan.py <矿名> [--out 目录] [--vars 变量.json] [--asset]` |
| `gen_accident_warning_education.py` | 生成《事故警示教育管理制度》（Word，九章二十五条，公文格式）+《事故警示教育工作检查清单》（Excel，6 sheet：35项检查清单 / 外部事故台账 / 本矿历史事故台账 / 警示教育日记录 / 签到表 / 对照排查整改闭环表） | `python gen_accident_warning_education.py [矿名] [公司名] [输出目录]` |

**执行环境**：脚本依赖 `python-docx`（Word）与 `openpyxl`（Excel），在隔离 venv 中安装：`pip install python-docx openpyxl`。脚本可被直接执行生成空白模板，也可被读取后按需修改（如调整表单字段、增加 sheet）。

## 关键法规依据速查

| 专题 | 核心依据文号 | 简称 |
|---|---|---|
| 重大事故隐患判定 | 矿安〔2022〕88号 + 矿安〔2024〕41号 | 判定标准 + 补充情形 |
| 重大隐患动态清零 | 矿安〔2024〕116号 | 动态清零通知 |
| 八条硬措施 | 安委〔2024〕1号 + 矿安〔2025〕13号 | 硬措施 + 硬落实通知 |
| 风险分级监管 | 矿安〔2023〕1号 | 风险分级监管办法 |
| 防范六十条 | 矿安〔2023〕124号 | 六十条措施 |
| 三同时 | 安监总局36号令（2015年77号令修正）＋75号令《安全设施目录（试行）》 | 三同时监管办法＋安全设施目录 |
| 动火作业 | 矿安〔2023〕149号 | 动火作业管理规定 |
| 顶板管理（重庆） | 渝应急发〔2025〕42号 | 顶板管理工作指南 |
| 矿井通风（测风/反风） | KA 30-2026（2026-03-01 实施，代替 AQ 2013-2008 系列） | 通风技术规范 |
| 隐蔽致灾普查 | 矿安综函〔2024〕259号 + 矿安综〔2025〕18号 | 普查通知 |
| 反三违 | 矿安〔2026〕63号 | 反三违通知 |
| 防汛 | 矿安〔2026〕67号 | 防汛通知 |
| 安全生产费用 | 财资〔2022〕136号 | 费用提取使用办法 |
| 安责险 | 应急〔2025〕27号 + AQ 9010.4 | 安责险办法 + 矿山服务规范 |
| 特种作业 | 应急〔2026〕45号 + 应急管理部19号令 | 特种作业目录 + 培训考核规定 |
| 采掘施工队伍 | 矿安〔2026〕78号 | 采掘施工队伍意见 |
| 安全生产标准化 | 安全生产法第21条(一) + 安监总厅管一〔2011〕177号（评分办法）+ GB/T 33000-2025（十大要素） | ⚠️ 定级评定 2025-07 起暂停，2026-01 拟稳妥重启，申报前须核实属地受理状态 |
| 事故警示教育 | 矿安〔2024〕67号（矿山专项主依据：一般事故即触发、3个月内、应当设立警示教育日、较大及以上须制作警示片、纳入日常检查）+ 安委办〔2026〕8号（上位通用机制：调查报告公开后30日内、六类人员覆盖、增加风腐问题/政绩观偏差/谎报瞒报/干预事故认定内容） | 警示教育通知 + 警示教育机制意见 |
| 安全生产法 | 主席令88号（2021修正） | 安全生产法 |
| 矿产资源法 | 20250701施行 | 矿产资源法 |

> 完整法规清单与文件路径索引参见 `references/law-key-catalog.md`。法规状态以最新发布为准，使用前应核对是否被替代或废止。

## 使用约定

- **去企业化**：模板与脚本默认不含具体企业信息，使用时由用户填入矿名、县乡村地址、责任人等。
- **现行有效**：引用法规时注明文号与简称，标注"现行有效"状态；若发现被替代，及时更新 references 与速查表。
- **地方差异**：本技能以国家级法规为主，地方性要求以重庆（矿安渝/渝应急发/渝安办）为主要参考；其他省市使用时需补充本地规范性文件。
- **闭环留痕**：所有隐患治理做到"发现即记录、整改即督办、销号即验收"，台账与表单数据一致、可追溯。
