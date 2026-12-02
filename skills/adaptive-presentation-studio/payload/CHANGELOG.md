# Changelog

## 2.5.0（包版本 1.0.30）

- 逐页内容按资料、章节和表格组织，支持按用户指定的一页版及重点编排。要求文件与业务证据分开处理。
- 完整模式可直接读取已编辑的逐页稿。文件原文、真实标题、讲者备注和来源进入生成流程。
- 默认采用深蓝封面与浅色内容版式，按实际内容分别排布原生图表、原生表格、对照、行动清单和原图。
- 加入正文与表格适配检查，校验原生图表、表头、行数及图片是否进入成品。自动布局恢复保留原始内容。
- 内置风格可由样式合同独立运行，参考缩略图作为可选素材。


## 2.4.0 - 2026-10-01

本版按用户提供的《故障报告_可编辑PPT_84页_满分版》和《精益标杆赛报告_完善美化版（内容优化版）V8_全篇风格统一版》重置无指定风格时的默认视觉，并保留旧版风格入口。

- **新增默认风格 `wspm-dual-report`（双报告蓝色科技风）**：融合故障报告的深蓝工业霓虹、蓝金线框、设备/图表图标和深色视觉特写，以及精益标杆赛报告的蓝白正文、证据卡片、表格、原生图表与可编辑信息层级。
- 新增 `assets/reference_templates/wspm_dual_report/` 风格合同与 6 张压缩参考图；图片仅作风格/构图参考，不复制原报告业务文字、数字、人物或企业标识。
- `style_engine.DEFAULT_STYLE_ID`、各入口脚本默认 `--style`、框架参考规则、`build_deck.THEMES`、图片风格合同和校验白名单全部切换到新默认；`keynote-gold-navy`、`blue-icon-dashboard`、`architecture-blueprint-reference` 继续显式可选。
- 图标仍由 `icon_library.py` 以 PowerPoint 原生 AutoShape 绘制；数据仍由 `chart_builder.py` 生成 PowerPoint 原生可编辑图表；正文页继续遵循内容区避让页脚带和长标题自适应规则。
- 版本号更新为 2.4.0（包版本 1.0.28）。

## 2.3.0 - 2026-09-26

本版把用户提供的 Apple Keynote 模板（`1_副本.key`）**融合**为技能默认模板；2.2 的四项要求（默认图片风格、配图能力、数据可视化、图文混排）全部保持不变并继续生效。

- **新增默认风格「深蓝鎏金风」（`keynote-gold-navy`）**：`assets/reference_templates/keynote_gold_navy/` 内含 `template_style.json`、`reference_montage.jpg`（六格总览）、`cover_reference.jpg`（深色封面原件）、`page_master_light.png`（浅色内容母版原件）、`page_slogan_dark.png`、`page_light_sky.png`。`style_engine.DEFAULT_STYLE_ID`、`choose_style()`、`style_profile()` 与各脚本 `--style` 默认值全部改指该风格。
- **模板逆向提取**：`.key` 是 ZIP（`Index/*.iwa` 为 snappy 压缩的 protobuf）。本次从零实现了 IWA 读取（varint 帧 + raw Snappy 解块 + 容错 protobuf 遍历），解出 45 个 `Index/*.iwa`（79,419 B），提取字体 `Microsoft YaHei` / `Noto Sans CJK SC` / `Helvetica` / `Calibri` / `ArialMT`，并按语义区域采样得到封面调色板（近黑深蓝 `020C1E`、蓝色辉光 `112D76`、鎏金 `FEF39A` / `C39A1E`）与内容母版实测色（蓝色双线 `326DC0`、页脚带渐变 `F7F7FE→CEDCFA→99C1EF`）。
- **新增 `scripts/keynote_reader.py`：把本次一次性逆向固化为可复用工具**。原 `template_style.py` 只能读 `.pptx`，`.key` 无法提取，本工具补上这条路径且**无需安装 Keynote**。公开 API：`read_varint` / `snappy_raw_decompress` / `iwa_chunks` / `walk_protobuf` / `extract_strings` / `extract_colors` / `quantize` / `sample_regions` / `mean_luma` / `near_white_share` / `build_montage`。CLI：`--key --outdir [--min-pixels] [--keep-media]`，产出 `keynote_probe.json`、`preview.jpg`、`reference_montage.jpg`（带标签联系表，含「封面 / 章节页」「正文页母版」「正文页」）。
  - 正文页采样按**近白像素占比**选母版页而非最大页——最大浅色页往往是照片页（实测该模板最大浅色页 `white_share=0.08`，母版页 `white_share=0.92`），修正后采样底色与 `template_style.json` 中的 `FFFFFF` / `EAF2F9` 一致。
  - 字体名归一化：iWork 字体名后常紧跟 varint 长度前缀，其字节可能落在 ASCII 数字区（如 `ArialMT6`、`Noto Sans CJK SC1`），现会剥离尾部数字段。
  - 自动判定双层页面体系（dark / light 两组同时存在时给出提示），正是 `cover_style` + `page_modes` 需要编码的结构。计数键命名为 `page_mode_counts`，以免与合同的 `page_modes`（页型 → chrome 映射）混淆。
  - `package_check.py` 的 `REQUIRED_SCRIPTS` 与 `references/style-system.md` 新增「Keynote（`.key`）模板融合」小节同步登记。
- **双层页面体系落地到渲染器**：`build_deck.py` 新增 `THEMES["keynote-gold-navy"]`、`KEYNOTE_GOLD_NAVY_PALETTE`、`is_keynote_gold_navy()`；`render_architecture_reference_slide()` 对封面 / 章节页走新增的 `_render_keynote_dark_slide()`（近黑深蓝底 + 蓝色辉光 + 斜向光带 + 光斑 + 白色特粗标题 + 鎏金英文标签/短线/竖排品牌语 + 磨砂玻璃信息卡 + 章节大号鎏金序号），其余页面走新增的 `_keynote_light_board()`（纯白画布 + 深墨标题 + 蓝色双线分隔 + 蓝色渐变页脚带 + 字距拉开的页脚标语）+ 既有图标 / 图表 / KPI / 步骤 / 对比组件。
- **新增 `set_gradient()`（任意停靠点 + 透明度）与 `set_alpha()`**：python-pptx 原生 `fill.gradient()` 只支持两个停靠点且无透明度，两段渐变叠加会出现肉眼可见的硬接缝。现直接构造 `a:gradFill`，支持 N 个停靠点与逐点 alpha，封面的蓝色辉光全部用「整幅铺满 + 中段渐隐到 0」实现，**无硬边、无接缝**；`add_shape()` 同时新增 `rot`（旋转，用于斜向光带）与 `grad` 参数。
- **内容区避让页脚带**：新增 `_kb_bottom()`，深蓝鎏金风的浅色页内容底部统一上收到 `6.46"`，`render_architecture_reference_slide()` 的全部版式分支（KPI 行 / 步骤列表 / 结论页 / 对比 / 矩阵表格 / 图表 / 图片网格）与 `_arch_generic_modules()` / `_arch_flow()` 均改为按该值取高，绝不与 `6.54"` 起的页脚带重叠。
- **标题自适应**：新增 `_kb_title_fit()`，按可用宽度逐档降字号（24→13.5pt）并在必要时截断，长标题不再折行压到蓝色双线分隔；副标题改放标题行右侧（≤ 34 字，11.5→9.5pt 自适应）；深色页主标题允许最多两行并同步降号。
- **KPI 卡片高度收敛**：整页 KPI 概览的卡片高度上限设为 `3.30"` 并垂直居中，避免关键数字与标签之间出现大片空洞。
- **默认图片风格合同同步升级**：`visual_planner.DEFAULT_IMAGE_STYLE` 改为「深蓝鎏金科技插画」（`contract_version: 2`，`engine_default: dark_navy_gold_tech`），`template_style.json` 的 `image_style` 同步为深色/浅色双画布语言；`IMAGE_STYLE_CONTRACT_MISSING` 校验逻辑不变。
- **新增 `template_style.json` 扩展字段**：`cover_style`、`page_modes`、`page_chrome`，把「封面/章节页深色、正文页浅色」的映射显式写进合同；`render_hints` 新增 `cover_variant` / `content_variant` / `footer_tagline_default`（页脚与封面竖排品牌语来源，可配置，不再硬编码）。
- **兼容保留**：v2.2 的 `blue-icon-dashboard`（蓝白图标看板风）与更早的 `architecture-blueprint-reference` 继续可用，明确指定 `--style` 即切换到各自调色板与浅色画布版式；`style_engine.ALIASES` 重新整理，「蓝白图标 / 图标看板 / 架构图」等词仍指向旧风格，新默认增加「深蓝鎏金 / 鎏金 / 深蓝 / gold-navy / keynote-gold / 融合默认 / 智能引领」等别名。
- **修复装饰元素越界**：封面与页脚带的斜向光带、光斑全部收进画布（旋转光带按原始外框宽度收敛），`validate_deck.py` 的 `out_of_bounds` 归零。
- **修复图片 Prompt 中的风格自相矛盾**：`visual_planner.make_prompt()` 的 `architecture_blueprint` 分支尾部原先把 v2.2 的「严格参考蓝白图标看板视觉：浅灰/白底……不要霓虹暗黑」硬编码写死，导致新默认风格的 Prompt 同时出现「深色页画布用近黑深蓝 `#020C1E`」与「浅灰/白底……不要霓虹暗黑」两条互斥指令。现改为新增 `architecture_tail(style)` 按**当前生效风格**分支：深蓝鎏金风只补结构语法（不再重复调色板，避免与 `image_style_block()` 打架），`blue-icon-dashboard` 继续输出原有尾巴。实测默认风格 0 条冲突 Prompt，旧风格 4/4 仍走原尾巴。
- **修复 `page_modes` 合同与渲染实现漂移**：合同声明 `closing: dark-navy-gold`，但渲染器只把 `{cover, section}` 路由到深色页，两边各写一份判定。现新增 `_kb_page_mode(theme, stype)` 与 `_KB_DARK_MODES`，渲染器直接读取 `template_style.json` 的 `page_modes`（无合同时回落到内置默认），**改版式只需改数据、不必改代码**。
- **修正 `closing` 的页面模式为浅色**：深色页渲染器只输出标题/副标题/品牌语，不承载正文条目；收束页带行动清单，走深色会丢内容。模板实测的深色页只有两类（封面 + 黑金标语页，后者即模板自带的透明 PNG「求实 笃行 赋能 / Dream it possible」），并无深色收束页，因此 `closing: light-white-blue` 同时符合模板证据与内容完整性。合同新增 `page_modes_notes` 记录上述判定依据。
- 更新 `SKILL.md`、`README.md`、`QUICKSTART.md`、`assets/README.md`、`references/style-system.md`、`references/visual-generation.md`、`references/visual-qa.md`、`references/visual-routing.md`、`references/deck-spec-schema.md`、`操作说明.md`、`manifest.yaml`；`package_check.py` 新增默认模板资产必检项与 `keynote_reader.py` / `icon_library.py` / `chart_builder.py` 脚本必检项。
- 版本号更新为 2.3.0（包版本 1.0.27）。

## 2.2.0 - 2026-09-25

本版围绕四项需求：默认图片风格对齐用户参考图、补齐 PPT 配图能力分析中暴露的缺口、强制数据可视化、强制图文混排。

- **默认风格改为「蓝白图标看板风」**：新增 `assets/reference_templates/blue_icon_dashboard/`（`template_style.json` + 用户参考图原件 `reference_montage.jpg`），风格 ID `blue-icon-dashboard`，配色取自参考图（primary `0042AB`、accent `2B7CD3`、关键数字高亮 `F26A0D`）。`style_engine.DEFAULT_STYLE_ID`、`choose_style()`、`style_profile()` 与各脚本 `--style` 默认值全部改指该风格；旧 ID `architecture-blueprint-reference` 保留为兼容入口，视觉等价（保留深海军蓝配色）。
- **新增默认图片风格硬约束**：`template_style.json` 增加 `image_style` 合同；`visual_planner.py` 新增 `image_style_block()`，把「用户未指定其他风格时必须遵守蓝白图标看板插画语言」注入 `image_plan.json` 每一条 Prompt，并输出 `image_style_contract` / `default_image_style_rule`；`visual_qa.py` 新增 `IMAGE_STYLE_CONTRACT_MISSING` 检查。
- **新增 `scripts/icon_library.py`（57 个原生矢量图标 + 语义匹配）**：图标全部由 PowerPoint AutoShape 拼出，不依赖图标字体、SVG 或网络。新增 `resolve_icon()` / `icon_for_item()` / `draw_icon()` 等公开 API，以及 41 条语义规则（能耗→闪电、费用→金币、问题→警示、措施→清单、目标→靶心、人员→用户组……）。
- **图文混排成为硬约束**：语义无命中时按行号在轮换池取图标，保证同页图标不重复；徽章底色同页轮换（蓝/深蓝/青绿/橙/紫）。新增两列卡片网格 `_arch_card_grid()` 与整幅序号步骤列表，按条目数自适应版式并垂直居中；条目为奇数时最后一张卡片横跨两列，不再留空格。
- **新增 `scripts/chart_builder.py`：纯文字资料也能出图表**。原链路只有表格（xlsx/csv/tsv）能生成图表，正文里的数字序列完全丢失。现支持从 Word/PDF/Markdown/TXT 抽取数值序列生成 PowerPoint 原生可编辑图表，并做：
  - 单位一致性校验（「降幅 29.0%」不会混进「121.33 万kWh」序列）；
  - 图表类型自动判定（标签多数带时间标记→折线/面积，否则→柱状/条形）；
  - 标题由语境短句生成（「月度用电趋势（万kWh）」而非「数值变化（1月起）」）。
- **图表页要点改为数据推导**：`expand_framework._chart_facts()` 输出峰值/谷值/变化幅度/周期数；分类对比图用「最高/最低」而非「下降/上升」，避免口径错误；不再把「再解释业务含义」这类写作指令印到幻灯片上。
- **图表页与内容页预算平衡**：`framework_plan.py` 先扣减图表预算再分配章节页位；表格数据驱动的汇报优先给满图表预算，正文抽取的数据与内容页均衡；页位不足时**自动合并相邻章节成密集页**，而不是把后半份资料整段丢弃。
- **修复正文抽取缺陷**：`extract_sections()` 连续标题（文档大标题 + 首个章节标题）不再落进正文；`split_sentences()` 的项目符号剥离不再吃掉「2026 年上半年」的年份；条目标题不再出现「第一」「要点 1」这类占位文本。
- 修复 `self_test.py` 中 `visual_style_selected` 断言的白名单未包含新默认风格 ID 的问题。
- 修正包内乱码文件名 `操作说明.md`。
- 版本号更新为 2.2.0。

## 2.1.0 - 2026-08-18

- 新增 `scripts/visual_router.py`：先判断 `native_ppt / architecture_blueprint / material_illustration`，再判断流程、循环、中心辐射、前后对比、分层、机制、数据场景等语义结构。
- 新增材质解释视觉引擎：设备、产品、机制、关键部件和使用场景不再一律套蓝白架构图；无 imagegen 时仍可用 PowerPoint 原生可编辑材质式示意图兜底。
- 新增 `reference_policy`：具体设备、产品、标准、型号等页面会标记是否需要先核对用户资料/可信参考，避免关键结构凭空生成。
- 新增精确数据保护：数据图表、坐标轴、百分比和关键数值继续由 PowerPoint 原生可编辑图表承担，AI 位图只解释业务场景与关系。
- 新增 `scripts/visual_qa.py` 与 `visual_qa.json` / `视觉审校说明.md`，检查视觉路由、图内文字保护、精度规则、参考证据、分辨率、比例和重复素材，并要求宿主做最终视觉语义复核。
- `image_plan.json` 新增 `engine`、`semantic_structure`、`label_mode`、`precision_mode`、`reference_policy`、`qa_checklist` 与 `routing_summary`。
- 新增 `visual-routing.md`、`material-illustration-engine.md`、`reference-gathering.md`、`visual-qa.md`；不打包第三方技能源码，仅以本包自身实现升级视觉推理能力。

## 2.0.0 - 2026-08-17

- **新增普通用户零配置操作说明**：用户只需上传“PPT提示词/要求 + 对应业务资料”，即可直接生成最终PPT。
- 新增 `操作说明.md`，用普通中文说明上传什么、怎么说、参考PPT怎么用以及配图如何匹配业务资料。
- `QUICKSTART.md` 改为“上传资料 → 说生成PPT”的默认路径，命令行也支持不填写参数直接运行。
- 更新 `SKILL.md` 核心规则，禁止默认要求用户设置页数、风格、模板、配图数量或先确认框架。
- 更新 `README.md`，明确人工框架确认仅为主动选择的高级模式。
- 统一最终PPT定位为自动审校、自动修复后的可直接交付版本。
- 版本号更新为 2.0.0 / 包版本 1.0.19。


## 1.9.0 - 2026-08-17

- **默认改为一次生成、AI 内部闭环定稿**：`quick_start.py` 默认执行 `full`，不再要求用户二次确认框架；原 `framework/final` 人工确认模式完整保留。
- 新增最终定稿闸门：内容、来源、占位符、版式、视觉绑定和 PPT 文件完整性必须通过后才标记 `finalized=true`。
- 新增最多 3 轮内部自动修复，内容审校或版式验证失败时自动修复、重渲染、复核，不把普通问题交给用户二次修改。
- **升级配图匹配逻辑**：配图 Prompt 同时引用页面结论、资料文件、正文摘录、数据字段、统计发现和语义关键词；增加 `source_evidence` 与 `match_requirements`，要求图片不得虚构资料中不存在的具体事实。
- 默认配图上限由 8 提升至 12；宿主具备 imagegen 时，最终渲染前按 `image_plan.json` 逐项生成并绑定；无 imagegen 时自动回退用户素材或 PowerPoint 原生可编辑视觉。
- 新增 `scripts/content_quality_gate.py`，提供独立的内容最终定稿闸门。
- 版本号更新为 1.9.0 / 包版本 1.0.18。


## 1.8.0 - 2026-08-17

- **新增强制“框架确认 → 逐页详写 → PPT 输出”工作流**：默认运行只生成 `framework_spec.json` 与 `框架确认稿.md`，逐页给出要点、页面定位、布局、插图方向、讲解思路与来源；用户明确确认后，才进入内容扩写和 PPT 渲染。
- 新增 `scripts/framework_plan.py` 与 `scripts/expand_framework.py`，把“搭框架”和“填内容”拆成两个独立阶段；同时新增 `--workflow-stage framework|final|full`、`--approve-framework` 和 `--framework-spec`。
- **默认视觉锁定为用户参考的蓝白架构图风格** `architecture-blueprint-reference`：浅灰背景、白色圆角主板、深海军蓝标题条、白色粗标题、深灰正文、蓝/青模块、细蓝连线与少量紫/橙/红强调；除业务内容外尽可能复刻参考图视觉语法。
- 新增参考资产目录 `assets/reference_templates/architecture_blue/`，内含参考总图、5 个结构裁切和 `template_style.json`；仅用于学习布局、字体颜色、结构与视觉语言，不复制水印、作者署名或原业务文字。
- `build_deck.py` 新增蓝白架构图专属渲染分支，流程、矩阵、双栏、卡片、图表+解读、封面/观点页均优先使用 PowerPoint 原生可编辑元素。
- **增强插图能力**：`visual_planner.py` 为参考风格输出统一的架构/数据流/系统模块插图 Prompt；`visual_fillers.py` 在没有外部图像模型或生成失败时，自动生成原生 2D 架构示意图兜底，避免视觉区留白。
- `quick_start.py` 默认进入框架阶段；只有用户明确要求“直接生成 / 跳过确认”时才使用 `full` 一次性完成。
- 更新 `SKILL.md`、`README.md`、`QUICKSTART.md` 与相关 references，统一框架确认门、视觉优先级、插图策略与两阶段产物说明。

## 1.7.1 - 2026-08-16

- **Dify 工作流模板渲染大幅强化**：重写封面、章节、观点、内容、卡片、图表、议程、结尾等页面的 Dify 专属分支，真正复刻蓝调课件视觉语言（强蓝侧栏、封面工作流节点簇、满幅蓝底章节、白卡蓝导航、顶部进度胶囊、底部细线）。
- **强制填图、不留白**：新增 `scripts/visual_fillers.py`，提供能源/数据/流程/对比等主题的蓝调场景填充器；所有视觉区采用「真实配图优先，填充器兜底」策略，杜绝空白白板。
- **配图规划覆盖更多页面**：`visual_planner.py` 默认覆盖封面、章节、议程、观点、内容、卡片、流程、时间线、对比、矩阵、总结、结尾等全部可视觉页（默认最多 8 张）；绑定图片时不再把页面改成 `image_feature`，以保留各角色专属版式。
- `run_pipeline.py` 默认 `--max-visuals` 由 4 提升至 8。
- 更新 `SKILL.md` 与 `references/visual-generation.md` 中 Dify 强制渲染规则与配图兜底说明。

## 1.7.0 - 2026-08-16

- 新增 `scripts/visual_planner.py`，根据页面类型、内容主题、模板色彩和图片落位生成逐页配图计划。
- 新增 `image_plan.json`：包含配图类型、提示词、反向提示词、比例、推荐分辨率、文件名和可编辑中文标签。
- 新增 `--visual-mode`、`--visual-assets-dir` 和 `--max-visuals`，支持关闭、仅规划、自动绑定和使用已生成素材四种模式。
- 宿主 imagegen 生成图片后，可按 `expected_filename` 放入素材目录，流水线会自动绑定到页面并生成可编辑的 PowerPoint 图片页。
- 新增原生中文标签叠加，避免把中文文字直接烙进位图；配图失败时仍可回退到原有 PPT 布局。
- 新增 `references/visual-generation.md`，补充配图类型、比例、质量检查和失败回退规则。
- 包自检新增配图脚本、配图参考文档和配图闭环回归测试。

## 1.6.0 - 2026-08-16

- 完整内置系统 `Presentations` 技能，目录位于 `embedded_skills/presentations/`。
- 随包加入演示文稿风格规范、模板跟随参考、Artifact Tool 文档、模板资源和渲染/溢出检查工具。
- 主技能新增嵌入能力路由说明：资料解析、业务图表和模板视觉由本技能负责，演示文稿工作流与版式验证可复用内置 Presentations 能力。
- 包检查新增嵌入技能完整性校验，避免发布时遗漏 `SKILL.md`、风格规范或模板跟随资源。

## 1.5.0 - 2026-08-15

- 强化参考 PPT 模板渲染，不再只应用模板颜色，而是将模板视觉语法传入渲染器。
- Dify 工作流模板新增强风格页面：工作流式封面、强蓝侧栏观点页、模板式章节页、圆角图表面板和右侧关键解读栏。
- 图表页、卡片页、图片页在模板模式下统一使用浅灰背景、白色圆角容器、蓝色强调线和顶部进度胶囊。
- `deck_spec.theme.template_style` 现在保留 `layout_recipes`、`color_zone_signals`、`render_hints` 和 `template_strength`。
- Dify 模板模式固定使用高识别蓝色、浅蓝背景和模板页眉，避免采样色过浅导致视觉不像模板。

## 1.4.0 - 2026-08-15

- 数据型汇报预留图表页预算，避免文字和卡片页把图表挤出最终 PPT。
- 新增图表业务优先级：趋势、单位强度/效率、分类对比优先于相关性、直方图和无意义饼图。
- 重复类别序列可自动还原为多系列趋势图，适用于产线、门店、渠道等逐期长表数据。
- 能源运营场景自动识别总产量、用水、用电和加权单位能耗，生成中文 KPI 与正确单位。
- 原生折线图支持最多 36 个周期，不再把 30 天趋势截断为前 12 天。
- 新增数据可视化最低覆盖审校：8 页以上的数据型汇报至少需要 3 个图表页，否则阻断生成。
- 新增明细对比表、异常关注页、短动作标题和业务化关键发现标题。
- 修正低负荷/停产周期被误判为简单同比下降、无周期键长表被误判为重复数据的问题。

## 1.3.0 - 2026-08-15

- 新增 `scripts/template_match_report.py`，对生成 PPT 与参考模板进行还原度评分。
- `run_pipeline.py` 在使用 `--template-pptx` 或 `--template-style` 时自动输出 `template_match_report.json` 与 `模板还原度报告.md`。
- 模板评分覆盖配色、背景、字体、版式节奏、原生可编辑图表等维度，并给出可执行优化建议。
- `template_style.py` 新增 `layout_recipes` 与 `color_zone_signals`，为后续自动微调提供模板语法。
- 包检查将模板提取器和还原度评分器纳入发布必备脚本。

## 1.2.0 - 2026-08-15

- 新增 `scripts/template_style.py`，可从参考 PPT 提取背景色、字体颜色、形状填充色、配色、图片比例、版式信号和压缩参考图。
- 新增 `--template-pptx` / `--template-style`，打通 quick_start、run_pipeline、draft_spec 和 renderer。
- 内置 `dify-workflow-template` 视觉系统与 `assets/reference_templates/dify_workflow/template_style.json`，强化 Dify 工作流培训课件风格。
- 数据图表新增 `chart_data` 结构，渲染器优先生成 PowerPoint 原生可编辑图表，PNG 图表作为兼容兜底。
- 文档和 deck_spec schema 补充模板提取、背景/字体颜色、可编辑图表和风格优先级规则。

## 1.1.0 - 2026-08-10

- 新增 12 套可复用视觉风格系统与自动风格选择引擎。
- 新增 `--style` 参数，并打通 quick_start、run_pipeline、draft_spec、renderer 与 validator。
- 新增风格化页眉、装饰语法和多种版式：咨询/杂志式封面、海报观点页、洞察栏、横向条目卡片、错落卡片、图表 Hero、决策行动页等。
- 页面自动布局同时考虑风格偏好、内容长度、元素数量、图片比例和最近页面历史。
- 数据段落可自动插入章节页，增强整套 PPT 的节奏变化。
- 版式验证新增视觉风格识别、主导布局占比检查。
- 补齐发布包所需 manifest、快速上手、发布说明、版本记录、LICENSE、assets 等文件。
- 保持 PowerPoint 元素可编辑，不改为整页图片式输出。

## 1.0.5

- 原始通用演示文稿生成、解析、恢复与验证能力。
