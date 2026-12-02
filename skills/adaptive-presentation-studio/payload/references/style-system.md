# 视觉风格系统与多版式规则

本技能把“风格”和“布局”拆成两层：**风格负责统一视觉识别，布局负责服务当前页面内容**。因此一套 PPT 可以保持同一品牌气质，同时让封面、观点、数据、流程、案例和结尾明显不同。

## 优先级

1. 用户在当前任务中明确提供的新品牌规范、新参考 PPT、母版或明确设计稿。
2. 用户明确提出“不要内置参考风”并指定颜色、字体、比例、风格词或禁用元素。
3. **默认 `wspm-dual-report` 双报告蓝色科技风**（融合故障报告的深蓝工业霓虹与精益标杆赛报告的蓝白原生可编辑正文：深色封面/章节 + 浅色正文双层体系）。
4. 其他 `--style` 内置视觉系统（仅显式选择时启用），包含 v2.2 的 `blue-icon-dashboard` 与旧 ID `architecture-blueprint-reference`。
5. 通用可读性和稳定性规则。

上级要求与下级冲突时，以上级为准。用户已明确指定风格时，不再强制提供预设选项。

## 内置视觉系统（v2.4 默认参考风 + 历史风格）

| Style ID | 中文名 | 核心气质 | 常见用途 |
|---|---|---|---|
| wspm-dual-report | 双报告蓝色科技风（**默认**，两份用户报告融合） | 封面/章节页：深蓝工业霓虹 `03142F` + 蓝色辉光 `0A4EC5` + 蓝金线框 + 设备/图表图标；正文页：纯白画布 + 深蓝标题带/双线分隔 + 证据卡片、表格与原生图表；圆形/六边形语义徽章、金色关键数字 | 默认所有任务；精益标杆赛、故障维保、设备可靠性、改善提案、经营汇报与数据看板 |
| keynote-gold-navy | 深蓝鎏金风（显式可选，Keynote 模板融合） | 保留原深蓝鎏金双层体系与原生图标/图表 | 明确指定旧 Keynote 风格时使用 |
| blue-icon-dashboard | 蓝白图标看板风（v2.2 曾为默认） | 浅灰画布、白色圆角主板、深蓝标题条、橙色关键数字、圆底矢量图标、两列卡片网格、原生图表 | 显式指定时使用；需要更明亮的看板观感 |
| architecture-blueprint-reference | 蓝白架构图参考风（旧默认名） | 同上，保留深海军蓝配色 | 兼容历史调用；架构、数据流 |
| dify-workflow-template | Dify工作流课件风 | 蓝白、清晰、流程化、教学感 | AI 工作流、Dify 培训、自动化课程 |
| clean-professional | 清爽专业风 | 清晰、克制、可靠 | 工作汇报、项目复盘 |
| executive-consulting | 高管咨询风 | 结构严谨、结论先行 | 战略、经营、董事会 |
| editorial-magazine | 创意杂志风 | 强排版、强对比 | 品牌、传播、作品展示 |
| data-dashboard | 数据仪表盘风 | 指标化、模块化 | KPI、运营、BI |
| academic-research | 科研答辩风 | 证据导向、理性 | 论文、研究、课题 |
| training-friendly | 教学课件风 | 友好、易读、步骤清晰 | 培训、宣导、课程 |
| brand-pop | 品牌活力风 | 明快、年轻、传播感 | 营销、新品、活动 |
| minimal-keynote | 极简发布会风 | 大留白、单一焦点 | 发布会、演讲 |
| dark-tech | 深色科技风 | 数字感、技术感 | AI、数字化、技术 |
| warm-storytelling | 温暖叙事风 | 人文、生活方式 | 酒店、文化、公益 |
| premium-luxury | 高级质感风 | 克制、精致、留白 | 高端品牌、地产、酒店 |
| china-red | 庄重红色风 | 正式、秩序、仪式感 | 庆典、正式宣导 |

## 默认选择逻辑

`style_engine.py` 在 `--style auto` 或未指定风格时直接返回 `wspm-dual-report`（`DEFAULT_STYLE_ID`）。这样可以确保“除了内容，布局语言和字体颜色尽量照两份报告参考模板”的要求稳定执行。

只有宿主 AI 或用户明确指定 `executive-consulting`、`dark-tech`、`brand-pop` 等其他 style ID 时，才切换历史风格；当前任务中新上传的参考 PPT 仍然优先。

## 参考 PPT 模板提取

用户提供 `--template-pptx` 时，流水线先执行 `scripts/template_style.py`，生成 `template_style/template_style.json`。提取字段包括：

- `palette`：主色、强调色、背景色、正文色、边框和浅色底。
- `font_colors`：可编辑文字中的字体颜色；若参考 PPT 是整页图片，则基于图片色彩推断正文色、强调色和反白色。
- `background_colors`：从可编辑背景和整页图片四角采样的背景候选色。
- `fill_colors`：形状填充色。
- `fonts`：可编辑文字字体；缺失时默认中文微软雅黑、英文 Aptos。
- `layout_signals`：页数、图片密度、常见版式、图片尺寸和推荐页面类型。
- `layout_recipes`：封面、章节页、内容页、流程页、图表页等模板版式语法。
- `color_zone_signals`：整页图片和背景区域的色彩分布，用于判断背景、标题和强调形状的用色。
- `reference_images`：压缩后的模板参考图，仅用于风格参考，不默认复制原页业务内容。

若已经提取过模板，可直接传入 `--template-style <template_style.json>` 复用。v2.4 默认参考资产位于 `assets/reference_templates/wspm_dual_report/`（含双报告风格合同、深色看板/流程/卡片参考图和蓝色工业场景图）；旧版 `assets/reference_templates/keynote_gold_navy/`、`blue_icon_dashboard/` 与 `architecture_blue/` 保留为可选 / 兼容入口；Dify 工作流课件风仍位于 `assets/reference_templates/dify_workflow/template_style.json`。

## Keynote（`.key`）模板融合

`.key` 与 `.pptx` 是两种完全不同的容器，`template_style.py` 无法直接读取，因此单独提供 `scripts/keynote_reader.py`。它不需要安装 Keynote：

- `.key` 本质是 ZIP；`Index/*.iwa` 是「varint 帧头 + 原始 Snappy 压缩的 protobuf 块」，`Data/*` 存放全部媒体，`preview.jpg` 是模板自带的封面渲染图。
- 脚本按 varint 解帧、用内置的纯 Python Snappy 解压、再对 protobuf 做容错遍历（不依赖 `.proto` 定义），从而取出字体名与 iWork 颜色候选。
- 同时用 Pillow 对媒体图做**语义分区采样**：`cover_regions` / `cover_quantized`（封面配色）、`content_page_regions`（正文页底色与分隔线）。正文页优先选**近白像素占比最高**的浅色页，因为母版页几乎整幅空白，而最大的一张浅色页往往是照片页。
- 页面按平均亮度自动分成 `dark` / `light` 两组；两组同时存在时会提示「检测到双层页面体系（深色封面/章节 + 浅色正文）」，这正是 `cover_style` + `page_modes` 需要编码的结构。

用法：

```bash
python scripts/keynote_reader.py --key "模板.key" --outdir build/keynote_probe
```

产出 `keynote_probe.json`（容器清单、字体、颜色候选、分区采样、双层判定与 `next_steps`）、`preview.jpg`、`reference_montage.jpg`（带标签的联系表，含「封面 / 章节页」「正文页母版」「正文页」）。加 `--keep-media` 可另外导出最大的若干页面图。

输出是**草稿**：iWork 的颜色是 `fixed32` 浮点三元组，扫描结果只作候选，必须与渲染出的封面/母版图交叉核对后再写进 `assets/reference_templates/<id>/template_style.json`。完整融合清单见脚本 `next_steps`：确认配色 → 确认正文页底色 → 写 `template_style.json` → 在 `style_engine.STYLE_PRESETS` 注册 ID 并在 `build_deck.THEMES` 加调色板 → 接入 `run_pipeline.py`。

## 强模板渲染

参考模板不应只影响颜色。`theme.template_style.template_strength=strong` 时，渲染器必须把模板视觉语法转成可编辑 PowerPoint 元素：

- 背景：使用模板背景色和浅色画布。
- 页眉：保留模板式小标签、顶部进度胶囊或装饰条。
- 封面：使用模板的主视觉逻辑，如工作流节点、箭头、侧栏或大色块。
- 章节/观点页：复用模板强视觉区，例如蓝色侧栏、分割线和大标题。
- 图表页：图表必须进入统一容器，配套解读栏，而不是裸露默认图表。
- 图片页：图片进入统一圆角容器，并保留模板说明区。
- 卡片页：使用模板编号、卡片底色、边框和留白节奏。

`wspm-dual-report` 使用专用 `render_architecture_reference_slide()`：封面与章节页走 `_render_keynote_dark_slide()`（深蓝工业霓虹 + 蓝色辉光/线框 + 白色标题 + 金色标签/短线/章节序号），其余页面走 `_keynote_light_board()`（纯白画布 + 深蓝标题 + 蓝色双线分隔 + 蓝色渐变页脚带）+ 既有语义图标、证据卡片、序号步骤列表、KPI 行、矩阵、原生图表 + 数据要点栏等参考语法。浅色页内容底部统一上收到 `6.46"`，不与页脚带重叠。旧版 `keynote-gold-navy` 继续使用同一入口但保留自身调色板。

`blue-icon-dashboard`（及兼容别名 `architecture-blueprint-reference`）继续使用同一渲染入口的浅色画布分支：每页先建立浅灰背景 + 白色圆角主板 + 深蓝标题条，再按同一套参考语法生成，各自沿用原调色板。

图标由 `icon_library.py` 的 57 个原生 AutoShape 矢量图标提供，按语义匹配并保证同页不重复；双报告蓝色科技风的徽章底色同页轮换（蓝/亮蓝/绿/金/红），必要时用六边形外框模拟故障报告的工业节点。无外部图片模型时，全部视觉由 PowerPoint 原生元素填满，不预留空白视觉区。

内置 `dify-workflow-template` 会强制启用工作流式封面、强蓝侧栏观点页、圆角图表面板、右侧关键解读栏、顶部进度胶囊和蓝白浅灰画布。

## 模板还原度评分

使用参考模板时，流水线会在生成和版式验证后执行 `scripts/template_match_report.py`，输出：

- `template_match_report.json`：结构化评分与机器可读建议。
- `模板还原度报告.md`：普通用户可读摘要。

评分维度：

- 配色匹配：生成 PPT 是否覆盖模板 `primary`、`accent`、`background`、`text`。
- 背景匹配：生成页面背景是否接近模板背景候选色。
- 字体匹配：生成文本是否使用模板字体或合理中文默认字体。
- 版式节奏：页面布局是否符合模板推荐布局，并保持足够变化。
- 可编辑图表：图表页是否渲染为 PowerPoint 原生图表。

评分用于指导下一轮自动微调，不应替代人工审美判断。

## 多版式原则

视觉系统只约束以下稳定元素：

- 主色、强调色、背景与表面色
- 标题层级和页眉语法
- 页脚与来源呈现
- 装饰元素的语言
- 信息密度与留白倾向
- 各页面类型的版式候选优先级

每页实际构图由语义角色决定。`layout=auto` 会综合页面类型、要点数量、正文长度、图片比例、风格偏好和最近页面历史选择。

### 版式节奏要求

- 8 页以上至少 5 种页面类型、5 种有效布局。
- 不连续 3 页使用同一布局或同一页面类型。
- 数据段落可用章节页切换节奏。
- 观点页尽量做“单一大观点”，不要硬塞成卡片墙。
- 数据页优先突出趋势和结论，表格只在逐值比较必要时使用。
- 图片页优先由图片比例决定左右、顶部或画廊结构。
- 内容少时增加留白；内容多时拆页，不依靠缩小字体解决。

## 框架确认（强制）

默认确认对象不是“做好的样张”，而是 `framework_spec.json` / `框架确认稿.md`。每页先确认：

1. 暂定标题和 1–3 个要点；
2. 页面定位；
3. 布局；
4. 插图方向；
5. 讲解思路；
6. 数据/来源。

用户确认前不得生成全套正文或 PPT。只有用户明确要求“直接生成 / 不用确认”时，才使用 `--workflow-stage full`。

## 自定义品牌

`theme.custom_colors` 可以覆盖预设颜色；`font_cn` / `font_en` 可以覆盖字体。若用户提供参考 PPT 或品牌规范，代理应先把背景、字体颜色、形状颜色、图片比例、留白密度和页面节奏转换成这些字段以及各页的布局要求，而不是只提取颜色。
