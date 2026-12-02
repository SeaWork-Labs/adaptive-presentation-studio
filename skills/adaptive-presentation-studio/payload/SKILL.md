---
name: adaptive-presentation-studio
description: "将 Word、Excel、CSV、PDF、PPT、Markdown、TXT、JSON 或图片做成可编辑 PowerPoint。用于做成PPT、整理成汇报、开会用、帮我讲清楚、排成好看的页、给领导做个简报，以及提案、培训、数据复盘和既有PPT优化。先按受众、目的和明确要求逐页编辑内容，再按证据类型安排版式，渲染后检查。"
allowed-tools: Read, Write, Bash
user-invocable: true
---

# Adaptive Presentation Studio｜智能演示文稿生成器

## 确定交付目标

从用户对话和要求文件提取主题、受众、用途、重点、页数、语言、字体、参考模板和交付格式。用户给出一页版、指定类目、指定比较口径或固定页序时，把这些列为验收条件。能从资料确定的条件直接采用。未指定页数时按内容分量和讲述时间决定。

把输入分为制作要求、业务资料、用户图片、参考模板四类。制作要求控制内容取舍和视觉，业务资料支撑事实、数字和引用，图片按实际语义放到对应页，参考模板决定样式和布局。若一个文件兼有要求与事实，分别记录可用段落。只在缺少关键资料且无法推进时询问。

默认在同一任务内完成逐页详写、可编辑 PPTX 和检查。用户明确提出先看框架时，运行 `run_pipeline.py --workflow-stage framework`，展示逐页目标、证据和版式。确认后用 `--workflow-stage final --approve-framework --framework-spec <已确认稿>` 生成。

## 读取资料并锁定证据

1. 运行 `scripts/analyze_materials.py --inputs <业务资料> --outdir <任务目录>/analysis`。根据 `analysis.json` 的逐文件读取结果回看相关原文、原表或原图。带时间范围、单位、同比环比、费用率或门店口径的指标，核对统计区间、分母、去重规则、缺失值和舍入方式。
2. 为每个关键结论记下文件及具体章节、页码、工作表或表格。按用户要求区分事实、计算、推断与建议。来源之间口径冲突时保留差异及待核查点。
3. 读取报告标为 partial 的文件时回看缺失部分。扫描版 PDF 需要可搜索文本或 OCR 结果，解析器不执行 OCR。旧版 .xls、超长或损坏文件按 `references/capability-boundaries.md` 处理，关键数据需要人工核对。

## 逐页写出可投屏的内容

用 `references/content-planning.md` 确定叙事和页面类型。给管理层看的页面先回答变化、影响和需要的决定。培训围绕实际操作、易错点和验收。提案围绕问题、对象、方案、实施与判断依据。研究或数据复盘保留方法、样本、比较口径和证据边界。

每页完成以下工作后再调用渲染：

- 写能独立读懂的标题和上屏内容。各页结论独立，支持点跟随本页结论。
- 从资料选取有用的数字、事件、行动或限制。用短句写清对象、变化和时间。把完整推导、长证据和补充说明写入讲者备注。
- 明确页面实际使用的来源。把相关资料按主题连起来，跨主题资料分别处理或说明排除原因。
- 根据内容选择版式。趋势和同口径对比用原生图表，精确明细和执行清单用原生表格，步骤或里程碑按真实顺序组织，照片或截图用于说明对应对象。
- 使用用户已有图像保留主体和比例。需要补充场景解释时按 `references/visual-routing.md` 选择配图。原生元素承载文字、数据和精确结构。
- 行动页写来源支持的动作、责任、时点与验收。未提供的安排以建议或待确认项表述。

在任务目录编写 `framework_spec.authored.json`。有需要可用 `framework_plan.py` 的提纲起草，随后逐页核实和改写。宿主完成详写后才执行正式渲染。

```json
{
  "title": "渠道经营复盘",
  "audience": "管理层",
  "purpose": "判断业绩差距并明确复核动作",
  "target_pages": 1,
  "target_pages_explicit": true,
  "visual_contract": {
    "style_id": "wspm-dual-report",
    "reference_style": {"fonts": {"font_cn": "Microsoft YaHei"}}
  },
  "slides": [
    {
      "type": "content",
      "final_title": "业绩差距集中在非驻店门店",
      "layout_id": "editorial",
      "source": "门店复盘.docx / 业绩差距",
      "detailed_content": {
        "bullets": [
          "驻店门店的单店 POS 按同期可比门店口径复核。",
          "逐店核对缺货次数和陈列整改记录。"
        ]
      },
      "speaker_notes": "展开同期可比门店筛选口径及复核范围。"
    }
  ]
}
```

按 `references/deck-spec-schema.md` 提供 `chart_data`、`columns`、`rows`、`left`、`right`、`image`、`images` 等适用字段。图表值与分类要一一对应，缺失值使用 null。数据表逐页提供实际表头和行。图片路径用当前任务中的绝对路径。

## 生成和核对

用技能目录下的脚本生成。传入已有逐页稿时，完整流程直接读取它并保留原文件。

```bash
python scripts/run_pipeline.py --inputs <业务资料> --outdir <输出目录> \
  --workflow-stage full --framework-spec <逐页详稿.json> --filename 汇报.pptx
```

- 需要指定视觉时用 `--style`。用户提供参考 PPT 时传入 `--template-pptx`，需要逐版沿用模板时参照 `embedded_skills/presentations/references/template-following.md`。Keynote 参考的视觉线索可用 `scripts/keynote_reader.py` 提取。
- 默认使用双报告蓝色科技风，采用深蓝封面和浅色正文。常规标题 24–32 pt，正文 16–20 pt。表格和来源以阅读距离、字号和信息密度一起校核。按内容调整留白和栏目宽度。多页文稿用图表、对照、行动和图片页形成节奏。
- 需要场景插图时读取 `image_plan.json`。选用与本页证据吻合的素材并用 `--visual-assets-dir` 绑定。已有原图及原生图表、表格优先占据主视觉位置。
- 检查 `content_review.json`、`validation.json`、`visual_qa.json` 与 `pipeline_report.json`。实际输出应包含要求的可编辑图表或表格、用户指定图片、讲者备注和来源。逐项核对用户明确指定的内容、页数和格式。
- 使用可用的 PowerPoint、LibreOffice 或 `embedded_skills/presentations/container_tools/render_slides.py` 渲染查看每页。检查中文字符、标题换行、遮挡、表格内换行、图表标签、图片裁切和正文重复。发现问题回到逐页详稿处理，再重新生成和检查。把保留的长细节放到讲者备注，避免自动裁掉数字、条件或行列。
- 内容和版式均核对后，将可编辑 PPTX 作为可直接交付版本。关键来源无法读取、明确页数受资料限制，或当前环境只能完成结构检查时，说明相应差异。预览图和框架稿按用户需要提供。

直接运行 `quick_start.py` 可按资料生成本地初稿。TXT/Markdown 制作要求可用 `--brief` 指定，支持标题、受众、目的、页数和风格。检查结果后按任务目的补齐逐页详稿。
