# 自动配图工作流 v2.4

## 目标

配图不再只是“按页面类型画一张图”，而是先做视觉推理：

**页面结论 → 语义结构 → 视觉引擎 → 参考核对 → Prompt → 生成/原生兜底 → 视觉 QA**

整套 PPT 默认继承双报告蓝色科技视觉身份：封面/章节页吸收深蓝工业霓虹看板语言，正文/图表/表格继承蓝白原生可编辑报告布局；材质解释视觉只在设备、产品、机制、场景等更适合的页面中作为增强引擎。

## 标准流程

1. 完成 `deck_spec.json`；默认完整工作流由 AI 内部完成，不要求用户确认中间稿。
2. `visual_planner.py` 调用 `visual_router.py`：
   - 判断 `engine`；
   - 判断 `semantic_structure`；
   - 判断是否需要参考核对；
   - 生成资料匹配型 Prompt。
3. 精确数据页优先 PowerPoint 原生图表/表格，不交给图片模型重画。
4. `reference_policy.required=true` 时，宿主先用用户资料或可信来源核对关键实体。
5. 使用宿主 imagegen 生成图片，按 `expected_filename` 保存。
6. 无 imagegen 时，`visual_fillers.py` 按路由生成可编辑原生视觉兜底。
7. `visual_qa.py` 做基础检查；宿主按每项 `qa_checklist` 做视觉语义复核。
8. 再进入 PPT 渲染和最终版式验证。

## 三类视觉引擎

- `native_ppt`：精确图表、表格、矩阵及高准确要求页面；
- `architecture_blueprint`：系统、流程、架构、分层、协同、闭环；
- `material_illustration`：设备、产品、机制、部件、使用场景、前后改造。

详见 `visual-routing.md` 和 `material-illustration-engine.md`。

## 中文与精确数据硬规则

- PPT 模式固定 `label_mode=native_overlay`；
- 位图不得生成中文/英文标签；
- 标题、标签、箭头文字、来源、数据全部由 PowerPoint 原生元素承担；
- 图片可以解释趋势和场景，但不能重画精确坐标轴、百分比或数据标签；
- 数据图表必须优先使用 PowerPoint 原生可编辑图表。

## 参考核对

设备、标准、产品、具体型号等对象由 `reference_policy` 控制。需要参考时，生成前先确认稳定外观、关键部件和正确关系，不得凭空发明。详见 `reference-gathering.md`。

## 命令

仅规划：

```bash
python scripts/visual_planner.py \
  --spec output/deck_spec.json \
  --analysis output/analysis/analysis.json \
  --output output/image_plan.json \
  --output-spec output/deck_spec.json \
  --assets-dir output/visual_assets \
  --mode plan \
  --max-images 12
```

基础视觉 QA：

```bash
python scripts/visual_qa.py \
  --plan output/image_plan.json \
  --assets-dir output/visual_assets \
  --report output/visual_qa.json
```

绑定已生成图片：

```bash
python scripts/run_pipeline.py \
  --inputs 资料.docx 数据.xlsx \
  --outdir output \
  --visual-mode assets \
  --visual-assets-dir output/visual_assets
```

## 失败回退

图片不足、模型不可用或生成失败时，不允许留下空白视觉区：

1. 用户真实素材；
2. PowerPoint 原生精确图表/表格；
3. 按路由生成的可编辑架构视觉或材质解释视觉；
4. 最后才使用兼容文字页。

## 默认图片风格硬约束（v2.3）

`assets/reference_templates/keynote_gold_navy/template_style.json` 的 `image_style` 字段定义了默认插画语言（`contract_version: 2`，`engine_default: dark_navy_gold_tech`）。`visual_planner.image_style_block()` 会把它渲染成一段中文约束并注入**每一条** Prompt：

> 图片风格（默认硬约束，用户未指定其他风格时必须遵守）——深蓝鎏金科技插画：深色页近黑深蓝 `020C1E` + 蓝色辉光 `112D76`、浅色页纯白到 `F4F8FE`、主色深蓝/亮蓝、鎏金 `C39A1E` 只做强调、扁平矢量 + 轻微体积光、实心圆底徽章图标、无位图文字……

`image_plan.json` 因此新增两个字段：

- `image_style_contract`：本次生效的风格合同（含 `style_name`、`language`、`must_avoid`、`icon_language`、`typography`）；
- `default_image_style_rule`：说明「用户未指定风格时必须遵守」。

用户在本次任务里明确指定了别的风格时，以用户指令为准，此时 `applies_when` 不再命中。

## 纯文字资料的图表补齐（v2.2）

原链路只有表格类资料（xlsx / csv / tsv）能生成图表，Word / PDF / Markdown / TXT 正文里的数字序列会完全丢失。`scripts/chart_builder.py` 补上了这个缺口：

- `build_charts_from_text(analysis)`：从正文中抽取 `标签 + 数值 + 单位` 序列，产出与 `analyze_materials.create_charts` 完全同构的 `chart_data`，后续链路无需特判；
- 单位一致性：只保留出现次数最多的单位，比率值（如「累计降幅 29.0%」）不会混进绝对量序列；
- 类型判定：多数标签带时间标记（`1月`/`Q1`/`2026年`）→ 折线 / 面积图；否则 → 柱状 / 条形对比图；
- 标题取自引入短句（`从月度用电看，1月用电 121.33 万kWh…` → 「月度用电趋势（万kWh）」）；
- `ensure_charts()`：只要资料中出现任何数字证据，就保证图表页预算（5–7 页 ≥ 2 张，8 页以上 ≥ 3 张）。

所有图表均为 PowerPoint 原生可编辑图表（包内可见 `ppt/charts/chart*.xml`），不是截图。
