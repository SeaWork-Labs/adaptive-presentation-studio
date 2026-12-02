# 智能视觉路由

## 目的

视觉系统不再只回答“要不要配图”，而是先判断**这页最适合用什么表达方式**，再决定图片提示词。路由由 `scripts/visual_router.py` 完成。

## 三类视觉引擎

### `native_ppt`

适用于必须保证准确和可编辑的内容：

- 精确柱状图、折线图、饼图、散点图；
- 带明确数值、坐标轴、单位、百分比的数据页；
- 表格、矩阵、组织结构等原生 PowerPoint 更可靠的页面。

原则：**精确信息不交给图片模型重画。**

### `architecture_blueprint`

默认的深蓝鎏金视觉引擎，适用于：

- 系统、平台、模块关系；
- 数据流、上下游；
- 流程、实施路径、路线图；
- 分层架构、能力地图；
- 循环闭环、角色协同。

### `material_illustration`

用于需要“把一个实体或机制讲明白”的页面：

- 设备、产品、装置、部件；
- 培训机制、科学/业务原理；
- 使用场景、操作动作；
- 改造前后；
- 概念解释、场景化观点。

该引擎使用编辑型 2.5D/柔和立体材质语言，但继续继承整套 PPT 的配色和可编辑文字规则。

## 语义结构

路由同时输出 `semantic_structure`：

- `pipeline`：阶段/路径/流程；
- `cycle`：循环/反馈/持续改进；
- `hub_spoke`：中心辐射/协同；
- `before_after`：前后变化/方案对比；
- `layer_stack`：分层/承载/依赖；
- `mechanism`：输入—作用—输出、部件—作用；
- `data_scene`：只解释数据趋势背后的业务场景；
- `relationship_network`：模块、角色、上下游关系；
- `text_scene`：单一主场景/主隐喻。

## 决策优先级

1. 用户指定模板/品牌规范优先；
2. 精确数据与表格优先 `native_ppt`；
3. 系统/流程/分层关系优先 `architecture_blueprint`；
4. 设备/产品/机制/使用场景优先 `material_illustration`；
5. 不确定时保留默认双报告蓝色科技视觉（`wspm-dual-report`）：深色页采用工业霓虹氛围，正文页采用蓝白可编辑模块。

## 输出字段

`image_plan.json` 每个生成项至少包含：

```json
{
  "engine": "material_illustration",
  "semantic_structure": "mechanism",
  "label_mode": "native_overlay",
  "precision_mode": "semantic_only",
  "reference_policy": {
    "required": true,
    "queries": []
  }
}
```

其中 `native_overlay` 是 PPT 模式硬约束：图内不烧入标签，中文标签由 PowerPoint 原生文本框叠加。
