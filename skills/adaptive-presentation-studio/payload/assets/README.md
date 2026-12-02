# Assets

本目录存放随包分发的视觉参考资产。当前版本**不内置字体文件、品牌私有资产或密钥**，也不内置 `.key` / `.pptx` 原始模板文件（仅分发由其提取出的参考图与风格定义）。

## reference_templates/

内置参考风格资产。每个子目录是一套「参考图 → 可复用风格定义」：

| 目录 | 风格 ID | 说明 |
| --- | --- | --- |
| `wspm_dual_report/` | `wspm-dual-report` | **当前默认风格「双报告蓝色科技风」**，融合故障报告的深蓝工业霓虹与精益标杆赛报告的蓝白原生可编辑布局；用户未指定风格时统一使用 |
| `keynote_gold_navy/` | `keynote-gold-navy` | v2.3 的默认风格「深蓝鎏金风」，现为显式可选风格（保留原调色板与双层体系） |
| `blue_icon_dashboard/` | `blue-icon-dashboard` | v2.2 的默认风格「蓝白图标看板风」，现为显式可选风格（沿用原调色板） |
| `architecture_blue/` | `architecture-blueprint-reference` | 历史默认风格，仅作兼容入口（保留深海军蓝配色） |
| `dify_workflow/` | `dify-workflow-template` | 可选风格，Dify 工作流视觉 |

每个子目录包含：

- `template_style.json`：配色、字体、版式信号（`layout_signals`）、渲染提示（`render_hints`）与**默认图片风格合同**（`image_style`）。深蓝鎏金风额外包含 `cover_style`、`page_modes`、`page_chrome`，把「封面/章节页深色、正文页浅色」的双层体系显式写进合同。
- `reference_montage.jpg`：参考图总览（`keynote_gold_navy/` 为封面 / 标语页 / 主题页 / 内容母版 / 浅色内页 / 内容页 六格；`blue_icon_dashboard/` 与 `architecture_blue/` 各一份用户参考图原件）。
- 深蓝鎏金风另有 `cover_reference.jpg`（深色封面原件）、`page_master_light.png`（浅色内容母版原件）、`page_slogan_dark.png`、`page_light_sky.png`，供渲染器与人工复核对照。

`template_style.json` 的 `image_style` 字段是硬约束：`visual_planner.py` 会把它渲染成一段中文风格说明并注入 `image_plan.json` 的每一条 Prompt；用户未指定其他风格时，外部生成的位图必须遵守该插画语言。

### 双报告蓝色科技风关键参数（默认）

| 角色 | 色值 |
| --- | --- |
| 主色 primary | `1B4FC0` |
| 强调 accent / 线框 rule | `45B0E8` |
| 高亮（关键数字） highlight | `D9A23B` |
| 正文 text | `1E2C4C` |
| 次级文字 muted | `567087` |
| 边框 border | `C7D8EF` |
| 卡片填充 soft / soft2 | `E6F0FC` / `F4F9FF` |
| 正向 / 负向 | `2E7D46` / `C0392B` |
| **封面底 / 辉光 / 亮金** | `03142F` / `0A4EC5` / `FFD45A` |
| **页脚带渐变** | `F4F9FF → DCE8FA → 86C0F2` |

字体：中文优先 `Noto Sans SC` / `Microsoft YaHei`，英文与数字优先 `Aptos`。

图标系统：`semantic-native-icons`（圆形或六边形蓝底徽章 + 白色线性图标；关键节点可用金色底）。

### 深蓝鎏金风关键参数（v2.3，显式可选）

| 角色 | 色值 |
| --- | --- |
| 主色 primary | `1B3E8F` |
| 强调 accent / 分隔线 rule | `326DC0` |
| 高亮（关键数字） highlight | `C39A1E` |
| 正文 text | `1B2436` |
| 次级文字 muted | `6B7A90` |
| 边框 border | `D5E3F5` |
| 卡片填充 soft / soft2 | `EAF2FD` / `F6FAFF` |
| 正向 / 负向 | `1F9D8B` / `D94A4A` |
| **封面底 / 辉光 / 鎏金** | `020C1E` / `112D76` / `FEF39A` |
| **页脚带渐变** | `FBFBFF → CEDCFA → 99C1EF` |

字体：中文 `Microsoft YaHei`，英文与数字 `Helvetica`（均取自模板 `DocumentStylesheet` 实测）。

图标系统：`semantic-native-icons`（实心圆底徽章 + 白色线性图标，同页底色轮换；关键徽章可用鎏金底）。

### 蓝白图标看板风关键参数（v2.2，显式可选）

| 角色 | 色值 |
| --- | --- |
| 主色 primary | `0042AB` |
| 强调 accent | `2B7CD3` |
| 高亮（关键数字） highlight | `F26A0D` |
| 正文 text | `1F2A37` |
| 次级文字 muted | `5A6472` |
| 边框 border | `C9DCF5` |
| 卡片填充 soft / soft2 | `EDF4FC` / `F6FAFE` |
| 正向 / 负向 | `22A58B` / `E05252` |
