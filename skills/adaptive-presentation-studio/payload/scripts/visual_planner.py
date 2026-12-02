#!/usr/bin/env python3
"""Plan slide visuals and bind host-generated assets to deck_spec.json."""
from __future__ import annotations

import argparse
import json
import re
from pathlib import Path
from typing import Any

from visual_router import route_visual, structure_instruction

IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp"}
ELIGIBLE_TYPES = {"cover", "section", "agenda", "statement", "content", "cards", "process", "timeline", "comparison", "matrix", "summary", "closing", "image_feature"}
PRIORITY = {
    "cover": 10,
    "image_feature": 10,
    "section": 9,
    "statement": 9,
    "closing": 8,
    "process": 8,
    "comparison": 8,
    "timeline": 7,
    "content": 7,
    "agenda": 6,
    "matrix": 6,
    "cards": 5,
    "summary": 5,
}
KIND_BY_TYPE = {
    "cover": "editorial_explainer",
    "section": "conceptual_illustration",
    "agenda": "process_diagram",
    "image_feature": "editorial_explainer",
    "statement": "conceptual_illustration",
    "content": "editorial_explainer",
    "cards": "conceptual_illustration",
    "closing": "conceptual_illustration",
    "process": "process_diagram",
    "timeline": "timeline_illustration",
    "comparison": "comparison_explainer",
    "matrix": "system_relationship",
    "summary": "conceptual_illustration",
}
RATIO_BY_TYPE = {
    "cover": "16:9",
    "section": "16:9",
    "agenda": "16:10",
    "statement": "16:9",
    "content": "16:10",
    "cards": "16:10",
    "process": "16:9",
    "timeline": "16:9",
    "comparison": "16:9",
    "matrix": "16:9",
    "summary": "16:10",
    "closing": "16:10",
    "image_feature": "16:10",
}
SIZE_BY_RATIO = {
    "16:9": {"width": 1536, "height": 864},
    "16:10": {"width": 1536, "height": 960},
    "21:9": {"width": 1792, "height": 768},
    "1:1": {"width": 1024, "height": 1024},
    "3:4": {"width": 960, "height": 1280},
}


def compact(value: Any, limit: int = 80) -> str:
    text = re.sub(r"\s+", " ", str(value or "")).strip()
    return text if len(text) <= limit else text[: max(1, limit - 1)].rstrip() + "…"


def slide_text(slide: dict[str, Any]) -> str:
    parts = [slide.get("title"), slide.get("key_message"), slide.get("body")]
    parts.extend(slide.get("bullets") or [])
    for item in slide.get("items") or []:
        if isinstance(item, dict):
            parts.extend([item.get("title"), item.get("body"), item.get("value")])
        else:
            parts.append(item)
    return compact("；".join(str(x) for x in parts if x), 280)


def labels_for(slide: dict[str, Any]) -> list[str]:
    labels: list[str] = []
    for item in slide.get("items") or []:
        value = item.get("title") if isinstance(item, dict) else item
        if value:
            labels.append(compact(value, 14))
    if not labels:
        labels.extend(compact(x, 14) for x in (slide.get("bullets") or []) if x)
    if not labels and slide.get("key_message"):
        labels.append(compact(slide["key_message"], 14))
    return list(dict.fromkeys(x for x in labels if x))[:4]


def source_context(analysis: dict[str, Any]) -> dict[str, Any]:
    files = []
    for item in analysis.get("input_files") or []:
        if isinstance(item, dict) and item.get("status") in {"ok", "partial"}:
            files.append(str(item.get("name") or item.get("path") or item.get("file") or ""))
    text_evidence = []
    for item in analysis.get("input_files") or []:
        if isinstance(item, dict) and item.get("text"):
            text_evidence.append({"source": item.get("name") or item.get("path"), "excerpt": compact(item.get("text"), 1200)})
    datasets = []
    for ds in analysis.get("datasets") or []:
        if not isinstance(ds, dict):
            continue
        cols = ds.get("columns") or ds.get("column_names") or []
        datasets.append({"source_file": ds.get("source_file"), "sheet": ds.get("sheet"), "name": ds.get("name"), "columns": [compact(c, 30) for c in cols[:12]], "findings": [compact(x, 120) for x in (ds.get("findings") or [])[:4]], "preview": ds.get("preview", [])[:3]})
    return {"files": files[:20], "datasets": datasets[:12], "text_evidence": text_evidence[:8]}


def page_source_context(slide: dict[str, Any], context: dict[str, Any]) -> dict[str, Any]:
    source = str(slide.get("source") or "")
    files = [name for name in context["files"] if name and name in source]
    datasets = [ds for ds in context["datasets"] if Path(str(ds.get("source_file") or "")).name in files]
    excerpts = [item for item in context["text_evidence"] if item["source"] in files]
    return {
        "files": files,
        "datasets": datasets,
        "findings": [finding for ds in datasets for finding in ds["findings"]],
        "text_evidence": excerpts,
    }

def semantic_terms(text: str) -> list[str]:
    raw = re.findall(r'[\u4e00-\u9fff]{2,10}|[A-Za-z][A-Za-z0-9_-]{2,20}', text or '')
    stop = {"本页", "页面", "内容", "以及", "进行", "需要", "可以", "通过", "主要", "分析", "数据", "情况", "相关", "一个", "一个页面"}
    out=[]
    for x in raw:
        if x not in stop and x not in out:
            out.append(x)
    return out[:18]

def style_context(deck: dict[str, Any]) -> dict[str, Any]:
    theme = deck.get("theme") or {}
    template = theme.get("template_style") or {}
    palette = theme.get("custom_colors") or {}
    def col(key: str, fallback: str) -> str:
        value = str(palette.get(key) or "").strip()
        if re.fullmatch(r"#?[0-9A-Fa-f]{6}", value):
            return value if value.startswith("#") else "#" + value
        return fallback
    return {
        "visual_style": theme.get("visual_style") or "wspm-dual-report",
        "style_name": theme.get("style_name") or "双报告蓝色科技风",
        "background": col("background", "#FFFFFF"),
        "primary": col("primary", "#1B4FC0"),
        "accent": col("accent", "#45B0E8"),
        "highlight": col("highlight", "#D9A23B"),
        "font_cn": theme.get("font_cn") or "Microsoft YaHei",
        "template_name": template.get("name"),
        "template_source": template.get("source_pptx"),
        "render_hints": template.get("render_hints") or {},
        "layout_recipes": template.get("layout_recipes") or [],
        "image_style": template.get("image_style") or {},
    }


DEFAULT_IMAGE_STYLE: dict[str, Any] = {
    "contract_version": 3,
    "applies_when": "用户未指定其他图片风格时的默认出图风格（融合故障报告与精益标杆赛报告）",
    "style_name": "双报告蓝色工业科技视觉",
    "engine_default": "dark_navy_gold_tech",
    "language": [
        "工业现场/设备特写可采用故障报告式深蓝工业背景、蓝色霓虹线框、冷色体积光与少量金色高亮；正文配图保持精益报告式蓝白商务信息图气质",
        "主色 #1B4FC0 与亮蓝 #45B0E8 承担结构，金色 #D9A23B 只用于关键数字、节点和细线强调；改善/达成用 #2E7D46，异常/损失用 #C0392B",
        "模块使用白色或 #F4F9FF 圆角卡片，浅蓝 #C7D8EF 细边框；连接器用细蓝箭头、圆角胶囊或六边形节点",
        "图标统一使用圆形或六边形实心蓝色徽章 + 白色线性图标，关键节点可用金色徽章；图表、表格和标签由 PowerPoint 原生元素承担",
        "信息密度中高、排布规整，封面/视觉特写可更具工业氛围，正文避免空洞留白与装饰堆叠",
    ],
    "must_avoid": [
        "彩虹配色、过度赛博霓虹、复杂纹理背景",
        "图内出现中文或英文标签、页码、水印、边框、企业标识",
        "绘制精确坐标轴、百分比、数据标签（这些由 PowerPoint 原生元素承担）",
        "与资料无关的具体产品、人物、地点、设备或品牌事实",
        "大面积纯金铺底；不要让暗黑视觉替代正文的蓝白可编辑布局",
    ],
    "icon_language": [
        "圆形或六边形蓝底 + 白色线性语义图标徽章；关键节点可用金色底",
        "齿轮/工厂=设备，人员=组织，清单=标准，柱状图=数据，芯片=AI，警告=异常，硬币=费用，时钟=时间",
    ],
    "typography": [
        "封面主标题白色特粗，副标题与品牌语金色；浅色页标题深墨 #1E2C4C 加粗，分区小标题深蓝 #1B4FC0",
        "关键数字使用 #D9A23B 粗体并放大；正文 #1E2C4C，注释与页脚 #567087",
        "中文优先 Noto Sans SC / Microsoft YaHei，英文与数字优先 Aptos",
    ],
}


def image_style_block(style: dict[str, Any]) -> str:
    """Render the default/declared image-style contract into prompt text.

    This is what makes "用户没有要求使用什么风格时，默认使用此图片风格" a hard
    constraint on every generated illustration rather than a suggestion.
    """
    spec = style.get("image_style") or {}
    if not isinstance(spec, dict) or not spec:
        spec = DEFAULT_IMAGE_STYLE
    name = str(spec.get("style_name") or DEFAULT_IMAGE_STYLE["style_name"])
    language = [str(x) for x in (spec.get("language") or DEFAULT_IMAGE_STYLE["language"]) if str(x).strip()]
    avoid = [str(x) for x in (spec.get("must_avoid") or DEFAULT_IMAGE_STYLE["must_avoid"]) if str(x).strip()]
    icons = [str(x) for x in (spec.get("icon_language") or []) if str(x).strip()]
    parts = [f"图片风格（默认硬约束，用户未指定其他风格时必须遵守）——{name}："]
    parts.extend(f"{i}. {line}；" for i, line in enumerate(language, 1))
    if icons:
        parts.append("图标语言：" + "；".join(icons) + "。")
    if avoid:
        parts.append("禁止：" + "；".join(avoid) + "。")
    return "".join(parts)



def visual_zone_for(slide_type: str, style: dict[str, Any]) -> str:
    for recipe in style.get("layout_recipes") or []:
        if str(recipe.get("slide_type")) == slide_type and recipe.get("visual_zone"):
            return str(recipe["visual_zone"])
    return "right-or-full-bleed" if slide_type in {"statement", "content"} else "centered-main-visual"


def image_exists(slide: dict[str, Any], base_dir: Path) -> bool:
    raw = slide.get("image")
    if not raw:
        return False
    path = Path(str(raw)).expanduser()
    if not path.is_absolute():
        path = base_dir / path
    return path.exists() and path.is_file()


def choose_kind(slide: dict[str, Any], deck: dict[str, Any]) -> str:
    stype = str(slide.get("type") or "content")
    domain = str((deck.get("planning") or {}).get("domain") or "")
    mode = str(deck.get("mode") or "")
    if domain == "energy-operations" and stype in {"cover", "section", "content", "statement", "summary", "closing"}:
        return "industrial_operations_scene"
    if mode == "product" and stype in {"cover", "content", "statement", "image_feature"}:
        return "product_scenario"
    if mode == "training" and stype in {"content", "process", "timeline", "section"}:
        return "teaching_explainer"
    return KIND_BY_TYPE.get(stype, "editorial_explainer")


def make_prompt(slide: dict[str, Any], deck: dict[str, Any], style: dict[str, Any], kind: str, ratio: str, analysis_ctx: dict[str, Any], route: dict[str, Any]) -> str:
    title = compact(slide.get("title"), 70)
    context = slide_text(slide)
    zone = visual_zone_for(str(slide.get("type") or "content"), style)
    terms = semantic_terms(context)
    source_files = [x for x in analysis_ctx.get("files", []) if x]
    dataset_hint = "；".join(f"{d.get('name') or d.get('source_file')}[{', '.join(d.get('columns') or [])}]" for d in analysis_ctx.get("datasets", [])[:5])
    evidence = "；".join(analysis_ctx.get("findings", [])[:5])
    text_evidence = "；".join(f"{x.get('source')}: {x.get('excerpt')}" for x in analysis_ctx.get("text_evidence", [])[:3])
    engine = route.get("engine", "architecture_blueprint")
    structure = route.get("semantic_structure", "text_scene")
    structure_rule = structure_instruction(structure)
    ref = route.get("reference_policy") or {}
    reference_note = ""
    if ref.get("required"):
        reference_note = (
            f"生成前先核对具体实体参考：{ref.get('reason', '')}"
            f"建议检索：{'；'.join(ref.get('queries') or [])}。只保留稳定外观、关键部件与正确结构，不照抄参考图版式。"
        )

    common = (
        f"页面主题：{title}。内容语境：{context}。画面比例 {ratio}，视觉落位 {zone}。"
        f"资料来源文件：{', '.join(source_files[:8])}。资料关键字段/主题：{dataset_hint}。"
        f"资料证据摘要：{evidence}。资料正文关键摘录：{text_evidence}。页面语义关键词：{', '.join(terms)}。"
        f"语义结构：{structure}。{structure_rule}{reference_note}"
        f"{image_style_block(style)}"
        "必须体现页面核心结论，不得加入资料中不存在的具体产品、人物、地点、数字、品牌事实或因果。"
        "主体完整，四周保留裁切安全区。只生成视觉素材，不画 PPT 标题、页眉、页脚、页码、水印或装饰边框。"
        "不要生成任何中文或英文标签；中文标签、箭头文字、来源和数据由 PowerPoint 原生可编辑元素叠加。"
    )

    if engine == "material_illustration":
        return (
            f"为中文商务 PowerPoint 生成一张 {kind} 类型的材质解释插图。{common}"
            f"在遵守上述默认图片风格的前提下，采用干净的编辑型 2.5D/柔和立体材质语言：实体边缘清晰、轻微体积、"
            "柔和阴影、圆润但不过度玩具化，像高质量商业科普插画而不是照片或复杂 3D 海报。"
            "优先画真实业务对象、关键部件、操作关系或场景动作；少用泛化图标墙。"
            "若页面涉及数据，只用场景表达趋势/关系，绝不在位图中绘制精确柱形、坐标轴、百分比、数值或数据标签。"
            "避免暗黑霓虹、过度玻璃拟态、过多发光、夸张卡通、堆叠无关物体。"
        )

    if engine == "native_ppt":
        return (
            f"该页优先使用 PowerPoint 原生可编辑视觉，不应生成承载核心信息的位图。{common}"
            "若必须补充图片，只允许生成不承载精确数据的轻量背景/情境辅助图。"
        )

    # architecture_blueprint is the package's default system/process visual grammar.
    return (
        f"为中文商务 PowerPoint 生成一张 {kind} 类型解释插图。{common}"
        f"{architecture_tail(style)}"
    )


def architecture_tail(style: dict[str, Any]) -> str:
    """Style-aware tail for the ``architecture_blueprint`` engine.

    The engine name is historical: v2.4 routes the fused default
    (``wspm-dual-report``), the prior Keynote fusion, and the legacy
    ``blue-icon-dashboard`` through it.
    The tail must therefore follow the *active* style instead of hard-coding
    the v2.2 blue/white grammar — otherwise a prompt carries both the new
    「深色页画布用近黑深蓝 #020C1E」 rule and the contradicting
    「浅灰/白底……不要霓虹暗黑」 rule at once.
    """
    image_style = style.get("image_style") or {}
    engine = str(image_style.get("engine_default") or "")
    is_fused = str(style.get("visual_style") or "") in {"wspm-dual-report", "keynote-gold-navy"} or engine == "dark_navy_gold_tech"

    if is_fused:
        # Palette is already stated in image_style_block() above; only add the
        # structural grammar so the two blocks do not fight each other.
        return (
            "沿用上述双报告蓝色科技视觉语法：2D 矢量科技商务插画，模块化系统、数据流、节点、数据库、文件、"
            "业务图标等抽象隐喻；深色页（封面/章节/标语）以近黑深蓝铺底 + 蓝色辉光 + 斜向光带，"
            "浅色页（正文/图表/KPI）以纯白画布 + 浅蓝细边框圆角模块承载。"
            "线条细而清晰，圆角模块、轻边框、层次规整，信息密度中高但不杂乱。"
            "关系线必须服务语义，不画无意义网状连线；不要写实照片感。"
            "若页面涉及精确数据，位图只解释业务语境，精确图表必须由 PowerPoint 原生图表承担。"
        )

    return (
        f"严格参考蓝白图标看板视觉：浅灰/白底，深海军蓝 {style['primary']}，中蓝 {style['accent']}，"
        "辅以青绿色、少量紫色或橙色；2D 矢量科技商务插画，模块化系统、数据流、节点、数据库、文件、"
        "业务图标等抽象隐喻，图标以实心蓝底圆形徽章 + 白色线性图标呈现。"
        "线条细而清晰，圆角模块、轻边框、层次规整，信息密度中高但不杂乱。"
        "关系线必须服务语义，不画无意义网状连线；不要霓虹暗黑，不要写实照片感。"
        "若页面涉及精确数据，位图只解释业务语境，精确图表必须由 PowerPoint 原生图表承担。"
    )


def find_asset(asset_dir: Path | None, slide_no: int, expected_name: str) -> Path | None:
    if not asset_dir or not asset_dir.exists():
        return None
    exact = asset_dir / expected_name
    if exact.exists() and exact.is_file():
        return exact.resolve()
    prefixes = [f"slide-{slide_no:02d}", f"slide_{slide_no:02d}", f"visual-{slide_no:02d}", f"visual_{slide_no:02d}"]
    candidates = [p for p in asset_dir.rglob("*") if p.is_file() and p.suffix.lower() in IMAGE_EXTS]
    for prefix in prefixes:
        match = next((p for p in candidates if p.stem.lower().startswith(prefix.lower())), None)
        if match:
            return match.resolve()
    return None


def relative_asset(path: Path, spec_dir: Path) -> str:
    try:
        return path.relative_to(spec_dir).as_posix()
    except ValueError:
        return str(path)


def apply_asset(slide: dict[str, Any], asset: Path, spec_dir: Path, item: dict[str, Any]) -> None:
    """Bind a generated image to the slide while keeping its semantic type.

    Keeping the original page type lets the renderer place the image inside the
    bespoke layout for that role (cover hero panel, section side panel, content
    right zone, cards feature panel, closing action rail, etc.). The renderer's
    image-or-filler fallback still guarantees no blank space when no asset exists.
    """
    labels = slide.get("visual_labels", item.get("editable_labels") or [])
    slide["image"] = relative_asset(asset, spec_dir)
    slide["visual_asset"] = slide["image"]
    slide["visual_request_id"] = item["id"]
    slide["visual_labels"] = labels


def select_slides(deck: dict[str, Any], base_dir: Path, max_images: int) -> list[tuple[int, dict[str, Any]]]:
    candidates = []
    for index, slide in enumerate(deck.get("slides") or [], 1):
        stype = str(slide.get("type") or "content")
        if stype not in ELIGIBLE_TYPES or image_exists(slide, base_dir):
            continue
        if not slide_text(slide):
            continue
        candidates.append((PRIORITY.get(stype, 0), index, slide))
    candidates.sort(key=lambda x: (-x[0], x[1]))
    chosen: list[tuple[int, dict[str, Any]]] = []
    for _, index, slide in candidates:
        if len(chosen) >= max_images:
            break
        if any(abs(index - existing_index) == 1 for existing_index, _ in chosen) and len(candidates) > max_images:
            continue
        chosen.append((index, slide))
    if len(chosen) < min(max_images, len(candidates)):
        used = {x[0] for x in chosen}
        for _, index, slide in candidates:
            if len(chosen) >= max_images:
                break
            if index not in used:
                chosen.append((index, slide))
    return sorted(chosen, key=lambda x: x[0])


def main() -> int:
    parser = argparse.ArgumentParser(description="规划 PPT 配图提示词并绑定宿主生成的图片")
    parser.add_argument("--spec", required=True, help="输入 deck_spec.json")
    parser.add_argument("--analysis", default="", help="可选 analysis.json")
    parser.add_argument("--output", required=True, help="输出 image_plan.json")
    parser.add_argument("--output-spec", default="", help="写入带配图状态的 deck_spec；可与 --spec 相同")
    parser.add_argument("--assets-dir", default="", help="宿主图片生成工具输出目录")
    parser.add_argument("--mode", choices=["off", "plan", "auto", "assets"], default="auto")
    parser.add_argument("--max-images", type=int, default=8)
    args = parser.parse_args()

    spec_path = Path(args.spec).expanduser().resolve()
    deck = json.loads(spec_path.read_text(encoding="utf-8"))
    spec_dir = spec_path.parent
    asset_dir = Path(args.assets_dir).expanduser().resolve() if args.assets_dir else None
    style = style_context(deck)
    analysis_ctx = source_context(json.loads(Path(args.analysis).read_text(encoding="utf-8")) if args.analysis and Path(args.analysis).exists() else {})
    selected = [] if args.mode == "off" else select_slides(deck, spec_dir, max(0, args.max_images))
    items: list[dict[str, Any]] = []
    applied = 0

    route_counts = {"native_ppt": 0, "architecture_blueprint": 0, "material_illustration": 0}
    structure_counts: dict[str, int] = {}
    routed_native: list[dict[str, Any]] = []

    for slide_no, slide in selected:
        page_context = page_source_context(slide, analysis_ctx)
        stype = str(slide.get("type") or "content")
        kind = choose_kind(slide, deck)
        ratio = RATIO_BY_TYPE.get(stype, "16:9")
        route = route_visual(slide, deck, style)
        engine = str(route.get("engine") or "architecture_blueprint")
        structure = str(route.get("semantic_structure") or "text_scene")
        route_counts[engine] = route_counts.get(engine, 0) + 1
        structure_counts[structure] = structure_counts.get(structure, 0) + 1
        labels = labels_for(slide)

        # Exact-data/native routes stay editable and do not consume an image-generation slot.
        if engine == "native_ppt":
            slide["visual_request"] = {
                "id": f"visual-{slide_no:02d}", "kind": kind, "engine": engine,
                "semantic_structure": structure, "label_mode": "native_overlay",
                "precision_mode": route.get("precision_mode"), "status": "native",
            }
            routed_native.append({"slide": slide_no, "title": compact(slide.get("title"), 70), **slide["visual_request"]})
            continue

        expected = f"slide-{slide_no:02d}-{engine}-{structure}.png"
        item = {
            "id": f"visual-{slide_no:02d}",
            "slide": slide_no,
            "slide_type": stype,
            "title": compact(slide.get("title"), 70),
            "kind": kind,
            "engine": engine,
            "semantic_structure": structure,
            "label_mode": "native_overlay",
            "precision_mode": route.get("precision_mode"),
            "reference_policy": route.get("reference_policy") or {},
            "aspect_ratio": ratio,
            "recommended_size": SIZE_BY_RATIO[ratio],
            "expected_filename": expected,
            "prompt": make_prompt(slide, deck, style, kind, ratio, page_context, route),
            "source_evidence": {"files": page_context["files"][:8], "findings": page_context["findings"][:5], "semantic_terms": semantic_terms(slide_text(slide))},
            "match_requirements": [
                "必须体现页面核心结论",
                "必须与资料中的业务对象/行业场景一致",
                "不得加入资料中不存在的具体产品、人物、地点、数字或品牌事实",
                "若页面为数据页，视觉只表达趋势/关系，不虚构数据",
                "若 reference_policy.required=true，生成前必须先核对稳定视觉特征与关键部件",
                "图内不承载中文标签、来源或精确数据，均由 PowerPoint 原生元素承担",
            ],
            "negative_prompt": "乱码、错误文字、伪造数字、错误坐标轴、标题、页脚、页码、水印、复杂边框、低清晰度、过度装饰、主体被裁切、无意义连接线、风格与模板冲突",
            "editable_labels": labels,
            "visual_zone": visual_zone_for(stype, style),
            "asset": None,
            "status": "planned",
            "illustration_required": True,
            "illustration_style": "material-explainer" if engine == "material_illustration" else "architecture-diagram",
            "qa_checklist": [
                "主体和关键部件完整，安全区内无重要元素被裁切",
                "画面能直接解释本页核心结论，不只是装饰",
                "无错误中文/英文、伪造数字、错误坐标轴或标签指向",
                "具体设备/产品/标准视觉与参考核对结果一致",
                "缩小到实际幻灯片尺寸后仍能一眼看懂主关系",
            ],
        }
        asset = None if args.mode == "plan" else find_asset(asset_dir, slide_no, expected)
        if asset:
            item["asset"] = str(asset)
            item["status"] = "applied"
            apply_asset(slide, asset, spec_dir, item)
            applied += 1
        slide["visual_request"] = {k: item[k] for k in ("id", "kind", "engine", "semantic_structure", "label_mode", "precision_mode", "aspect_ratio", "expected_filename", "editable_labels", "status")}
        items.append(item)

    status = "off" if args.mode == "off" else "applied" if items and applied == len(items) else "partially_applied" if applied else "planned"
    plan = {
        "status": status,
        "mode": args.mode,
        "provider": "host-imagegen",
        "spec": str(spec_path),
        "assets_dir": str(asset_dir) if asset_dir else "",
        "style_context": style,
        "image_style_contract": style.get("image_style") or DEFAULT_IMAGE_STYLE,
        "default_image_style_rule": "用户未指定其他图片风格时，全部生成图片必须遵守 image_style_contract；用户明确指定风格时以用户为准。",
        "source_context": analysis_ctx,
        "planned_count": len(items),
        "applied_count": applied,
        "pending_count": len(items) - applied,
        "routing_summary": {"engine_counts": route_counts, "structure_counts": structure_counts, "native_routes": routed_native},
        "items": items,
        "generation_instructions": [
            "先查看每项 engine 与 semantic_structure：系统/流程优先 architecture_blueprint，机制/设备/产品可使用 material_illustration，精确数据保留 native_ppt。",
            "用户未指定图片风格时，必须按 image_style_contract 生成（双报告蓝色工业科技视觉）；用户明确指定风格时才覆盖。",
            "reference_policy.required=true 时，宿主应先从用户资料或可信外部来源核对实体稳定特征，再生成图片，并把参考记录写入 reference_policy.evidence。",
            "使用宿主 imagegen/GPT-Image 能力逐项生成图片。",
            "按 expected_filename 保存到 assets_dir，不要把中文/英文标签、精确数据或来源画进位图。",
            "再次运行流水线并传入 --visual-assets-dir，图片会自动绑定到对应页面。",
            "中文标签由 PowerPoint 原生文本框叠加；精确图表由 PowerPoint 原生图表承担。",
            "生成后执行 visual_qa.py，并由具备视觉理解能力的宿主按 qa_checklist 做语义复核。",
        ],
    }
    deck["visuals"] = {
        "mode": args.mode,
        "provider": "host-imagegen",
        "plan": Path(args.output).expanduser().resolve().name,
        "planned_count": len(items),
        "applied_count": applied,
        "pending_count": len(items) - applied,
        "native_label_overlay": True,
        "semantic_routing": True,
        "image_style": str((style.get("image_style") or DEFAULT_IMAGE_STYLE).get("style_name") or "双报告蓝色工业科技视觉"),
        "engine_counts": route_counts,
    }

    output = Path(args.output).expanduser().resolve()
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(json.dumps(plan, ensure_ascii=False, indent=2), encoding="utf-8")
    if args.output_spec:
        output_spec = Path(args.output_spec).expanduser().resolve()
        output_spec.parent.mkdir(parents=True, exist_ok=True)
        output_spec.write_text(json.dumps(deck, ensure_ascii=False, indent=2), encoding="utf-8")
    print(str(output))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
