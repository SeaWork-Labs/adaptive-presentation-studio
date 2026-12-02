#!/usr/bin/env python3
"""Semantic visual router for Adaptive Presentation Studio.

The router decides two independent things:
1) which visual engine should express the slide (native PPT / architecture / material illustration),
2) which semantic structure best explains the content (pipeline / cycle / mechanism / etc.).

This module is intentionally original and self-contained. It does not bundle or import
third-party skill source files.
"""
from __future__ import annotations

import re
from typing import Any

ENGINES = {"native_ppt", "architecture_blueprint", "material_illustration"}
STRUCTURES = {
    "pipeline",
    "cycle",
    "hub_spoke",
    "before_after",
    "layer_stack",
    "mechanism",
    "data_scene",
    "text_scene",
    "relationship_network",
}

CYCLE_TERMS = ("闭环", "循环", "复盘", "持续改进", "迭代", "pdca", "反馈回路", "回流")
PIPELINE_TERMS = ("流程", "步骤", "阶段", "路径", "实施", "推进", "roadmap", "workflow", "先", "再", "最后")
HUB_TERMS = ("中心", "围绕", "辐射", "协同", "连接", "生态", "角色", "触点", "一体化")
BEFORE_AFTER_TERMS = ("前后", "改造前", "改造后", "现状", "目标", "过去", "未来", "对比", "vs", "提升前", "提升后")
LAYER_TERMS = ("分层", "层级", "底座", "平台层", "应用层", "数据层", "能力层", "基础层", "上层", "下层")
MECHANISM_TERMS = ("原理", "机制", "如何工作", "作用机制", "构造", "结构", "组成", "工作原理", "为什么", "因果")
DATA_TERMS = ("趋势", "指标", "同比", "环比", "占比", "增长", "下降", "kpi", "数据", "数值", "统计", "%", "率")
SYSTEM_TERMS = ("系统", "平台", "架构", "模块", "接口", "数据流", "上下游", "数据库", "中台", "集成", "网络")
MATERIAL_TERMS = (
    "设备", "装置", "产品", "零件", "部件", "喷淋", "洗眼", "锅炉", "配电", "阀门", "泵", "传感器", "仪器",
    "实验室", "生产线", "食品", "软糖", "包装", "容器", "货架", "用户场景", "使用场景", "现场", "工位", "人体",
)
REFERENCE_TERMS = (
    "设备", "装置", "仪器", "标准", "国标", "结构", "构造", "型号", "产品", "文物", "建筑", "物种", "实验", "喷淋", "洗眼",
)


def _blob(slide: dict[str, Any]) -> str:
    parts: list[str] = []
    for key in ("title", "key_message", "body", "subtitle", "eyebrow"):
        if slide.get(key):
            parts.append(str(slide[key]))
    for value in slide.get("bullets") or []:
        parts.append(str(value))
    for item in slide.get("items") or []:
        if isinstance(item, dict):
            for key in ("title", "body", "value", "label"):
                if item.get(key):
                    parts.append(str(item[key]))
        elif item:
            parts.append(str(item))
    return " ".join(parts).strip()


def _contains_any(text: str, terms: tuple[str, ...]) -> bool:
    low = text.lower()
    return any(term.lower() in low for term in terms)


def _has_exact_data(slide: dict[str, Any], text: str) -> bool:
    if slide.get("chart_data") or slide.get("table") or slide.get("data"):
        return True
    # Multiple explicit values strongly suggest that the accurate visual should stay native/editable.
    numeric_tokens = re.findall(r"(?<![A-Za-z])[-+]?\d+(?:\.\d+)?\s*(?:%|％|万|亿|元|人|吨|kg|kwh|mwh|℃|天|小时|次)?", text, re.I)
    return len(numeric_tokens) >= 3 and _contains_any(text, DATA_TERMS)


def choose_structure(slide: dict[str, Any]) -> str:
    text = _blob(slide)
    stype = str(slide.get("type") or "content").lower()
    if stype == "timeline":
        return "pipeline"
    if stype == "comparison" or _contains_any(text, BEFORE_AFTER_TERMS):
        return "before_after"
    if _contains_any(text, CYCLE_TERMS):
        return "cycle"
    if stype == "process" or _contains_any(text, PIPELINE_TERMS):
        return "pipeline"
    if _contains_any(text, LAYER_TERMS):
        return "layer_stack"
    if _contains_any(text, MECHANISM_TERMS):
        return "mechanism"
    if stype in {"matrix"} or _contains_any(text, SYSTEM_TERMS):
        return "relationship_network"
    if _contains_any(text, HUB_TERMS):
        return "hub_spoke"
    if _contains_any(text, DATA_TERMS):
        return "data_scene"
    return "text_scene"


def choose_engine(slide: dict[str, Any], deck: dict[str, Any], style: dict[str, Any], structure: str) -> str:
    text = _blob(slide)
    stype = str(slide.get("type") or "content").lower()
    mode = str(deck.get("mode") or "").lower()
    theme = deck.get("theme") or {}
    explicit = str(theme.get("visual_engine") or (deck.get("visuals") or {}).get("engine_mode") or "adaptive").lower()

    aliases = {
        "native": "native_ppt", "native_ppt": "native_ppt",
        "architecture": "architecture_blueprint", "architecture_blueprint": "architecture_blueprint",
        "material": "material_illustration", "material_illustration": "material_illustration",
    }
    if explicit in aliases:
        return aliases[explicit]

    # Accuracy beats illustration: precise charts/tables remain native PPT.
    if stype in {"chart", "table"} or _has_exact_data(slide, text):
        return "native_ppt"

    # System/process semantics are better served by editable architecture grammar.
    if structure in {"pipeline", "layer_stack", "relationship_network", "hub_spoke", "cycle"}:
        return "architecture_blueprint"

    # Product, training mechanisms and physical equipment benefit from material explanation visuals.
    if mode in {"product", "training"} and structure in {"mechanism", "before_after", "text_scene", "data_scene"}:
        return "material_illustration"
    if _contains_any(text, MATERIAL_TERMS):
        return "material_illustration"

    # Preserve the package's fused navy/gold identity as the default fallback.
    if style.get("visual_style") in {"keynote-gold-navy", "blue-icon-dashboard", "architecture-blueprint-reference"}:
        return "architecture_blueprint"
    return "material_illustration" if structure in {"mechanism", "before_after", "text_scene"} else "architecture_blueprint"


def reference_policy(slide: dict[str, Any], engine: str) -> dict[str, Any]:
    text = _blob(slide)
    title = str(slide.get("title") or "").strip()
    standard_code = re.search(r"\b(?:GB/?T?|ISO|IEC|ASTM|EN|DIN|JIS)\s*[-—]?\s*[A-Z0-9.]+(?:[-—][0-9]+)?\b", text, re.I)
    model_code = re.search(r"\b[A-Z]{2,}[A-Z0-9-]{2,}\b", text)
    physical = _contains_any(text, REFERENCE_TERMS)
    required = bool(engine == "material_illustration" and (standard_code or physical or model_code))
    reason = ""
    if standard_code:
        reason = "涉及标准/规范编号，生成前应确认真实结构与术语。"
    elif physical:
        reason = "涉及具体设备、产品或实体结构，生成前应确认稳定视觉特征。"
    elif model_code:
        reason = "涉及具体型号/缩写实体，建议先核对外观与关键构成。"

    queries: list[str] = []
    if required:
        base = title or text[:60]
        queries = [
            f"{base} 官方 结构 示意图",
            f"{base} 关键部件 外观",
            f"{base} 技术要求 使用场景",
        ]
        if standard_code:
            queries.insert(0, f"{standard_code.group(0)} 官方 标准 技术要求")
    return {
        "required": required,
        "reason": reason,
        "queries": list(dict.fromkeys(q for q in queries if q))[:4],
        "evidence": [],
    }


def route_visual(slide: dict[str, Any], deck: dict[str, Any], style: dict[str, Any]) -> dict[str, Any]:
    structure = choose_structure(slide)
    engine = choose_engine(slide, deck, style, structure)
    ref = reference_policy(slide, engine)
    precision = "native_editable" if engine == "native_ppt" else "semantic_only"
    if structure == "data_scene" and engine != "native_ppt":
        precision = "context_only_no_exact_values"
    return {
        "engine": engine,
        "semantic_structure": structure,
        "reference_policy": ref,
        "label_mode": "native_overlay",
        "precision_mode": precision,
    }


def structure_instruction(structure: str) -> str:
    mapping = {
        "pipeline": "采用从左到右或从上到下的阶段路径，节点数量少而清晰，用方向关系表达先后。",
        "cycle": "采用闭环循环构图，3–5 个节点围绕中心，明确回到起点的反馈关系。",
        "hub_spoke": "采用中心辐射构图，核心对象居中，外围角色/能力以均衡连接关系展开。",
        "before_after": "采用左右前后对照构图，保持同一观察尺度，突出变化对象而非装饰差异。",
        "layer_stack": "采用自下而上的分层堆叠构图，层级边界清晰，体现承载与依赖关系。",
        "mechanism": "采用机制解释构图，核心实体居中，输入—作用—输出或部件—作用关系清楚。",
        "data_scene": "只用业务场景或抽象物体解释趋势与关系，不绘制精确坐标轴、数值、百分比或数据标签。",
        "relationship_network": "采用模块网络/上下游关系图，连接线少而准确，避免无意义网状装饰。",
        "text_scene": "采用单一主场景/主隐喻承载观点，主体明确，避免堆砌多个无关图标。",
    }
    return mapping.get(structure, mapping["text_scene"])
