#!/usr/bin/env python3
"""Expand an approved framework_spec.json into deck_spec.json.

The host AI is expected to enrich ``framework_spec.json`` after user approval. This
script preserves any AI-written detailed fields and provides a conservative fallback
when they are absent, so the package remains runnable without an external model API.
"""
from __future__ import annotations

import argparse
import json
import math
import re
from pathlib import Path
from typing import Any

from draft_spec import load_template_style
from style_engine import choose_style, style_profile

def _items(points: list[str]) -> list[dict[str, str]]:
    out = []
    for raw in points:
        text = str(raw).strip()
        if not text:
            continue
        label, sep, detail = text.partition("：")
        if sep and 2 <= len(label) <= 14 and detail:
            out.append({"title": label, "body": detail})
        else:
            out.append({"title": "", "body": text})
    return out


def _fmt_num(value: float) -> str:
    return f"{int(value):,}" if value.is_integer() else format(value, ",.8g")


def _chart_facts(data: dict[str, Any]) -> tuple[str, list[str]]:
    labels = [str(c) for c in data.get("categories") or []]
    series = data.get("series") or []
    if not labels or not series:
        return "", []
    # A single series can support a conclusion without guessing which one is primary.
    if len(series) != 1:
        return "", []
    metric = str(series[0].get("name") or data.get("y_axis") or "数值")
    unit = str(data.get("unit") or "")
    bracket = re.fullmatch(r"(.+?)[（(]([^（）()]+)[）)]", metric)
    if bracket and re.fullmatch(r"(?:[亿万千百]?(?:元|件|吨|瓶|箱|家|人|单|台|次)|%|kWh|kg|t|L|m³|分钟|小时|天)", bracket[2], re.I):
        metric = bracket[1]
        unit = unit or bracket[2]
    observations = [
        (label, float(v)) for label, v in zip(labels, series[0].get("values") or [])
        if isinstance(v, (int, float)) and not isinstance(v, bool) and math.isfinite(v)
    ]
    if not observations:
        return "", []
    trend = str(data.get("kind") or "") in {"line", "area"}
    kind = str(data.get("kind") or "")
    if kind not in {"line", "area", "bar", "column", "bar_h"}:
        return "", []
    fmt = lambda v: _fmt_num(v) + unit
    high = max(observations, key=lambda item: item[1])
    low = min(observations, key=lambda item: item[1])
    if trend:
        first, last = observations[0], observations[-1]
        difference = last[1] - first[1]
        sign = "上升" if difference > 0 else "下降" if difference < 0 else "持平"
        title = f"{metric}从 {fmt(first[1])} 变为 {fmt(last[1])}"
        if len(observations) == 1:
            title = f"{first[0]} {metric}为 {fmt(first[1])}"
        elif difference and unit == "%":
            title = f"{metric}{sign} {_fmt_num(abs(difference))} 个百分点"
        elif difference and first[1] > 0:
            title = f"{metric}{sign} {abs(difference / first[1]):.1%}"
        facts = [f"{first[0]} 为 {fmt(first[1])}，{last[0]} 为 {fmt(last[1])}"]
        if high[0] not in {first[0], last[0]}:
            facts.append(f"{high[0]} 达到期内峰值 {fmt(high[1])}")
        if low[0] not in {first[0], last[0]}:
            facts.append(f"{low[0]} 为期内低点 {fmt(low[1])}")
    else:
        title = f"{high[0]}的{metric}为 {fmt(high[1])}" if high[1] == low[1] else f"{high[0]}的{metric}最高，为 {fmt(high[1])}"
        facts = [] if high[1] == low[1] else [f"{low[0]}最低，为 {fmt(low[1])}"]
    return title, facts


def _source_coverage(slides: list[dict[str, Any]], source_names: list[str]) -> dict[str, Any]:
    represented: set[str] = set()
    for slide in slides:
        if slide.get("type") in {"cover", "agenda", "section"}:
            continue
        src = str(slide.get("source") or "")
        for name in source_names:
            if name and (name in src or Path(name).stem in src):
                represented.add(name)
    missing = [name for name in source_names if name not in represented]
    return {
        "source_file_count": len(source_names),
        "represented_source_count": len(represented),
        "represented_sources": sorted(represented),
        "unrepresented_sources": missing,
        "coverage_ratio": round(len(represented) / max(1, len(source_names)), 3),
    }


def expand_slide(frame: dict[str, Any]) -> dict[str, Any]:
    stype = str(frame.get("type") or "content")
    title = str(frame.get("final_title") or frame.get("working_title") or "内容要点")
    points = [str(x) for x in (frame.get("detailed_points") or frame.get("key_points") or [])]
    detailed = frame.get("detailed_content") if isinstance(frame.get("detailed_content"), dict) else {}
    slide: dict[str, Any] = {
        "type": stype,
        "layout": str(frame.get("layout_id") or "auto"),
        "title": title,
        "source": detailed.get("source") or frame.get("source") or "",
        "speaker_notes": detailed.get("speaker_notes") or frame.get("speaker_notes") or "",
        "framework_positioning": frame.get("positioning") or "",
        "illustration_direction": frame.get("illustration_direction") or "",
    }

    # Host AI can write any of these fields; they always win over fallback content.
    for key in ("subtitle", "key_message", "body", "bullets", "items", "left", "right", "rows", "columns", "matrix", "insights", "captions", "images", "image",
                "conclusion", "flow", "kpi_items", "chart_kind", "chart_data", "chart_evidence", "left_title", "right_title", "eyebrow_en", "visual_labels"):
        if key in detailed:
            slide[key] = detailed[key]
        elif key in frame and key not in {"source"}:
            slide[key] = frame[key]

    if stype == "cover":
        slide.setdefault("subtitle", frame.get("subtitle") or "")
    elif stype == "agenda":
        agenda = frame.get("agenda_items") or points
        slide.setdefault("items", [{"title": str(x)} if not isinstance(x, dict) else x for x in agenda[:6]])
    elif stype == "kpi":
        slide.setdefault("items", frame.get("kpi_items") or _items(points))
    elif stype in {"statement", "quote"}:
        slide.setdefault("key_message", points[0] if points else title)
        slide.setdefault("bullets", points[1:])
    elif stype in {"cards", "summary", "closing", "process", "timeline", "matrix"}:
        slide.setdefault("items", _items(points))
    elif stype == "comparison" and not (slide.get("left") and slide.get("right")):
        slide["type"] = "content"
        slide.setdefault("bullets", points)
    elif stype == "chart":
        chart_ref = frame.get("chart_ref") or {}
        slide.setdefault("chart_data", chart_ref.get("chart_data") or {})
        if chart_ref.get("image"):
            slide.setdefault("image", chart_ref["image"])
        summary, facts = _chart_facts(slide["chart_data"])
        if summary and not (frame.get("final_title") or detailed.get("key_message")):
            slide["title"] = summary
            slide.setdefault("subtitle", title)
        insights = facts or ([chart_ref["description"]] if chart_ref.get("description") else [])
        slide.setdefault("insights", insights + (chart_ref.get("companion_insights") or []))
        slide.setdefault("chart_kind", str((slide.get("chart_data") or {}).get("kind") or ""))
        if chart_ref.get("evidence"):
            slide.setdefault("chart_evidence", chart_ref["evidence"])
    elif stype in {"content", "text"}:
        slide.setdefault("bullets", points)
    return slide


def main() -> int:
    p = argparse.ArgumentParser(description="把已确认框架扩展为 deck_spec.json")
    p.add_argument("--framework", required=True)
    p.add_argument("--analysis", default="")
    p.add_argument("--output", required=True)
    p.add_argument("--approved", action="store_true")
    p.add_argument("--internal", action="store_true", help="使用内部详稿直接生成")
    p.add_argument("--style", default="wspm-dual-report")
    p.add_argument("--template-style", default="")
    args = p.parse_args()
    if not (args.approved or args.internal):
        raise SystemExit("框架尚未确认：请在用户确认方向后使用 --approved。")

    framework_path = Path(args.framework).expanduser().resolve()
    fw = json.loads(framework_path.read_text(encoding="utf-8"))
    analysis: dict[str, Any] = {}
    if args.analysis:
        analysis_path = Path(args.analysis).expanduser().resolve()
        if analysis_path.exists():
            try:
                analysis = json.loads(analysis_path.read_text(encoding="utf-8"))
            except Exception:
                analysis = {}
    authored_style = (fw.get("visual_contract") or {}).get("reference_style") or {}
    ref_style = load_template_style(args.template_style) or authored_style
    requested_style = str(ref_style.get("style_id") or (fw.get("visual_contract") or {}).get("style_id") or args.style)
    style_id = choose_style(requested_style, mode=fw.get("mode") or "report", audience=fw.get("audience") or "",
                            purpose=fw.get("purpose") or "", title=fw.get("title") or "", text="")
    profile = style_profile(style_id)
    palette = ref_style.get("palette") or {
        "primary": "0042AB", "accent": "2B7CD3", "background": "FFFFFF", "surface": "FFFFFF",
        "text": "1F2A37", "muted": "5A6472", "border": "C9DCF5", "positive": "22A58B", "negative": "E05252", "highlight": "F26A0D",
        "soft": "EDF4FC", "soft2": "F6FAFE",
    }
    fonts = {**(ref_style.get("fonts") or {}), **(authored_style.get("fonts") or {})}
    hints = ref_style.get("render_hints") or {}
    layout_bias = (ref_style.get("layout_signals") or {}).get("preferred_layouts") or profile.get("layout_bias") or {}

    slides = [expand_slide(s) for s in (fw.get("slides") or [])]
    for slide in slides:
        if slide.get("image"):
            slide["image"] = str((framework_path.parent / str(slide["image"])).resolve())
        if slide.get("images"):
            slide["images"] = [str((framework_path.parent / str(item)).resolve()) for item in slide["images"]]
        if slide.get("source"):
            slide["speaker_notes"] = (str(slide.get("speaker_notes") or "").strip() + "\n\n资料来源：" + str(slide["source"])).strip()
    source_names = [str(x) for x in (fw.get("source_files") or []) if str(x)]
    if not source_names:
        source_names = [str(x.get("name") or "") for x in (analysis.get("input_files") or []) if str(x.get("name") or "")]
    coverage = _source_coverage(slides, source_names)
    deck = {
        "schema_version": 2,
        "title": fw.get("title") or "智能演示文稿",
        "subtitle": fw.get("subtitle") or "",
        "author": fw.get("author") or "",
        "audience": fw.get("audience") or "",
        "purpose": fw.get("purpose") or "",
        "date": fw.get("date") or "",
        "mode": fw.get("mode") or "report",
        "planning": {
            "target_pages": fw.get("target_pages") or len(slides),
            "actual_pages": len(slides),
            "target_pages_explicit": bool(fw.get("target_pages_explicit")),
            "domain": fw.get("domain") or "general",
            "style_id": style_id,
            "style_name": (fw.get("visual_contract") or {}).get("style_name") or profile.get("display_name"),
            "framework_approved": args.approved,
            "framework_source": str(framework_path),
            "content_expansion": "AI 详写优先；缺失字段使用保守回退文本",
        },
        "theme": {
            "name": profile.get("theme_name") or "wspm-dual-report",
            "visual_style": style_id,
            "style_name": (fw.get("visual_contract") or {}).get("style_name") or profile.get("display_name"),
            "density": hints.get("density") or profile.get("density") or "dense-structured",
            "header_variant": hints.get("header_variant") or "reference-band",
            "footer_mode": hints.get("footer_mode") or "minimal-source",
            "decorative_mode": hints.get("decorative_mode") or "architecture-reference",
            "layout_bias": layout_bias,
            "custom_colors": palette,
            "font_cn": fonts.get("font_cn") or "Microsoft YaHei",
            "font_en": fonts.get("font_en") or "Arial",
            "template_style": ref_style,
        },
        "provenance": {
            "analysis_status": analysis.get("status", "unknown"),
            "source_files": source_names,
            "source_coverage": coverage,
            "capability_boundaries": analysis.get("capability_boundaries", []),
            "manual_review_required": bool(fw.get("manual_review_required")) or bool(analysis.get("manual_review_required")),
            "framework_user_confirmed": args.approved,
        },
        "slides": slides,
    }
    out = Path(args.output).expanduser().resolve(); out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(deck, ensure_ascii=False, indent=2), encoding="utf-8")
    print(str(out))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
