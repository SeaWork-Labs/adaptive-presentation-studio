#!/usr/bin/env python3
"""Chart builder for Adaptive Presentation Studio.

The analysis stage already turns *tabular* files (xlsx / csv / tsv) into
editable PowerPoint charts. This module closes the remaining gap:

**when the user's material contains numbers in prose (Word / PDF / Markdown /
TXT), the deck must still get a real chart page instead of only bullets.**

It provides three things:

``build_charts_from_text(...)``
    Parse repeated ``label + value`` patterns out of text evidence and return
    chart specs in exactly the same shape as ``analyze_materials.create_charts``
    so the rest of the pipeline needs no special casing.

``build_chart_from_kpis(...)``
    Turn a KPI list into an editable comparison chart.

``ensure_charts(...)``
    Guarantee the minimum chart budget (5–7 pages ≥ 2 charts, 8+ pages ≥ 3)
    whenever numeric evidence exists at all.

All returned ``chart_data`` specs are PowerPoint-native editable data — no
bitmap is involved.
"""
from __future__ import annotations

import re
from pathlib import Path
from typing import Any

# --------------------------------------------------------------------------
# chart kinds understood by build_deck.add_native_chart
# --------------------------------------------------------------------------

SUPPORTED_KINDS: tuple[str, ...] = (
    "line",
    "area",
    "bar",
    "bar_h",
    "stacked_bar",
    "stacked_column",
    "column",
    "pie",
    "donut",
    "scatter",
    "bubble",
    "radar",
    "histogram",
)

KIND_ALIASES = {
    "line_chart": "line",
    "trend": "line",
    "column_chart": "column",
    "column_clustered": "column",
    "bar_chart": "bar",
    "bar_clustered": "bar",
    "horizontal_bar": "bar_h",
    "stackedbar": "stacked_bar",
    "stacked": "stacked_column",
    "doughnut": "donut",
    "xy": "scatter",
    "xy_scatter": "scatter",
    "radar_filled": "radar",
}

# kind -> (semantic icon, chart-page angle)
KIND_GUIDE: dict[str, tuple[str, str]] = {
    "line": ("chart_line", "趋势与周期变化"),
    "area": ("chart_line", "累计量与趋势强度"),
    "bar": ("chart_bar", "分类对比"),
    "bar_h": ("chart_bar", "分类排名对比"),
    "column": ("chart_bar", "分类对比"),
    "stacked_bar": ("layers", "结构拆解对比"),
    "stacked_column": ("layers", "结构拆解对比"),
    "pie": ("chart_pie", "构成占比"),
    "donut": ("chart_pie", "构成占比"),
    "scatter": ("search_data", "相关性与分布"),
    "bubble": ("search_data", "三维关系"),
    "radar": ("gauge", "多维能力对比"),
    "histogram": ("signal", "分布与离散度"),
}

# --------------------------------------------------------------------------
# text mining
# --------------------------------------------------------------------------

_SEG_SPLIT = re.compile(r"[，,；;、\n\r\|]+")
_NUM = re.compile(r"(-?\d+(?:\.\d+)?)")
_UNIT = re.compile(
    r"(万kWh|万kwh|万度|万立方米|万吨|万元|亿元|万m3|万|亿"
    r"|%|％|kWh|KWh|kwh|度|吨|kg|KG|公斤|元|台|个|次|小时|h|天|人|件|米|㎡|立方米|升|L|倍|分)"
)
_LABEL_CLEAN = re.compile(r"^[\s\-•·*\(\)（）\[\]【】第号\.]+|[\s:：=]+$")
_TIME_HINT = re.compile(r"(月|季度|Q[1-4]|年|周|日|期|阶段|step|第\d)", re.I)
_TIME_LABEL = re.compile(r"(\d{4}年|\d{1,2}月|\d{1,2}日|Q[1-4]|第\d{1,2}周|第\d{1,2}期|第\d{1,2}阶段|\d{1,2}季度)", re.I)
_NUMBERING = re.compile(r"^\d{1,2}[\.、\)]\s*")
_STRUCTURED = re.compile(r"[\u4e00-\u9fff]{2,12}[：:]\s*-?\d+(?:\.\d+)?")
_STOP_LABEL = re.compile(r"^(?:合计|总计|小计|平均|均值|总数|占比|同比|环比|其中|备注|说明|注)$")
_UNIT_TAIL = re.compile(
    r"(?:万kWh|万kwh|万度|万立方米|万吨|万元|亿元|万|亿|%|％|kWh|KWh|kwh|度|吨|kg|KG|公斤|元|台|个|次|小时|天|人|件|米|㎡|立方米|升|L|倍)+$"
)
# 比率型单位与绝对量单位不能混进同一条序列（否则「121.33万kWh」会和「降幅29.0%」画成一条线）。
_RATIO_UNITS = {"%", "％", "倍"}
_LEAD_STRIP_HEAD = re.compile(r"^(?:从|按|据|根据|在|就|对|由|经过|通过|本次|目前|其中)+")
_LEAD_STRIP_TAIL = re.compile(r"(?:看|来看|而言|来说|测算|计算|统计|分析|拆分|对比|情况|口径|说明|如下)+$")


def _lead_in(text: str) -> str:
    """Grab the short clause that introduces a numeric list, for chart titles.

    ``从月度用电看，1月用电 121.33 万kWh…`` -> ``月度用电``
    """
    head = str(text or "")
    match = _NUM.search(head)
    if match:
        head = head[: match.start()]
    parts = [p.strip() for p in _SEG_SPLIT.split(head) if p.strip()]
    if not parts:
        return ""
    lead = parts[0]
    lead = _LEAD_STRIP_HEAD.sub("", lead)
    lead = _LEAD_STRIP_TAIL.sub("", lead).strip()
    if not lead or len(lead) > 14 or _NUM.search(lead):
        return ""
    return lead


def _clean_label(raw: str) -> str:
    label = _LABEL_CLEAN.sub("", str(raw or "").strip())
    label = _NUMBERING.sub("", label).strip()
    label = _UNIT_TAIL.sub("", label).strip()
    return label[:16]


def _pick_value(segment: str) -> tuple[re.Match[str], str] | None:
    """Choose the value-bearing number in a fragment.

    Chinese business prose often leads with a period marker (``1月用电121.33``),
    so the *first* number is frequently part of the label. The value is the last
    number that carries a unit; failing that, the last number in the fragment.
    """
    matches = list(_NUM.finditer(segment))
    if not matches:
        return None
    with_unit: list[tuple[re.Match[str], str]] = []
    for match in matches:
        unit_match = _UNIT.match(segment[match.end():].lstrip())
        if unit_match:
            with_unit.append((match, unit_match.group(1)))
    if with_unit:
        return with_unit[-1]
    return matches[-1], ""


def extract_pairs(text: str) -> list[tuple[str, float, str]]:
    """Extract ``(label, value, unit)`` triples from a prose fragment."""
    pairs: list[tuple[str, float, str]] = []
    for segment in _SEG_SPLIT.split(str(text or "")):
        seg = segment.strip()
        if not seg:
            continue
        picked = _pick_value(seg)
        if not picked:
            continue
        match, unit = picked
        try:
            value = float(match.group(1))
        except ValueError:
            continue
        label = _clean_label(seg[: match.start()])
        if not label:
            label = _clean_label(seg[match.end():])
        if not label or _STOP_LABEL.match(label):
            continue
        pairs.append((label, value, unit))
    return pairs


def extract_series(text: str, min_points: int = 3) -> dict[str, Any] | None:
    """Return a chart-ready series extracted from prose, or ``None``.

    ``min_points`` guards against turning two loose numbers into a fake chart.
    """
    pairs = extract_pairs(text)
    if len(pairs) < min_points:
        return None
    # 单位一致性：只保留出现次数最多的单位，避免把比率值（降幅 29.0%）混进绝对量序列。
    unit_counts: dict[str, int] = {}
    for _, _, unit in pairs:
        unit_counts[unit] = unit_counts.get(unit, 0) + 1
    dominant = max(unit_counts.items(), key=lambda kv: (kv[1], bool(kv[0])))[0]
    if dominant:
        pairs = [p for p in pairs if p[2] == dominant]
    else:
        pairs = [p for p in pairs if not p[2]]
    if len(pairs) < min_points:
        return None
    labels: list[str] = []
    values: list[float] = []
    units: list[str] = []
    for label, value, unit in pairs:
        if label in labels:
            continue
        labels.append(label)
        values.append(value)
        units.append(unit)
    if len(labels) < min_points or len(set(labels)) < min_points:
        return None
    # A single identical value repeated is not a meaningful chart.
    if len(set(values)) == 1:
        return None
    # 用「多数标签是否带时间标记」判断趋势线，而不是全文子串命中：
    # 否则「黑白配线月均用电」里的「月」会被误判成时间轴。
    time_hits = sum(1 for label in labels if _TIME_LABEL.search(label))
    kind = "line" if time_hits >= max(2, int(len(labels) * 0.6)) else "bar"
    if kind == "line":
        compact: list[str] = []
        for label in labels:
            hit = _TIME_LABEL.search(label)
            compact.append(hit.group(1) if hit else label)
        if len(set(compact)) == len(compact):
            labels = compact
    unit = next((u for u in units if u), "")
    return {
        "kind": kind,
        "categories": labels,
        "series": [{"name": "数值" + (f"（{unit}）" if unit else ""), "values": values}],
        "x_axis": "周期" if kind == "line" else "分类",
        "y_axis": unit or "数值",
        "extracted_from": "text",
        "unit": unit,
        "lead": _lead_in(text),
    }


def text_candidates(analysis: dict[str, Any]) -> list[dict[str, Any]]:
    """Collect prose fragments worth mining for numeric series."""
    candidates: list[dict[str, Any]] = []
    for item in analysis.get("input_files") or []:
        if not isinstance(item, dict):
            continue
        text = str(item.get("text") or "")
        if len(text) < 12:
            continue
        candidates.append({
            "source_file": item.get("name") or item.get("path") or item.get("file") or "",
            "sheet": "",
            "text": text,
        })
    for item in analysis.get("global_findings") or []:
        candidates.append({"source_file": "资料结论", "sheet": "", "text": str(item)})
    for diag in analysis.get("diagnostics") or []:
        if isinstance(diag, dict) and diag.get("message"):
            candidates.append({"source_file": "资料说明", "sheet": "", "text": str(diag["message"])})
    return candidates


def build_charts_from_text(analysis: dict[str, Any], limit: int = 4) -> list[dict[str, Any]]:
    """Mine prose material for numeric series and return chart specs."""
    charts: list[dict[str, Any]] = []
    seen: set[tuple[str, ...]] = set()
    for candidate in text_candidates(analysis):
        if len(charts) >= limit:
            break
        # Mine per paragraph to keep unrelated numbers from being merged.
        for paragraph in re.split(r"[\n\r]+|(?<=[。！？!?])", candidate["text"]):
            if len(charts) >= limit:
                break
            series = extract_series(paragraph)
            if not series:
                continue
            signature = tuple(series["categories"])
            if signature in seen:
                continue
            seen.add(signature)
            kind = series["kind"]
            unit = series.get("unit") or ""
            values = series["series"][0]["values"]
            desc = (
                f"{series['categories'][0]}为{_fmt(values[0])}{unit}，"
                f"{series['categories'][-1]}为{_fmt(values[-1])}{unit}，"
                f"峰值{_fmt(max(values))}{unit}出现在{series['categories'][values.index(max(values))]}"
            )
            charts.append({
                "type": kind,
                "title": _title_from(series),
                "image": "",
                "description": desc,
                "x": series["x_axis"],
                "y": series["y_axis"],
                "source_file": candidate["source_file"],
                "sheet": candidate.get("sheet") or "",
                "chart_data": series,
                "evidence": "资料正文中的数值序列（自动提取，正式使用前请核对口径）",
            })
    return charts


def _fmt(value: float) -> str:
    if abs(value) >= 100_000_000:
        return f"{value / 100_000_000:.2f}亿"
    if abs(value) >= 10_000:
        return f"{value / 10_000:.1f}万"
    if abs(value) >= 1000:
        return f"{value:,.0f}"
    if abs(value) >= 10:
        return f"{value:.1f}"
    return f"{value:.2f}"


def _title_from(series: dict[str, Any]) -> str:
    """Readable chart title: 语境短句 + 趋势/对比 + 单位。"""
    unit = str(series.get("unit") or "")
    lead = str(series.get("lead") or "").strip()
    if series.get("kind") == "line":
        base = f"{lead}趋势" if lead else "数值变化趋势"
    else:
        base = f"{lead}对比" if lead else "分类对比"
    if unit:
        base = f"{base}（{unit}）"
    return base[:34]


# --------------------------------------------------------------------------
# KPI -> chart
# --------------------------------------------------------------------------


def _numeric(value: Any) -> float | None:
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value or "").replace(",", "").strip()
    match = re.match(r"^(-?\d+(?:\.\d+)?)", text)
    if not match:
        return None
    try:
        return float(match.group(1))
    except ValueError:
        return None


def build_chart_from_kpis(kpis: list[Any], source: str = "", title: str = "关键指标对比") -> dict[str, Any] | None:
    """Build an editable bar chart from KPI items (skips non-numeric entries)."""
    labels: list[str] = []
    values: list[float] = []
    units: list[str] = []
    for raw in kpis or []:
        item = raw if isinstance(raw, dict) else {"title": str(raw)}
        label = str(item.get("title") or item.get("label") or "").strip()
        value = _numeric(item.get("value"))
        if not label or value is None:
            continue
        labels.append(label[:14])
        values.append(value)
        units.append(str(item.get("body") or item.get("unit") or ""))
    if len(labels) < 2:
        return None
    unit = next((u for u in units if u), "")
    return {
        "type": "bar",
        "title": title,
        "image": "",
        "description": f"共 {len(labels)} 项关键指标对比，最高为{labels[values.index(max(values))]}（{_fmt(max(values))}{unit}）",
        "x": "指标",
        "y": unit or "数值",
        "source_file": source,
        "sheet": "",
        "chart_data": {
            "kind": "bar",
            "categories": labels,
            "series": [{"name": "数值" + (f"（{unit}）" if unit else ""), "values": values}],
            "x_axis": "指标",
            "y_axis": unit or "数值",
            "extracted_from": "kpi",
            "unit": unit,
        },
        "evidence": "由关键指标自动生成，正式使用前请核对单位与口径是否一致",
    }


# --------------------------------------------------------------------------
# validation / merging
# --------------------------------------------------------------------------


def normalize_kind(kind: Any) -> str:
    raw = str(kind or "").strip().lower()
    raw = KIND_ALIASES.get(raw, raw)
    return raw if raw in SUPPORTED_KINDS else "column"


def is_usable(chart: dict[str, Any]) -> bool:
    """A chart spec is usable only when it carries real editable data."""
    if not isinstance(chart, dict):
        return False
    data = chart.get("chart_data") or {}
    if not isinstance(data, dict) or not data:
        return False
    if str(data.get("kind") or "").lower() == "scatter":
        return bool(data.get("x_values") and data.get("series"))
    categories = data.get("categories") or []
    series = data.get("series") or []
    if len(categories) < 2 or not series:
        return False
    for item in series:
        values = [v for v in (item.get("values") or []) if isinstance(v, (int, float))]
        if len(values) < 2:
            return False
    return True


def _signature(chart: dict[str, Any]) -> tuple:
    data = chart.get("chart_data") or {}
    return (
        normalize_kind(data.get("kind") or chart.get("type")),
        tuple(str(c) for c in (data.get("categories") or [])[:6]),
        tuple(str((s or {}).get("name")) for s in (data.get("series") or [])[:3]),
    )


def merge_charts(primary: list[dict[str, Any]], extra: list[dict[str, Any]], budget: int) -> list[dict[str, Any]]:
    """Merge dataset charts with text-derived charts, de-duplicated and capped."""
    merged: list[dict[str, Any]] = []
    seen: set[tuple] = set()
    for chart in [*(primary or []), *(extra or [])]:
        if not is_usable(chart):
            continue
        sig = _signature(chart)
        if sig in seen:
            continue
        seen.add(sig)
        merged.append(chart)
        if len(merged) >= max(1, budget):
            break
    return merged


def required_chart_pages(target_pages: int) -> int:
    """Minimum number of chart pages for a deck of ``target_pages``."""
    if target_pages >= 8:
        return 3
    if target_pages >= 5:
        return 2
    return 1


def ensure_charts(
    primary: list[dict[str, Any]],
    analysis: dict[str, Any],
    kpis: list[Any],
    target_pages: int,
    source: str = "",
    budget: int | None = None,
) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    """Guarantee the chart budget whenever the material contains any numbers.

    Returns ``(charts, report)`` where ``report`` explains what was added so the
    run summary can stay honest about auto-extraction.
    """
    budget = budget if budget is not None else max(required_chart_pages(target_pages), 3)
    report: dict[str, Any] = {"required_pages": required_chart_pages(target_pages), "sources": []}
    charts = merge_charts(primary, [], budget)
    if len(charts) >= required_chart_pages(target_pages):
        report["status"] = "dataset_only"
        return charts, report

    text_charts = build_charts_from_text(analysis, limit=budget)
    if text_charts:
        charts = merge_charts(charts, text_charts, budget)
        report["sources"].append({"type": "text_series", "added": len(text_charts)})
    if len(charts) < required_chart_pages(target_pages):
        kpi_chart = build_chart_from_kpis(kpis, source=source)
        if kpi_chart and is_usable(kpi_chart):
            charts = merge_charts(charts, [kpi_chart], budget)
            report["sources"].append({"type": "kpi_comparison", "added": 1})
    report["status"] = "extended" if report["sources"] else "dataset_only"
    report["chart_count"] = len(charts)
    report["budget"] = budget
    return charts, report


def source_label(chart: dict[str, Any]) -> str:
    parts = [Path(str(chart.get("source_file") or "")).name, str(chart.get("sheet") or "")]
    return " / ".join(p for p in parts if p)
