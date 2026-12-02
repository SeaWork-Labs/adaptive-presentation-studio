#!/usr/bin/env python3
"""Build the *framework-only* plan used for user confirmation before PPT drafting.

This stage intentionally avoids writing slide paragraphs. It turns the parsed source
materials into per-slide objectives, key points, layout direction, illustration
direction and speaker logic. In an interactive WorkBuddy run, the host AI should
review/enrich this scaffold, show it to the user, and wait for approval before the
content-expansion/render stage.
"""
from __future__ import annotations

import argparse
import json
import re
from datetime import date
from pathlib import Path
from typing import Any

from draft_spec import (
    clean,
    extract_sections,
    infer_domain,
    infer_mode,
    load_template_style,
    recommended_page_count,
    select_charts,
    shorten,
)
from style_engine import choose_style, style_profile

from chart_builder import build_charts_from_text, is_usable, source_label

# 内置参考模板目录（相对技能根目录）；默认是故障报告 + 精益标杆赛报告融合的双报告蓝色科技风。
REFERENCE_TEMPLATE_DIRS = {
    "wspm-dual-report": "assets/reference_templates/wspm_dual_report",
    "keynote-gold-navy": "assets/reference_templates/keynote_gold_navy",
    "blue-icon-dashboard": "assets/reference_templates/blue_icon_dashboard",
    "architecture-blueprint-reference": "assets/reference_templates/architecture_blue",
}

REFERENCE_RULES = {
    "wspm-dual-report": (
        "除内容外，融合两份报告的视觉语汇：封面/章节页用深蓝工业霓虹、蓝色线框、金色高亮与设备/图表图标；正文页用精益报告式白底/深蓝标题带、双线分隔、证据卡片、原生图表与表格。图标优先使用圆形或六边形语义徽章，关键数字用金色，改善/异常用绿/红小面积强调。"
    ),
    "keynote-gold-navy": (
        "除内容外，优先复刻参考模板的双层视觉体系：封面与章节页用近黑深蓝 #020C1E + 蓝色辉光 + 白色特粗标题 + 鎏金 #FEF39A 强调；"
        "正文页用纯白画布 + 深墨标题 + 蓝色双线分隔 + 底部蓝色渐变页脚带。图标用圆形实心徽章，关键数字用鎏金，"
        "信息密度中高、排布规整。"
    ),
    "blue-icon-dashboard": (
        "除内容外，优先复刻参考图的浅灰背景、白色圆角主板、顶部深蓝标题条、字体颜色、模块卡片、细蓝箭头、信息密度与多色小图标点缀。"
    ),
    "architecture-blueprint-reference": (
        "除内容外，优先复刻参考图的浅灰背景、白色圆角主板、顶部深蓝标题条、字体颜色、模块卡片、细蓝箭头、信息密度与多色小图标点缀。"
    ),
}


def _reference_asset_path(template_style: dict[str, Any]) -> str:
    style_id = str((template_style or {}).get("style_id") or "wspm-dual-report")
    directory = REFERENCE_TEMPLATE_DIRS.get(style_id, REFERENCE_TEMPLATE_DIRS["wspm-dual-report"])
    asset = "cover_dark_neon.jpg" if style_id == "wspm-dual-report" else "reference_montage.jpg"
    root = Path(__file__).resolve().parent.parent
    image = f"{directory}/{asset}"
    return image if (root / image).is_file() else f"{directory}/template_style.json"


def _reference_rule(template_style: dict[str, Any]) -> str:
    style_id = str((template_style or {}).get("style_id") or "wspm-dual-report")
    return REFERENCE_RULES.get(style_id, REFERENCE_RULES["wspm-dual-report"])


def _files_and_text(analysis: dict[str, Any]) -> tuple[list[dict[str, Any]], str, list[str]]:
    files = [f for f in analysis.get("input_files", []) if f.get("status") in ("ok", "partial")]
    text_parts: list[str] = []
    names: list[str] = []
    for f in files:
        names.append(str(f.get("name") or Path(str(f.get("path") or "资料")).name))
        if f.get("text"):
            text_parts.append(str(f["text"]))
        if f.get("json_preview"):
            text_parts.append(json.dumps(f["json_preview"], ensure_ascii=False))
    return files, "\n".join(text_parts), names


def _layout_for(stype: str) -> str:
    return {
        "cover": "顶部深蓝标题条 + 白色圆角主板；左侧标题/定位，右侧架构式插图",
        "agenda": "横向流程卡 / 4–6 个模块，用细蓝箭头串联",
        "statement": "左侧核心判断卡 + 右侧 2–3 层模块关系图",
        "content": "3–4 个圆角模块卡；必要时右侧加入解释型插图",
        "cards": "等宽模块卡网格，蓝色主标题 + 多色小图标点缀",
        "process": "横向数据流 / 节点链路，节点之间用蓝色箭头连接",
        "timeline": "横向里程碑节点，按阶段从左到右推进",
        "comparison": "左右双栏大面板，中间保持清晰间隔或箭头关系",
        "matrix": "表格/矩阵化网格，深蓝标题条，行列层级清晰",
        "chart": "左侧原生图表 + 右侧关键解读栏，整体置于白色模块板",
        "table": "结构化表格 + 右侧或底部口径说明",
        "summary": "3–4 个结论模块 + 一条收束路径/关系图",
        "closing": "3–4 个行动模块，按优先级/时间顺序组织",
        "section": "大标题模块 + 右侧系统关系/章节概念插图",
        "image_feature": "左文右图或上图下文，图片置于浅灰/白色圆角容器",
        "image_grid": "2×2 / 3×2 图片模块，统一边框与说明区",
    }.get(stype, "蓝白模块化卡片布局")


def _positioning_for(stype: str, title: str) -> str:
    return {
        "cover": "建立主题与整份汇报的专业视觉基调",
        "agenda": "让听众先理解整套叙事顺序和信息边界",
        "statement": "先给结论，再让后续页面用证据展开",
        "content": "解释一个核心问题或知识点，不在一页塞多个结论",
        "cards": "并列呈现同层级要点，便于快速扫读和比较",
        "process": "讲清输入、处理、输出或前后依赖关系",
        "timeline": "讲清阶段、节奏、里程碑与先后顺序",
        "comparison": "突出两个方案/阶段/对象之间的差异与取舍",
        "matrix": "把多维规则、权限、分类或责任关系结构化",
        "chart": "用数据证据支撑判断，并明确业务含义",
        "table": "保留需要精确查阅的结构化数据或规则",
        "summary": "收束前文，让听众记住最重要的 3–4 点",
        "closing": "把结论转成明确行动、负责人或下一步",
        "section": "切换章节并建立下一部分的认知框架",
        "image_feature": "用一张强主视觉解释场景、对象或概念",
        "image_grid": "并列展示多个案例/素材，强化对比和证据感",
    }.get(stype, f"围绕“{title}”建立单页重点")


def _speaker_logic(stype: str, key_points: list[str]) -> str:
    lead = shorten(key_points[0], 42) if key_points else "先明确本页结论"
    tail = {
        "chart": "先读结论，再指出数据证据，最后解释原因/影响与下一步。",
        "process": "从左到右讲输入—处理—输出，强调关键节点和异常路径。",
        "timeline": "按时间顺序讲阶段目标、关键动作和里程碑。",
        "comparison": "先说明比较维度，再讲差异，最后给出选择或启示。",
        "matrix": "先讲行列口径，再解释重点交叉格，最后给出管控重点。",
        "closing": "先回扣核心判断，再逐项讲行动与执行顺序。",
    }.get(stype, "先给一句结论，再展开 2–3 个支撑点，最后用一句话承接下一页。")
    return f"开场先说：{lead}。{tail}"


def _visual_direction(stype: str, title: str) -> str:
    if stype in {"process", "agenda", "timeline"}:
        return "优先使用可编辑流程/节点图；需要美化时补充无文字的蓝白科技线稿插图。"
    if stype in {"matrix", "table"}:
        return "以 PowerPoint 原生矩阵/表格为主，小图标和色块辅助，不用位图承载文字。"
    if stype == "chart":
        return "以 PowerPoint 原生可编辑图表为主；右侧可配抽象数据/分析插图。"
    if stype in {"image_feature", "image_grid"}:
        return "使用用户素材或 AI 插图，保持白/浅灰背景、深蓝+蓝+青绿色科技商务视觉。"
    return f"围绕“{shorten(title, 24)}”生成无文字的架构/系统/场景解释插图；主色深蓝、蓝、青绿，少量紫/橙点缀。"


# 图文混排要求：内容型页面必须携带足够要点，才能让「图标清单 + 步骤清单」双栏排布成立。
# 结构型页面（封面/目录/断言/收尾）仍保持 3 点，避免信息过载。
DENSE_SLIDE_TYPES = {"content", "cards", "process", "timeline", "comparison", "matrix", "image_grid", "kpi"}
DENSE_POINT_CAP = 6


def _point_cap(stype: str) -> int:
    return DENSE_POINT_CAP if stype in DENSE_SLIDE_TYPES else 3


def _item(no: int, stype: str, title: str, key_points: list[str], source: str = "", **extra: Any) -> dict[str, Any]:
    cap = _point_cap(stype)
    clean_points = list(dict.fromkeys(clean(x).rstrip("；; ") for x in key_points if clean(x)))[:cap]
    data = {
        "slide_no": no,
        "type": stype,
        "working_title": clean(title),
        "positioning": _positioning_for(stype, title),
        "key_points": clean_points,
        "layout": _layout_for(stype),
        "illustration_direction": _visual_direction(stype, title),
        "speaker_logic": _speaker_logic(stype, clean_points),
        "source": source,
        "content_status": "framework_only",
    }
    data.update(extra)
    return data


ACTION_SECTION = re.compile(r"^(?:下一步|后续行动|行动计划|行动建议|执行安排|工作安排|后续计划|建议与行动)")
PHASE_POINT = re.compile(r"^(?:第[一二三四五六七八九十\d]+(?:阶段|步)|首先|其次|然后|最后)")
DATE_POINT = re.compile(r"^(?:20\d\d年\s*)?\d{1,2}月(?:\d{1,2}日)?|^20\d{2}-\d{2}|^Q[1-4]")


def _section_frames(files: list[dict[str, Any]]) -> tuple[list[dict], list[dict]]:
    content, actions = [], []
    for file in files:
        text = str(file.get("text") or "")
        if not text and isinstance(file.get("json_preview"), dict):
            text = "\n".join(f"{k}：{v}" for k, v in file["json_preview"].items() if isinstance(v, (str, int, float)))
        for section in extract_sections(text):
            points = section.get("points") or []
            if not points:
                continue
            heading = section["title"]
            name = file.get("name") or Path(file["path"]).name
            is_action = bool(ACTION_SECTION.search(heading))
            stype = "closing" if is_action else "content"
            if not is_action and len(points) >= 2:
                if all(DATE_POINT.match(p) for p in points):
                    stype = "timeline"
                elif all(PHASE_POINT.match(p) for p in points):
                    stype = "process"
            if heading == "资料要点":
                first = points[0].rstrip("。")
                title = first if len(first) <= 40 else Path(name).stem
            else:
                title = heading
            source = name if heading == "资料要点" else f"{name} / {heading}"
            slide = _item(0, stype, title, points[:4], source, speaker_notes=section.get("body") or "")
            (actions if is_action else content).append(slide)
    return content, actions


def _table_frames(datasets: list[dict[str, Any]]) -> list[dict[str, Any]]:
    tables = []
    for data in datasets:
        cols = data.get("columns") or []
        preview = data.get("preview") or []
        if not 2 <= len(cols) <= 7 or not preview:
            continue
        data_rows = int((data.get("shape") or {}).get("rows") or len(preview))
        source = source_label(data)
        title = Path(str(data.get("source_file") or data.get("name") or "明细")).stem
        if data.get("sheet"):
            title += " · " + str(data["sheet"])
        sample = preview[:7]
        rows = [[row.get(c, "") for c in cols] for row in sample]
        subtitle = f"原表前 {len(sample)} 行，共 {data_rows} 行" if data_rows > len(sample) else ""
        units = data.get("column_units") or {}
        headers = [f"{c}（{units[c]}）" if c in units and units[c] not in c else c for c in cols]
        tables.append(_item(0, "table", title, [], source, columns=headers, rows=rows, subtitle=subtitle))
    return tables


def _chart_frames(analysis: dict[str, Any], datasets: list[dict[str, Any]], purpose: str) -> list[dict[str, Any]]:
    charts = [chart for data in datasets for chart in data.get("charts") or [] if is_usable(chart)]
    charts += build_charts_from_text(analysis, limit=4)
    common = {"line", "area", "bar", "bar_h", "column", "stacked_bar", "stacked_column"}
    comparable = [c for c in charts if str(c.get("type")) in common]
    # Respect named indicators in the purpose ahead of incidental distributions or correlations.
    selected = select_charts(comparable, 3)
    def metric(chart):
        return re.split(r"[（(]", str(chart.get("y") or chart.get("title") or ""))[0].strip().casefold()

    def matches(chart):
        field = metric(chart)
        return bool(field and field in purpose.casefold())

    if purpose and selected:
        matched = select_charts([c for c in comparable if matches(c)], len(selected))
        matched.sort(key=lambda chart: purpose.casefold().find(metric(chart)))
        selected = (matched + [c for c in selected if c not in matched])[:len(selected)]
    frames = []
    for chart in selected:
        title = chart.get("title") or "指标对比"
        frames.append(_item(0, "chart", title, [], source_label(chart), chart_ref={
            "image": chart.get("image"),
            "chart_data": chart.get("chart_data") or {},
            "description": chart.get("description") or "",
            "evidence": chart.get("evidence") or "",
            "purpose_match": matches(chart),
        }))
    return frames


def _plan_slides(analysis, files, datasets, title, subtitle, target_pages, purpose):
    documents, actions = _section_frames(files)
    charts = _chart_frames(analysis, datasets, purpose)
    tables = _table_frames(datasets)
    images = [
        _item(0, "image_feature", Path(f["name"]).stem, [], f["name"], image=f["path"])
        for f in files if f.get("image")
    ]
    # An exact budget prioritizes one substantive page per evidence role before repeating any role.
    priority = [charts[:1], documents[:1], actions[:1], tables[:1], images[:1],
                documents[1:], charts[1:], tables[1:], images[1:], actions[1:]]
    candidates = [slide for group in priority for slide in group]
    if not candidates:
        raise ValueError("可读资料里没有足以生成页面的正文、表格、图表或图片。")
    use_cover = target_pages >= 4 and len(candidates) >= 2
    use_agenda = target_pages >= 10 and len(candidates) >= 8
    chosen = candidates[:target_pages - use_cover - use_agenda]
    for frame in chosen:
        if frame["type"] == "chart":
            frame["chart_ref"]["companion_insights"] = [
                chart["chart_ref"]["description"]
                for chart in charts
                if chart not in chosen and chart["source"] == frame["source"]
                and chart["chart_ref"]["purpose_match"] and chart["chart_ref"]["description"]
            ][:2]
            break
    selected = [frame for frame in chosen if frame["type"] != "closing"]
    selected.extend(frame for frame in chosen if frame["type"] == "closing")
    slides = [_item(0, "cover", title, [], subtitle=subtitle)] if use_cover else []
    if use_agenda:
        topics = [frame["working_title"] for frame in selected[:6]]
        slides.append(_item(0, "agenda", "汇报内容", topics, agenda_items=topics))
    slides.extend(selected)
    return slides


def _write_markdown(path: Path, framework: dict[str, Any]) -> None:
    lines = [
        "# PPT 框架确认稿",
        "",
        "> 当前只确认 **逻辑、每页要点、定位、布局、插图方向和讲解思路**。尚未进入逐页详写与 PPT 渲染。",
        "",
        f"- 标题：{framework.get('title', '')}",
        f"- 受众：{framework.get('audience') or '未指定，按资料语境推断'}",
        f"- 目的：{framework.get('purpose') or '未指定，按资料语境推断'}",
        f"- 预计页数：{len(framework.get('slides') or [])}",
        f"- 视觉锁定：{framework.get('visual_contract', {}).get('style_name', '')}",
        "",
        "## 逐页框架",
        "",
    ]
    for s in framework.get("slides") or []:
        lines += [
            f"### 第 {s['slide_no']} 页｜{s.get('working_title','')}",
            f"- **定位**：{s.get('positioning','')}",
            "- **要点**：" + ("；".join(s.get("key_points") or []) or "由标题承担主题定位，本阶段不写正文。"),
            f"- **布局**：{s.get('layout','')}",
            f"- **插图方向**：{s.get('illustration_direction','')}",
            f"- **讲解思路**：{s.get('speaker_logic','')}",
            f"- **数据/来源**：{s.get('source') or '无精确数据引用；仅基于资料主题组织'}",
            "",
        ]
    lines += [
        "## 下一步",
        "",
        "请用户确认：页数、逻辑顺序、每页定位、布局方向是否正确。只有收到“确认/可以/继续详写”等明确指令后，才进入内容填充与 PPT 生成。",
    ]
    path.write_text("\n".join(lines), encoding="utf-8")


def main() -> int:
    p = argparse.ArgumentParser(description="生成 PPT 框架确认稿（不详写正文）")
    p.add_argument("--analysis", required=True)
    p.add_argument("--output", required=True, help="framework_spec.json")
    p.add_argument("--markdown", required=True, help="框架确认稿.md")
    p.add_argument("--title", default="智能演示文稿")
    p.add_argument("--subtitle", default="")
    p.add_argument("--author", default="")
    p.add_argument("--audience", default="")
    p.add_argument("--purpose", default="")
    p.add_argument("--mode", default="auto", choices=["auto", "report", "proposal", "project", "training", "product", "research", "data"])
    p.add_argument("--theme", default="auto")
    p.add_argument("--style", default="wspm-dual-report")
    p.add_argument("--template-style", default="")
    p.add_argument("--target-pages", type=int, default=0)
    p.add_argument("--presentation-minutes", type=int, default=0)
    args = p.parse_args()

    analysis_path = Path(args.analysis).expanduser().resolve()
    analysis = json.loads(analysis_path.read_text(encoding="utf-8"))
    files, combined_text, source_names = _files_and_text(analysis)
    datasets = [d for d in analysis.get("datasets", []) if d.get("status") != "error"]
    image_count = sum(bool(f.get("image")) for f in files)
    target_pages = args.target_pages if args.target_pages > 0 else recommended_page_count(
        len(combined_text), len(datasets), image_count, args.presentation_minutes
    )
    mode = infer_mode(f"{args.title} {args.purpose} {combined_text}", bool(datasets)) if args.mode == "auto" else args.mode
    domain = infer_domain(combined_text, datasets)

    template_style = load_template_style(args.template_style)
    requested_style = str(template_style.get("style_id") or args.style or "wspm-dual-report")
    style_id = choose_style(requested_style, mode=mode, audience=args.audience, purpose=args.purpose, title=args.title, text=combined_text)
    profile = style_profile(style_id)

    slides = _plan_slides(analysis, files, datasets, args.title, args.subtitle, target_pages, args.purpose)

    for idx, s in enumerate(slides, 1):
        s["slide_no"] = idx

    framework = {
        "schema_version": 2,
        "status": "awaiting_user_confirmation",
        "stage": "framework",
        "title": args.title,
        "subtitle": args.subtitle,
        "author": args.author,
        "audience": args.audience,
        "purpose": args.purpose,
        "date": date.today().isoformat(),
        "mode": mode,
        "domain": domain,
        "target_pages": target_pages,
        "target_pages_explicit": args.target_pages > 0,
        "ai_workflow": {
            "step_1": "AI 结合用户提示词与资料分析，形成逐页框架",
            "step_2": "向用户展示每页要点、定位、布局、插图方向、讲解思路并等待确认",
            "step_3": "收到确认后 AI 逐页详写标题、正文、图表解读、讲者备注和插图提示词",
            "step_4": "最后渲染并验证 PPT",
            "hard_gate": "未确认框架不得进入内容填充与渲染，除非用户明确要求跳过确认",
        },
        "visual_contract": {
            "style_id": style_id,
            "style_name": template_style.get("style_name") or profile.get("display_name") or "深蓝鎏金风",
            "reference": _reference_asset_path(template_style),
            "rule": _reference_rule(template_style),
            "reference_style": template_style or {},
        },
        "source_files": source_names,
        "manual_review_required": bool(analysis.get("manual_review_required")),
        "slides": slides,
    }

    out = Path(args.output).expanduser().resolve(); out.parent.mkdir(parents=True, exist_ok=True)
    md = Path(args.markdown).expanduser().resolve(); md.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(framework, ensure_ascii=False, indent=2), encoding="utf-8")
    _write_markdown(md, framework)
    print(str(out))
    print(str(md))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
