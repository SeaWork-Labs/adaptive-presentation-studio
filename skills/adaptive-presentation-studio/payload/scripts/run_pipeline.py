#!/usr/bin/env python3
"""Run the full materials-to-PPT pipeline with resume, retry and auto-repair."""
from __future__ import annotations

import argparse
import hashlib
import json
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path
from typing import Any

from diagnostics import make_diagnostic, plain_summary

STAGE_LABELS = {
    "analysis": "读取和理解资料",
    "template_style": "提取参考 PPT 风格",
    "framework_planning": "生成逐页框架确认稿",
    "content_expansion": "按已确认框架逐页详写",
    "planning": "规划内容结构（兼容旧流程）",
    "visual_planning": "规划并绑定配图",
    "visual_quality": "检查视觉路由与配图质量",
    "content_review": "检查标题、来源和逻辑",
    "render": "生成可编辑 PPT",
    "validation": "检查版式和可读性",
    "template_match": "评估模板还原度",
}


def file_hash(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        while True:
            chunk = f.read(1024 * 1024)
            if not chunk:
                break
            h.update(chunk)
    return h.hexdigest()


def inputs_fingerprint(paths: list[str], options: dict[str, Any]) -> str:
    records: list[dict[str, Any]] = []
    for raw in paths:
        p = Path(raw).expanduser().resolve()
        if p.is_dir():
            for child in sorted(x for x in p.rglob("*") if x.is_file()):
                stat = child.stat()
                records.append({"path": str(child), "size": stat.st_size, "mtime": stat.st_mtime_ns, "sha256": file_hash(child)})
        elif p.exists():
            stat = p.stat()
            records.append({"path": str(p), "size": stat.st_size, "mtime": stat.st_mtime_ns, "sha256": file_hash(p)})
        else:
            records.append({"path": str(p), "missing": True})
    payload = json.dumps({"files": records, "options": options}, ensure_ascii=False, sort_keys=True).encode("utf-8")
    return hashlib.sha256(payload).hexdigest()


def output_ok(paths: list[Path]) -> bool:
    return all(p.exists() and p.is_file() and p.stat().st_size > 0 for p in paths)


def run_command(command: list[str], timeout: int) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        command,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=timeout,
        check=False,
    )


def run_stage(name: str, command: list[str], timeout: int, retries: int = 1) -> dict[str, Any]:
    started = time.time()
    attempts: list[dict[str, Any]] = []
    for attempt in range(1, retries + 2):
        try:
            completed = run_command(command, timeout)
            attempts.append({
                "attempt": attempt,
                "return_code": completed.returncode,
                "stdout": completed.stdout.strip()[-4000:],
                "stderr": completed.stderr.strip()[-4000:],
            })
            if completed.returncode == 0:
                return {
                    "name": name,
                    "label": STAGE_LABELS[name],
                    "command": command,
                    "status": "pass",
                    "attempts": attempts,
                    "duration_seconds": round(time.time() - started, 2),
                }
            if attempt <= retries:
                print(f"  第 {attempt} 次未完成，正在自动重试……", flush=True)
                time.sleep(min(attempt, 2))
        except subprocess.TimeoutExpired as exc:
            attempts.append({
                "attempt": attempt,
                "return_code": None,
                "stdout": (exc.stdout or "")[-4000:] if isinstance(exc.stdout, str) else "",
                "stderr": (exc.stderr or "")[-4000:] if isinstance(exc.stderr, str) else "",
                "timeout": timeout,
            })
            if attempt <= retries:
                print(f"  处理时间较长，正在从当前阶段重试……", flush=True)
                continue
            diag = make_diagnostic("PIPELINE_TIMEOUT", name, f"阶段超过 {timeout} 秒。", details={"timeout_seconds": timeout})
            return {
                "name": name, "label": STAGE_LABELS[name], "command": command, "status": "fail",
                "attempts": attempts, "duration_seconds": round(time.time() - started, 2), "diagnostic": diag,
            }

    last = attempts[-1] if attempts else {}
    code = "OUTPUT_VALIDATION_FAILED" if name in {"content_review", "validation"} else "RENDER_FAILED" if name == "render" else "INPUT_PARSE_FAILED"
    detail = last.get("stderr") or last.get("stdout") or f"阶段 {name} 未完成。"
    diag = make_diagnostic(code, name, str(detail), details={"return_code": last.get("return_code")})
    return {
        "name": name,
        "label": STAGE_LABELS[name],
        "command": command,
        "status": "fail",
        "attempts": attempts,
        "duration_seconds": round(time.time() - started, 2),
        "diagnostic": diag,
    }


def load_json(path: Path) -> dict[str, Any]:
    try:
        return json.loads(path.read_text(encoding="utf-8")) if path.exists() else {}
    except Exception:
        return {}


def write_user_summary(
    path: Path,
    *,
    final_status: str,
    failed_stage: str | None,
    stages: list[dict[str, Any]],
    outputs: dict[str, str],
    analysis: dict[str, Any],
    review: dict[str, Any],
    validation: dict[str, Any],
    render_report: dict[str, Any],
    visual_plan: dict[str, Any],
    visual_qa: dict[str, Any],
    recovery: list[dict[str, Any]],
) -> None:
    lines = ["# PPT 生成运行摘要", "", f"- 运行结果：**{'已完成' if final_status == 'pass' else '未完成'}**", f"- 生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"]
    if failed_stage:
        lines.append(f"- 停止阶段：{STAGE_LABELS.get(failed_stage, failed_stage)}")
    lines += ["", "## 处理进度"]
    for s in stages:
        label = s.get("label") or STAGE_LABELS.get(s.get("name"), s.get("name"))
        status = {"pass": "完成", "fail": "失败", "skipped": "已复用上次结果"}.get(s.get("status"), s.get("status"))
        lines.append(f"- {label}：{status}")
    if recovery:
        lines += ["", "## 自动恢复"]
        for item in recovery:
            lines.append(f"- {item.get('message', item.get('action', '已执行恢复操作'))}")

    if final_status == "pass":
        lines += ["", "## 生成文件"]
        for name, value in outputs.items():
            if value and Path(value).exists():
                lines.append(f"- {name}：`{value}`")
    else:
        failed = next((x for x in stages if x.get("status") == "fail"), {})
        diag = failed.get("diagnostic") or {}
        lines += ["", "## 现在怎么处理", "", f"**{diag.get('user_title', '任务未完成')}**", "", diag.get("user_message", diag.get("message", ""))]
        for idx, step in enumerate((diag.get("steps") or [])[:4], 1):
            lines.append(f"{idx}. {step}")
        lines.append("\n修复后直接重新运行即可，默认会从已完成的阶段继续，不必从头开始。")

    diagnostics = analysis.get("diagnostics") or []
    if diagnostics:
        lines += ["", "## 资料注意事项"]
        for d in diagnostics[:8]:
            lines.append(f"- **{d.get('user_title', d.get('code'))}**：{d.get('user_message', d.get('message', ''))}")
    fallback_count = int(render_report.get("fallback_slide_count", 0) or 0)
    if fallback_count:
        lines += ["", "## 兼容恢复页面", f"- 有 {fallback_count} 页因原版式异常改用了兼容文字页。", "- 请根据 render_report.json 中的页码重新上传图片或精简内容。"]
    planned_visuals = int(visual_plan.get("planned_count", 0) or 0)
    if planned_visuals:
        applied_visuals = int(visual_plan.get("applied_count", 0) or 0)
        pending_visuals = int(visual_plan.get("pending_count", 0) or 0)
        lines += ["", "## 自动配图", f"- 已规划：{planned_visuals} 张", f"- 已绑定：{applied_visuals} 张", f"- 待生成：{pending_visuals} 张"]
        if pending_visuals:
            lines.append("- 请按 image_plan.json 中的 expected_filename 生成图片，再使用 --visual-assets-dir 重新运行。")
    if visual_qa:
        counts = visual_qa.get("engine_counts") or {}
        lines += [
            "", "## 视觉路由与审校",
            f"- 架构视觉：{int(counts.get('architecture_blueprint', 0) or 0)} 张",
            f"- 材质解释视觉：{int(counts.get('material_illustration', 0) or 0)} 张",
            f"- 视觉基础检查：{visual_qa.get('status', 'unknown')}",
        ]
        if visual_qa.get("host_vision_review_required"):
            lines.append("- 最终图片仍需由具备视觉理解能力的宿主按 qa_checklist 做语义复核。")
    review_issues = review.get("issues") or []
    validation_issues = validation.get("issues") or []
    if review_issues or validation_issues:
        lines += ["", "## 正式使用前建议核对"]
        for item in (review_issues + validation_issues)[:10]:
            slide = item.get("slide")
            prefix = f"第 {slide} 页：" if slide else ""
            lines.append(f"- {prefix}{item.get('message') or item.get('type') or item.get('code')}")
    lines += ["", "## 必须人工确认", "- 标题和结论是否符合真实业务语境。", "- 数字、单位、时间范围和来源是否与原始资料一致。", "- 扫描 PDF、旧版 Excel、超长资料或读取状态为 partial 的内容是否补充核对。"]
    path.write_text("\n".join(lines), encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description="分阶段生成、确认、详写并渲染 PPT")
    parser.add_argument("--inputs", nargs="+", required=True, help="资料文件或文件夹")
    parser.add_argument("--outdir", required=True, help="输出目录")
    parser.add_argument("--title", default="智能演示文稿")
    parser.add_argument("--subtitle", default="")
    parser.add_argument("--author", default="")
    parser.add_argument("--audience", default="", help="演示对象，如管理层、客户、员工")
    parser.add_argument("--purpose", default="", help="演示目的，如汇报决策、培训、提案")
    parser.add_argument("--target-pages", type=int, default=0, help="期望页数，0 表示自动")
    parser.add_argument("--presentation-minutes", type=int, default=0, help="预计讲述分钟数")
    parser.add_argument("--mode", default="auto", choices=["auto", "report", "proposal", "project", "training", "product", "research", "data"])
    parser.add_argument("--theme", default="auto")
    parser.add_argument("--style", default="wspm-dual-report", help="没有用户指定风格时默认使用两份报告融合的蓝色科技风")
    parser.add_argument("--template-pptx", default="", help="另一个参考 PPT；明确提供时优先于内置参考图")
    parser.add_argument("--template-style", default="", help="已提取好的 template_style.json")
    parser.add_argument("--workflow-stage", default="full", choices=["framework", "final", "full"], help="framework=只出框架并等待用户确认；final=确认后详写并生成；full=用户明确要求跳过确认时直出")
    parser.add_argument("--approve-framework", action="store_true", help="确认用户已批准框架；final 阶段为硬门槛")
    parser.add_argument("--framework-spec", default="", help="输入逐页稿。full 直接渲染内部详稿，final 渲染用户确认稿。")
    parser.add_argument("--visual-mode", default="auto", choices=["off", "plan", "auto", "assets"], help="配图模式")
    parser.add_argument("--visual-assets-dir", default="", help="imagegen 或其他图片生成工具输出目录")
    parser.add_argument("--max-visuals", type=int, default=12, help="单份 PPT 最多规划的生成配图数量")
    parser.add_argument("--filename", default="演示文稿.pptx")
    parser.add_argument("--max-file-mb", type=int, default=150)
    parser.add_argument("--max-rows", type=int, default=200000)
    parser.add_argument("--retries", type=int, default=2, help="每阶段自动重试次数")
    parser.add_argument("--no-resume", action="store_true", help="不复用上次已完成阶段")
    parser.add_argument("--no-auto-repair", action="store_true", help="关闭兼容布局自动修复")
    parser.add_argument("--continue-on-review", action="store_true")
    parser.add_argument("--auto-finalize", action="store_true", default=True, help="启用内部内容/版式自动修复闭环；默认最多 3 轮")
    args = parser.parse_args()

    script_dir = Path(__file__).resolve().parent
    skill_root = script_dir.parent
    outdir = Path(args.outdir).expanduser().resolve()
    outdir.mkdir(parents=True, exist_ok=True)
    analysis_dir = outdir / "analysis"
    analysis_json = analysis_dir / "analysis.json"
    template_style_dir = outdir / "template_style"
    template_style_json = template_style_dir / "template_style.json"
    builtin_reference_style = skill_root / "assets" / "reference_templates" / "wspm_dual_report" / "template_style.json"
    legacy_reference_style = skill_root / "assets" / "reference_templates" / "architecture_blue" / "template_style.json"
    dashboard_reference_style = skill_root / "assets" / "reference_templates" / "blue_icon_dashboard" / "template_style.json"

    if args.template_style:
        effective_template_style = str(Path(args.template_style).expanduser().resolve())
    elif args.template_pptx:
        effective_template_style = str(template_style_json)
    elif str(args.style).lower() in {"architecture-blueprint-reference"} and legacy_reference_style.exists():
        effective_template_style = str(legacy_reference_style)
    elif str(args.style).lower() in {"blue-icon-dashboard", "蓝白架构", "架构图", "蓝白图标", "图标看板", "蓝白看板", "看板风"} and dashboard_reference_style.exists():
        effective_template_style = str(dashboard_reference_style)
    elif str(args.style).lower() in {"auto", "wspm-dual-report", "双报告", "双报告蓝色", "wspm", "蓝色科技", "报告融合"} and builtin_reference_style.exists():
        effective_template_style = str(builtin_reference_style)
    else:
        effective_template_style = ""

    framework_json = Path(args.framework_spec).expanduser().resolve() if args.framework_spec else outdir / "framework_spec.json"
    framework_md = outdir / "框架确认稿.md"
    spec_json = outdir / "deck_spec.json"
    visual_plan_json = outdir / "image_plan.json"
    visual_qa_json = outdir / "visual_qa.json"
    visual_assets_dir = Path(args.visual_assets_dir).expanduser().resolve() if args.visual_assets_dir else outdir / "visual_assets"
    content_review = outdir / "content_review.json"
    pptx_path = outdir / args.filename
    validation_json = outdir / "validation.json"
    template_match_json = outdir / "template_match_report.json"
    render_report_json = pptx_path.with_suffix(".render_report.json")
    report_path = outdir / "pipeline_report.json"
    user_summary = outdir / "运行摘要.md"
    state_path = outdir / ".pipeline_state.json"

    if args.workflow_stage == "final" and not args.approve_framework:
        print("框架确认门槛未通过：请先把《框架确认稿.md》给用户查看，收到明确确认后再加 --approve-framework 继续。", file=sys.stderr)
        return 2
    if args.workflow_stage == "framework" and args.framework_spec:
        parser.error("framework 阶段输出到指定目录，请将 --framework-spec 用于 full 或 final 阶段。")
    if (args.workflow_stage == "final" or args.framework_spec) and not framework_json.is_file():
        print(f"找不到已确认框架：{framework_json}。请先运行 --workflow-stage framework。", file=sys.stderr)
        return 2

    options = {
        "pipeline_revision": "2.5.0", "workflow_stage": args.workflow_stage, "filename": args.filename,
        "title": args.title, "subtitle": args.subtitle, "author": args.author,
        "audience": args.audience, "purpose": args.purpose, "target_pages": args.target_pages,
        "presentation_minutes": args.presentation_minutes, "mode": args.mode, "theme": args.theme, "style": args.style,
        "template_pptx": args.template_pptx, "template_style": args.template_style,
        "visual_mode": args.visual_mode, "visual_assets_dir": str(visual_assets_dir), "max_visuals": args.max_visuals,
        "max_file_mb": args.max_file_mb, "max_rows": args.max_rows,
    }
    fingerprint_paths = list(args.inputs)
    if args.framework_spec or args.workflow_stage == "final":
        fingerprint_paths.append(str(framework_json))
    if args.template_pptx:
        fingerprint_paths.append(args.template_pptx)
    if args.template_style:
        fingerprint_paths.append(args.template_style)
    if args.visual_mode in {"auto", "assets"} and visual_assets_dir.exists():
        fingerprint_paths.append(str(visual_assets_dir))
    fingerprint = inputs_fingerprint(fingerprint_paths, options)
    old_state = load_json(state_path)
    resume_enabled = not args.no_resume and old_state.get("fingerprint") == fingerprint

    commands = {
        "analysis": [sys.executable, str(script_dir / "analyze_materials.py"), "--inputs", *args.inputs, "--outdir", str(analysis_dir), "--max-file-mb", str(args.max_file_mb), "--max-rows", str(args.max_rows)],
        "template_style": [sys.executable, str(script_dir / "template_style.py"), "--pptx", args.template_pptx, "--outdir", str(template_style_dir), "--output", str(template_style_json)],
        "framework_planning": [sys.executable, str(script_dir / "framework_plan.py"), "--analysis", str(analysis_json), "--output", str(framework_json), "--markdown", str(framework_md), "--title", args.title, "--subtitle", args.subtitle, "--author", args.author, "--mode", args.mode, "--theme", args.theme, "--style", args.style, "--template-style", effective_template_style, "--audience", args.audience, "--purpose", args.purpose, "--target-pages", str(args.target_pages), "--presentation-minutes", str(args.presentation_minutes)],
        "content_expansion": [sys.executable, str(script_dir / "expand_framework.py"), "--framework", str(framework_json), "--analysis", str(analysis_json), "--output", str(spec_json), "--approved" if args.workflow_stage == "final" else "--internal", "--style", args.style],
        "visual_planning": [sys.executable, str(script_dir / "visual_planner.py"), "--spec", str(spec_json), "--analysis", str(analysis_json), "--output", str(visual_plan_json), "--output-spec", str(spec_json), "--assets-dir", str(visual_assets_dir), "--mode", args.visual_mode, "--max-images", str(args.max_visuals)],
        "visual_quality": [sys.executable, str(script_dir / "visual_qa.py"), "--plan", str(visual_plan_json), "--report", str(visual_qa_json), "--assets-dir", str(visual_assets_dir)],
        "content_review": [sys.executable, str(script_dir / "review_content.py"), "--spec", str(spec_json), "--analysis", str(analysis_json), "--report", str(content_review)],
        "render": [sys.executable, str(script_dir / "build_deck.py"), "--spec", str(spec_json), "--output", str(pptx_path)],
        "validation": [sys.executable, str(script_dir / "validate_deck.py"), "--pptx", str(pptx_path), "--spec", str(spec_json), "--analysis", str(analysis_json), "--content-review", str(content_review), "--visual-plan", str(visual_plan_json), "--visual-qa", str(visual_qa_json), "--render-report", str(render_report_json), "--report", str(validation_json)],
        "template_match": [sys.executable, str(script_dir / "template_match_report.py"), "--pptx", str(pptx_path), "--spec", str(spec_json), "--template-style", effective_template_style, "--report", str(template_match_json)],
    }
    if args.template_pptx or args.template_style:
        commands["content_expansion"] += ["--template-style", effective_template_style]
    timeouts = {"analysis": 360, "template_style": 180, "framework_planning": 180, "content_expansion": 180, "visual_planning": 180, "visual_quality": 180, "content_review": 180, "render": 240, "validation": 240, "template_match": 180}
    expected = {
        "analysis": [analysis_json], "template_style": [template_style_json],
        "framework_planning": [framework_json, framework_md], "content_expansion": [spec_json],
        "visual_planning": [visual_plan_json, spec_json], "visual_quality": [visual_qa_json], "content_review": [content_review],
        "render": [pptx_path, render_report_json], "validation": [validation_json], "template_match": [template_match_json],
    }

    if args.workflow_stage == "framework":
        stage_order = ["analysis"] + (["template_style"] if args.template_pptx else []) + ["framework_planning"]
        print("开始第一阶段：只生成逐页框架，不详写正文、不生成 PPT。", flush=True)
    elif args.workflow_stage == "final":
        stage_order = ["analysis"] + (["template_style"] if args.template_pptx else []) + ["content_expansion", "visual_planning", "visual_quality", "content_review", "render", "validation"]
        if args.template_pptx or args.template_style:
            stage_order.append("template_match")
        print("框架已确认，开始第二阶段：逐页详写、配图规划、渲染和检查。", flush=True)
    else:
        planning_stages = [] if args.framework_spec else ["framework_planning"]
        stage_order = ["analysis"] + (["template_style"] if args.template_pptx else []) + planning_stages + ["content_expansion", "visual_planning", "visual_quality", "content_review", "render", "validation"]
        if args.template_pptx or args.template_style:
            stage_order.append("template_match")
        print("使用逐页详稿生成 PPT。" if args.framework_spec else "从原资料组织内容并生成 PPT。", flush=True)

    stages: list[dict[str, Any]] = []
    recovery: list[dict[str, Any]] = []
    state = {"fingerprint": fingerprint, "updated_at": datetime.now().isoformat(timespec="seconds"), "stages": dict(old_state.get("stages") or {}) if resume_enabled else {}}

    for name in stage_order:
        print(f"[{len(stages)+1}/{len(stage_order)}] {STAGE_LABELS[name]}……", flush=True)
        can_skip = resume_enabled and old_state.get("stages", {}).get(name, {}).get("status") == "pass" and output_ok(expected[name])
        if can_skip:
            stage = {"name": name, "label": STAGE_LABELS[name], "status": "skipped", "duration_seconds": 0, "resume": True}
            print("  已复用上次完成结果。", flush=True)
        else:
            stage = run_stage(name, commands[name], timeouts[name], retries=max(0, args.retries))
            if stage["status"] == "pass" and not output_ok(expected[name]):
                stage["status"] = "fail"
                stage["diagnostic"] = make_diagnostic("INPUT_PARSE_FAILED", name, "阶段返回成功，但没有生成预期文件。", details={"expected": [str(x) for x in expected[name]]})

        if stage["status"] == "fail" and name in {"render", "validation"} and not args.no_auto_repair and spec_json.exists():
            layout_issues = load_json(validation_json).get("issues") or []
            can_retry_layout = name == "render" or any(
                issue.get("type") == "out_of_bounds" for issue in layout_issues
            )
            if can_retry_layout:
                print("  正在恢复布局，保留原有内容和数据……", flush=True)
                repair_cmd = [sys.executable, str(script_dir / "repair_spec.py"), "--spec", str(spec_json), "--preserve-content"]
                if name == "validation":
                    repair_cmd += ["--validation", str(validation_json)]
                repair = run_command(repair_cmd, 120)
                recovery.append({"action": "layout_repair", "status": repair.returncode, "message": "已尝试恢复自动布局，保留正文和证据。"})
                if repair.returncode == 0:
                    retry = run_stage("render", commands["render"], timeouts["render"], retries=0)
                    if name == "render":
                        stage = retry
                    elif retry["status"] == "pass":
                        stage = run_stage("validation", commands["validation"], timeouts["validation"], retries=0)

        stages.append(stage)
        state["stages"][name] = {"status": "pass" if stage["status"] in {"pass", "skipped"} else "fail", "updated_at": datetime.now().isoformat(timespec="seconds")}
        state["updated_at"] = datetime.now().isoformat(timespec="seconds")
        state_path.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")
        if stage["status"] in {"pass", "skipped"}:
            print("  完成。", flush=True)
            continue
        print("  未完成。", flush=True)
        print(plain_summary(stage.get("diagnostic") or {}), file=sys.stderr, flush=True)
        if name == "content_review" and args.continue_on_review:
            continue
        break

    completed_names = {s["name"] for s in stages if s["status"] in {"pass", "skipped"}}
    final_status = "pass" if set(stage_order).issubset(completed_names) else "fail"
    failed_stage = next((s["name"] for s in stages if s["status"] == "fail"), None)
    outputs = {
        "资料分析": str(analysis_json),
        "框架 JSON": str(framework_json) if framework_json.exists() else "",
        "框架确认稿": str(framework_md) if framework_md.exists() else "",
        "参考视觉": effective_template_style,
        "页面详稿": str(spec_json) if spec_json.exists() else "",
        "配图规划": str(visual_plan_json) if visual_plan_json.exists() else "",
        "视觉审校": str(visual_qa_json) if visual_qa_json.exists() else "",
        "配图素材目录": str(visual_assets_dir) if visual_assets_dir.exists() else "",
        "内容审校": str(content_review) if content_review.exists() else "",
        "PowerPoint": str(pptx_path) if pptx_path.exists() else "",
        "渲染恢复记录": str(render_report_json) if render_report_json.exists() else "",
        "版式验证": str(validation_json) if validation_json.exists() else "",
        "模板还原度": str(template_match_json) if template_match_json.exists() else "",
        "运行摘要": str(user_summary),
    }
    next_actions = ["正式发布前核对标题、数字、单位、来源和扫描页。"]
    if args.workflow_stage == "framework" and final_status == "pass":
        next_actions = ["把框架确认稿展示给用户。", "等待用户明确确认或提出修改。", "确认后使用 --workflow-stage final --approve-framework 继续；此时才逐页详写和生成 PPT。"]
    report = {
        "status": final_status,
        "workflow_stage": args.workflow_stage,
        "awaiting_user_confirmation": args.workflow_stage == "framework" and final_status == "pass",
        "failed_stage": failed_stage,
        "resume_enabled": resume_enabled,
        "fingerprint": fingerprint,
        "stages": stages,
        "recovery": recovery,
        "outputs": outputs,
        "user_summary": str(user_summary),
        "next_actions": next_actions,
        "finalized": bool(args.workflow_stage != "framework" and final_status == "pass" and load_json(validation_json).get("error_count") == 0 and load_json(content_review).get("status") in {"pass", "review"} and load_json(visual_qa_json).get("status") in {"pass", "review"}),
    }
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    write_user_summary(
        user_summary,
        final_status=final_status,
        failed_stage=failed_stage,
        stages=stages,
        outputs=outputs,
        analysis=load_json(analysis_json),
        review=load_json(content_review),
        validation=load_json(validation_json),
        render_report=load_json(render_report_json),
        visual_plan=load_json(visual_plan_json),
        visual_qa=load_json(visual_qa_json),
        recovery=recovery,
    )
    if args.workflow_stage == "framework" and final_status == "pass":
        with user_summary.open("a", encoding="utf-8") as f:
            f.write("\n\n## 当前状态：等待用户确认框架\n- 此阶段没有生成 PPT，也没有展开长段正文。\n- 请先查看《框架确认稿.md》，确认每页要点、定位、布局、插图方向和讲解思路。\n- 收到用户明确确认后，再进入逐页详写和 PPT 生成。\n")
        print("框架已生成，当前停止在确认门槛；尚未生成 PPT。", flush=True)
        print(str(framework_md), flush=True)
        return 0
    if final_status == "pass":
        print("PPT 已生成，结构与内容阻断检查通过。", flush=True)
        print(str(pptx_path), flush=True)
        print(f"使用说明：{user_summary}", flush=True)
        return 0
    print(f"处理建议已写入：{user_summary}", file=sys.stderr, flush=True)
    return 2


if __name__ == "__main__":
    raise SystemExit(main())
