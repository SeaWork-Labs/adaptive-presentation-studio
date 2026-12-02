#!/usr/bin/env python3
"""Zero-configuration launcher for everyday users."""
from __future__ import annotations

import argparse
import re
import subprocess
import sys
from datetime import datetime
from pathlib import Path

SUPPORTED = {".xlsx", ".xls", ".csv", ".tsv", ".docx", ".pdf", ".pptx", ".txt", ".md", ".json", ".png", ".jpg", ".jpeg", ".webp", ".gif"}
BRIEF_NAMES = {"ppt提示词", "ppt要求", "ppt制作要求", "汇报要求", "演示要求"}


def read_brief(path: Path) -> dict[str, str]:
    try:
        text = path.read_text(encoding="utf-8-sig")
    except UnicodeDecodeError:
        text = path.read_text(encoding="gb18030")
    fields = {}
    keys = {
        "标题": "title", "主题": "title", "受众": "audience", "演示对象": "audience", "汇报对象": "audience",
        "目的": "purpose", "汇报目的": "purpose", "页数": "pages", "风格": "style", "视觉风格": "style",
    }
    for line in text.splitlines():
        match = re.fullmatch(r"\s*[-*#]*\s*([^：:]+)[：:]\s*(.+)\s*", line)
        if match and (field := keys.get(match[1].strip(" *"))):
            fields[field] = match[2].strip(" *")
    return fields


def discover_current() -> list[Path]:
    ignored = {"output", "presentation_output", "demo", "__pycache__"}
    return [
        p for p in sorted(Path.cwd().iterdir())
        if p.is_file() and p.suffix.lower() in SUPPORTED and not p.name.startswith("~$")
    ]


def main() -> int:
    parser = argparse.ArgumentParser(description="把当前资料快速整理成 PPT")
    parser.add_argument("inputs", nargs="*", help="资料文件；不填写时自动读取当前目录")
    parser.add_argument("--title", default="")
    parser.add_argument("--outdir", default="")
    parser.add_argument("--audience", default="")
    parser.add_argument("--purpose", default="")
    parser.add_argument("--pages", type=int, default=0)
    parser.add_argument("--style", default="", help="视觉风格，默认为双报告蓝色科技风")
    parser.add_argument("--brief", default="", help="单独的 TXT/MD 制作要求，支持标题、受众、目的、页数和风格")
    parser.add_argument("--theme", default="auto", help="可选：直接指定配色主题")
    parser.add_argument("--template-pptx", default="", help="参考 PPT 模板；自动提取背景、字体颜色、配色、布局和图片风格")
    parser.add_argument("--visual-mode", default="auto", choices=["off", "plan", "auto", "assets"], help="自动配图模式")
    parser.add_argument("--visual-assets-dir", default="", help="已生成配图所在目录")
    parser.add_argument("--max-visuals", type=int, default=12, help="最多规划的生成配图数量")
    parser.add_argument("--stage", default="full", choices=["framework", "final", "full"], help="framework 只出框架等确认；final 在确认后详写并生成；full 明确跳过确认直接生成")
    parser.add_argument("--approve-framework", action="store_true", help="确认框架已由用户批准，仅 final 阶段使用")
    parser.add_argument("--framework-spec", default="", help="供 full 或 final 使用的逐页稿 JSON")
    parser.add_argument("--auto-finalize", action="store_true", help="默认内部闭环审校并自动修复，最终只交付定稿")
    args = parser.parse_args()

    paths = [Path(x).expanduser().resolve() for x in args.inputs] if args.inputs else discover_current()
    brief = Path(args.brief).expanduser().resolve() if args.brief else next(
        (p for p in paths if p.suffix.lower() in {".txt", ".md"} and p.stem.casefold() in BRIEF_NAMES), None
    )
    fields = {}
    if brief:
        if brief.suffix.lower() not in {".txt", ".md"}:
            parser.error("--brief 仅支持 TXT 或 Markdown。")
        try:
            fields = read_brief(brief)
        except (OSError, UnicodeError) as error:
            parser.error(f"无法读取制作要求：{error}")
        paths = [p for p in paths if p != brief]
    if not paths:
        print("当前目录没有找到可处理的办公文件。请把资料放到当前目录，或在命令后填写文件路径。", file=sys.stderr)
        return 2
    title = args.title or fields.get("title") or paths[0].stem
    pages = re.fullmatch(r"(\d+)\s*页?|一页?", fields.get("pages", ""))
    target_pages = args.pages or (int(pages[1] or 1) if pages else 0)
    if args.outdir:
        outdir = Path(args.outdir).expanduser().resolve()
    elif args.stage == "final" and args.framework_spec:
        outdir = Path(args.framework_spec).expanduser().resolve().parent
    else:
        outdir = Path.cwd() / "presentation_output" / datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f"{title}.pptx".replace("/", "-").replace("\\", "-")
    script_dir = Path(__file__).resolve().parent
    command = [
        sys.executable, str(script_dir / "run_pipeline.py"),
        "--inputs", *[str(x) for x in paths],
        "--outdir", str(outdir),
        "--title", title,
        "--filename", filename,
        "--audience", args.audience or fields.get("audience", ""),
        "--purpose", args.purpose or fields.get("purpose", ""),
        "--target-pages", str(target_pages),
        "--style", args.style or fields.get("style") or "wspm-dual-report",
        "--theme", args.theme,
        "--visual-mode", args.visual_mode,
        "--max-visuals", str(args.max_visuals),
        "--workflow-stage", args.stage,
        "--auto-finalize",
    ]
    if args.template_pptx:
        command += ["--template-pptx", str(Path(args.template_pptx).expanduser().resolve())]
    if args.visual_assets_dir:
        command += ["--visual-assets-dir", str(Path(args.visual_assets_dir).expanduser().resolve())]
    if args.approve_framework:
        command += ["--approve-framework"]
    if args.framework_spec:
        command += ["--framework-spec", str(Path(args.framework_spec).expanduser().resolve())]
    if args.stage == "framework":
        print(f"已找到 {len(paths)} 份资料，将先生成框架确认稿：{title}")
    else:
        print(f"已找到 {len(paths)} 份资料，将继续生成：{title}")
    completed = subprocess.run(command, check=False)
    return completed.returncode


if __name__ == "__main__":
    raise SystemExit(main())
