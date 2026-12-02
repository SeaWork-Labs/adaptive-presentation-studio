#!/usr/bin/env python3
"""Plan- and asset-level visual QA for Adaptive Presentation Studio.

This script validates deterministic properties that can be checked locally. Semantic/image
content review by a vision-capable host remains a separate required checklist in image_plan.json.
"""
from __future__ import annotations

import argparse
import hashlib
import json
from pathlib import Path
from typing import Any

from PIL import Image

VALID_ENGINES = {"native_ppt", "architecture_blueprint", "material_illustration"}
VALID_STRUCTURES = {"pipeline", "cycle", "hub_spoke", "before_after", "layer_stack", "mechanism", "data_scene", "text_scene", "relationship_network"}
RATIOS = {"16:9": 16/9, "16:10": 16/10, "21:9": 21/9, "1:1": 1.0, "3:4": 3/4}


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def issue(slide: int | None, code: str, severity: str, message: str, **extra: Any) -> dict[str, Any]:
    out = {"slide": slide, "code": code, "severity": severity, "message": message}
    out.update(extra)
    return out


def main() -> int:
    parser = argparse.ArgumentParser(description="检查配图规划、路由与素材基础质量")
    parser.add_argument("--plan", required=True)
    parser.add_argument("--report", required=True)
    parser.add_argument("--assets-dir", default="")
    args = parser.parse_args()

    plan_path = Path(args.plan).expanduser().resolve()
    plan = json.loads(plan_path.read_text(encoding="utf-8"))
    assets_dir = Path(args.assets_dir).expanduser().resolve() if args.assets_dir else None
    issues: list[dict[str, Any]] = []
    hashes: dict[str, list[int]] = {}
    checked_assets = 0

    for item in plan.get("items") or []:
        slide = int(item.get("slide") or 0) or None
        engine = item.get("engine")
        structure = item.get("semantic_structure")
        if engine not in VALID_ENGINES:
            issues.append(issue(slide, "VISUAL_ENGINE_INVALID", "error", "视觉引擎缺失或无效。", engine=engine))
        if structure not in VALID_STRUCTURES:
            issues.append(issue(slide, "SEMANTIC_STRUCTURE_INVALID", "error", "视觉语义结构缺失或无效。", semantic_structure=structure))
        if item.get("label_mode") != "native_overlay":
            issues.append(issue(slide, "LABEL_MODE_NOT_NATIVE", "error", "PPT 模式必须使用原生文字叠加，不能把标签烧进位图。"))
        prompt = str(item.get("prompt") or "")
        if engine != "native_ppt" and not any(x in prompt for x in ("不要生成任何中文", "不要在图中生成任何中文", "不生成文字标签", "不要生成文字")):
            issues.append(issue(slide, "PROMPT_TEXT_GUARD_MISSING", "warning", "提示词缺少禁止图内文字的明确约束。"))
        if structure == "data_scene" and item.get("precision_mode") != "context_only_no_exact_values":
            issues.append(issue(slide, "DATA_PRECISION_RULE_MISSING", "error", "数据场景插图必须声明不承载精确数值。"))
        ref = item.get("reference_policy") or {}
        if ref.get("required") and item.get("status") == "applied" and not ref.get("evidence"):
            issues.append(issue(slide, "REFERENCE_EVIDENCE_MISSING", "warning", "该实体配图要求参考核对，但当前未记录参考证据。", queries=ref.get("queries") or []))
        if len(item.get("match_requirements") or []) < 4:
            issues.append(issue(slide, "MATCH_REQUIREMENTS_WEAK", "warning", "配图资料匹配约束不足。"))
        if len(item.get("editable_labels") or []) > 4:
            issues.append(issue(slide, "TOO_MANY_VISUAL_LABELS", "warning", "原生视觉标签超过 4 个，缩小后可能拥挤。"))

        asset_raw = item.get("asset")
        asset: Path | None = None
        if asset_raw:
            asset = Path(str(asset_raw)).expanduser()
            if not asset.is_absolute() and assets_dir:
                asset = assets_dir / asset.name
        elif assets_dir and item.get("expected_filename"):
            candidate = assets_dir / str(item["expected_filename"])
            if candidate.exists():
                asset = candidate
        if asset and asset.exists():
            checked_assets += 1
            try:
                with Image.open(asset) as im:
                    w, h = im.size
                if min(w, h) < 720:
                    issues.append(issue(slide, "ASSET_RESOLUTION_LOW", "warning", "配图分辨率偏低，投影时可能不清晰。", width=w, height=h))
                expected_ratio = RATIOS.get(str(item.get("aspect_ratio") or ""))
                if expected_ratio:
                    actual = w / max(h, 1)
                    if abs(actual / expected_ratio - 1) > 0.13:
                        issues.append(issue(slide, "ASSET_RATIO_MISMATCH", "warning", "配图宽高比与规划比例差异较大，可能发生过度裁切。", width=w, height=h, aspect_ratio=item.get("aspect_ratio")))
                digest = sha256(asset)
                hashes.setdefault(digest, []).append(slide or 0)
            except Exception as exc:
                issues.append(issue(slide, "ASSET_READ_FAILED", "error", "无法读取配图素材。", error=str(exc)))

    for digest, slides in hashes.items():
        if len(slides) > 1:
            issues.append(issue(None, "DUPLICATE_VISUAL_ASSET", "warning", "同一张位图被多个页面重复使用。", slides=slides, sha256=digest))

    # Default image-style contract: every generated illustration must carry it.
    contract = plan.get("image_style_contract") or {}
    contract_name = str(contract.get("style_name") or "").strip()
    style_missing: list[int] = []
    if contract_name:
        for item in plan.get("items") or []:
            if item.get("engine") == "native_ppt":
                continue
            prompt = str(item.get("prompt") or "")
            if "图片风格" not in prompt or contract_name not in prompt:
                style_missing.append(int(item.get("slide") or 0))
    if style_missing:
        issues.append(issue(
            None, "IMAGE_STYLE_CONTRACT_MISSING", "warning",
            "部分配图提示词未声明默认图片风格合同，生成结果可能与整套视觉不一致。",
            slides=[s for s in style_missing if s],
            style_name=contract_name,
        ))

    errors = [x for x in issues if x["severity"] == "error"]
    warnings = [x for x in issues if x["severity"] == "warning"]
    material_count = sum(1 for x in (plan.get("items") or []) if x.get("engine") == "material_illustration")
    architecture_count = sum(1 for x in (plan.get("items") or []) if x.get("engine") == "architecture_blueprint")
    report = {
        "status": "fail" if errors else ("review" if warnings else "pass"),
        "planned_count": int(plan.get("planned_count", 0) or 0),
        "checked_assets": checked_assets,
        "engine_counts": {"material_illustration": material_count, "architecture_blueprint": architecture_count},
        "error_count": len(errors),
        "warning_count": len(warnings),
        "issues": issues,
        "host_vision_review_required": True,
        "host_vision_checklist": [
            "主体与关键部件完整，未被裁切或遮挡",
            "画面表达与本页核心结论一致，不只是装饰",
            "具体设备/产品/标准相关视觉与已核对参考一致",
            "没有错误文字、伪造数字、错误坐标轴或错误标签指向",
            "缩小到幻灯片实际显示尺寸后仍能一眼看懂主关系",
        ],
    }
    out = Path(args.report).expanduser().resolve()
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    md = [
        "# 视觉审校说明", "",
        f"- 状态：**{'需要修复' if errors else '通过基础检查' if not warnings else '建议复核'}**",
        f"- 规划配图：{report['planned_count']} 张",
        f"- 已检查位图：{checked_assets} 张",
        f"- 材质解释视觉：{material_count} 张",
        f"- 架构视觉：{architecture_count} 张",
        f"- 阻断问题：{len(errors)}",
        f"- 提醒项：{len(warnings)}",
        "", "## 宿主视觉复核必须检查",
    ]
    md.extend(f"- {x}" for x in report["host_vision_checklist"])
    if issues:
        md += ["", "## 自动检查发现"]
        for x in issues[:20]:
            prefix = f"第 {x['slide']} 页" if x.get("slide") else "整份文稿"
            md.append(f"- **{prefix}**：{x['message']}")
    (out.parent / "视觉审校说明.md").write_text("\n".join(md), encoding="utf-8")
    print(str(out))
    return 2 if errors else 0


if __name__ == "__main__":
    raise SystemExit(main())
