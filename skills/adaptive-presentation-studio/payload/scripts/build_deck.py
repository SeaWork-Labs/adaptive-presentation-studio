#!/usr/bin/env python3
"""Render a content-adaptive 16:9 PowerPoint from deck_spec.json.

The renderer intentionally supports multiple visual structures per slide type.
When ``layout`` is ``auto`` it selects a layout from content length, item count,
image aspect ratio and recent layout history to avoid a fixed-template result.
"""
from __future__ import annotations

import argparse
import json
import math
import re
import traceback
from io import BytesIO
from pathlib import Path
from typing import Any

from PIL import Image
from pptx.chart.data import ChartData, XyChartData
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt
from pptx.oxml.xmlchemy import OxmlElement

from text_layout import fit_size, text_height, text_width
from style_engine import DEFAULT_STYLE_ID, STYLE_PRESETS, style_profile

try:
    from icon_library import draw_icon, icon_for_item, resolve_icon
except Exception:  # pragma: no cover - kept as safe fallback
    draw_icon = None
    icon_for_item = None
    resolve_icon = None

try:
    from visual_fillers import draw_filler
except Exception:  # pragma: no cover - kept as safe fallback
    draw_filler = None

THEMES = {
    "wspm-dual-report": {
        "primary": "1B4FC0", "accent": "45B0E8", "highlight": "D9A23B", "background": "FFFFFF",
        "surface": "FFFFFF", "text": "1E2C4C", "muted": "567087", "border": "C7D8EF",
        "positive": "2E7D46", "negative": "C0392B", "soft": "E6F0FC", "soft2": "F4F9FF",
        "page_tint": "F0F7FF", "cover_bg": "03142F", "cover_glow": "0A4EC5", "cover_ink": "FFFFFF",
        "gold": "FFD45A", "gold_deep": "D9A23B", "rule": "45B0E8", "footer_band": "DCE8FA", "footer_ink": "567087",
    },
    "keynote-gold-navy": {
        "primary": "1B3E8F", "accent": "326DC0", "highlight": "C39A1E", "background": "FFFFFF",
        "surface": "FFFFFF", "text": "1B2436", "muted": "6B7A90", "border": "D5E3F5",
        "positive": "1F9D8B", "negative": "D94A4A", "soft": "EAF2FD", "soft2": "F6FAFF",
        "page_tint": "F4F8FE",
        # Keynote 模板融合扩展槽位
        "cover_bg": "020C1E", "cover_glow": "112D76", "cover_ink": "FFFFFF",
        "gold": "FEF39A", "gold_deep": "C39A1E", "rule": "326DC0",
        "footer_band": "CEDCFA", "footer_ink": "6E8BB0",
    },
    "icon-dashboard-blue": {
        "primary": "0042AB", "accent": "2B7CD3", "highlight": "F26A0D", "background": "FFFFFF",
        "surface": "FFFFFF", "text": "1F2A37", "muted": "5A6472", "border": "C9DCF5",
        "positive": "22A58B", "negative": "E05252", "soft": "EDF4FC", "soft2": "F6FAFE",
        "page_tint": "F1F4F9"
    },
    "architecture-reference": {
        "primary": "073B8F", "accent": "1768C4", "highlight": "E9A62B", "background": "F3F5F8",
        "surface": "FFFFFF", "text": "1F2937", "muted": "5B6472", "border": "DDE3EA",
        "positive": "22A58B", "negative": "E05252", "soft": "EEF4FA", "soft2": "F7FAFC",
        "page_tint": "F3F5F8"
    },
    "dify-workflow": {
        "primary": "0046C7", "accent": "4D8CFF", "background": "F7FAFF",
        "surface": "FFFFFF", "text": "111827", "muted": "64748B", "border": "DDE6F1",
        "positive": "10B981", "negative": "EF4444", "soft": "E8F0FF", "soft2": "F3F7FF"
    },
    "modern-blue": {
        "primary": "2457A6", "accent": "F2A900", "background": "F6F8FC",
        "surface": "FFFFFF", "text": "172033", "muted": "667085", "border": "D8E0EA",
        "positive": "237A57", "negative": "B13A3A", "soft": "E9F0FB", "soft2": "EEF2F7"
    },
    "editorial-red": {
        "primary": "A61B2B", "accent": "E6A23C", "background": "FBF7F5",
        "surface": "FFFFFF", "text": "2C2021", "muted": "756468", "border": "E7D9D7",
        "positive": "237A57", "negative": "A61B2B", "soft": "F8E8E9", "soft2": "F2ECE9"
    },
    "warm-neutral": {
        "primary": "5E5147", "accent": "C78545", "background": "FAF8F4",
        "surface": "FFFFFF", "text": "2B2926", "muted": "756F68", "border": "E5DED5",
        "positive": "557A5B", "negative": "A64B45", "soft": "F1E9DE", "soft2": "F3F0EA"
    },
    "creative-purple": {
        "primary": "6542A6", "accent": "EC8F5E", "background": "F8F6FC",
        "surface": "FFFFFF", "text": "201A2E", "muted": "6D657A", "border": "DED8E8",
        "positive": "2A8066", "negative": "B3475B", "soft": "EEE9F8", "soft2": "F2EEF7"
    },
    "fresh-green": {
        "primary": "16725E", "accent": "D8A129", "background": "F4F9F7",
        "surface": "FFFFFF", "text": "17322C", "muted": "60736F", "border": "D5E4DF",
        "positive": "16725E", "negative": "B54B42", "soft": "E3F2ED", "soft2": "ECF4F1"
    },
    "dark-tech": {
        "primary": "8DB4FF", "accent": "FFB657", "background": "0F1726",
        "surface": "182338", "text": "F4F7FB", "muted": "B8C2D1", "border": "31415B",
        "positive": "69D3A7", "negative": "FF8B8B", "soft": "203352", "soft2": "16243A"
    },
    "consulting-light": {
        "primary": "1F3A5F", "accent": "4D78A8", "background": "F7F9FC",
        "surface": "FFFFFF", "text": "111827", "muted": "667085", "border": "D9E1EA",
        "positive": "2A7A5F", "negative": "A84040", "soft": "EAF0F6", "soft2": "F2F5F8"
    },
    "magazine-mono": {
        "primary": "151515", "accent": "D84A62", "background": "F7F6F2",
        "surface": "FFFFFF", "text": "141414", "muted": "6B6B6B", "border": "DCD8D0",
        "positive": "2F7D62", "negative": "C43D4D", "soft": "EEEAE4", "soft2": "F2EFEA"
    },
    "dashboard-light": {
        "primary": "2563EB", "accent": "06A6B8", "background": "F5F8FC",
        "surface": "FFFFFF", "text": "0F172A", "muted": "64748B", "border": "DDE6F1",
        "positive": "10B981", "negative": "EF4444", "soft": "E8F0FF", "soft2": "F0F5FA"
    },
    "academic-blue": {
        "primary": "274C77", "accent": "6096BA", "background": "F6F8FB",
        "surface": "FFFFFF", "text": "183153", "muted": "687789", "border": "D9E1E8",
        "positive": "3B7A57", "negative": "A94442", "soft": "E8F0F6", "soft2": "F0F4F7"
    },
    "teaching-warm": {
        "primary": "2F6B5C", "accent": "F0A23A", "background": "FBF9F3",
        "surface": "FFFFFF", "text": "20342E", "muted": "6B756F", "border": "E4DFD4",
        "positive": "2F7D62", "negative": "B6554B", "soft": "E8F3EE", "soft2": "F6F1E8"
    },
    "brand-pop": {
        "primary": "4C1D95", "accent": "F43F5E", "background": "FFFBFA",
        "surface": "FFFFFF", "text": "1F1530", "muted": "71667B", "border": "E7DBEE",
        "positive": "0F9D75", "negative": "E23D55", "soft": "F2EAFE", "soft2": "FFF0F3"
    },
    "minimal-stone": {
        "primary": "262626", "accent": "7C8A97", "background": "FAFAF8",
        "surface": "FFFFFF", "text": "171717", "muted": "737373", "border": "E5E5E1",
        "positive": "3D7B66", "negative": "A64B45", "soft": "EFEEE9", "soft2": "F5F4F0"
    },
    "luxury-ink": {
        "primary": "2B2926", "accent": "B49A6A", "background": "F6F2EA",
        "surface": "FFFFFF", "text": "1C1B19", "muted": "776F64", "border": "DFD8CC",
        "positive": "5D7A68", "negative": "A04A45", "soft": "ECE5D9", "soft2": "F4EFE7"
    },
    "china-red": {
        "primary": "A51C30", "accent": "D6A649", "background": "FCF8F5",
        "surface": "FFFFFF", "text": "3A2424", "muted": "7B6868", "border": "E9DCD8",
        "positive": "416E5C", "negative": "A51C30", "soft": "F7E9E8", "soft2": "F8F1EC"
    },
    # Backward-compatible names.
    "corporate-blue": {}, "warm-red": {}, "emerald": {}, "dark-navy": {},
}
THEMES["corporate-blue"] = THEMES["modern-blue"]
THEMES["warm-red"] = THEMES["editorial-red"]
THEMES["emerald"] = THEMES["fresh-green"]
THEMES["dark-navy"] = THEMES["dark-tech"]

# Chart kinds accepted from deck_spec / analysis, normalised to the renderer's set.
CHART_KIND_ALIASES = {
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
    "kpi_bar": "progress",
    "progress_bar": "progress",
}

SLIDE_W = 13.333
SLIDE_H = 7.5
MARGIN_X = 0.62
CONTENT_TOP = 1.38
FOOTER_Y = 7.14


def rgb(value: str) -> RGBColor:
    value = value.strip().lstrip("#")
    return RGBColor(int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16))


def valid_hex(value: str) -> bool:
    v = value.strip().lstrip("#")
    return len(v) == 6 and all(c in "0123456789abcdefABCDEF" for c in v)


def add_shape(slide, shape_type, x, y, w, h, fill, line=None, line_width=0.7, adj=None, rot=None, grad=None):
    shape = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    if grad:
        # grad = (color_a, color_b) or (color_a, color_b, angle_degrees)
        c_a, c_b = grad[0], grad[1]
        angle = grad[2] if len(grad) > 2 else 90.0
        try:
            shape.fill.gradient()
            stops = shape.fill.gradient_stops
            stops[0].color.rgb = rgb(c_a)
            stops[0].position = 0.0
            stops[1].color.rgb = rgb(c_b)
            stops[1].position = 1.0
            try:
                shape.fill.gradient_angle = angle
            except Exception:
                pass
        except Exception:
            shape.fill.solid()
            shape.fill.fore_color.rgb = rgb(c_a)
    else:
        shape.fill.solid()
        shape.fill.fore_color.rgb = rgb(fill)
    if line is None and grad:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = rgb(line or fill)
        shape.line.width = Pt(line_width)
    if adj is not None:
        try:
            shape.adjustments[0] = adj
        except Exception:
            pass
    if rot is not None:
        try:
            shape.rotation = rot
        except Exception:
            pass
    return shape


def set_alpha(shape, pct: float):
    """给纯色填充叠加透明度（0-100 = 不透明度百分比）。

    python-pptx 没有暴露 alpha，深色封面的柔和辉光只能靠注入 ``<a:alpha>`` 实现。
    """
    try:
        from pptx.oxml.ns import qn
        sp_pr = shape._element.spPr
        solid = sp_pr.find(qn("a:solidFill"))
        if solid is None:
            return
        srgb = solid.find(qn("a:srgbClr"))
        if srgb is None:
            return
        for old in srgb.findall(qn("a:alpha")):
            srgb.remove(old)
        alpha = srgb.makeelement(qn("a:alpha"), {"val": str(int(max(0.0, min(100.0, pct)) * 1000))})
        srgb.append(alpha)
    except Exception:
        pass


def _kb_bottom(theme, default: float) -> float:
    """深蓝鎏金风的浅色页要为底部蓝色渐变页脚带留出位置。"""
    return 6.46 if is_keynote_gold_navy(theme) else default


# 深色页的 chrome 变体。page_modes 里取值命中这里就走 _render_keynote_dark_slide()。
_KB_DARK_MODES = {"dark-navy-gold", "dark-black-gold"}


def _kb_page_mode(theme, stype: str) -> str:
    """按 template_style.json 的 page_modes 解析某页型该用哪套 chrome。

    合同是唯一事实来源：把某个页型从浅色挪到深色（或反之）应当只改数据，
    而不是再改一次渲染器。取不到合同时回落到内置默认。
    """
    contract = theme.get("_template_style") or {}
    modes = contract.get("page_modes") if isinstance(contract, dict) else None
    if isinstance(modes, dict) and modes:
        value = modes.get(stype) or modes.get("default")
        if isinstance(value, str) and value.strip():
            return value.strip()
    return "dark-navy-gold" if stype in {"cover", "section"} else "light-white-blue"


def set_gradient(shape, stops, angle: float = 90.0):
    """用任意数量的停靠点重建线性渐变（可带透明度），用来做无缝辉光。

    ``stops`` = ``[(pos_0_1, "RRGGBB"), ...]`` 或 ``[(pos, "RRGGBB", alpha_pct), ...]``。
    python-pptx 原生 ``fill.gradient()`` 只支持两个停靠点，且没有透明度，
    直接用两段渐变叠出来会出现肉眼可见的硬接缝。
    """
    try:
        from pptx.oxml.ns import qn
        sp_pr = shape._element.spPr
        for tag in ("a:solidFill", "a:gradFill", "a:noFill", "a:blipFill", "a:pattFill", "a:grpFill"):
            for el in sp_pr.findall(qn(tag)):
                sp_pr.remove(el)
        grad = sp_pr.makeelement(qn("a:gradFill"), {"rotWithShape": "1"})
        gs_lst = grad.makeelement(qn("a:gsLst"), {})
        for stop in stops:
            pos, color = stop[0], stop[1]
            alpha = stop[2] if len(stop) > 2 else None
            gs = grad.makeelement(qn("a:gs"), {"pos": str(int(round(float(pos) * 1000)))})
            clr = grad.makeelement(qn("a:srgbClr"), {"val": str(color).lstrip("#").upper()})
            if alpha is not None:
                clr.append(grad.makeelement(qn("a:alpha"), {"val": str(int(round(float(alpha) * 1000)))}))
            gs.append(clr)
            gs_lst.append(gs)
        grad.append(gs_lst)
        grad.append(grad.makeelement(qn("a:lin"), {"ang": str(int(round(float(angle) * 60000))), "scaled": "0"}))
        ln = sp_pr.find(qn("a:ln"))
        if ln is not None:
            ln.addprevious(grad)
        else:
            sp_pr.append(grad)
    except Exception:
        pass


def _set_typeface(font, name):
    font.name = name
    east_asian = font._rPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}ea")
    if east_asian is None:
        east_asian = OxmlElement("a:ea")
        font._rPr.append(east_asian)
    east_asian.set("typeface", name)


def add_text(slide, text, x, y, w, h, font_size=18, color="172033", bold=False,
             font_name="Microsoft YaHei", align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP,
             margin=0.0, italic=False):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(margin)
    tf.margin_right = Inches(margin)
    tf.margin_top = Inches(margin)
    tf.margin_bottom = Inches(margin)
    tf.vertical_anchor = valign
    for i, line in enumerate(str(text or "").split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_before = p.space_after = Pt(0)
        run = p.add_run()
        run.text = line
        _set_typeface(run.font, font_name)
        run.font.size = Pt(font_size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = rgb(color)
    return box


def add_bullets(slide, items, x, y, w, h, theme, font_name, font_size=17, numbered=False):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.02)
    tf.margin_right = Inches(0.02)
    for i, raw in enumerate(items[:8]):
        item = raw.get("body") or raw.get("text") or raw.get("title") if isinstance(raw, dict) else str(raw)
        prefix = f"{i+1:02d}  " if numbered else "•  "
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = prefix + str(item)
        _set_typeface(p.font, font_name)
        p.font.size = Pt(font_size)
        p.font.color.rgb = rgb(theme["text"])
        p.space_after = Pt(9)
        p.line_spacing = 1.12
    return box


def resolve_path(value: str | None, base: Path) -> Path | None:
    if not value:
        return None
    p = Path(value).expanduser()
    return p.resolve() if p.is_absolute() else (base / p).resolve()


def image_ratio(path: Path | None) -> float | None:
    if not path or not path.exists():
        return None
    try:
        with Image.open(path) as im:
            return im.width / max(im.height, 1)
    except Exception:
        return None


def add_picture_contain(slide, path: Path, x, y, w, h):
    with Image.open(path) as im:
        ratio = im.width / max(im.height, 1)
        picture = str(path)
        if im.format == "WEBP":
            picture = BytesIO()
            im.save(picture, format="PNG")
            picture.seek(0)
    box_ratio = w / h
    if ratio > box_ratio:
        pic_w, pic_h = w, w / ratio
        px, py = x, y + (h - pic_h) / 2
    else:
        pic_h, pic_w = h, h * ratio
        px, py = x + (w - pic_w) / 2, y
    return slide.shapes.add_picture(picture, Inches(px), Inches(py), Inches(pic_w), Inches(pic_h))


def add_picture_cover(slide, path: Path, x, y, w, h):
    with Image.open(path) as im:
        iw, ih = im.width, im.height
    ratio, box_ratio = iw / max(ih, 1), w / h
    # Keep the PowerPoint shape exactly inside its visual slot. Cropping is
    # applied to the picture content, not by enlarging the shape beyond bounds.
    pic = slide.shapes.add_picture(str(path), Inches(x), Inches(y), Inches(w), Inches(h))
    if ratio > box_ratio:
        visible = box_ratio / ratio
        crop = max(0.0, (1 - visible) / 2)
        pic.crop_left = crop
        pic.crop_right = crop
    else:
        visible = ratio / box_ratio
        crop = max(0.0, (1 - visible) / 2)
        pic.crop_top = crop
        pic.crop_bottom = crop
    return pic


def add_visual_labels(slide, labels, theme, font_name, x, y, w, h):
    labels = [str(label).strip() for label in (labels or []) if str(label).strip()][:4]
    if not labels:
        return
    cols = 2 if len(labels) > 1 else 1
    rows = math.ceil(len(labels) / cols)
    gap = 0.12
    label_h = 0.42
    label_w = min(2.35, (w - gap * (cols + 1)) / cols)
    start_y = y + h - rows * (label_h + gap) - 0.06
    for i, label in enumerate(labels):
        col = i % cols
        row = i // cols
        lx = x + gap + col * (label_w + gap)
        ly = start_y + row * (label_h + gap)
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, lx, ly, label_w, label_h, theme["surface"], theme["accent"], 0.8)
        add_text(slide, label, lx + 0.08, ly + 0.08, label_w - 0.16, 0.24, 10.5, theme["primary"], True, font_name, PP_ALIGN.CENTER)


def is_template_strong(theme) -> bool:
    template = theme.get("_template_style") or {}
    return bool(template) and str(template.get("template_strength") or "").lower() == "strong"


def add_image_or_filler(slide, data, x, y, w, h, theme, font_name, base_dir, keyword=""):
    """Place a generated image when available, otherwise draw an on-brand filler.

    This guarantees the visual zone is never left blank: a real photograph takes
    priority, and a themed blue scene panel is the safe fallback.
    """
    img = resolve_path(data.get("image"), base_dir) if isinstance(data, dict) else None
    caption = ""
    if isinstance(data, dict):
        caption = data.get("image_caption") or data.get("visual_caption") or ""
    if img and img.exists():
        add_picture_cover(slide, img, x, y, w, h)
        return img
    if draw_filler is not None:
        vr = data.get("visual_request") or {} if isinstance(data, dict) else {}
        draw_filler(
            slide, x, y, w, h, theme, keyword=keyword or "energy", caption=caption or "", font_name=font_name,
            engine=str(vr.get("engine") or ""), structure=str(vr.get("semantic_structure") or ""),
        )
    else:
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, theme["soft"], theme["border"])
        add_text(slide, "示意图", x, y + h / 2 - 0.2, w, 0.4, 14, theme["muted"], False, font_name, PP_ALIGN.CENTER)
    return None


def derive_keyword(data: dict[str, Any]) -> str:
    """Infer a filler/visual theme keyword from slide content."""
    blob = " ".join(str(data.get(k, "")) for k in ("title", "key_message", "body", "subtitle", "eyebrow"))
    for item in (data.get("items") or []):
        if isinstance(item, dict):
            blob += " " + str(item.get("title", "")) + " " + str(item.get("body", ""))
    return blob


def is_dify_template(theme) -> bool:
    template = theme.get("_template_style") or {}
    text = " ".join(str(x or "") for x in [theme.get("_style_id"), template.get("name"), template.get("source_pptx")]).lower()
    return theme.get("_decorative_mode") == "dify-blue" or "dify" in text or "工作流" in text


def is_architecture_reference(theme) -> bool:
    template = theme.get("_template_style") or {}
    text = " ".join(str(x or "") for x in [theme.get("_style_id"), template.get("name"), template.get("source_image")]).lower()
    return (
        theme.get("_decorative_mode") in {"architecture-reference", "keynote-gold-navy", "wspm-dual-report"}
        or "wspm-dual-report" in text
        or "architecture-blueprint-reference" in text
        or "blue-icon-dashboard" in text
        or "keynote-gold-navy" in text
        or "蓝白架构" in text
        or "蓝白图标" in text
        or "深蓝鎏金" in text
    )


def is_keynote_gold_navy(theme) -> bool:
    """True when the deck uses the v2.3 default 深蓝鎏金 style (Keynote fusion)."""
    template = theme.get("_template_style") or {}
    text = " ".join(str(x or "") for x in [
        theme.get("_style_id"), theme.get("_decorative_mode"),
        template.get("style_id"), template.get("name"),
    ]).lower()
    return (
        theme.get("_decorative_mode") in {"keynote-gold-navy", "wspm-dual-report"}
        or "wspm-dual-report" in text
        or "keynote-gold-navy" in text
        or "深蓝鎏金" in text
        or "鎏金" in text
    )


def is_icon_dashboard(theme) -> bool:
    """True when the deck uses the v2.2 blue/white icon-dashboard style."""
    text = " ".join(str(x or "") for x in [theme.get("_style_id"), theme.get("_header_variant")]).lower()
    return "blue-icon-dashboard" in text or "icon-dashboard" in text


DUAL_REPORT_PALETTE = {
    "primary": "1B4FC0",
    "accent": "45B0E8",
    "highlight": "D9A23B",
    "background": "FFFFFF",
    "surface": "FFFFFF",
    "text": "1E2C4C",
    "muted": "567087",
    "border": "C7D8EF",
    "positive": "2E7D46",
    "negative": "C0392B",
    "soft": "E6F0FC",
    "soft2": "F4F9FF",
    "page_tint": "F0F7FF",
    "cover_bg": "03142F",
    "cover_glow": "0A4EC5",
    "cover_ink": "FFFFFF",
    "gold": "FFD45A",
    "gold_deep": "D9A23B",
    "rule": "45B0E8",
    "footer_band": "DCE8FA",
    "footer_ink": "567087",
}


KEYNOTE_GOLD_NAVY_PALETTE = {
    "primary": "1B3E8F",
    "accent": "326DC0",
    "highlight": "C39A1E",
    "background": "FFFFFF",
    "surface": "FFFFFF",
    "text": "1B2436",
    "muted": "6B7A90",
    "border": "D5E3F5",
    "positive": "1F9D8B",
    "negative": "D94A4A",
    "soft": "EAF2FD",
    "soft2": "F6FAFF",
    "page_tint": "F4F8FE",
    "cover_bg": "020C1E",
    "cover_glow": "112D76",
    "cover_ink": "FFFFFF",
    "gold": "FEF39A",
    "gold_deep": "C39A1E",
    "rule": "326DC0",
    "footer_band": "CEDCFA",
    "footer_ink": "6E8BB0",
}


ICON_DASHBOARD_PALETTE = {
    "primary": "0042AB",
    "accent": "2B7CD3",
    "highlight": "F26A0D",
    "background": "FFFFFF",
    "surface": "FFFFFF",
    "text": "1F2A37",
    "muted": "5A6472",
    "border": "C9DCF5",
    "positive": "22A58B",
    "negative": "E05252",
    "soft": "EDF4FC",
    "soft2": "F6FAFE",
    "page_tint": "F1F4F9",
}

LEGACY_ARCHITECTURE_PALETTE = {
    "primary": "073B8F",
    "accent": "1768C4",
    "highlight": "E9A62B",
    "background": "F3F5F8",
    "surface": "FFFFFF",
    "text": "1F2937",
    "muted": "5B6472",
    "border": "DDE3EA",
    "positive": "22A58B",
    "negative": "E05252",
    "soft": "EEF4FA",
    "soft2": "F7FAFC",
    "page_tint": "F3F5F8",
}


def add_top_progress(slide, theme):
    x0 = 10.72
    for i, width in enumerate((0.36, 0.36, 0.36)):
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x0 + i * 0.46, 0.32, width, 0.12, theme["soft"], theme["border"], 0.3)
    add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x0 + 1.38, 0.32, 0.62, 0.12, theme["accent"], theme["accent"], 0.3)


def add_template_chrome(slide, theme, page_role="content"):
    if not is_dify_template(theme):
        return
    # Dify reference pages use a bright white/blue canvas, small top-right
    # progress pills, and strong blue blocks on section/statement pages.
    add_top_progress(slide, theme)
    if page_role in {"section", "statement"}:
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0.0, 0.0, 3.15, SLIDE_H, theme["primary"], theme["primary"])
        add_shape(slide, MSO_SHAPE.RECTANGLE, 3.15, 0.0, 0.08, SLIDE_H, theme["accent"], theme["accent"])
    elif page_role == "cover":
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0.68, 0.64, 0.08, 5.75, theme["accent"], theme["accent"])
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 10.35, 1.08, 1.55, 0.18, theme["soft"], theme["soft"])
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 10.72, 1.42, 0.98, 0.12, theme["accent"], theme["accent"])
    elif page_role == "chart":
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0.62, 1.22, 0.06, 5.35, theme["accent"], theme["accent"])
    else:
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0.58, 1.36, 0.05, 5.0, theme["soft"], theme["soft"])


def new_slide(prs, theme):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = rgb(theme["background"])
    mode = theme.get("_decorative_mode", "quiet")
    # Decorations are intentionally subtle. They establish style identity without
    # turning every page into the same master template.
    if mode == "grid":
        for i in range(5):
            add_shape(slide, MSO_SHAPE.RECTANGLE, 9.05 + i * 0.72, 0.42, 0.015, 0.7, theme["border"], theme["border"], 0.2)
        add_shape(slide, MSO_SHAPE.RECTANGLE, 9.05, 1.08, 3.55, 0.015, theme["border"], theme["border"], 0.2)
    elif mode == "editorial":
        add_shape(slide, MSO_SHAPE.RECTANGLE, 12.92, 0.0, 0.12, 2.0, theme["accent"], theme["accent"])
        add_shape(slide, MSO_SHAPE.OVAL, 11.92, 6.45, 0.52, 0.52, theme["soft"], theme["soft"])
    elif mode == "dashboard":
        for x in (10.55, 11.18, 11.81):
            add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, 0.37, 0.44, 0.18, theme["soft"], theme["soft"])
    elif mode in ("friendly", "warm"):
        add_shape(slide, MSO_SHAPE.OVAL, 11.70, 0.10, 1.45, 1.45, theme["soft"], theme["soft"])
    elif mode == "dify-blue":
        add_top_progress(slide, theme)
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 11.76, 6.54, 0.52, 0.18, theme["soft"], theme["border"], 0.3)
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0.0, 0.0, 0.06, SLIDE_H, theme["accent"], theme["accent"])
        # bottom hairline reinforces the courseware frame
        add_shape(slide, MSO_SHAPE.RECTANGLE, MARGIN_X, 7.02, 12.1, 0.02, theme["border"], theme["border"], 0.2)
        # small brand mark, top-left
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, MARGIN_X, 0.32, 0.22, 0.22, theme["primary"], theme["primary"], 0.3)
    elif mode == "template":
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 11.25, 0.35, 1.05, 0.16, theme["soft"], theme["soft"])
        add_shape(slide, MSO_SHAPE.RECTANGLE, MARGIN_X, 6.86, 2.3, 0.025, theme["border"], theme["border"], 0.3)
    elif mode == "pop":
        add_shape(slide, MSO_SHAPE.OVAL, 12.12, 0.4, 0.48, 0.48, theme["accent"], theme["accent"])
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 11.56, 6.86, 0.95, 0.12, theme["primary"], theme["primary"])
    elif mode == "tech":
        for x, y, d in ((11.95, 0.45, 0.35), (12.46, 0.86, 0.18), (11.72, 6.78, 0.26)):
            add_shape(slide, MSO_SHAPE.OVAL, x, y, d, d, theme["soft"], theme["border"])
    elif mode == "luxury":
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0.68, 0.48, 0.95, 0.025, theme["accent"], theme["accent"], 0.3)
    elif mode == "formal-red":
        add_shape(slide, MSO_SHAPE.RECTANGLE, 12.93, 0, 0.11, SLIDE_H, theme["accent"], theme["accent"])
    return slide


def add_footer(slide, theme, font_name, source=None, page_no=None):
    footer_mode = theme.get("_footer_mode", "source-page")
    if source and footer_mode != "page-only":
        add_text(slide, f"来源：{source}", MARGIN_X, FOOTER_Y, 10.8, 0.18, 9.5, theme["muted"], False, font_name)
    if page_no is not None:
        add_text(slide, str(page_no), 12.18, FOOTER_Y, 0.55, 0.18, 9.5, theme["muted"], False, font_name, PP_ALIGN.RIGHT)


def add_header(slide, data, theme, font_name, page_no, variant="line"):
    title = data.get("title", "")
    key = data.get("key_message", "")
    if variant == "line":
        variant = theme.get("_header_variant", "hairline")
    if is_dify_template(theme) and variant not in {"band", "sidebar"}:
        variant = "dify"
    if variant == "sidebar":
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 0.19, SLIDE_H, theme["primary"], theme["primary"])
    elif variant == "band":
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, 0.78, theme["primary"], theme["primary"])
    elif variant == "consulting":
        add_shape(slide, MSO_SHAPE.RECTANGLE, MARGIN_X, 0.24, 11.95, 0.025, theme["border"], theme["border"], 0.3)
        add_text(slide, str(data.get("eyebrow") or "EXECUTIVE VIEW").upper(), 10.0, 0.34, 2.55, 0.22, 9.5, theme["muted"], True, font_name, PP_ALIGN.RIGHT)
    elif variant == "editorial":
        add_text(slide, str(data.get("eyebrow") or "FEATURE").upper(), MARGIN_X, 0.30, 2.4, 0.25, 10, theme["accent"], True, font_name)
        add_shape(slide, MSO_SHAPE.RECTANGLE, 3.08, 0.42, 9.45, 0.025, theme["border"], theme["border"], 0.3)
    elif variant == "dashboard":
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, MARGIN_X, 0.31, 1.08, 0.29, theme["soft"], theme["soft"])
        add_text(slide, "OVERVIEW", MARGIN_X + 0.12, 0.37, 0.84, 0.13, 8.7, theme["primary"], True, font_name, PP_ALIGN.CENTER)
    elif variant == "minimal":
        pass
    elif variant == "friendly":
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, MARGIN_X, 0.31, 0.55, 0.25, theme["accent"], theme["accent"])
    elif variant == "dify":
        add_text(slide, str(data.get("eyebrow") or "OVERVIEW").upper(), MARGIN_X, 0.28, 1.35, 0.22, 8.8, theme["accent"], True, font_name)
        add_shape(slide, MSO_SHAPE.RECTANGLE, MARGIN_X, 0.56, 0.78, 0.035, theme["accent"], theme["accent"], 0.2)
        add_top_progress(slide, theme)
    elif variant == "dark":
        add_shape(slide, MSO_SHAPE.RECTANGLE, MARGIN_X, 0.32, 11.95, 0.025, theme["border"], theme["border"], 0.3)
    else:
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, 0.07, theme["primary"], theme["primary"])
    if variant == "band":
        add_text(slide, title, MARGIN_X, 0.22, 11.7, 0.38, 26, theme["surface"], True, font_name)
        if key:
            add_text(slide, key, MARGIN_X, 0.93, 11.8, 0.35, 14, theme["primary"], True, font_name)
    else:
        top = 0.55 if variant in ("consulting", "editorial", "dashboard", "minimal", "friendly", "dark", "dify") else 0.42
        size = 28 if len(str(title)) <= 28 else 24
        add_text(slide, title, MARGIN_X, top, 11.8, 0.55, size, theme["text"], True, font_name)
        if key:
            add_text(slide, key, MARGIN_X, 1.05, 11.85, 0.3, 13.5, theme["primary"], True, font_name)
    add_footer(slide, theme, font_name, data.get("source"), page_no)


def choose_layout(data: dict[str, Any], idx: int, base_dir: Path, history: list[str]) -> str:
    requested = str(data.get("layout", "auto") or "auto")
    if requested != "auto":
        return requested
    stype = data.get("type", "content")
    items = data.get("items") or data.get("bullets") or []
    n = len(items)
    body_len = len(str(data.get("body", ""))) + sum(len(str(x)) for x in data.get("bullets", []))
    image = resolve_path(data.get("image"), base_dir)
    ratio = image_ratio(image)
    variants = {
        "cover": ["split", "minimal", "geometric", "image-panel" if image else "geometric"],
        "agenda": ["numbered", "roadmap"],
        "section": ["solid", "split-number"],
        "statement": ["centered", "split-accent", "editorial", "insight-rail", "poster"],
        "quote": ["centered", "side-mark", "poster"],
        "content": ["editorial", "sidebar", "two-column", "insight-rail", "number-focus" if data.get("value") else "editorial"],
        "text": ["editorial", "sidebar", "two-column", "insight-rail"],
        "cards": ["duo" if n <= 2 else "three-column" if n == 3 else "quad-grid" if n == 4 else "mosaic", "stripe", "staggered"],
        "summary": ["three-column" if n == 3 else "quad-grid" if n == 4 else "mosaic", "stripe"],
        "kpi": ["three-column" if n == 3 else "quad-grid", "stripe"],
        "process": ["horizontal" if n <= 5 else "vertical", "chevron" if n <= 4 else "vertical"],
        "timeline": ["horizontal" if n <= 5 else "vertical", "milestones"],
        "comparison": ["balanced", "versus", "asymmetric"],
        "matrix": ["quadrant", "grid"],
        "chart": ["chart-left", "chart-right", "chart-full", "chart-hero"],
        "table": ["full", "table-notes" if data.get("insights") else "full"],
        "image_feature": ["side-image" if ratio is None or ratio < 1.25 else "top-image", "image-left", "image-right"],
        "image_grid": ["gallery", "featured-grid"],
        "closing": ["action-cards", "minimal-next", "decision"],
    }
    candidates = list(variants.get(stype, variants["content"]))
    style_id = str(data.get("_style_id", "") or "")
    if style_id in STYLE_PRESETS:
        bias = style_profile(style_id).get("layout_bias", {}).get(stype, [])
        # Style bias leads, generic candidates remain as safety fallbacks.
        candidates = list(dict.fromkeys([*bias, *candidates]))
    # Content-aware preferences.
    if stype in ("content", "text") and body_len > 260:
        preferred = ["two-column", "sidebar", "editorial"]
        candidates = list(dict.fromkeys([*preferred, *candidates]))
    if stype == "image_feature" and ratio and ratio > 1.6:
        preferred = ["top-image", "image-left", "image-right"]
        candidates = list(dict.fromkeys([*preferred, *candidates]))
    # Stable but content-sensitive rotation. The same deck does not collapse into
    # a single layout, while reruns with the same content remain deterministic.
    seed = idx + n * 3 + body_len // 90
    choice = candidates[seed % len(candidates)]
    if len(history) >= 2 and history[-1] == history[-2] == choice and len(candidates) > 1:
        choice = candidates[(candidates.index(choice) + 1) % len(candidates)]
    return choice


def add_cover(prs, data, deck, theme, font_name, layout, base_dir):
    slide = new_slide(prs, theme)
    title = data.get("title") or deck.get("title") or "演示文稿"
    subtitle = data.get("subtitle") or deck.get("subtitle") or ""
    meta = "  ·  ".join(x for x in [deck.get("author", ""), deck.get("date", "")] if x)
    img = resolve_path(data.get("image"), base_dir)
    if is_dify_template(theme):
        add_text(slide, str(deck.get("mode", "PRESENTATION")).upper(), 0.95, 0.95, 3.1, 0.28, 11, theme["accent"], True, font_name)
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0.97, 1.34, 0.85, 0.05, theme["accent"], theme["accent"], 0.2)
        add_text(slide, title, 0.93, 1.62, 7.05, 2.05, 35 if len(title) < 18 else 28, theme["text"], True, font_name, valign=MSO_ANCHOR.MIDDLE)
        add_text(slide, subtitle, 0.95, 4.12, 6.9, 0.95, 15.5, theme["muted"], False, font_name)
        add_text(slide, meta, 0.95, 6.5, 6.4, 0.28, 11, theme["muted"], False, font_name)
        # RIGHT hero visual panel: real image when present, else themed filler.
        rx, ry, rw, rh = 8.35, 1.0, 4.32, 5.5
        add_image_or_filler(slide, data, rx, ry, rw, rh, theme, font_name, base_dir, keyword=title or "workflow")
        add_text(slide, "WORKFLOW", rx + 0.3, ry + 0.22, rw - 0.6, 0.26, 10.5, theme["surface"], True, font_name)
        labels = ["INPUT", "WORKFLOW", "OUTPUT"]
        for i, label in enumerate(labels):
            bx = rx + 0.55 + (i % 2) * 1.72
            by = ry + 1.0 + i * 1.18
            add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, bx, by, 1.82, 0.72, theme["surface"], theme["accent"], 0.9)
            add_text(slide, label, bx + 0.16, by + 0.24, 1.5, 0.16, 9.5, theme["primary"], True, font_name, PP_ALIGN.CENTER)
        add_shape(slide, MSO_SHAPE.CHEVRON, rx + 2.45, ry + 1.7, 0.62, 0.38, theme["primary"], theme["primary"])
        add_shape(slide, MSO_SHAPE.CHEVRON, rx + 0.55, ry + 2.9, 0.62, 0.38, theme["primary"], theme["primary"])
        return slide
    if layout in ("typographic", "dashboard-cover", "dark-hero"):
        label = str(deck.get("mode", "PRESENTATION")).upper()
        add_text(slide, label, 0.82, 0.74, 3.2, 0.32, 12, theme["accent"], True, font_name)
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0.82, 1.22, 1.42, 0.06, theme["accent"], theme["accent"])
        add_text(slide, title, 0.82, 1.62, 11.4, 2.05, 47 if len(title) < 19 else 37, theme["text"], True, font_name, valign=MSO_ANCHOR.MIDDLE)
        add_text(slide, subtitle, 0.86, 4.12, 8.6, 0.72, 17, theme["muted"], False, font_name)
        if layout == "dashboard-cover":
            for i, text in enumerate(("OVERVIEW", "EVIDENCE", "ACTION")):
                x = 0.86 + i * 2.55
                add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, 5.62, 2.25, 0.72, theme["surface"], theme["border"])
                add_text(slide, text, x + 0.18, 5.84, 1.9, 0.2, 10, theme["primary"], True, font_name)
        else:
            add_text(slide, meta, 0.86, 6.48, 9.2, 0.28, 11, theme["muted"], False, font_name)
    elif layout in ("consulting", "editorial-cover"):
        panel = theme["primary"] if layout == "editorial-cover" else theme["soft"]
        panel_text = theme["surface"] if layout == "editorial-cover" else theme["primary"]
        add_shape(slide, MSO_SHAPE.RECTANGLE, 9.15, 0, 4.18, SLIDE_H, panel, panel)
        add_text(slide, "01", 9.62, 0.72, 2.7, 1.05, 50, theme["accent"], True, font_name)
        add_text(slide, str(deck.get("mode", "PRESENTATION")).upper(), 9.62, 2.02, 2.9, 0.32, 11, panel_text, True, font_name)
        add_text(slide, title, 0.82, 1.52, 7.75, 2.05, 41 if len(title) < 22 else 33, theme["text"], True, font_name, valign=MSO_ANCHOR.MIDDLE)
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0.82, 3.92, 2.2, 0.07, theme["accent"], theme["accent"])
        add_text(slide, subtitle, 0.86, 4.35, 7.3, 0.78, 17, theme["muted"], False, font_name)
        add_text(slide, meta, 0.86, 6.48, 7.3, 0.28, 11, theme["muted"], False, font_name)
    elif layout == "minimal":
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0.72, 0.75, 0.12, 5.85, theme["accent"], theme["accent"])
        add_text(slide, title, 1.18, 1.38, 10.9, 1.7, 42 if len(title) < 22 else 34, theme["text"], True, font_name, valign=MSO_ANCHOR.MIDDLE)
        add_text(slide, subtitle, 1.22, 3.35, 9.8, 0.75, 18, theme["muted"], False, font_name)
        add_text(slide, meta, 1.22, 6.45, 9.8, 0.28, 11, theme["muted"], False, font_name)
    elif layout == "geometric":
        add_shape(slide, MSO_SHAPE.OVAL, 8.72, 0.08, 4.45, 4.45, theme["soft"], theme["soft"])
        add_shape(slide, MSO_SHAPE.OVAL, 10.3, 3.8, 2.6, 2.6, theme["accent"], theme["accent"])
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 8.1, 4.8, 2.0, 1.2, theme["primary"], theme["primary"])
        add_text(slide, title, 0.9, 1.25, 7.7, 1.75, 40 if len(title) < 22 else 32, theme["text"], True, font_name, valign=MSO_ANCHOR.MIDDLE)
        add_text(slide, subtitle, 0.94, 3.35, 7.0, 0.8, 18, theme["muted"], False, font_name)
        add_text(slide, meta, 0.94, 6.45, 7.0, 0.28, 11, theme["muted"], False, font_name)
    elif layout == "image-panel" and img and img.exists():
        add_picture_cover(slide, img, 0, 0, 6.2, SLIDE_H)
        add_shape(slide, MSO_SHAPE.RECTANGLE, 6.15, 0, 0.16, SLIDE_H, theme["accent"], theme["accent"])
        add_text(slide, title, 6.85, 1.4, 5.7, 1.8, 37 if len(title) < 22 else 31, theme["text"], True, font_name, valign=MSO_ANCHOR.MIDDLE)
        add_text(slide, subtitle, 6.88, 3.6, 5.2, 0.9, 17, theme["muted"], False, font_name)
        add_text(slide, meta, 6.88, 6.45, 5.2, 0.28, 11, theme["muted"], False, font_name)
    else:  # split
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 4.15, SLIDE_H, theme["primary"], theme["primary"])
        add_shape(slide, MSO_SHAPE.RECTANGLE, 4.15, 0, 0.13, SLIDE_H, theme["accent"], theme["accent"])
        add_text(slide, str(deck.get("mode", "PRESENTATION")).upper(), 0.65, 0.75, 2.8, 0.45, 14, theme["surface"], True, font_name)
        for i in range(5):
            h = 0.45 + (i % 3) * 0.32
            add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.68 + i * 0.57, 5.85 - h, 0.28, h, theme["surface"], theme["surface"])
        add_text(slide, title, 4.95, 1.4, 7.25, 1.75, 38 if len(title) < 22 else 31, theme["text"], True, font_name, valign=MSO_ANCHOR.MIDDLE)
        add_text(slide, subtitle, 4.98, 3.6, 6.8, 0.8, 18, theme["muted"], False, font_name)
        add_text(slide, meta, 4.98, 6.45, 6.8, 0.28, 11, theme["muted"], False, font_name)
    return slide


def add_agenda(prs, data, theme, font_name, page_no, layout, base_dir):
    slide = new_slide(prs, theme)
    if is_dify_template(theme):
        add_template_chrome(slide, theme, "content")
        add_text(slide, str(data.get("eyebrow") or "AGENDA").upper(), 0.95, 0.7, 3.0, 0.26, 10, theme["accent"], True, font_name)
        add_text(slide, data.get("title", "内容导航"), 0.92, 1.05, 11.2, 0.6, 26, theme["text"], True, font_name)
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0.95, 1.78, 1.1, 0.05, theme["accent"], theme["accent"], 0.2)
        items = (data.get("items") or data.get("bullets") or [])[:5]
        n = max(1, len(items))
        y0, rh = 2.12, min(0.92, 4.35 / n)
        for i, item in enumerate(items):
            y = y0 + i * (rh + 0.12)
            add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.95, y, 6.55, rh, theme["surface"], theme["border"])
            add_text(slide, f"{i+1:02d}", 1.2, y + 0.12, 0.9, 0.4, 18, theme["accent"], True, font_name)
            title = item.get("title", "") if isinstance(item, dict) else str(item)
            body = item.get("body", "") if isinstance(item, dict) else ""
            add_text(slide, title, 2.1, y + 0.12, 5.2, 0.36, 16, theme["text"], True, font_name)
            if body:
                add_text(slide, body, 2.1, y + 0.5, 5.2, 0.32, 12, theme["muted"], False, font_name)
        add_image_or_filler(slide, data, 7.9, 2.1, 4.7, 4.4, theme, font_name, base_dir, keyword="agenda 导航 流程 内容")
        add_footer(slide, theme, font_name, data.get("source"), page_no)
        return slide
    add_header(slide, data, theme, font_name, page_no, "line")
    items = data.get("items") or data.get("bullets") or []
    if layout == "roadmap":
        y = 3.55
        add_shape(slide, MSO_SHAPE.RECTANGLE, 1.0, y, 11.3, 0.05, theme["border"], theme["border"])
        n = max(1, min(len(items), 6))
        for i, item in enumerate(items[:6]):
            x = 1.05 + i * (11.15 / max(n - 1, 1))
            add_shape(slide, MSO_SHAPE.OVAL, x - 0.22, y - 0.22, 0.44, 0.44, theme["primary"] if i == 0 else theme["surface"], theme["primary"])
            add_text(slide, f"{i+1:02d}", x - 0.35, 2.55 if i % 2 == 0 else 4.05, 0.7, 0.32, 13, theme["accent"], True, font_name, PP_ALIGN.CENTER)
            text = item.get("title", "") if isinstance(item, dict) else str(item)
            add_text(slide, text, x - 0.82, 2.9 if i % 2 == 0 else 4.42, 1.64, 0.75, 15, theme["text"], True, font_name, PP_ALIGN.CENTER)
    else:
        n = max(1, min(len(items), 6))
        card_h = min(0.83, 4.8 / n)
        for i, item in enumerate(items[:6]):
            y = 1.65 + i * (card_h + 0.12)
            add_text(slide, f"{i+1:02d}", 0.9, y + 0.04, 0.7, 0.4, 21, theme["accent"], True, font_name)
            add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 1.75, y, 10.65, card_h, theme["surface"], theme["border"])
            title = item.get("title", "") if isinstance(item, dict) else str(item)
            body = item.get("body", "") if isinstance(item, dict) else ""
            add_text(slide, title, 2.02, y + 0.12, 4.15, 0.34, 17, theme["text"], True, font_name)
            if body:
                add_text(slide, body, 6.25, y + 0.12, 5.75, 0.38, 13, theme["muted"], False, font_name)
    return slide


def add_section(prs, data, theme, font_name, page_no, layout, base_dir):
    slide = new_slide(prs, theme)
    if is_dify_template(theme):
        add_template_chrome(slide, theme, "section")
        add_text(slide, data.get("number", f"{page_no:02d}"), 0.78, 0.95, 1.7, 0.9, 46, theme["accent"], True, font_name)
        add_text(slide, str(data.get("eyebrow") or "SECTION").upper(), 4.12, 1.98, 3.0, 0.3, 11, theme["accent"], True, font_name)
        add_text(slide, data.get("title", "章节"), 4.08, 2.5, 3.45, 1.5, 30, theme["text"], True, font_name, valign=MSO_ANCHOR.MIDDLE)
        sub = data.get("subtitle") or data.get("key_message", "")
        if sub:
            add_text(slide, sub, 4.1, 4.0, 3.3, 0.9, 14, theme["muted"], False, font_name)
        rx, ry, rw, rh = 7.7, 1.25, 4.85, 5.2
        add_image_or_filler(slide, data, rx, ry, rw, rh, theme, font_name, base_dir, keyword=data.get("title", "section"))
        return slide
    if layout == "split-number":
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 4.4, SLIDE_H, theme["primary"], theme["primary"])
        add_text(slide, data.get("number", f"{page_no:02d}"), 0.8, 1.1, 2.8, 1.3, 58, theme["accent"], True, font_name)
        add_text(slide, data.get("title", "章节"), 5.1, 2.25, 7.3, 1.1, 38, theme["text"], True, font_name, valign=MSO_ANCHOR.MIDDLE)
        add_text(slide, data.get("subtitle") or data.get("key_message", ""), 5.15, 3.65, 6.6, 0.75, 17, theme["muted"], False, font_name)
    else:
        slide.background.fill.fore_color.rgb = rgb(theme["primary"])
        add_text(slide, data.get("number", f"{page_no:02d}"), 0.75, 0.75, 2.0, 0.8, 44, theme["accent"], True, font_name)
        add_text(slide, data.get("title", "章节"), 0.75, 2.35, 11.5, 1.1, 39, theme["surface"], True, font_name, valign=MSO_ANCHOR.MIDDLE)
        add_text(slide, data.get("subtitle") or data.get("key_message", ""), 0.78, 3.75, 10.5, 0.7, 17, theme["surface"], False, font_name)
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0.78, 5.9, 2.0, 0.08, theme["accent"], theme["accent"])
    return slide


def add_statement(prs, data, theme, font_name, page_no, layout, base_dir):
    slide = new_slide(prs, theme)
    statement = data.get("key_message") or data.get("statement") or data.get("title", "")
    body = data.get("body", "")
    if is_dify_template(theme):
        add_template_chrome(slide, theme, "statement")
        add_text(slide, str(data.get("eyebrow") or "KEY INSIGHT").upper(), 0.8, 0.95, 2.2, 0.26, 10, theme["accent"], True, font_name)
        add_text(slide, statement, 4.12, 1.7, 7.7, 2.0, 30 if len(statement) < 38 else 25, theme["text"], True, font_name, valign=MSO_ANCHOR.MIDDLE)
        add_text(slide, body, 4.16, 3.95, 7.7, 0.9, 14.5, theme["muted"], False, font_name)
        # Fill the lower band so the page never reads as empty.
        add_image_or_filler(slide, data, 4.12, 5.1, 8.48, 1.55, theme, font_name, base_dir, keyword=statement)
        add_footer(slide, theme, font_name, data.get("source"), page_no)
        return slide
    if layout == "insight-rail":
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0.76, 1.18, 0.11, 4.9, theme["accent"], theme["accent"])
        add_text(slide, str(data.get("eyebrow") or "KEY INSIGHT").upper(), 1.16, 1.18, 2.7, 0.36, 12, theme["primary"], True, font_name)
        add_text(slide, statement, 1.16, 1.75, 10.8, 2.45, 37 if len(statement) < 34 else 29, theme["text"], True, font_name, valign=MSO_ANCHOR.MIDDLE)
        add_text(slide, body, 6.8, 4.75, 5.2, 0.95, 15.5, theme["muted"], False, font_name, PP_ALIGN.RIGHT)
    elif layout == "poster":
        add_text(slide, str(data.get("eyebrow") or "POINT OF VIEW").upper(), 0.78, 0.7, 3.2, 0.34, 11, theme["accent"], True, font_name)
        add_text(slide, statement, 0.78, 1.4, 11.7, 3.35, 42 if len(statement) < 28 else 32, theme["text"], True, font_name, valign=MSO_ANCHOR.MIDDLE)
        add_shape(slide, MSO_SHAPE.RECTANGLE, 10.85, 5.25, 1.55, 0.12, theme["accent"], theme["accent"])
        add_text(slide, body, 0.82, 5.32, 8.6, 0.9, 15.5, theme["muted"], False, font_name)
    elif layout == "split-accent":
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 4.35, SLIDE_H, theme["primary"], theme["primary"])
        add_text(slide, data.get("eyebrow", "核心观点"), 0.72, 0.95, 2.5, 0.42, 14, theme["accent"], True, font_name)
        add_text(slide, statement, 4.95, 1.55, 7.3, 2.25, 34 if len(statement) < 36 else 28, theme["text"], True, font_name, valign=MSO_ANCHOR.MIDDLE)
        add_text(slide, body, 4.98, 4.35, 6.9, 1.0, 17, theme["muted"], False, font_name)
    elif layout == "editorial":
        add_text(slide, data.get("title", "观点"), 0.75, 0.65, 3.5, 0.42, 14, theme["primary"], True, font_name)
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0.75, 1.3, 2.2, 0.08, theme["accent"], theme["accent"])
        add_text(slide, statement, 0.78, 1.72, 11.6, 2.65, 38 if len(statement) < 32 else 30, theme["text"], True, font_name, valign=MSO_ANCHOR.MIDDLE)
        add_text(slide, body, 7.25, 5.3, 5.1, 0.85, 16, theme["muted"], False, font_name, PP_ALIGN.RIGHT)
    else:
        add_shape(slide, MSO_SHAPE.OVAL, 0.75, 0.75, 1.05, 1.05, theme["soft"], theme["soft"])
        add_text(slide, "“", 0.96, 0.75, 0.65, 0.7, 32, theme["primary"], True, font_name, PP_ALIGN.CENTER)
        add_text(slide, statement, 1.15, 2.05, 11.0, 2.1, 38 if len(statement) < 32 else 30, theme["text"], True, font_name, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
        add_text(slide, body, 2.15, 4.65, 9.0, 0.9, 16.5, theme["muted"], False, font_name, PP_ALIGN.CENTER)
    add_footer(slide, theme, font_name, data.get("source"), page_no)
    return slide


def add_content(prs, data, theme, font_name, page_no, layout, base_dir):
    slide = new_slide(prs, theme)
    add_header(slide, data, theme, font_name, page_no, "sidebar" if layout == "sidebar" else "line")
    bullets = data.get("bullets") or data.get("items") or []
    body = data.get("body", "")
    value = data.get("value", "")
    if is_dify_template(theme):
        add_template_chrome(slide, theme, "content")
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0.0, 0.0, 0.16, SLIDE_H, theme["primary"], theme["primary"])
        add_text(slide, str(data.get("eyebrow") or "CONTENT").upper(), 0.95, 0.7, 3.0, 0.26, 10, theme["accent"], True, font_name)
        add_text(slide, data.get("title", ""), 0.92, 1.05, 11.2, 0.6, 26, theme["text"], True, font_name)
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0.95, 1.78, 1.1, 0.05, theme["accent"], theme["accent"], 0.2)
        card_x, card_y, card_w, card_h = 0.95, 2.1, 6.6, 4.4
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, card_x, card_y, card_w, card_h, theme["surface"], theme["border"])
        if bullets:
            add_bullets(slide, bullets, card_x + 0.3, card_y + 0.35, card_w - 0.6, card_h - 0.6, theme, font_name, 15.5)
        elif body:
            add_text(slide, body, card_x + 0.3, card_y + 0.3, card_w - 0.6, card_h - 0.6, 16, theme["text"], False, font_name, valign=MSO_ANCHOR.TOP)
        else:
            add_text(slide, data.get("key_message", ""), card_x + 0.3, card_y + 0.3, card_w - 0.6, card_h - 0.6, 15, theme["muted"], False, font_name)
        add_image_or_filler(slide, data, 7.9, 2.1, 4.7, 4.4, theme, font_name, base_dir, keyword=derive_keyword(data))
        add_footer(slide, theme, font_name, data.get("source"), page_no)
        return slide
    if layout == "insight-rail":
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.78, 1.66, 4.25, 4.84, theme["soft"], theme["soft"])
        add_text(slide, str(data.get("side_title") or "核心判断"), 1.08, 1.98, 3.55, 0.42, 16, theme["primary"], True, font_name)
        add_text(slide, body or data.get("key_message", ""), 1.08, 2.65, 3.55, 2.65, 21, theme["text"], True, font_name)
        add_shape(slide, MSO_SHAPE.RECTANGLE, 5.48, 1.82, 0.055, 4.25, theme["accent"], theme["accent"])
        add_bullets(slide, bullets, 5.92, 1.86, 6.05, 4.35, theme, font_name, 16.5)
    elif layout == "two-column":
        left = data.get("left") or {"title": data.get("left_title", "重点一"), "items": bullets[::2]}
        right = data.get("right") or {"title": data.get("right_title", "重点二"), "items": bullets[1::2]}
        for x, side, fill in [(0.75, left, theme["surface"]), (6.85, right, theme["soft2"])]:
            add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, 1.62, 5.72, 4.95, fill, theme["border"])
            add_text(slide, side.get("title", ""), x + 0.3, 1.95, 5.1, 0.45, 19, theme["text"], True, font_name)
            add_bullets(slide, side.get("items", []), x + 0.3, 2.6, 5.1, 3.55, theme, font_name, 16)
    elif layout == "number-focus" and value:
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.78, 1.7, 4.25, 4.65, theme["primary"], theme["primary"])
        add_text(slide, value, 1.1, 2.45, 3.62, 1.35, 48, theme["surface"], True, font_name, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
        add_text(slide, data.get("value_label", "关键数字"), 1.1, 4.05, 3.62, 0.5, 16, theme["accent"], True, font_name, PP_ALIGN.CENTER)
        add_bullets(slide, bullets, 5.7, 2.0, 6.3, 3.9, theme, font_name, 17)
    elif layout == "sidebar":
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.8, 1.66, 3.15, 4.8, theme["soft"], theme["soft"])
        add_text(slide, data.get("side_title", "核心信息"), 1.1, 2.05, 2.55, 0.45, 18, theme["primary"], True, font_name)
        add_text(slide, body or data.get("key_message", ""), 1.1, 2.7, 2.55, 2.7, 18, theme["text"], True, font_name)
        add_bullets(slide, bullets, 4.55, 1.85, 7.55, 4.45, theme, font_name, 17)
    else:  # editorial
        if body:
            add_text(slide, body, 0.82, 1.78, 4.2, 4.5, 20, theme["text"], True, font_name)
            add_shape(slide, MSO_SHAPE.RECTANGLE, 5.35, 1.83, 0.05, 4.25, theme["accent"], theme["accent"])
            add_bullets(slide, bullets, 5.8, 1.82, 6.25, 4.45, theme, font_name, 16.5)
        else:
            add_bullets(slide, bullets, 1.0, 1.75, 11.2, 4.65, theme, font_name, 18)
    return slide


def add_cards(prs, data, theme, font_name, page_no, layout, base_dir):
    slide = new_slide(prs, theme)
    add_header(slide, data, theme, font_name, page_no, "band" if layout == "mosaic" else "line")
    items = (data.get("items") or [])[:6]
    n = max(1, len(items))
    if is_dify_template(theme):
        add_template_chrome(slide, theme, "content")
        add_text(slide, str(data.get("eyebrow") or "HIGHLIGHTS").upper(), 0.95, 0.7, 3.0, 0.26, 10, theme["accent"], True, font_name)
        add_text(slide, data.get("title", ""), 0.92, 1.05, 11.2, 0.6, 26, theme["text"], True, font_name)
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0.95, 1.78, 1.1, 0.05, theme["accent"], theme["accent"], 0.2)
        if n <= 1:
            item = items[0] if items else {}
            card_x, card_y, card_w, card_h = 0.95, 2.1, 6.7, 4.45
            add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, card_x, card_y, card_w, card_h, theme["surface"], theme["border"])
            marker = item.get("value") or "01"
            add_text(slide, marker, card_x + 0.32, card_y + 0.28, 1.6, 0.55, 30, theme["accent"], True, font_name)
            add_text(slide, item.get("title", ""), card_x + 0.32, card_y + 1.05, card_w - 0.64, 0.7, 19, theme["text"], True, font_name)
            add_text(slide, item.get("body") or item.get("detail", ""), card_x + 0.32, card_y + 1.85, card_w - 0.64, 2.2, 15, theme["muted"], False, font_name, valign=MSO_ANCHOR.TOP)
            add_image_or_filler(slide, data, 7.95, 2.1, 4.65, 4.45, theme, font_name, base_dir, keyword=derive_keyword(data))
        else:
            cols = 3 if n >= 3 else n
            rows = math.ceil(n / cols)
            card_w = (12.1 - 0.3 * (cols - 1)) / cols
            card_h = (4.75 - 0.3 * (rows - 1)) / rows
            for i, item in enumerate(items):
                x = 0.9 + (i % cols) * (card_w + 0.3)
                y = 2.0 + (i // cols) * (card_h + 0.3)
                fill = theme["surface"] if i % 2 == 0 else theme["soft2"]
                add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, card_w, card_h, fill, theme["border"])
                marker = item.get("value") or f"{i+1:02d}"
                add_text(slide, marker, x + 0.24, y + 0.22, 1.0, 0.34, 16, theme["accent"], True, font_name)
                add_text(slide, item.get("title", ""), x + 0.24, y + 0.72, card_w - 0.48, 0.42, 15.5, theme["text"], True, font_name)
                add_text(slide, item.get("body") or item.get("detail", ""), x + 0.24, y + 1.2, card_w - 0.48, max(0.4, card_h - 1.4), 12.5, theme["muted"], False, font_name)
        add_footer(slide, theme, font_name, data.get("source"), page_no)
        return slide
    if layout == "stripe":
        positions = [(0.78, 1.62 + i * (4.9 / max(n, 1)), 11.75, min(0.9, 4.5 / max(n, 1))) for i in range(n)]
    elif layout == "staggered":
        if n <= 3:
            positions = [(0.78 + i * 4.05, 1.72 + (0.34 if i % 2 else 0), 3.75, 4.25) for i in range(n)]
        else:
            positions = [(0.78 + (i % 3) * 4.05, 1.62 + (i // 3) * 2.43 + (0.16 if i % 2 else 0), 3.75, 2.05) for i in range(n)]
    elif layout == "duo":
        positions = [(0.78, 1.75, 5.8, 4.75), (6.75, 1.75, 5.8, 4.75)]
    elif layout == "three-column":
        positions = [(0.73 + i * 4.15, 1.75, 3.9, 4.75) for i in range(min(n, 3))]
    elif layout == "quad-grid":
        positions = [(0.76 + (i % 2) * 6.08, 1.7 + (i // 2) * 2.45, 5.75, 2.18) for i in range(min(n, 4))]
    else:  # mosaic
        positions = []
        widths = [4.05, 3.72, 4.05, 3.72, 4.05, 3.72]
        for i in range(n):
            row, col = i // 3, i % 3
            positions.append((0.72 + col * 4.2, 1.62 + row * 2.5, widths[i], 2.15))
    for i, (item, pos) in enumerate(zip(items, positions)):
        x, y, w, h = pos
        fill = theme["surface"] if i % 2 == 0 else theme["soft2"]
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, fill, theme["border"])
        marker = item.get("value") or f"{i+1:02d}"
        if layout == "stripe":
            add_text(slide, marker, x + 0.22, y + 0.18, 0.82, 0.32, 15, theme["accent"], True, font_name)
            add_text(slide, item.get("title", ""), x + 1.12, y + 0.16, 3.2, 0.34, 16.5, theme["text"], True, font_name)
            add_text(slide, item.get("body") or item.get("detail", ""), x + 4.42, y + 0.16, w - 4.7, 0.4, 13.2, theme["muted"], False, font_name)
        else:
            add_text(slide, marker, x + 0.25, y + 0.2, min(1.25, w - 0.5), 0.42, 18, theme["accent"], True, font_name)
            add_text(slide, item.get("title", ""), x + 0.25, y + 0.78, w - 0.5, 0.58, 18, theme["text"], True, font_name)
            body_h = max(0.45, h - 1.6)
            add_text(slide, item.get("body") or item.get("detail", ""), x + 0.25, y + 1.42, w - 0.5, body_h, 14.5, theme["muted"], False, font_name)
    return slide


def add_process(prs, data, theme, font_name, page_no, layout):
    slide = new_slide(prs, theme)
    add_header(slide, data, theme, font_name, page_no, "line")
    items = (data.get("items") or [])[:7]
    n = max(1, len(items))
    if layout in ("horizontal", "chevron") and n <= 5:
        gap = 0.17
        w = (11.75 - gap * (n - 1)) / n
        for i, item in enumerate(items):
            x = 0.78 + i * (w + gap)
            if layout == "chevron":
                shape = MSO_SHAPE.CHEVRON
                fill = theme["soft"] if i % 2 == 0 else theme["surface"]
            else:
                shape = MSO_SHAPE.ROUNDED_RECTANGLE
                fill = theme["surface"]
            add_shape(slide, shape, x, 2.0, w, 3.9, fill, theme["border"])
            add_text(slide, f"{i+1:02d}", x + 0.2, 2.28, w - 0.4, 0.4, 18, theme["accent"], True, font_name)
            add_text(slide, item.get("title", ""), x + 0.2, 3.02, w - 0.4, 0.7, 17, theme["text"], True, font_name)
            add_text(slide, item.get("body", ""), x + 0.2, 4.02, w - 0.4, 1.3, 13.5, theme["muted"], False, font_name)
    else:
        for i, item in enumerate(items[:6]):
            y = 1.62 + i * 0.84
            add_shape(slide, MSO_SHAPE.OVAL, 0.9, y, 0.52, 0.52, theme["primary"], theme["primary"])
            add_text(slide, str(i + 1), 1.02, y + 0.08, 0.28, 0.22, 13, theme["surface"], True, font_name, PP_ALIGN.CENTER)
            add_text(slide, item.get("title", ""), 1.72, y - 0.02, 3.15, 0.42, 17, theme["text"], True, font_name)
            add_text(slide, item.get("body", ""), 4.85, y - 0.02, 7.1, 0.55, 14.5, theme["muted"], False, font_name)
            if i < len(items[:6]) - 1:
                add_shape(slide, MSO_SHAPE.RECTANGLE, 1.14, y + 0.53, 0.04, 0.31, theme["border"], theme["border"])
    return slide


def add_timeline(prs, data, theme, font_name, page_no, layout):
    slide = new_slide(prs, theme)
    add_header(slide, data, theme, font_name, page_no, "line")
    items = (data.get("items") or [])[:8]
    n = max(1, len(items))
    if layout in ("horizontal", "milestones") and n <= 6:
        y = 3.68
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0.95, y, 11.4, 0.05, theme["border"], theme["border"])
        for i, item in enumerate(items):
            x = 1.0 + i * (11.25 / max(n - 1, 1))
            add_shape(slide, MSO_SHAPE.OVAL, x - 0.21, y - 0.21, 0.42, 0.42, theme["primary"], theme["primary"])
            above = i % 2 == 0
            add_text(slide, item.get("time", str(i + 1)), x - 0.65, 2.18 if above else 4.08, 1.3, 0.34, 14, theme["accent"], True, font_name, PP_ALIGN.CENTER)
            add_text(slide, item.get("title", ""), x - 0.9, 2.55 if above else 4.45, 1.8, 0.52, 15.5, theme["text"], True, font_name, PP_ALIGN.CENTER)
            add_text(slide, item.get("body", ""), x - 0.95, 3.03 if above else 4.96, 1.9, 0.8, 12.5, theme["muted"], False, font_name, PP_ALIGN.CENTER)
    else:
        add_shape(slide, MSO_SHAPE.RECTANGLE, 2.2, 1.75, 0.06, 4.55, theme["border"], theme["border"])
        for i, item in enumerate(items[:6]):
            y = 1.72 + i * 0.78
            add_shape(slide, MSO_SHAPE.OVAL, 1.98, y + 0.08, 0.5, 0.5, theme["primary"], theme["primary"])
            add_text(slide, item.get("time", str(i + 1)), 0.78, y + 0.04, 0.95, 0.4, 14, theme["accent"], True, font_name, PP_ALIGN.RIGHT)
            add_text(slide, item.get("title", ""), 2.8, y, 3.0, 0.4, 17, theme["text"], True, font_name)
            add_text(slide, item.get("body", ""), 5.7, y, 6.2, 0.52, 14.5, theme["muted"], False, font_name)
    return slide


def add_comparison(prs, data, theme, font_name, page_no, layout):
    slide = new_slide(prs, theme)
    add_header(slide, data, theme, font_name, page_no, "band" if layout == "versus" else "line")
    left = data.get("left") or {"title": "左侧", "items": []}
    right = data.get("right") or {"title": "右侧", "items": []}
    if layout == "versus":
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.78, 1.65, 5.45, 4.9, theme["surface"], theme["border"])
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 7.1, 1.65, 5.45, 4.9, theme["soft"], theme["border"])
        add_shape(slide, MSO_SHAPE.OVAL, 6.17, 3.35, 1.0, 1.0, theme["accent"], theme["accent"])
        add_text(slide, "VS", 6.34, 3.65, 0.66, 0.25, 15, theme["surface"], True, font_name, PP_ALIGN.CENTER)
        boxes = [(0.78, left), (7.1, right)]
    elif layout == "asymmetric":
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.78, 1.65, 4.15, 4.9, theme["primary"], theme["primary"])
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 5.25, 1.65, 7.3, 4.9, theme["surface"], theme["border"])
        boxes = [(0.78, left), (5.25, right)]
    else:
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.78, 1.65, 5.75, 4.9, theme["surface"], theme["border"])
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 6.8, 1.65, 5.75, 4.9, theme["soft2"], theme["border"])
        boxes = [(0.78, left), (6.8, right)]
    for i, (x, side) in enumerate(boxes):
        w = 4.15 if layout == "asymmetric" and i == 0 else 7.3 if layout == "asymmetric" else 5.45 if layout == "versus" else 5.75
        inverted = layout == "asymmetric" and i == 0
        color = theme["surface"] if inverted else theme["text"]
        muted = theme["surface"] if inverted else theme["muted"]
        add_text(slide, side.get("title", ""), x + 0.3, 1.98, w - 0.6, 0.5, 20, color, True, font_name)
        add_bullets(slide, side.get("items", []), x + 0.3, 2.75, w - 0.6, 3.35, {**theme, "text": muted}, font_name, 16)
    return slide


def add_matrix(prs, data, theme, font_name, page_no, layout):
    slide = new_slide(prs, theme)
    add_header(slide, data, theme, font_name, page_no, "line")
    items = data.get("items") or []
    x0, y0, w, h = 2.1, 1.72, 9.55, 4.85
    add_shape(slide, MSO_SHAPE.RECTANGLE, x0, y0, w, h, theme["surface"], theme["border"])
    add_shape(slide, MSO_SHAPE.RECTANGLE, x0 + w / 2, y0, 0.04, h, theme["border"], theme["border"])
    add_shape(slide, MSO_SHAPE.RECTANGLE, x0, y0 + h / 2, w, 0.04, theme["border"], theme["border"])
    labels = data.get("quadrants") or ["高价值 / 高可行", "高价值 / 低可行", "低价值 / 高可行", "低价值 / 低可行"]
    coords = [(x0 + 0.22, y0 + 0.18), (x0 + w/2 + 0.24, y0 + 0.18), (x0 + 0.22, y0 + h/2 + 0.18), (x0 + w/2 + 0.24, y0 + h/2 + 0.18)]
    for i, (label, (x, y)) in enumerate(zip(labels, coords)):
        add_text(slide, label, x, y, w/2 - 0.48, 0.34, 14, theme["primary"], True, font_name)
        bucket = [it for it in items if int(it.get("quadrant", 1)) == i + 1][:4]
        add_bullets(slide, [it.get("title", "") for it in bucket], x, y + 0.5, w/2 - 0.5, 1.48, theme, font_name, 14)
    add_text(slide, data.get("x_label", "可行性 →"), x0 + 3.8, 6.65, 2.0, 0.25, 11, theme["muted"], False, font_name, PP_ALIGN.CENTER)
    add_text(slide, data.get("y_label", "价值 ↑"), 0.7, 3.65, 1.0, 0.25, 11, theme["muted"], False, font_name, PP_ALIGN.CENTER)
    return slide


def numeric_values(values: list[Any]) -> list[float | None]:
    result = []
    for value in values:
        try:
            number = float(value)
            result.append(number if math.isfinite(number) else None)
        except (ValueError, TypeError):
            result.append(None)
    return result


def add_shape_bar_chart(slide, spec: dict[str, Any], x, y, w, h, theme, font_name) -> bool:
    """Native shape-based horizontal bar comparison (no chart XML).

    Used for KPI / progress comparisons where the reference style shows a
    compact blue bar with an orange key number rather than a plotted axis.
    """
    categories = [str(c) for c in (spec.get("categories") or [])][:8]
    series = spec.get("series") or []
    if len(categories) < 2 or not series:
        return False
    values = numeric_values(series[0].get("values") or [])[: len(categories)]
    if len(values) < 2 or any(v is None for v in values):
        return False
    peak = max(values) or 1.0
    unit = str(spec.get("unit") or spec.get("y_axis") or "")
    label_w = min(2.6, max(1.5, w * 0.26))
    bar_x = x + label_w + 0.10
    bar_w = max(0.8, w - label_w - 1.30)
    row_h = h / len(categories)
    for i, (cat, val) in enumerate(zip(categories, values)):
        yy = y + i * row_h + row_h * 0.18
        bh = max(0.16, row_h * 0.44)
        add_text(slide, cat, x, yy - 0.02, label_w, bh + 0.06, 10.5, theme["text"], False, font_name,
                 PP_ALIGN.RIGHT, MSO_ANCHOR.MIDDLE)
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, bar_x, yy, bar_w, bh, theme["soft"], theme["soft"], 0.5, adj=0.5)
        fill = _hl(theme) if val == peak else theme["accent"]
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, bar_x, yy, max(0.08, bar_w * (val / peak if peak else 0)), bh, fill, fill, 0.5, adj=0.5)
        add_text(slide, f"{val:,.4g}{unit}", bar_x + bar_w + 0.08, yy - 0.02, 1.20, bh + 0.06, 10.0,
                 _hl(theme) if val == peak else theme["primary"], True, font_name, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
    return True


def add_native_chart(slide, chart_data_spec: dict[str, Any], x, y, w, h, theme, font_name) -> bool:
    if not isinstance(chart_data_spec, dict) or not chart_data_spec:
        return False
    kind = str(chart_data_spec.get("kind") or chart_data_spec.get("type") or "").lower()
    kind = CHART_KIND_ALIASES.get(kind, kind)
    series_specs = chart_data_spec.get("series") or []
    if not isinstance(series_specs, list) or not series_specs:
        return False
    if kind == "progress":
        return add_shape_bar_chart(slide, chart_data_spec, x, y, w, h, theme, font_name)
    try:
        if kind == "scatter":
            x_values = numeric_values(chart_data_spec.get("x_values") or [])
            if not x_values:
                return False
            data = XyChartData()
            for spec in series_specs:
                y_values = numeric_values(spec.get("values") or [])
                xy_series = data.add_series(str(spec.get("name") or "series"))
                for xv, yv in zip(x_values, y_values):
                    if xv is not None and yv is not None:
                        xy_series.add_data_point(xv, yv)
            chart_type = XL_CHART_TYPE.XY_SCATTER
        else:
            categories = chart_data_spec.get("categories") or []
            if not categories:
                return False
            data = ChartData()
            data.categories = [str(c) for c in categories]
            for spec in series_specs:
                values = numeric_values(spec.get("values") or [])
                data.add_series(str(spec.get("name") or "series"), values)
            chart_type = {
                "line": XL_CHART_TYPE.LINE_MARKERS,
                "area": XL_CHART_TYPE.AREA,
                "pie": XL_CHART_TYPE.DOUGHNUT,
                "donut": XL_CHART_TYPE.DOUGHNUT,
                "bar": XL_CHART_TYPE.COLUMN_CLUSTERED,
                "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
                "bar_h": XL_CHART_TYPE.BAR_CLUSTERED,
                "histogram": XL_CHART_TYPE.COLUMN_CLUSTERED,
                "stacked_bar": XL_CHART_TYPE.BAR_STACKED,
                "stacked_column": XL_CHART_TYPE.COLUMN_STACKED,
                "radar": XL_CHART_TYPE.RADAR_MARKERS,
            }.get(kind, XL_CHART_TYPE.COLUMN_CLUSTERED)
        frame = slide.shapes.add_chart(chart_type, Inches(x), Inches(y), Inches(w), Inches(h), data)
        chart = frame.chart
        chart.has_title = False
        chart.has_legend = kind in {"pie", "donut"} or len(series_specs) > 1
        if chart.has_legend:
            chart.legend.position = XL_LEGEND_POSITION.RIGHT
            chart.legend.include_in_layout = False
        palette = [theme["primary"], theme["accent"], theme["positive"], theme["negative"], theme["muted"]]
        for i, series in enumerate(chart.series):
            color = rgb(palette[i % len(palette)])
            try:
                series.format.fill.solid()
                series.format.fill.fore_color.rgb = color
            except Exception:
                pass
            try:
                series.format.line.color.rgb = color
                series.format.line.width = Pt(2.25)
            except Exception:
                pass
        try:
            if kind in {"bar", "column", "bar_h", "histogram", "pie", "donut"}:
                plot = chart.plots[0]
                plot.has_data_labels = True
                _set_typeface(plot.data_labels.font, font_name)
                plot.data_labels.font.size = Pt(11)
                plot.data_labels.font.color.rgb = rgb(theme["text"])
                plot.data_labels.show_value = True
                plot.data_labels.number_format = '#,##0.####"%"' if chart_data_spec.get("unit") == "%" else "#,##0.####"
                if kind in {"pie", "donut"}:
                    plot.data_labels.show_percentage = True
                    plot.data_labels.show_category_name = True
        except Exception:
            pass
        try:
            chart.category_axis.tick_labels.font.size = Pt(11)
            _set_typeface(chart.category_axis.tick_labels.font, font_name)
            chart.category_axis.tick_labels.font.color.rgb = rgb(theme["muted"])
            chart.value_axis.tick_labels.font.size = Pt(11)
            _set_typeface(chart.value_axis.tick_labels.font, font_name)
            chart.value_axis.tick_labels.font.color.rgb = rgb(theme["muted"])
            chart.value_axis.has_major_gridlines = True
            chart.value_axis.major_gridlines.format.line.color.rgb = rgb(theme["border"])
            if chart_data_spec.get("unit") == "%":
                chart.value_axis.tick_labels.number_format = '0.##"%"'
            if kind in {"line", "area"} and len(chart_data_spec.get("categories") or []) > 15:
                chart.category_axis.tick_label_skip = max(2, len(chart_data_spec.get("categories") or []) // 8)
        except Exception:
            pass
        return True
    except Exception:
        return False


def add_chart_visual(slide, data, img: Path | None, x, y, w, h, theme, font_name, base_dir: Path) -> None:
    chart_data = data.get("chart_data") or {}
    if add_native_chart(slide, chart_data, x, y, w, h, theme, font_name):
        return
    if img and img.exists():
        add_picture_contain(slide, img, x, y, w, h)
    elif draw_filler is not None:
        draw_filler(slide, x, y, w, h, theme, keyword="data 图表 趋势 指标", caption="", font_name=font_name)
    else:
        add_text(slide, "图表数据不可用", x + 0.2, y + h / 2 - 0.2, w - 0.4, 0.4, 17, theme["muted"], False, font_name, PP_ALIGN.CENTER)


def add_chart(prs, data, theme, font_name, page_no, layout, base_dir):
    slide = new_slide(prs, theme)
    add_header(slide, data, theme, font_name, page_no, "line")
    img = resolve_path(data.get("image"), base_dir)
    insights = data.get("insights") or data.get("bullets") or []
    if is_dify_template(theme):
        add_template_chrome(slide, theme, "chart")
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.95, 1.58, 7.62, 4.75, theme["surface"], theme["border"])
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 8.88, 1.58, 3.42, 4.75, theme["soft2"], theme["soft2"])
        add_text(slide, data.get("insight_title", "关键解读"), 9.18, 1.92, 2.75, 0.35, 15, theme["primary"], True, font_name)
        add_chart_visual(slide, data, img, 1.18, 1.84, 7.15, 4.18, theme, font_name, base_dir)
        add_bullets(slide, insights, 9.18, 2.58, 2.78, 3.2, theme, font_name, 12.8)
        return slide
    if layout == "chart-hero":
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.72, 1.55, 11.9, 4.15, theme["surface"], theme["border"])
        add_chart_visual(slide, data, img, 0.95, 1.72, 11.45, 3.75, theme, font_name, base_dir)
        for i, insight in enumerate(insights[:3]):
            x = 0.78 + i * 4.02
            add_text(slide, f"{i+1:02d}", x, 5.98, 0.55, 0.28, 12, theme["accent"], True, font_name)
            add_text(slide, insight, x + 0.62, 5.94, 3.15, 0.52, 12.8, theme["text"], True, font_name)
    elif layout == "chart-full":
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.72, 1.55, 11.9, 5.15, theme["surface"], theme["border"])
        add_chart_visual(slide, data, img, 0.95, 1.72, 11.45, 4.75, theme, font_name, base_dir)
    else:
        chart_left = layout != "chart-right"
        ix = 0.72 if chart_left else 5.18
        tx = 8.48 if chart_left else 0.78
        iw = 7.42
        tw = 4.05
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, ix, 1.62, iw, 4.95, theme["surface"], theme["border"])
        add_chart_visual(slide, data, img, ix + 0.18, 1.82, iw - 0.36, 4.55, theme, font_name, base_dir)
        add_text(slide, data.get("insight_title", "关键解读"), tx, 1.85, tw, 0.45, 18, theme["primary"], True, font_name)
        add_bullets(slide, insights, tx, 2.55, tw, 3.55, theme, font_name, 15.5)
    return slide


def add_table_slide(prs, data, theme, font_name, page_no, layout):
    slide = new_slide(prs, theme)
    add_header(slide, data, theme, font_name, page_no, "line")
    columns = data.get("columns") or []
    rows = data.get("rows") or []
    insights = data.get("insights") or []
    table_w = 8.7 if layout == "table-notes" else 11.75
    x = 0.72
    y = 1.62
    table_shape = slide.shapes.add_table(max(1, len(rows) + 1), max(1, len(columns)), Inches(x), Inches(y), Inches(table_w), Inches(4.95))
    table = table_shape.table
    if columns:
        for j, value in enumerate(columns):
            cell = table.cell(0, j)
            cell.text = str(value)
            cell.fill.solid(); cell.fill.fore_color.rgb = rgb(theme["primary"])
            p = cell.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
            for run in p.runs:
                run.font.name = font_name; run.font.size = Pt(13); run.font.bold = True; run.font.color.rgb = rgb(theme["surface"])
    for i, row in enumerate(rows[:8], 1):
        for j, value in enumerate(row[:len(columns)]):
            cell = table.cell(i, j)
            cell.text = str(value)
            cell.fill.solid(); cell.fill.fore_color.rgb = rgb(theme["surface"] if i % 2 else theme["soft2"])
            p = cell.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
            for run in p.runs:
                run.font.name = font_name; run.font.size = Pt(12.5); run.font.color.rgb = rgb(theme["text"])
    if layout == "table-notes":
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 9.7, 1.62, 2.9, 4.95, theme["soft"], theme["soft"])
        add_text(slide, "重点说明", 10.0, 1.98, 2.3, 0.4, 17, theme["primary"], True, font_name)
        add_bullets(slide, insights, 10.0, 2.58, 2.25, 3.4, theme, font_name, 14)
    return slide


def add_image_feature(prs, data, theme, font_name, page_no, layout, base_dir):
    slide = new_slide(prs, theme)
    add_header(slide, data, theme, font_name, page_no, "line")
    img = resolve_path(data.get("image"), base_dir)
    body = data.get("body", "")
    bullets = data.get("bullets") or []
    if is_dify_template(theme):
        add_template_chrome(slide, theme, "content")
        add_image_or_filler(slide, data, 0.95, 1.56, 7.4, 4.9, theme, font_name, base_dir, keyword=derive_keyword(data))
        add_visual_labels(slide, data.get("visual_labels"), theme, font_name, 1.08, 1.7, 7.14, 4.6)
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 8.72, 1.56, 3.55, 4.9, theme["soft2"], theme["soft2"])
        add_text(slide, body, 9.05, 2.0, 2.9, 1.28, 18, theme["text"], True, font_name)
        add_bullets(slide, bullets, 9.05, 3.55, 2.85, 2.15, theme, font_name, 12.8)
        return slide
    if layout == "top-image":
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.72, 1.55, 11.9, 3.45, theme["surface"], theme["border"])
        if img and img.exists():
            add_picture_cover(slide, img, 0.82, 1.65, 11.7, 3.25)
            add_visual_labels(slide, data.get("visual_labels"), theme, font_name, 0.82, 1.65, 11.7, 3.25)
        add_text(slide, body, 0.82, 5.35, 5.4, 1.0, 17, theme["text"], True, font_name)
        add_bullets(slide, bullets, 6.5, 5.25, 5.55, 1.25, theme, font_name, 14.5)
    else:
        image_left = layout in ("side-image", "image-left")
        ix, tx = (0.72, 7.15) if image_left else (7.2, 0.78)
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, ix, 1.58, 5.45, 4.95, theme["surface"], theme["border"])
        if img and img.exists():
            add_picture_cover(slide, img, ix + 0.1, 1.68, 5.25, 4.75)
            add_visual_labels(slide, data.get("visual_labels"), theme, font_name, ix + 0.1, 1.68, 5.25, 4.75)
        add_text(slide, body, tx, 2.05, 5.55, 1.5, 20, theme["text"], True, font_name)
        add_bullets(slide, bullets, tx, 3.85, 5.45, 2.2, theme, font_name, 15.5)
    return slide


def add_image_grid(prs, data, theme, font_name, page_no, layout, base_dir):
    slide = new_slide(prs, theme)
    add_header(slide, data, theme, font_name, page_no, "line")
    images = data.get("images") or []
    captions = data.get("captions") or []
    if is_dify_template(theme):
        add_template_chrome(slide, theme, "content")
        n = max(1, min(len(images), 6))
        cols = 3 if n > 2 else n
        rows = math.ceil(n / max(cols, 1))
        cell_w = (11.45 - 0.24 * (cols - 1)) / max(cols, 1)
        cell_h = (4.72 - 0.24 * (rows - 1)) / max(rows, 1)
        for i in range(n):
            x = 0.92 + (i % cols) * (cell_w + 0.24)
            y = 1.66 + (i // cols) * (cell_h + 0.24)
            add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, cell_w, cell_h, theme["surface"], theme["border"])
            path = resolve_path(images[i], base_dir)
            cap_h = 0.42 if i < len(captions) and captions[i] else 0.1
            if path and path.exists():
                add_picture_cover(slide, path, x + 0.08, y + 0.08, cell_w - 0.16, cell_h - cap_h - 0.08)
            else:
                kw = captions[i] if i < len(captions) and captions[i] else "image"
                if draw_filler is not None:
                    draw_filler(slide, x + 0.08, y + 0.08, cell_w - 0.16, cell_h - cap_h - 0.08, theme, keyword=kw, caption="", font_name=font_name)
            if i < len(captions) and captions[i]:
                add_text(slide, captions[i], x + 0.12, y + cell_h - 0.32, cell_w - 0.24, 0.22, 10.5, theme["muted"], False, font_name, PP_ALIGN.CENTER)
        return slide
    if layout == "featured-grid" and images:
        positions = [(0.72, 1.58, 6.4, 4.95), (7.35, 1.58, 2.55, 2.35), (10.05, 1.58, 2.55, 2.35), (7.35, 4.18, 2.55, 2.35), (10.05, 4.18, 2.55, 2.35)]
    else:
        n = max(1, min(len(images), 6)); cols = 3 if n > 4 else 2; rows = math.ceil(n / cols)
        cell_w = (11.85 - 0.24 * (cols - 1)) / cols; cell_h = (4.95 - 0.24 * (rows - 1)) / rows
        positions = [(0.72 + (i % cols) * (cell_w + 0.24), 1.58 + (i // cols) * (cell_h + 0.24), cell_w, cell_h) for i in range(n)]
    for i, pos in enumerate(positions[:len(images)]):
        x, y, w, h = pos
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, theme["surface"], theme["border"])
        path = resolve_path(images[i], base_dir)
        cap_h = 0.48 if i < len(captions) and captions[i] else 0.12
        if path and path.exists(): add_picture_cover(slide, path, x + 0.08, y + 0.08, w - 0.16, h - cap_h - 0.1)
        if i < len(captions) and captions[i]: add_text(slide, captions[i], x + 0.12, y + h - 0.38, w - 0.24, 0.25, 11.5, theme["muted"], False, font_name, PP_ALIGN.CENTER)
    return slide


def add_closing(prs, data, theme, font_name, page_no, layout, base_dir):
    slide = new_slide(prs, theme)
    items = (data.get("items") or [])[:4]
    if is_dify_template(theme):
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 3.6, SLIDE_H, theme["primary"], theme["primary"])
        add_text(slide, str(data.get("eyebrow") or "NEXT MOVES").upper(), 0.7, 1.5, 2.5, 0.3, 12, theme["accent"], True, font_name)
        add_text(slide, data.get("title", "下一步行动"), 0.7, 2.1, 2.7, 1.6, 32, theme["surface"], True, font_name, valign=MSO_ANCHOR.MIDDLE)
        n = max(1, len(items))
        if n <= 2:
            for i, item in enumerate(items[:2]):
                y = 1.75 + i * 2.45
                add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 4.1, y, 4.0, 2.05, theme["surface"], theme["border"])
                add_text(slide, f"{i+1:02d}", 4.35, y + 0.22, 1.0, 0.34, 16, theme["accent"], True, font_name)
                add_text(slide, item.get("title", ""), 4.35, y + 0.7, 3.5, 0.5, 16, theme["text"], True, font_name)
                add_text(slide, item.get("body", ""), 4.35, y + 1.25, 3.5, 0.7, 12.5, theme["muted"], False, font_name)
            add_image_or_filler(slide, data, 8.55, 1.75, 3.95, 4.35, theme, font_name, base_dir, keyword="action 行动 建议 流程")
        else:
            cols, rows = 2, math.ceil(n / 2)
            cw = (8.7 - 0.25 * (cols - 1)) / cols
            ch = (4.4 - 0.25 * (rows - 1)) / rows
            for i, item in enumerate(items):
                x = 4.1 + (i % cols) * (cw + 0.25)
                y = 1.7 + (i // cols) * (ch + 0.25)
                add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, cw, ch, theme["surface"], theme["border"])
                add_text(slide, f"{i+1:02d}", x + 0.25, y + 0.18, 1.0, 0.32, 15, theme["accent"], True, font_name)
                add_text(slide, item.get("title", ""), x + 0.25, y + 0.62, cw - 0.5, 0.5, 15.5, theme["text"], True, font_name)
                add_text(slide, item.get("body", ""), x + 0.25, y + 1.12, cw - 0.5, 0.9, 12.5, theme["muted"], False, font_name)
        add_footer(slide, theme, font_name, data.get("source"), page_no)
        return slide
    if layout == "decision":
        add_text(slide, str(data.get("eyebrow") or "NEXT MOVES").upper(), 0.78, 0.72, 3.0, 0.3, 11, theme["accent"], True, font_name)
        add_text(slide, data.get("title", "下一步行动"), 0.78, 1.22, 6.15, 0.82, 36, theme["text"], True, font_name)
        add_text(slide, "把结论转成明确动作、责任和节奏。", 0.82, 2.32, 5.35, 0.68, 17, theme["muted"], False, font_name)
        add_shape(slide, MSO_SHAPE.RECTANGLE, 6.55, 0.88, 0.06, 5.65, theme["accent"], theme["accent"])
        for i, item in enumerate(items):
            y = 1.08 + i * 1.33
            add_text(slide, f"{i+1:02d}", 7.0, y, 0.62, 0.34, 15, theme["accent"], True, font_name)
            add_text(slide, item.get("title", ""), 7.72, y - 0.02, 4.5, 0.42, 17, theme["text"], True, font_name)
            add_text(slide, item.get("body", ""), 7.72, y + 0.44, 4.55, 0.54, 13.5, theme["muted"], False, font_name)
        add_footer(slide, theme, font_name, data.get("source"), page_no)
    elif layout == "minimal-next":
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 4.1, SLIDE_H, theme["primary"], theme["primary"])
        add_text(slide, data.get("title", "下一步"), 4.8, 1.2, 7.4, 0.8, 36, theme["text"], True, font_name)
        add_bullets(slide, [f"{it.get('title','')}：{it.get('body','')}" for it in items], 4.85, 2.45, 7.0, 3.2, theme, font_name, 17, numbered=True)
        add_text(slide, data.get("footer", "THANK YOU"), 4.85, 6.35, 5.2, 0.4, 13, theme["accent"], True, font_name)
    else:
        add_header(slide, data, theme, font_name, page_no, "band")
        n = max(1, len(items)); gap = 0.18; w = (11.8 - gap * (n - 1)) / n
        for i, item in enumerate(items):
            x = 0.75 + i * (w + gap)
            add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, 1.72, w, 4.72, theme["surface"] if i % 2 == 0 else theme["soft2"], theme["border"])
            add_text(slide, f"{i+1:02d}", x + 0.22, 1.98, w - 0.44, 0.4, 18, theme["accent"], True, font_name)
            add_text(slide, item.get("title", ""), x + 0.22, 2.72, w - 0.44, 0.62, 18, theme["text"], True, font_name)
            add_text(slide, item.get("body", ""), x + 0.22, 3.62, w - 0.44, 1.45, 14.5, theme["muted"], False, font_name)
            meta = " / ".join(v for v in [item.get("owner", ""), item.get("timing", "")] if v)
            if meta:
                add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x + 0.22, 5.55, w - 0.44, 0.44, theme["soft"], theme["soft"])
                add_text(slide, meta, x + 0.3, 5.66, w - 0.6, 0.2, 10.5, theme["primary"], True, font_name)
    return slide


def load_theme(deck: dict[str, Any]) -> tuple[dict[str, str], str]:
    cfg = deck.get("theme") or {}
    style_id = DEFAULT_STYLE_ID
    if isinstance(cfg, dict):
        style_id = str(cfg.get("visual_style") or cfg.get("style_id") or style_id)
    profile = style_profile(style_id)
    name = cfg.get("name", profile.get("theme_name", "modern-blue")) if isinstance(cfg, dict) else str(cfg)
    theme = dict(THEMES.get(name, THEMES.get(profile.get("theme_name", "modern-blue"), THEMES["modern-blue"])))
    font_name = "Microsoft YaHei"
    if isinstance(cfg, dict):
        for key, value in (cfg.get("custom_colors") or {}).items():
            if key in theme and isinstance(value, str) and valid_hex(value):
                theme[key] = value.strip().lstrip("#").upper()
        font_name = cfg.get("font_cn") or font_name
    template_style = cfg.get("template_style") if isinstance(cfg, dict) else {}
    theme["_style_id"] = style_id
    theme["_header_variant"] = (cfg.get("header_variant") if isinstance(cfg, dict) else None) or profile.get("header_variant", "hairline")
    theme["_footer_mode"] = (cfg.get("footer_mode") if isinstance(cfg, dict) else None) or profile.get("footer_mode", "source-page")
    theme["_decorative_mode"] = (cfg.get("decorative_mode") if isinstance(cfg, dict) else None) or profile.get("decorative_mode", "quiet")
    theme["_density"] = (cfg.get("density") if isinstance(cfg, dict) else None) or profile.get("density", "balanced")
    theme["_template_style"] = template_style if isinstance(template_style, dict) else {}
    hints = (theme["_template_style"].get("render_hints") or {}) if isinstance(theme["_template_style"], dict) else {}
    theme["_brand_tagline"] = str(hints.get("footer_tagline_default") or "")
    if is_architecture_reference(theme):
        # The dual-report default owns its palette; older style ids retain their
        # historical palettes so previously generated decks remain reproducible.
        if style_id == "wspm-dual-report":
            base = DUAL_REPORT_PALETTE
            theme["_decorative_mode"] = "wspm-dual-report"
            theme["_footer_mode"] = "minimal-source"
        elif style_id == "architecture-blueprint-reference":
            base = LEGACY_ARCHITECTURE_PALETTE
            theme["_decorative_mode"] = "architecture-reference"
            theme["_footer_mode"] = "minimal-source"
        elif is_keynote_gold_navy(theme) or style_id == "keynote-gold-navy":
            base = KEYNOTE_GOLD_NAVY_PALETTE
            theme["_decorative_mode"] = "keynote-gold-navy"
            theme["_footer_mode"] = "brand-tagline"
        else:
            base = ICON_DASHBOARD_PALETTE
            theme["_decorative_mode"] = "architecture-reference"
            theme["_footer_mode"] = "minimal-source"
        theme.update(base)
        theme["_header_variant"] = "reference-band"
        for key, value in (cfg.get("custom_colors") or {}).items() if isinstance(cfg, dict) else []:
            if key in theme and isinstance(value, str) and valid_hex(value):
                theme[key] = value.strip().lstrip("#").upper()
    if is_dify_template(theme):
        theme.update({
            "primary": "0040C0",
            "accent": "2E86FF",
            "background": "F5F8FF",
            "surface": "FFFFFF",
            "soft": "E8F0FF",
            "soft2": "F1F6FF",
            "border": "D8E6FA",
        })
        theme["_decorative_mode"] = "dify-blue"
        theme["_header_variant"] = "dify"
    return theme, font_name


def remove_last_slide(prs: Presentation) -> None:
    """Remove a partially rendered last slide using python-pptx internals."""
    if not prs.slides:
        return
    slide_id = prs.slides._sldIdLst[-1]  # type: ignore[attr-defined]
    rel_id = slide_id.rId
    prs.part.drop_rel(rel_id)
    del prs.slides._sldIdLst[-1]  # type: ignore[attr-defined]



def _arch_role_label(stype: str) -> str:
    return {
        "cover": "OVERVIEW", "agenda": "ROADMAP", "section": "HIGH-LEVEL",
        "statement": "KEY INSIGHT", "quote": "KEY INSIGHT", "content": "OVERVIEW",
        "cards": "MODULE VIEW", "summary": "SUMMARY", "process": "DATA FLOW",
        "timeline": "ROADMAP", "comparison": "COMPARISON", "matrix": "MATRIX",
        "chart": "DATA ANALYSIS", "table": "DATA TABLE", "image_feature": "VISUAL VIEW",
        "image_grid": "VISUAL GRID", "closing": "NEXT ACTIONS",
    }.get(stype, "OVERVIEW")


def _arch_points(data: dict[str, Any]) -> list[str]:
    points: list[str] = []
    for key in ("bullets", "insights"):
        for item in data.get(key) or []:
            if isinstance(item, dict):
                value = item.get("body") or item.get("title") or item.get("text")
            else:
                value = item
            if value:
                points.append(str(value))
    for item in data.get("items") or []:
        if isinstance(item, dict):
            value = item.get("body") or item.get("title") or item.get("value")
        else:
            value = item
        if value:
            points.append(str(value))
    if data.get("key_message"):
        points.insert(0, str(data.get("key_message")))
    if data.get("body"):
        points.append(str(data.get("body")))
    return list(dict.fromkeys(x.strip() for x in points if x and x.strip()))[:8]


def _hl(theme) -> str:
    """Highlight colour used for key numbers (orange in the default style)."""
    return str(theme.get("highlight") or theme.get("accent") or "F26A0D")


def _arch_icon(slide, cx: float, cy: float, size: float, color: str, theme, variant: int = 0, name: str | None = None):
    """Draw a native icon centred on (cx, cy).

    When ``name`` resolves to a semantic icon from ``icon_library`` the glyph is
    drawn with the shared icon set; otherwise the legacy geometric motif is kept
    so older decks stay reproducible.
    """
    if name and draw_icon is not None:
        draw_icon(slide, name, cx - size / 2, cy - size / 2, size, color)
        return
    add_shape(slide, MSO_SHAPE.OVAL, cx-size/2, cy-size/2, size, size, theme["surface"], color, 1.2)
    if variant % 4 == 0:
        add_shape(slide, MSO_SHAPE.RECTANGLE, cx-size*0.18, cy-size*0.20, size*0.36, size*0.07, color, color)
        add_shape(slide, MSO_SHAPE.RECTANGLE, cx-size*0.18, cy-size*0.03, size*0.36, size*0.07, color, color)
        add_shape(slide, MSO_SHAPE.RECTANGLE, cx-size*0.18, cy+size*0.14, size*0.36, size*0.07, color, color)
    elif variant % 4 == 1:
        add_shape(slide, MSO_SHAPE.OVAL, cx-size*0.20, cy-size*0.20, size*0.16, size*0.16, color, color)
        add_shape(slide, MSO_SHAPE.OVAL, cx+size*0.04, cy-size*0.02, size*0.16, size*0.16, color, color)
        add_shape(slide, MSO_SHAPE.OVAL, cx-size*0.18, cy+size*0.14, size*0.16, size*0.16, color, color)
    elif variant % 4 == 2:
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx-size*0.22, cy-size*0.20, size*0.44, size*0.38, theme["soft2"], color, 1.0)
        add_shape(slide, MSO_SHAPE.RECTANGLE, cx-size*0.03, cy-size*0.34, size*0.06, size*0.16, color, color)
    else:
        add_shape(slide, MSO_SHAPE.DIAMOND, cx-size*0.18, cy-size*0.18, size*0.36, size*0.36, theme["soft2"], color, 1.0)


# 无语义命中时的轮换池：保证同一页图标多样，而不是重复同一个占位图形。
_ICON_ROTATION = (
    "check_circle", "target", "gear", "trend_up", "layers",
    "gauge", "clipboard", "rocket", "star", "puzzle", "signal", "flag",
)


def _icon_palette(theme: dict[str, Any]) -> list[str]:
    """参考图的图标语言：同一页里徽章底色轮换，视觉上才有多样性。"""
    return [
        theme["accent"],
        theme["primary"],
        theme.get("positive") or "22A58B",
        _hl(theme),
        "6B4BC3",
        theme["accent"],
    ]


def _pick_icon(item: Any, *extra: Any, default: str = "diamond", index: int | None = None) -> str:
    """Resolve a semantic icon for a deck item.

    语义命中优先；完全没命中时按行号轮换，保证同一页的图标有变化，
    而不是清一色同一个占位图形。
    """
    if icon_for_item is None:
        return default
    try:
        icon = icon_for_item(item, *extra, default=default)
    except Exception:
        return default
    if index is not None and icon == default:
        explicit = isinstance(item, dict) and str(item.get("icon") or "").strip()
        if not explicit:
            return _ICON_ROTATION[index % len(_ICON_ROTATION)]
    return icon


def _arch_badge_icon(slide, x: float, y: float, size: float, icon: str, fill: str):
    """Circular filled badge with a white glyph — the reference deck's icon language."""
    if draw_icon is not None:
        draw_icon(slide, icon, x, y, size, fill, badge="circle", badge_fill=fill, badge_ink="FFFFFF")
        return
    add_shape(slide, MSO_SHAPE.OVAL, x, y, size, size, fill, fill)
    add_shape(slide, MSO_SHAPE.OVAL, x + size * 0.30, y + size * 0.30, size * 0.40, size * 0.40, "FFFFFF", "FFFFFF")


def _cjk_spaced(text: str, gap: str = " ") -> str:
    """「智能引领 组织活化」-> 字距拉开的页脚标语（模板母版的排版特征）。"""
    s = re.sub(r"\s+", " ", str(text or "").strip())
    parts = ["   " if c == " " else c for c in s]
    return gap.join(parts)


def _set_vertical_text(text_frame) -> None:
    """竖排文字：模板封面右侧的鎏金品牌语。"""
    try:
        from pptx.oxml.ns import qn
        body_pr = text_frame._txBody.find(qn("a:bodyPr"))
        if body_pr is not None:
            body_pr.set("vert", "eaVert")
    except Exception:
        pass


def _kb_title_fit(text: str, box_w: float, sizes=(24.0, 21.0, 18.5, 16.5, 15.0, 13.5)):
    """按可用宽度自适应标题字号并截断，避免长标题折行压到蓝色分隔线。"""
    s = str(text or "").strip()
    if not s:
        return sizes[0], ""

    def weight(t: str) -> float:
        return sum(1.0 if ord(c) > 0x2E80 else 0.56 for c in t)

    avail = max(1.0, box_w - 0.12)
    w = weight(s)
    size = sizes[-1]
    for cand in sizes:
        if w * (cand / 72.0) <= avail:
            size = cand
            break
    out = s
    if w * (size / 72.0) > avail:
        limit = max(6, int(avail / (size / 72.0)) - 1)
        out = s[:limit] + "…"
    return size, out


def _keynote_footer_band(slide, theme, font_name, y=6.54, h=0.96, tagline=""):
    """模板内容母版的蓝色渐变页脚带：三段渐变 + 斜向光带 + 光斑。"""
    top_c = str(theme.get("footer_band") or "CEDCFA")
    band = add_shape(slide, MSO_SHAPE.RECTANGLE, 0.0, y, 13.333, h, top_c, top_c, 0.0)
    set_gradient(band, [(0.0, "FBFBFF"), (42.0, top_c), (100.0, "99C1EF")], 90.0)
    # 所有装饰元素都必须留在画布内，否则版式检查会判越界。
    for x, yy, w, col in ((0.9, y + 0.20, 5.6, "FFFFFF"), (3.6, y + 0.66, 6.4, "EAF4FF"),
                          (8.2, y + 0.12, 4.8, "FFFFFF"), (5.0, y + 0.78, 7.2, "DCEBFF")):
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, yy, w, 0.030, col, col, 0.0, adj=0.5, rot=-14.0)
    for x, yy, d, col in ((0.34, y + 0.46, 0.14, "FFFFFF"), (0.82, y + 0.72, 0.09, "F2F8FF"),
                          (1.46, y + 0.30, 0.07, "FFFFFF"), (3.02, y + 0.62, 0.11, "F2F8FF"),
                          (5.68, y + 0.38, 0.08, "FFFFFF"), (7.94, y + 0.68, 0.13, "F2F8FF"),
                          (9.86, y + 0.26, 0.10, "FFFFFF"), (11.30, y + 0.58, 0.07, "F2F8FF"),
                          (12.34, y + 0.40, 0.12, "FFFFFF"), (12.92, y + 0.74, 0.08, "EAF4FF")):
        add_shape(slide, MSO_SHAPE.OVAL, x, yy, d, d, col, col, 0.0)
    if tagline:
        add_text(slide, _cjk_spaced(tagline), 0.0, y + h * 0.50, 13.333, 0.34, 11.0,
                 str(theme.get("footer_ink") or "6E8BB0"), False, font_name,
                 PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)


def _keynote_light_board(slide, data, theme, font_name, page_no, stype):
    """模板内容母版：白底 + 左上深墨标题 + 蓝色双线分隔 + 蓝色渐变页脚带。"""
    add_shape(slide, MSO_SHAPE.RECTANGLE, 0.0, 0.0, 13.333, 7.5, theme["background"], theme["background"])
    title = str(data.get("title") or "")
    role = str(data.get("eyebrow_en") or _arch_role_label(stype))
    rule_c = str(theme.get("rule") or theme["accent"])
    subtitle = str(data.get("subtitle") or "").strip()
    inline_sub = bool(subtitle) and stype not in {"cover", "section"} and len(subtitle) <= 60
    title_size, title_text = _kb_title_fit(title, 8.55 if inline_sub else 12.30)
    # 小号英文角色标签
    add_text(slide, role, 0.62, 0.17, 6.4, 0.22, 9.5, theme["muted"], False, font_name,
             PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
    add_text(slide, title_text, 0.60, 0.32, 8.60 if inline_sub else 12.35, 0.52, title_size,
             theme["text"], True, font_name, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
    # 蓝色双线：粗线 + 细线，取自模板母版实测色
    add_shape(slide, MSO_SHAPE.RECTANGLE, 0.0, 0.88, 13.333, 0.050, rule_c, rule_c, 0.0)
    add_shape(slide, MSO_SHAPE.RECTANGLE, 0.0, 0.955, 13.333, 0.016, rule_c, rule_c, 0.0)
    # 副标题放在标题行右侧，避免与内容区重叠
    if inline_sub:
        sub_size, sub_text = _kb_title_fit(subtitle, 3.42, sizes=(11.5, 10.5, 9.5))
        add_text(slide, sub_text, 9.30, 0.40, 3.42, 0.42, sub_size, theme["primary"], False, font_name,
                 PP_ALIGN.RIGHT, MSO_ANCHOR.MIDDLE)
    _keynote_footer_band(slide, theme, font_name,
                         tagline=str(theme.get("_brand_tagline") or ""))
    if data.get("source"):
        add_text(slide, f"Source: {data.get('source')}", 0.62, 7.22, 4.6, 0.16, 7.8,
                 theme["muted"], False, font_name, PP_ALIGN.LEFT)
    add_text(slide, str(page_no), 12.42, 7.22, 0.30, 0.16, 7.8,
             theme["footer_ink"], False, font_name, PP_ALIGN.RIGHT)


def _render_keynote_dark_slide(prs, stype, data, deck, theme, font_name, idx):
    """模板封面 / 章节页：深蓝近黑底 + 蓝色辉光 + 白色特粗标题 + 鎏金强调。"""
    slide = new_slide(prs, theme)
    bg = str(theme.get("cover_bg") or "020C1E")
    glow = str(theme.get("cover_glow") or "112D76")
    gold = str(theme.get("gold") or "FEF39A")
    ink = str(theme.get("cover_ink") or "FFFFFF")
    soft_ink = "B9C6DE"
    add_shape(slide, MSO_SHAPE.RECTANGLE, 0.0, 0.0, 13.333, 7.5, bg, bg, 0.0)
    # 蓝色辉光：全部用「整幅铺满」的多停靠点渐变叠加。整幅形状没有侧边，
    # 透明度又在中段渐隐到 0，所以不会出现椭圆或分段渐变那种硬接缝/硬边。
    set_gradient(slide.shapes[-1],
                 [(0.0, bg), (36.0, "0C2451"), (64.0, "173B86"), (100.0, "05122A")], 0.0)
    for stops, angle in (
        ([(0.0, "020C1E", 0.0), (34.0, "020C1E", 0.0), (100.0, "020C1E", 74.0)], 42.0),
        ([(0.0, "3A78D8", 0.0), (26.0, "3A78D8", 20.0), (58.0, "2A5FBF", 10.0), (100.0, "1E4FA8", 0.0)], 22.0),
        ([(0.0, "1E4FA8", 0.0), (30.0, "2F6ACB", 14.0), (66.0, "3A78D8", 6.0), (100.0, "1E4FA8", 0.0)], 158.0),
        ([(0.0, "00060F", 0.0), (58.0, "020C1E", 30.0), (100.0, "00060F", 80.0)], 90.0),
    ):
        wash = add_shape(slide, MSO_SHAPE.RECTANGLE, 0.0, 0.0, 13.333, 7.5, bg, bg, 0.0)
        set_gradient(wash, stops, angle)
    # 斜向光带 + 冷色光斑
    for x, y, w, rot, col in ((0.3, 4.86, 8.4, -12.0, "1B3E8F"), (5.0, 5.62, 8.20, -12.0, "16326E"),
                              (7.0, 1.10, 5.8, -12.0, "14357A"), (7.2, 6.18, 6.05, -12.0, "1B3E8F"),
                              (4.4, 3.42, 7.4, -12.0, "23509E")):
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, 0.028, col, col, 0.0, adj=0.5, rot=rot)
    for x, y, d, col in ((0.46, 1.42, 0.09, "2A4E93"), (1.24, 2.30, 0.06, "24458A"),
                         (0.72, 3.06, 0.12, "2A4E93"), (2.05, 1.06, 0.07, "1F3D7E"),
                         (9.86, 1.30, 0.10, "2A4E93"), (11.42, 2.06, 0.07, "24458A"),
                         (10.62, 3.62, 0.13, "2A4E93"), (12.20, 1.02, 0.06, "1F3D7E"),
                         (1.62, 4.42, 0.08, "24458A"), (11.06, 4.62, 0.09, "2A4E93")):
        add_shape(slide, MSO_SHAPE.OVAL, x, y, d, d, col, col, 0.0)

    title = str(data.get("title") or "")
    subtitle = str(data.get("subtitle") or data.get("key_message") or "").strip()
    role = str(data.get("eyebrow_en") or _arch_role_label(stype))
    title_size, title_text = _kb_title_fit(title, 7.30 * 2, sizes=(40.0, 36.0, 32.0, 28.0, 24.0, 20.0))
    add_text(slide, role, 0.92, 1.72, 6.6, 0.26, 11.0, gold, True, font_name, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
    add_text(slide, title_text, 0.88, 2.06, 7.30, 1.92, title_size, ink, True, font_name, PP_ALIGN.LEFT, MSO_ANCHOR.TOP)
    add_shape(slide, MSO_SHAPE.RECTANGLE, 0.94, 4.12, 1.60, 0.032, gold, gold, 0.0)
    if subtitle:
        sub_size, sub_text = _kb_title_fit(subtitle, 6.90 * 2, sizes=(15.0, 13.5, 12.0, 11.0))
        add_text(slide, sub_text, 0.92, 4.30, 6.90, 1.10, sub_size, soft_ink, False, font_name,
                 PP_ALIGN.LEFT, MSO_ANCHOR.TOP)
    # 右侧鎏金竖排品牌语
    brand = str(data.get("brand") or data.get("brand_text") or theme.get("_brand_tagline") or "")
    if brand:
        box = slide.shapes.add_textbox(Inches(12.30), Inches(1.34), Inches(0.62), Inches(3.60))
        tf = box.text_frame
        tf.clear()
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run = p.add_run()
        run.text = brand
        run.font.size = Pt(21)
        run.font.bold = True
        run.font.name = font_name
        run.font.color.rgb = rgb(gold)
        _set_vertical_text(tf)
    # 左下磨砂信息卡
    if stype == "cover":
        org = str(data.get("org") or data.get("report_org") or (deck or {}).get("org") or "")
        author = str(data.get("author") or (deck or {}).get("author") or "")
        date = str(data.get("date") or (deck or {}).get("date") or "")
        lines = []
        if org:
            lines.append(f"报告单位：{org}")
        if author:
            lines.append(f"报告人：{author}")
        if date:
            lines.append(f"日期：{date}")
        if lines:
            card_h = 0.42 + 0.30 * len(lines)
            card_y = 6.62 - card_h
            add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.92, card_y, 3.72, card_h, None, "2A4A7C", 0.8,
                      adj=0.12, grad=("0C2246", "071633", 0.0))
            add_text(slide, "\n".join(lines), 1.10, card_y + 0.16, 3.36, card_h - 0.32, 11.0,
                     soft_ink, False, font_name, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
    if stype == "section" and idx:
        add_text(slide, str(idx).zfill(2), 11.30, 5.42, 1.40, 1.30, 62.0, gold, True, font_name,
                 PP_ALIGN.RIGHT, MSO_ANCHOR.MIDDLE)
    if data.get("source"):
        add_text(slide, f"Source: {data.get('source')}", 0.92, 7.16, 4.6, 0.16, 7.8,
                 "6E86AE", False, font_name, PP_ALIGN.LEFT)
    add_text(slide, str(idx), 12.42, 7.16, 0.30, 0.16, 7.8, "6E86AE", False, font_name, PP_ALIGN.RIGHT)
    return slide


def _arch_board(prs, data, theme, font_name, page_no: int, stype: str):
    if is_keynote_gold_navy(theme):
        slide = new_slide(prs, theme)
        _keynote_light_board(slide, data, theme, font_name, page_no, stype)
        return slide
    slide = new_slide(prs, theme)
    # Flat white canvas + rounded navy title band (reference language).
    add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.08, 0.08, 13.17, 7.32, theme["surface"], theme["border"], 0.8)
    add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.08, 0.08, 13.17, 0.55, theme["primary"], theme["primary"], 0.8)
    title = str(data.get("title") or "")
    role = str(data.get("eyebrow_en") or _arch_role_label(stype))
    header = f"{role}:  {title}" if title else role
    add_text(slide, header, 0.34, 0.19, 12.0, 0.30, 18.5, "FFFFFF", True, font_name, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
    # Optional navy pill sub-bar, as used by the reference "18 | ..." strip.
    subtitle = str(data.get("subtitle") or data.get("key_message") or "").strip()
    if subtitle and stype not in {"cover", "section"} and len(subtitle) <= 70:
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.30, 0.74, 12.72, 0.42, theme["primary"], theme["primary"], 0.6)
        add_text(slide, subtitle, 0.50, 0.80, 12.32, 0.30, 13.5, "FFFFFF", True, font_name, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
    if data.get("source"):
        add_text(slide, f"Source: {data.get('source')}", 9.0, 7.16, 3.75, 0.12, 7.8, theme["muted"], False, font_name, PP_ALIGN.RIGHT)
    add_text(slide, str(page_no), 12.77, 7.16, 0.22, 0.12, 7.8, theme["muted"], False, font_name, PP_ALIGN.RIGHT)
    return slide


def _arch_card(slide, x, y, w, h, title, body, theme, font_name, accent=None, icon_variant=0, number="", icon_name=None, badge=False):
    accent = accent or theme["accent"]
    add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, theme["soft2"], theme["border"], 0.8)
    icon = icon_name or _pick_icon({"title": title, "body": body}, default="diamond")
    if badge:
        _arch_badge_icon(slide, x + 0.20, y + 0.20, 0.44, icon, accent)
        title_x, title_w = x + 0.76, w - 1.00
    else:
        _arch_icon(slide, x + 0.34, y + 0.36, 0.36, accent, theme, icon_variant, icon)
        title_x, title_w = x + 0.62, w - 0.86
    if number:
        add_shape(slide, MSO_SHAPE.OVAL, x + w - 0.48, y + 0.16, 0.28, 0.28, accent, accent, 0.4)
        add_text(slide, number, x + w - 0.47, y + 0.205, 0.26, 0.14, 8.2, "FFFFFF", True, font_name, PP_ALIGN.CENTER)
    add_text(slide, title or "模块", title_x, y + 0.17, title_w, 0.34, 12.8, theme["text"], True, font_name)
    if body:
        add_text(slide, body, x + 0.20, y + 0.66, w - 0.40, h - 0.82, 10.5, theme["muted"], False, font_name, PP_ALIGN.LEFT, MSO_ANCHOR.TOP)


def _arch_kpi_row(slide, items, theme, font_name, x=0.38, y=5.05, w=12.52, h=1.55, max_cols=5):
    """KPI stat cards: circular icon badge + orange key number + unit + label.

    Auto-wraps to multiple rows, so the same component serves both the bottom
    stat band of a content page and a full-page KPI overview.
    """
    vals = [it for it in (items or []) if it][:8]
    if not vals:
        vals = [{"title": "核心指标", "value": "--", "body": ""}]
    n = len(vals)
    cols = min(n, max_cols)
    rows = math.ceil(n / cols)
    gap = 0.16
    cw = (w - gap * (cols - 1)) / cols
    # 整页 KPI 概览时卡片不能无限拉高，否则数字与标签之间会出现大片空洞。
    ch = min((h - gap * (rows - 1)) / rows, 3.30)
    y = y + max(0.0, (h - (ch * rows + gap * (rows - 1))) / 2.0)
    badge = min(0.62, max(0.34, ch * 0.40))
    for i, raw in enumerate(vals):
        item = raw if isinstance(raw, dict) else {"title": str(raw), "value": ""}
        r, c = divmod(i, cols)
        xx = x + c * (cw + gap)
        yy = y + r * (ch + gap)
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, xx, yy, cw, ch, theme["surface"], theme["border"], 0.8)
        icon = _pick_icon(item, default="chart_bar")
        _arch_badge_icon(slide, xx + 0.16, yy + (ch - badge) / 2, badge, icon, theme["accent"])
        label = str(item.get("label") or item.get("title") or "")
        value = str(item.get("value") or "")
        unit = str(item.get("unit") or item.get("body") or "")
        tx = xx + 0.16 + badge + 0.14
        tw = max(0.7, cw - (tx - xx) - 0.16)
        label_size = max(9.5, min(12.5, ch * 7.2))
        value_size = max(15, min(30, ch * 16.0))
        unit_size = max(8.5, min(10.5, ch * 6.4))
        add_text(slide, label, tx, yy + ch * 0.10, tw, ch * 0.22, label_size, theme["primary"], True, font_name)
        if value:
            add_text(slide, value, tx, yy + ch * 0.30, tw, ch * 0.38, value_size, _hl(theme), True, font_name,
                     PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
        if unit:
            add_text(slide, unit, tx, yy + ch * 0.74, tw, ch * 0.20, unit_size, theme["muted"], False, font_name)


_STEP_ORDINAL = re.compile(r"^\s*(?:第[一二三四五六七八九十0-9]+|[一二三四五六七八九十]是|\d{1,2}[\.、\)])\s*[，,、:：]?\s*")


def _strip_ordinal(text: str) -> str:
    """步骤行已经有圆形序号，正文里再出现「第一，」就是重复。"""
    raw = str(text or "").strip()
    cleaned = _STEP_ORDINAL.sub("", raw)
    return cleaned or raw


_TITLE_SPLIT = re.compile(r"[，,；;：:。！？!?（(【\[]")


def _derive_title(text: str, limit: int = 16) -> str:
    """从句子首个小句取标题，避免出现「要点 1」这类占位标题。"""
    raw = _STEP_ORDINAL.sub("", str(text or "").strip())
    for clause in _TITLE_SPLIT.split(raw):
        clause = clause.strip()
        if len(clause) >= 4:
            return clause[:limit] + ("…" if len(clause) > limit else "")
    return (raw[:limit] or "要点")


def _arch_icon_list(slide, items, theme, font_name, x, y, w, h, title=""):
    """Icon + label + value rows (reference deck's left '问题识别' column)."""
    vals = [it for it in (items or []) if it][:6]
    if title:
        add_text(slide, title, x + 0.06, y - 0.40, w - 0.12, 0.32, 14.5, theme["primary"], True, font_name)
    if not vals:
        return
    gap = 0.10
    row_h = min(1.55, max(0.42, (h - gap * (len(vals) - 1)) / len(vals)))
    # 行数少时把整块垂直居中，否则面板下半部会留下大片空白。
    y = y + max(0.0, (h - (row_h * len(vals) + gap * (len(vals) - 1))) / 2.0)
    colors = _icon_palette(theme)
    for i, raw in enumerate(vals):
        item = raw if isinstance(raw, dict) else {"title": str(raw)}
        yy = y + i * (row_h + gap)
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, yy, w, row_h, theme["soft"], theme["border"], 0.7)
        icon = _pick_icon(item, default="diamond", index=i)
        _arch_badge_icon(slide, x + 0.12, yy + (row_h - 0.36) / 2, 0.36, icon, colors[i % len(colors)])
        label = str(item.get("label") or item.get("title") or "")
        body = str(item.get("body") or item.get("value") or item.get("text") or "")
        tx = x + 0.58
        if label:
            add_text(slide, label, tx, yy + row_h * 0.14, 1.85, row_h * 0.34, 10.6, theme["primary"], True, font_name)
            add_text(slide, body, tx + 1.90, yy + row_h * 0.10, max(0.6, w - 0.58 - 1.96), row_h * 0.80,
                     10.4, theme["text"], False, font_name, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
        else:
            add_text(slide, body, tx, yy + row_h * 0.10, max(0.6, w - 0.70), row_h * 0.80,
                     10.4, theme["text"], False, font_name, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)


def _arch_step_list(slide, items, theme, font_name, x, y, w, h, title=""):
    """Numbered circles + icon + text rows (reference deck's right '优化措施' column)."""
    vals = [it for it in (items or []) if it][:6]
    if title:
        add_text(slide, title, x + 0.06, y - 0.40, w - 0.12, 0.32, 14.5, theme["primary"], True, font_name)
    if not vals:
        return
    gap = 0.10
    row_h = min(1.55, max(0.44, (h - gap * (len(vals) - 1)) / len(vals)))
    # 行数少时把整块垂直居中，避免面板下半部留白。
    y = y + max(0.0, (h - (row_h * len(vals) + gap * (len(vals) - 1))) / 2.0)
    for i, raw in enumerate(vals):
        item = raw if isinstance(raw, dict) else {"title": str(raw)}
        yy = y + i * (row_h + gap)
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, yy, w, row_h, theme["surface"], theme["border"], 0.7)
        add_shape(slide, MSO_SHAPE.OVAL, x + 0.12, yy + (row_h - 0.34) / 2, 0.34, 0.34, theme["primary"], theme["primary"], 0.4)
        add_text(slide, str(i + 1), x + 0.12, yy + (row_h - 0.34) / 2 + 0.03, 0.34, 0.28, 11, "FFFFFF", True, font_name, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
        icon = _pick_icon(item, default="check_circle", index=i)
        _arch_badge_icon(slide, x + 0.56, yy + (row_h - 0.34) / 2, 0.34, icon, _icon_palette(theme)[i % 6])
        text = _strip_ordinal(str(item.get("body") or item.get("title") or item.get("text") or ""))
        add_text(slide, text, x + 1.00, yy + row_h * 0.10, max(0.6, w - 1.12), row_h * 0.80,
                 10.6, theme["text"], False, font_name, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)


def _arch_card_grid(slide, items, theme, font_name, x, y, w, h, cols: int = 2, note: str = ""):
    """两列卡片网格：行数随条目数自适应，铺满面板，不留大片空白。

    条目数为奇数时，用「小结」卡片补齐空格，既避免半栏空白，也顺手把结论前置。
    """
    vals = [it for it in (items or []) if it][:6]
    if not vals:
        return
    cells = list(vals)
    if note and len(cells) % cols:
        cells.append({"title": "小结", "body": str(note), "icon": "target"})
    rows = max(1, math.ceil(len(cells) / cols))
    gap = 0.16
    cw = (w - gap * (cols - 1)) / cols
    ch = (h - gap * (rows - 1)) / rows
    colors = _icon_palette(theme)
    used_icons: set[str] = set()
    # 条目数为奇数且没有小结卡片时，让最后一张卡片横跨两列，避免右下角空一格。
    span_last = (len(cells) % cols == 1)
    for i, raw in enumerate(cells):
        item = raw if isinstance(raw, dict) else {"title": str(raw)}
        is_last = (i == len(cells) - 1)
        if span_last and is_last:
            cx, cwid = x, w
        else:
            cx, cwid = x + (i % cols) * (cw + gap), cw
        cy = y + (i // cols) * (ch + gap)
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx, cy, cwid, ch, theme["soft"], theme["border"], 0.7)
        badge = min(0.46, max(0.34, ch * 0.24))
        # 同一页里图标不重复：语义相同时换用轮换池里的下一个，保证图标多样。
        icon = _pick_icon(item, default="diamond", index=i)
        if icon in used_icons:
            icon = next((c for c in _ICON_ROTATION if c not in used_icons), icon)
        used_icons.add(icon)
        _arch_badge_icon(slide, cx + 0.16, cy + 0.15, badge, icon, colors[i % len(colors)])
        title = str(item.get("title") or "")
        body = str(item.get("body") or item.get("value") or item.get("text") or "")
        tx = cx + 0.16 + badge + 0.14
        add_text(slide, title, tx, cy + 0.13, max(0.8, cx + cwid - 0.16 - tx), 0.34,
                 11.4, theme["primary"], True, font_name, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
        if body and body != title:
            body_top = cy + 0.15 + badge + 0.12
            add_text(slide, body, cx + 0.20, body_top, max(0.6, cwid - 0.40), max(0.30, cy + ch - 0.14 - body_top),
                     10.2, theme["text"], False, font_name, PP_ALIGN.LEFT, MSO_ANCHOR.TOP)


def _arch_conclusion_band(slide, data, theme, font_name, x=0.38, y=5.72, w=12.52, h=1.22):
    """Conclusion band: target icon + conclusion text + icon-only mini flow."""
    add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, theme["soft"], theme["border"], 0.8)
    _arch_badge_icon(slide, x + 0.20, y + (h - 0.52) / 2, 0.52, "target", theme["primary"])
    add_text(slide, "结论", x + 0.84, y + 0.14, 0.80, 0.28, 12.5, theme["primary"], True, font_name)
    text = str(data.get("conclusion") or data.get("key_message") or data.get("body") or "")
    add_text(slide, text, x + 0.84, y + 0.42, w - 1.00, h - 0.56, 11.0 if len(text) <= 60 else 9.8,
             theme["text"], False, font_name, PP_ALIGN.LEFT, MSO_ANCHOR.TOP)
    flow = data.get("flow") or []
    if isinstance(flow, list) and flow:
        steps = [str(s) for s in flow][:4]
        n = len(steps)
        seg_w = min(2.35, (w * 0.42) / max(1, n))
        fx = x + w - 0.24 - seg_w * n
        for i, step in enumerate(steps):
            sx = fx + i * seg_w
            icon = resolve_icon(step, default="arrow_flow") if resolve_icon else "arrow_flow"
            _arch_badge_icon(slide, sx, y + 0.20, 0.40, icon, theme["accent"])
            add_text(slide, step, sx - 0.16, y + 0.66, seg_w + 0.16, 0.40, 8.6, theme["muted"], False, font_name,
                     PP_ALIGN.CENTER, MSO_ANCHOR.TOP)
            if i < n - 1:
                add_text(slide, "→", sx + 0.40, y + 0.26, seg_w - 0.40, 0.28, 13, theme["accent"], True, font_name,
                         PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)


def _arch_flow(slide, items, theme, font_name, x=0.38, y=1.15, w=12.55, h=5.75):
    h = _kb_bottom(theme, y + h) - y
    vals = items[:6] or [{"title": "核心模块", "body": "围绕本页结论组织输入、处理与输出。"}]
    n = len(vals); gap = 0.22
    cw = (w - gap * (n - 1) - max(0, n-1)*0.18) / n
    accents = [theme["accent"], theme["positive"], "6B4BC3", _hl(theme), theme["accent"], theme["positive"]]
    for i, raw in enumerate(vals):
        item = raw if isinstance(raw, dict) else {"title": str(raw)}
        xx = x + i * (cw + gap + (0.18 if i else 0))
        _arch_card(slide, xx, y + 0.55, cw, h - 1.15, item.get("title") or f"Step {i+1}", item.get("body") or item.get("text") or "", theme, font_name, accents[i % len(accents)], i, str(i+1).zfill(2), badge=True)
        if i < n-1:
            add_shape(slide, MSO_SHAPE.CHEVRON, xx + cw + 0.05, y + h/2 - 0.13, 0.26, 0.26, theme["accent"], theme["accent"], 0.2)


def _arch_section_header(slide, x, y, w, title, icon, theme, font_name):
    """Small navy header strip with an icon, used above list panels."""
    add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, 0.40, theme["soft"], theme["border"], 0.7)
    _arch_badge_icon(slide, x + 0.06, y + 0.03, 0.34, icon, theme["primary"])
    add_text(slide, title, x + 0.50, y + 0.05, w - 0.60, 0.30, 13.0, theme["primary"], True, font_name,
             PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)


def _arch_two_column_pairs(slide, data, theme, font_name, items, top, bottom):
    """Left 'identification' icon list + right 'action' numbered step list."""
    left_title = str(data.get("left_title") or "问题识别")
    right_title = str(data.get("right_title") or "优化措施")
    half = max(1, math.ceil(len(items) / 2))
    left = items[:half][:4]
    right = (items[half:] or items)[:5]
    gap = 0.22
    lw = (12.52 - gap) / 2
    panel_h = bottom - top
    for i, (px, ptitle, picon) in enumerate(((0.38, left_title, "magnifier"), (0.38 + lw + gap, right_title, "checklist"))):
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, px, top, lw, panel_h, theme["surface"], theme["border"], 0.8)
        _arch_section_header(slide, px + 0.14, top + 0.14, lw - 0.28, ptitle, picon, theme, font_name)
        body_y = top + 0.68
        body_h = panel_h - 0.84
        if i == 0:
            _arch_icon_list(slide, left, theme, font_name, px + 0.14, body_y, lw - 0.28, body_h)
        else:
            _arch_step_list(slide, right, theme, font_name, px + 0.14, body_y, lw - 0.28, body_h)


def _arch_generic_modules(slide, data, theme, font_name, base_dir, stype):
    points = _arch_points(data)
    raw_items = data.get("items") or []
    items: list[dict[str, str]] = []
    for i, raw in enumerate(raw_items):
        if isinstance(raw, dict):
            items.append({"title": str(raw.get("title") or raw.get("value") or f"模块 {i+1}"),
                          "body": str(raw.get("body") or raw.get("text") or ""),
                          "label": str(raw.get("label") or ""),
                          "value": str(raw.get("value") or ""),
                          "icon": raw.get("icon") or ""})
        else:
            items.append({"title": f"模块 {i+1}", "body": str(raw)})
    if not items:
        for pt in points[:4]:
            items.append({"title": _derive_title(pt), "body": pt})
    if not items and data.get("subtitle"):
        items = [{"title": "主题说明", "body": str(data.get("subtitle"))}]

    kpi_items = [it for it in (data.get("kpi_items") or []) if it]
    conclusion = str(data.get("conclusion") or "").strip()
    flow = data.get("flow") or []

    # ---- vertical budget: content block + optional KPI band + optional conclusion band
    top = 1.28 if (data.get("subtitle") and stype not in {"cover", "section"} and len(str(data.get("subtitle"))) <= 70) else 1.10
    bottom = _kb_bottom(theme, 7.10)
    if kpi_items:
        bottom -= 1.20
    if conclusion:
        bottom -= 1.32
    content_h = max(1.6, bottom - top)

    # ---- content composition: 两列卡片网格铺满面板（不重复内容、不留大片空白）
    grid_ready = (
        2 <= len(items) <= 6
        and all(it.get("title") for it in items)
        and max((len(it.get("title") or "") for it in items), default=0) <= 24
    )
    if grid_ready and stype in {"content", "cards", "summary"} and not data.get("image"):
        note_text = conclusion or str(data.get("key_message") or data.get("body") or "")
        # 小结卡片不能和某张卡片的正文重复，否则同一句话会出现两次。
        bodies = {str(it.get("body") or "").strip() for it in items}
        if not note_text.strip() or note_text.strip() in bodies:
            note_text = ""
        cell_count = len(items) + (1 if note_text and len(items) % 2 else 0)
        rows = max(1, math.ceil(cell_count / 2))
        # 面板高度贴合内容：卡片只有 1~2 行正文时，不要硬撑满 5.5 英寸留出大片空白。
        grid_h = min(content_h, rows * 1.62 + (rows - 1) * 0.16)
        panel_y = top + max(0.0, (content_h - grid_h) / 2.0)
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.38, panel_y - 0.18, 12.52, grid_h + 0.36,
                  theme["surface"], theme["border"], 0.8)
        _arch_card_grid(slide, items, theme, font_name, 0.56, panel_y, 12.16, grid_h,
                        cols=2, note=note_text)
    elif stype == "statement" and not data.get("image"):
        # 观点页：左侧放大核心判断，右侧放支撑要点。
        # 之前右侧是抽象的「圆圈 + 箭头 + 方框」占位图，语义为空，看起来像没做完。
        msg = str(data.get("key_message") or data.get("subtitle") or data.get("title") or "")
        lx, ly, lw, lh = 0.36, top, 5.52, content_h
        rx, ry, rw, rh = 6.08, top, 6.82, content_h
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, lx, ly, lw, lh, theme["soft"], theme["border"], 0.8)
        _arch_badge_icon(slide, lx + 0.30, ly + 0.32, 0.62, "target", theme["primary"])
        add_text(slide, "核心判断", lx + 1.06, ly + 0.44, lw - 1.36, 0.38, 13.0, theme["primary"], True,
                 font_name, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
        add_text(slide, msg, lx + 0.30, ly + 1.16, lw - 0.60, max(1.0, lh - 1.46), 17.5,
                 theme["text"], False, font_name, PP_ALIGN.LEFT, MSO_ANCHOR.TOP)
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, rx, ry, rw, rh, theme["surface"], theme["border"], 0.8)
        vals = [it for it in (items or []) if it][:4]
        _arch_card_grid(slide, vals, theme, font_name, rx + 0.18, ry + 0.18, rw - 0.36, rh - 0.36,
                        cols=1, note="")
    else:
        # For cover/statement/content, reserve a strong right visual zone like the reference blocks.
        visual_heavy = stype in {"cover", "section", "statement", "content", "image_feature"}
        if visual_heavy:
            lx, ly, lw, lh = 0.36, top, 6.05, content_h
            rx, ry, rw, rh = 6.62, top, 6.28, content_h
            add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, lx, ly, lw, lh, theme["surface"], theme["border"], 0.8)
            if data.get("key_message"):
                add_text(slide, data.get("key_message"), lx + 0.28, ly + 0.22, lw - 0.56, min(0.95, lh * 0.24), 21, theme["primary"], True, font_name)
            elif data.get("subtitle"):
                add_text(slide, data.get("subtitle"), lx + 0.28, ly + 0.22, lw - 0.56, min(0.95, lh * 0.24), 18, theme["primary"], True, font_name)
            else:
                add_text(slide, data.get("title") or "核心主题", lx + 0.28, ly + 0.22, lw - 0.56, min(0.95, lh * 0.24), 19, theme["primary"], True, font_name)
            card_top = ly + min(1.30, lh * 0.32)
            card_h = max(0.70, (lh - min(1.30, lh * 0.32) - 0.28 - 0.24 * 2) / 3)
            for i, item in enumerate(items[:3]):
                _arch_card(slide, lx + 0.28, card_top + i * (card_h + 0.24), lw - 0.56, card_h,
                           item.get("title"), item.get("body"), theme, font_name,
                           [theme["accent"], theme["positive"], "6B4BC3"][i % 3], i, badge=True)
            add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, rx, ry, rw, rh, theme["soft2"], theme["border"], 0.8)
            add_image_or_filler(slide, data, rx + 0.24, ry + 0.24, rw - 0.48, rh - 0.48, theme, font_name, base_dir, derive_keyword(data))
        else:
            # Dense modular grid for cards/summary/closing.
            vals = items[:6] or [{"title": "核心要点", "body": data.get("body") or ""}]
            cols = 3 if len(vals) >= 3 else len(vals)
            cols = max(1, cols)
            rows = math.ceil(len(vals)/cols)
            gapx, gapy = 0.22, 0.24
            x0, y0, total_w, total_h = 0.38, top, 12.52, content_h
            cw = (total_w - gapx*(cols-1))/cols
            ch = (total_h - gapy*(rows-1))/rows
            accents = [theme["accent"], theme["positive"], "6B4BC3", _hl(theme), theme["negative"], theme["accent"]]
            for i, item in enumerate(vals):
                r, c = divmod(i, cols)
                _arch_card(slide, x0 + c*(cw+gapx), y0 + r*(ch+gapy), cw, ch, item.get("title"), item.get("body"),
                           theme, font_name, accents[i % len(accents)], i, str(i+1).zfill(2), badge=True)

    if kpi_items:
        _arch_kpi_row(slide, kpi_items, theme, font_name, y=bottom + 0.10, h=1.06, max_cols=5)
    if conclusion:
        _arch_conclusion_band(slide, {"conclusion": conclusion, "flow": flow}, theme, font_name,
                              y=(bottom + 1.20) if kpi_items else (bottom + 0.10), h=1.12)


def render_architecture_reference_slide(prs, stype, data, deck, theme, font_name, idx, layout, base_dir):
    """Reference-locked renderer matching the supplied blue/white icon-dashboard montage."""
    # v2.3 深蓝鎏金风：封面与章节页走深色页（近黑深蓝 + 蓝色辉光 + 鎏金强调），
    # 其余页面复用浅色母版 + 图标/图表渲染能力。深浅判定以 template_style.json 的
    # page_modes 为准，避免合同与实现各写一份而漂移。
    if is_keynote_gold_navy(theme) and _kb_page_mode(theme, stype) in _KB_DARK_MODES:
        return _render_keynote_dark_slide(prs, stype, data, deck, theme, font_name, idx)
    slide = _arch_board(prs, data, theme, font_name, idx, stype)
    # 深蓝鎏金风的浅色页底部有蓝色渐变页脚带，内容区要相应上收。
    CH = _kb_bottom(theme, 7.00) - 1.10

    # ---- full-page KPI overview (circular icon badge + orange key number)
    if stype == "kpi":
        items = data.get("items") or data.get("kpi_items") or []
        cols = 4 if len(items) > 3 else max(1, len(items))
        _arch_kpi_row(slide, items, theme, font_name, x=0.38, y=1.10, w=12.52, h=CH, max_cols=cols)
        return slide

    if stype in {"agenda", "process", "timeline"}:
        items = data.get("items") or [{"title": f"Step {i+1}", "body": p} for i, p in enumerate(_arch_points(data))]
        if len(items) >= 3:
            add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.38, 1.10, 12.52, CH, theme["surface"], theme["border"], 0.8)
            # 序号步骤列表整幅铺开：之前左右两栏都传 items，同一批内容在页面上重复了一遍。
            _arch_step_list(slide, items, theme, font_name, 0.56, 1.28, 12.16, CH - 0.36,
                            title=str(data.get("left_title") or "执行步骤"))
            return slide
        _arch_flow(slide, items, theme, font_name)
        return slide

    if stype == "closing":
        actions = data.get("items") or [{"title": p} for p in _arch_points(data)[:4]]
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.38, 1.10, 7.30, CH, theme["surface"], theme["border"], 0.8)
        _arch_section_header(slide, 0.54, 1.26, 6.98, str(data.get("left_title") or "下一步行动"), "rocket", theme, font_name)
        _arch_step_list(slide, actions, theme, font_name, 0.54, 1.84, 6.98, CH - 0.92)
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 7.86, 1.10, 5.04, CH, theme["soft"], theme["border"], 0.8)
        _arch_badge_icon(slide, 8.10, 1.36, 0.56, "target", theme["primary"])
        add_text(slide, "结论与决策请求", 8.80, 1.44, 3.90, 0.40, 15.0, theme["primary"], True, font_name, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
        conclusion = str(data.get("conclusion") or data.get("key_message") or data.get("body") or "")
        add_text(slide, conclusion, 8.10, 2.14, 4.56, CH - 2.30, 12.5, theme["text"], False, font_name, PP_ALIGN.LEFT, MSO_ANCHOR.TOP)
        flow = [str(s) for s in (data.get("flow") or [])][:4] or [str(it.get("title") or "") for it in actions[:4]]
        for i, step in enumerate([f for f in flow if f][:4]):
            yy = 4.34 + i * 0.50
            icon = resolve_icon(step, default="check_circle") if resolve_icon else "check_circle"
            _arch_badge_icon(slide, 8.10, yy, 0.36, icon, theme["accent"])
            add_text(slide, step, 8.58, yy + 0.02, 4.10, 0.34, 10.5, theme["text"], False, font_name, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
        return slide

    if stype == "comparison":
        left = data.get("left") if isinstance(data.get("left"), dict) else {"title": "A", "bullets": _arch_points(data)[:3]}
        right = data.get("right") if isinstance(data.get("right"), dict) else {"title": "B", "bullets": _arch_points(data)[3:6]}
        for i, panel in enumerate([left, right]):
            x = 0.38 + i*6.28
            add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, 1.10, 6.02, CH, theme["soft2"], theme["border"], 0.8)
            color = theme["positive"] if i == 0 else "6B4BC3"
            icon = _pick_icon(panel, default="scale")
            _arch_badge_icon(slide, x + 0.22, 1.30, 0.44, icon, color)
            add_text(slide, panel.get("title") or ("方案 A" if i == 0 else "方案 B"), x+0.78, 1.32, 4.9, 0.42, 16, color, True, font_name)
            vals = panel.get("bullets") or panel.get("items") or []
            add_bullets(slide, vals, x+0.35, 2.05, 5.25, 4.70, theme, font_name, 13)
        return slide

    if stype == "table" and data.get("columns") and data.get("rows"):
        _readable_table(slide, data, 0.45, 1.24, 12.42, CH - 0.30, theme, font_name)
        return slide
    if stype in {"matrix", "table"}:
        rows = data.get("rows") or data.get("matrix") or []
        if rows and isinstance(rows, list) and isinstance(rows[0], (list, tuple)):
            max_cols = max(len(r) for r in rows[:6]); max_cols = max(1, min(5, max_cols))
            x0, y0, tw, th = 0.38, 1.10, 12.52, CH - 0.12
            rh = th / min(6, len(rows)); cw = tw / max_cols
            for r, row in enumerate(rows[:6]):
                for c in range(max_cols):
                    val = row[c] if c < len(row) else ""
                    fill = theme["soft"] if r == 0 or c == 0 else theme["surface"]
                    add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x0+c*cw, y0+r*rh, cw-0.04, rh-0.05, fill, theme["border"], 0.6)
                    add_text(slide, str(val), x0+c*cw+0.08, y0+r*rh+0.08, cw-0.20, rh-0.16, 10.5 if r else 11.3, theme["primary"] if r==0 else theme["text"], bool(r==0 or c==0), font_name, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
        else:
            _arch_generic_modules(slide, data, theme, font_name, base_dir, "cards")
        return slide

    if stype == "chart":
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.38, 1.10, 8.30, CH - 0.02, theme["surface"], theme["border"], 0.8)
        chart_ok = add_native_chart(slide, data.get("chart_data") or {}, 0.72, 1.60, 7.62, CH - 1.20, theme, font_name)
        if not chart_ok:
            add_image_or_filler(slide, data, 0.72, 1.60, 7.62, CH - 1.18, theme, font_name, base_dir, "data analysis")
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 8.91, 1.10, 3.99, CH - 0.02, theme["soft2"], theme["border"], 0.8)
        add_text(slide, "KEY TAKEAWAYS", 9.22, 1.34, 3.2, 0.32, 13.2, theme["primary"], True, font_name)
        # 要点栏只放数据结论；key_message 已经作为副标题栏展示，不要在这里重复一遍。
        insights = [str(x) for x in (data.get("insights") or []) if str(x).strip()]
        pts = (insights or _arch_points(data))[:4]
        # Icon per takeaway: first reflects the chart semantics, the rest walk the
        # read -> explain -> act chain, so the rail never repeats one icon.
        chart_kind = str(data.get("chart_kind") or (data.get("chart_data") or {}).get("kind") or "")
        kind_icon = {
            "line": "chart_line", "area": "chart_line", "bar": "chart_bar", "bar_h": "chart_bar",
            "column": "chart_bar", "stacked_bar": "layers", "stacked_column": "layers",
            "pie": "chart_pie", "donut": "chart_pie", "scatter": "search_data", "bubble": "search_data",
            "radar": "gauge", "histogram": "signal", "progress": "chart_bar",
        }.get(chart_kind, "trend_up")
        chain = [kind_icon, "bulb", "gear", "checklist"]
        for i, pt in enumerate(pts):
            icon = chain[i % len(chain)]
            _arch_card(slide, 9.20, 1.90+i*1.16, 3.42, 0.98, pt, "", theme, font_name,
                       [theme["accent"], theme["positive"], "6B4BC3", _hl(theme)][i % 4], i, "",
                       icon_name=icon, badge=True)
        return slide

    if stype == "image_grid":
        images = data.get("images") or []
        captions = data.get("captions") or []
        x0, y0, total_w, total_h = 0.38, 1.10, 12.52, CH - 0.02
        cols=3; rows=2; gap=0.22; cw=(total_w-gap*2)/3; ch=(total_h-gap)/2
        for i in range(min(6, max(len(images), 1))):
            r,c=divmod(i,3); x=x0+c*(cw+gap); y=y0+r*(ch+gap)
            add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, cw, ch, theme["soft2"], theme["border"], 0.8)
            path=resolve_path(images[i], base_dir) if i < len(images) else None
            if path and path.exists():
                add_picture_contain(slide,path,x+0.16,y+0.16,cw-0.32,ch-0.55)
            else:
                filler_data={"title": captions[i] if i<len(captions) else data.get("title")}
                add_image_or_filler(slide,filler_data,x+0.16,y+0.16,cw-0.32,ch-0.55,theme,font_name,base_dir,derive_keyword(filler_data))
            if i < len(captions): add_text(slide,captions[i],x+0.15,y+ch-0.33,cw-0.3,0.2,9.4,theme["text"],True,font_name,PP_ALIGN.CENTER)
        return slide

    _arch_generic_modules(slide, data, theme, font_name, base_dir, stype)
    return slide

def _readable_text(slide, text, x, y, w, h, desired, minimum, color, font, *, bold=False, role="正文", align=PP_ALIGN.LEFT):
    text = str(text or "").strip()
    if not text:
        return
    size = fit_size(text, w, h, desired, minimum)
    box = add_text(slide, text, x, y, w, h, size, color, bold, font, align, MSO_ANCHOR.TOP)
    box.name = "APS · " + role
    return box


def _clean_copy(value):
    return re.sub(r"\s+", " ", str(value or "")).strip().rstrip("。；; ")


def _content_rows(data):
    """Flatten only the visible fields, keeping authored text and action metadata."""
    rows = []
    seen = {_clean_copy(data.get("title")), _clean_copy(data.get("key_message")), ""}
    for raw in data.get("items") or []:
        item = raw if isinstance(raw, dict) else {"body": raw}
        label = _clean_copy(item.get("title") or item.get("label") or item.get("time"))
        body = str(item.get("body") or item.get("text") or item.get("value") or "").strip()
        if label and body and (label in seen or _clean_copy(body).startswith(label)):
            label = ""
        timing = item.get("timing") or item.get("time")
        detail = " · ".join(str(v) for v in (item.get("owner"), timing) if v and str(v) != label)
        key = _clean_copy(body or label)
        if key and key not in seen:
            rows.append((label, body, detail, item.get("icon")))
            seen.update((_clean_copy(label), key))
    for raw in [data.get("body"), *(data.get("bullets") or []), *(data.get("insights") or [])]:
        if isinstance(raw, dict):
            raw = raw.get("body") or raw.get("text") or raw.get("title")
        key = _clean_copy(raw)
        if key not in seen:
            rows.append(("", str(raw).strip(), "", None))
            seen.add(key)
    return rows


def _readable_rows(slide, rows, x, top, w, h, theme, font, *, numbered=False, grid=False, compact=False):
    if not rows:
        return
    count = len(rows)
    cols = min(count, 3) if grid and count <= 3 else 2 if grid else 1
    gap_x, gap_y = 0.22, 0.12
    cols = max(1, cols)
    cw = (w - gap_x * (cols - 1)) / cols
    nrows = math.ceil(count / cols)
    cell_h = min(2.2 if grid else 1.45, (h - gap_y * (nrows - 1)) / nrows)
    cell_h = max(0.20, cell_h)
    start_y = top + min(0.50, max(0, (h - nrows * cell_h - (nrows - 1) * gap_y) / 3))
    for idx, (label, body, detail, icon) in enumerate(rows):
        r, c = divmod(idx, cols)
        xx = x + c * (cw + gap_x)
        yy = start_y + r * (cell_h + gap_y)
        if grid:
            add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, xx, yy, cw, cell_h, theme["soft2"], theme["border"], 0.7, adj=0.10)
        elif r:
            add_shape(slide, MSO_SHAPE.RECTANGLE, xx, yy, cw, 0.009, theme["border"], theme["border"], 0)
        badge = 0.34 if compact or cell_h < 0.82 else 0.42
        badge_top = yy + 0.15
        if numbered:
            add_shape(slide, MSO_SHAPE.OVAL, xx + 0.10, badge_top, badge, badge, theme["primary"], theme["primary"], 0)
            add_text(slide, str(idx + 1), xx + 0.10, badge_top, badge, badge, 11, "FFFFFF", True, font, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
        else:
            selected = icon or _pick_icon({"title": label, "body": body}, default="diamond")
            _arch_badge_icon(slide, xx + 0.10, badge_top, badge, selected, theme["primary"])
        tx, tw = xx + badge + 0.27, cw - badge - 0.41
        y = yy + 0.13
        text = "\n".join(v for v in (body, detail) if v)
        if label:
            label_h = 0.36 if cell_h >= 0.78 else 0.29
            _readable_text(slide, label, tx, y, tw, label_h, 17, 13, theme["primary"], font, bold=True, role="小标题")
            y += label_h + (0.02 if text else 0)
        _readable_text(slide, text, tx, y, tw, max(0.18, yy + cell_h - y - 0.06),
                       16 if compact else 18, 13 if compact else 15, theme["text"], font)


def _readable_table(slide, data, x, top, w, h, theme, font):
    columns = [str(c) for c in data.get("columns") or []]
    rows = data.get("rows") or data.get("matrix") or []
    if not columns and rows:
        columns, *rows = rows
    if not columns or not rows:
        return False
    table_rows = [columns] + [[("" if v is None else str(v)) for v in row] for row in rows]
    col_weights = [
        min(6.0, math.sqrt(max(3.5, max(text_width(str(row[i])) for row in table_rows if len(row) > i))))
        for i in range(len(columns))
    ]
    col_widths = [w * weight / sum(col_weights) for weight in col_weights]
    row_h = min(0.78, h / len(table_rows))
    frame = slide.shapes.add_table(len(table_rows), len(columns), Inches(x), Inches(top), Inches(w), Inches(row_h * len(table_rows)))
    frame.name = "APS · 表格"
    table = frame.table
    for i, cw in enumerate(col_widths):
        table.columns[i].width = Inches(cw)
    for ridx, row in enumerate(table_rows):
        table.rows[ridx].height = Inches(row_h)
        for cidx, cw in enumerate(col_widths):
            value = str(row[cidx]) if cidx < len(row) else ""
            cell = table.cell(ridx, cidx)
            cell.margin_left = cell.margin_right = Inches(0.12)
            cell.margin_top = cell.margin_bottom = Inches(0.06)
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(theme["primary"] if ridx == 0 else theme["soft2"] if ridx % 2 else "FFFFFF")
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.text_frame.word_wrap = True
            p = cell.text_frame.paragraphs[0]
            if ridx and re.fullmatch(r"[+-]?[\d.,]+%?", value):
                p.alignment = PP_ALIGN.RIGHT
            run = p.add_run()
            run.text = value
            _set_typeface(run.font, font)
            run.font.size = Pt(fit_size(value, cw - 0.24, row_h - 0.12, 15, 11))
            run.font.bold = ridx == 0
            run.font.color.rgb = rgb("FFFFFF" if ridx == 0 else theme["text"])
    return True


def _render_readable_default(prs, stype, data, deck, theme, font, idx, layout, base_dir):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.background.fill
    bg.solid()
    dark = stype in {"cover", "section"}
    bg.fore_color.rgb = rgb("091B35" if dark else theme["background"])
    image = resolve_path(data.get("image"), base_dir)
    image = image if image and image.is_file() else None
    title = data.get("title") or deck.get("title") or "演示文稿"
    subtitle = str(data.get("subtitle") or "")
    if dark:
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 13.333, 0.12, theme["accent"], theme["accent"], 0)
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0.76, 1.69, 0.95, 0.055, theme["highlight"], theme["highlight"], 0)
        w = 6.2 if image else 11.8
        _readable_text(slide, title, 0.76, 2.05, w, 2.10, 44, 30, "FFFFFF", font, bold=True, role="标题")
        _readable_text(slide, subtitle, 0.78, 4.31, w, 0.84, 20, 16, "C6DCF4", font, role="副标题")
        meta = " · ".join(str(v) for v in (data.get("org") or deck.get("org"), data.get("author") or deck.get("author"), data.get("date") or deck.get("date")) if v)
        _readable_text(slide, meta, 0.78, 6.45, w, 0.38, 13, 11, "B8CEE5", font, role="说明")
        if image:
            labels = data.get("visual_labels") or []
            room = 1.16 if len(labels) > 2 else 0.62 if labels else 0
            add_picture_contain(slide, image, 7.30, 1.50, 5.22, 4.96 - room)
            if labels:
                add_visual_labels(slide, labels, theme, font, 7.30, 6.46 - room, 5.22, room)
        return slide

    add_shape(slide, MSO_SHAPE.RECTANGLE, 0.62, 0.48, 0.055, 0.86, theme["primary"], theme["primary"], 0)
    _readable_text(slide, title, 0.81, 0.43, 11.89, 0.95, 30, 22, theme["text"], font, bold=True, role="标题")
    if subtitle:
        _readable_text(slide, subtitle, 0.82, 1.39, 11.87, 0.43, 14, 11, theme["muted"], font, role="副标题")
    top, bottom = (1.94 if subtitle else 1.61), 6.82
    x, w = 0.66, 12.01
    add_shape(slide, MSO_SHAPE.RECTANGLE, x, 6.97, w, 0.014, theme["border"], theme["border"], 0)
    source = str(data.get("source") or "").strip()
    if source:
        _readable_text(slide, "来源  " + source, x, 7.08, 11.50, 0.30, 11, 9, theme["muted"], font, role="来源")
    _readable_text(slide, f"{idx:02d}", 12.15, 7.07, 0.52, 0.26, 11, 10, theme["muted"], font, align=PP_ALIGN.RIGHT, role="页码")

    lead = str(data.get("key_message") or "").strip()
    if lead and _clean_copy(lead) != _clean_copy(title):
        lead_h = min(0.94, max(0.42, text_height(lead, w * 67, 19) / 72 + 0.10))
        _readable_text(slide, lead, x + 0.05, top, w - 0.10, lead_h, 19, 15, theme["primary"], font, bold=True, role="判断")
        top += lead_h + 0.18
    h = bottom - top
    if stype == "chart":
        notes = _content_rows(data)
        side = len(notes) > 1
        cw, ch = (8.05, h) if side else (w, h - (0.85 if notes else 0))
        chart_x = x + w - cw if side and layout == "chart-right" else x
        if not add_native_chart(slide, data.get("chart_data") or {}, chart_x, top + 0.08, cw, ch - 0.13, theme, font) and image:
            add_picture_contain(slide, image, chart_x, top, cw, ch)
        if side:
            px = x + cw + 0.27
            if chart_x != x:
                px = x
            add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, px, top, w - cw - 0.27, h, theme["soft2"], theme["border"], 0.7, adj=0.09)
            _readable_rows(slide, notes, px + 0.13, top + 0.20, w - cw - 0.53, h - 0.40, theme, font, compact=True)
        elif notes:
            _readable_rows(slide, notes, x, bottom - 0.77, w, 0.77, theme, font, compact=True)
    elif stype in {"table", "matrix"} and (data.get("rows") or data.get("matrix")):
        notes = _content_rows(data)
        note_h = min(2.1, h * 0.48, 0.75 * len(notes)) if notes else 0
        if _readable_table(slide, data, x, top + 0.06, w, h - note_h - 0.14, theme, font) and notes:
            _readable_rows(slide, notes, x, bottom - note_h, w, note_h, theme, font, compact=True)
    elif stype == "image_grid":
        pictures = [resolve_path(v, base_dir) for v in data.get("images") or []]
        captions = data.get("captions") or []
        cols = min(3, len(pictures)) if len(pictures) != 4 else 2
        if cols:
            rows = math.ceil(len(pictures) / cols)
            cell_w, cell_h = w / cols, h / rows
            for i, path in enumerate(pictures):
                if not (path and path.is_file()):
                    continue
                r, c = divmod(i, cols)
                px, py = x + c * cell_w + 0.10, top + r * cell_h
                has_caption = i < len(captions) and captions[i]
                add_picture_contain(slide, path, px, py, cell_w - 0.20, cell_h - (0.45 if has_caption else 0.12))
                if has_caption:
                    _readable_text(slide, captions[i], px, py + cell_h - 0.39, cell_w - 0.20, 0.35, 13, 11, theme["muted"], font, align=PP_ALIGN.CENTER)
    elif stype == "comparison":
        for i, side in enumerate(("left", "right")):
            block = data.get(side) or {}
            px = x + 6.14 * i
            add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, px, top, 5.87, h, theme["soft2"], theme["border"], 0.7, adj=0.08)
            _readable_text(slide, block.get("title"), px + 0.24, top + 0.21, 5.37, 0.55, 21, 16, theme["primary"], font, bold=True, role="小标题")
            _readable_rows(slide, _content_rows({**block, "title": ""}), px + 0.14, top + 0.92, 5.56, h - 1.06, theme, font)
    elif stype == "kpi":
        _arch_kpi_row(slide, data.get("items") or data.get("kpi_items") or [], theme, font, x=x, y=top, w=w, h=h, max_cols=4)
    else:
        rows = _content_rows(data)
        conclusion = str(data.get("conclusion") or "").strip()
        if _clean_copy(conclusion) and _clean_copy(conclusion) not in {_clean_copy(title), _clean_copy(lead), *(_clean_copy(row[1] or row[0]) for row in rows)}:
            rows.append(("", conclusion, "", "target"))
        if image:
            iw = 6.26 if rows else w
            labels = data.get("visual_labels") or []
            room = 1.16 if len(labels) > 2 else 0.62 if labels else 0
            ih = h - room - 0.10
            left_image = "left" in layout
            px = x if left_image or not rows else x + w - iw
            add_picture_contain(slide, image, px, top, iw, ih)
            if labels:
                add_visual_labels(slide, labels, theme, font, px, top + ih + 0.02, iw, room)
            if rows:
                _readable_rows(slide, rows, x + iw + 0.22 if left_image else x, top, w - iw - 0.22, h, theme, font, compact=True)
        else:
            grid = stype in {"cards", "summary"} and 2 <= len(rows) <= 6 and all(len(r[1]) < 85 for r in rows)
            grid = grid or layout in {"two-column-cards", "card-grid", "cards-grid"}
            _readable_rows(slide, rows, x, top, w, h, theme, font, numbered=stype in {"agenda", "process", "timeline", "closing"}, grid=grid)
    return slide


def render_slide(prs, stype, data, deck, theme, font_name, idx, layout, base_dir):
    if theme.get("_style_id") == "wspm-dual-report":
        return _render_readable_default(prs, stype, data, deck, theme, font_name, idx, layout, base_dir)
    if is_architecture_reference(theme):
        return render_architecture_reference_slide(prs, stype, data, deck, theme, font_name, idx, layout, base_dir)
    if stype == "cover": return add_cover(prs, data, deck, theme, font_name, layout, base_dir)
    if stype == "agenda": return add_agenda(prs, data, theme, font_name, idx, layout, base_dir)
    if stype == "section": return add_section(prs, data, theme, font_name, idx, layout, base_dir)
    if stype in ("statement", "quote"): return add_statement(prs, data, theme, font_name, idx, layout, base_dir)
    if stype == "content": return add_content(prs, data, theme, font_name, idx, layout, base_dir)
    if stype in ("cards", "summary"): return add_cards(prs, data, theme, font_name, idx, layout, base_dir)
    if stype == "process": return add_process(prs, data, theme, font_name, idx, layout)
    if stype == "timeline": return add_timeline(prs, data, theme, font_name, idx, layout)
    if stype == "comparison": return add_comparison(prs, data, theme, font_name, idx, layout)
    if stype == "matrix": return add_matrix(prs, data, theme, font_name, idx, layout)
    if stype == "chart": return add_chart(prs, data, theme, font_name, idx, layout, base_dir)
    if stype == "table": return add_table_slide(prs, data, theme, font_name, idx, layout)
    if stype == "image_feature": return add_image_feature(prs, data, theme, font_name, idx, layout, base_dir)
    if stype == "image_grid": return add_image_grid(prs, data, theme, font_name, idx, layout, base_dir)
    if stype == "closing": return add_closing(prs, data, theme, font_name, idx, layout, base_dir)
    return add_content(prs, data, theme, font_name, idx, layout)


def main() -> int:
    parser = argparse.ArgumentParser(description="Build adaptive PowerPoint from deck_spec.json")
    parser.add_argument("--spec", required=True)
    parser.add_argument("--output", required=True)
    args = parser.parse_args()

    spec_path = Path(args.spec).expanduser().resolve()
    deck = json.loads(spec_path.read_text(encoding="utf-8"))
    theme, font_name = load_theme(deck)
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    prs.core_properties.title = deck.get("title", "演示文稿")
    prs.core_properties.subject = deck.get("subtitle", "")
    prs.core_properties.author = deck.get("author", "")
    prs.core_properties.comments = "Generated by Adaptive Presentation Studio"

    slides = deck.get("slides") or [{"type": "cover", "layout": "auto", "title": deck.get("title", "演示文稿"), "subtitle": deck.get("subtitle", "")}]
    history: list[str] = []
    render_issues: list[dict[str, Any]] = []
    for idx, data in enumerate(slides, 1):
        stype = data.get("type", "content")
        if stype == "text": stype = "content"
        # The icon-dashboard renderer has a dedicated KPI stat-card composition.
        if stype == "kpi" and not is_architecture_reference(theme):
            stype = "cards"
        layout = choose_layout({**data, "type": stype, "_style_id": theme.get("_style_id")}, idx, spec_path.parent, history)
        history.append(layout)
        before = len(prs.slides)
        try:
            page = render_slide(prs, stype, data, deck, theme, font_name, idx, layout, spec_path.parent)
            notes = data.get("speaker_notes")
            if page is not None and notes:
                page.notes_slide.notes_text_frame.text = str(notes)
        except Exception as exc:
            while len(prs.slides) > before:
                remove_last_slide(prs)
            render_issues.append({
                "slide": idx, "type": stype, "layout": layout,
                "error": f"{type(exc).__name__}: {exc}",
                "traceback": traceback.format_exc(limit=3),
                "recovery": "已改用兼容文字页，原页面需人工核对。",
            })
            fallback = {
                "type": "content", "title": data.get("title") or f"第 {idx} 页内容",
                "body": data.get("key_message") or data.get("body") or "本页原版式未能渲染，已保留可读取的主要内容。",
                "bullets": data.get("bullets") or data.get("insights") or [],
                "source": data.get("source") or "自动兼容恢复",
            }
            add_content(prs, fallback, theme, font_name, idx, "editorial")

    output = Path(args.output).expanduser().resolve()
    output.parent.mkdir(parents=True, exist_ok=True)
    prs.save(output)
    render_report = {
        "status": "review" if render_issues else "pass",
        "slide_count": len(prs.slides),
        "fallback_slide_count": len(render_issues),
        "issues": render_issues,
    }
    output.with_suffix(".render_report.json").write_text(json.dumps(render_report, ensure_ascii=False, indent=2), encoding="utf-8")
    if render_issues:
        print(f"已完成生成，其中 {len(render_issues)} 页使用兼容布局；请查看 render_report.json。")
    print(str(output))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
