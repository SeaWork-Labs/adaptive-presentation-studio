#!/usr/bin/env python3
"""On-brand visual fillers for Adaptive Presentation Studio.

These guarantee that every reserved visual zone is filled even when no
generated photograph is available. They are vector "scene" panels drawn in the
active theme's blue identity, with a contextual motif (energy / data / process /
compare) and a caption pill. They are the fallback that prevents blank space;
real generated images always take priority when present.
"""
from __future__ import annotations

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

WHITE = "FFFFFF"


def _rgb(value: str) -> RGBColor:
    v = value.strip().lstrip("#")
    return RGBColor(int(v[0:2], 16), int(v[2:4], 16), int(v[4:6], 16))


def _rect(slide, shape_type, x, y, w, h, fill, line, line_w=0.75, radius=None):
    shp = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill:
        shp.fill.solid()
        shp.fill.fore_color.rgb = _rgb(fill)
    else:
        shp.fill.background()
    if line:
        shp.line.color.rgb = _rgb(line)
        shp.line.width = Pt(line_w)
    else:
        shp.line.fill.background()
    if radius is not None and shape_type == MSO_SHAPE.ROUNDED_RECTANGLE:
        try:
            shp.adjustments[0] = radius
        except Exception:
            pass
    return shp


def _text(slide, text, x, y, w, h, size, color, bold=False, align=PP_ALIGN.CENTER,
          valign=MSO_ANCHOR.MIDDLE, font="Microsoft YaHei"):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.vertical_anchor = valign
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = str(text)
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = _rgb(color)
    return box


def _motif_energy(slide, cx, cy, s, accent, white, primary=None):
    # Sun + rays inside a unit box around (cx,cy) with characteristic size s.
    _rect(slide, MSO_SHAPE.OVAL, cx - s * 0.28, cy - s * 0.30, s * 0.56, s * 0.56, accent, None)
    for k in range(8):
        ang = k * 45
        ray = _rect(slide, MSO_SHAPE.RECTANGLE, cx - s * 0.015, cy - s * 0.62, s * 0.03, s * 0.22, accent, None)
        ray.rotation = ang
    # ground bar
    _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx - s * 0.5, cy + s * 0.30, s, s * 0.10, white, None, radius=0.5)


def _motif_data(slide, cx, cy, s, accent, white, primary):
    heights = [0.42, 0.68, 0.52, 0.82, 0.60]
    n = len(heights)
    gap = s * 0.06
    bw = (s - gap * (n - 1)) / n
    base_y = cy + s * 0.42
    for i, hf in enumerate(heights):
        x = cx - s / 2 + i * (bw + gap)
        bh = s * 0.84 * hf
        col = white if i % 2 == 0 else accent
        _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, base_y - bh, bw, bh, col, None, radius=0.45)
    _rect(slide, MSO_SHAPE.RECTANGLE, cx - s / 2, base_y, s, s * 0.018, white, None)


def _motif_process(slide, cx, cy, s, accent, white, primary):
    n = 3
    r = s * 0.16
    gap = (s - r * 2 * n) / (n - 1)
    nodes = []
    for i in range(n):
        x = cx - s / 2 + r + i * (2 * r + gap)
        _rect(slide, MSO_SHAPE.OVAL, x - r, cy - r, 2 * r, 2 * r, white if i == 1 else accent, None)
        nodes.append(x)
    for i in range(n - 1):
        x = nodes[i] + r
        ln = _rect(slide, MSO_SHAPE.RECTANGLE, x, cy - s * 0.012, gap, s * 0.024, white, None)
    # chevrons between
    for i in range(n - 1):
        x = nodes[i] + r + gap / 2 - s * 0.05
        _rect(slide, MSO_SHAPE.CHEVRON, x, cy - s * 0.06, s * 0.10, s * 0.12, accent, None)


def _motif_compare(slide, cx, cy, s, accent, white, primary):
    h = s * 0.7
    w = s * 0.34
    _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx - s / 2, cy - h / 2, w, h, white, None, radius=0.12)
    _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx + s / 2 - w, cy - h / 2, w, h, accent, None, radius=0.12)
    # divider arrow
    _rect(slide, MSO_SHAPE.CHEVRON, cx - s * 0.07, cy - s * 0.07, s * 0.14, s * 0.14, white, None)


def _motif_nodes(slide, cx, cy, s, accent, white, primary):
    pts = [(0.0, 0.0), (0.7, 0.2), (0.3, 0.7), (1.0, 0.55), (0.6, 1.0)]
    cxs = [cx - s / 2 + px * s for px, py in pts]
    cys = [cy - s / 2 + py * s for px, py in pts]
    for i in range(len(pts) - 1):
        x0, y0 = cxs[i], cys[i]
        x1, y1 = cxs[i + 1], cys[i + 1]
        mx, my = (x0 + x1) / 2, (y0 + y1) / 2
        ln = _rect(slide, MSO_SHAPE.RECTANGLE, min(x0, x1), min(y0, y1), abs(x1 - x0) + 0.001, abs(y1 - y0) + 0.001, accent, None)
        ln.rotation = (i * 40)
    for i, (x, y) in enumerate(zip(cxs, cys)):
        _rect(slide, MSO_SHAPE.OVAL, x - s * 0.07, y - s * 0.07, s * 0.14, s * 0.14, white if i % 2 else accent, None)


def _pick_motif(keyword: str):
    kw = str(keyword or "").lower()
    if any(t in kw for t in ("energy", "能源", "工厂", "产线", "运营", "工业", "electric", "power", "water", "水")):
        return _motif_energy
    if any(t in kw for t in ("data", "数据", "指标", "chart", "图表", "kpi", "趋势", "对比", "compare")):
        return _motif_data
    if any(t in kw for t in ("process", "流程", "workflow", "步骤", "阶段", "时间", "timeline", "roadmap")):
        return _motif_process
    if any(t in kw for t in ("compare", "对比", "方案", "建议", "action", "行动")):
        return _motif_compare
    return _motif_nodes



def _material_cycle(slide, x, y, w, h, accent, primary, soft, border):
    cx, cy = x + w * 0.50, y + h * 0.47
    r = min(w, h) * 0.27
    node = min(w, h) * 0.13
    pts = [(0, -1), (1, 0), (0, 1), (-1, 0)]
    for i, (dx, dy) in enumerate(pts):
        nx, ny = cx + dx * r, cy + dy * r
        _rect(slide, MSO_SHAPE.OVAL, nx-node/2+0.04, ny-node/2+0.04, node, node, "D9E0E8", None)
        _rect(slide, MSO_SHAPE.OVAL, nx-node/2, ny-node/2, node, node, WHITE if i % 2 else soft, accent, 1.1)
    for rot, ox, oy in [(0, .64, .39), (90, .58, .61), (180, .33, .57), (270, .37, .31)]:
        ch = _rect(slide, MSO_SHAPE.CHEVRON, x+w*ox, y+h*oy, w*.065, h*.065, accent, None)
        ch.rotation = rot
    _rect(slide, MSO_SHAPE.OVAL, cx-min(w,h)*.095, cy-min(w,h)*.095, min(w,h)*.19, min(w,h)*.19, primary, None)


def _material_hub(slide, x, y, w, h, accent, primary, soft, border):
    cx, cy = x+w*.5, y+h*.48
    centers = [(x+w*.22,y+h*.25),(x+w*.78,y+h*.25),(x+w*.20,y+h*.70),(x+w*.80,y+h*.70)]
    for nx, ny in centers:
        line = _rect(slide, MSO_SHAPE.RECTANGLE, min(cx,nx), min(cy,ny), abs(nx-cx)+.001, .025, border, None)
        line.rotation = 28 if ny < cy and nx > cx else -28 if ny < cy else -28 if nx > cx else 28
    _rect(slide, MSO_SHAPE.OVAL, cx-w*.09+.05, cy-w*.09+.05, w*.18, w*.18, "D9E0E8", None)
    _rect(slide, MSO_SHAPE.OVAL, cx-w*.09, cy-w*.09, w*.18, w*.18, primary, None)
    for i,(nx,ny) in enumerate(centers):
        _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, nx-w*.08+.04, ny-h*.08+.04, w*.16, h*.16, "D9E0E8", None, radius=.2)
        _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, nx-w*.08, ny-h*.08, w*.16, h*.16, WHITE if i%2 else soft, accent, 1.0, radius=.2)
        _rect(slide, MSO_SHAPE.OVAL, nx-w*.018, ny-h*.018, w*.036, w*.036, accent, None)


def _material_layers(slide, x, y, w, h, accent, primary, soft, border):
    widths=[.72,.62,.52,.42]
    for i, frac in enumerate(widths):
        yy=y+h*(.70-i*.15)
        xx=x+(w-w*frac)/2
        _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, xx+.04, yy+.04, w*frac, h*.105, "D9E0E8", None, radius=.16)
        _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, xx, yy, w*frac, h*.105, WHITE if i%2 else soft, accent if i<3 else primary, 1.0, radius=.16)


def _material_before_after(slide, x, y, w, h, accent, primary, soft, border):
    panel_w=w*.35; panel_h=h*.56; py=y+h*.22
    for i,px in enumerate((x+w*.09, x+w*.56)):
        _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, px+.05, py+.05, panel_w, panel_h, "D9E0E8", None, radius=.14)
        _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, px, py, panel_w, panel_h, WHITE, border, 1.0, radius=.14)
        _rect(slide, MSO_SHAPE.OVAL, px+panel_w*.31, py+panel_h*.18, panel_w*.38, panel_w*.38, soft if i==0 else accent, None)
        _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, px+panel_w*.18, py+panel_h*.63, panel_w*.64, panel_h*.10, "E7EBF0" if i==0 else primary, None, radius=.3)
    _rect(slide, MSO_SHAPE.CHEVRON, x+w*.455, y+h*.43, w*.09, h*.12, accent, None)


def _material_mechanism(slide, x, y, w, h, accent, primary, soft, border):
    cx, cy=x+w*.50, y+h*.46
    # base platform and central physical object
    _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x+w*.27+.05, y+h*.67+.05, w*.46, h*.09, "D9E0E8", None, radius=.3)
    _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x+w*.27, y+h*.67, w*.46, h*.09, soft, border, 1.0, radius=.3)
    _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx-w*.105+.05, cy-h*.22+.05, w*.21, h*.44, "D9E0E8", None, radius=.16)
    _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx-w*.105, cy-h*.22, w*.21, h*.44, WHITE, primary, 1.2, radius=.16)
    _rect(slide, MSO_SHAPE.OVAL, cx-w*.045, cy-h*.075, w*.09, w*.09, accent, None)
    # input/output nodes
    for nx in (x+w*.12, x+w*.82):
        _rect(slide, MSO_SHAPE.OVAL, nx-w*.035+.035, cy-w*.035+.035, w*.07, w*.07, "D9E0E8", None)
        _rect(slide, MSO_SHAPE.OVAL, nx-w*.035, cy-w*.035, w*.07, w*.07, soft, accent, 1.0)
    _rect(slide, MSO_SHAPE.CHEVRON, x+w*.24, cy-h*.035, w*.08, h*.07, accent, None)
    ch=_rect(slide, MSO_SHAPE.CHEVRON, x+w*.70, cy-h*.035, w*.08, h*.07, accent, None); ch.rotation=0


def _material_data_scene(slide, x, y, w, h, accent, primary, soft, border):
    # Context-only stylized trend; no axes, numbers or exact chart labels.
    _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x+w*.12+.04, y+h*.20+.04, w*.76, h*.56, "D9E0E8", None, radius=.12)
    _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x+w*.12, y+h*.20, w*.76, h*.56, WHITE, border, 1.0, radius=.12)
    vals=[.22,.34,.30,.49,.61]
    for i,v in enumerate(vals):
        bx=x+w*(.22+i*.12); bh=h*v*.55
        _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, bx, y+h*.68-bh, w*.065, bh, accent if i>=3 else soft, None, radius=.3)
    _rect(slide, MSO_SHAPE.CHEVRON, x+w*.69, y+h*.29, w*.10, h*.10, primary, None)


def _draw_material_illustration(slide, x, y, w, h, theme, keyword="", caption="", font_name="Microsoft YaHei", radius=0.05, structure="text_scene"):
    """Editable material-style fallback for mechanism/product/scene explainer pages."""
    primary = theme.get("primary", "073B8F")
    accent = theme.get("accent", "1768C4")
    border = theme.get("border", "DDE3EA")
    soft = theme.get("soft", "EEF4FA")
    soft2 = theme.get("soft2", "F7FAFC")
    _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, soft2, border, radius=radius)
    # small editorial dots keep the card visually connected to the deck without becoming decorative noise
    for i in range(3):
        _rect(slide, MSO_SHAPE.OVAL, x+w*(.08+i*.035), y+h*.08, min(w,h)*.018, min(w,h)*.018, accent if i==0 else border, None)
    if structure == "cycle":
        _material_cycle(slide,x,y,w,h,accent,primary,soft,border)
    elif structure in {"hub_spoke","relationship_network"}:
        _material_hub(slide,x,y,w,h,accent,primary,soft,border)
    elif structure == "layer_stack":
        _material_layers(slide,x,y,w,h,accent,primary,soft,border)
    elif structure == "before_after":
        _material_before_after(slide,x,y,w,h,accent,primary,soft,border)
    elif structure == "data_scene":
        _material_data_scene(slide,x,y,w,h,accent,primary,soft,border)
    elif structure == "pipeline":
        _material_hub(slide,x,y,w,h,accent,primary,soft,border)
    else:
        _material_mechanism(slide,x,y,w,h,accent,primary,soft,border)
    if caption:
        _text(slide, caption, x+w*.12, y+h*.86, w*.76, h*.07, 9.5, primary, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, font_name)
    return slide


def _draw_architecture_reference(slide, x, y, w, h, theme, keyword="", caption="", font_name="Microsoft YaHei", radius=0.05):
    """Light architecture-diagram filler matching the supplied reference montage."""
    primary = theme.get("primary", "073B8F")
    accent = theme.get("accent", "1768C4")
    border = theme.get("border", "DDE3EA")
    soft = theme.get("soft", "EEF4FA")
    soft2 = theme.get("soft2", "F7FAFC")
    positive = theme.get("positive", "22A58B")
    colors = [accent, positive, "6B4BC3", "E9A62B"]
    _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, soft2, border, radius=radius)
    # top mini system layer
    _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x+w*0.10, y+h*0.10, w*0.80, h*0.19, WHITE, border, radius=0.12)
    for i in range(4):
        nx = x+w*(0.16+i*0.18)
        _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, nx, y+h*0.145, w*0.11, h*0.08, soft, colors[i%4], radius=0.18)
        _rect(slide, MSO_SHAPE.OVAL, nx+w*0.038, y+h*0.16, min(w,h)*0.035, min(w,h)*0.035, colors[i%4], None)
    # center platform layer
    _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x+w*0.16, y+h*0.38, w*0.68, h*0.21, WHITE, border, radius=0.12)
    for i in range(3):
        bx = x+w*(0.23+i*0.20)
        _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, bx, y+h*0.43, w*0.13, h*0.09, soft, accent if i != 1 else positive, radius=0.18)
    # connectors
    for i in range(3):
        cx = x+w*(0.29+i*0.20)
        _rect(slide, MSO_SHAPE.CHEVRON, cx, y+h*0.62, w*0.045, h*0.06, accent, None)
    # bottom data/storage layer
    _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x+w*0.10, y+h*0.70, w*0.80, h*0.18, WHITE, border, radius=0.12)
    for i in range(4):
        bx = x+w*(0.16+i*0.18)
        _rect(slide, MSO_SHAPE.OVAL, bx, y+h*0.748, min(w,h)*0.075, min(w,h)*0.075, colors[i%4], None)
    if caption:
        _text(slide, caption, x+w*0.08, y+h*0.91, w*0.84, h*0.06, 9.5, primary, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, font_name)
    return slide

def draw_filler(slide, x, y, w, h, theme, keyword="", caption="", font_name="Microsoft YaHei", radius=0.05, engine="", structure=""):
    """Fill a visual zone with an on-brand editable visual; generated images still take priority."""
    if engine == "material_illustration":
        return _draw_material_illustration(slide, x, y, w, h, theme, keyword=keyword, caption=caption, font_name=font_name, radius=radius, structure=structure or "text_scene")
    if theme.get("_decorative_mode") == "architecture-reference" or engine == "architecture_blueprint":
        return _draw_architecture_reference(slide, x, y, w, h, theme, keyword=keyword, caption=caption, font_name=font_name, radius=radius)
    primary = theme.get("primary", "0040C0")
    accent = theme.get("accent", "4D8CFF")
    # Base panel
    _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, primary, primary, radius=radius)
    # Depth accent oval (bottom-right, partially off-panel)
    ov = _rect(slide, MSO_SHAPE.OVAL, x + w * 0.42, y + h * 0.50, w * 0.95, h * 0.95, accent, None)
    ov.line.fill.background()
    # Faint dot grid (top-left cluster)
    for r in range(3):
        for c in range(4):
            dx = x + w * 0.06 + c * w * 0.07
            dy = y + h * 0.10 + r * h * 0.07
            _rect(slide, MSO_SHAPE.OVAL, dx, dy, w * 0.012, w * 0.012, WHITE, None)
    # Motif centered in upper-middle
    motif = _pick_motif(keyword)
    ms = min(w, h) * 0.62
    motif(slide, x + w * 0.5, y + h * 0.42, ms, accent, WHITE, primary)
    # Caption pill (bottom)
    if caption:
        pw = min(w * 0.9, 0.30 + 0.045 * len(caption))
        px = x + (w - pw) / 2
        py = y + h - h * 0.16
        _rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, px, py, pw, h * 0.11, accent, None, radius=0.5)
        _text(slide, caption, px, py, pw, h * 0.11, max(9, min(13, int(150 / max(1, len(caption))))),
              WHITE, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, font_name)
    return slide
