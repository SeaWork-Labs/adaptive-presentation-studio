#!/usr/bin/env python3
"""Semantic icon library for Adaptive Presentation Studio.

Every icon is composed from native PowerPoint AutoShapes, so the result stays
fully editable, needs no external icon font, no SVG import and no network
access. Icons are drawn inside a unit box ``(x, y, size, size)`` which lets the
renderer place them in cards, KPI badges, step lists and flow rails.

Two public entry points:

``draw_icon(slide, name, x, y, size, ink, badge=None, badge_fill=None)``
    Draw one icon. ``badge`` may be ``"circle"`` or ``"rounded"`` to paint a
    filled badge behind the glyph (glyph colour then switches to the badge text
    colour automatically).

``resolve_icon(*texts)``
    Map Chinese/English business keywords to an icon name. This is what makes
    "文字 + 图标配合" automatic instead of manual.
"""
from __future__ import annotations

import re
from typing import Any, Callable

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

# --------------------------------------------------------------------------
# low level helpers
# --------------------------------------------------------------------------


def _rgb(value: str) -> RGBColor:
    v = str(value or "000000").strip().lstrip("#")
    if len(v) == 3:
        v = "".join(c * 2 for c in v)
    if len(v) != 6:
        v = "000000"
    return RGBColor(int(v[0:2], 16), int(v[2:4], 16), int(v[4:6], 16))


def _shape(slide, kind, x, y, w, h, fill, line=None, line_w=0.75, rotation=None, adj=None):
    shp = slide.shapes.add_shape(kind, _emu(x), _emu(y), _emu(w), _emu(h))
    if fill:
        shp.fill.solid()
        shp.fill.fore_color.rgb = _rgb(fill)
    else:
        shp.fill.background()
    if line:
        shp.line.color.rgb = _rgb(line)
        shp.line.width = _pt(line_w)
    else:
        shp.line.fill.background()
    if rotation is not None:
        shp.rotation = rotation
    if adj is not None:
        try:
            shp.adjustments[0] = adj
        except Exception:
            pass
    return shp


def _emu(inches: float) -> int:
    from pptx.util import Inches

    return Inches(inches)


def _pt(points: float):
    from pptx.util import Pt

    return Pt(points)


# --------------------------------------------------------------------------
# glyph primitives — every glyph is drawn inside (x, y, s, s)
# --------------------------------------------------------------------------


def _g_bulb(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.20, y + sz * 0.06, sz * 0.60, sz * 0.60, ink)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.34, y + sz * 0.62, sz * 0.32, sz * 0.16, ink, adj=0.45)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.38, y + sz * 0.82, sz * 0.24, sz * 0.10, ink, adj=0.45)
    for ang in (0, 60, 120, 180, 240, 300):
        _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.47, y + sz * 0.01, sz * 0.06, sz * 0.11, ink, rotation=ang, adj=0.5)


def _g_pin(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.24, y + sz * 0.04, sz * 0.52, sz * 0.52, ink)
    _shape(s, MSO_SHAPE.ISOSCELES_TRIANGLE, x + sz * 0.30, y + sz * 0.44, sz * 0.40, sz * 0.46, ink, rotation=180)
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.40, y + sz * 0.20, sz * 0.20, sz * 0.20, "FFFFFF")


def _g_ac(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.06, y + sz * 0.08, sz * 0.88, sz * 0.36, ink, adj=0.30)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.20, y + sz * 0.20, sz * 0.60, sz * 0.08, "FFFFFF", adj=0.5)
    for i, w in enumerate((0.52, 0.62, 0.44)):
        _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * (0.10 + i * 0.14), y + sz * (0.58 + i * 0.02), sz * w, sz * 0.08, ink, adj=0.5)


def _g_chart_bar(s, x, y, sz, ink):
    base = y + sz * 0.88
    for i, h in enumerate((0.34, 0.58, 0.44, 0.72)):
        _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * (0.14 + i * 0.19), base - sz * h, sz * 0.13, sz * h, ink, adj=0.35)
    _shape(s, MSO_SHAPE.RECTANGLE, x + sz * 0.10, base, sz * 0.80, sz * 0.05, ink)


def _g_warning(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.ISOSCELES_TRIANGLE, x + sz * 0.06, y + sz * 0.10, sz * 0.88, sz * 0.80, ink)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.455, y + sz * 0.36, sz * 0.09, sz * 0.28, "FFFFFF", adj=0.5)
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.455, y + sz * 0.68, sz * 0.09, sz * 0.09, "FFFFFF")


def _g_clock(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.06, y + sz * 0.06, sz * 0.88, sz * 0.88, None, ink, 1.6)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.47, y + sz * 0.24, sz * 0.07, sz * 0.30, ink, adj=0.5)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.47, y + sz * 0.47, sz * 0.26, sz * 0.07, ink, adj=0.5)


def _g_target(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.06, y + sz * 0.06, sz * 0.88, sz * 0.88, None, ink, 1.6)
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.25, y + sz * 0.25, sz * 0.50, sz * 0.50, None, ink, 1.6)
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.42, y + sz * 0.42, sz * 0.16, sz * 0.16, ink)


def _g_checklist(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.14, y + sz * 0.06, sz * 0.72, sz * 0.88, None, ink, 1.5, adj=0.14)
    for i in range(3):
        yy = y + sz * (0.26 + i * 0.22)
        _shape(s, MSO_SHAPE.OVAL, x + sz * 0.24, yy, sz * 0.11, sz * 0.11, ink)
        _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.42, yy + sz * 0.02, sz * 0.30, sz * 0.07, ink, adj=0.5)


def _g_clipboard(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.16, y + sz * 0.10, sz * 0.68, sz * 0.84, None, ink, 1.5, adj=0.14)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.36, y + sz * 0.03, sz * 0.28, sz * 0.14, ink, adj=0.4)
    for i in range(3):
        _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.28, y + sz * (0.34 + i * 0.18), sz * 0.44, sz * 0.07, ink, adj=0.5)


def _g_magnifier(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.10, y + sz * 0.08, sz * 0.60, sz * 0.60, None, ink, 1.8)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.60, y + sz * 0.58, sz * 0.34, sz * 0.11, ink, rotation=45, adj=0.5)


def _g_search_data(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.06, y + sz * 0.06, sz * 0.66, sz * 0.66, None, ink, 1.8)
    for i, h in enumerate((0.18, 0.30, 0.24)):
        _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * (0.20 + i * 0.13), y + sz * (0.56 - h), sz * 0.08, sz * h, ink, adj=0.4)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.62, y + sz * 0.60, sz * 0.34, sz * 0.11, ink, rotation=45, adj=0.5)


def _g_lightning(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.LIGHTNING_BOLT, x + sz * 0.18, y + sz * 0.04, sz * 0.64, sz * 0.92, ink)


def _g_coins(s, x, y, sz, ink):
    for i in range(3):
        yy = y + sz * (0.52 - i * 0.20)
        _shape(s, MSO_SHAPE.CAN, x + sz * 0.16, yy, sz * 0.68, sz * 0.26, ink, rotation=0)


def _g_trend_up(s, x, y, sz, ink):
    base = y + sz * 0.86
    for i, h in enumerate((0.26, 0.42, 0.58, 0.76)):
        _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * (0.10 + i * 0.16), base - sz * h, sz * 0.11, sz * h, ink, adj=0.4)
    _shape(s, MSO_SHAPE.UP_ARROW, x + sz * 0.60, y + sz * 0.04, sz * 0.28, sz * 0.30, ink)


def _g_trend_down(s, x, y, sz, ink):
    base = y + sz * 0.14
    for i, h in enumerate((0.26, 0.42, 0.58, 0.76)):
        _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * (0.10 + i * 0.16), base, sz * 0.11, sz * h, ink, adj=0.4)
    _shape(s, MSO_SHAPE.DOWN_ARROW, x + sz * 0.60, y + sz * 0.66, sz * 0.28, sz * 0.30, ink)


def _g_thermometer(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.40, y + sz * 0.06, sz * 0.20, sz * 0.58, None, ink, 1.5, adj=0.5)
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.28, y + sz * 0.56, sz * 0.44, sz * 0.44, ink)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.455, y + sz * 0.30, sz * 0.09, sz * 0.36, ink, adj=0.5)


def _g_person(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.32, y + sz * 0.06, sz * 0.36, sz * 0.36, ink)
    _shape(s, MSO_SHAPE.ROUND_2_SAME_RECTANGLE, x + sz * 0.14, y + sz * 0.50, sz * 0.72, sz * 0.44, ink, rotation=0, adj=0.5)


def _g_users(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.10, y + sz * 0.16, sz * 0.26, sz * 0.26, ink)
    _shape(s, MSO_SHAPE.ROUND_2_SAME_RECTANGLE, x + sz * 0.02, y + sz * 0.50, sz * 0.44, sz * 0.34, ink, adj=0.5)
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.52, y + sz * 0.06, sz * 0.30, sz * 0.30, ink)
    _shape(s, MSO_SHAPE.ROUND_2_SAME_RECTANGLE, x + sz * 0.42, y + sz * 0.44, sz * 0.52, sz * 0.40, ink, adj=0.5)


def _g_factory(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.RECTANGLE, x + sz * 0.06, y + sz * 0.52, sz * 0.88, sz * 0.38, ink)
    _shape(s, MSO_SHAPE.ISOSCELES_TRIANGLE, x + sz * 0.06, y + sz * 0.30, sz * 0.42, sz * 0.26, ink)
    _shape(s, MSO_SHAPE.ISOSCELES_TRIANGLE, x + sz * 0.48, y + sz * 0.30, sz * 0.42, sz * 0.26, ink)
    _shape(s, MSO_SHAPE.RECTANGLE, x + sz * 0.72, y + sz * 0.10, sz * 0.16, sz * 0.44, ink)
    _shape(s, MSO_SHAPE.RECTANGLE, x + sz * 0.22, y + sz * 0.68, sz * 0.16, sz * 0.22, "FFFFFF")


def _g_building(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.RECTANGLE, x + sz * 0.20, y + sz * 0.08, sz * 0.60, sz * 0.84, ink)
    for r in range(3):
        for c in range(2):
            _shape(s, MSO_SHAPE.RECTANGLE, x + sz * (0.28 + c * 0.24), y + sz * (0.18 + r * 0.22), sz * 0.14, sz * 0.12, "FFFFFF")


def _g_hourglass(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.RECTANGLE, x + sz * 0.20, y + sz * 0.06, sz * 0.60, sz * 0.08, ink)
    _shape(s, MSO_SHAPE.RECTANGLE, x + sz * 0.20, y + sz * 0.86, sz * 0.60, sz * 0.08, ink)
    _shape(s, MSO_SHAPE.ISOSCELES_TRIANGLE, x + sz * 0.26, y + sz * 0.14, sz * 0.48, sz * 0.36, ink, rotation=180)
    _shape(s, MSO_SHAPE.ISOSCELES_TRIANGLE, x + sz * 0.26, y + sz * 0.50, sz * 0.48, sz * 0.36, ink)


def _g_gear(s, x, y, sz, ink):
    for ang in range(0, 360, 45):
        _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.44, y + sz * 0.02, sz * 0.12, sz * 0.16, ink, rotation=ang, adj=0.3)
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.18, y + sz * 0.18, sz * 0.64, sz * 0.64, ink)
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.40, y + sz * 0.40, sz * 0.20, sz * 0.20, "FFFFFF")


def _g_database(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.CAN, x + sz * 0.16, y + sz * 0.06, sz * 0.68, sz * 0.88, ink)


def _g_shield(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.REGULAR_PENTAGON, x + sz * 0.12, y + sz * 0.08, sz * 0.76, sz * 0.80, ink, rotation=180)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.455, y + sz * 0.36, sz * 0.09, sz * 0.24, "FFFFFF", adj=0.5)
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.455, y + sz * 0.62, sz * 0.09, sz * 0.09, "FFFFFF")


def _g_lock(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.24, y + sz * 0.08, sz * 0.52, sz * 0.50, None, ink, 1.6)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.16, y + sz * 0.46, sz * 0.68, sz * 0.46, ink, adj=0.16)
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.44, y + sz * 0.62, sz * 0.12, sz * 0.12, "FFFFFF")


def _g_droplet(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.TEAR, x + sz * 0.14, y + sz * 0.14, sz * 0.72, sz * 0.72, ink, rotation=225)


def _g_leaf(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.TEAR, x + sz * 0.16, y + sz * 0.12, sz * 0.68, sz * 0.68, ink, rotation=135)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.18, y + sz * 0.66, sz * 0.52, sz * 0.07, "FFFFFF", rotation=-45, adj=0.5)


def _g_document(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.18, y + sz * 0.06, sz * 0.64, sz * 0.88, None, ink, 1.5, adj=0.10)
    for i in range(3):
        _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.30, y + sz * (0.26 + i * 0.18), sz * 0.40, sz * 0.07, ink, adj=0.5)


def _g_book(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.10, y + sz * 0.14, sz * 0.80, sz * 0.72, ink, adj=0.10)
    _shape(s, MSO_SHAPE.RECTANGLE, x + sz * 0.47, y + sz * 0.14, sz * 0.06, sz * 0.72, "FFFFFF")
    _shape(s, MSO_SHAPE.RECTANGLE, x + sz * 0.14, y + sz * 0.20, sz * 0.32, sz * 0.06, "FFFFFF")
    _shape(s, MSO_SHAPE.RECTANGLE, x + sz * 0.54, y + sz * 0.20, sz * 0.32, sz * 0.06, "FFFFFF")


def _g_calendar(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.10, y + sz * 0.16, sz * 0.80, sz * 0.76, None, ink, 1.5, adj=0.10)
    _shape(s, MSO_SHAPE.RECTANGLE, x + sz * 0.10, y + sz * 0.16, sz * 0.80, sz * 0.20, ink)
    _shape(s, MSO_SHAPE.RECTANGLE, x + sz * 0.26, y + sz * 0.06, sz * 0.08, sz * 0.18, ink)
    _shape(s, MSO_SHAPE.RECTANGLE, x + sz * 0.66, y + sz * 0.06, sz * 0.08, sz * 0.18, ink)
    for r in range(2):
        for c in range(3):
            _shape(s, MSO_SHAPE.RECTANGLE, x + sz * (0.22 + c * 0.20), y + sz * (0.46 + r * 0.18), sz * 0.10, sz * 0.10, ink)


def _g_flag(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.RECTANGLE, x + sz * 0.20, y + sz * 0.06, sz * 0.08, sz * 0.88, ink)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.28, y + sz * 0.10, sz * 0.60, sz * 0.40, ink, adj=0.10)


def _g_star(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.STAR_5_POINT, x + sz * 0.06, y + sz * 0.08, sz * 0.88, sz * 0.84, ink)


def _g_cycle(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.CIRCULAR_ARROW, x + sz * 0.06, y + sz * 0.06, sz * 0.88, sz * 0.88, ink, rotation=180)
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.36, y + sz * 0.36, sz * 0.28, sz * 0.28, "FFFFFF")


def _g_layers(s, x, y, sz, ink):
    for i in range(3):
        yy = y + sz * (0.14 + i * 0.26)
        _shape(s, MSO_SHAPE.DIAMOND, x + sz * 0.12, yy, sz * 0.76, sz * 0.28, ink)


def _g_cpu(s, x, y, sz, ink):
    for i in range(3):
        _shape(s, MSO_SHAPE.RECTANGLE, x + sz * (0.20 + i * 0.22), y + sz * 0.02, sz * 0.08, sz * 0.14, ink)
        _shape(s, MSO_SHAPE.RECTANGLE, x + sz * (0.20 + i * 0.22), y + sz * 0.84, sz * 0.08, sz * 0.14, ink)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.14, y + sz * 0.14, sz * 0.72, sz * 0.72, ink, adj=0.14)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.34, y + sz * 0.34, sz * 0.32, sz * 0.32, "FFFFFF", adj=0.14)


def _g_folder(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.12, y + sz * 0.10, sz * 0.34, sz * 0.18, ink, adj=0.3)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.08, y + sz * 0.22, sz * 0.84, sz * 0.68, ink, adj=0.12)


def _g_pie(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.PIE, x + sz * 0.06, y + sz * 0.06, sz * 0.88, sz * 0.88, ink)
    _shape(s, MSO_SHAPE.PIE, x + sz * 0.06, y + sz * 0.06, sz * 0.88, sz * 0.88, "FFFFFF", rotation=0)


def _g_chart_line(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.RECTANGLE, x + sz * 0.10, y + sz * 0.86, sz * 0.80, sz * 0.05, ink)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.18, y + sz * 0.62, sz * 0.44, sz * 0.08, ink, rotation=-30, adj=0.5)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.46, y + sz * 0.40, sz * 0.44, sz * 0.08, ink, rotation=-30, adj=0.5)
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.18, y + sz * 0.62, sz * 0.13, sz * 0.13, ink)
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.70, y + sz * 0.24, sz * 0.13, sz * 0.13, ink)


def _g_gauge(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.BLOCK_ARC, x + sz * 0.06, y + sz * 0.12, sz * 0.88, sz * 0.88, ink, rotation=270)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.47, y + sz * 0.30, sz * 0.07, sz * 0.28, ink, adj=0.5)
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.40, y + sz * 0.54, sz * 0.20, sz * 0.20, ink)


def _g_money(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.06, y + sz * 0.22, sz * 0.88, sz * 0.56, None, ink, 1.6, adj=0.12)
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.36, y + sz * 0.34, sz * 0.28, sz * 0.32, ink)


def _g_truck(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.RECTANGLE, x + sz * 0.06, y + sz * 0.30, sz * 0.50, sz * 0.38, ink)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.56, y + sz * 0.42, sz * 0.36, sz * 0.26, ink, adj=0.16)
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.14, y + sz * 0.64, sz * 0.20, sz * 0.20, ink)
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.62, y + sz * 0.64, sz * 0.20, sz * 0.20, ink)


def _g_rocket(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.ROUND_2_SAME_RECTANGLE, x + sz * 0.34, y + sz * 0.06, sz * 0.32, sz * 0.66, ink, rotation=0, adj=0.5)
    _shape(s, MSO_SHAPE.ISOSCELES_TRIANGLE, x + sz * 0.34, y + sz * 0.00, sz * 0.32, sz * 0.22, ink)
    _shape(s, MSO_SHAPE.ISOSCELES_TRIANGLE, x + sz * 0.16, y + sz * 0.56, sz * 0.20, sz * 0.24, ink, rotation=180)
    _shape(s, MSO_SHAPE.ISOSCELES_TRIANGLE, x + sz * 0.64, y + sz * 0.56, sz * 0.20, sz * 0.24, ink, rotation=180)
    _shape(s, MSO_SHAPE.ISOSCELES_TRIANGLE, x + sz * 0.40, y + sz * 0.70, sz * 0.20, sz * 0.22, ink, rotation=180)


def _g_trophy(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.TRAPEZOID, x + sz * 0.24, y + sz * 0.10, sz * 0.52, sz * 0.48, ink, rotation=180)
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.06, y + sz * 0.16, sz * 0.24, sz * 0.30, None, ink, 1.5)
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.70, y + sz * 0.16, sz * 0.24, sz * 0.30, None, ink, 1.5)
    _shape(s, MSO_SHAPE.RECTANGLE, x + sz * 0.44, y + sz * 0.56, sz * 0.12, sz * 0.18, ink)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.26, y + sz * 0.74, sz * 0.48, sz * 0.14, ink, adj=0.3)


def _g_scale(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.RECTANGLE, x + sz * 0.47, y + sz * 0.16, sz * 0.06, sz * 0.62, ink)
    _shape(s, MSO_SHAPE.RECTANGLE, x + sz * 0.16, y + sz * 0.18, sz * 0.68, sz * 0.06, ink)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.06, y + sz * 0.34, sz * 0.26, sz * 0.10, ink, adj=0.4)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.68, y + sz * 0.34, sz * 0.26, sz * 0.10, ink, adj=0.4)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.28, y + sz * 0.78, sz * 0.44, sz * 0.10, ink, adj=0.4)


def _g_signal(s, x, y, sz, ink):
    for i, h in enumerate((0.24, 0.44, 0.64, 0.84)):
        _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * (0.14 + i * 0.19), y + sz * (0.90 - h), sz * 0.13, sz * h, ink, adj=0.4)


def _g_headset(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.BLOCK_ARC, x + sz * 0.12, y + sz * 0.08, sz * 0.76, sz * 0.76, ink, rotation=270)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.12, y + sz * 0.46, sz * 0.16, sz * 0.30, ink, adj=0.4)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.72, y + sz * 0.46, sz * 0.16, sz * 0.30, ink, adj=0.4)


def _g_puzzle(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.12, y + sz * 0.12, sz * 0.76, sz * 0.76, ink, adj=0.14)
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.62, y + sz * 0.30, sz * 0.24, sz * 0.24, "FFFFFF")
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.30, y + sz * 0.62, sz * 0.24, sz * 0.24, "FFFFFF")


def _g_filter(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.TRAPEZOID, x + sz * 0.10, y + sz * 0.16, sz * 0.80, sz * 0.40, ink, rotation=180)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.42, y + sz * 0.50, sz * 0.16, sz * 0.36, ink, adj=0.3)


def _g_globe(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.06, y + sz * 0.06, sz * 0.88, sz * 0.88, None, ink, 1.6)
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.30, y + sz * 0.06, sz * 0.40, sz * 0.88, None, ink, 1.2)
    _shape(s, MSO_SHAPE.RECTANGLE, x + sz * 0.06, y + sz * 0.47, sz * 0.88, sz * 0.05, ink)


def _g_arrow_cycle(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.CIRCULAR_ARROW, x + sz * 0.06, y + sz * 0.06, sz * 0.88, sz * 0.88, ink)
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.34, y + sz * 0.34, sz * 0.32, sz * 0.32, "FFFFFF")


def _g_shield_check(s, x, y, sz, ink):
    _g_shield(s, x, y, sz, ink)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.40, y + sz * 0.50, sz * 0.16, sz * 0.07, "FFFFFF", rotation=45, adj=0.5)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.48, y + sz * 0.38, sz * 0.28, sz * 0.07, "FFFFFF", rotation=-45, adj=0.5)


def _g_check_circle(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.06, y + sz * 0.06, sz * 0.88, sz * 0.88, ink)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.26, y + sz * 0.50, sz * 0.18, sz * 0.08, "FFFFFF", rotation=45, adj=0.5)
    _shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + sz * 0.36, y + sz * 0.38, sz * 0.34, sz * 0.08, "FFFFFF", rotation=-45, adj=0.5)


def _g_arrow_flow(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.RIGHT_ARROW, x + sz * 0.06, y + sz * 0.36, sz * 0.88, sz * 0.28, ink)


def _g_box(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.CUBE, x + sz * 0.10, y + sz * 0.10, sz * 0.80, sz * 0.80, ink)


def _g_cross(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.CROSS, x + sz * 0.10, y + sz * 0.10, sz * 0.80, sz * 0.80, ink)


def _g_diamond(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.DIAMOND, x + sz * 0.10, y + sz * 0.10, sz * 0.80, sz * 0.80, ink)


def _g_medal(s, x, y, sz, ink):
    _shape(s, MSO_SHAPE.ISOSCELES_TRIANGLE, x + sz * 0.22, y + sz * 0.04, sz * 0.22, sz * 0.34, ink, rotation=180)
    _shape(s, MSO_SHAPE.ISOSCELES_TRIANGLE, x + sz * 0.56, y + sz * 0.04, sz * 0.22, sz * 0.34, ink, rotation=180)
    _shape(s, MSO_SHAPE.OVAL, x + sz * 0.24, y + sz * 0.34, sz * 0.52, sz * 0.52, ink)
    _shape(s, MSO_SHAPE.STAR_5_POINT, x + sz * 0.38, y + sz * 0.46, sz * 0.24, sz * 0.24, "FFFFFF")


GLYPHS: dict[str, Callable[[Any, float, float, float, str], None]] = {
    "bulb": _g_bulb,
    "pin": _g_pin,
    "ac": _g_ac,
    "chart_bar": _g_chart_bar,
    "chart_line": _g_chart_line,
    "chart_pie": _g_pie,
    "gauge": _g_gauge,
    "warning": _g_warning,
    "clock": _g_clock,
    "hourglass": _g_hourglass,
    "target": _g_target,
    "checklist": _g_checklist,
    "clipboard": _g_clipboard,
    "check_circle": _g_check_circle,
    "magnifier": _g_magnifier,
    "search_data": _g_search_data,
    "lightning": _g_lightning,
    "coins": _g_coins,
    "money": _g_money,
    "trend_up": _g_trend_up,
    "trend_down": _g_trend_down,
    "thermometer": _g_thermometer,
    "person": _g_person,
    "users": _g_users,
    "factory": _g_factory,
    "building": _g_building,
    "gear": _g_gear,
    "database": _g_database,
    "shield": _g_shield,
    "shield_check": _g_shield_check,
    "lock": _g_lock,
    "droplet": _g_droplet,
    "leaf": _g_leaf,
    "document": _g_document,
    "book": _g_book,
    "calendar": _g_calendar,
    "flag": _g_flag,
    "star": _g_star,
    "cycle": _g_cycle,
    "arrow_cycle": _g_arrow_cycle,
    "arrow_flow": _g_arrow_flow,
    "layers": _g_layers,
    "cpu": _g_cpu,
    "folder": _g_folder,
    "signal": _g_signal,
    "headset": _g_headset,
    "puzzle": _g_puzzle,
    "filter": _g_filter,
    "globe": _g_globe,
    "truck": _g_truck,
    "rocket": _g_rocket,
    "trophy": _g_trophy,
    "medal": _g_medal,
    "scale": _g_scale,
    "box": _g_box,
    "cross": _g_cross,
    "diamond": _g_diamond,
}

ICON_NAMES: tuple[str, ...] = tuple(sorted(GLYPHS))

DEFAULT_ICON = "diamond"

# --------------------------------------------------------------------------
# keyword -> icon resolution
# --------------------------------------------------------------------------

# Ordered: earlier, more specific rules win.
ICON_RULES: tuple[tuple[str, str], ...] = (
    (r"节电|节能|能耗|耗电|用电|电耗|kwh|电量|能效|电力|电力消耗", "lightning"),
    (r"耗水|用水|水量|水耗|吨水|water", "droplet"),
    (r"空调|通风|风机|风量|冷机|制冷|温度调节|换气", "ac"),
    (r"温度|温湿度|湿度|环境|恒温|℃|摄氏", "thermometer"),
    (r"费用|成本|电费|水费|投资|资金|预算|金额|万元|元/|收益|回报", "coins"),
    (r"优先级|重点|关键|首要|核心|优先", "star"),
    (r"状态|进度|完成|已开项|已关闭|实施中|跟踪", "clipboard"),
    (r"措施|对策|清单|整改|改善措施|行动|落实|执行", "checklist"),
    (r"问题|风险|隐患|异常|偏差|警告|缺陷|损失|超标", "warning"),
    (r"识别|分析|排查|诊断|调研|评估|检查|审核|稽查", "magnifier"),
    (r"目标|结论|目的|指标值|达成|预期|考核", "target"),
    (r"时间|周期|时长|小时|天|日期|月度|年度|季度|排期|计划", "clock"),
    (r"流程|过程|步骤|阶段|路径|实施步骤|工序", "arrow_flow"),
    (r"循环|闭环|持续改进|迭代|复盘|pdca|反馈", "cycle"),
    (r"分层|层级|架构|底座|平台层|应用层|数据层|体系", "layers"),
    (r"系统|平台|模块|接口|集成|中台|软件|数字|智能|算法|模型|ai|大模型", "cpu"),
    (r"数据|统计|报表|数据库|指标|看板|bi|数据集", "database"),
    (r"图表|趋势|曲线|柱状|折线|同比|环比|增长|提升|上升|提高", "trend_up"),
    (r"下降|降低|减少|下滑|压缩|节约|削减", "trend_down"),
    (r"占比|构成|结构|份额|比例|分布", "chart_pie"),
    (r"对比|比较|差异|vs|优于|劣于", "scale"),
    (r"人员|责任人|班组|员工|岗位|培训对象|负责人|团队", "users"),
    (r"工厂|产线|车间|生产线|生产|制造|设备|装置|机器|机组|泵|阀门|锅炉|配电", "factory"),
    (r"公司|企业|组织|部门|集团|机构|总部", "building"),
    (r"安全|防护|保障|合规|标准|制度|规范|国标|法规", "shield_check"),
    (r"文档|文件|报告|方案|制度文本|作业表|标准作业|记录表|说明", "document"),
    (r"培训|课程|知识|学习|教程|教材|讲解|宣导", "book"),
    (r"日历|日程|排产|里程碑|节点", "calendar"),
    (r"物流|配送|运输|仓储|库存|发货", "truck"),
    (r"客户|用户|市场|服务|满意度|支持", "headset"),
    (r"环保|碳排放|绿色|减排|可持续|esg", "leaf"),
    (r"启动|快速|加速|推进|落地|上线|突破", "rocket"),
    (r"成果|获奖|表彰|荣誉|优秀|标杆|成绩", "trophy"),
    (r"全球|海外|国际|市场范围|区域|全国", "globe"),
    (r"归档|资料|目录|文件夹|素材", "folder"),
    (r"筛选|过滤|条件|范围", "filter"),
    (r"协同|合作|联动|一体化|整合|打通", "puzzle"),
    (r"信号|监测|传感器|采集|联网|监控", "signal"),
    (r"设备|器械|工具|装置|设施", "gear"),
    (r"区域|位置|地点|现场|场所|车间位置", "pin"),
    (r"方法|办法|思路|建议|方案要点|改善方法|创新|灵感", "bulb"),
)

_ICON_RULE_CACHE = tuple((re.compile(p, re.I), name) for p, name in ICON_RULES)


def resolve_icon(*texts: Any, default: str = DEFAULT_ICON) -> str:
    """Return the best matching icon name for the given text fragments."""
    blob = " ".join(str(t) for t in texts if t)
    if not blob.strip():
        return default
    for regex, name in _ICON_RULE_CACHE:
        if regex.search(blob):
            return name
    return default


def normalize_icon_name(value: Any) -> str | None:
    raw = str(value or "").strip().lower().replace("-", "_").replace(" ", "_")
    if not raw:
        return None
    if raw in GLYPHS:
        return raw
    return None


def icon_for_item(item: Any, *fallback_texts: Any, default: str = DEFAULT_ICON) -> str:
    """Resolve an icon for a deck item, honouring an explicit ``icon`` field."""
    if isinstance(item, dict):
        explicit = normalize_icon_name(item.get("icon"))
        if explicit:
            return explicit
        return resolve_icon(item.get("title"), item.get("body"), item.get("value"), item.get("label"), *fallback_texts, default=default)
    return resolve_icon(item, *fallback_texts, default=default)


# --------------------------------------------------------------------------
# public drawing API
# --------------------------------------------------------------------------

BADGE_SHAPES = {
    "circle": MSO_SHAPE.OVAL,
    "rounded": MSO_SHAPE.ROUNDED_RECTANGLE,
    "square": MSO_SHAPE.ROUNDED_RECTANGLE,
}


def draw_icon(
    slide,
    name: str,
    x: float,
    y: float,
    size: float,
    ink: str = "1768C4",
    badge: str | None = None,
    badge_fill: str | None = None,
    badge_ink: str = "FFFFFF",
    glyph_scale: float = 0.62,
) -> str:
    """Draw one native icon inside the box ``(x, y, size, size)``.

    ``badge`` paints a filled shape behind the glyph (matching the reference
    deck's circular icon badges); the glyph is then drawn in ``badge_ink``.
    Returns the icon name actually drawn.
    """
    name = normalize_icon_name(name) or DEFAULT_ICON
    glyph = GLYPHS[name]
    if badge:
        shape_kind = BADGE_SHAPES.get(badge, MSO_SHAPE.OVAL)
        _shape(slide, shape_kind, x, y, size, size, badge_fill or ink, None, adj=0.28 if badge != "circle" else None)
        glyph_ink = badge_ink
    else:
        glyph_ink = ink
    inner = size * glyph_scale
    offset = (size - inner) / 2.0
    glyph(slide, x + offset, y + offset, inner, glyph_ink)
    return name


def draw_icon_row(
    slide,
    items: list[Any],
    x: float,
    y: float,
    w: float,
    row_h: float,
    *,
    add_text,
    add_shape,
    theme: dict,
    font_name: str,
    label_w: float = 1.9,
    gap: float = 0.10,
    icon_size: float = 0.40,
    label_size: float = 11.5,
    body_size: float = 11.0,
    palette: list[str] | None = None,
) -> None:
    """Draw icon + label + value rows (the reference deck's left column style).

    ``add_text``/``add_shape`` are injected by the caller (build_deck) so this
    module stays free of renderer-specific helpers.
    """
    colors = palette or [theme["accent"], theme["positive"], "6B4BC3", "E9A62B", theme["primary"], theme["negative"]]
    for i, raw in enumerate(items):
        item = raw if isinstance(raw, dict) else {"title": str(raw)}
        yy = y + i * (row_h + gap)
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, yy, w, row_h, theme["soft"], theme["border"], 0.7)
        icon = icon_for_item(item, theme.get("_domain", ""))
        draw_icon(slide, icon, x + 0.14, yy + (row_h - icon_size) / 2, icon_size, colors[i % len(colors)])
        label = str(item.get("label") or item.get("title") or "")
        body = str(item.get("body") or item.get("value") or item.get("text") or "")
        if label:
            add_text(slide, label, x + 0.14 + icon_size + 0.12, yy + row_h * 0.16, label_w, row_h * 0.34,
                     label_size, theme["primary"], True, font_name)
        if body:
            add_text(slide, body, x + 0.14 + icon_size + 0.12 + (label_w if label else 0.0), yy + row_h * 0.16,
                     max(0.8, w - 0.28 - icon_size - 0.12 - (label_w if label else 0.0)), row_h * 0.72,
                     body_size, theme["text"], False, font_name)
