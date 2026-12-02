#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Probe an Apple Keynote ``.key`` template and emit a style draft.

Why this exists
---------------
``template_style.py`` extracts a reusable style from a ``.pptx``. Keynote files
are a different container entirely: a ``.key`` is a ZIP whose ``Index/*.iwa``
members are Snappy-compressed protobuf chunks (iWork 13+), with all media under
``Data/`` and a rendered cover at ``preview.jpg``. This module decodes that
container so a Keynote template can be turned into the same
``template_style.json`` contract the renderer already understands — no Keynote
installation required.

What it produces
----------------
* ``<outdir>/keynote_probe.json`` — fonts, colour candidates, media inventory and
  the sampled cover/content palettes.
* ``<outdir>/preview.jpg`` — the template's own rendered cover, when present.
* ``<outdir>/reference_montage.jpg`` — a labelled contact sheet of the largest
  page images, so a human can pick cover vs. content pages at a glance.

The output is a *draft*: review it and hand-edit the palette before wiring it
into ``assets/reference_templates/<id>/template_style.json``. See
``references/style-system.md`` for the fusion checklist.

Usage
-----
    python keynote_reader.py --key "模板.key" --outdir build/keynote_probe
"""
from __future__ import annotations

import argparse
import collections
import json
import re
import struct
import zipfile
from pathlib import Path
from typing import Any, Iterator


# ---------------------------------------------------------------------------
# IWA container: varint framing + raw Snappy + tolerant protobuf walk
# ---------------------------------------------------------------------------

def read_varint(buf: bytes, pos: int) -> tuple[int, int]:
    result = 0
    shift = 0
    while True:
        if pos >= len(buf):
            raise ValueError("varint truncated")
        b = buf[pos]
        pos += 1
        result |= (b & 0x7F) << shift
        if not (b & 0x80):
            return result, pos
        shift += 7


def snappy_raw_decompress(data: bytes) -> bytes:
    """Decompress a raw (non-framed) Snappy block."""
    _length, pos = read_varint(data, 0)
    out = bytearray()
    n = len(data)
    while pos < n:
        tag = data[pos]
        pos += 1
        kind = tag & 0x03
        if kind == 0:  # literal run
            size = tag >> 2
            if size < 60:
                size += 1
            else:
                extra = size - 59
                size = int.from_bytes(data[pos:pos + extra], "little") + 1
                pos += extra
            out += data[pos:pos + size]
            pos += size
        else:  # back-reference
            if kind == 1:
                size = ((tag >> 2) & 0x07) + 4
                offset = ((tag >> 5) << 8) | data[pos]
                pos += 1
            elif kind == 2:
                size = (tag >> 2) + 1
                offset = int.from_bytes(data[pos:pos + 2], "little")
                pos += 2
            else:
                size = (tag >> 2) + 1
                offset = int.from_bytes(data[pos:pos + 4], "little")
                pos += 4
            if offset <= 0 or offset > len(out):
                raise ValueError("bad snappy offset %d" % offset)
            start = len(out) - offset
            for i in range(size):
                out.append(out[start + i])
    return bytes(out)


def iwa_chunks(data: bytes) -> list[bytes]:
    """Split an ``.iwa`` payload into decompressed chunks.

    Deliberately tolerant: some writers emit a trailing chunk whose declared
    length overruns the buffer. We stop there instead of raising, because style
    mining only needs the bulk of the payload.
    """
    chunks: list[bytes] = []
    pos = 0
    n = len(data)
    while pos < n:
        try:
            header, next_pos = read_varint(data, pos)
        except ValueError:
            break
        compressed = header & 1
        length = header >> 1
        if length == 0:
            pos = next_pos
            continue
        if next_pos + length > n:
            break
        raw = data[next_pos:next_pos + length]
        pos = next_pos + length
        if compressed:
            try:
                chunks.append(snappy_raw_decompress(raw))
            except Exception:
                continue
        else:
            chunks.append(raw)
    return chunks


def walk_protobuf(buf: bytes) -> Iterator[tuple[str, int, Any]]:
    """Yield ``(path, wire_type, value)`` for every field, recursively.

    ``path`` is a dotted field-number chain (e.g. ``2.3.1``) so structures can be
    located without a full ``.proto`` definition.
    """
    def _walk(block: bytes, prefix: str, depth: int):
        pos = 0
        n = len(block)
        while pos < n:
            try:
                key, pos = read_varint(block, pos)
            except ValueError:
                return
            field, wire = key >> 3, key & 0x07
            path = f"{prefix}.{field}" if prefix else str(field)
            if wire == 0:
                try:
                    val, pos = read_varint(block, pos)
                except ValueError:
                    return
                yield path, 0, val
            elif wire == 2:
                try:
                    size, pos = read_varint(block, pos)
                except ValueError:
                    return
                chunk = block[pos:pos + size]
                if len(chunk) < size:
                    return
                pos += size
                yield path, 2, chunk
                if depth < 8 and chunk:
                    yield from _walk(chunk, path, depth + 1)
            elif wire == 5:
                if pos + 4 > n:
                    return
                yield path, 5, block[pos:pos + 4]
                pos += 4
            elif wire == 1:
                if pos + 8 > n:
                    return
                yield path, 1, block[pos:pos + 8]
                pos += 8
            else:
                return

    yield from _walk(buf, "", 0)


def extract_strings(chunks: list[bytes], min_len: int = 3) -> list[str]:
    """Printable UTF-8 strings — good enough to surface font names and copy."""
    out: list[str] = []
    for chunk in chunks:
        for m in re.finditer(rb"[\x20-\x7e\xc2-\xf4][\x20-\x7e\x80-\xbf]{1,80}", chunk):
            try:
                s = m.group(0).decode("utf-8")
            except UnicodeDecodeError:
                continue
            s = s.strip()
            if len(s) >= min_len:
                out.append(s)
    return out


def extract_colors(chunks: list[bytes]) -> list[tuple[int, int, int]]:
    """Best-effort iWork ``RGBColor`` triples.

    iWork stores colour components as 0..1 floats in ``fixed32`` fields, so we
    scan for consecutive float runs that map onto a valid 0-255 triple. Treat the
    result as candidates only — always cross-check against the rendered cover.
    """
    found: list[tuple[int, int, int]] = []
    for chunk in chunks:
        floats: list[float] = []
        for _path, wire, val in walk_protobuf(chunk):
            if wire == 5:
                f = struct.unpack("<f", val)[0]
                if 0.0 <= f <= 1.0:
                    floats.append(f)
        run: list[float] = []
        for f in floats:
            run.append(f)
            if len(run) == 3:
                rgb = tuple(int(round(c * 255)) for c in run)
                if all(0 <= c <= 255 for c in rgb):
                    found.append(rgb)  # type: ignore[arg-type]
                run = run[1:]
    return found


# ---------------------------------------------------------------------------
# palette sampling
# ---------------------------------------------------------------------------

def _hex(rgb) -> str:
    return "%02X%02X%02X" % tuple(int(c) for c in rgb)


def _pixels(image) -> list:
    """Pillow 14 removes ``Image.getdata``; prefer the replacement when present."""
    getter = getattr(image, "get_flattened_data", None)
    if getter is not None:
        return list(getter())
    return list(image.getdata())


def quantize(image, top: int = 12) -> list[dict[str, Any]]:
    small = image.convert("RGB").resize((220, 124))
    counts: collections.Counter[str] = collections.Counter()
    # getcolors() yields (count, pixel) — not (pixel, count).
    for n, rgb in small.getcolors(220 * 124) or []:
        counts[_hex(rgb)] += n
    total = sum(counts.values()) or 1
    return [{"color": c, "share": round(n / total, 4)} for c, n in counts.most_common(top)]


def sample_regions(image) -> dict[str, str]:
    """Semantic-region sampling: a cover's palette lives in known bands."""
    w, h = image.size
    rgb = image.convert("RGB")

    def avg(x0, y0, x1, y1) -> str:
        box = rgb.crop((int(x0 * w), int(y0 * h), int(x1 * w), int(y1 * h)))
        px = _pixels(box)
        if not px:
            return "000000"
        return _hex(tuple(sum(p[i] for p in px) // len(px) for i in range(3)))

    def brightest(x0, y0, x1, y1) -> str:
        box = rgb.crop((int(x0 * w), int(y0 * h), int(x1 * w), int(y1 * h)))
        best, best_lum = (0, 0, 0), -1
        for p in _pixels(box):
            lum = 0.299 * p[0] + 0.587 * p[1] + 0.114 * p[2]
            if lum > best_lum:
                best, best_lum = p, lum
        return _hex(best)

    return {
        "background_left": avg(0.0, 0.05, 0.12, 0.95),
        "background_right": avg(0.88, 0.05, 1.0, 0.95),
        "background_top": avg(0.10, 0.0, 0.90, 0.08),
        "background_bottom": avg(0.10, 0.92, 0.90, 1.0),
        "title_ink": brightest(0.04, 0.20, 0.55, 0.55),
        "accent_ink": brightest(0.70, 0.10, 1.0, 0.70),
    }


# ---------------------------------------------------------------------------
# main
# ---------------------------------------------------------------------------

def mean_luma(image) -> float:
    small = image.convert("L").resize((160, 90))
    px = _pixels(small)
    return round(sum(px) / max(1, len(px)), 1)


def near_white_share(image, threshold: int = 242) -> float:
    """Fraction of near-white pixels.

    Template master pages are mostly blank canvas, so the highest value in a
    light group is almost always the page master — the right thing to sample for
    background / rule colours, rather than a photo-heavy content page.
    """
    small = image.convert("RGB").resize((160, 90))
    px = _pixels(small)
    if not px:
        return 0.0
    hits = sum(1 for p in px if p[0] >= threshold and p[1] >= threshold and p[2] >= threshold)
    return round(hits / len(px), 4)


def build_montage(images: list[tuple[str, Any]], out_path: Path, cols: int = 3, cell=(640, 392)) -> None:
    from PIL import Image, ImageDraw

    cw, ch = cell
    rows = max(1, (len(images) + cols - 1) // cols)
    sheet = Image.new("RGB", (cols * cw + (cols + 1) * 8, rows * (ch + 34) + 8), (12, 16, 26))
    draw = ImageDraw.Draw(sheet)
    for i, (label, im) in enumerate(images):
        thumb = im.copy()
        thumb.thumbnail((cw, ch))
        r, c = divmod(i, cols)
        x = 8 + c * (cw + 8) + (cw - thumb.size[0]) // 2
        y = 8 + r * (ch + 34) + (ch - thumb.size[1]) // 2 + 16
        sheet.paste(thumb, (x, y))
        draw.text((8 + c * (cw + 8), 8 + r * (ch + 34) + 2), label, fill=(255, 235, 160))
    sheet.save(out_path, quality=88)


def main() -> int:
    parser = argparse.ArgumentParser(description="Probe a .key template into a style draft")
    parser.add_argument("--key", required=True, help="Path to the .key file")
    parser.add_argument("--outdir", required=True, help="Where to write the probe output")
    parser.add_argument("--min-pixels", type=int, default=900, help="Min width/height for page-image sampling")
    parser.add_argument("--keep-media", action="store_true", help="Also copy the largest page images out")
    args = parser.parse_args()

    key_path = Path(args.key).expanduser().resolve()
    if not key_path.exists():
        raise SystemExit(f"not found: {key_path}")
    outdir = Path(args.outdir).expanduser().resolve()
    outdir.mkdir(parents=True, exist_ok=True)

    try:
        from PIL import Image
    except Exception as exc:  # pragma: no cover
        raise SystemExit(f"Pillow is required: {exc}")

    report: dict[str, Any] = {"key": str(key_path), "warnings": []}

    with zipfile.ZipFile(key_path) as zf:
        names = zf.namelist()
        iwa_names = [n for n in names if n.startswith("Index/") and n.endswith(".iwa")]
        media_names = [n for n in names if n.startswith("Data/")]
        report["container"] = {
            "entries": len(names),
            "iwa_files": len(iwa_names),
            "media_files": len(media_names),
            "has_preview": "preview.jpg" in names,
        }

        # ---- IWA: fonts + colour candidates
        all_chunks: list[bytes] = []
        stylesheet_chunks: list[bytes] = []
        for name in iwa_names:
            chunks = iwa_chunks(zf.read(name))
            all_chunks.extend(chunks)
            if "DocumentStylesheet" in name:
                stylesheet_chunks.extend(chunks)
        report["iwa"] = {
            "decompressed_bytes": sum(len(c) for c in all_chunks),
            "chunks": len(all_chunks),
            "stylesheet_chunks": len(stylesheet_chunks),
        }

        font_like: collections.Counter[str] = collections.Counter()
        for s in extract_strings(stylesheet_chunks or all_chunks):
            # A font name in iWork is often followed by a varint length prefix,
            # whose byte can land in the ASCII digit range ("ArialMT6"). Strip a
            # single trailing digit run when the remainder is still font-like.
            cand = re.sub(r"\d+$", "", s) or s
            for name in (cand, s) if cand != s else (s,):
                if re.fullmatch(r"[A-Za-z][A-Za-z0-9 \-+.]{2,40}", name) and re.search(
                    r"(Sans|Serif|Hei|Song|Kai|YaHei|Arial|Helvetica|Calibri|Roman|Mono|Noto|PingFang|SimSun|SimHei|Times|Georgia|Verdana|Tahoma|CJK)",
                    name, re.I,
                ):
                    font_like[name] += 1
                    break
        report["fonts"] = [f for f, _ in font_like.most_common(12)]

        colors = extract_colors(stylesheet_chunks or all_chunks)
        color_counts = collections.Counter(_hex(c) for c in colors)
        report["iwa_color_candidates"] = [
            {"color": c, "count": n} for c, n in color_counts.most_common(16)
        ]
        if not colors:
            report["warnings"].append(
                "iWork float-RGB triples were not reliably decoded; rely on the rendered-cover sampling below."
            )

        # ---- preview / cover
        if "preview.jpg" in names:
            (outdir / "preview.jpg").write_bytes(zf.read("preview.jpg"))

        # ---- page images
        page_entries: list[tuple[str, bytes]] = []
        for name in media_names:
            lower = name.lower()
            if not lower.endswith((".png", ".jpg", ".jpeg")):
                continue
            if "presetimagefill" in lower or "placeholder" in lower or "bullet" in lower:
                continue
            page_entries.append((name, zf.read(name)))

    # ---- analyse the largest page images (outside the zip handle)
    import io
    from PIL import Image

    pages: list[dict[str, Any]] = []
    for name, blob in page_entries:
        try:
            im = Image.open(io.BytesIO(blob)).convert("RGB")
        except Exception:
            continue
        w, h = im.size
        if w < args.min_pixels or h < args.min_pixels:
            continue
        pages.append({
            "name": name,
            "size": [w, h],
            "bytes": len(blob),
            "luma": mean_luma(im),
            "white_share": near_white_share(im),
            "_im": im,
        })

    pages.sort(key=lambda p: (-(p["size"][0] * p["size"][1]), p["name"]))
    report["page_count"] = len(pages)
    report["pages"] = [
        {k: v for k, v in p.items() if k != "_im"} | {"mode": "dark" if p["luma"] < 128 else "light"}
        for p in pages[:24]
    ]
    dark = [p for p in pages if p["luma"] < 128]
    light = [p for p in pages if p["luma"] >= 128]
    # The whitest light page is the master canvas; the largest is often a photo.
    light_master = sorted(light, key=lambda p: (-p["white_share"], p["name"])) if light else []
    # Named *_counts on purpose: the contract's ``page_modes`` is a
    # slide-type -> chrome map, so a bare ``page_modes`` here would be ambiguous.
    report["page_mode_counts"] = {"dark": len(dark), "light": len(light)}
    if dark and light:
        report["warnings"].append(
            "Two-tier page system detected (dark cover/section + light content). "
            "Encode it as cover_style + page_modes in template_style.json."
        )

    preview_path = outdir / "preview.jpg"
    if preview_path.exists():
        im = Image.open(preview_path).convert("RGB")
        report["cover_regions"] = sample_regions(im)
        report["cover_quantized"] = quantize(im)
        report["cover_size"] = list(im.size)

    if pages:
        # Prefer a dark page as the cover reference when one exists.
        cover_page = (dark or pages)[0]
        im = cover_page["_im"]
        report["cover_page_regions"] = sample_regions(im)
        report["cover_page_quantized"] = quantize(im)
        report["cover_page"] = {
            "name": cover_page["name"], "size": cover_page["size"],
            "luma": cover_page["luma"], "white_share": cover_page["white_share"],
        }
        if light_master:
            lp = light_master[0]
            report["content_page_regions"] = sample_regions(lp["_im"])
            report["content_page"] = {
                "name": lp["name"], "size": lp["size"],
                "luma": lp["luma"], "white_share": lp["white_share"],
                "note": "picked as the whitest light page = likely page master",
            }

        picks = []
        if dark:
            picks.append(("封面 / 章节页 COVER", dark[0]["_im"]))
        if light_master:
            picks.append(("正文页母版 CONTENT MASTER", light_master[0]["_im"]))
        if light and light[0] is not (light_master[0] if light_master else None):
            picks.append(("正文页 CONTENT", light[0]["_im"]))
        shown = {id(p["_im"]) for p in (dark[:1] + (light_master[:1] if light_master else []) + light[:1])}
        picks += [(p["name"], p["_im"]) for p in pages if id(p["_im"]) not in shown]
        build_montage(picks[:6], outdir / "reference_montage.jpg")

        if args.keep_media:
            media_dir = outdir / "pages"
            media_dir.mkdir(exist_ok=True)
            for p in pages[:12]:
                p["_im"].save(media_dir / Path(p["name"]).name)

    for p in pages:
        p.pop("_im", None)

    report["next_steps"] = [
        "确认 cover_regions / cover_quantized 给出的封面配色，并挑出金色或品牌强调色。",
        "确认 content_page_regions 给出的正文页底色与分隔线颜色。",
        "按 assets/reference_templates/keynote_gold_navy/template_style.json 的结构写一份新的 template_style.json。",
        "在 style_engine.STYLE_PRESETS 注册新风格 ID，并在 build_deck.THEMES 增加对应调色板。",
        "把 style_id 写入 run_pipeline.py 的 builtin_reference_style 分支（或直接用 --template-style 传入）。",
    ]

    out = outdir / "keynote_probe.json"
    out.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(str(out))
    print(str(outdir / "reference_montage.jpg"))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
