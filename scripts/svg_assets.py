#!/usr/bin/env python3
"""SVG as a portable illustration/diagram asset source for motion-ppt.

This is deliberately NOT an SVG-as-slide-engine: slides stay native editable
PresentationML. SVG is used to produce vector diagrams/illustrations, with a
PNG twin rendered for python-pptx. Both files are registered in `assets`.
The renderer supports a documented SVG subset with zero extra dependencies
beyond Pillow; if Pillow is absent the SVG is still written and PNG is skipped.
"""
from __future__ import annotations

import argparse
import json
import math
import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any

SKILL_ROOT = Path(__file__).resolve().parent.parent
SVG_NS = "http://www.w3.org/2000/svg"
DIAGRAM_KINDS = ("flow", "layers", "cycle", "timeline", "quadrant", "funnel", "grid")
SUPPORTED_TAGS = {"rect", "circle", "ellipse", "line", "polyline", "polygon", "text", "path"}
UNSUPPORTED_TAGS = {
    "defs", "lineargradient", "radialgradient", "filter", "clippath", "mask",
    "image", "use", "pattern", "foreignobject", "style", "animate",
}


class SvgAssetError(ValueError):
    """Raised when an SVG asset cannot be produced or parsed safely."""


def _palette(theme_key: str) -> dict[str, str]:
    sys.path.insert(0, str(SKILL_ROOT / "scripts"))
    try:
        import original_decks as original  # noqa: PLC0415
    except ImportError:
        return {
            "bg": "#F6F1E8", "surface": "#FFFFFF", "soft": "#E0D9CC",
            "text": "#18262D", "muted": "#5B6A71", "primary": "#1B4C5C",
            "accent": "#D45D3A", "on_primary": "#FFFFFF",
        }
    theme = original.THEMES.get(theme_key)
    if theme is None:
        raise SvgAssetError(
            f"unknown theme {theme_key!r}; choose from {', '.join(original.THEMES)}"
        )
    return dict(theme)


def _xml_attr(node: ET.Element, name: str, default: str = "") -> str:
    return str(node.attrib.get(name) or node.attrib.get(f"{{{SVG_NS}}}{name}") or default)


def _xml_escape(text: str) -> str:
    return (
        text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def _fmt(value: float) -> str:
    return f"{value:.1f}".rstrip("0").rstrip(".")


def primitives_to_svg(
    primitives: list[dict[str, Any]], width: int, height: int, bg: str = "#FFFFFF"
) -> str:
    lines = [
        f'<svg xmlns="{SVG_NS}" viewBox="0 0 {width} {height}" width="{width}" height="{height}">',
        f'  <rect x="0" y="0" width="{width}" height="{height}" fill="{bg}"/>',
    ]
    for item in primitives:
        kind = item["kind"]
        kwargs = {key: _fmt(val) if isinstance(val, (int, float)) else _xml_escape(str(val))
                  for key, val in item.items() if key != "kind"}
        attrs = " ".join(f'{key}="{val}"' for key, val in kwargs.items())
        if kind == "text":
            body = _xml_escape(str(item.get("content", "")))
            lines.append(f"  <text {attrs}>{body}</text>")
        else:
            lines.append(f"  <{kind} {attrs}/>")
    lines.append("</svg>")
    return "\n".join(lines) + "\n"


def _font(size: int) -> Any:
    from PIL import ImageFont  # noqa: PLC0415

    candidates = [
        Path("C:/Windows/Fonts/msyh.ttc"),
        Path("C:/Windows/Fonts/simhei.ttf"),
        Path("/System/Library/Fonts/PingFang.ttc"),
        Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
    ]
    for path in candidates:
        if path.is_file():
            try:
                return ImageFont.truetype(str(path), size=size)
            except OSError:
                continue
    try:
        return ImageFont.truetype("arial.ttf", size=size)
    except OSError:
        return ImageFont.load_default()


def _hex_rgb(color: str) -> tuple[int, int, int]:
    cleaned = color.strip().lstrip("#")
    if len(cleaned) == 3:
        cleaned = "".join(ch * 2 for ch in cleaned)
    if len(cleaned) != 6:
        return (24, 38, 45)
    try:
        return tuple(int(cleaned[i : i + 2], 16) for i in (0, 2, 4))
    except ValueError:
        return (24, 38, 45)


def render_primitives_png(
    primitives: list[dict[str, Any]],
    width: int,
    height: int,
    png_path: Path,
    *,
    bg: str = "#FFFFFF",
    scale: int = 2,
) -> Path:
    from PIL import Image, ImageDraw  # noqa: PLC0415

    image = Image.new("RGB", (width * scale, height * scale), _hex_rgb(bg))
    draw = ImageDraw.Draw(image)

    def point(x: float, y: float) -> tuple[int, int]:
        return (int(round(x * scale)), int(round(y * scale)))

    def num(item: dict[str, Any], key: str, default: float = 0.0) -> float:
        try:
            return float(item.get(key, default))
        except (TypeError, ValueError):
            return default

    for item in primitives:
        kind = item["kind"]
        fill = item.get("fill", "#1B4C5C")
        stroke = item.get("stroke", "")
        stroke_w = int(round(num(item, "stroke-width", 2) * scale))
        outline = _hex_rgb(str(stroke)) if stroke else None
        if kind in {"rect", "rounded_rect"}:
            x, y = num(item, "x"), num(item, "y")
            w, h = num(item, "width"), num(item, "height")
            box = (point(x, y), point(x + w, y + h))
            radius = num(item, "rx") * scale if kind == "rounded_rect" else 0
            draw.rounded_rectangle(
                box, radius=max(0, int(radius)),
                fill=_hex_rgb(str(fill)) if fill and fill != "none" else None,
                outline=outline, width=stroke_w,
            )
        elif kind == "circle":
            cx, cy, r = num(item, "cx"), num(item, "cy"), num(item, "r")
            draw.ellipse(
                (point(cx - r, cy - r), point(cx + r, cy + r)),
                fill=_hex_rgb(str(fill)) if fill and fill != "none" else None,
                outline=outline, width=stroke_w,
            )
        elif kind == "ellipse":
            cx, cy = num(item, "cx"), num(item, "cy")
            rx, ry = num(item, "rx"), num(item, "ry")
            draw.ellipse(
                (point(cx - rx, cy - ry), point(cx + rx, cy + ry)),
                fill=_hex_rgb(str(fill)) if fill and fill != "none" else None,
                outline=outline, width=stroke_w,
            )
        elif kind == "line":
            draw.line(
                (point(num(item, "x1"), num(item, "y1")), point(num(item, "x2"), num(item, "y2"))),
                fill=_hex_rgb(str(stroke or fill)), width=max(1, stroke_w),
            )
        elif kind in {"polyline", "polygon"}:
            tokens = re.findall(r"[-+]?\d+(?:\.\d+)?", str(item.get("points", "")))
            coords = [point(float(tokens[i]), float(tokens[i + 1])) for i in range(0, len(tokens) - 1, 2)]
            if len(coords) >= 2:
                if kind == "polygon":
                    draw.polygon(
                        coords,
                        fill=_hex_rgb(str(fill)) if fill and fill != "none" else None,
                        outline=outline,
                    )
                else:
                    draw.line(coords, fill=_hex_rgb(str(stroke or fill)), width=max(1, stroke_w), joint="curve")
        elif kind == "text":
            size = max(8, int(round(num(item, "font-size", 28) * scale)))
            anchor = str(item.get("text-anchor") or "start")
            x, y = num(item, "x"), num(item, "y")
            content = str(item.get("content") or "")
            font = _font(size)
            bbox = draw.textbbox((0, 0), content, font=font)
            text_w = bbox[2] - bbox[0]
            if anchor == "middle":
                x -= text_w / (2 * scale)
            elif anchor == "end":
                x -= text_w / scale
            draw.text(
                point(x, y - num(item, "font-size", 28) * 0.85),
                content, font=font, fill=_hex_rgb(str(fill)),
            )
    png_path.parent.mkdir(parents=True, exist_ok=True)
    image.save(png_path, format="PNG")
    return png_path


def _parse_style(style: str) -> dict[str, str]:
    return {
        key.strip(): value.strip()
        for chunk in style.split(";") if ":" in chunk
        for key, value in [chunk.split(":", 1)]
    }


def _parse_points(text: str) -> list[tuple[float, float]]:
    tokens = re.findall(r"[-+]?\d+(?:\.\d+)?", text)
    return [(float(tokens[i]), float(tokens[i + 1])) for i in range(0, len(tokens) - 1, 2)]


def _parse_transform(text: str) -> tuple[float, float]:
    match = re.search(r"translate\(\s*([-+]?[\d.]+)(?:[ ,]+([-+]?[\d.]+))?\s*\)", text)
    if not match:
        return (0.0, 0.0)
    return (float(match.group(1)), float(match.group(2) or 0))


def parse_svg_subset(svg_text: str) -> tuple[list[dict[str, Any]], int, int, str, list[str]]:
    """Parse a documented SVG subset; return primitives, size, background, warnings."""
    try:
        root = ET.fromstring(svg_text)
    except ET.ParseError as exc:
        raise SvgAssetError(f"invalid SVG XML: {exc}") from exc
    tag = root.tag.split("}")[-1].lower()
    if tag != "svg":
        raise SvgAssetError(f"root element must be <svg>, got <{tag}>")

    warnings: list[str] = []
    viewbox = _xml_attr(root, "viewBox")
    width, height = 1200.0, 675.0
    if viewbox:
        parts = [float(part) for part in re.findall(r"[-+]?\d+(?:\.\d+)?", viewbox)]
        if len(parts) == 4:
            _, _, width, height = parts
    else:
        width = float(re.findall(r"[\d.]+", _xml_attr(root, "width", "1200"))[0])
        height = float(re.findall(r"[\d.]+", _xml_attr(root, "height", "675"))[0])
    if width <= 0 or height <= 0:
        raise SvgAssetError("SVG width/height must be positive")

    primitives: list[dict[str, Any]] = []
    for node in root.iter():
        name = node.tag.split("}")[-1].lower()
        if name == "svg":
            continue
        if name in UNSUPPORTED_TAGS or name not in SUPPORTED_TAGS:
            warnings.append(f"忽略不支持的元素 <{name}>")
            continue
        attrs = dict(node.attrib)
        attrs.update(_parse_style(_xml_attr(node, "style")))
        dx, dy = _parse_transform(_xml_attr(node, "transform"))
        item: dict[str, Any] = {"kind": "rounded_rect" if name == "rect" and attrs.get("rx") else name}
        for key in ("x", "y", "width", "height", "cx", "cy", "r", "rx", "ry",
                    "x1", "y1", "x2", "y2", "font-size", "stroke-width"):
            if key in attrs:
                try:
                    item[key] = float(attrs[key]) + (dx if key in {"x", "x1", "x2", "cx"} else dy if key in {"y", "y1", "y2", "cy"} else 0)
                except (TypeError, ValueError):
                    pass
        for key in ("fill", "stroke", "text-anchor"):
            if key in attrs:
                item[key] = attrs[key]
        if name == "text":
            item["content"] = "".join(node.itertext()).strip()
        elif name == "polyline":
            item["points"] = attrs.get("points", "")
        elif name == "polygon":
            item["points"] = attrs.get("points", "")
        elif name == "path":
            d = attrs.get("d", "")
            coords = _parse_points(d)
            if len(coords) >= 2:
                item["kind"] = "polygon" if "z" in d.lower() else "polyline"
                item["points"] = " ".join(f"{x},{y}" for x, y in coords)
            else:
                warnings.append("忽略无法解析的 <path>（仅支持 M/L/Z 直线段）")
                continue
        primitives.append(item)
    if not primitives:
        raise SvgAssetError("SVG contains no supported drawable elements")
    return primitives, int(round(width)), int(round(height)), str(attrs.get("fill", "#FFFFFF")), warnings


def _label(primitives: list[dict[str, Any]], text: str, x: float, y: float,
           size: int, color: str, anchor: str = "start") -> None:
    primitives.append({
        "kind": "text", "x": x, "y": y, "content": text,
        "font-size": size, "fill": color, "text-anchor": anchor,
    })


def _box(primitives: list[dict[str, Any]], x: float, y: float, w: float, h: float,
         fill: str, *, stroke: str = "", rx: float = 0) -> None:
    primitives.append({
        "kind": "rounded_rect" if rx else "rect",
        "x": x, "y": y, "width": w, "height": h,
        "fill": fill, "rx": rx, "stroke": stroke, "stroke-width": 2,
    })


def _wrap(text: str, max_units: int = 16) -> list[str]:
    """Wrap by visual width: CJK ~2 units, Latin/digits ~1 unit."""
    text = str(text or "").strip()
    if not text:
        return [""]
    lines: list[str] = []
    current = ""
    units = 0
    for char in text:
        weight = 2 if ord(char) > 0x2E80 else 1
        if current and units + weight > max_units:
            lines.append(current)
            current = ""
            units = 0
        current += char
        units += weight
    if current:
        lines.append(current)
    return lines[:3]


def diagram_primitives(kind: str, spec: dict[str, Any], theme: dict[str, str]) -> list[dict[str, Any]]:
    if kind not in DIAGRAM_KINDS:
        raise SvgAssetError(f"unknown diagram kind {kind!r}; choose from {', '.join(DIAGRAM_KINDS)}")
    title = str(spec.get("title") or "").strip()
    items = spec.get("items") or []
    if not isinstance(items, list) or not items:
        raise SvgAssetError("diagram spec requires a non-empty items array")
    labels = [str(item.get("title") if isinstance(item, dict) else item) for item in items]
    subs = [str(item.get("text") or "") if isinstance(item, dict) else "" for item in items]
    bg = theme["bg"]
    ink = theme["text"]
    muted = theme["muted"]
    primary = theme["primary"]
    accent = theme["accent"]
    surface = theme["surface"]
    soft = theme["soft"]
    p: list[dict[str, Any]] = []
    if title:
        _label(p, title, 80, 92, 42, ink)
        _label(p, f"{kind.upper()} · SVG VECTOR", 80, 132, 18, muted)

    if kind == "flow":
        count = len(labels)
        gap = 28
        card_w = min(260, (1040 - gap * (count - 1)) / count)
        start_x = (1200 - (card_w * count + gap * (count - 1))) / 2
        y = 250
        for index, label in enumerate(labels):
            x = start_x + index * (card_w + gap)
            _box(p, x, y, card_w, 190, surface, stroke=soft, rx=10)
            _box(p, x + 20, y + 22, 44, 44, primary if index % 2 == 0 else accent, rx=8)
            _label(p, str(index + 1), x + 42, y + 56, 24, theme["on_primary"], "middle")
            for row, line in enumerate(_wrap(label, 18)):
                _label(p, line, x + 20, y + 112 + row * 30, 26, ink)
            if index < count - 1:
                p.append({"kind": "line", "x1": x + card_w, "y1": y + 95,
                          "x2": x + card_w + gap, "y2": y + 95,
                          "stroke": accent, "stroke-width": 3})
    elif kind == "layers":
        y = 210
        height = min(110, 480 / len(labels))
        for index, label in enumerate(labels):
            inset = index * 36
            _box(p, 100 + inset, y + index * (height + 16), 1000 - 2 * inset, height,
                 primary if index == len(labels) - 1 else (surface if index % 2 == 0 else soft),
                 stroke=soft, rx=8)
            color = theme["on_primary"] if index == len(labels) - 1 else ink
            _label(p, f"{index + 1:02d}  {label}", 130 + inset, y + index * (height + 16) + height * 0.62,
                   28, color)
    elif kind == "cycle":
        cx, cy, radius = 600, 390, 210
        p.append({"kind": "circle", "cx": cx, "cy": cy, "r": radius - 50,
                  "fill": "none", "stroke": soft, "stroke-width": 3})
        _label(p, str(spec.get("center") or "循环"), cx, cy + 10, 30, primary, "middle")
        for index, label in enumerate(labels):
            angle = -math.pi / 2 + index * 2 * math.pi / len(labels)
            x = cx + radius * math.cos(angle)
            y = cy + radius * math.sin(angle)
            p.append({"kind": "circle", "cx": x, "cy": y, "r": 44,
                      "fill": primary if index % 2 == 0 else accent})
            _label(p, str(index + 1), x, y + 10, 26, theme["on_primary"], "middle")
            tx = x + (62 if math.cos(angle) >= 0 else -62)
            _label(p, label, tx, y + 8, 22, ink, "start" if math.cos(angle) >= 0 else "end")
    elif kind == "timeline":
        y = 400
        p.append({"kind": "line", "x1": 100, "y1": y, "x2": 1100, "y2": y,
                  "stroke": primary, "stroke-width": 4})
        step = 1000 / max(1, len(labels) - 1) if len(labels) > 1 else 0
        for index, label in enumerate(labels):
            x = 100 + index * step
            p.append({"kind": "circle", "cx": x, "cy": y, "r": 14,
                      "fill": accent if index == len(labels) - 1 else primary})
            above = index % 2 == 0
            card_y = y - 150 if above else y + 40
            _box(p, x - 78, card_y, 156, 110, surface, stroke=soft, rx=8)
            for row, line in enumerate(_wrap(label, 13)):
                _label(p, line, x, card_y + 46 + row * 26, 20, ink, "middle")
            p.append({"kind": "line", "x1": x, "y1": y - 14 if above else y + 14,
                      "x2": x, "y2": card_y + 110 if above else card_y,
                      "stroke": soft, "stroke-width": 2})
    elif kind == "quadrant":
        items4 = (labels + [""] * 4)[:4]
        subs4 = (subs + [""] * 4)[:4]
        p.append({"kind": "line", "x1": 600, "y1": 180, "x2": 600, "y2": 660,
                  "stroke": primary, "stroke-width": 3})
        p.append({"kind": "line", "x1": 100, "y1": 420, "x2": 1100, "y2": 420,
                  "stroke": primary, "stroke-width": 3})
        positions = [(110, 200), (620, 200), (110, 440), (620, 440)]
        for index, (x, y) in enumerate(positions):
            _box(p, x, y, 470, 200, surface if index % 2 == 0 else soft, stroke=soft, rx=8)
            _label(p, items4[index], x + 28, y + 76, 30, primary if index % 2 == 0 else accent)
            if subs4[index]:
                _label(p, subs4[index][:28], x + 28, y + 128, 20, muted)
    elif kind == "funnel":
        count = len(labels)
        top_w = 900
        step_h = min(110, 460 / count)
        y0 = 195
        for index, label in enumerate(labels):
            w1 = top_w * (1 - index / (count + 1) * 0.65)
            w2 = top_w * (1 - (index + 1) / (count + 1) * 0.65)
            y1 = y0 + index * step_h
            p.append({
                "kind": "polygon",
                "points": f"{600 - w1/2},{y1} {600 + w1/2},{y1} {600 + w2/2},{y1 + step_h - 8} {600 - w2/2},{y1 + step_h - 8}",
                "fill": primary if index % 2 == 0 else accent,
            })
            _label(p, label, 600, y1 + step_h * 0.62, 24, theme["on_primary"], "middle")
    elif kind == "grid":
        columns = min(3, len(labels))
        rows = math.ceil(len(labels) / columns)
        gap = 24
        card_w = (1000 - gap * (columns - 1)) / columns
        card_h = min(190, (470 - gap * (rows - 1)) / rows)
        for index, label in enumerate(labels):
            row, col = divmod(index, columns)
            x = 100 + col * (card_w + gap)
            y = 215 + row * (card_h + gap)
            _box(p, x, y, card_w, card_h, surface, stroke=soft, rx=8)
            _label(p, f"0{index + 1}", x + 24, y + 52, 22, accent)
            for line_no, line in enumerate(_wrap(label, 18)):
                _label(p, line, x + 24, y + 108 + line_no * 30, 25, ink)
    return p


def write_diagram(
    kind: str,
    spec: dict[str, Any],
    out_dir: Path,
    *,
    name: str = "diagram",
    theme: str = "consulting",
    register: Path | None = None,
    asset_id: str | None = None,
) -> dict[str, Any]:
    colors = _palette(theme)
    primitives = diagram_primitives(kind, spec, colors)
    out_dir.mkdir(parents=True, exist_ok=True)
    svg_path = out_dir / f"{name}.svg"
    png_path = out_dir / f"{name}.png"
    svg_text = primitives_to_svg(primitives, 1200, 750, colors["bg"])
    svg_path.write_text(svg_text, encoding="utf-8")

    png_ok = False
    try:
        render_primitives_png(primitives, 1200, 750, png_path, bg=colors["bg"])
        png_ok = True
    except ImportError:
        pass

    entry = {
        "path": str(png_path if png_ok else svg_path),
        "svg": str(svg_path),
        "caption": str(spec.get("caption") or spec.get("title") or f"{kind} 矢量图示"),
        "credit": f"SVG 代码绘制（{theme}）",
        "fit": "contain",
    }
    if register is not None:
        register_asset(register, asset_id or name, entry)
    return {
        "ok": True, "kind": kind, "theme": theme,
        "svg": str(svg_path), "png": str(png_path) if png_ok else None,
        "asset": entry, "registered_as": asset_id or name if register is not None else None,
        "warning": None if png_ok else "Pillow 未安装：仅生成 SVG，PNG 未渲染",
    }


def register_asset(spec_path: Path, asset_id: str, entry: dict[str, Any]) -> None:
    if spec_path.is_file():
        data = json.loads(spec_path.read_text(encoding="utf-8"))
    else:
        spec_path.parent.mkdir(parents=True, exist_ok=True)
        data = {}
    if not isinstance(data, dict):
        raise SvgAssetError(f"asset registry {spec_path} must be a JSON object")
    assets = data.get("assets")
    if not isinstance(assets, dict):
        assets = {}
        data["assets"] = assets
    base = spec_path.resolve().parent
    normalized = dict(entry)
    for key in ("path", "svg"):
        raw = normalized.get(key)
        if not raw:
            continue
        target = Path(str(raw)).expanduser()
        if not target.is_absolute():
            target = (Path.cwd() / target).resolve()
        try:
            normalized[key] = target.relative_to(base).as_posix()
        except ValueError:
            normalized[key] = str(target)
    assets[asset_id] = normalized
    spec_path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def render_svg_file(
    svg_path: Path, png_path: Path, *, width: int | None = None, height: int | None = None
) -> dict[str, Any]:
    primitives, src_w, src_h, bg, warnings = parse_svg_subset(
        svg_path.read_text(encoding="utf-8")
    )
    out_w, out_h = width or src_w, height or src_h
    if (out_w, out_h) != (src_w, src_h):
        sx, sy = out_w / src_w, out_h / src_h
        for item in primitives:
            for key in ("x", "x1", "x2", "cx", "width", "rx", "font-size", "stroke-width"):
                if key in item and isinstance(item[key], (int, float)):
                    item[key] *= sx
            for key in ("y", "y1", "y2", "cy", "height", "ry"):
                if key in item and isinstance(item[key], (int, float)):
                    item[key] *= sy
            if "points" in item:
                coords = _parse_points(item["points"])
                item["points"] = " ".join(f"{x * sx},{y * sy}" for x, y in coords)
    render_primitives_png(primitives, out_w, out_h, png_path, bg=bg)
    return {
        "ok": True, "svg": str(svg_path), "png": str(png_path),
        "width": out_w, "height": out_h,
        "elements": len(primitives), "warnings": warnings,
        "asset": {
            "path": str(png_path), "svg": str(svg_path),
            "caption": svg_path.stem, "credit": "SVG 矢量绘图", "fit": "contain",
        },
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="cmd", required=True)
    sub.add_parser("presets", help="list diagram kinds and SVG subset limits")

    p_dia = sub.add_parser("diagram", help="generate an SVG diagram and PNG twin")
    p_dia.add_argument("kind", choices=DIAGRAM_KINDS)
    p_dia.add_argument("spec", type=Path, help="JSON spec with title/items")
    p_dia.add_argument("out_dir", type=Path)
    p_dia.add_argument("--name", default="diagram")
    p_dia.add_argument("--theme", default="consulting")
    p_dia.add_argument("--register", type=Path, help="optional deck.json to update assets")
    p_dia.add_argument("--asset-id")

    p_render = sub.add_parser("render", help="render a subset SVG file to PNG")
    p_render.add_argument("svg", type=Path)
    p_render.add_argument("png", type=Path)
    p_render.add_argument("--width", type=int)
    p_render.add_argument("--height", type=int)
    args = parser.parse_args(argv)
    try:
        if args.cmd == "presets":
            result = {
                "ok": True, "kinds": list(DIAGRAM_KINDS),
                "svg_subset": sorted(SUPPORTED_TAGS),
                "transform": "translate(x,y)",
                "note": "渐变/滤镜/剪裁/复杂贝塞尔路径会被明确警告或拒绝； slides 仍为原生 PPTX 形状",
            }
        elif args.cmd == "diagram":
            spec = json.loads(args.spec.read_text(encoding="utf-8"))
            result = write_diagram(
                args.kind, spec, args.out_dir, name=args.name, theme=args.theme,
                register=args.register, asset_id=args.asset_id,
            )
        else:
            result = render_svg_file(args.svg, args.png, width=args.width, height=args.height)
    except (SvgAssetError, OSError, json.JSONDecodeError, ImportError) as exc:
        print(json.dumps({"ok": False, "error": str(exc)}, ensure_ascii=False), file=sys.stderr)
        return 2
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
