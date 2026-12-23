#!/usr/bin/env python3
"""Original PPTX deck builder for motion-ppt (no template required).

The design follows GordenPPTSkill's "Mode C" principles: one dominant color
plus one accent, generous whitespace, clear hierarchy, no decorative clutter,
and editable shapes that motion-ppt can later animate natively.

Content is supplied as a small JSON deck spec. The builder renders a coherent
16:9 design system with six themes and sixteen layouts.
"""
from __future__ import annotations

import json
import math
import os
import re
import time
import unicodedata
from pathlib import Path
from typing import Any, Iterable, Mapping, Sequence

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt


SLIDE_W = 13.333
SLIDE_H = 7.5
MARGIN_X = 0.82
CONTENT_W = SLIDE_W - 2 * MARGIN_X


class OriginalDeckError(ValueError):
    """User-facing original deck spec/rendering error."""


THEMES: dict[str, dict[str, str]] = {
    "consulting": {
        "label": "咨询纸墨 · 深青与朱砂",
        "use": "商务汇报、咨询、复盘",
        "bg": "#F4F0E8",
        "surface": "#FFFFFF",
        "soft": "#E7DFD2",
        "text": "#18262D",
        "muted": "#5B6A71",
        "primary": "#1B4C5C",
        "accent": "#D45D3A",
        "dark_bg": "#10252D",
        "dark_surface": "#183A45",
        "dark_text": "#F8F5EE",
        "dark_muted": "#B8C8CC",
        "on_primary": "#FFFFFF",
        "on_accent": "#FFFFFF",
        "latin": "Arial",
        "cjk": "Microsoft YaHei",
    },
    "editorial": {
        "label": "编辑纸刊 · 墨色、松石与朱砂",
        "use": "产品、技术、设计、年度总结",
        "bg": "#F6F1E8",
        "surface": "#FBF8F1",
        "soft": "#D8D0C2",
        "text": "#16201D",
        "muted": "#66706A",
        "primary": "#17756E",
        "accent": "#CA5038",
        "dark_bg": "#16201D",
        "dark_surface": "#25322E",
        "dark_text": "#F6F1E8",
        "dark_muted": "#C8CAC3",
        "on_primary": "#FFFFFF",
        "on_accent": "#FFFFFF",
        "latin": "Arial",
        "cjk": "Microsoft YaHei",
    },
    "sage": {
        "label": "学术松绿 · 墨绿与陶土",
        "use": "学术、教育、研究、可持续",
        "bg": "#F3F1E8",
        "surface": "#FBFAF6",
        "soft": "#E0E8DE",
        "text": "#1E2B25",
        "muted": "#647168",
        "primary": "#255C4A",
        "accent": "#C56A3B",
        "dark_bg": "#17362E",
        "dark_surface": "#224A3F",
        "dark_text": "#F8F8F2",
        "dark_muted": "#BFD0C7",
        "on_primary": "#FFFFFF",
        "on_accent": "#FFFFFF",
        "latin": "Arial",
        "cjk": "Microsoft YaHei",
    },
    "tech": {
        "label": "深夜信号 · 深空蓝与青色",
        "use": "技术发布、AI、数据、发布会",
        "bg": "#081222",
        "surface": "#11213A",
        "soft": "#1A314F",
        "text": "#F4F8FF",
        "muted": "#9EB0C9",
        "primary": "#55D8FF",
        "accent": "#FFB65C",
        "dark_bg": "#050C17",
        "dark_surface": "#10203A",
        "dark_text": "#F6FAFF",
        "dark_muted": "#A6B8D0",
        "on_primary": "#07111F",
        "on_accent": "#17120A",
        "latin": "Arial",
        "cjk": "Microsoft YaHei",
    },
    "crimson": {
        "label": "典礼红 · 绛红与暖金",
        "use": "正式汇报、党建、典礼",
        "bg": "#FAF5EF",
        "surface": "#FFFFFF",
        "soft": "#F0E3D9",
        "text": "#2B1915",
        "muted": "#74605A",
        "primary": "#8D1A1F",
        "accent": "#C39858",
        "dark_bg": "#4B1014",
        "dark_surface": "#69181D",
        "dark_text": "#FFF8EF",
        "dark_muted": "#E4CEC2",
        "on_primary": "#FFFFFF",
        "on_accent": "#2B1915",
        "latin": "Arial",
        "cjk": "Microsoft YaHei",
    },
    "azure": {
        "label": "晴空蓝白 · 钴蓝与云白",
        "use": "产品介绍、技术方案、发布会",
        "bg": "#FFFFFF",
        "surface": "#F2F7FF",
        "soft": "#D5E3F8",
        "text": "#0B2240",
        "muted": "#566B8C",
        "primary": "#12408F",
        "accent": "#1F6FEB",
        "dark_bg": "#081B3A",
        "dark_surface": "#14386B",
        "dark_text": "#FFFFFF",
        "dark_muted": "#B9CEF0",
        "on_primary": "#FFFFFF",
        "on_accent": "#FFFFFF",
        "latin": "Arial",
        "cjk": "Microsoft YaHei",
    },
}

LAYOUTS = (
    "cover",
    "agenda",
    "section",
    "bullets",
    "cards",
    "two-column",
    "metrics",
    "timeline",
    "comparison",
    "statement",
    "quote",
    "closing",
    "hero-image",
    "image-split",
    "gallery",
    "theme-gallery",
)

IMAGE_LAYOUTS = {"hero-image", "image-split", "gallery"}


# ---------------------------------------------------------------------------
# Low-level drawing helpers
# ---------------------------------------------------------------------------


def _rgb(value: str) -> RGBColor:
    return RGBColor.from_string(value.lstrip("#").upper())


def _set_run(
    run: Any,
    text: str,
    theme: Mapping[str, str],
    *,
    size: float,
    color: str,
    bold: bool = False,
    italic: bool = False,
) -> None:
    run.text = text
    # Latin and East-Asian glyphs get separate faces: PowerPoint resolves
    # a:latin / a:ea per character, so a mixed run renders Latin in the Latin
    # face and CJK in the CJK face instead of forcing one face on everything.
    run.font.name = theme["latin"]
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = _rgb(color)
    rpr = run._r.get_or_add_rPr()
    ea = rpr.find(qn("a:ea"))
    if ea is None:
        ea = rpr.makeelement(qn("a:ea"), {})
        rpr.append(ea)
    ea.set("typeface", theme["cjk"])


def _write_paragraphs(
    text_frame: Any,
    theme: Mapping[str, str],
    paragraphs: Sequence[Mapping[str, Any]],
) -> None:
    text_frame.clear()
    for index, spec in enumerate(paragraphs):
        paragraph = text_frame.paragraphs[0] if index == 0 else text_frame.add_paragraph()
        paragraph.alignment = spec.get("align", PP_ALIGN.LEFT)
        if spec.get("line_spacing"):
            paragraph.line_spacing = spec["line_spacing"]
        if spec.get("space_before") is not None:
            paragraph.space_before = Pt(spec["space_before"])
        if spec.get("space_after") is not None:
            paragraph.space_after = Pt(spec["space_after"])
        runs = spec.get("runs")
        if runs is None:
            runs = [
                {
                    "text": spec.get("text", ""),
                    "size": spec.get("size", 14),
                    "color": spec.get("color", theme["text"]),
                    "bold": spec.get("bold", False),
                    "italic": spec.get("italic", False),
                }
            ]
        for run_spec in runs:
            run = paragraph.add_run()
            _set_run(
                run,
                str(run_spec.get("text", "")),
                theme,
                size=float(run_spec.get("size", spec.get("size", 14))),
                color=str(run_spec.get("color", spec.get("color", theme["text"]))),
                bold=bool(run_spec.get("bold", spec.get("bold", False))),
                italic=bool(run_spec.get("italic", False)),
            )


def _set_background(slide: Any, color: str) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = _rgb(color)


def _prepare_text_frame(
    text_frame: Any,
    *,
    margins: tuple[float, float, float, float] = (0.0, 0.0, 0.0, 0.0),
    vertical_anchor: Any = MSO_ANCHOR.TOP,
) -> None:
    text_frame.word_wrap = True
    text_frame.auto_size = MSO_AUTO_SIZE.NONE
    text_frame.vertical_anchor = vertical_anchor
    text_frame.margin_left = Inches(margins[0])
    text_frame.margin_right = Inches(margins[1])
    text_frame.margin_top = Inches(margins[2])
    text_frame.margin_bottom = Inches(margins[3])


def add_text(
    slide: Any,
    theme: Mapping[str, str],
    text: str,
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    size: float,
    color: str,
    bold: bool = False,
    align: Any = PP_ALIGN.LEFT,
    valign: Any = MSO_ANCHOR.TOP,
    name: str = "Text",
    line_spacing: float = 1.05,
    margins: tuple[float, float, float, float] = (0.0, 0.0, 0.0, 0.0),
) -> Any:
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    shape.name = name
    frame = shape.text_frame
    _prepare_text_frame(frame, margins=margins, vertical_anchor=valign)
    _write_paragraphs(
        frame,
        theme,
        [
            {
                "text": text,
                "size": size,
                "color": color,
                "bold": bold,
                "align": align,
                "line_spacing": line_spacing,
            }
        ],
    )
    return shape


def add_rich_text(
    slide: Any,
    theme: Mapping[str, str],
    paragraphs: Sequence[Mapping[str, Any]],
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    name: str,
    valign: Any = MSO_ANCHOR.TOP,
    margins: tuple[float, float, float, float] = (0.0, 0.0, 0.0, 0.0),
) -> Any:
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    shape.name = name
    frame = shape.text_frame
    _prepare_text_frame(frame, margins=margins, vertical_anchor=valign)
    _write_paragraphs(frame, theme, paragraphs)
    return shape


def add_panel(
    slide: Any,
    theme: Mapping[str, str],
    paragraphs: Sequence[Mapping[str, Any]],
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    fill: str,
    line: str | None,
    name: str,
    text_anchor: Any = MSO_ANCHOR.TOP,
    margins: tuple[float, float, float, float] = (0.26, 0.24, 0.22, 0.18),
    radius: float = 0.055,
) -> Any:
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h)
    )
    shape.name = name
    try:
        shape.adjustments[0] = radius
    except Exception:
        pass
    shape.fill.solid()
    shape.fill.fore_color.rgb = _rgb(fill)
    if line is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = _rgb(line)
        shape.line.width = Pt(0.75)
    try:
        shape.shadow.inherit = False
    except Exception:
        pass
    frame = shape.text_frame
    _prepare_text_frame(
        frame, margins=margins, vertical_anchor=text_anchor
    )
    _write_paragraphs(frame, theme, paragraphs)
    return shape


def add_rect(
    slide: Any,
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    fill: str,
    name: str,
    rounded: bool = False,
    line: str | None = None,
) -> Any:
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(
        shape_type, Inches(x), Inches(y), Inches(w), Inches(h)
    )
    shape.name = name
    if rounded:
        try:
            shape.adjustments[0] = 0.08
        except Exception:
            pass
    shape.fill.solid()
    shape.fill.fore_color.rgb = _rgb(fill)
    if line is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = _rgb(line)
        shape.line.width = Pt(0.75)
    try:
        shape.shadow.inherit = False
    except Exception:
        pass
    return shape


def add_circle(
    slide: Any,
    x: float,
    y: float,
    diameter: float,
    *,
    fill: str | None,
    line: str | None,
    name: str,
    line_width: float = 1.0,
) -> Any:
    shape = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(diameter), Inches(diameter)
    )
    shape.name = name
    if fill is None:
        shape.fill.background()
    else:
        shape.fill.solid()
        shape.fill.fore_color.rgb = _rgb(fill)
    if line is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = _rgb(line)
        shape.line.width = Pt(line_width)
    try:
        shape.shadow.inherit = False
    except Exception:
        pass
    return shape


def add_line(
    slide: Any,
    x1: float,
    y1: float,
    x2: float,
    y2: float,
    *,
    color: str,
    width: float = 1.0,
    name: str = "Decoration Line",
) -> Any:
    connector = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT,
        Inches(x1),
        Inches(y1),
        Inches(x2),
        Inches(y2),
    )
    connector.name = name
    connector.line.color.rgb = _rgb(color)
    connector.line.width = Pt(width)
    return connector


def _set_fill_opacity(shape: Any, opacity: float) -> None:
    """Set solid-fill opacity (0..1) on a shape without external dependencies."""
    opacity = max(0.0, min(1.0, float(opacity)))
    try:
        sp_pr = shape._element.spPr
    except AttributeError:  # pragma: no cover - defensive for exotic shapes
        return
    solid = sp_pr.find(qn("a:solidFill"))
    if solid is None:
        return
    color = solid.find(qn("a:srgbClr"))
    if color is None:
        return
    for child in list(color):
        if child.tag == qn("a:alpha"):
            color.remove(child)
    alpha = color.makeelement(qn("a:alpha"), {"val": str(int(opacity * 100000))})
    color.append(alpha)


def add_picture(
    slide: Any,
    path: Path,
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    name: str,
    fit: str = "cover",
    alt: str = "",
) -> Any:
    """Insert a picture and emulate CSS object-fit without distorting it."""
    if fit not in {"cover", "contain"}:
        raise OriginalDeckError(f"picture fit must be 'cover' or 'contain', got {fit!r}")
    picture = slide.shapes.add_picture(
        str(path), Inches(x), Inches(y), Inches(w), Inches(h)
    )
    picture.name = name
    if alt:
        # Alt text is what screen readers and PDF exporters announce.
        cnv = getattr(getattr(picture._element, "nvPicPr", None), "cNvPr", None)
        if cnv is not None:
            cnv.set("descr", alt)
    try:
        px_width, px_height = picture.image.size
    except Exception:  # pragma: no cover - unusual image containers
        return picture
    if not px_width or not px_height:
        return picture
    image_ratio = px_width / px_height
    box_ratio = w / h
    if fit == "contain":
        if image_ratio > box_ratio:
            target_w = w
            target_h = w / image_ratio
        else:
            target_h = h
            target_w = h * image_ratio
        picture.left = Inches(x + (w - target_w) / 2)
        picture.top = Inches(y + (h - target_h) / 2)
        picture.width = Inches(target_w)
        picture.height = Inches(target_h)
        return picture
    if image_ratio > box_ratio:
        crop = (1 - box_ratio / image_ratio) / 2
        picture.crop_left = crop
        picture.crop_right = crop
    else:
        crop = (1 - image_ratio / box_ratio) / 2
        picture.crop_top = crop
        picture.crop_bottom = crop
    return picture


_EMU_PER_PT = 12700


def _char_width_pt(char: str, size: float) -> float:
    """Rough advance width of one character in points.

    Deliberately conservative: the goal is to catch text that cannot fit its
    box, not to reproduce PowerPoint's exact line breaking.
    """
    code = ord(char)
    if code >= 0x2E80:  # CJK, kana, full-width forms
        return size * 1.0
    if char == " ":
        return size * 0.28
    if char.isdigit():
        return size * 0.56
    if char.isupper():
        return size * 0.67
    if char.islower():
        return size * 0.53
    return size * 0.40


def _frame_required_pt(frame: Any, box_w_emu: int, box_h_emu: int) -> tuple[float, float]:
    """Estimate (needed height, box height) in points for one text frame."""
    avail_w_pt = max(
        1.0,
        (box_w_emu - int(frame.margin_left) - int(frame.margin_right)) / _EMU_PER_PT,
    )
    total = 0.0
    for paragraph in frame.paragraphs:
        runs = list(paragraph.runs)
        sizes = [float(run.font.size.pt) for run in runs if run.font.size is not None]
        size = max(sizes) if sizes else 14.0
        width = 0.0
        for run in runs:
            run_size = float(run.font.size.pt) if run.font.size is not None else size
            width += sum(_char_width_pt(ch, run_size) for ch in (run.text or ""))
        lines = max(1, math.ceil(width / avail_w_pt)) if width else 1
        spacing = paragraph.line_spacing
        # A single line only needs its ink height; extra leading belongs to the
        # line box and is not visible overflow. Wrapped text is where real
        # spill happens, so it keeps the full 1.2 line box.
        base = 1.2 if lines > 1 else 1.0
        if isinstance(spacing, float):
            line_h = size * base * (spacing or 1.0)
        elif spacing is not None:
            line_h = float(spacing.pt)
        else:
            line_h = size * base
        before = (
            float(paragraph.space_before.pt)
            if paragraph.space_before is not None
            else 0.0
        )
        after = (
            float(paragraph.space_after.pt)
            if paragraph.space_after is not None
            else 0.0
        )
        total += lines * line_h + before + after
    total += (int(frame.margin_top) + int(frame.margin_bottom)) / _EMU_PER_PT
    return total, box_h_emu / _EMU_PER_PT


def _fit_warnings(presentation: Any) -> list[dict[str, Any]]:
    """Report text that cannot fit its box and shapes that leave the canvas."""
    slide_w = int(presentation.slide_width)
    slide_h = int(presentation.slide_height)
    warnings: list[dict[str, Any]] = []
    for index, slide in enumerate(presentation.slides, start=1):
        for shape in slide.shapes:
            name = str(shape.name)
            left = int(shape.left)
            top = int(shape.top)
            right = left + int(shape.width)
            bottom = top + int(shape.height)
            if (
                left < -1000
                or top < -1000
                or right > slide_w + 1000
                or bottom > slide_h + 1000
            ):
                warnings.append(
                    {
                        "slide": index,
                        "shape": name,
                        "kind": "canvas-overflow",
                        "detail": (
                            f"box=({left},{top},{right},{bottom}) "
                            f"canvas=({slide_w},{slide_h})"
                        ),
                    }
                )
            if not getattr(shape, "has_text_frame", False):
                continue
            frame = shape.text_frame
            text = str(frame.text or "").strip()
            if not text:
                continue
            needed, box = _frame_required_pt(frame, int(shape.width), int(shape.height))
            if needed > box * 1.02 and needed - box > 2.0:
                warnings.append(
                    {
                        "slide": index,
                        "shape": name,
                        "kind": "text-overflow",
                        "needed_pt": round(needed, 1),
                        "box_pt": round(box, 1),
                        "overflow_pct": round((needed / box - 1) * 100),
                        "text": text[:40],
                    }
                )
    return warnings


def _theme_decor(
    slide: Any,
    theme: Mapping[str, str],
    theme_key: str,
    *,
    region: str = "header",
) -> None:
    """Give each theme a distinct visual signature beyond its palette."""
    if theme_key == "consulting":
        add_rect(
            slide,
            0.46,
            0.50,
            0.05,
            1.02,
            fill=theme["primary"],
            name="Decoration Theme Rail",
        )
        add_rect(
            slide,
            0.46,
            1.62,
            0.24,
            0.05,
            fill=theme["accent"],
            name="Decoration Theme Rail Accent",
        )
    elif theme_key == "sage":
        add_circle(
            slide,
            SLIDE_W - 1.52,
            0.30,
            0.92,
            fill=None,
            line=theme["soft"],
            name="Decoration Theme Ring",
            line_width=1.0,
        )
        add_circle(
            slide,
            SLIDE_W - 1.10,
            0.72,
            0.20,
            fill=theme["accent"],
            line=None,
            name="Decoration Theme Dot",
        )
    elif theme_key == "tech":
        for row in range(2):
            for column in range(6):
                add_circle(
                    slide,
                    10.36 + column * 0.34,
                    0.40 + row * 0.34,
                    0.045,
                    fill=theme["soft"],
                    line=None,
                    name=f"Decoration Theme Grid {row + 1}-{column + 1}",
                )
    elif theme_key == "crimson":
        add_line(
            slide,
            MARGIN_X,
            0.40,
            SLIDE_W - MARGIN_X,
            0.40,
            color=theme["accent"],
            width=1.2,
            name="Decoration Theme Top Rule",
        )
        add_line(
            slide,
            MARGIN_X,
            0.46,
            SLIDE_W - MARGIN_X,
            0.46,
            color=theme["soft"],
            width=0.6,
            name="Decoration Theme Top Rule 2",
        )
    elif theme_key == "azure":
        add_rect(
            slide,
            SLIDE_W - 0.53,
            0.50,
            0.14,
            0.14,
            fill=theme["accent"],
            name="Decoration Theme Mark",
        )
        add_line(
            slide,
            SLIDE_W - 0.46,
            0.78,
            SLIDE_W - 0.46,
            1.52,
            color=theme["primary"],
            width=1.2,
            name="Decoration Theme Rail",
        )
    if region == "cover" and theme_key == "tech":
        add_line(
            slide,
            1.10,
            4.26,
            8.10,
            4.26,
            color=theme["primary"],
            width=1.4,
            name="Decoration Cover Signal",
        )


# ---------------------------------------------------------------------------
# Shared slide components
# ---------------------------------------------------------------------------


def _is_dark_theme(theme_key: str) -> bool:
    return theme_key == "tech"


def _header(
    slide: Any,
    theme: Mapping[str, str],
    theme_key: str,
    data: Mapping[str, Any],
) -> float:
    _theme_decor(slide, theme, theme_key, region="header")
    text_color = theme["text"]
    muted = theme["muted"]
    kicker = str(data.get("kicker") or "").strip()
    title = str(data.get("title") or "").strip()
    subtitle = str(data.get("subtitle") or "").strip()
    if not title:
        raise OriginalDeckError(
            f"layout {data.get('layout')!r} requires a non-empty title"
        )
    if kicker:
        add_text(
            slide,
            theme,
            kicker,
            MARGIN_X,
            0.52,
            CONTENT_W,
            0.28,
            size=10.5,
            color=theme["accent"],
            bold=True,
            name="Kicker",
        )
    title_size = 34 if len(title) <= 22 else (31 if len(title) <= 34 else 27)
    add_text(
        slide,
        theme,
        title,
        MARGIN_X,
        0.72,
        CONTENT_W,
        0.68,
        size=title_size,
        color=text_color,
        bold=True,
        name="Title",
        line_spacing=1.0,
        valign=MSO_ANCHOR.TOP,
    )
    add_line(
        slide,
        MARGIN_X,
        1.46,
        SLIDE_W - MARGIN_X,
        1.46,
        color=theme["soft"],
        width=0.75,
        name="Decoration Title Rule",
    )
    add_rect(
        slide,
        MARGIN_X,
        1.435,
        0.52,
        0.045,
        fill=theme["accent"],
        name="Decoration Title Accent",
    )
    if subtitle:
        add_text(
            slide,
            theme,
            subtitle,
            MARGIN_X,
            1.60,
            CONTENT_W,
            0.34,
            size=12.0,
            color=muted,
            name="Subtitle",
            valign=MSO_ANCHOR.TOP,
        )
        return 2.08
    return 1.84


def _footer(
    slide: Any,
    theme: Mapping[str, str],
    theme_key: str,
    deck_title: str,
    page_number: int,
    total: int,
    *,
    dark: bool,
) -> None:
    line_color = theme["dark_surface"] if dark else theme["soft"]
    text_color = theme["dark_muted"] if dark else theme["muted"]
    add_line(
        slide,
        MARGIN_X,
        7.08,
        SLIDE_W - MARGIN_X,
        7.08,
        color=line_color,
        width=0.75,
        name="Chrome Footer Rule",
    )
    add_text(
        slide,
        theme,
        deck_title[:48],
        MARGIN_X,
        7.16,
        8.8,
        0.22,
        size=8.5,
        color=text_color,
        name="Chrome Footer Label",
        valign=MSO_ANCHOR.MIDDLE,
    )
    add_text(
        slide,
        theme,
        f"{page_number:02d} / {total:02d}",
        SLIDE_W - MARGIN_X - 1.2,
        7.16,
        1.2,
        0.22,
        size=8.5,
        color=text_color,
        align=PP_ALIGN.RIGHT,
        name="Chrome Footer Page",
        valign=MSO_ANCHOR.MIDDLE,
    )


def _hero_slide(
    slide: Any,
    theme: Mapping[str, str],
    theme_key: str,
    data: Mapping[str, Any],
    *,
    closing: bool = False,
) -> None:
    background = theme["dark_bg"] if closing else theme["bg"]
    main_color = theme["dark_text"] if closing else theme["text"]
    secondary_color = theme["dark_muted"] if closing else theme["muted"]
    rule_color = theme["dark_surface"] if closing else theme["soft"]
    _set_background(slide, background)
    _theme_decor(slide, theme, theme_key, region="cover")
    kicker = str(
        data.get("kicker")
        or ("THANK YOU" if closing else "PRESENTATION")
    )
    title = str(
        data.get("title") or ("感谢聆听" if closing else "在此填写标题")
    )
    subtitle = str(data.get("subtitle") or "")
    meta = str(data.get("meta") or "")
    motif = str(data.get("motif") or ("END" if closing else "DECK")).upper()

    add_rect(
        slide,
        MARGIN_X,
        1.02,
        0.07,
        2.78,
        fill=theme["accent"],
        name="Decoration Accent Bar",
    )
    add_text(
        slide,
        theme,
        kicker.upper(),
        1.14,
        1.02,
        7.9,
        0.32,
        size=11.0,
        color=theme["accent"],
        bold=True,
        name="Kicker",
    )
    title_size = 52 if len(title) <= 11 else (
        44 if len(title) <= 16 else (36 if len(title) <= 22 else 31)
    )
    add_text(
        slide,
        theme,
        title,
        1.10,
        1.40,
        8.15,
        1.9,
        size=title_size,
        color=main_color,
        bold=True,
        name="Title",
        line_spacing=1.02,
        valign=MSO_ANCHOR.TOP,
    )
    if subtitle:
        add_text(
            slide,
            theme,
            subtitle,
            1.14,
            3.52,
            7.25,
            1.15,
            size=17.5,
            color=secondary_color,
            name="Subtitle",
            line_spacing=1.18,
        )
    if meta:
        add_text(
            slide,
            theme,
            meta,
            1.14,
            6.28,
            7.3,
            0.42,
            size=10.5,
            color=secondary_color,
            name="Meta",
            valign=MSO_ANCHOR.MIDDLE,
        )

    # Type-led motif: a large word and one hairline replace the old filled side card.
    add_text(
        slide,
        theme,
        motif,
        SLIDE_W - 3.58,
        1.46,
        2.74,
        1.58,
        size=56 if len(motif) <= 5 else 38,
        color=theme["accent"],
        bold=True,
        align=PP_ALIGN.RIGHT,
        name="Chrome Motif",
        valign=MSO_ANCHOR.BOTTOM,
    )
    add_line(
        slide,
        SLIDE_W - 3.58,
        3.24,
        SLIDE_W - MARGIN_X,
        3.24,
        color=rule_color,
        width=1.0,
        name="Chrome Motif Rule",
    )


# ---------------------------------------------------------------------------
# Layout renderers
# ---------------------------------------------------------------------------


def _render_agenda(
    slide: Any,
    theme: Mapping[str, str],
    theme_key: str,
    data: Mapping[str, Any],
) -> None:
    top = _header(slide, theme, theme_key, data)
    items = data.get("items") or []
    if not isinstance(items, list) or not 1 <= len(items) <= 8:
        raise OriginalDeckError("agenda items must contain 1..8 entries")
    rows = (len(items) + 1) // 2
    gap_x = 0.48
    gap_y = 0.16
    col_w = (CONTENT_W - gap_x) / 2
    avail = 6.68 - top
    row_h = min(1.55, (avail - gap_y * (rows - 1)) / rows)
    total_h = rows * row_h + gap_y * (rows - 1)
    start_y = top + max(0.0, (avail - total_h) * 0.42)
    for index, item in enumerate(items):
        if not isinstance(item, Mapping):
            item = {"title": str(item)}
        row = index // 2
        col = index % 2
        x = MARGIN_X + col * (col_w + gap_x)
        y = start_y + row * (row_h + gap_y)
        title = str(item.get("title") or "")
        subtitle = str(item.get("subtitle") or item.get("text") or "")
        number = str(item.get("number") or f"{index + 1:02d}")
        paragraphs: list[dict[str, Any]] = [
            {
                "runs": [
                    {
                        "text": number,
                        "size": 11.5,
                        "color": theme["accent"],
                        "bold": True,
                    },
                    {
                        "text": "    " + title,
                        "size": 20 if rows <= 2 else 17.5,
                        "color": theme["text"],
                        "bold": True,
                    },
                ],
                "line_spacing": 1.0,
            }
        ]
        if subtitle:
            paragraphs.append(
                {
                    "text": subtitle,
                    "size": 12 if rows <= 2 else 11,
                    "color": theme["muted"],
                    "space_before": 6,
                    "line_spacing": 1.08,
                }
            )
        add_rich_text(
            slide,
            theme,
            paragraphs,
            x,
            y + 0.08,
            col_w - 0.2,
            row_h - 0.22,
            name=f"Agenda Item {index + 1}",
            valign=MSO_ANCHOR.MIDDLE,
        )
        add_line(
            slide,
            x,
            y + row_h - 0.05,
            x + col_w - 0.18,
            y + row_h - 0.05,
            color=theme["soft"],
            width=0.75,
            name=f"Decoration Agenda Rule {index + 1}",
        )


def _render_section(
    slide: Any,
    theme: Mapping[str, str],
    data: Mapping[str, Any],
) -> None:
    _set_background(slide, theme["dark_bg"])
    number = str(data.get("number") or "01")
    title = str(data.get("title") or "")
    subtitle = str(data.get("subtitle") or "")
    if not title:
        raise OriginalDeckError("section layout requires title")
    add_text(
        slide,
        theme,
        number,
        MARGIN_X,
        1.8,
        2.4,
        1.45,
        size=86 if len(number) <= 2 else 54,
        color=theme["accent"],
        bold=True,
        name="Section Number",
        valign=MSO_ANCHOR.MIDDLE,
    )
    add_rect(
        slide,
        3.22,
        1.72,
        0.045,
        2.62,
        fill=theme["dark_surface"],
        name="Decoration Section Divider",
    )
    title_size = 38 if len(title) <= 18 else (32 if len(title) <= 28 else 27)
    add_text(
        slide,
        theme,
        title,
        3.52,
        1.7,
        8.2,
        1.55,
        size=title_size,
        color=theme["dark_text"],
        bold=True,
        name="Title",
        valign=MSO_ANCHOR.MIDDLE,
        line_spacing=1.0,
    )
    if subtitle:
        add_text(
            slide,
            theme,
            subtitle,
            3.55,
            3.35,
            7.4,
            0.95,
            size=15.5,
            color=theme["dark_muted"],
            name="Subtitle",
            line_spacing=1.15,
        )


def _render_bullets(
    slide: Any,
    theme: Mapping[str, str],
    theme_key: str,
    data: Mapping[str, Any],
) -> None:
    top = _header(slide, theme, theme_key, data)
    items = data.get("items") or data.get("bullets") or []
    if not isinstance(items, list) or not 1 <= len(items) <= 6:
        raise OriginalDeckError("bullets/items must contain 1..6 entries")
    gap = 0.08
    row_h = min(1.18, (6.66 - top - gap * (len(items) - 1)) / len(items))
    total_h = len(items) * row_h + gap * (len(items) - 1)
    start_y = top + max(0.0, (6.66 - top - total_h) * 0.34)
    for index, item in enumerate(items):
        if not isinstance(item, Mapping):
            item = {"title": str(item)}
        title = str(item.get("title") or "")
        body = str(item.get("text") or item.get("body") or "")
        if not title and body:
            title, body = body, ""
        y = start_y + index * (row_h + gap)
        paragraphs: list[dict[str, Any]] = [
            {
                "runs": [
                    {
                        "text": f"{index + 1:02d}",
                        "size": 11.5,
                        "color": theme["accent"],
                        "bold": True,
                    },
                    {
                        "text": "   " + title,
                        "size": 22 if len(items) <= 3 else 18.5,
                        "color": theme["text"],
                        "bold": True,
                    },
                ],
                "line_spacing": 1.0,
            }
        ]
        if body:
            paragraphs.append(
                {
                    "text": body,
                    "size": 14.0 if len(items) <= 3 else 12.2,
                    "color": theme["muted"],
                    "space_before": 8 if len(items) <= 3 else 4,
                    "line_spacing": 1.12,
                }
            )
        add_rich_text(
            slide,
            theme,
            paragraphs,
            MARGIN_X,
            y + 0.06,
            CONTENT_W,
            row_h - 0.16,
            name=f"Point {index + 1}",
            valign=MSO_ANCHOR.MIDDLE,
        )
        add_line(
            slide,
            MARGIN_X,
            y + row_h - 0.04,
            SLIDE_W - MARGIN_X,
            y + row_h - 0.04,
            color=theme["soft"],
            width=0.75,
            name=f"Decoration Point Rule {index + 1}",
        )


def _render_cards(
    slide: Any,
    theme: Mapping[str, str],
    theme_key: str,
    data: Mapping[str, Any],
) -> None:
    top = _header(slide, theme, theme_key, data)
    cards = data.get("cards") or []
    if not isinstance(cards, list) or not 1 <= len(cards) <= 6:
        raise OriginalDeckError("cards must contain 1..6 entries")
    cols = len(cards) if len(cards) <= 4 else 3
    rows = (len(cards) + cols - 1) // cols
    gap_x = 0.34 if cols <= 3 else 0.28
    gap_y = 0.56 if rows > 1 else 0.0
    avail = 6.66 - top
    card_w = (CONTENT_W - gap_x * (cols - 1)) / cols
    card_h = (avail - gap_y * (rows - 1)) / rows
    for index, card in enumerate(cards):
        if not isinstance(card, Mapping):
            card = {"title": str(card)}
        x = MARGIN_X + (index % cols) * (card_w + gap_x)
        y = top + (index // cols) * (card_h + gap_y)
        highlight = index == 0
        number_color = theme["accent"] if highlight else theme["primary"]
        number = str(card.get("number") or card.get("tag") or f"{index + 1:02d}")
        title = str(card.get("title") or "")
        body = str(card.get("text") or card.get("body") or "")
        if not title:
            raise OriginalDeckError(f"cards[{index}] requires title")
        number_size = 36 if rows == 1 and cols <= 3 else (31 if rows == 1 else 22)
        title_size = 23 if cols <= 3 else 20
        if rows > 1:
            title_size = 17.5
        body_size = 14 if cols <= 3 else 12.4
        if rows > 1:
            body_size = 11.5
        paragraphs: list[dict[str, Any]] = [
            {
                "text": number,
                "size": number_size,
                "color": number_color,
                "bold": True,
                "line_spacing": 0.9,
            },
            {
                "text": title,
                "size": title_size,
                "color": theme["text"],
                "bold": True,
                "space_before": 14 if rows == 1 else 7,
                "line_spacing": 1.0,
            },
        ]
        if body:
            paragraphs.append(
                {
                    "text": body,
                    "size": body_size,
                    "color": theme["muted"],
                    "space_before": 12 if rows == 1 else 6,
                    "line_spacing": 1.16,
                }
            )
        add_rect(
            slide,
            x,
            y,
            card_w - 0.12,
            0.055 if highlight else 0.032,
            fill=theme["accent"] if highlight else theme["primary"],
            name=f"Decoration Card Rule {index + 1}",
        )
        add_rich_text(
            slide,
            theme,
            paragraphs,
            x,
            y + 0.22,
            card_w,
            card_h - 0.22,
            name=f"Card {index + 1}",
        )


def _normalise_side(value: Any, fallback_title: str = "") -> tuple[str, list[str]]:
    if value is None:
        return fallback_title, []
    if isinstance(value, list):
        return fallback_title, [str(item) for item in value]
    if not isinstance(value, Mapping):
        return fallback_title, [str(value)]
    heading = str(value.get("heading") or value.get("title") or fallback_title)
    items = value.get("items") or value.get("bullets") or value.get("text") or []
    if isinstance(items, str):
        items = [items]
    return heading, [str(item) for item in items]


def _side_paragraphs(
    theme: Mapping[str, str],
    heading: str,
    items: Sequence[str],
    *,
    title_color: str,
    body_color: str,
    dash_color: str,
) -> list[dict[str, Any]]:
    paragraphs: list[dict[str, Any]] = []
    if heading:
        paragraphs.append(
            {
                "text": heading,
                "size": 25,
                "color": title_color,
                "bold": True,
                "space_after": 12,
                "line_spacing": 1.04,
            }
        )
    for index, item in enumerate(items):
        paragraphs.append(
            {
                "runs": [
                    {
                        "text": f"{index + 1:02d}  ",
                        "size": 11.5,
                        "color": dash_color,
                        "bold": True,
                    },
                    {
                        "text": item,
                        "size": 14.5,
                        "color": body_color,
                    },
                ],
                "space_before": 12 if index else 2,
                "line_spacing": 1.16,
            }
        )
    return paragraphs


def _render_two_column(
    slide: Any,
    theme: Mapping[str, str],
    theme_key: str,
    data: Mapping[str, Any],
    *,
    comparison: bool = False,
) -> None:
    top = _header(slide, theme, theme_key, data)
    left = data.get("left")
    right = data.get("right")
    left_heading, left_items = _normalise_side(
        left, str(data.get("left_title") or "方案 A")
    )
    right_heading, right_items = _normalise_side(
        right, str(data.get("right_title") or "方案 B")
    )
    if not left_items and not right_items:
        raise OriginalDeckError("two-column/comparison requires left or right items")
    if len(left_items) > 5 or len(right_items) > 5:
        raise OriginalDeckError("two-column/comparison sides support at most 5 items")
    gap = 0.58
    panel_w = (CONTENT_W - gap) / 2
    panel_h = 6.68 - top
    pairs = (
        (
            left_heading,
            left_items,
            MARGIN_X,
            theme["primary"],
            theme["accent"],
        ),
        (
            right_heading,
            right_items,
            MARGIN_X + panel_w + gap,
            theme["accent"] if comparison else theme["primary"],
            theme["accent"],
        ),
    )
    for side_index, (heading, items, x, title_color, marker_color) in enumerate(pairs):
        add_rect(
            slide,
            x,
            top,
            panel_w - 0.10,
            0.055,
            fill=title_color,
            name=f"Decoration Column Rule {side_index + 1}",
        )
        add_rich_text(
            slide,
            theme,
            _side_paragraphs(
                theme,
                heading,
                items,
                title_color=title_color,
                body_color=theme["text"],
                dash_color=marker_color,
            ),
            x,
            top + 0.22,
            panel_w - 0.08,
            panel_h - 0.22,
            name=f"Column {side_index + 1}",
        )
    if comparison:
        center_x = MARGIN_X + panel_w + gap / 2
        add_line(
            slide,
            center_x,
            top + 0.10,
            center_x,
            top + panel_h - 0.10,
            color=theme["soft"],
            width=0.75,
            name="Decoration Comparison Divider",
        )
        add_text(
            slide,
            theme,
            "VS",
            center_x - 0.22,
            top + 0.08,
            0.44,
            0.28,
            size=9.5,
            color=theme["accent"],
            bold=True,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE,
            name="Decoration VS Label",
        )


def _render_metrics(
    slide: Any,
    theme: Mapping[str, str],
    theme_key: str,
    data: Mapping[str, Any],
) -> None:
    top = _header(slide, theme, theme_key, data)
    metrics = data.get("metrics") or []
    if not isinstance(metrics, list) or not 2 <= len(metrics) <= 4:
        raise OriginalDeckError("metrics must contain 2..4 entries")
    gap = 0.48
    panel_w = (CONTENT_W - gap * (len(metrics) - 1)) / len(metrics)
    takeaway = str(data.get("takeaway") or "")
    panel_h = 2.55 if takeaway else 6.68 - top
    for index, metric in enumerate(metrics):
        if not isinstance(metric, Mapping):
            metric = {"value": str(metric)}
        value = str(metric.get("value") or "")
        label = str(metric.get("label") or "")
        note = str(metric.get("note") or metric.get("text") or "")
        if not value or not label:
            raise OriginalDeckError(f"metrics[{index}] requires value and label")
        value_size = 54 if len(value) <= 5 else (44 if len(value) <= 8 else 34)
        paragraphs: list[dict[str, Any]] = [
            {
                "text": value,
                "size": value_size,
                "color": theme["accent"] if index == 0 else theme["primary"],
                "bold": True,
                "line_spacing": 0.88,
            },
            {
                "text": label,
                "size": 15.5,
                "color": theme["text"],
                "bold": True,
                "space_before": 12,
            },
        ]
        if note:
            paragraphs.append(
                {
                    "text": note,
                    "size": 12.2,
                    "color": theme["muted"],
                    "space_before": 8,
                    "line_spacing": 1.12,
                }
            )
        x = MARGIN_X + index * (panel_w + gap)
        add_rect(
            slide,
            x,
            top,
            panel_w - 0.12,
            0.055 if index == 0 else 0.032,
            fill=theme["accent"] if index == 0 else theme["primary"],
            name=f"Decoration Metric Rule {index + 1}",
        )
        add_rich_text(
            slide,
            theme,
            paragraphs,
            x,
            top + 0.22,
            panel_w,
            panel_h - 0.22,
            name=f"Metric {index + 1}",
        )
    if takeaway:
        take_y = top + panel_h + 0.26
        add_line(
            slide,
            MARGIN_X,
            take_y,
            SLIDE_W - MARGIN_X,
            take_y,
            color=theme["text"],
            width=1.25,
            name="Decoration Takeaway Rule",
        )
        add_text(
            slide,
            theme,
            takeaway,
            MARGIN_X,
            take_y + 0.22,
            CONTENT_W,
            0.82,
            size=19,
            color=theme["text"],
            bold=True,
            name="Takeaway",
            line_spacing=1.12,
        )


def _render_timeline(
    slide: Any,
    theme: Mapping[str, str],
    theme_key: str,
    data: Mapping[str, Any],
) -> None:
    top = _header(slide, theme, theme_key, data)
    steps = data.get("steps") or []
    if not isinstance(steps, list) or not 3 <= len(steps) <= 5:
        raise OriginalDeckError("timeline steps must contain 3..5 entries")
    gap = 0.22
    step_w = (CONTENT_W - gap * (len(steps) - 1)) / len(steps)
    line_y = top + 0.48
    first_center = MARGIN_X + step_w / 2
    last_center = MARGIN_X + (len(steps) - 1) * (step_w + gap) + step_w / 2
    add_line(
        slide,
        first_center,
        line_y,
        last_center,
        line_y,
        color=theme["soft"],
        width=2.0,
        name="Decoration Timeline Axis",
    )
    card_y = line_y + 0.48
    card_h = 6.68 - card_y
    for index, step in enumerate(steps):
        if not isinstance(step, Mapping):
            step = {"title": str(step)}
        label = str(step.get("label") or step.get("period") or f"{index + 1:02d}")
        title = str(step.get("title") or "")
        body = str(step.get("text") or step.get("body") or "")
        if not title:
            raise OriginalDeckError(f"timeline steps[{index}] requires title")
        x = MARGIN_X + index * (step_w + gap)
        center_x = x + step_w / 2
        add_circle(
            slide,
            center_x - 0.16,
            line_y - 0.16,
            0.32,
            fill=theme["accent"],
            line=theme["bg"],
            name=f"Decoration Timeline Node {index + 1}",
            line_width=2.0,
        )
        add_circle(
            slide,
            center_x - 0.055,
            line_y - 0.055,
            0.11,
            fill=theme["bg"],
            line=None,
            name=f"Decoration Timeline Dot {index + 1}",
        )
        paragraphs: list[dict[str, Any]] = [
            {
                "text": label,
                "size": 12,
                "color": theme["accent"],
                "bold": True,
            },
            {
                "text": title,
                "size": 21 if len(steps) <= 4 else 17.5,
                "color": theme["text"],
                "bold": True,
                "space_before": 12,
                "line_spacing": 1.04,
            },
        ]
        if body:
            paragraphs.append(
                {
                    "text": body,
                    "size": 13.4 if len(steps) <= 4 else 11.4,
                    "color": theme["muted"],
                    "space_before": 12,
                    "line_spacing": 1.16,
                }
            )
        add_rich_text(
            slide,
            theme,
            paragraphs,
            x,
            card_y + 0.10,
            step_w,
            card_h - 0.10,
            name=f"Timeline Step {index + 1}",
        )


def _render_statement(
    slide: Any,
    theme: Mapping[str, str],
    theme_key: str,
    data: Mapping[str, Any],
) -> None:
    kicker = str(data.get("kicker") or "").strip()
    title = str(data.get("title") or "").strip()
    body = str(data.get("body") or data.get("subtitle") or "").strip()
    if not title:
        raise OriginalDeckError("statement layout requires title")
    if kicker:
        add_text(
            slide,
            theme,
            kicker,
            MARGIN_X,
            0.84,
            CONTENT_W,
            0.3,
            size=10.5,
            color=theme["accent"],
            bold=True,
            name="Kicker",
        )
    title_size = 46 if len(title) <= 24 else (38 if len(title) <= 42 else 31)
    add_text(
        slide,
        theme,
        title,
        MARGIN_X,
        1.28,
        11.2,
        2.45,
        size=title_size,
        color=theme["text"],
        bold=True,
        name="Title",
        line_spacing=1.02,
        valign=MSO_ANCHOR.MIDDLE,
    )
    add_rect(
        slide,
        MARGIN_X,
        3.78,
        0.72,
        0.06,
        fill=theme["accent"],
        name="Decoration Statement Rule",
    )
    if body:
        add_text(
            slide,
            theme,
            body,
            MARGIN_X,
            4.08,
            9.7,
            1.05,
            size=17.5,
            color=theme["muted"],
            name="Body",
            line_spacing=1.18,
        )
    accents = data.get("accents") or data.get("points") or []
    if isinstance(accents, list) and 1 <= len(accents) <= 3:
        gap = 0.32
        box_w = (CONTENT_W - gap * (len(accents) - 1)) / len(accents)
        y = 5.44
        for index, accent in enumerate(accents):
            if not isinstance(accent, Mapping):
                accent = {"label": str(accent)}
            label = str(accent.get("label") or accent.get("title") or "")
            note = str(accent.get("text") or accent.get("note") or "")
            x = MARGIN_X + index * (box_w + gap)
            add_rect(
                slide,
                x,
                y,
                0.32,
                0.045,
                fill=theme["accent"] if index == 0 else theme["primary"],
                name=f"Decoration Point Rule {index + 1}",
            )
            paragraphs: list[dict[str, Any]] = [
                {
                    "text": label,
                    "size": 15.5,
                    "color": theme["text"],
                    "bold": True,
                }
            ]
            if note:
                paragraphs.append(
                    {
                        "text": note,
                        "size": 12.0,
                        "color": theme["muted"],
                        "space_before": 4,
                    }
                )
            add_rich_text(
                slide,
                theme,
                paragraphs,
                x,
                y + 0.16,
                box_w,
                0.96,
                name=f"Point {index + 1}",
            )


def _render_quote(
    slide: Any,
    theme: Mapping[str, str],
    theme_key: str,
    data: Mapping[str, Any],
) -> None:
    _set_background(slide, theme["dark_bg"])
    kicker = str(data.get("kicker") or "PERSPECTIVE")
    quote = str(data.get("quote") or data.get("title") or "")
    attribution = str(data.get("attribution") or data.get("subtitle") or "")
    if not quote:
        raise OriginalDeckError("quote layout requires quote text")
    add_text(
        slide,
        theme,
        kicker,
        MARGIN_X,
        0.78,
        8.0,
        0.3,
        size=10.5,
        color=theme["accent"],
        bold=True,
        name="Kicker",
    )
    add_text(
        slide,
        theme,
        "“",
        MARGIN_X - 0.03,
        1.02,
        1.2,
        1.25,
        size=86,
        color=theme["accent"],
        bold=True,
        name="Decoration Quote Mark",
    )
    quote_size = 36 if len(quote) <= 38 else (30 if len(quote) <= 72 else 25)
    add_text(
        slide,
        theme,
        quote,
        1.28,
        2.0,
        10.65,
        2.75,
        size=quote_size,
        color=theme["dark_text"],
        bold=True,
        name="Quote",
        line_spacing=1.12,
        valign=MSO_ANCHOR.MIDDLE,
    )
    if attribution:
        add_text(
            slide,
            theme,
            "— " + attribution,
            1.3,
            5.08,
            9.3,
            0.55,
            size=13.5,
            color=theme["dark_muted"],
            name="Attribution",
        )


def _render_closing(
    slide: Any,
    theme: Mapping[str, str],
    theme_key: str,
    data: Mapping[str, Any],
) -> None:
    _hero_slide(slide, theme, theme_key, data, closing=True)


def _render_cover(
    slide: Any,
    theme: Mapping[str, str],
    theme_key: str,
    data: Mapping[str, Any],
) -> None:
    _hero_slide(slide, theme, theme_key, data)


def _asset_entry(spec: Mapping[str, Any], ref: Any) -> dict[str, Any]:
    """Resolve an asset reference (id, path, or inline object) to metadata."""
    assets = spec.get("assets") or {}
    entry: dict[str, Any] = {}
    asset_id: str | None = None
    if isinstance(ref, Mapping):
        entry = dict(ref)
        asset_id = str(ref.get("asset") or ref.get("id") or "") or None
    elif ref is not None:
        asset_id = str(ref)
    if asset_id and isinstance(assets, Mapping) and asset_id in assets:
        merged = dict(assets[asset_id])
        merged.update({k: v for k, v in entry.items() if v not in (None, "")})
        entry = merged
        entry.setdefault("id", asset_id)
    elif asset_id and not entry.get("path"):
        entry["path"] = asset_id
    return entry


def _resolve_asset(
    spec: Mapping[str, Any], ref: Any, base_dir: Path
) -> tuple[Path, dict[str, Any]]:
    entry = _asset_entry(spec, ref)
    raw_path = entry.get("path")
    if not raw_path:
        raise OriginalDeckError(f"image reference {ref!r} has no path")
    path = Path(str(raw_path)).expanduser()
    if not path.is_absolute():
        path = (base_dir / path).resolve()
    if not path.is_file():
        raise OriginalDeckError(f"image file not found: {path}")
    return path, entry


def _is_pending_asset(entry: Mapping[str, Any]) -> bool:
    return str(entry.get("status") or "").lower() == "pending" or entry.get("pending") is True


def _add_asset_media(
    slide: Any,
    theme: Mapping[str, str],
    spec: Mapping[str, Any],
    ref: Any,
    base_dir: Path,
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    name: str,
    fit: str,
    alt: str,
    pending_sink: list[str] | None = None,
) -> dict[str, Any]:
    """Insert a real picture, or an honest editable placeholder for pending assets."""
    entry = _asset_entry(spec, ref)
    raw_path = entry.get("path")
    candidate = Path(str(raw_path)).expanduser() if raw_path else None
    resolved = None
    if candidate is not None:
        resolved = candidate if candidate.is_absolute() else (base_dir / candidate).resolve()
    if _is_pending_asset(entry) and (resolved is None or not resolved.is_file()):
        if pending_sink is not None:
            pending_sink.append(str(entry.get("caption") or alt or name))
        add_rect(
            slide, x, y, w, h,
            fill=theme["soft"], name=f"{name} Placeholder",
            line=theme["muted"],
        )
        label = str(entry.get("caption") or alt or "待补配图")
        add_text(
            slide, theme, f"待补配图：{label}",
            x + 0.16, y + h / 2 - 0.28, w - 0.32, 0.56,
            size=13, color=theme["muted"], name=f"{name} Placeholder Text",
            valign=MSO_ANCHOR.MIDDLE,
        )
        return entry
    if resolved is None or not resolved.is_file():
        raise OriginalDeckError(f"image file not found: {resolved or ref!r}")
    add_picture(slide, resolved, x, y, w, h, name=name, fit=fit, alt=alt)
    return entry


def _media_caption(entry: Mapping[str, Any], data: Mapping[str, Any]) -> str:
    caption = str(data.get("caption") or entry.get("caption") or "").strip()
    credit = str(data.get("credit") or entry.get("credit") or "").strip()
    return " · ".join(part for part in (caption, credit) if part)


def _render_hero_image(
    slide: Any,
    theme: Mapping[str, str],
    theme_key: str,
    data: Mapping[str, Any],
    ctx: Mapping[str, Any],
) -> None:
    entry = _asset_entry(ctx["spec"], data.get("image"))
    entry = _add_asset_media(
        slide, theme, ctx["spec"], data.get("image"), ctx["base_dir"],
        0.0, 0.0, SLIDE_W, SLIDE_H,
        name="Media Hero",
        fit=str(data.get("fit") or entry.get("fit") or "cover"),
        alt=str(entry.get("alt") or _media_caption(entry, data) or data.get("title") or ""),
        pending_sink=ctx.get("pending_assets"),
    )
    overlay = add_rect(
        slide,
        0.0,
        0.0,
        SLIDE_W,
        SLIDE_H,
        fill="#07111F",
        name="Media Hero Overlay",
    )
    _set_fill_opacity(overlay, float(data.get("overlay_opacity", 0.58)))

    kicker = str(data.get("kicker") or "PRESENTATION").upper()
    title = str(data.get("title") or "")
    subtitle = str(data.get("subtitle") or "")
    meta = str(data.get("meta") or "")
    motif = str(data.get("motif") or "").upper()
    if not title:
        raise OriginalDeckError("hero-image layout requires title")
    text_color = "#F6FAFF"
    muted_color = "#C8D4E6"
    add_text(
        slide,
        theme,
        kicker,
        1.05,
        1.16,
        7.9,
        0.32,
        size=11.0,
        color=theme["accent"],
        bold=True,
        name="Kicker",
    )
    title_size = 50 if len(title) <= 11 else (42 if len(title) <= 18 else 34)
    add_text(
        slide,
        theme,
        title,
        1.02,
        1.60,
        8.35,
        1.95,
        size=title_size,
        color=text_color,
        bold=True,
        name="Title",
        line_spacing=1.02,
    )
    if subtitle:
        add_text(
            slide,
            theme,
            subtitle,
            1.05,
            3.78,
            7.35,
            1.05,
            size=17.0,
            color=muted_color,
            name="Subtitle",
            line_spacing=1.18,
        )
    if meta:
        add_text(
            slide,
            theme,
            meta,
            1.05,
            6.26,
            7.3,
            0.42,
            size=10.5,
            color=muted_color,
            name="Meta",
            valign=MSO_ANCHOR.MIDDLE,
        )
    if motif:
        add_text(
            slide,
            theme,
            motif,
            SLIDE_W - 3.72,
            1.42,
            2.86,
            1.5,
            size=54 if len(motif) <= 5 else 36,
            color=theme["accent"],
            bold=True,
            align=PP_ALIGN.RIGHT,
            name="Chrome Motif",
            valign=MSO_ANCHOR.BOTTOM,
        )
    caption = _media_caption(entry, data)
    if caption:
        add_text(
            slide,
            theme,
            caption,
            8.15,
            6.92,
            4.35,
            0.28,
            size=8.0,
            color=muted_color,
            align=PP_ALIGN.RIGHT,
            name="Media Caption",
        )


def _render_image_split(
    slide: Any,
    theme: Mapping[str, str],
    theme_key: str,
    data: Mapping[str, Any],
    ctx: Mapping[str, Any],
) -> None:
    top = _header(slide, theme, theme_key, data)
    entry = _asset_entry(ctx["spec"], data.get("image"))
    position = str(data.get("image_position") or "right").lower()
    image_w = 5.92
    image_h = 4.32
    gap = 0.56
    if position == "left":
        image_x = MARGIN_X
        text_x = MARGIN_X + image_w + gap
    else:
        text_x = MARGIN_X
        image_x = SLIDE_W - MARGIN_X - image_w
    image_y = top + 0.14
    entry = _add_asset_media(
        slide, theme, ctx["spec"], data.get("image"), ctx["base_dir"],
        image_x, image_y, image_w, image_h,
        name="Media Split",
        fit=str(data.get("fit") or entry.get("fit") or "cover"),
        alt=str(entry.get("alt") or _media_caption(entry, data) or data.get("title") or ""),
        pending_sink=ctx.get("pending_assets"),
    )
    caption = _media_caption(entry, data)
    if caption:
        add_text(
            slide,
            theme,
            caption,
            image_x,
            image_y + image_h + 0.10,
            image_w,
            0.32,
            size=8.5,
            color=theme["muted"],
            name="Media Caption",
        )
    items = data.get("items") or data.get("points") or []
    if not isinstance(items, list) or not 1 <= len(items) <= 4:
        raise OriginalDeckError("image-split items must contain 1..4 entries")
    text_w = CONTENT_W - image_w - gap
    row_h = min(1.18, (image_h - 0.10) / len(items))
    for index, item in enumerate(items):
        if not isinstance(item, Mapping):
            item = {"title": str(item)}
        title = str(item.get("title") or "")
        body = str(item.get("text") or item.get("body") or "")
        y = image_y + index * row_h
        add_rect(
            slide,
            text_x,
            y,
            0.30,
            0.045,
            fill=theme["accent"] if index == 0 else theme["primary"],
            name=f"Decoration Point Rule {index + 1}",
        )
        paragraphs: list[dict[str, Any]] = [
            {
                "text": title,
                "size": 18 if len(items) <= 3 else 15.5,
                "color": theme["text"],
                "bold": True,
            }
        ]
        if body:
            paragraphs.append(
                {
                    "text": body,
                    "size": 12.2,
                    "color": theme["muted"],
                    "space_before": 6,
                    "line_spacing": 1.14,
                }
            )
        add_rich_text(
            slide,
            theme,
            paragraphs,
            text_x,
            y + 0.16,
            text_w,
            row_h - 0.18,
            name=f"Point {index + 1}",
        )


def _render_gallery(
    slide: Any,
    theme: Mapping[str, str],
    theme_key: str,
    data: Mapping[str, Any],
    ctx: Mapping[str, Any],
) -> None:
    top = _header(slide, theme, theme_key, data)
    images = data.get("images") or []
    if not isinstance(images, list) or not 2 <= len(images) <= 4:
        raise OriginalDeckError("gallery images must contain 2..4 entries")
    columns = int(data.get("columns") or (2 if len(images) == 2 else 3))
    columns = max(1, min(columns, len(images)))
    rows = (len(images) + columns - 1) // columns
    gap = 0.26
    caption_h = 0.46
    box_w = (CONTENT_W - gap * (columns - 1)) / columns
    avail_h = 6.66 - top - 0.10
    aspect = data.get("aspect")
    if aspect is None:
        box_h = (avail_h - gap * (rows - 1) - caption_h * rows) / rows
    else:
        text = str(aspect)
        try:
            if ":" in text:
                wide, tall = text.split(":", 1)
                ratio = float(wide) / float(tall)
            else:
                ratio = float(text)
        except (TypeError, ValueError, ZeroDivisionError) as exc:
            raise OriginalDeckError(
                f"gallery aspect {aspect!r} must look like '16:9' or 1.6"
            ) from exc
        if ratio <= 0:
            raise OriginalDeckError(f"gallery aspect {aspect!r} must be positive")
        box_h = box_w / ratio
    block_h = rows * box_h + rows * caption_h + gap * (rows - 1)
    start_y = top + 0.10 + max(0.0, (avail_h - block_h) / 2)
    for index, ref in enumerate(images):
        row, column = divmod(index, columns)
        x = MARGIN_X + column * (box_w + gap)
        y = start_y + row * (box_h + caption_h + gap)
        entry = _asset_entry(ctx["spec"], ref)
        entry = _add_asset_media(
            slide, theme, ctx["spec"], ref, ctx["base_dir"],
            x, y, box_w, box_h,
            name=f"Media {index + 1}",
            fit=str(data.get("fit") or entry.get("fit") or "cover"),
            alt=str(entry.get("alt") or entry.get("caption") or ""),
            pending_sink=ctx.get("pending_assets"),
        )
        caption = _media_caption(entry, data if index == 0 else {})
        if not caption:
            caption = str(entry.get("alt") or "")
        if caption:
            add_text(
                slide,
                theme,
                caption,
                x,
                y + box_h + 0.08,
                box_w,
                caption_h - 0.10,
                size=9.0,
                color=theme["muted"],
                name=f"Media Caption {index + 1}",
            )


def _render_theme_gallery(
    slide: Any,
    theme: Mapping[str, str],
    theme_key: str,
    data: Mapping[str, Any],
) -> None:
    top = _header(slide, theme, theme_key, data)
    keys = data.get("themes") or list(THEMES)
    if not isinstance(keys, list) or not 2 <= len(keys) <= 5:
        raise OriginalDeckError("theme-gallery themes must contain 2..5 entries")
    notes = data.get("notes")
    if notes is not None and (
        not isinstance(notes, list) or len(notes) != len(keys)
    ):
        raise OriginalDeckError("theme-gallery notes must match the themes list")
    gap = 0.22
    col_w = (CONTENT_W - gap * (len(keys) - 1)) / len(keys)
    y = top + 0.16
    card_h = 6.52 - y
    for index, key in enumerate(keys):
        key = str(key)
        if key not in THEMES:
            raise OriginalDeckError(f"unknown theme {key!r} in theme-gallery")
        item_theme = THEMES[key]
        x = MARGIN_X + index * (col_w + gap)
        add_rect(
            slide,
            x,
            y,
            col_w,
            card_h,
            fill=item_theme["bg"],
            name=f"Theme {index + 1} Surface",
            line=item_theme["soft"],
        )
        add_rect(
            slide,
            x,
            y,
            col_w,
            0.10,
            fill=item_theme["primary"],
            name=f"Theme {index + 1} Primary",
        )
        add_rect(
            slide,
            x,
            y + 0.16,
            col_w * 0.42,
            0.05,
            fill=item_theme["accent"],
            name=f"Theme {index + 1} Accent",
        )
        add_text(
            slide,
            theme,
            key,
            x + 0.16,
            y + 0.40,
            col_w - 0.32,
            0.34,
            size=13,
            color=item_theme["text"],
            bold=True,
            name=f"Theme {index + 1} Key",
        )
        add_text(
            slide,
            theme,
            item_theme["label"],
            x + 0.16,
            y + 0.80,
            col_w - 0.32,
            0.74,
            size=10.0,
            color=item_theme["muted"],
            name=f"Theme {index + 1} Label",
            line_spacing=1.12,
        )
        for swatch_index, color in enumerate(
            (item_theme["primary"], item_theme["accent"], item_theme["soft"])
        ):
            add_rect(
                slide,
                x + 0.16,
                y + 1.72 + swatch_index * 0.30,
                col_w - 0.32,
                0.16,
                fill=color,
                name=f"Theme {index + 1} Swatch {swatch_index + 1}",
            )
        add_text(
            slide,
            theme,
            str(
                (notes[index] if notes is not None else item_theme.get("use"))
                or "同一套结构，换主题就换性格。"
            ),
            x + 0.16,
            y + 2.82,
            col_w - 0.32,
            card_h - 2.98,
            size=9.5,
            color=item_theme["muted"],
            name=f"Theme {index + 1} Note",
            line_spacing=1.14,
        )


# ---------------------------------------------------------------------------
# Spec validation, scaffold, and build
# ---------------------------------------------------------------------------


def _scan_todo(value: Any, path: str = "$") -> list[str]:
    found: list[str] = []
    if isinstance(value, Mapping):
        for key, child in value.items():
            child_path = f"{path}.{key}"
            if key == "_todo" and child:
                found.append(child_path)
            else:
                found.extend(_scan_todo(child, child_path))
    elif isinstance(value, list):
        for index, child in enumerate(value):
            found.extend(_scan_todo(child, f"{path}[{index}]"))
    return found


def _require_mapping(value: Any, label: str) -> dict[str, Any]:
    if not isinstance(value, Mapping):
        raise OriginalDeckError(f"{label} must be an object")
    return dict(value)


def list_themes_and_layouts() -> dict[str, Any]:
    return {
        "themes": [
            {"key": key, "label": value["label"]}
            for key, value in THEMES.items()
        ],
        "layouts": list(LAYOUTS),
    }


def format_themes_and_layouts() -> str:
    lines = ["Themes:"]
    for key, value in THEMES.items():
        lines.append(f"  {key:<12} {value['label']}")
    lines.append("Layouts:")
    lines.append("  " + ", ".join(LAYOUTS))
    return "\n".join(lines)


def original_deck_scaffold(theme_key: str | None = None) -> dict[str, Any]:
    if not theme_key:
        raise OriginalDeckError(
            "theme is required: show the user a theme preview first "
            "(original preview) and ask which visual direction to use"
        )
    if theme_key not in THEMES:
        raise OriginalDeckError(
            f"unknown theme {theme_key!r}; choose from {', '.join(THEMES)}"
        )
    return {
        "version": 1,
        "_todo": True,
        "_help": (
            "按内容替换所有占位文字并调整 slides；完成后删除顶层的 _todo。"
            "可用布局：cover / agenda / section / bullets / cards / two-column / "
            "metrics / timeline / comparison / statement / quote / closing / "
            "hero-image / image-split / gallery / theme-gallery。"
            "主题必须由用户确认；图片布局通过顶层 assets 清单引用素材。"
            "标题先写结论，每页只保留一个视觉锚点。"
            "每页可选 notes（讲稿，字符串或句子列表）会写进备注页；"
            "auto-plan --beats click 会把每一拍写成一次点击。"
        ),
        "theme": theme_key,
        "title": "季度业务复盘",
        "slides": [
            {
                "layout": "cover",
                "kicker": "2027 · ANNUAL REVIEW",
                "title": "在此填写演示主标题",
                "subtitle": "用一句话说明主题、范围或核心结论",
                "meta": "汇报人 · 部门 · 日期",
                "motif": "REVIEW",
            },
            {
                "layout": "agenda",
                "kicker": "AGENDA",
                "title": "目录",
                "items": [
                    {"title": "第一章节", "subtitle": "一句话说明本章内容"},
                    {"title": "第二章节", "subtitle": "一句话说明本章内容"},
                    {"title": "第三章节", "subtitle": "一句话说明本章内容"},
                    {"title": "第四章节", "subtitle": "一句话说明本章内容"},
                ],
            },
            {
                "layout": "section",
                "number": "01",
                "title": "在此填写章节标题",
                "subtitle": "说明本章要回答的问题",
            },
            {
                "layout": "cards",
                "kicker": "KEY MOVES",
                "title": "三项核心举措",
                "cards": [
                    {"number": "01", "title": "核心举措一", "text": "用一到两行说明动作与结果。"},
                    {"number": "02", "title": "核心举措二", "text": "用一到两行说明动作与结果。"},
                    {"number": "03", "title": "核心举措三", "text": "用一到两行说明动作与结果。"},
                ],
            },
            {
                "layout": "metrics",
                "kicker": "SIGNALS",
                "title": "关键结果",
                "metrics": [
                    {"value": "+38%", "label": "核心指标", "note": "同比变化与口径说明"},
                    {"value": "12.4", "label": "效率指标", "note": "单位与对比基线"},
                    {"value": "96%", "label": "满意度", "note": "样本量与调研方式"},
                ],
                "takeaway": "用一句话解释这些数字共同说明了什么。",
            },
            {
                "layout": "timeline",
                "kicker": "ROADMAP",
                "title": "推进节奏",
                "steps": [
                    {"label": "Q1", "title": "启动", "text": "完成调研、目标与基线确认。"},
                    {"label": "Q2", "title": "验证", "text": "小范围试点并验证关键假设。"},
                    {"label": "Q3", "title": "扩展", "text": "复制有效做法并优化流程。"},
                    {"label": "Q4", "title": "沉淀", "text": "形成标准与下一周期计划。"},
                ],
            },
            {
                "layout": "quote",
                "kicker": "PERSPECTIVE",
                "quote": "在此填写一句值得被记住的核心判断。",
                "attribution": "结论来源或提出者",
            },
            {
                "layout": "closing",
                "kicker": "THANK YOU",
                "title": "感谢聆听",
                "subtitle": "欢迎交流与指正",
                "meta": "汇报人 · 联系方式",
                "motif": "END",
            },
        ],
    }


def _validate_spec(
    spec: Mapping[str, Any], allow_placeholders: bool = False
) -> tuple[str, list[dict[str, Any]]]:
    slides = spec.get("slides")
    if not isinstance(slides, list) or not slides:
        raise OriginalDeckError("slides must be a non-empty list")
    if len(slides) > 80:
        raise OriginalDeckError("original decks are limited to 80 slides")
    top_theme = spec.get("theme")
    slide_theme_values = [
        str(raw.get("theme")) for raw in slides
        if isinstance(raw, Mapping) and raw.get("theme")
    ]
    if not top_theme and len(slide_theme_values) != len(slides):
        raise OriginalDeckError(
            "theme is required: set a top-level theme or a theme on every slide. "
            "Run `original preview` and ask the user which visual direction to use."
        )
    if top_theme and str(top_theme) not in THEMES:
        raise OriginalDeckError(
            f"unknown theme {top_theme!r}; choose from {', '.join(THEMES)}"
        )
    for index, raw in enumerate(slides, start=1):
        if not isinstance(raw, Mapping):
            raise OriginalDeckError(f"slides[{index - 1}] must be an object")
        slide_theme = raw.get("theme")
        if slide_theme and str(slide_theme) not in THEMES:
            raise OriginalDeckError(
                f"slides[{index - 1}].theme {slide_theme!r} is not supported; "
                f"choose from {', '.join(THEMES)}"
            )
    theme_key = str(top_theme) if top_theme else "mixed"
    normalised: list[dict[str, Any]] = []
    for index, raw in enumerate(slides, start=1):
        slide = _require_mapping(raw, f"slides[{index - 1}]")
        layout = str(slide.get("layout") or "")
        if layout not in LAYOUTS:
            raise OriginalDeckError(
                f"slides[{index - 1}].layout {layout!r} is not supported; "
                f"choose from {', '.join(LAYOUTS)}"
            )
        normalised.append(slide)
    todos = _scan_todo(spec)
    if todos and not allow_placeholders:
        raise OriginalDeckError(
            "deck spec still contains placeholder marker(s): "
            + ", ".join(todos[:5])
            + ". Replace placeholders, delete _todo, or pass --allow-placeholders."
        )
    return theme_key, normalised


def _slide_asset_refs(data: Mapping[str, Any]) -> list[Any]:
    refs: list[Any] = []
    if data.get("image") is not None:
        refs.append(data["image"])
    images = data.get("images")
    if isinstance(images, list):
        refs.extend(images)
    return refs


# ---------------------------------------------------------------------------
# Content / narrative lint for deck.json (semantic rules, not geometry)
# ---------------------------------------------------------------------------

_GENERIC_TITLES = {
    "背景介绍", "情况说明", "内容介绍", "项目介绍", "文档标题", "演示标题",
    "主要内容", "汇报内容", "概述", "简介", "无标题", "Untitled", "Presentation",
}
_GENERIC_AGENDA_TITLES = {"目录", "议程", "CONTENTS", "AGENDA"}
_PLACEHOLDER_PATTERNS = (
    "在此填写", "占位", "待补充", "待填写", "请输入", "点击输入",
    "TODO", "TBD", "Lorem ipsum",
)
_TITLE_LIMITS: dict[str, float] = {
    "cover": 22.0,
    "closing": 22.0,
    "statement": 34.0,
    "section": 16.0,
}
_DEFAULT_TITLE_LIMIT = 26.0
_TEXT_ITEM_LIMIT = 42.0
_METRIC_NOTE_LIMIT = 22.0
_LONG_LINE_LIMIT = 48.0
_NOTES_SENTENCE_LIMIT = 5
_LAYOUT_RUN_LIMIT = 3


def _display_width(text: str) -> float:
    """Approximate visual width in em: CJK/fullwidth = 1, ASCII = 0.5."""
    width = 0.0
    for char in text:
        if char.isspace():
            width += 0.5
        elif unicodedata.east_asian_width(char) in {"W", "F"}:
            width += 1.0
        else:
            width += 0.5
    return width


def _notes_sentences(value: Any) -> list[str]:
    if value is None:
        return []
    chunks = (
        [str(item) for item in value]
        if isinstance(value, (list, tuple))
        else [str(value)]
    )
    sentences: list[str] = []
    for chunk in chunks:
        for part in re.split(r"[。！？!?；;\n]+", chunk):
            part = part.strip()
            if part:
                sentences.append(part)
    return sentences


def _slide_text_fields(slide: Mapping[str, Any]) -> list[tuple[str, str]]:
    """Yield (field label, text) for copy that ends up on the slide."""
    fields: list[tuple[str, str]] = []

    def add(name: str, value: Any) -> None:
        if isinstance(value, str) and value.strip():
            fields.append((name, value.strip()))

    for key in (
        "kicker", "title", "subtitle", "body", "quote", "attribution",
        "meta", "takeaway",
    ):
        add(key, slide.get(key))
    items = slide.get("items")
    if isinstance(items, list):
        for index, item in enumerate(items, start=1):
            if isinstance(item, Mapping):
                add(f"items[{index}].title", item.get("title"))
                add(f"items[{index}].subtitle", item.get("subtitle"))
                add(f"items[{index}].text", item.get("text"))
            else:
                add(f"items[{index}]", item)
    for key, subkeys in (
        ("cards", ("tag", "title", "text")),
        ("steps", ("title", "text")),
        ("metrics", ("value", "label", "note")),
    ):
        group = slide.get(key)
        if isinstance(group, list):
            for index, item in enumerate(group, start=1):
                if isinstance(item, Mapping):
                    for sub in subkeys:
                        add(f"{key}[{index}].{sub}", item.get(sub))
    for side, title_key, items_key in (
        ("left", "left_title", "left_items"),
        ("right", "right_title", "right_items"),
    ):
        block = slide.get(side)
        if isinstance(block, Mapping):
            add(f"{side}.heading", block.get("heading") or block.get("title"))
            side_items = block.get("items") or block.get("bullets") or block.get("text")
        elif isinstance(block, list):
            side_items = block
        else:
            side_items = slide.get(items_key)
            add(title_key, slide.get(title_key))
        if isinstance(side_items, str):
            add(f"{side}.items", side_items)
        elif isinstance(side_items, list):
            for index, item in enumerate(side_items, start=1):
                add(f"{side}.items[{index}]", item)
    accents = slide.get("accents")
    if isinstance(accents, list):
        for index, item in enumerate(accents, start=1):
            if isinstance(item, Mapping):
                add(f"accents[{index}].label", item.get("label"))
                add(f"accents[{index}].text", item.get("text"))
    notes = slide.get("notes")
    if isinstance(notes, (list, tuple)):
        for index, item in enumerate(notes, start=1):
            add(f"notes[{index}]", item)
    else:
        add("notes", notes)
    return fields


def _dense_text_candidates(
    slide: Mapping[str, Any],
) -> list[tuple[str, str, float, str]]:
    """Yield (field label, text, em limit, guidance) for density checks."""
    layout = str(slide.get("layout") or "")
    candidates: list[tuple[str, str, float, str]] = []

    def add_text(name: str, value: Any, limit: float, guidance: str) -> None:
        if isinstance(value, str) and value.strip():
            candidates.append((name, value.strip(), limit, guidance))

    if layout in {"bullets", "cards"}:
        group_key = "items" if layout == "bullets" else "cards"
        group = slide.get(group_key)
        if isinstance(group, list):
            for index, item in enumerate(group, start=1):
                if isinstance(item, Mapping):
                    add_text(
                        f"{group_key}[{index}].text",
                        item.get("text"),
                        _TEXT_ITEM_LIMIT,
                        "单条正文",
                    )
    if layout == "timeline":
        steps = slide.get("steps")
        if isinstance(steps, list):
            for index, step in enumerate(steps, start=1):
                if isinstance(step, Mapping):
                    add_text(
                        f"steps[{index}].text",
                        step.get("text"),
                        _TEXT_ITEM_LIMIT,
                        "步骤说明",
                    )
    if layout in {"two-column", "comparison"}:
        for side in ("left", "right"):
            raw_side = slide.get(side)
            if raw_side is None:
                raw_side = slide.get(f"{side}_items")
            _, items = _normalise_side(
                raw_side, str(slide.get(f"{side}_title") or "")
            )
            for index, item in enumerate(items, start=1):
                add_text(
                    f"{side}.items[{index}]",
                    item,
                    _TEXT_ITEM_LIMIT,
                    "栏内条目",
                )
    if layout == "metrics":
        metrics = slide.get("metrics")
        if isinstance(metrics, list):
            for index, metric in enumerate(metrics, start=1):
                if isinstance(metric, Mapping):
                    add_text(
                        f"metrics[{index}].note",
                        metric.get("note"),
                        _METRIC_NOTE_LIMIT,
                        "指标注释",
                    )
    add_text("takeaway", slide.get("takeaway"), _LONG_LINE_LIMIT, "结论句")
    add_text("body", slide.get("body"), _LONG_LINE_LIMIT, "正文")
    return candidates


def lint_original_deck(
    spec: Mapping[str, Any], spec_path: Path | None = None
) -> dict[str, Any]:
    """Heuristic content and narrative checks for an original deck spec.

    Structural problems (missing slides, unknown layout, missing theme) still
    raise OriginalDeckError; editorial problems are returned as findings so an
    agent can fix the copy before building. Any ``warn`` makes ``ok`` false.
    """
    if not isinstance(spec, Mapping):
        raise OriginalDeckError("deck spec root must be an object")
    _, slides = _validate_spec(spec, allow_placeholders=True)
    base_dir = (
        Path(spec_path).expanduser().resolve().parent
        if spec_path is not None
        else None
    )
    findings: list[dict[str, Any]] = []

    def add(slide: int | None, severity: str, rule: str, detail: str) -> None:
        findings.append(
            {"slide": slide, "severity": severity, "rule": rule, "detail": detail}
        )

    for marker_path in _scan_todo(spec):
        add(
            None,
            "warn",
            "todo-marker",
            f"spec 仍有占位标记 {marker_path}；替换内容后删除 _todo",
        )

    title_seen: dict[str, int] = {}
    last_layout = ""
    layout_run = 0
    for index, slide in enumerate(slides, start=1):
        layout = str(slide.get("layout") or "")
        for name, text in _slide_text_fields(slide):
            folded = text.casefold()
            for pattern in _PLACEHOLDER_PATTERNS:
                if pattern.casefold() in folded:
                    add(
                        index,
                        "warn",
                        "placeholder-text",
                        f"{name} 疑似占位文案（命中 {pattern!r}）：{text[:24]!r}",
                    )
                    break

        title = str(slide.get("title") or "").strip()
        if title:
            # `agenda` 的「目录 / AGENDA」是合法标签，不放宽 _GENERIC_TITLES 本身
            if title in _GENERIC_TITLES and not (
                layout == "agenda" and title.upper() in _GENERIC_AGENDA_TITLES
            ):
                add(
                    index,
                    "warn",
                    "generic-title",
                    f"标题 {title!r} 是标签式标题；改写成这一页的结论或问题",
                )
            limit = _TITLE_LIMITS.get(layout, _DEFAULT_TITLE_LIMIT)
            width = _display_width(title)
            if width > limit:
                add(
                    index,
                    "warn",
                    "title-too-long",
                    f"标题约 {width:.1f}em，超过 {layout or '默认'} 版式上限 "
                    f"{limit:g}em：{title[:26]!r}",
                )
            normalised = re.sub(r"[\s\W_]+", "", title, flags=re.UNICODE).casefold()
            if normalised:
                if normalised in title_seen and title_seen[normalised] != index:
                    add(
                        index,
                        "warn",
                        "duplicate-title",
                        f"标题与第 {title_seen[normalised]} 页重复：{title!r}",
                    )
                else:
                    title_seen[normalised] = index

        for name, text, limit, guidance in _dense_text_candidates(slide):
            width = _display_width(text)
            if width > limit:
                add(
                    index,
                    "warn",
                    "dense-text",
                    f"{name} 约 {width:.1f}em，超过{guidance}建议 {limit:g}em；"
                    f"精简或拆页：{text[:24]!r}",
                )

        refs = _slide_asset_refs(slide)
        if layout in IMAGE_LAYOUTS and not refs:
            add(
                index,
                "warn",
                "missing-asset",
                f"{layout} 版式缺少 image/images 字段",
            )
        for ref in refs:
            entry = _asset_entry(spec, ref)
            raw_path = entry.get("path")
            if _is_pending_asset(entry) and (
                not raw_path
                or (base_dir is not None and not (
                    (Path(str(raw_path)).expanduser() if Path(str(raw_path)).is_absolute()
                     else base_dir / str(raw_path)).is_file()
                ))
            ):
                add(
                    index,
                    "info",
                    "pending-asset",
                    f"图片引用 {ref!r} 标记为后期补充，构建时会生成可见占位框",
                )
                continue
            if not raw_path:
                add(
                    index,
                    "warn",
                    "missing-asset",
                    f"图片引用 {ref!r} 没有 path，也没有在 assets 中注册",
                )
                continue
            if base_dir is not None:
                candidate = Path(str(raw_path)).expanduser()
                if not candidate.is_absolute():
                    candidate = base_dir / candidate
                if not candidate.is_file():
                    add(
                        index,
                        "warn",
                        "missing-asset",
                        f"图片文件不存在：{raw_path}",
                    )

        if layout == last_layout:
            layout_run += 1
        else:
            last_layout = layout
            layout_run = 1
        if layout_run == _LAYOUT_RUN_LIMIT:
            add(
                index,
                "info",
                "layout-monotony",
                f"连续 {_LAYOUT_RUN_LIMIT} 页使用 {layout} 版式；考虑换一种页面节奏",
            )

        notes = slide.get("notes")
        sentences = _notes_sentences(notes)
        if len(sentences) > _NOTES_SENTENCE_LIMIT:
            add(
                index,
                "info",
                "notes-beats",
                f"讲稿有 {len(sentences)} 句，超过 {_NOTES_SENTENCE_LIMIT} 句；"
                "--beats click 会把每句写成一拍，建议合并或拆页",
            )

    warn_count = sum(1 for item in findings if item["severity"] == "warn")
    info_count = sum(1 for item in findings if item["severity"] == "info")
    return {
        "ok": warn_count == 0,
        "spec": str(spec_path) if spec_path is not None else None,
        "slides_checked": len(slides),
        "warn_count": warn_count,
        "info_count": info_count,
        "findings": findings,
    }


def theme_preview_spec() -> dict[str, Any]:
    """A sample deck (cover + cards + timeline per theme) used to ask the user
    for a direction."""
    slides: list[dict[str, Any]] = []
    for key, theme in THEMES.items():
        slides.append(
            {
                "layout": "cover",
                "theme": key,
                "kicker": "THEME PREVIEW",
                "title": "同一套结构，不同的视觉性格",
                "subtitle": f"{key} · {theme['label']}",
                "meta": "motion-ppt · 主题预览",
                "motif": key.upper()[:6],
            }
        )
        slides.append(
            {
                "layout": "cards",
                "theme": key,
                "kicker": "KEY MOVES",
                "title": "三项核心举措",
                "cards": [
                    {"number": "01", "title": "先定结构", "text": "一页只表达一个主结论。"},
                    {"number": "02", "title": "再做层级", "text": "用字号、间距与强调色建立顺序。"},
                    {"number": "03", "title": "最后编排", "text": "让对象按讲述节奏入场。"},
                ],
            }
        )
        slides.append(
            {
                "layout": "timeline",
                "theme": key,
                "kicker": "ROADMAP",
                "title": "推进节奏",
                "steps": [
                    {"label": "01", "title": "启动", "text": "完成调研与目标确认。"},
                    {"label": "02", "title": "验证", "text": "小范围试点并验证假设。"},
                    {"label": "03", "title": "扩展", "text": "复制有效做法并优化流程。"},
                    {"label": "04", "title": "沉淀", "text": "形成标准与下一周期计划。"},
                ],
            }
        )
    return {"version": 1, "title": "motion-ppt 主题预览", "slides": slides}


def build_theme_preview(
    output_path: Path,
    *,
    spec_path: Path | None = None,
    report_path: Path | None = None,
    overwrite: bool = False,
) -> dict[str, Any]:
    output_path = Path(output_path).expanduser().resolve()
    spec_path = (
        Path(spec_path).expanduser().resolve()
        if spec_path is not None
        else output_path.with_suffix(".json")
    )
    spec_path.parent.mkdir(parents=True, exist_ok=True)
    spec_path.write_text(
        json.dumps(theme_preview_spec(), ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    report = build_original_deck(
        spec_path,
        output_path,
        overwrite=overwrite,
        report_path=report_path,
    )
    report["preview_spec"] = str(spec_path)
    report["theme_preview"] = True
    return report


def build_original_deck(
    spec_path: Path,
    output_path: Path,
    *,
    overwrite: bool = False,
    allow_placeholders: bool = False,
    report_path: Path | None = None,
    fail_on_overflow: bool = False,
) -> dict[str, Any]:
    spec_path = Path(spec_path).expanduser().resolve()
    output_path = Path(output_path).expanduser().resolve()
    if not spec_path.is_file():
        raise OriginalDeckError(f"deck spec not found: {spec_path}")
    if output_path == spec_path:
        raise OriginalDeckError("output must not overwrite the deck spec")
    if output_path.exists() and not overwrite:
        raise OriginalDeckError(
            f"{output_path} already exists; pass --overwrite to replace it"
        )
    try:
        spec = json.loads(spec_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise OriginalDeckError(f"cannot read deck spec {spec_path}: {exc}") from exc
    if not isinstance(spec, Mapping):
        raise OriginalDeckError("deck spec root must be an object")
    theme_key, slides = _validate_spec(spec, allow_placeholders)
    deck_title = str(spec.get("title") or slides[0].get("title") or "Presentation")
    base_dir = spec_path.parent
    ctx = {"spec": spec, "base_dir": base_dir, "pending_assets": []}

    presentation = Presentation()
    presentation.slide_width = Inches(SLIDE_W)
    presentation.slide_height = Inches(SLIDE_H)
    blank = presentation.slide_layouts[6]

    def render_slide(
        slide: Any,
        slide_theme: Mapping[str, str],
        slide_theme_key: str,
        data: Mapping[str, Any],
    ) -> None:
        layout = str(data["layout"])
        if layout == "cover":
            _render_cover(slide, slide_theme, slide_theme_key, data)
        elif layout == "agenda":
            _render_agenda(slide, slide_theme, slide_theme_key, data)
        elif layout == "section":
            _render_section(slide, slide_theme, data)
        elif layout == "bullets":
            _render_bullets(slide, slide_theme, slide_theme_key, data)
        elif layout == "cards":
            _render_cards(slide, slide_theme, slide_theme_key, data)
        elif layout == "two-column":
            _render_two_column(slide, slide_theme, slide_theme_key, data)
        elif layout == "metrics":
            _render_metrics(slide, slide_theme, slide_theme_key, data)
        elif layout == "timeline":
            _render_timeline(slide, slide_theme, slide_theme_key, data)
        elif layout == "comparison":
            _render_two_column(
                slide, slide_theme, slide_theme_key, data, comparison=True
            )
        elif layout == "statement":
            _render_statement(slide, slide_theme, slide_theme_key, data)
        elif layout == "quote":
            _render_quote(slide, slide_theme, slide_theme_key, data)
        elif layout == "closing":
            _render_closing(slide, slide_theme, slide_theme_key, data)
        elif layout == "hero-image":
            _render_hero_image(slide, slide_theme, slide_theme_key, data, ctx)
        elif layout == "image-split":
            _render_image_split(slide, slide_theme, slide_theme_key, data, ctx)
        elif layout == "gallery":
            _render_gallery(slide, slide_theme, slide_theme_key, data, ctx)
        elif layout == "theme-gallery":
            _render_theme_gallery(slide, slide_theme, slide_theme_key, data)
        else:  # pragma: no cover - _validate_spec already guards this
            raise OriginalDeckError(f"unsupported layout {layout!r}")

    layout_counts: dict[str, int] = {}
    themes_used: list[str] = []
    assets_used: list[str] = []
    notes_written = 0
    for index, data in enumerate(slides, start=1):
        slide = presentation.slides.add_slide(blank)
        slide_theme_key = str(data.get("theme") or theme_key)
        if slide_theme_key not in THEMES:
            raise OriginalDeckError(
                f"slides[{index - 1}] has no usable theme; set theme explicitly"
            )
        slide_theme = THEMES[slide_theme_key]
        if slide_theme_key not in themes_used:
            themes_used.append(slide_theme_key)
        _set_background(slide, slide_theme["bg"])
        layout = str(data["layout"])
        render_slide(slide, slide_theme, slide_theme_key, data)
        notes = data.get("notes")
        if notes:
            note_text = (
                "\n".join(str(item) for item in notes)
                if isinstance(notes, (list, tuple))
                else str(notes)
            )
            slide.notes_slide.notes_text_frame.text = note_text
            notes_written += 1
        for ref in _slide_asset_refs(data):
            entry = _asset_entry(spec, ref)
            asset_id = str(entry.get("id") or entry.get("path") or ref)
            if asset_id not in assets_used:
                assets_used.append(asset_id)
        if layout not in {"cover", "section", "quote", "closing", "hero-image"}:
            _footer(
                slide,
                slide_theme,
                slide_theme_key,
                deck_title,
                index,
                len(slides),
                dark=_is_dark_theme(slide_theme_key),
            )
        layout_counts[layout] = layout_counts.get(layout, 0) + 1

    fit_warnings = _fit_warnings(presentation)
    if fail_on_overflow and fit_warnings:
        first = fit_warnings[0]
        raise OriginalDeckError(
            f"{len(fit_warnings)} fit warning(s); first: slide {first['slide']} "
            f"{first['shape']} {first['kind']}. Shorten the copy or widen the "
            "box, then rebuild (or drop --fail-on-overflow)."
        )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    temp_path = output_path.with_name(
        f".{output_path.name}.{os.getpid()}.{time.time_ns()}.tmp.pptx"
    )
    try:
        presentation.save(temp_path)
        reopened = Presentation(temp_path)
        if len(reopened.slides) != len(slides):
            raise OriginalDeckError("post-save slide count check failed")
        os.replace(temp_path, output_path)
    except Exception:
        try:
            temp_path.unlink(missing_ok=True)
        except OSError:
            pass
        raise

    report = {
        "ok": True,
        "output": str(output_path),
        "theme": theme_key,
        "theme_label": (
            THEMES[theme_key]["label"] if theme_key in THEMES else "多主题混排"
        ),
        "themes_used": themes_used,
        "design_system": "themeable-open-grid",
        "slides_written": len(slides),
        "layouts": layout_counts,
        "assets_used": assets_used,
        "pending_assets": list(ctx.get("pending_assets") or []),
        "notes_written": notes_written,
        "fit_warnings": fit_warnings,
        "text_overflow_count": sum(
            1 for item in fit_warnings if item["kind"] == "text-overflow"
        ),
        "canvas_overflow_count": sum(
            1 for item in fit_warnings if item["kind"] == "canvas-overflow"
        ),
        "spec": str(spec_path),
        "next": (
            "Run auto-plan on the output deck, review the generated motion.json, "
            "then apply and validate."
        ),
        "visual_review_checklist": [
            "封面、信息最密页和数字或时间轴页至少各检查一次",
            "标题只保留一个判断，正文只放支撑标题的证据",
            "检查孤字、孤标点、无意义大面板和所有页面同一种节奏",
            "若环境提供 PowerPoint COM 或渲染器，导出目标 PNG/PDF 逐页目检",
        ],
        "visual_validation_note": (
            "python-pptx structure and layout geometry are deterministic; "
            "font substitution, wrapping, contrast and final playback still "
            "require a desktop PowerPoint/WPS visual check."
        ),
    }
    if report_path is not None:
        report_path = Path(report_path).expanduser()
        report_path.parent.mkdir(parents=True, exist_ok=True)
        report_path.write_text(
            json.dumps(report, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
    return report
