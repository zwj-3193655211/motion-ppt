#!/usr/bin/env python3
"""Original PPTX deck builder for motion-ppt (no template required).

The design follows GordenPPTSkill's "Mode C" principles: one dominant color
plus one accent, generous whitespace, clear hierarchy, no decorative clutter,
and editable shapes that motion-ppt can later animate natively.

Content is supplied as a small JSON deck spec. The builder renders a coherent
16:9 design system with five themes and twelve content layouts.
"""
from __future__ import annotations

import json
import os
import re
import time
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
        "label": "编辑蓝 · 钴蓝与琥珀",
        "bg": "#F5F7FB",
        "surface": "#FFFFFF",
        "soft": "#E7EDF9",
        "text": "#142033",
        "muted": "#5E6D84",
        "primary": "#1E4FD1",
        "accent": "#F1A33A",
        "dark_bg": "#0D1A31",
        "dark_surface": "#172C50",
        "dark_text": "#F6F8FD",
        "dark_muted": "#AAB9D3",
        "on_primary": "#FFFFFF",
        "on_accent": "#172033",
        "latin": "Arial",
        "cjk": "Microsoft YaHei",
    },
    "sage": {
        "label": "学术松绿 · 墨绿与陶土",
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
)


# ---------------------------------------------------------------------------
# Low-level drawing helpers
# ---------------------------------------------------------------------------


def _rgb(value: str) -> RGBColor:
    return RGBColor.from_string(value.lstrip("#").upper())


def _font(theme: Mapping[str, str], text: str) -> str:
    ascii_only = all(ord(char) < 128 for char in text)
    return theme["latin"] if ascii_only else theme["cjk"]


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
    font_name = _font(theme, text)
    run.font.name = font_name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = _rgb(color)
    rpr = run._r.get_or_add_rPr()
    ea = rpr.find(qn("a:ea"))
    if ea is None:
        ea = rpr.makeelement(qn("a:ea"), {})
        rpr.append(ea)
    ea.set("typeface", font_name)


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
    dark = _is_dark_theme(theme_key)
    text_color = theme["text"] if dark else theme["text"]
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
    title_size = 30 if len(title) <= 22 else (27 if len(title) <= 34 else 24)
    add_text(
        slide,
        theme,
        title,
        MARGIN_X,
        0.84,
        CONTENT_W,
        0.72,
        size=title_size,
        color=text_color,
        bold=True,
        name="Title",
        line_spacing=1.0,
        valign=MSO_ANCHOR.MIDDLE,
    )
    add_rect(
        slide,
        MARGIN_X,
        1.66,
        0.52,
        0.055,
        fill=theme["accent"],
        name="Decoration Title Rule",
    )
    if subtitle:
        add_text(
            slide,
            theme,
            subtitle,
            MARGIN_X + 0.72,
            1.52,
            CONTENT_W - 0.72,
            0.38,
            size=12.5,
            color=muted,
            name="Subtitle",
            valign=MSO_ANCHOR.MIDDLE,
        )
        return 2.08
    return 1.92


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
    data: Mapping[str, Any],
    *,
    closing: bool = False,
) -> None:
    _set_background(slide, theme["dark_bg"])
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
        1.36,
        0.075,
        2.65,
        fill=theme["accent"],
        name="Decoration Accent Bar",
    )
    add_text(
        slide,
        theme,
        kicker.upper(),
        1.15,
        1.32,
        7.8,
        0.32,
        size=11.5,
        color=theme["accent"],
        bold=True,
        name="Kicker",
    )
    title_size = 45 if len(title) <= 14 else (39 if len(title) <= 22 else 32)
    add_text(
        slide,
        theme,
        title,
        1.12,
        1.82,
        8.55,
        1.9,
        size=title_size,
        color=theme["dark_text"],
        bold=True,
        name="Title",
        line_spacing=0.98,
        valign=MSO_ANCHOR.MIDDLE,
    )
    if subtitle:
        add_text(
            slide,
            theme,
            subtitle,
            1.15,
            3.86,
            7.55,
            1.15,
            size=17,
            color=theme["dark_muted"],
            name="Subtitle",
            line_spacing=1.15,
        )
    if meta:
        add_text(
            slide,
            theme,
            meta,
            1.15,
            6.22,
            7.3,
            0.42,
            size=10.5,
            color=theme["dark_muted"],
            name="Meta",
            valign=MSO_ANCHOR.MIDDLE,
        )

    # Editorial side panel: one strong motif instead of scattered ornaments.
    add_rect(
        slide,
        SLIDE_W - 3.02,
        0,
        3.02,
        SLIDE_H,
        fill=theme["dark_surface"],
        name="Chrome Side Panel",
    )
    add_rect(
        slide,
        SLIDE_W - 2.42,
        1.28,
        0.055,
        4.94,
        fill=theme["accent"],
        name="Chrome Side Accent",
    )
    add_text(
        slide,
        theme,
        motif,
        10.5,
        2.75,
        2.1,
        1.4,
        size=26 if len(motif) <= 5 else 19,
        color=theme["dark_text"],
        bold=True,
        align=PP_ALIGN.CENTER,
        name="Chrome Motif",
        valign=MSO_ANCHOR.MIDDLE,
    )
    add_text(
        slide,
        theme,
        "→",
        10.62,
        4.05,
        1.85,
        0.6,
        size=28,
        color=theme["accent"],
        bold=True,
        align=PP_ALIGN.CENTER,
        name="Chrome Motif Arrow",
        valign=MSO_ANCHOR.MIDDLE,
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
        col = index // rows
        row = index % rows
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
    gap = 0.13
    row_h = min(1.28, (6.66 - top - gap * (len(items) - 1)) / len(items))
    total_h = len(items) * row_h + gap * (len(items) - 1)
    start_y = top + max(0.0, (6.66 - top - total_h) * 0.40)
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
                        "size": 10.5,
                        "color": theme["accent"],
                        "bold": True,
                    },
                    {
                        "text": "   " + title,
                        "size": 18 if len(items) <= 3 else 16,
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
                    "size": 12.5 if len(items) <= 3 else 11.5,
                    "color": theme["muted"],
                    "space_before": 6 if len(items) <= 3 else 4,
                    "line_spacing": 1.08,
                }
            )
        add_panel(
            slide,
            theme,
            paragraphs,
            MARGIN_X,
            y,
            CONTENT_W,
            row_h,
            fill=theme["surface"],
            line=theme["soft"],
            name=f"Point {index + 1}",
            text_anchor=MSO_ANCHOR.MIDDLE,
            margins=(0.30, 0.28, 0.12, 0.10),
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
    gap = 0.24
    avail = 6.66 - top
    card_w = (CONTENT_W - gap * (cols - 1)) / cols
    card_h = (avail - gap * (rows - 1)) / rows
    for index, card in enumerate(cards):
        if not isinstance(card, Mapping):
            card = {"title": str(card)}
        x = MARGIN_X + (index % cols) * (card_w + gap)
        y = top + (index // cols) * (card_h + gap)
        highlight = index == 0
        fill = theme["primary"] if highlight else theme["surface"]
        text_color = theme["on_primary"] if highlight else theme["text"]
        muted_color = theme["on_primary"] if highlight else theme["muted"]
        number_color = theme["on_primary"] if highlight else theme["accent"]
        number = str(card.get("number") or card.get("tag") or f"{index + 1:02d}")
        title = str(card.get("title") or "")
        body = str(card.get("text") or card.get("body") or "")
        if not title:
            raise OriginalDeckError(f"cards[{index}] requires title")
        title_size = 20 if cols <= 3 else 17.5
        if rows > 1:
            title_size = 16.5
        body_size = 13 if cols <= 3 else 11.5
        if rows > 1:
            body_size = 10.8
        paragraphs: list[dict[str, Any]] = [
            {
                "text": number,
                "size": 10.5,
                "color": number_color,
                "bold": True,
            },
            {
                "text": title,
                "size": title_size,
                "color": text_color,
                "bold": True,
                "space_before": 12 if rows == 1 else 7,
                "line_spacing": 0.98,
            },
        ]
        if body:
            paragraphs.append(
                {
                    "text": body,
                    "size": body_size,
                    "color": muted_color,
                    "space_before": 12 if rows == 1 else 6,
                    "line_spacing": 1.12,
                }
            )
        add_panel(
            slide,
            theme,
            paragraphs,
            x,
            y,
            card_w,
            card_h,
            fill=fill,
            line=None if highlight else theme["soft"],
            name=f"Card {index + 1}",
            margins=(0.24, 0.22, 0.24, 0.20),
            radius=0.065,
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
                "size": 20,
                "color": title_color,
                "bold": True,
                "space_after": 8,
                "line_spacing": 1.0,
            }
        )
    for index, item in enumerate(items):
        paragraphs.append(
            {
                "runs": [
                    {
                        "text": "—  ",
                        "size": 12.5,
                        "color": dash_color,
                        "bold": True,
                    },
                    {
                        "text": item,
                        "size": 12.8,
                        "color": body_color,
                    },
                ],
                "space_before": 10 if index else 2,
                "line_spacing": 1.12,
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
    gap = 0.34
    panel_w = (CONTENT_W - gap) / 2
    panel_h = 6.68 - top
    if comparison:
        add_panel(
            slide,
            theme,
            _side_paragraphs(
                theme,
                left_heading,
                left_items,
                title_color=theme["primary"],
                body_color=theme["text"],
                dash_color=theme["accent"],
            ),
            MARGIN_X,
            top,
            panel_w,
            panel_h,
            fill=theme["surface"],
            line=theme["soft"],
            name="Left Panel",
        )
        add_panel(
            slide,
            theme,
            _side_paragraphs(
                theme,
                right_heading,
                right_items,
                title_color=theme["on_primary"],
                body_color=theme["on_primary"],
                dash_color=theme["accent"],
            ),
            MARGIN_X + panel_w + gap,
            top,
            panel_w,
            panel_h,
            fill=theme["primary"],
            line=None,
            name="Right Panel",
        )
        add_circle(
            slide,
            SLIDE_W / 2 - 0.27,
            top + panel_h / 2 - 0.27,
            0.54,
            fill=theme["accent"],
            line=theme["bg"],
            name="Decoration VS",
            line_width=2.0,
        )
        add_text(
            slide,
            theme,
            "VS",
            SLIDE_W / 2 - 0.27,
            top + panel_h / 2 - 0.27,
            0.54,
            0.54,
            size=9.5,
            color=theme["on_accent"],
            bold=True,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE,
            name="Decoration VS Label",
        )
    else:
        for side_index, (heading, items, x) in enumerate(
            (
                (left_heading, left_items, MARGIN_X),
                (right_heading, right_items, MARGIN_X + panel_w + gap),
            )
        ):
            add_panel(
                slide,
                theme,
                _side_paragraphs(
                    theme,
                    heading,
                    items,
                    title_color=theme["primary"],
                    body_color=theme["text"],
                    dash_color=theme["accent"],
                ),
                x,
                top,
                panel_w,
                panel_h,
                fill=theme["surface"] if side_index == 0 else theme["soft"],
                line=theme["soft"],
                name=f"Column {side_index + 1}",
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
    gap = 0.24
    panel_w = (CONTENT_W - gap * (len(metrics) - 1)) / len(metrics)
    takeaway = str(data.get("takeaway") or "")
    panel_h = 2.6 if takeaway else 6.68 - top
    for index, metric in enumerate(metrics):
        if not isinstance(metric, Mapping):
            metric = {"value": str(metric)}
        value = str(metric.get("value") or "")
        label = str(metric.get("label") or "")
        note = str(metric.get("note") or metric.get("text") or "")
        if not value or not label:
            raise OriginalDeckError(f"metrics[{index}] requires value and label")
        value_size = 43 if len(value) <= 5 else (36 if len(value) <= 8 else 29)
        paragraphs: list[dict[str, Any]] = [
            {
                "text": value,
                "size": value_size,
                "color": theme["accent"] if index == 0 else theme["primary"],
                "bold": True,
                "line_spacing": 0.95,
            },
            {
                "text": label,
                "size": 14,
                "color": theme["text"],
                "bold": True,
                "space_before": 8,
            },
        ]
        if note:
            paragraphs.append(
                {
                    "text": note,
                    "size": 11.3,
                    "color": theme["muted"],
                    "space_before": 8,
                    "line_spacing": 1.08,
                }
            )
        add_panel(
            slide,
            theme,
            paragraphs,
            MARGIN_X + index * (panel_w + gap),
            top,
            panel_w,
            panel_h,
            fill=theme["surface"],
            line=theme["soft"],
            name=f"Metric {index + 1}",
            text_anchor=MSO_ANCHOR.MIDDLE,
            margins=(0.24, 0.22, 0.24, 0.18),
        )
    if takeaway:
        take_fill = theme["primary"] if theme_key != "tech" else theme["surface"]
        take_text = theme["on_primary"] if theme_key != "tech" else theme["text"]
        add_panel(
            slide,
            theme,
            [
                {
                    "text": takeaway,
                    "size": 14.5,
                    "color": take_text,
                    "bold": True,
                    "line_spacing": 1.08,
                }
            ],
            MARGIN_X,
            top + panel_h + 0.22,
            CONTENT_W,
            1.1,
            fill=take_fill,
            line=None,
            name="Takeaway",
            text_anchor=MSO_ANCHOR.MIDDLE,
            margins=(0.30, 0.28, 0.14, 0.12),
            radius=0.08,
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
                "size": 10.5,
                "color": theme["accent"],
                "bold": True,
            },
            {
                "text": title,
                "size": 17 if len(steps) <= 4 else 15.5,
                "color": theme["text"],
                "bold": True,
                "space_before": 10,
                "line_spacing": 1.0,
            },
        ]
        if body:
            paragraphs.append(
                {
                    "text": body,
                    "size": 12.2 if len(steps) <= 4 else 11,
                    "color": theme["muted"],
                    "space_before": 10,
                    "line_spacing": 1.12,
                }
            )
        add_panel(
            slide,
            theme,
            paragraphs,
            x,
            card_y,
            step_w,
            card_h,
            fill=theme["surface"],
            line=theme["soft"],
            name=f"Timeline Step {index + 1}",
            margins=(0.22, 0.20, 0.22, 0.18),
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
    title_size = 42 if len(title) <= 24 else (35 if len(title) <= 42 else 29)
    add_text(
        slide,
        theme,
        title,
        MARGIN_X,
        1.38,
        11.2,
        2.25,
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
        3.88,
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
            4.16,
            9.7,
            1.05,
            size=16,
            color=theme["muted"],
            name="Body",
            line_spacing=1.18,
        )
    accents = data.get("accents") or data.get("points") or []
    if isinstance(accents, list) and 1 <= len(accents) <= 3:
        gap = 0.32
        box_w = (CONTENT_W - gap * (len(accents) - 1)) / len(accents)
        y = 5.62
        for index, accent in enumerate(accents):
            if not isinstance(accent, Mapping):
                accent = {"label": str(accent)}
            label = str(accent.get("label") or accent.get("title") or "")
            note = str(accent.get("text") or accent.get("note") or "")
            paragraphs: list[dict[str, Any]] = [
                {
                    "text": label,
                    "size": 14.5,
                    "color": theme["text"],
                    "bold": True,
                }
            ]
            if note:
                paragraphs.append(
                    {
                        "text": note,
                        "size": 11.2,
                        "color": theme["muted"],
                        "space_before": 4,
                    }
                )
            add_rich_text(
                slide,
                theme,
                paragraphs,
                MARGIN_X + index * (box_w + gap),
                y,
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
    data: Mapping[str, Any],
) -> None:
    _hero_slide(slide, theme, data, closing=True)


def _render_cover(
    slide: Any,
    theme: Mapping[str, str],
    data: Mapping[str, Any],
) -> None:
    _hero_slide(slide, theme, data)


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


def original_deck_scaffold(theme_key: str = "consulting") -> dict[str, Any]:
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
            "metrics / timeline / comparison / statement / quote / closing。"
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


def _validate_spec(spec: Mapping[str, Any], allow_placeholders: bool = False) -> tuple[str, list[dict[str, Any]]]:
    theme_key = str(spec.get("theme") or "consulting")
    if theme_key not in THEMES:
        raise OriginalDeckError(
            f"unknown theme {theme_key!r}; choose from {', '.join(THEMES)}"
        )
    slides = spec.get("slides")
    if not isinstance(slides, list) or not slides:
        raise OriginalDeckError("slides must be a non-empty list")
    if len(slides) > 80:
        raise OriginalDeckError("original decks are limited to 80 slides")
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


def build_original_deck(
    spec_path: Path,
    output_path: Path,
    *,
    overwrite: bool = False,
    allow_placeholders: bool = False,
    report_path: Path | None = None,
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
    theme = THEMES[theme_key]
    deck_title = str(spec.get("title") or slides[0].get("title") or "Presentation")

    presentation = Presentation()
    presentation.slide_width = Inches(SLIDE_W)
    presentation.slide_height = Inches(SLIDE_H)
    blank = presentation.slide_layouts[6]
    renderers = {
        "cover": lambda slide, data: _render_cover(slide, theme, data),
        "agenda": lambda slide, data: _render_agenda(slide, theme, theme_key, data),
        "section": lambda slide, data: _render_section(slide, theme, data),
        "bullets": lambda slide, data: _render_bullets(slide, theme, theme_key, data),
        "cards": lambda slide, data: _render_cards(slide, theme, theme_key, data),
        "two-column": lambda slide, data: _render_two_column(
            slide, theme, theme_key, data
        ),
        "metrics": lambda slide, data: _render_metrics(slide, theme, theme_key, data),
        "timeline": lambda slide, data: _render_timeline(
            slide, theme, theme_key, data
        ),
        "comparison": lambda slide, data: _render_two_column(
            slide, theme, theme_key, data, comparison=True
        ),
        "statement": lambda slide, data: _render_statement(
            slide, theme, theme_key, data
        ),
        "quote": lambda slide, data: _render_quote(slide, theme, theme_key, data),
        "closing": lambda slide, data: _render_closing(slide, theme, data),
    }
    layout_counts: dict[str, int] = {}
    for index, data in enumerate(slides, start=1):
        slide = presentation.slides.add_slide(blank)
        _set_background(slide, theme["bg"])
        layout = str(data["layout"])
        renderers[layout](slide, data)
        if layout not in {"cover", "section", "quote", "closing"}:
            _footer(
                slide,
                theme,
                theme_key,
                deck_title,
                index,
                len(slides),
                dark=_is_dark_theme(theme_key),
            )
        layout_counts[layout] = layout_counts.get(layout, 0) + 1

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
        "theme_label": theme["label"],
        "slides_written": len(slides),
        "layouts": layout_counts,
        "spec": str(spec_path),
        "next": (
            "Run auto-plan on the output deck, review the generated motion.json, "
            "then apply and validate."
        ),
        "visual_validation_note": (
            "python-pptx structure and layout geometry are deterministic; "
            "font substitution and final appearance still belong in a desktop "
            "PowerPoint/WPS visual check (none is available in this environment)."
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
