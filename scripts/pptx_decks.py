#!/usr/bin/env python3
"""Template-backed deck creation for motion-ppt.

This module adds the "make a static PPT first" layer: discover template packs,
analyze user-provided PPTX files, scaffold ``edits.json``, replace text without
changing layout, report capacity warnings, and prune to selected slides.

The editing/capacity approach is adapted from GordenPPTSkill's MIT-licensed
``build_pptx.py`` and ``compute_capacity.py``. Template visual assets carry
the separate non-commercial notice documented in THIRD_PARTY_NOTICES.md.
"""
from __future__ import annotations

import copy
import hashlib
import json
import math
import os
import re
import shutil
import time
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable, Mapping, Sequence

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_AUTO_SIZE


ROOT = Path(__file__).resolve().parents[1]
BUILTIN_LIBRARY = ROOT / "templates" / "library"
EMU_PER_CM = 360000
PT_PER_CM = 28.3465
A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


class DeckError(ValueError):
    """User-facing template, composition, or text-edit error."""


@dataclass
class ResolvedTemplate:
    slug: str
    name: str
    template_path: Path
    detail_path: Path | None
    intro_path: Path | None
    preview_path: Path | None
    directory: Path | None
    source: str


# ---------------------------------------------------------------------------
# Template library discovery
# ---------------------------------------------------------------------------


def _read_json(path: Path) -> dict[str, Any]:
    try:
        value = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise DeckError(f"cannot read JSON {path}: {exc}") from exc
    if not isinstance(value, dict):
        raise DeckError(f"JSON root must be an object: {path}")
    return value


def _library_roots(libraries: Iterable[Path | str] | None = None) -> list[Path]:
    roots: list[Path] = []
    for raw in libraries or []:
        path = Path(raw).expanduser()
        if not path.is_dir():
            raise DeckError(f"template library directory not found: {path}")
        roots.append(path.resolve())
    env_value = os.environ.get("MOTION_PPT_TEMPLATE_LIBRARIES", "")
    for chunk in env_value.split(os.pathsep):
        if not chunk.strip():
            continue
        path = Path(chunk).expanduser()
        if path.is_dir():
            roots.append(path.resolve())
    if BUILTIN_LIBRARY.is_dir():
        roots.append(BUILTIN_LIBRARY.resolve())
    unique: list[Path] = []
    seen: set[str] = set()
    for root in roots:
        key = os.path.normcase(str(root))
        if key not in seen:
            seen.add(key)
            unique.append(root)
    return unique


def _pack_dirs_in_root(root: Path) -> list[Path]:
    if (root / "template.pptx").is_file():
        return [root]
    result = [
        child
        for child in sorted(root.iterdir(), key=lambda p: p.name.casefold())
        if child.is_dir() and (child / "template.pptx").is_file()
    ]
    # Also accept a full skill root such as .../GordenPPTSkill.
    nested = root / "templates"
    if not result and nested.is_dir():
        result = [
            child
            for child in sorted(nested.iterdir(), key=lambda p: p.name.casefold())
            if child.is_dir() and (child / "template.pptx").is_file()
        ]
    return result


def _detail_for_pack(pack_dir: Path, template_path: Path) -> dict[str, Any] | None:
    detail_path = pack_dir / "detail.json"
    if not detail_path.is_file():
        return None
    detail = _read_json(detail_path)
    source_name = str(detail.get("source_pptx") or "")
    if template_path.name == source_name or template_path.name == "template.pptx":
        return detail
    return None


def _resolve_pack_dir(pack_dir: Path, source_root: Path | None) -> ResolvedTemplate:
    template_path = pack_dir / "template.pptx"
    if not template_path.is_file():
        raise DeckError(f"template pack has no template.pptx: {pack_dir}")
    detail_path = pack_dir / "detail.json"
    detail = _detail_for_pack(pack_dir, template_path) if detail_path.is_file() else None
    slug = str(detail.get("slug")) if detail and detail.get("slug") else pack_dir.name
    name = str(detail.get("name")) if detail and detail.get("name") else slug
    if source_root is not None:
        try:
            pack_dir.resolve().relative_to(BUILTIN_LIBRARY.resolve())
            source = "builtin"
        except ValueError:
            source = "external"
    else:
        source = "directory"
    return ResolvedTemplate(
        slug=slug,
        name=name,
        template_path=template_path.resolve(),
        detail_path=detail_path.resolve() if detail is not None else None,
        intro_path=(pack_dir / "intro.md").resolve()
        if (pack_dir / "intro.md").is_file()
        else None,
        preview_path=(pack_dir / "preview.png").resolve()
        if (pack_dir / "preview.png").is_file()
        else None,
        directory=pack_dir.resolve(),
        source=source,
    )


def _slugify(text: str) -> str:
    ascii_slug = re.sub(r"[^a-zA-Z0-9]+", "-", text).strip("-").lower()
    if ascii_slug:
        return ascii_slug[:64]
    digest = hashlib.sha1(text.encode("utf-8")).hexdigest()[:8]
    return f"custom-{digest}"


def resolve_template(
    spec: str | Path, libraries: Iterable[Path | str] | None = None
) -> ResolvedTemplate:
    """Resolve a built-in slug, external pack slug, pack directory, or .pptx."""
    path = Path(spec).expanduser()
    if path.exists():
        path = path.resolve()
        if path.is_dir():
            return _resolve_pack_dir(path, None)
        if path.suffix.lower() != ".pptx":
            raise DeckError(f"template must be a .pptx file or pack directory: {path}")
        detail_path = path.with_name("detail.json")
        detail = None
        if detail_path.is_file():
            candidate = _read_json(detail_path)
            if str(candidate.get("source_pptx") or "") == path.name:
                detail = candidate
        slug = str(detail.get("slug")) if detail and detail.get("slug") else _slugify(path.stem)
        name = str(detail.get("name")) if detail and detail.get("name") else path.stem
        return ResolvedTemplate(
            slug=slug,
            name=name,
            template_path=path,
            detail_path=detail_path.resolve() if detail is not None else None,
            intro_path=path.with_name("intro.md").resolve()
            if path.with_name("intro.md").is_file() and detail is not None
            else None,
            preview_path=path.with_name("preview.png").resolve()
            if path.with_name("preview.png").is_file() and detail is not None
            else None,
            directory=path.parent if detail is not None else None,
            source="file",
        )

    needle = str(spec).strip()
    available: list[str] = []
    for root in _library_roots(libraries):
        for pack_dir in _pack_dirs_in_root(root):
            resolved = _resolve_pack_dir(pack_dir, root)
            available.append(resolved.slug)
            if resolved.slug.casefold() == needle.casefold() or (
                pack_dir.name.casefold() == needle.casefold()
            ):
                return resolved
    sample = ", ".join(sorted(dict.fromkeys(available))[:12])
    raise DeckError(
        f"template {needle!r} was not found. Available examples: {sample}. "
        "Pass a .pptx path or add --library DIR."
    )


def _read_intro(resolved: ResolvedTemplate, detail: Mapping[str, Any] | None = None) -> str:
    if resolved.intro_path and resolved.intro_path.is_file():
        return resolved.intro_path.read_text(encoding="utf-8").strip()
    if detail:
        roles = detail.get("page_roles") or {}
        parts = [
            f"# {detail.get('name') or resolved.slug}",
            "",
            f"- 模板标识：`{detail.get('slug') or resolved.slug}`",
            f"- 页数：{detail.get('slide_count', '?')}",
            f"- 画幅：{detail.get('aspect', '?')}",
        ]
        if roles:
            parts.append(
                "- 页面角色："
                + "；".join(f"{key}={len(value)}" for key, value in roles.items())
            )
        return "\n".join(parts)
    return f"# {resolved.name}\n\n- 模板标识：`{resolved.slug}`"


def format_template_list(entries: Sequence[Mapping[str, Any]]) -> str:
    if not entries:
        return "No templates found."
    lines = [
        "slug | pages | animated pages | source | name",
        "-----|------:|---------------:|--------|-----",
    ]
    for entry in entries:
        lines.append(
            f"{entry['slug']} | {entry.get('slide_count', '?')} | "
            f"{entry.get('animated_pages', 0)} | {entry.get('source', '?')} | "
            f"{entry.get('name', '')}"
        )
    return "\n".join(lines)


def _count_animated_pages(path: Path) -> int:
    try:
        with zipfile.ZipFile(path) as package:
            parts = [
                name
                for name in package.namelist()
                if re.fullmatch(r"ppt/slides/slide\d+\.xml", name)
            ]
            return sum(
                1 for name in parts if b"<p:timing" in package.read(name)
            )
    except (OSError, zipfile.BadZipFile):
        return 0


def list_templates(
    libraries: Iterable[Path | str] | None = None,
) -> list[dict[str, Any]]:
    entries: list[dict[str, Any]] = []
    seen: set[str] = set()
    for root in _library_roots(libraries):
        for pack_dir in _pack_dirs_in_root(root):
            resolved = _resolve_pack_dir(pack_dir, root)
            if resolved.slug in seen:
                continue
            seen.add(resolved.slug)
            detail = (
                _read_json(resolved.detail_path)
                if resolved.detail_path and resolved.detail_path.is_file()
                else None
            )
            slide_count = (
                detail.get("slide_count")
                if detail and detail.get("slide_count")
                else len(Presentation(resolved.template_path).slides)
            )
            entries.append(
                {
                    "slug": resolved.slug,
                    "name": resolved.name,
                    "slide_count": slide_count,
                    "animated_pages": _count_animated_pages(resolved.template_path),
                    "source": resolved.source,
                    "style": detail.get("style") if detail else None,
                    "theme_colors": detail.get("theme_colors", []) if detail else [],
                    "aspect": detail.get("aspect") if detail else None,
                    "template_path": str(resolved.template_path),
                    "detail_path": str(resolved.detail_path) if resolved.detail_path else None,
                    "intro_path": str(resolved.intro_path) if resolved.intro_path else None,
                    "preview_path": str(resolved.preview_path) if resolved.preview_path else None,
                }
            )
    return entries


def _parse_slide_selection(
    value: str | Sequence[int] | None,
    slide_count: int,
    *,
    dedupe: bool = True,
) -> list[int] | None:
    if value is None:
        return None
    numbers: list[int] = []
    if isinstance(value, str):
        for chunk in value.split(","):
            chunk = chunk.strip()
            if not chunk:
                continue
            if "-" in chunk:
                left, right = chunk.split("-", 1)
                try:
                    start, end = int(left), int(right)
                except ValueError as exc:
                    raise DeckError(f"invalid slide range: {chunk!r}") from exc
                if start > end:
                    raise DeckError(f"descending slide range is not allowed: {chunk!r}")
                numbers.extend(range(start, end + 1))
            else:
                try:
                    numbers.append(int(chunk))
                except ValueError as exc:
                    raise DeckError(f"invalid slide number: {chunk!r}") from exc
    else:
        for item in value:
            if isinstance(item, bool) or not isinstance(item, int):
                raise DeckError(f"slide numbers must be integers, got {item!r}")
            numbers.append(item)
    result = list(dict.fromkeys(numbers)) if dedupe else numbers
    for number in result:
        if number < 1 or number > slide_count:
            raise DeckError(f"slide {number} is outside the deck range 1..{slide_count}")
    return result


# ---------------------------------------------------------------------------
# Text geometry / capacity helpers (adapted from GordenPPTSkill)
# ---------------------------------------------------------------------------


def visual_width(text: str) -> float:
    width = 0.0
    for char in text:
        if (
            "\u4e00" <= char <= "\u9fff"
            or "\u3000" <= char <= "\u303f"
            or "\uff00" <= char <= "\uffef"
        ):
            width += 1.0
        elif char == " ":
            width += 0.35
        elif char.isascii():
            width += 0.5
        else:
            width += 0.8
    return width


def capacity_for(
    width_cm: float, height_cm: float, size_pt: float, wrap: bool
) -> tuple[int, int, int]:
    h_margin_cm = 0.25
    v_margin_cm = 0.08
    tolerance = 1.2
    usable_w_pt = max(0.0, (width_cm - h_margin_cm)) * PT_PER_CM
    usable_h_pt = max(0.0, (height_cm - v_margin_cm)) * PT_PER_CM
    if size_pt <= 0:
        size_pt = 14.0
    chars_per_line = max(1, math.floor(usable_w_pt / size_pt))
    max_lines = 1 if not wrap else max(1, math.floor(usable_h_pt / size_pt))
    max_chars = max(1, math.floor(chars_per_line * max_lines * tolerance))
    return chars_per_line, max_lines, max_chars


def check_overflow(new_text: str, meta: Mapping[str, Any]) -> tuple[bool, str]:
    if meta.get("capacity_unknown"):
        return True, ""
    cpl = meta.get("chars_per_line")
    max_lines = meta.get("max_lines")
    cap = meta.get("max_chars")
    if not cpl or not max_lines or not cap:
        return True, ""
    total_vw = visual_width(new_text.replace("\n", ""))
    if total_vw <= cap:
        return True, ""
    needed = sum(
        max(1, math.ceil(visual_width(segment) / cpl))
        for segment in (new_text.split("\n") or [new_text])
    )
    font_size = meta.get("font_size_pt")
    message = (
        f"视觉宽度 {total_vw:.0f} > 容量 {cap} "
        f"(约需 {needed} 行 / 可容 {max_lines} 行, "
        f"{font_size}pt, 每行≈{cpl}字)"
    )
    if meta.get("autofit"):
        return True, "AUTOFIT " + message
    return False, message


def _iter_shapes(shapes: Iterable[Any]) -> Iterable[Any]:
    for shape in shapes:
        yield shape
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _iter_shapes(shape.shapes)


def _find_shape(shapes: Iterable[Any], shape_id: int) -> Any | None:
    for shape in shapes:
        if shape.shape_id == shape_id:
            return shape
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            found = _find_shape(shape.shapes, shape_id)
            if found is not None:
                return found
    return None


def _def_rpr_size_from_list_style(element: Any, level: int) -> float | None:
    if element is None:
        return None
    list_style = element.find(f"{A_NS}lstStyle")
    if list_style is None:
        tx_body = element.find(f".//{A_NS}txBody")
        if tx_body is not None:
            list_style = tx_body.find(f"{A_NS}lstStyle")
    if list_style is None:
        return None
    level_node = list_style.find(f"{A_NS}lvl{level + 1}pPr")
    if level_node is None:
        return None
    default_rpr = level_node.find(f"{A_NS}defRPr")
    if default_rpr is not None and default_rpr.get("sz"):
        return int(default_rpr.get("sz")) / 100.0
    return None


def _master_text_style_size(master: Any, ph_type: Any, level: int) -> float | None:
    tx_styles = master._element.find(f"{A_NS}txStyles")
    if tx_styles is None:
        return None
    type_text = str(ph_type) if ph_type is not None else ""
    if "TITLE" in type_text or "CENTER_TITLE" in type_text or "ctrTitle" in type_text.lower():
        bucket = "titleStyle"
    elif "BODY" in type_text or "SUBTITLE" in type_text or "OBJECT" in type_text:
        bucket = "bodyStyle"
    else:
        bucket = "otherStyle"
    style = tx_styles.find(f"{A_NS}{bucket}")
    if style is None:
        return None
    level_node = style.find(f"{A_NS}lvl{level + 1}pPr")
    if level_node is None:
        return None
    default_rpr = level_node.find(f"{A_NS}defRPr")
    if default_rpr is not None and default_rpr.get("sz"):
        return int(default_rpr.get("sz")) / 100.0
    return None


def _resolve_font_size(shape: Any, paragraph: Any, slide: Any) -> float:
    run_sizes = [
        run.font.size.pt
        for run in paragraph.runs
        if getattr(run.font, "size", None) is not None
    ]
    if run_sizes:
        return max(run_sizes)
    try:
        if paragraph.font.size is not None:
            return paragraph.font.size.pt
    except Exception:
        pass
    level = getattr(paragraph, "level", 0) or 0
    ph_type = None
    ph_idx = None
    try:
        if shape.is_placeholder:
            ph_type = shape.placeholder_format.type
            ph_idx = shape.placeholder_format.idx
    except Exception:
        pass
    if ph_idx is not None:
        layout = slide.slide_layout
        master = layout.slide_master
        for container in (layout, master):
            try:
                for placeholder in container.placeholders:
                    if placeholder.placeholder_format.idx == ph_idx:
                        size = _def_rpr_size_from_list_style(
                            placeholder._element, level
                        )
                        if size:
                            return size
            except Exception:
                pass
        size = _master_text_style_size(master, ph_type, level)
        if size:
            return size
    try:
        height_cm = shape.height / EMU_PER_CM
        return max(10.0, min(40.0, height_cm * PT_PER_CM / 1.4))
    except Exception:
        return 14.0


def _slot_capacity(
    shape: Any, paragraph: Any, slide: Any, text_frame: Any
) -> dict[str, Any]:
    try:
        width_cm = shape.width / EMU_PER_CM
        height_cm = shape.height / EMU_PER_CM
    except Exception:
        return {"capacity_unknown": True}
    if width_cm < 1.0 or height_cm < 0.3:
        return {
            "box_cm": [round(width_cm, 2), round(height_cm, 2)],
            "capacity_unknown": True,
        }
    size_pt = round(_resolve_font_size(shape, paragraph, slide) * 2) / 2
    wrap_value = getattr(text_frame, "word_wrap", None)
    wrap = True if wrap_value is None else bool(wrap_value)
    autofit = False
    try:
        autofit = text_frame.auto_size == MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    except Exception:
        pass
    cpl, max_lines, max_chars = capacity_for(width_cm, height_cm, size_pt, wrap)
    return {
        "box_cm": [round(width_cm, 2), round(height_cm, 2)],
        "font_size_pt": size_pt,
        "wrap": wrap,
        "autofit": autofit,
        "chars_per_line": cpl,
        "max_lines": max_lines,
        "max_chars": max_chars,
    }


def _position_label(shape: Any, slide_width: int, slide_height: int) -> str:
    try:
        x_ratio = float(shape.left) / max(1, slide_width)
        y_ratio = float(shape.top) / max(1, slide_height)
    except Exception:
        return "位置未知"
    horizontal = "左侧" if x_ratio < 1 / 3 else ("右侧" if x_ratio > 2 / 3 else "居中")
    vertical = "顶部" if y_ratio < 1 / 3 else ("底部" if y_ratio > 2 / 3 else "中部")
    return f"{vertical}·{horizontal}"


# ---------------------------------------------------------------------------
# Analyze arbitrary PPTX as a template
# ---------------------------------------------------------------------------


def _guess_role(
    slide_number: int, slide_count: int, text: str, slot_count: int
) -> str:
    folded = re.sub(r"\s+", " ", text).strip().casefold()
    promo_tokens = ("稻壳儿", "获取更多模板", "模板下载", "更多精美模板", "www.wps")
    ending_tokens = ("感谢聆听", "感谢观看", "谢谢观看", "谢谢大家", "thank you", "q&a")
    agenda_tokens = ("目录", "contents", "agenda", "本期内容")
    if any(token in folded for token in promo_tokens):
        return "template_promo"
    if any(token in folded for token in ending_tokens) and len(folded) < 120:
        return "ending"
    if any(token in folded for token in agenda_tokens) and len(folded) < 180 and slot_count <= 10:
        return "agenda"
    if slide_number == 1 and len(folded) < 160 and slot_count <= 8:
        return "cover"
    if slide_count > 2 and slide_number == slide_count and len(folded) < 80:
        return "ending"
    return "content"


def analyze_presentation(
    pptx_path: Path,
    *,
    slug: str | None = None,
    name: str | None = None,
    source_name: str | None = None,
) -> dict[str, Any]:
    """Create a Gorden-compatible ``detail.json`` for an arbitrary PPTX."""
    pptx_path = Path(pptx_path).expanduser()
    if not pptx_path.is_file():
        raise DeckError(f"PPTX file not found: {pptx_path}")
    try:
        presentation = Presentation(pptx_path)
    except Exception as exc:
        raise DeckError(f"cannot open PPTX {pptx_path}: {exc}") from exc

    slide_width = int(presentation.slide_width)
    slide_height = int(presentation.slide_height)
    width_cm = round(slide_width / EMU_PER_CM, 2)
    height_cm = round(slide_height / EMU_PER_CM, 2)
    aspect = "16:9" if abs(slide_width / max(1, slide_height) - 16 / 9) < 0.03 else (
        f"{slide_width / max(1, slide_height):.2f}:1"
    )

    pages: list[dict[str, Any]] = []
    page_roles: dict[str, list[int]] = {
        "cover": [],
        "agenda": [],
        "section_divider": [],
        "content": [],
        "ending": [],
        "template_promo": [],
    }
    data_charts: list[dict[str, Any]] = []
    skip_pages: list[int] = []
    sizes_seen: dict[float, int] = {}
    detected_fonts: set[str] = set()
    slide_count = len(presentation.slides)
    role_use_for = {
        "cover": "封面/主题与副标题",
        "agenda": "目录/章节导航",
        "section_divider": "章节扉页",
        "content": "正文内容页",
        "ending": "结束/致谢页",
        "template_promo": "模板宣传页，通常跳过",
    }

    for slide_number, slide in enumerate(presentation.slides, start=1):
        text_slots: list[dict[str, Any]] = []
        all_text: list[str] = []
        top_shapes = list(slide.shapes)
        for shape in _iter_shapes(slide.shapes):
            if getattr(shape, "has_chart", False):
                try:
                    chart = shape.chart
                    plots = list(chart.plots)
                    category_count = len(plots[0].categories) if plots else 0
                    data_charts.append(
                        {
                            "slide_number": slide_number,
                            "shape_id": int(shape.shape_id),
                            "chart_type": str(chart.chart_type).split()[0],
                            "max_categories": category_count,
                            "series_count": len(chart.series),
                            "guidance": "可用 edits[].chart_data 更新类别与系列数值。",
                        }
                    )
                except Exception:
                    pass
            if not getattr(shape, "has_text_frame", False):
                continue
            text_frame = shape.text_frame
            for paragraph_index, paragraph in enumerate(text_frame.paragraphs):
                runs = list(paragraph.runs)
                current_text = "".join(run.text for run in runs)
                if not current_text and hasattr(paragraph, "text"):
                    current_text = paragraph.text
                if not current_text.strip():
                    continue
                all_text.append(current_text)
                slot_id = f"s{slide_number}_sh{shape.shape_id}_p{paragraph_index}"
                meta: dict[str, Any] = {
                    "slot_id": slot_id,
                    "role": getattr(shape, "name", "") or "文本",
                    "position": _position_label(shape, slide_width, slide_height),
                    "address": {
                        "shape_id": int(shape.shape_id),
                        "paragraph": paragraph_index,
                    },
                    "current_text": current_text,
                    "editable": True,
                    "guidance": (
                        "可改写整段；默认保留该段首个 run 的字体/字号/颜色。"
                        "需要精确保留同段多 run 样式时，可把 address 细化为 run 并生成独立 edit。"
                    ),
                }
                meta.update(_slot_capacity(shape, paragraph, slide, text_frame))
                for run in runs:
                    if getattr(run.font, "name", None):
                        detected_fonts.add(str(run.font.name))
                text_slots.append(meta)
                size = meta.get("font_size_pt")
                if size:
                    sizes_seen[size] = sizes_seen.get(size, 0) + 1

        joined_text = " ".join(all_text)
        role = _guess_role(slide_number, slide_count, joined_text, len(text_slots))
        page_roles.setdefault(role, []).append(slide_number)
        if role == "template_promo":
            skip_pages.append(slide_number)
        title_slot_id = None
        if text_slots:
            title_slot = max(
                text_slots,
                key=lambda slot: (
                    float(slot.get("font_size_pt") or 0),
                    -int(slot["address"].get("paragraph", 0)),
                ),
            )
            title_slot_id = title_slot["slot_id"]
        pages.append(
            {
                "slide_number": slide_number,
                "role": role,
                "layout": f"{len(top_shapes)} 个顶层形状，{len(text_slots)} 个文本段落",
                "use_for": role_use_for.get(role, "正文内容页"),
                "cautions": [],
                "text_slots": text_slots,
                "title_slot_id": title_slot_id,
                "body_slot_ids": [
                    slot["slot_id"]
                    for slot in text_slots
                    if slot["slot_id"] != title_slot_id
                ],
                "decorative_slot_ids": [],
                "text_density": (
                    "low" if len(text_slots) <= 3 else ("medium" if len(text_slots) <= 8 else "high")
                ),
            }
        )

    ranked_sizes = sorted(sizes_seen.items(), key=lambda item: -item[0])
    size_to_level = {size: index + 1 for index, (size, _) in enumerate(ranked_sizes)}
    type_scale = [
        {"level": index + 1, "size_pt": size, "slot_count": count}
        for index, (size, count) in enumerate(ranked_sizes)
    ]
    for page in pages:
        for slot in page["text_slots"]:
            size = slot.get("font_size_pt")
            if size in size_to_level:
                slot["level"] = size_to_level[size]

    recommended: list[int] = []
    if page_roles["cover"]:
        recommended.append(page_roles["cover"][0])
    content_pages = [n for n in range(1, slide_count + 1) if n not in skip_pages]
    for number in content_pages:
        if len(recommended) >= 6:
            break
        if number not in recommended:
            recommended.append(number)
    if page_roles["ending"] and page_roles["ending"][-1] not in recommended:
        recommended.append(page_roles["ending"][-1])

    display_name = name or pptx_path.stem
    effective_slug = slug or _slugify(pptx_path.stem)
    return {
        "$schema": "ppt-template-detail/v1",
        "slug": effective_slug,
        "name": display_name,
        "source_pptx": source_name or pptx_path.name,
        "slide_count": slide_count,
        "slide_size_cm": [width_cm, height_cm],
        "aspect": aspect,
        "style": "user-template",
        "theme_colors": [],
        "fonts": {"detected": sorted(detected_fonts)},
        "editing_rules": [
            "保留形状的位置、尺寸、颜色、字体与字号，只替换文本。",
            "max_chars 是软参考；优先重写为完整、精炼的句子，禁止用省略号硬截断。",
            "同一字号层级的标题保持模板原字号，不逐处缩小字号。",
            "原生图表可用 chart_data 更新；装饰形状不会随文字自动改变比例。",
        ],
        "shape_caution_pages": [],
        "data_charts": data_charts,
        "skip_pages": skip_pages,
        "page_roles": page_roles,
        "recommended_pages_for_short_deck": recommended,
        "pages": pages,
        "type_scale": type_scale,
        "analysis_note": (
            "由 pptx_decks.analyze_presentation 自动生成。页面角色与容量为启发式结果，"
            "重要演示请结合预览检查；可编辑 detail.json 修正角色、标题槽或 guidance。"
        ),
    }


def _template_detail(
    resolved: ResolvedTemplate, detail_override: Path | None = None
) -> dict[str, Any]:
    if detail_override is not None:
        path = Path(detail_override).expanduser()
        if not path.is_file():
            raise DeckError(f"detail JSON not found: {path}")
        return _read_json(path)
    if resolved.detail_path and resolved.detail_path.is_file():
        return _read_json(resolved.detail_path)
    return analyze_presentation(
        resolved.template_path,
        slug=resolved.slug,
        name=resolved.name,
    )


def template_detail(
    spec: str | Path,
    *,
    libraries: Iterable[Path | str] | None = None,
    slides: str | Sequence[int] | None = None,
) -> tuple[ResolvedTemplate, dict[str, Any], str]:
    resolved = resolve_template(spec, libraries)
    detail = _template_detail(resolved)
    intro = _read_intro(resolved, detail)
    if slides is not None:
        selected = _parse_slide_selection(slides, int(detail.get("slide_count", 0)))
        selected_set = set(selected or [])
        detail = copy.deepcopy(detail)
        detail["pages"] = [
            page for page in detail.get("pages", []) if page.get("slide_number") in selected_set
        ]
    return resolved, detail, intro


def format_template_detail(
    resolved: ResolvedTemplate,
    detail: Mapping[str, Any],
    intro: str,
    *,
    slides_was_given: bool = False,
) -> str:
    lines = [
        f"Template: {resolved.slug} — {resolved.name}",
        f"Source: {resolved.source} | {detail.get('slide_count', '?')} slides | "
        f"aspect {detail.get('aspect', '?')}",
        f"Path: {resolved.template_path}",
    ]
    if resolved.preview_path:
        lines.append(f"Preview: {resolved.preview_path}")
    lines.extend(["", intro, ""])
    pages = detail.get("pages", [])
    if not slides_was_given:
        lines.append("Pages (use --slides N,M to see slot details):")
        for page in pages:
            slots = page.get("text_slots", [])
            editable = sum(1 for slot in slots if slot.get("editable", True))
            title = page.get("title_slot_id") or "-"
            lines.append(
                f"  {page.get('slide_number'):>2} [{page.get('role', '?'):<15}] "
                f"slots {editable}/{len(slots)} title={title} | {page.get('use_for', '')}"
            )
    else:
        lines.append("Selected page slot details:")
        for page in pages:
            lines.append(
                f"\nSlide {page.get('slide_number')} [{page.get('role', '?')}] "
                f"{page.get('use_for', '')}"
            )
            if page.get("cautions"):
                lines.append("  cautions: " + "；".join(page["cautions"]))
            for slot in page.get("text_slots", []):
                capacity = slot.get("max_chars")
                level = slot.get("level")
                editable = slot.get("editable", True)
                lines.append(
                    f"  - {slot.get('slot_id')} | editable={editable} | "
                    f"max≈{capacity} | L{level} | current={slot.get('current_text', '')!r}"
                )
                if slot.get("guidance"):
                    lines.append(f"      {slot['guidance']}")
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# edits scaffold, build, template pack extraction
# ---------------------------------------------------------------------------


def scaffold_edits(
    template_spec: str | Path,
    output_path: Path,
    *,
    slides: str | Sequence[int] | None = None,
    libraries: Iterable[Path | str] | None = None,
    detail_override: Path | None = None,
    overwrite: bool = False,
) -> dict[str, Any]:
    resolved = resolve_template(template_spec, libraries)
    detail = _template_detail(resolved, detail_override)
    page_count = int(detail.get("slide_count") or len(Presentation(resolved.template_path).slides))
    if slides is None:
        recommended = detail.get("recommended_pages_for_short_deck") or []
        selected = _parse_slide_selection(recommended, page_count) if recommended else list(range(1, page_count + 1))
    else:
        selected = _parse_slide_selection(slides, page_count)
    if selected is None:
        selected = list(range(1, page_count + 1))
    if len(selected) != len(set(selected)):
        raise DeckError("selected_slides must be unique")
    page_by_number = {
        int(page["slide_number"]): page for page in detail.get("pages", [])
    }
    edits: list[dict[str, Any]] = []
    for number in selected:
        page = page_by_number.get(number)
        if page is None:
            continue
        for slot in page.get("text_slots", []):
            if slot.get("editable", True) is False:
                continue
            entry: dict[str, Any] = {
                "slide": number,
                "slot_id": slot.get("slot_id"),
                "new_text": slot.get("current_text", ""),
                "current_text": slot.get("current_text", ""),
                "role": slot.get("role", ""),
                "address": copy.deepcopy(slot.get("address", {})),
                "_todo": True,
            }
            for key in ("max_chars", "guidance", "level"):
                if key in slot:
                    entry[key] = slot[key]
            edits.append(entry)
    spec = {
        "$schema": "ppt-edit-spec/v1",
        "_help": (
            "把每个 new_text 改成最终文案；全部完成后删除 _todo。"
            "max_chars 是软参考，不要为凑长度使用省略号截断，也不要自行缩小同级字号。"
        ),
        "template_slug": resolved.slug,
        "selected_slides": selected,
        "edits": edits,
    }
    output_path = Path(output_path).expanduser()
    if output_path.exists() and not overwrite:
        raise DeckError(f"{output_path} already exists; pass --overwrite to replace it")
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(
        json.dumps(spec, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    return spec


def _replace_paragraph(shape: Any, address: Mapping[str, Any], new_text: str) -> tuple[str, str | None]:
    if not getattr(shape, "has_text_frame", False):
        raise DeckError(f"shape {shape.shape_id} has no text frame")
    paragraph_index = address.get("paragraph", 0)
    if (
        isinstance(paragraph_index, bool)
        or not isinstance(paragraph_index, int)
        or paragraph_index < 0
    ):
        raise DeckError(f"invalid paragraph index: {paragraph_index!r}")
    paragraphs = list(shape.text_frame.paragraphs)
    if paragraph_index >= len(paragraphs):
        raise DeckError(
            f"shape {shape.shape_id}: paragraph {paragraph_index} out of range "
            f"(have {len(paragraphs)})"
        )
    paragraph = paragraphs[paragraph_index]
    runs = list(paragraph.runs)
    if not runs:
        raise DeckError(f"shape {shape.shape_id} paragraph {paragraph_index} has no runs")
    run_index = address.get("run")
    if run_index is None:
        current = "".join(run.text for run in runs)
        runs[0].text = new_text
        for run in runs[1:]:
            run.text = ""
        return current, None
    if isinstance(run_index, bool) or not isinstance(run_index, int) or run_index < 0:
        raise DeckError(f"invalid run index: {run_index!r}")
    if run_index >= len(runs):
        raise DeckError(
            f"shape {shape.shape_id} paragraph {paragraph_index}: run {run_index} "
            f"out of range (have {len(runs)})"
        )
    current = runs[run_index].text
    runs[run_index].text = new_text
    return current, f"run {run_index}"


def _apply_chart_edit(
    shape: Any, edit: Mapping[str, Any]
) -> dict[str, Any]:
    if not getattr(shape, "has_chart", False):
        raise DeckError(f"shape {shape.shape_id} is not a native PowerPoint chart")
    chart = shape.chart
    result: dict[str, Any] = {"shape_id": int(shape.shape_id)}
    chart_data = edit.get("chart_data")
    if chart_data is not None:
        if not isinstance(chart_data, Mapping):
            raise DeckError("chart_data must be an object")
        categories = chart_data.get("categories")
        series = chart_data.get("series")
        if not isinstance(categories, list) or not categories:
            raise DeckError("chart_data.categories must be a non-empty list")
        if not isinstance(series, list) or not series:
            raise DeckError("chart_data.series must be a non-empty list")
        data = CategoryChartData()
        data.categories = [str(item) for item in categories]
        for index, item in enumerate(series, start=1):
            if not isinstance(item, Mapping):
                raise DeckError(f"chart_data.series[{index - 1}] must be an object")
            name = str(item.get("name", f"Series {index}"))
            values = item.get("values")
            if not isinstance(values, list) or len(values) != len(categories):
                raise DeckError(
                    f"chart_data.series[{index - 1}].values must have "
                    f"{len(categories)} values"
                )
            try:
                numeric = [float(value) for value in values]
            except (TypeError, ValueError) as exc:
                raise DeckError(
                    f"chart_data.series[{index - 1}].values contains a non-number"
                ) from exc
            data.add_series(name, numeric)
        try:
            chart.replace_data(data)
        except Exception as exc:
            raise DeckError(
                f"could not replace chart data on shape {shape.shape_id}: {exc}"
            ) from exc
        result["chart_data_updated"] = True
    chart_title = edit.get("chart_title")
    if chart_title is not None:
        if not isinstance(chart_title, str):
            raise DeckError("chart_title must be a string")
        try:
            chart.has_title = True
            chart.chart_title.text_frame.text = chart_title
            result["chart_title_updated"] = True
        except Exception as exc:
            raise DeckError(
                f"could not update chart title on shape {shape.shape_id}: {exc}"
            ) from exc
    if not result.get("chart_data_updated") and not result.get("chart_title_updated"):
        raise DeckError("chart edit must contain chart_data or chart_title")
    return result


def _address_key(address: Mapping[str, Any]) -> tuple[int, int, int | None]:
    return (
        int(address.get("shape_id")),
        int(address.get("paragraph", 0)),
        address.get("run") if address.get("run") is None else int(address.get("run")),
    )


def _slot_covered(
    slide_number: int,
    slot: Mapping[str, Any],
    covered_slot_ids: set[tuple[int, str]],
    covered_addresses: set[tuple[int, int, int, int | None]],
) -> bool:
    slot_id = slot.get("slot_id")
    if slot_id and (slide_number, str(slot_id)) in covered_slot_ids:
        return True
    address = slot.get("address") or {}
    try:
        shape_id, paragraph, slot_run = _address_key(address)
    except (TypeError, ValueError):
        return False
    for covered_slide, covered_shape, covered_para, covered_run in covered_addresses:
        if (covered_slide, covered_shape, covered_para) != (
            slide_number,
            shape_id,
            paragraph,
        ):
            continue
        if covered_run is None or covered_run == slot_run:
            return True
    return False


def _prune_slides(presentation: Any, selected: Sequence[int]) -> None:
    sld_id_list = presentation.slides._sldIdLst
    sld_ids = list(sld_id_list)
    total = len(sld_ids)
    for number in selected:
        if number < 1 or number > total:
            raise DeckError(f"selected slide {number} out of range 1..{total}")
    new_order = [sld_ids[number - 1] for number in selected]
    for slide_id in list(sld_id_list):
        sld_id_list.remove(slide_id)
    for slide_id in new_order:
        sld_id_list.append(slide_id)


def _looks_truncated(text: str) -> bool:
    stripped = text.rstrip()
    return stripped.endswith(("...", "..", "…", "……", "等等", "等。"))


def build_deck(
    template_spec: str | Path,
    edits_path: Path,
    output_path: Path,
    *,
    detail_override: Path | None = None,
    libraries: Iterable[Path | str] | None = None,
    strict: bool = False,
    no_lint: bool = False,
    fail_on_overflow: bool = False,
    overwrite: bool = False,
    allow_partial: bool = False,
    report_path: Path | None = None,
) -> dict[str, Any]:
    """Build a new deck by selecting template pages and replacing text/charts."""
    resolved = resolve_template(template_spec, libraries)
    detail = _template_detail(resolved, detail_override)
    edits_path = Path(edits_path).expanduser().resolve()
    output_path = Path(output_path).expanduser().resolve()
    if not edits_path.is_file():
        raise DeckError(f"edits JSON not found: {edits_path}")
    if output_path == resolved.template_path:
        raise DeckError("output must not overwrite the source template")
    if output_path == edits_path:
        raise DeckError("output must not overwrite edits.json")
    if output_path.exists() and not overwrite:
        raise DeckError(f"{output_path} already exists; pass --overwrite to replace it")

    spec = _read_json(edits_path)
    try:
        presentation = Presentation(resolved.template_path)
    except Exception as exc:
        raise DeckError(f"cannot open template {resolved.template_path}: {exc}") from exc
    slide_count = len(presentation.slides)
    raw_selected = spec.get("selected_slides")
    if raw_selected is None or raw_selected == []:
        selected = list(range(1, slide_count + 1))
    else:
        selected = _parse_slide_selection(raw_selected, slide_count, dedupe=False)
        if selected is None:
            selected = list(range(1, slide_count + 1))
    if len(selected) != len(set(selected)):
        raise DeckError(
            "selected_slides contains duplicates; python-pptx cannot clone a slide. "
            "Select each template slide at most once."
        )
    selected_set = set(selected)

    slot_index: dict[tuple[int, str], dict[str, Any]] = {}
    pages_by_number: dict[int, dict[str, Any]] = {}
    for page in detail.get("pages", []):
        page_number = int(page["slide_number"])
        pages_by_number[page_number] = page
        for slot in page.get("text_slots", []):
            slot_index[(page_number, str(slot["slot_id"]))] = slot

    raw_edits = spec.get("edits")
    if raw_edits is None:
        raw_edits = []
    if not isinstance(raw_edits, list):
        raise DeckError("edits must be a list")

    warnings: list[str] = []
    overflow_warnings: list[str] = []
    ellipsis_warnings: list[str] = []
    unfilled_slots: list[dict[str, Any]] = []
    pending_todos: list[dict[str, Any]] = []
    covered_slot_ids: set[tuple[int, str]] = set()
    covered_addresses: set[tuple[int, int, int, int | None]] = set()
    applied: list[dict[str, Any]] = []
    charts_updated: list[dict[str, Any]] = []
    ignored_unselected = 0

    for edit_number, edit in enumerate(raw_edits, start=1):
        if not isinstance(edit, Mapping):
            raise DeckError(f"edits[{edit_number - 1}] must be an object")
        slide_number = edit.get("slide")
        if isinstance(slide_number, bool) or not isinstance(slide_number, int):
            raise DeckError(f"edits[{edit_number - 1}].slide must be an integer")
        if slide_number < 1 or slide_number > slide_count:
            raise DeckError(
                f"edits[{edit_number - 1}].slide {slide_number} is outside 1..{slide_count}"
            )
        if slide_number not in selected_set:
            ignored_unselected += 1
            continue

        slot_id = edit.get("slot_id")
        meta: dict[str, Any] | None = None
        if slot_id is not None:
            if not isinstance(slot_id, str) or not slot_id:
                raise DeckError(f"edits[{edit_number - 1}].slot_id must be a non-empty string")
            meta = slot_index.get((slide_number, slot_id))
            if meta is None:
                raise DeckError(
                    f"edits[{edit_number - 1}]: slot_id {slot_id!r} not found on slide {slide_number}"
                )
            covered_slot_ids.add((slide_number, slot_id))
        address = edit.get("address")
        if address is None and meta is not None:
            address = meta.get("address")
        if address is not None:
            if not isinstance(address, Mapping):
                raise DeckError(f"edits[{edit_number - 1}].address must be an object")
            try:
                covered_addresses.add((slide_number, *_address_key(address)))
            except (TypeError, ValueError) as exc:
                raise DeckError(f"edits[{edit_number - 1}].address is invalid") from exc

        if edit.get("chart_data") is not None or edit.get("chart_title") is not None:
            if address is None or "shape_id" not in address:
                raise DeckError(
                    f"edits[{edit_number - 1}]: chart edits require address.shape_id"
                )
            try:
                shape_id = int(address["shape_id"])
            except (TypeError, ValueError) as exc:
                raise DeckError(
                    f"edits[{edit_number - 1}]: address.shape_id must be an integer"
                ) from exc
            shape = _find_shape(presentation.slides[slide_number - 1].shapes, shape_id)
            if shape is None:
                raise DeckError(
                    f"slide {slide_number}: shape_id {shape_id} was not found"
                )
            result = _apply_chart_edit(shape, edit)
            result["slide"] = slide_number
            charts_updated.append(result)
            continue

        if address is None or "shape_id" not in address:
            raise DeckError(
                f"edits[{edit_number - 1}] needs slot_id or address.shape_id"
            )
        if "new_text" not in edit or not isinstance(edit["new_text"], str):
            raise DeckError(f"edits[{edit_number - 1}].new_text must be a string")
        new_text = edit["new_text"]
        try:
            shape_id = int(address["shape_id"])
        except (TypeError, ValueError) as exc:
            raise DeckError(
                f"edits[{edit_number - 1}]: address.shape_id must be an integer"
            ) from exc
        shape = _find_shape(presentation.slides[slide_number - 1].shapes, shape_id)
        if shape is None:
            raise DeckError(
                f"slide {slide_number}: shape_id {shape_id} was not found"
            )
        current, run_label = _replace_paragraph(shape, address, new_text)
        expected = edit.get("expected_text") or (meta or {}).get("expected_text")
        if expected is None and meta is not None:
            expected = meta.get("current_text")
        if expected is not None and current != expected:
            message = (
                f"slide {slide_number} slot {slot_id or shape_id}: expected_text mismatch "
                f"(have {current!r}, expected {expected!r})"
            )
            if strict:
                raise DeckError(message)
            warnings.append(message)

        if bool(edit.get("_todo")):
            pending_todos.append(
                {
                    "slide": slide_number,
                    "slot_id": slot_id or shape_id,
                    "current_text": new_text,
                }
            )
        if not no_lint and meta is not None:
            fits, message = check_overflow(new_text, meta)
            if message and not fits:
                overflow_warnings.append(
                    f"slide {slide_number} {slot_id}: {message} -> {new_text[:28]!r}"
                )
        if _looks_truncated(new_text):
            ellipsis_warnings.append(
                f"slide {slide_number} {slot_id or shape_id}: "
                f"结尾疑似省略号截断 -> {new_text[-18:]!r}"
            )
        applied.append(
            {
                "slide": slide_number,
                "slot_id": slot_id,
                "shape_id": shape_id,
                "paragraph": address.get("paragraph", 0),
                "run": address.get("run"),
                "new_text": new_text,
            }
        )

    # Check that every editable slot on selected pages was addressed.
    for slide_number in selected:
        page = pages_by_number.get(slide_number, {})
        for slot in page.get("text_slots", []):
            if slot.get("editable", True) is False:
                continue
            if not _slot_covered(
                slide_number, slot, covered_slot_ids, covered_addresses
            ):
                unfilled_slots.append(
                    {
                        "slide": slide_number,
                        "slot_id": slot.get("slot_id"),
                        "role": slot.get("role"),
                        "current_text": slot.get("current_text"),
                    }
                )

    hard_problems: list[str] = []
    if unfilled_slots and strict and not allow_partial:
        preview = ", ".join(
            f"s{item['slide']}:{item['slot_id']}" for item in unfilled_slots[:8]
        )
        hard_problems.append(
            f"{len(unfilled_slots)} editable slot(s) were not replaced ({preview}). "
            "Fill them, pass --allow-partial, or omit --strict."
        )
    if pending_todos and strict and not allow_partial:
        hard_problems.append(
            f"{len(pending_todos)} scaffold edit(s) still have _todo=true. "
            "Replace new_text and remove _todo, or pass --allow-partial."
        )
    if overflow_warnings and fail_on_overflow:
        hard_problems.append(
            f"{len(overflow_warnings)} text item(s) exceed the estimated capacity; "
            "rewrite more concisely or remove --fail-on-overflow."
        )
    if hard_problems:
        raise DeckError(" ".join(hard_problems))

    _prune_slides(presentation, selected)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    temp_path = output_path.with_name(
        f".{output_path.name}.{os.getpid()}.{time.time_ns()}.tmp.pptx"
    )
    try:
        presentation.save(temp_path)
        reopened = Presentation(temp_path)
        if len(reopened.slides) != len(selected):
            raise DeckError("post-save slide count check failed")
        os.replace(temp_path, output_path)
    except Exception:
        try:
            temp_path.unlink(missing_ok=True)
        except OSError:
            pass
        raise

    report = {
        "ok": True,
        "template": {
            "slug": resolved.slug,
            "name": resolved.name,
            "path": str(resolved.template_path),
            "source": resolved.source,
        },
        "output": str(output_path),
        "selected_template_slides": selected,
        "slides_written": len(selected),
        "edits_applied": len(applied),
        "charts_updated": charts_updated,
        "ignored_unselected_edits": ignored_unselected,
        "warnings": warnings + [
            f"unfilled editable slot on slide {item['slide']}: {item['slot_id']}"
            for item in unfilled_slots
        ],
        "unfilled_slots": unfilled_slots,
        "pending_scaffold_items": pending_todos,
        "overflow_warnings": overflow_warnings,
        "ellipsis_warnings": ellipsis_warnings,
        "lint_policy": (
            "Capacity and ellipsis checks are advisory by default. "
            "--strict enforces expected text and complete editable-slot coverage; "
            "--fail-on-overflow additionally blocks capacity warnings."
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


def _write_generated_intro(detail: Mapping[str, Any]) -> str:
    lines = [
        f"# {detail.get('name') or detail.get('slug')}",
        "",
        f"- 模板标识：`{detail.get('slug')}`",
        f"- 页数：{detail.get('slide_count')}",
        f"- 画幅：{detail.get('aspect')}",
        "- 类型：用户自带模板自动分析（可用预览进一步人工校正页面角色）",
        "",
        "## 页面角色",
        "",
    ]
    roles = detail.get("page_roles") or {}
    for role, numbers in roles.items():
        if numbers:
            lines.append(f"- {role}: {', '.join(str(n) for n in numbers)}")
    lines.extend(["", "## 页面用途", ""])
    for page in detail.get("pages", []):
        lines.append(
            f"- 第 {page['slide_number']} 页 [{page.get('role')}]："
            f"{page.get('use_for', '')}（{len(page.get('text_slots', []))} 个文本位）"
        )
    lines.extend(
        [
            "",
            "生成物仅为静态换字稿时不会改动模板排版；随后可用 `auto-plan` / `apply` 添加原生动画。",
            "",
        ]
    )
    return "\n".join(lines)


def extract_template_pack(
    pptx_path: Path,
    output_dir: Path,
    *,
    slug: str | None = None,
    name: str | None = None,
    force: bool = False,
) -> dict[str, Any]:
    """Package an arbitrary PPTX as a reusable template pack."""
    pptx_path = Path(pptx_path).expanduser().resolve()
    output_dir = Path(output_dir).expanduser().resolve()
    if not pptx_path.is_file() or pptx_path.suffix.lower() != ".pptx":
        raise DeckError(f"PPTX file not found: {pptx_path}")
    if output_dir.exists() and any(output_dir.iterdir()) and not force:
        raise DeckError(
            f"output template pack directory is not empty: {output_dir}; pass --force to overwrite pack files"
        )
    effective_slug = slug or _slugify(pptx_path.stem)
    if not re.fullmatch(r"[\w.-]+", effective_slug, flags=re.UNICODE):
        raise DeckError(
            "slug may contain letters, digits, underscore, dot, and hyphen only"
        )
    detail = analyze_presentation(
        pptx_path,
        slug=effective_slug,
        name=name or pptx_path.stem,
        source_name="template.pptx",
    )
    output_dir.mkdir(parents=True, exist_ok=True)
    destination_pptx = output_dir / "template.pptx"
    if pptx_path != destination_pptx:
        shutil.copy2(pptx_path, destination_pptx)
    detail_path = output_dir / "detail.json"
    detail_path.write_text(
        json.dumps(detail, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    intro_path = output_dir / "intro.md"
    intro_path.write_text(_write_generated_intro(detail), encoding="utf-8")
    preview_copied = False
    candidate_preview = pptx_path.with_suffix(".png")
    if candidate_preview.is_file():
        shutil.copy2(candidate_preview, output_dir / "preview.png")
        preview_copied = True
    return {
        "ok": True,
        "slug": effective_slug,
        "name": detail["name"],
        "pack_dir": str(output_dir),
        "template_path": str(destination_pptx),
        "detail_path": str(detail_path),
        "intro_path": str(intro_path),
        "preview_copied": preview_copied,
        "slide_count": detail["slide_count"],
        "text_slots": sum(len(page["text_slots"]) for page in detail["pages"]),
    }
