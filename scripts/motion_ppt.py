#!/usr/bin/env python3
"""Audit, scaffold, author, and validate native PowerPoint motion in existing PPTX files.

This is the direct-PPTX layer used by the motion-ppt skill. It edits only the
slide parts named in a motion spec, using lxml/ZIP so every untouched package
part remains byte-for-byte identical.
"""
from __future__ import annotations

import argparse
import copy
import dataclasses
import io
import json
import os
import posixpath
import re
import shutil
import sys
import zipfile
from collections import Counter
from pathlib import Path
from typing import Any, Iterable, Mapping

from lxml import etree

import pptx_animations as anim
import pptx_transitions as trans

SKILL_VERSION = "1.2.0"
SKILL_ROOT = Path(__file__).resolve().parent.parent


NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "pr": "http://schemas.openxmlformats.org/package/2006/relationships",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
    "p15": "http://schemas.microsoft.com/office/powerpoint/2012/main",
    "p159": "http://schemas.microsoft.com/office/powerpoint/2015/09/main",
}

SHAPE_TAGS = {
    "sp",
    "pic",
    "grpSp",
    "graphicFrame",
    "cxnSp",
    "contentPart",
}

TIMING_MEDIA_TAGS = {"audio", "video", "cmd"}

EFFECT_FIELDS = {
    "shape",
    "shape_id",
    "trigger_shape",
    "trigger_shape_id",
    "effect",
    "delay_ms",
    "duration",
    "effect_options",
    "trigger",
    "repeat_count",
    "repeat_duration",
    "auto_reverse",
    "rewind",
    "accelerate",
    "decelerate",
    "bounce_end",
    "restart",
    "after_effect",
}

SLIDE_FIELDS = {
    "slide",
    "effects",
    "transition",
    "morph_pairs",
    "trigger",
    "duration",
    "allow_media_timing_loss",
    "_note",
    "shapes",
    "existing",
}

TRANSITION_FIELDS = {
    "effect",
    "duration",
    "effect_options",
    "advance_mode",
    "advance_after",
}

MORPH_PAIR_FIELDS = {
    "key",
    "from_shape",
    "from_shape_id",
    "to_shape",
    "to_shape_id",
}


class MotionError(ValueError):
    """User-facing motion specification or package error."""


def qn(prefix: str, local: str) -> str:
    return f"{{{NS[prefix]}}}{local}"


def parse_xml(data: bytes) -> etree._Element:
    parser = etree.XMLParser(
        remove_blank_text=False,
        resolve_entities=False,
        no_network=True,
        huge_tree=True,
    )
    return etree.fromstring(data, parser)


def local_name(element: etree._Element) -> str:
    return etree.QName(element).localname


def json_safe(value: Any) -> Any:
    if isinstance(value, Mapping):
        return {str(k): json_safe(v) for k, v in value.items()}
    if isinstance(value, (list, tuple)):
        return [json_safe(v) for v in value]
    if isinstance(value, Path):
        return str(value)
    if isinstance(value, bytes):
        return f"<{len(value)} bytes>"
    return value


def parse_positive_int(value: Any, field: str) -> int:
    if isinstance(value, bool) or not isinstance(value, int) or value <= 0:
        raise MotionError(f"{field} must be a positive integer, got {value!r}")
    return value


def parse_slide_numbers(text: str, slide_count: int) -> list[int]:
    numbers: list[int] = []
    for chunk in text.split(","):
        chunk = chunk.strip()
        if not chunk:
            continue
        if "-" in chunk:
            left, right = chunk.split("-", 1)
            start, end = int(left), int(right)
            if start > end:
                raise MotionError(f"invalid descending slide range: {chunk}")
            numbers.extend(range(start, end + 1))
        else:
            numbers.append(int(chunk))
    result = list(dict.fromkeys(numbers))
    for number in result:
        if number < 1 or number > slide_count:
            raise MotionError(
                f"slide {number} is outside the deck range 1..{slide_count}"
            )
    return result


def resolve_slide_parts(package: zipfile.ZipFile) -> list[dict[str, Any]]:
    required = {"ppt/presentation.xml", "ppt/_rels/presentation.xml.rels"}
    missing = required - set(package.namelist())
    if missing:
        raise MotionError(f"PPTX package is missing: {', '.join(sorted(missing))}")
    presentation = parse_xml(package.read("ppt/presentation.xml"))
    rels = parse_xml(package.read("ppt/_rels/presentation.xml.rels"))
    rel_map = {
        rel.get("Id"): rel.get("Target", "")
        for rel in rels.xpath("./pr:Relationship", namespaces=NS)
    }
    slides: list[dict[str, Any]] = []
    for index, slide_id in enumerate(
        presentation.xpath("./p:sldIdLst/p:sldId", namespaces=NS), start=1
    ):
        rel_id = slide_id.get(qn("r", "id"))
        target = rel_map.get(rel_id or "")
        if not target:
            raise MotionError(
                f"slide {index} uses relationship {rel_id!r}, which has no target"
            )
        if target.startswith("/"):
            part = target.lstrip("/")
        else:
            part = posixpath.normpath(posixpath.join("ppt", target))
        if part not in package.namelist():
            raise MotionError(f"slide {index} points to missing part {part}")
        slides.append(
            {
                "slide": index,
                "rel_id": rel_id,
                "part": part,
                "slide_id": slide_id.get("id", ""),
            }
        )
    return slides


def shape_records(root: etree._Element) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []
    sp_tree = root.find(f"./{{{NS['p']}}}cSld/{{{NS['p']}}}spTree")
    if sp_tree is None:
        return records
    for element in sp_tree:
        kind = local_name(element)
        if kind not in SHAPE_TAGS:
            continue
        cnv = next(iter(element.xpath("./*/p:cNvPr[1]", namespaces=NS)), None)
        if cnv is None:
            cnv = next(element.iter(qn("p", "cNvPr")), None)
        if cnv is None:
            continue
        raw_id = cnv.get("id")
        if raw_id is None or not raw_id.isdigit():
            continue
        texts = [
            text.strip()
            for text in element.xpath(".//a:t/text()", namespaces=NS)
            if text and text.strip()
        ]
        xfrm = next(
            iter(
                element.xpath(
                    "./p:spPr/a:xfrm | ./p:grpSpPr/a:xfrm | ./p:xfrm",
                    namespaces=NS,
                )
            ),
            None,
        )
        if xfrm is None:
            xfrm = next(element.iter(qn("a", "xfrm")), None)
        off = xfrm.find(qn("a", "off")) if xfrm is not None else None
        ext = xfrm.find(qn("a", "ext")) if xfrm is not None else None
        records.append(
            {
                "id": int(raw_id),
                "name": cnv.get("name", ""),
                "type": kind,
                "text": " | ".join(texts)[:240],
                "x": off.get("x") if off is not None else None,
                "y": off.get("y") if off is not None else None,
                "cx": ext.get("cx") if ext is not None else None,
                "cy": ext.get("cy") if ext is not None else None,
                "_element": element,
                "_cnv": cnv,
            }
        )
    return records


def public_shapes(records: Iterable[dict[str, Any]]) -> list[dict[str, Any]]:
    return [
        {key: value for key, value in record.items() if not key.startswith("_")}
        for record in records
    ]


def resolve_shape(
    records: list[dict[str, Any]],
    *,
    shape_id: Any = None,
    name: Any = None,
    label: str = "shape",
) -> dict[str, Any]:
    if shape_id is not None:
        sid = parse_positive_int(shape_id, f"{label} id")
        for record in records:
            if record["id"] == sid:
                return record
        raise MotionError(f"{label} id {sid} does not exist on this slide")
    if not isinstance(name, str) or not name:
        raise MotionError(f"{label} needs a non-empty name or integer id")
    exact = [record for record in records if record["name"] == name]
    if len(exact) == 1:
        return exact[0]
    if len(exact) > 1:
        ids = ", ".join(str(record["id"]) for record in exact)
        raise MotionError(
            f"{label} name {name!r} is ambiguous (ids: {ids}); use shape_id"
        )
    folded = [record for record in records if record["name"].casefold() == name.casefold()]
    if len(folded) == 1:
        return folded[0]
    raise MotionError(f"{label} name {name!r} was not found on this slide")


def timing_roots(root: etree._Element) -> list[etree._Element]:
    """Return the active timing carrier without double-counting MCE fallbacks."""
    direct = [
        child for child in root if child.tag == qn("p", "timing")
    ]
    if direct:
        return direct
    for child in root:
        if child.tag != qn("mc", "AlternateContent"):
            continue
        choices = [
            node
            for node in child.findall(f"./{{{NS['mc']}}}Choice/{{{NS['p']}}}timing")
        ]
        if choices:
            return choices
    for child in root:
        if child.tag != qn("mc", "AlternateContent"):
            continue
        fallbacks = [
            node
            for node in child.findall(f"./{{{NS['mc']}}}Fallback/{{{NS['p']}}}timing")
        ]
        if fallbacks:
            return fallbacks
    return []


def transition_summary(data: bytes) -> dict[str, Any]:
    try:
        summary = trans.read_slide_transition_xml(data)
        return {
            "effect": summary.canonical_effect or summary.effect,
            "duration_ms": summary.duration_ms,
            "effect_options": json_safe(dict(summary.effect_options)),
            "advance_on_click": summary.advance_on_click,
            "advance_after_ms": summary.advance_after_ms,
            "fallback_effect": summary.fallback_effect,
            "carrier": summary.carrier,
        }
    except Exception as exc:
        root = parse_xml(data)
        effects = []
        for transition in root.xpath(".//p:transition", namespaces=NS):
            effects.extend(local_name(child) for child in transition)
        return {
            "effect": effects[0] if effects else None,
            "parse_warning": str(exc),
        }


def _row_to_dict(row: Any, records: list[dict[str, Any]]) -> dict[str, Any]:
    by_id = {record["id"]: record for record in records}
    target = by_id.get(row.shape_id)
    trigger = by_id.get(row.trigger_shape_id) if row.trigger_shape_id is not None else None
    return {
        "shape_id": row.shape_id,
        "shape_name": target["name"] if target else None,
        "effect": row.effect,
        "preset_class": row.preset_class,
        "preset_id": row.preset_id,
        "preset_subtype": row.preset_subtype,
        "trigger": row.trigger,
        "offset_ms": row.offset_ms,
        "duration_ms": row.duration_ms,
        "playback_duration_ms": row.playback_duration_ms,
        "delay_ms": getattr(row, "delay_ms", None),
        "filter": row.filter_name,
        "effect_options": json_safe(dict(row.effect_options)),
        "trigger_shape_id": row.trigger_shape_id,
        "trigger_shape_name": trigger["name"] if trigger else None,
        "repeat_count": row.repeat_count,
        "repeat_duration_ms": row.repeat_duration_ms,
        "auto_reverse": row.auto_reverse,
        "rewind": row.rewind,
        "accelerate": row.accelerate,
        "decelerate": row.decelerate,
        "after_effect": row.after_effect,
    }


def inspect_slide(root: etree._Element, ref: Mapping[str, Any]) -> dict[str, Any]:
    records = shape_records(root)
    carriers = timing_roots(root)
    timing_xml = b"".join(etree.tostring(node) for node in carriers)
    classes: Counter[str] = Counter()
    node_types: Counter[str] = Counter()
    behavior_kinds: Counter[str] = Counter()
    for timing in carriers:
        for node in timing.xpath(".//p:cTn[@presetClass or @presetID]", namespaces=NS):
            classes[node.get("presetClass", "")] += 1
            node_types[node.get("nodeType", "")] += 1
        for node in timing.xpath(
            ".//p:set | .//p:anim | .//p:animEffect | .//p:animMotion | "
            ".//p:animScale | .//p:animRot | .//p:animClr"
            ,
            namespaces=NS,
        ):
            behavior_kinds[local_name(node)] += 1
    media = sorted(
        {
            local_name(node)
            for timing in carriers
            for node in timing.iter()
            if local_name(node) in TIMING_MEDIA_TAGS
        }
    )
    rows: list[dict[str, Any]] = []
    reader_error = None
    try:
        sequence = anim.read_slide_animation_sequence(
            etree.tostring(root), require_supported_effects=False
        )
        rows = [_row_to_dict(row, records) for row in sequence.rows]
    except Exception as exc:
        reader_error = str(exc)
        for index, node in enumerate(
            root.xpath(
                ".//p:timing//p:cTn[@presetClass or @presetID]",
                namespaces=NS,
            ),
            start=1,
        ):
            targets = node.xpath(
                ".//p:spTgt/@spid", namespaces=NS
            )
            rows.append(
                {
                    "row": index,
                    "shape_id": int(targets[0]) if targets else None,
                    "effect": None,
                    "preset_class": node.get("presetClass"),
                    "preset_id": node.get("presetID"),
                    "preset_subtype": node.get("presetSubtype"),
                    "trigger": node.get("nodeType"),
                    "fallback_parse": True,
                }
            )
    result = {
        "slide": ref["slide"],
        "part": ref["part"],
        "shape_count": len(records),
        "timing_present": bool(carriers),
        "effect_count": len(rows) if rows else sum(classes.values()),
        "preset_by_class": dict(sorted(classes.items())),
        "node_types": dict(sorted(node_types.items())),
        "behaviors": dict(sorted(behavior_kinds.items())),
        "media_timing": media,
        "transition": transition_summary(etree.tostring(root)),
        "rows": rows,
        "shapes": public_shapes(records),
    }
    if reader_error:
        result["reader_warning"] = reader_error
    return result


def deck_overview(path: Path) -> dict[str, Any]:
    if not path.is_file():
        raise MotionError(f"PPTX file not found: {path}")
    try:
        package = zipfile.ZipFile(path)
    except (OSError, zipfile.BadZipFile) as exc:
        raise MotionError(f"cannot open PPTX package {path}: {exc}") from exc
    with package:
        slides = resolve_slide_parts(package)
        class_totals: Counter[str] = Counter()
        node_totals: Counter[str] = Counter()
        transition_totals: Counter[str] = Counter()
        animated_slides = 0
        timed_slides = 0
        morph_slides = 0
        media_timing_slides = 0
        effect_total = 0
        slide_rows: list[dict[str, Any]] = []
        for ref in slides:
            root = parse_xml(package.read(ref["part"]))
            carriers = timing_roots(root)
            effects = sum(
                len(
                    timing.xpath(
                        ".//p:cTn[@presetClass or @presetID]", namespaces=NS
                    )
                )
                for timing in carriers
            )
            classes = Counter(
                node.get("presetClass", "")
                for timing in carriers
                for node in timing.xpath(
                    ".//p:cTn[@presetClass or @presetID]", namespaces=NS
                )
            )
            nodes = Counter(
                node.get("nodeType", "")
                for timing in carriers
                for node in timing.xpath(
                    ".//p:cTn[@presetClass or @presetID]", namespaces=NS
                )
            )
            tr = transition_summary(etree.tostring(root))
            tr_effect = tr.get("effect") or "none"
            transition_totals[tr_effect] += 1
            media = any(
                local_name(node) in TIMING_MEDIA_TAGS
                for timing in carriers
                for node in timing.iter()
            )
            if carriers:
                timed_slides += 1
            if effects:
                animated_slides += 1
                effect_total += effects
            if tr_effect == "morph":
                morph_slides += 1
            if media:
                media_timing_slides += 1
            class_totals.update(classes)
            node_totals.update(nodes)
            slide_rows.append(
                {
                    "slide": ref["slide"],
                    "effect_count": effects,
                    "preset_by_class": dict(classes),
                    "node_types": dict(nodes),
                    "transition": tr_effect,
                    "media_timing": media,
                }
            )
    return {
        "path": str(path.resolve()),
        "slide_count": len(slides),
        "slides_with_timing": timed_slides,
        "slides_with_object_animation": animated_slides,
        "object_effect_count": effect_total,
        "preset_by_class": dict(sorted(class_totals.items())),
        "node_types": dict(sorted(node_totals.items())),
        "transitions": dict(sorted(transition_totals.items())),
        "morph_slides": morph_slides,
        "media_timing_slides": media_timing_slides,
        "slides": slide_rows,
    }


def deck_slide_count(path: Path) -> int:
    if not path.is_file():
        raise MotionError(f"PPTX file not found: {path}")
    try:
        with zipfile.ZipFile(path) as package:
            return len(resolve_slide_parts(package))
    except (OSError, zipfile.BadZipFile) as exc:
        raise MotionError(f"cannot open PPTX package {path}: {exc}") from exc


def inspect_deck(
    path: Path, slide_numbers: list[int] | None
) -> dict[str, Any]:
    if not path.is_file():
        raise MotionError(f"PPTX file not found: {path}")
    with zipfile.ZipFile(path) as package:
        refs = resolve_slide_parts(package)
        selected = refs if slide_numbers is None else [
            refs[number - 1] for number in slide_numbers
        ]
        slides = []
        for ref in selected:
            root = parse_xml(package.read(ref["part"]))
            slides.append(inspect_slide(root, ref))
    return {"path": str(path.resolve()), "slides": slides}


def scaffold_spec(path: Path, slide_numbers: list[int]) -> dict[str, Any]:
    inspected = inspect_deck(path, slide_numbers)["slides"]
    slides = []
    for slide in inspected:
        slides.append(
            {
                "slide": slide["slide"],
                "_note": (
                    "加入 effects 才会重写本页对象动画；省略 effects 表示保留原动画；"
                    "effects: [] 表示清空对象动画。"
                ),
                "shapes": slide["shapes"],
                "existing": {
                    "effect_count": slide["effect_count"],
                    "preset_by_class": slide["preset_by_class"],
                    "transition": slide["transition"].get("effect"),
                },
            }
        )
    return {
        "version": 1,
        "_help": (
            "先运行 inspect 看形状与现有动画，再在每个 slide 的 shapes 中选目标；"
            "把效果行写入 effects。所有坐标/时间参数见 references/motion-cookbook.md。"
        ),
        "defaults": {"trigger": "with-previous", "duration": 0.6},
        "slides": slides,
    }


def _shape_snapshot(records: list[dict[str, Any]]) -> list[dict[str, Any]]:
    return [
        {
            "id": record["id"],
            "name": record["name"],
            "type": record["type"],
            "text": record["text"],
            "x": record["x"],
            "y": record["y"],
            "cx": record["cx"],
            "cy": record["cy"],
        }
        for record in records
    ]


def _normalize_effect_row(
    row: Any,
    records: list[dict[str, Any]],
    *,
    slide_number: int,
    row_number: int,
) -> dict[str, Any]:
    if not isinstance(row, Mapping):
        raise MotionError(
            f"slide {slide_number} effect {row_number} must be an object"
        )
    unknown = set(row) - EFFECT_FIELDS
    if unknown:
        raise MotionError(
            f"slide {slide_number} effect {row_number} has unknown field(s): "
            + ", ".join(sorted(unknown))
        )
    has_name = "shape" in row
    has_id = "shape_id" in row
    if has_name == has_id:
        raise MotionError(
            f"slide {slide_number} effect {row_number} must contain exactly one "
            "of shape or shape_id"
        )
    target = resolve_shape(
        records,
        shape_id=row.get("shape_id"),
        name=row.get("shape"),
        label=f"slide {slide_number} effect {row_number} target",
    )
    result = {key: copy.deepcopy(value) for key, value in row.items()}
    result.pop("shape", None)
    result.pop("shape_id", None)
    result["shape_id"] = target["id"]
    trigger_name_present = "trigger_shape" in row
    trigger_id_present = "trigger_shape_id" in row
    if trigger_name_present and trigger_id_present:
        raise MotionError(
            f"slide {slide_number} effect {row_number} must not contain both "
            "trigger_shape and trigger_shape_id"
        )
    if trigger_name_present or trigger_id_present:
        trigger = resolve_shape(
            records,
            shape_id=row.get("trigger_shape_id"),
            name=row.get("trigger_shape"),
            label=f"slide {slide_number} effect {row_number} trigger",
        )
        result.pop("trigger_shape", None)
        result.pop("trigger_shape_id", None)
        result["trigger_shape_id"] = trigger["id"]
    return result


def _remove_timing_carriers(
    root: etree._Element,
    *,
    slide_number: int,
    allow_media_loss: bool,
) -> None:
    carriers = timing_roots(root)
    media_nodes = [
        local_name(node)
        for timing in carriers
        for node in timing.iter()
        if local_name(node) in TIMING_MEDIA_TAGS
    ]
    if media_nodes and not allow_media_loss:
        raise MotionError(
            f"slide {slide_number} has media/command timing nodes "
            f"({', '.join(sorted(set(media_nodes)))}); replacing its object timing "
            "could break audio/video playback. Preserve that slide, or set "
            "allow_media_timing_loss: true only after backing up the deck."
        )
    for child in list(root):
        if child.tag == qn("p", "timing"):
            root.remove(child)
            continue
        if child.tag != qn("mc", "AlternateContent"):
            continue
        has_timing = bool(child.xpath(".//p:timing", namespaces=NS))
        has_transition = bool(child.xpath(".//p:transition", namespaces=NS))
        if has_timing and not has_transition:
            root.remove(child)


def _timing_fragment_root(fragment: str) -> etree._Element:
    declarations = " ".join(
        f'xmlns:{prefix}="{NS[prefix]}"'
        for prefix in ("p", "r", "mc", "p14", "p15", "p159")
    )
    wrapper = etree.fromstring(
        f"<root {declarations}>{fragment}</root>".encode("utf-8")
    )
    return wrapper[0] if len(wrapper) == 1 else wrapper


def _apply_timing(
    root: etree._Element,
    rows: list[dict[str, Any]],
    *,
    slide_number: int,
    duration: Any,
    trigger: Any,
    allow_media_loss: bool,
) -> list[dict[str, Any]]:
    _remove_timing_carriers(
        root,
        slide_number=slide_number,
        allow_media_loss=allow_media_loss,
    )
    if not rows:
        return []
    try:
        fragment = anim.create_sequence_timing_xml(
            rows, duration=duration, trigger=trigger
        )
    except ValueError as exc:
        raise MotionError(f"slide {slide_number} animation error: {exc}") from exc
    timing_element = _timing_fragment_root(fragment)
    ext_list = next(
        (child for child in root if child.tag == qn("p", "extLst")), None
    )
    if ext_list is not None:
        root.insert(list(root).index(ext_list), timing_element)
    else:
        root.append(timing_element)
    return rows


def _apply_transition(root: etree._Element, value: Any, slide_number: int) -> None:
    if value is None or value == "preserve":
        return
    if isinstance(value, str):
        spec: dict[str, Any] = {"effect": value}
    elif isinstance(value, Mapping):
        spec = dict(value)
    else:
        raise MotionError(f"slide {slide_number} transition must be a string or object")
    unknown = set(spec) - TRANSITION_FIELDS
    if unknown:
        raise MotionError(
            f"slide {slide_number} transition has unknown field(s): "
            + ", ".join(sorted(unknown))
        )
    effect = spec.get("effect")
    if not isinstance(effect, str) or not effect:
        raise MotionError(f"slide {slide_number} transition needs a non-empty effect")
    duration = spec.get("duration", 0.8 if effect == "morph" else 0.5)
    advance_mode = spec.get("advance_mode", "preserve")
    advance_after = spec.get("advance_after")
    if effect in {"none", "no"}:
        enter = trans.EnterUpdate(policy="none")
    elif effect == "preserve":
        enter = trans.EnterUpdate(policy="preserve")
    else:
        enter = trans.EnterUpdate(
            policy="replace",
            effect=effect,
            duration=duration,
            effect_options=spec.get("effect_options"),
        )
    advance = trans.AdvanceUpdate(mode=advance_mode, after=advance_after)
    try:
        trans.apply_slide_motion(root, enter=enter, advance=advance)
    except ValueError as exc:
        raise MotionError(f"slide {slide_number} transition error: {exc}") from exc


def _resolve_pair_shape(
    pair: Mapping[str, Any],
    slide_number: int,
    *,
    side: str,
) -> tuple[Any, Any]:
    name_key = f"{side}_shape"
    id_key = f"{side}_shape_id"
    has_name = name_key in pair
    has_id = id_key in pair
    if has_name == has_id:
        raise MotionError(
            f"slide {slide_number} morph pair needs exactly one of "
            f"{name_key} or {id_key}"
        )
    return pair.get(id_key), pair.get(name_key)


def _rename_for_morph(
    source_root: etree._Element,
    dest_root: etree._Element,
    pair: Any,
    *,
    source_number: int,
    dest_number: int,
) -> tuple[int, int, str]:
    if not isinstance(pair, Mapping):
        raise MotionError(f"slide {dest_number} morph_pairs entries must be objects")
    unknown = set(pair) - MORPH_PAIR_FIELDS
    if unknown:
        raise MotionError(
            f"slide {dest_number} morph pair has unknown field(s): "
            + ", ".join(sorted(unknown))
        )
    raw_key = pair.get("key")
    if not isinstance(raw_key, str) or not raw_key.strip():
        raise MotionError(f"slide {dest_number} morph pair needs a non-empty key")
    key = raw_key.strip()
    if key.startswith("!!"):
        key = key[2:]
    if not key or not re.fullmatch(r"[^\s!][^!]*", key):
        raise MotionError(
            f"slide {dest_number} morph key {raw_key!r} may not contain '!' or whitespace"
        )
    forced_name = f"!!{key}"
    source_records = shape_records(source_root)
    dest_records = shape_records(dest_root)
    source_id, source_name = _resolve_pair_shape(
        pair, dest_number, side="from"
    )
    dest_id, dest_name = _resolve_pair_shape(pair, dest_number, side="to")
    source = resolve_shape(
        source_records,
        shape_id=source_id,
        name=source_name,
        label=f"slide {source_number} morph source",
    )
    dest = resolve_shape(
        dest_records,
        shape_id=dest_id,
        name=dest_name,
        label=f"slide {dest_number} morph destination",
    )
    if source["type"] != dest["type"]:
        raise MotionError(
            f"Morph pair {key!r} changes OOXML type from {source['type']} "
            f"to {dest['type']}; use the same object kind on both slides"
        )
    for label, records, target in (
        (f"slide {source_number}", source_records, source),
        (f"slide {dest_number}", dest_records, dest),
    ):
        for record in records:
            if (
                record["id"] != target["id"]
                and record["name"] == forced_name
            ):
                raise MotionError(
                    f"{label} already has another object named {forced_name!r}"
                )
    source["_cnv"].set("name", forced_name)
    dest["_cnv"].set("name", forced_name)
    return source["id"], dest["id"], forced_name


def _validate_slide_timing_targets(root: etree._Element) -> None:
    all_shape_ids = {
        value
        for value in root.xpath("./p:cSld//p:cNvPr/@id", namespaces=NS)
        if value.isdigit()
    }
    missing = sorted(
        {
            spid
            for spid in root.xpath(".//p:spTgt/@spid", namespaces=NS)
            if spid not in all_shape_ids
        }
    )
    if missing:
        raise MotionError(
            "timing references missing shape id(s): " + ", ".join(missing)
        )


def _normalize_slide_child_order(root: etree._Element) -> None:
    """Keep schema order even when an MCE timing carrier already exists."""
    indexed = list(enumerate(list(root)))

    def phase(item: tuple[int, etree._Element]) -> int:
        index, child = item
        if child.tag == qn("p", "cSld"):
            return 0
        if child.tag == qn("p", "clrMapOvr"):
            return 1
        if child.tag == qn("p", "transition"):
            return 2
        if child.tag == qn("p", "timing"):
            return 3
        if child.tag == qn("p", "extLst"):
            return 5
        if child.tag == qn("mc", "AlternateContent"):
            has_transition = bool(child.xpath(".//p:transition", namespaces=NS))
            has_timing = bool(child.xpath(".//p:timing", namespaces=NS))
            if has_transition and not has_timing:
                return 2
            if has_timing and not has_transition:
                return 3
            if has_transition and has_timing:
                return 2
        return 4

    ordered = [child for _, child in sorted(indexed, key=lambda item: (phase(item), item[0]))]
    if ordered == list(root):
        return
    for child in list(root):
        root.remove(child)
    for child in ordered:
        root.append(child)


def _write_zip_atomic(
    source: Path,
    target: Path,
    modified: Mapping[str, bytes],
) -> tuple[int, int]:
    target.parent.mkdir(parents=True, exist_ok=True)
    temp = target.with_name(target.name + ".tmp")
    if temp.exists():
        temp.unlink()
    original_count = 0
    with zipfile.ZipFile(source, "r") as src, zipfile.ZipFile(temp, "w") as dst:
        for info in src.infolist():
            data = modified.get(info.filename)
            if data is None:
                data = src.read(info.filename)
            dst.writestr(info, data)
            original_count += 1
    with zipfile.ZipFile(temp, "r") as check:
        bad = check.testzip()
        if bad is not None:
            temp.unlink(missing_ok=True)
            raise MotionError(f"new PPTX package failed ZIP integrity at {bad}")
    os.replace(temp, target)
    return original_count, len(modified)


def apply_motion_spec(
    source: Path,
    spec_path: Path,
    output: Path,
    *,
    allow_in_place: bool = False,
    report_path: Path | None = None,
) -> dict[str, Any]:
    if not source.is_file():
        raise MotionError(f"input PPTX not found: {source}")
    if not spec_path.is_file():
        raise MotionError(f"motion spec not found: {spec_path}")
    if source.resolve() == output.resolve() and not allow_in_place:
        raise MotionError(
            "refusing to overwrite the source deck; choose a new output path "
            "or pass --in-place explicitly"
        )
    try:
        spec = json.loads(spec_path.read_text(encoding="utf-8-sig"))
    except (OSError, json.JSONDecodeError) as exc:
        raise MotionError(f"cannot read motion spec {spec_path}: {exc}") from exc
    if not isinstance(spec, Mapping):
        raise MotionError("motion spec root must be an object")
    allowed_top = {"version", "source", "defaults", "slides", "_note", "_help"}
    unknown_top = set(spec) - allowed_top
    if unknown_top:
        raise MotionError(
            "motion spec has unknown top-level field(s): "
            + ", ".join(sorted(unknown_top))
        )
    if spec.get("version") != 1:
        raise MotionError("motion spec version must be 1")
    defaults = spec.get("defaults", {})
    if not isinstance(defaults, Mapping):
        raise MotionError("motion spec defaults must be an object")
    unknown_defaults = set(defaults) - {"trigger", "duration"}
    if unknown_defaults:
        raise MotionError(
            "motion spec defaults has unknown field(s): "
            + ", ".join(sorted(unknown_defaults))
        )
    slide_specs = spec.get("slides")
    if not isinstance(slide_specs, list):
        raise MotionError("motion spec slides must be an array")

    with zipfile.ZipFile(source, "r") as package:
        refs = resolve_slide_parts(package)
        ref_by_number = {ref["slide"]: ref for ref in refs}
        original_bytes = {
            ref["part"]: package.read(ref["part"]) for ref in refs
        }
    roots: dict[str, etree._Element] = {}
    dirty: set[str] = set()
    snapshots: dict[str, list[dict[str, Any]]] = {}
    expected_renames: dict[str, dict[int, str]] = {}
    readback: list[dict[str, Any]] = []
    morph_reports: list[dict[str, Any]] = []
    timing_written: set[str] = set()
    seen_slides: set[int] = set()

    def ensure_root(part: str) -> etree._Element:
        if part not in roots:
            root = parse_xml(original_bytes[part])
            roots[part] = root
            snapshots[part] = _shape_snapshot(shape_records(root))
        return roots[part]

    for position, raw_slide in enumerate(slide_specs, start=1):
        if not isinstance(raw_slide, Mapping):
            raise MotionError(f"slides[{position}] must be an object")
        unknown = set(raw_slide) - SLIDE_FIELDS
        if unknown:
            raise MotionError(
                f"slides[{position}] has unknown field(s): "
                + ", ".join(sorted(unknown))
            )
        slide_number = parse_positive_int(
            raw_slide.get("slide"), f"slides[{position}].slide"
        )
        if slide_number not in ref_by_number:
            raise MotionError(
                f"slide {slide_number} is outside the deck range 1..{len(refs)}"
            )
        if slide_number in seen_slides:
            raise MotionError(f"slide {slide_number} appears more than once in the spec")
        seen_slides.add(slide_number)
        ref = ref_by_number[slide_number]
        part = ref["part"]
        root = ensure_root(part)
        before_snapshot = copy.deepcopy(snapshots[part])
        allow_media_loss = raw_slide.get("allow_media_timing_loss", False)
        if not isinstance(allow_media_loss, bool):
            raise MotionError(
                f"slide {slide_number} allow_media_timing_loss must be boolean"
            )

        # Transition-only slides keep their existing object timing.
        if "transition" in raw_slide:
            _apply_transition(
                root, raw_slide.get("transition"), slide_number
            )
            dirty.add(part)

        if "effects" in raw_slide:
            raw_effects = raw_slide.get("effects")
            if not isinstance(raw_effects, list):
                raise MotionError(
                    f"slide {slide_number} effects must be an array (use [] to clear)"
                )
            records = shape_records(root)
            normalized_rows = [
                _normalize_effect_row(
                    row,
                    records,
                    slide_number=slide_number,
                    row_number=index,
                )
                for index, row in enumerate(raw_effects, start=1)
            ]
            duration = raw_slide.get("duration", defaults.get("duration", 0.6))
            trigger = raw_slide.get("trigger", defaults.get("trigger", "with-previous"))
            _apply_timing(
                root,
                normalized_rows,
                slide_number=slide_number,
                duration=duration,
                trigger=trigger,
                allow_media_loss=allow_media_loss,
            )
            dirty.add(part)
            timing_written.add(part)
            # Normalize once through the upstream public contract, then prove
            # that the serialized slide reads back to the exact request.
            try:
                default_ms = anim._seconds_to_ms(  # type: ignore[attr-defined]
                    duration, "animation duration", allow_zero=False
                )
                normalized_trigger = anim.normalize_animation_trigger(trigger)
                expected_targets = [
                    anim._normalize_target(  # type: ignore[attr-defined]
                        row, default_ms, normalized_trigger
                    )
                    for row in normalized_rows
                ]
                if expected_targets:
                    anim.validate_generated_animation_xml(
                        etree.tostring(root),
                        normalized_rows,
                        duration=duration,
                        trigger=trigger,
                    )
                elif timing_roots(root):
                    raise MotionError("empty effects request left a timing tree behind")
                anim.validate_slide_animation_structure(
                    root, require_supported_effects=bool(expected_targets)
                )
            except ValueError as exc:
                raise MotionError(
                    f"slide {slide_number} animation read-back failed: {exc}"
                ) from exc
            readback.append(
                {
                    "slide": slide_number,
                    "requested_effects": len(normalized_rows),
                    "timing_replaced": True,
                }
            )
        elif part in dirty:
            readback.append(
                {
                    "slide": slide_number,
                    "requested_effects": None,
                    "timing_replaced": False,
                    "note": "existing object timing preserved",
                }
            )

        # Morph pairs rename objects on both adjacent slides. Resolve effect
        # targets first so a spec may refer to the original Selection Pane
        # names instead of having to predict the "!!key" prefix.
        raw_pairs = raw_slide.get("morph_pairs")
        if raw_pairs is not None:
            if slide_number <= 1:
                raise MotionError(
                    f"slide {slide_number} cannot own Morph pairs without a previous slide"
                )
            if not isinstance(raw_pairs, list):
                raise MotionError(
                    f"slide {slide_number} morph_pairs must be an array"
                )
            source_ref = ref_by_number[slide_number - 1]
            source_root = ensure_root(source_ref["part"])
            for pair in raw_pairs:
                source_id, dest_id, forced_name = _rename_for_morph(
                    source_root,
                    root,
                    pair,
                    source_number=slide_number - 1,
                    dest_number=slide_number,
                )
                expected_renames.setdefault(source_ref["part"], {})[
                    source_id
                ] = forced_name
                expected_renames.setdefault(part, {})[dest_id] = forced_name
                dirty.add(source_ref["part"])
                dirty.add(part)
                morph_reports.append(
                    {
                        "from_slide": slide_number - 1,
                        "from_shape_id": source_id,
                        "to_slide": slide_number,
                        "to_shape_id": dest_id,
                        "forced_name": forced_name,
                    }
                )

    modified_parts: dict[str, bytes] = {}
    modified_slide_numbers: list[int] = []
    for part in sorted(dirty, key=lambda p: [r["part"] for r in refs].index(p)):
        root = roots[part]
        slide_number = next(ref["slide"] for ref in refs if ref["part"] == part)
        _normalize_slide_child_order(root)
        _validate_slide_timing_targets(root)
        if part in timing_written:
            errors = anim.validate_slide_animation_structure(
                root, require_supported_effects=True
            )
            if errors:
                raise MotionError(
                    f"slide {slide_number} final animation validation failed: "
                    + "; ".join(errors)
                )
        original_snapshot = snapshots[part]
        after_snapshot = _shape_snapshot(shape_records(root))
        expected = expected_renames.get(part, {})
        if len(original_snapshot) != len(after_snapshot):
            raise MotionError(
                f"internal preservation check failed on slide {slide_number}: "
                "shape count changed"
            )
        for before, after in zip(original_snapshot, after_snapshot):
            for field in ("id", "type", "text", "x", "y", "cx", "cy"):
                if before[field] != after[field]:
                    raise MotionError(
                        f"internal preservation check failed on slide {slide_number} "
                        f"shape {before['id']} field {field}"
                    )
            allowed_name = expected.get(after["id"], before["name"])
            if after["name"] != allowed_name:
                raise MotionError(
                    f"internal preservation check failed on slide {slide_number} "
                    f"shape {after['id']} name"
                )
        serialized = etree.tostring(
            root, encoding="UTF-8", xml_declaration=True, standalone=True
        )
        # Every rewritten slide must remain parseable.
        parse_xml(serialized)
        modified_parts[part] = serialized
        modified_slide_numbers.append(slide_number)

    if source.resolve() == output.resolve():
        # Read everything before the atomic replace; this mode is explicit.
        pass
    part_count, modified_count = _write_zip_atomic(source, output, modified_parts)
    report = {
        "input": str(source.resolve()),
        "output": str(output.resolve()),
        "spec": str(spec_path.resolve()),
        "slide_count": len(refs),
        "modified_slides": modified_slide_numbers,
        "modified_parts": sorted(modified_parts),
        "untouched_parts": part_count - modified_count,
        "morph_pairs": morph_reports,
        "readback": sorted(readback, key=lambda item: item["slide"]),
        "effects_written": sum(
            item["requested_effects"] or 0
            for item in readback
            if item["timing_replaced"]
        ),
    }
    if report_path is not None:
        report_path.parent.mkdir(parents=True, exist_ok=True)
        report_path.write_text(
            json.dumps(report, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
    return report


def validate_deck(
    path: Path, slide_numbers: list[int] | None = None
) -> dict[str, Any]:
    if not path.is_file():
        raise MotionError(f"PPTX file not found: {path}")
    errors: list[str] = []
    warnings: list[str] = []
    xml_parts = 0
    try:
        with zipfile.ZipFile(path, "r") as package:
            bad = package.testzip()
            if bad is not None:
                errors.append(f"ZIP CRC failure at {bad}")
            for info in package.infolist():
                if not (info.filename.endswith(".xml") or info.filename.endswith(".rels")):
                    continue
                xml_parts += 1
                try:
                    parse_xml(package.read(info.filename))
                except Exception as exc:
                    errors.append(f"{info.filename}: invalid XML: {exc}")
            refs = resolve_slide_parts(package)
            selected_refs = (
                refs
                if slide_numbers is None
                else [refs[number - 1] for number in slide_numbers]
            )
            total_rows = 0
            for ref in selected_refs:
                try:
                    root = parse_xml(package.read(ref["part"]))
                except Exception:
                    continue
                try:
                    _validate_slide_timing_targets(root)
                except MotionError as exc:
                    errors.append(f"slide {ref['slide']}: {exc}")
                carriers = timing_roots(root)
                if carriers:
                    struct_errors = anim.validate_slide_animation_structure(
                        root, require_supported_effects=False
                    )
                    for error in struct_errors:
                        errors.append(f"slide {ref['slide']}: {error}")
                    try:
                        rows = anim.read_slide_animation_sequence(
                            etree.tostring(root),
                            require_supported_effects=False,
                        ).rows
                        total_rows += len(rows)
                    except Exception as exc:
                        warnings.append(
                            f"slide {ref['slide']}: semantic reader skipped: {exc}"
                        )
                trans_errors = trans.validate_slide_transition_structure(root)
                for error in trans_errors:
                    errors.append(f"slide {ref['slide']} transition: {error}")
    except (OSError, zipfile.BadZipFile, MotionError) as exc:
        raise MotionError(f"cannot validate PPTX package {path}: {exc}") from exc
    return {
        "path": str(path.resolve()),
        "ok": not errors,
        "xml_parts_parsed": xml_parts,
        "slide_count": len(refs),
        "animation_slides_checked": len(selected_refs),
        "semantic_animation_rows": total_rows,
        "errors": errors,
        "warnings": warnings,
    }


def print_overview(summary: Mapping[str, Any]) -> None:
    print(f"PPTX: {summary['path']}")
    print(
        f"slides={summary['slide_count']}  "
        f"animated_slides={summary['slides_with_object_animation']}  "
        f"object_effects={summary['object_effect_count']}  "
        f"morph_slides={summary['morph_slides']}"
    )
    print(f"preset_classes={json.dumps(summary['preset_by_class'], ensure_ascii=False)}")
    print(f"transitions={json.dumps(summary['transitions'], ensure_ascii=False)}")


def print_inspection(result: Mapping[str, Any]) -> None:
    for slide in result["slides"]:
        tr = slide["transition"]
        print(
            f"\n=== slide {slide['slide']} | shapes={slide['shape_count']} "
            f"effects={slide['effect_count']} transition={tr.get('effect')} ==="
        )
        if slide["media_timing"]:
            print("media timing:", ", ".join(slide["media_timing"]))
        print("SHAPES")
        for shape in slide["shapes"]:
            text = f"  text={shape['text']!r}" if shape["text"] else ""
            print(f"  {shape['id']:>3}  {shape['type']:<12} {shape['name']!r}{text}")
        print("ANIMATION ROWS")
        if not slide["rows"]:
            print("  (none)")
        for index, row in enumerate(slide["rows"], start=1):
            if row.get("fallback_parse"):
                print(
                    f"  #{index} id={row.get('shape_id')} "
                    f"presetClass={row.get('preset_class')} {row.get('preset_id')} "
                    f"node={row.get('trigger')}"
                )
                continue
            trigger = row["trigger"]
            if row.get("trigger_shape_name"):
                trigger += f" via {row['trigger_shape_name']!r}"
            print(
                f"  #{index} shape={row['shape_name']!r}(#{row['shape_id']}) "
                f"effect={row['effect']} {trigger} "
                f"offset={row['offset_ms']}ms dur={row['duration_ms']}ms "
                f"opts={json.dumps(row['effect_options'], ensure_ascii=False)}"
            )
            modifiers = []
            for key in ("repeat_count", "auto_reverse", "rewind", "accelerate", "decelerate"):
                value = row.get(key)
                if value not in (None, False, 0.0):
                    modifiers.append(f"{key}={value}")
            if modifiers:
                print("     " + " ".join(modifiers))
        if slide.get("reader_warning"):
            print("  reader warning:", slide["reader_warning"])


AUTO_PROFILES: dict[str, dict[str, Any]] = {
    "calm": {
        "max_shapes": 4,
        "stagger_ms": 140,
        "duration": 0.5,
        "hero_path": None,
        "hero_path_duration": 0.9,
        "hero_zoom": False,
        "transition_duration": 0.35,
    },
    "business": {
        "max_shapes": 5,
        "stagger_ms": 120,
        "duration": 0.55,
        "hero_path": "path_up",
        "hero_path_duration": 0.95,
        "hero_zoom": False,
        "transition_duration": 0.35,
    },
    "teaching": {
        "max_shapes": 6,
        "stagger_ms": 140,
        "duration": 0.5,
        "hero_path": "path_left",
        "hero_path_duration": 0.9,
        "hero_zoom": False,
        "transition_duration": 0.3,
    },
    "showcase": {
        "max_shapes": 7,
        "stagger_ms": 100,
        "duration": 0.55,
        "hero_path": "path_up",
        "hero_path_duration": 1.0,
        "hero_zoom": True,
        "transition_duration": 0.45,
    },
}


def _shape_bbox(shape: Mapping[str, Any]) -> tuple[int, int, int, int] | None:
    try:
        x = int(shape.get("x"))
        y = int(shape.get("y"))
        cx = int(shape.get("cx"))
        cy = int(shape.get("cy"))
    except (TypeError, ValueError):
        return None
    if cx <= 0 or cy <= 0:
        return None
    return x, y, cx, cy


def _auto_candidate(shape: Mapping[str, Any]) -> bool:
    text = str(shape.get("text") or "").strip()
    kind = str(shape.get("type") or "")
    name = str(shape.get("name") or "")
    if name.startswith(("Chrome", "Decoration")):
        return False
    if not text and kind not in {"pic", "graphicFrame"}:
        return False
    if text and len(text) <= 6 and re.fullmatch(r"[\d\s/%.\-–—第页]+", text):
        return False
    return _shape_bbox(shape) is not None


def auto_plan_spec(
    path: Path,
    slide_numbers: list[int] | None = None,
    *,
    profile: str = "business",
    transition: str = "fade",
    replace_existing: bool = False,
) -> tuple[dict[str, Any], dict[str, Any]]:
    """Create a conservative, editable motion spec from a static deck."""
    if profile not in AUTO_PROFILES:
        raise MotionError(
            f"unknown auto-plan profile {profile!r}; "
            f"choose from {', '.join(AUTO_PROFILES)}"
        )
    if transition not in {"fade", "preserve"}:
        raise MotionError("auto-plan transition must be 'fade' or 'preserve'")
    settings = AUTO_PROFILES[profile]
    if slide_numbers is None:
        slide_numbers = list(range(1, deck_slide_count(path) + 1))
    inspected = inspect_deck(path, slide_numbers)["slides"]
    slides: list[dict[str, Any]] = []
    summary_slides: list[dict[str, Any]] = []
    skipped_media: list[int] = []
    preserved_existing: list[int] = []
    effects_total = 0

    for slide in inspected:
        slide_number = int(slide["slide"])
        if slide.get("media_timing"):
            skipped_media.append(slide_number)
            continue
        has_existing = bool(slide.get("rows") or slide.get("timing_present"))
        slide_entry: dict[str, Any] = {"slide": slide_number}
        if transition == "fade":
            slide_entry["transition"] = {
                "effect": "fade",
                "duration": settings["transition_duration"],
            }
        if has_existing and not replace_existing:
            preserved_existing.append(slide_number)
            if transition == "fade":
                slides.append(slide_entry)
            summary_slides.append(
                {
                    "slide": slide_number,
                    "mode": "preserve-existing",
                    "effects": 0,
                }
            )
            continue

        candidates = [
            shape for shape in slide.get("shapes", []) if _auto_candidate(shape)
        ]
        if not candidates:
            if transition == "fade":
                slides.append(slide_entry)
            summary_slides.append(
                {"slide": slide_number, "mode": "transition-only", "effects": 0}
            )
            continue

        def score(shape: Mapping[str, Any]) -> tuple[float, int]:
            text = str(shape.get("text") or "")
            kind = str(shape.get("type") or "")
            bbox = _shape_bbox(shape) or (0, 0, 0, 0)
            value = min(len(text), 100)
            if kind in {"pic", "graphicFrame"}:
                value += 35
            if len(text) > 50:
                value += 20
            # A mild area bonus favors hero cards without overpowering text.
            value += min(12.0, max(0.0, (bbox[2] * bbox[3]) / 1e13))
            return value, int(shape.get("id") or 0)

        chosen = sorted(candidates, key=score, reverse=True)[
            : int(settings["max_shapes"])
        ]
        chosen.sort(
            key=lambda shape: (
                int(shape.get("y") or 0) // 500_000,
                int(shape.get("x") or 0),
                int(shape.get("id") or 0),
            )
        )

        hero_id: int | None = None
        if settings["hero_path"] and len(chosen) >= 2:
            # The first reading-order object is normally the title; choose the
            # largest remaining visual block as the motion anchor.
            hero = max(
                chosen[1:],
                key=lambda shape: int((_shape_bbox(shape) or (0, 0, 0, 0))[2])
                * int((_shape_bbox(shape) or (0, 0, 0, 0))[3]),
            )
            hero_id = int(hero["id"])

        effects: list[dict[str, Any]] = []
        for index, shape in enumerate(chosen):
            shape_id = int(shape["id"])
            delay_ms = index * int(settings["stagger_ms"])
            is_hero = shape_id == hero_id
            base_effect = (
                "entrance_zoom"
                if is_hero and settings["hero_zoom"]
                else "entrance_fade"
            )
            row: dict[str, Any] = {
                "shape_id": shape_id,
                "effect": base_effect,
                "trigger": "with-previous",
                "delay_ms": delay_ms,
                "duration": (
                    0.75 if is_hero and settings["hero_zoom"] else (
                        0.45 if index == 0 else float(settings["duration"])
                    )
                ),
            }
            if base_effect == "entrance_zoom":
                row["effect_options"] = {"direction": "in"}
            effects.append(row)
            if is_hero and settings["hero_path"]:
                effects.append(
                    {
                        "shape_id": shape_id,
                        "effect": settings["hero_path"],
                        "trigger": "with-previous",
                        "delay_ms": delay_ms,
                        "duration": settings["hero_path_duration"],
                        "decelerate": 0.5,
                        "effect_options": {"relative": True},
                    }
                )
        slide_entry["effects"] = effects
        slides.append(slide_entry)
        effects_total += len(effects)
        summary_slides.append(
            {
                "slide": slide_number,
                "mode": "auto",
                "effects": len(effects),
                "shapes": [int(shape["id"]) for shape in chosen],
                "hero_shape_id": hero_id,
            }
        )

    spec = {
        "version": 1,
        "source": str(path.resolve()),
        "_note": (
            f"auto-plan profile={profile}; transition={transition}; "
            "review timing/shape choices before apply. Existing media timing "
            "slides are skipped. Omit an effects key to preserve old timing."
        ),
        "defaults": {"trigger": "with-previous", "duration": settings["duration"]},
        "slides": slides,
    }
    summary = {
        "path": str(path.resolve()),
        "profile": profile,
        "transition": transition,
        "slides_considered": len(inspected),
        "slides_planned": len(slides),
        "effects_planned": effects_total,
        "preserved_existing_slides": preserved_existing,
        "skipped_media_slides": skipped_media,
        "slides": summary_slides,
    }
    return spec, summary


def _run_deck_command(args: argparse.Namespace) -> int:
    try:
        import pptx_decks as decks
        import original_decks as original
    except ImportError as exc:
        raise MotionError(
            "deck/template commands require python-pptx; "
            "install it with: python -m pip install 'python-pptx>=1.0'"
        ) from exc
    try:
        if args.command == "templates":
            if args.templates_command == "list":
                entries = decks.list_templates(args.library)
                if args.as_json:
                    print(json.dumps(entries, ensure_ascii=False, indent=2))
                else:
                    print(decks.format_template_list(entries))
                return 0
            if args.templates_command == "show":
                resolved, detail, intro = decks.template_detail(
                    args.template,
                    libraries=args.library,
                    slides=args.slides,
                )
                if args.as_json:
                    print(
                        json.dumps(
                            {
                                "template": {
                                    "slug": resolved.slug,
                                    "name": resolved.name,
                                    "source": resolved.source,
                                    "template_path": str(resolved.template_path),
                                    "detail_path": str(resolved.detail_path)
                                    if resolved.detail_path
                                    else None,
                                    "preview_path": str(resolved.preview_path)
                                    if resolved.preview_path
                                    else None,
                                },
                                "intro": intro,
                                "detail": detail,
                            },
                            ensure_ascii=False,
                            indent=2,
                        )
                    )
                else:
                    print(
                        decks.format_template_detail(
                            resolved,
                            detail,
                            intro,
                            slides_was_given=args.slides is not None,
                        )
                    )
                return 0
            if args.templates_command == "extract":
                result = decks.extract_template_pack(
                    args.pptx,
                    args.output_dir,
                    slug=args.slug,
                    name=args.name,
                    force=args.force,
                )
                print(json.dumps(result, ensure_ascii=False, indent=2))
                return 0
        if args.command == "edits":
            if args.edits_command == "scaffold":
                spec = decks.scaffold_edits(
                    args.template,
                    args.output,
                    slides=args.slides,
                    libraries=args.library,
                    detail_override=args.detail,
                    overwrite=args.overwrite,
                )
                print(
                    f"wrote {args.output} ({len(spec['selected_slides'])} slides, "
                    f"{len(spec['edits'])} editable slots)"
                )
                return 0
        if args.command == "build":
            report = decks.build_deck(
                args.template,
                args.edits,
                args.output,
                detail_override=args.detail,
                libraries=args.library,
                strict=args.strict,
                no_lint=args.no_lint,
                fail_on_overflow=args.fail_on_overflow,
                overwrite=args.overwrite,
                allow_partial=args.allow_partial,
                report_path=args.report,
            )
            print(json.dumps(report, ensure_ascii=False, indent=2))
            return 0
        if args.command == "original":
            if args.original_command == "list":
                info = original.list_themes_and_layouts()
                if args.as_json:
                    print(json.dumps(info, ensure_ascii=False, indent=2))
                else:
                    print(original.format_themes_and_layouts())
                return 0
            if args.original_command == "scaffold":
                spec = original.original_deck_scaffold(args.theme)
                if args.output.exists() and not args.overwrite:
                    raise MotionError(
                        f"{args.output} already exists; pass --overwrite to replace it"
                    )
                args.output.parent.mkdir(parents=True, exist_ok=True)
                args.output.write_text(
                    json.dumps(spec, ensure_ascii=False, indent=2) + "\n",
                    encoding="utf-8",
                )
                print(
                    f"wrote {args.output} "
                    f"(theme={args.theme}, {len(spec['slides'])} preview slides)"
                )
                return 0
            if args.original_command == "build":
                report = original.build_original_deck(
                    args.spec,
                    args.output,
                    overwrite=args.overwrite,
                    allow_placeholders=args.allow_placeholders,
                    report_path=args.report,
                )
                print(json.dumps(report, ensure_ascii=False, indent=2))
                return 0
    except (decks.DeckError, original.OriginalDeckError) as exc:
        raise MotionError(str(exc)) from exc
    return 0


def collect_doctor_report(libraries: Iterable[Path] | None = None) -> dict[str, Any]:
    """Check the runtime, dependencies, registries, and template library health."""
    checks: list[dict[str, Any]] = []

    def add(name: str, ok: bool, detail: str, required: bool = True) -> None:
        checks.append(
            {"name": name, "ok": bool(ok), "required": required, "detail": detail}
        )

    add(
        "python",
        sys.version_info >= (3, 10),
        f"{sys.version.split()[0]} (requires >= 3.10)",
    )

    try:
        import lxml

        add("lxml", True, getattr(lxml, "__version__", "unknown"))
    except Exception as exc:  # pragma: no cover - depends on environment
        add("lxml", False, f"missing: {exc}")

    pptx_available = False
    try:
        import pptx

        pptx_version = getattr(pptx, "__version__", "unknown")
        add("python-pptx", True, f"{pptx_version} (needed for templates/edits/build/original)")
        pptx_available = True
    except Exception as exc:  # pragma: no cover - depends on environment
        add("python-pptx", False, f"missing: {exc}")

    preset_counts = Counter(
        info.get("category") for info in anim.NATIVE_ANIMATIONS.values()
    )
    expected_counts = {"entrance": 53, "emphasis": 33, "path": 64, "exit": 53}
    presets_ok = (
        len(anim.NATIVE_ANIMATIONS) == 203
        and dict(preset_counts) == expected_counts
    )
    add(
        "animation-presets",
        presets_ok,
        f"{len(anim.NATIVE_ANIMATIONS)} presets: "
        + ", ".join(f"{key}={preset_counts.get(key, 0)}" for key in expected_counts),
    )

    transition_keys = tuple(trans.NATIVE_TRANSITION_KEYS)
    add(
        "transitions",
        len(transition_keys) == 48 and "morph" in transition_keys,
        f"{len(transition_keys)} transitions, morph={'morph' in transition_keys}",
    )

    library = SKILL_ROOT / "templates" / "library"
    pack_dirs = (
        sorted(
            path
            for path in library.iterdir()
            if path.is_dir() and (path / "template.pptx").is_file()
        )
        if library.is_dir()
        else []
    )
    missing_meta = sorted(
        path.name for path in pack_dirs if not (path / "detail.json").is_file()
    )
    if pack_dirs:
        add(
            "builtin-templates",
            not missing_meta,
            f"{len(pack_dirs)} packs in {library}"
            + (f"; missing detail.json: {missing_meta}" if missing_meta else ""),
        )
    else:
        add(
            "builtin-templates",
            True,
            "none bundled (template assets are not redistributed); "
            "pass --library DIR or set MOTION_PPT_TEMPLATE_LIBRARIES",
            required=False,
        )

    example_spec = SKILL_ROOT / "templates" / "original-deck-example.json"
    try:
        example_data = json.loads(example_spec.read_text(encoding="utf-8"))
        example_slides = len(example_data.get("slides", []))
        add(
            "example-deck",
            example_slides > 0,
            f"{example_slides} slides in {example_spec.name}",
        )
    except Exception as exc:
        add("example-deck", False, f"cannot read {example_spec}: {exc}")

    if pptx_available:
        try:
            import original_decks as original

            theme_count = len(original.THEMES)
            layout_count = len(original.LAYOUTS)
            add(
                "original-design",
                theme_count == 5 and layout_count == 12,
                f"{theme_count} themes, {layout_count} layouts",
            )
        except Exception as exc:  # pragma: no cover - depends on environment
            add("original-design", False, f"cannot import original_decks: {exc}")
    else:
        add("original-design", False, "skipped: python-pptx is not installed")

    ffprobe = shutil.which("ffprobe")
    add(
        "ffprobe",
        bool(ffprobe),
        ffprobe or "not found (optional; only needed to validate non-WAV sound cues)",
        required=False,
    )

    for raw_library in libraries or ():
        extra = Path(raw_library)
        extra_packs = (
            sorted(
                path
                for path in extra.iterdir()
                if path.is_dir() and (path / "template.pptx").is_file()
            )
            if extra.is_dir()
            else []
        )
        add(
            f"library:{extra}",
            extra.is_dir() and len(extra_packs) > 0,
            f"{len(extra_packs)} packs"
            if extra.is_dir()
            else "directory not found",
        )

    return {
        "ok": all(check["ok"] for check in checks if check["required"]),
        "version": SKILL_VERSION,
        "python": sys.version.split()[0],
        "skill_root": str(SKILL_ROOT),
        "checks": checks,
    }


def print_doctor_report(report: Mapping[str, Any]) -> None:
    for check in report["checks"]:
        if check["ok"]:
            mark = "PASS"
        else:
            mark = "FAIL" if check["required"] else "WARN"
        print(f"[{mark}] {check['name']}: {check['detail']}")
    print(f"motion-ppt {report['version']} doctor: {'OK' if report['ok'] else 'ISSUES FOUND'}")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="motion_ppt.py",
        description=(
            "Create PowerPoint decks from templates and author native object "
            "animations, triggers, motion paths, and Morph transitions."
        ),
    )
    parser.add_argument(
        "--version", action="version", version=f"motion-ppt {SKILL_VERSION}"
    )
    sub = parser.add_subparsers(dest="command", required=True)

    doctor_parser = sub.add_parser(
        "doctor",
        help="check Python, dependencies, animation registries, and template library health",
    )
    doctor_parser.add_argument(
        "--library",
        action="append",
        type=Path,
        default=[],
        help="extra template library directory to check; repeatable",
    )
    doctor_parser.add_argument("--json", action="store_true", dest="as_json")

    inspect_parser = sub.add_parser(
        "inspect", help="show deck overview or detailed slide shapes/animation rows"
    )
    inspect_parser.add_argument("pptx", type=Path)
    inspect_parser.add_argument(
        "--slides",
        help="1-based slide list/ranges, e.g. 1,4,112-115; omit for overview",
    )
    inspect_parser.add_argument("--json", action="store_true", dest="as_json")

    scaffold_parser = sub.add_parser(
        "scaffold", help="write an editable motion JSON scaffold for selected slides"
    )
    scaffold_parser.add_argument("pptx", type=Path)
    scaffold_parser.add_argument("output", type=Path)
    scaffold_parser.add_argument(
        "--slides", required=True, help="1-based slide list/ranges"
    )
    scaffold_parser.add_argument("--overwrite", action="store_true")

    apply_parser = sub.add_parser(
        "apply", help="apply a motion JSON spec to a new copy of an existing PPTX"
    )
    apply_parser.add_argument("pptx", type=Path)
    apply_parser.add_argument("spec", type=Path)
    apply_parser.add_argument("output", type=Path)
    apply_parser.add_argument("--report", type=Path)
    apply_parser.add_argument(
        "--in-place",
        action="store_true",
        help="explicitly allow output to replace the input after validation",
    )

    validate_parser = sub.add_parser(
        "validate", help="check ZIP/XML integrity, timing targets, structures, transitions"
    )
    validate_parser.add_argument("pptx", type=Path)
    validate_parser.add_argument(
        "--slides",
        help="limit deep animation/transition checks to slide list/ranges; XML integrity still scans the package",
    )
    validate_parser.add_argument("--json", action="store_true", dest="as_json")

    effects_parser = sub.add_parser(
        "effects", help="list or describe the 203 native object-animation presets"
    )
    effects_parser.add_argument("--category", choices=["entrance", "emphasis", "path", "exit"])
    effects_parser.add_argument("--search")
    effects_parser.add_argument("--describe", help="canonical effect key")
    effects_parser.add_argument("--json", action="store_true", dest="as_json")

    transitions_parser = sub.add_parser(
        "transitions", help="list or describe native slide transitions"
    )
    transitions_parser.add_argument("--describe")
    transitions_parser.add_argument("--json", action="store_true", dest="as_json")

    templates_parser = sub.add_parser(
        "templates",
        help="list/show built-in or external templates, or package a user PPTX as a template",
    )
    templates_sub = templates_parser.add_subparsers(
        dest="templates_command", required=True
    )
    templates_list = templates_sub.add_parser(
        "list", help="list built-in and external template packs"
    )
    templates_list.add_argument(
        "--library",
        action="append",
        type=Path,
        default=[],
        help="extra template library directory; repeatable",
    )
    templates_list.add_argument("--json", action="store_true", dest="as_json")

    templates_show = templates_sub.add_parser(
        "show", help="show template metadata, page roles, and slot details"
    )
    templates_show.add_argument("template", help="slug, pack directory, or .pptx path")
    templates_show.add_argument(
        "--slides",
        help="optional 1-based slide list/ranges; adds slot details for those pages",
    )
    templates_show.add_argument(
        "--library", action="append", type=Path, default=[]
    )
    templates_show.add_argument("--json", action="store_true", dest="as_json")

    templates_extract = templates_sub.add_parser(
        "extract", help="package a user-provided .pptx as a reusable template pack"
    )
    templates_extract.add_argument("pptx", type=Path)
    templates_extract.add_argument("output_dir", type=Path)
    templates_extract.add_argument("--slug")
    templates_extract.add_argument("--name")
    templates_extract.add_argument("--force", action="store_true")

    edits_parser = sub.add_parser(
        "edits", help="scaffold an edits.json for template text replacement"
    )
    edits_sub = edits_parser.add_subparsers(dest="edits_command", required=True)
    edits_scaffold = edits_sub.add_parser(
        "scaffold", help="write an editable text-replacement spec for selected slides"
    )
    edits_scaffold.add_argument(
        "template", help="built-in slug, external pack, pack directory, or .pptx path"
    )
    edits_scaffold.add_argument("output", type=Path)
    edits_scaffold.add_argument(
        "--slides",
        help="1-based slide list/ranges; defaults to recommended pages or all pages",
    )
    edits_scaffold.add_argument(
        "--library", action="append", type=Path, default=[]
    )
    edits_scaffold.add_argument("--detail", type=Path)
    edits_scaffold.add_argument("--overwrite", action="store_true")

    build_cmd = sub.add_parser(
        "build",
        help="build a static deck from a template and edits.json (text/chart replacement + slide selection)",
    )
    build_cmd.add_argument(
        "template", help="built-in slug, external pack, pack directory, or .pptx path"
    )
    build_cmd.add_argument("edits", type=Path)
    build_cmd.add_argument("output", type=Path)
    build_cmd.add_argument("--detail", type=Path)
    build_cmd.add_argument(
        "--library", action="append", type=Path, default=[]
    )
    build_cmd.add_argument("--report", type=Path)
    build_cmd.add_argument(
        "--strict",
        action="store_true",
        help="fail on expected-text mismatch, unfilled editable slots, and pending _todo scaffold items",
    )
    build_cmd.add_argument(
        "--no-lint", action="store_true", help="disable capacity/ellipsis advisory checks"
    )
    build_cmd.add_argument(
        "--fail-on-overflow",
        action="store_true",
        help="treat capacity warnings as errors (never blocks ellipsis warnings)",
    )
    build_cmd.add_argument(
        "--overwrite", action="store_true", help="replace an existing output file"
    )
    build_cmd.add_argument(
        "--allow-partial",
        action="store_true",
        help="with --strict, allow unfilled slots / pending scaffold items",
    )

    auto_plan = sub.add_parser(
        "auto-plan",
        help="generate a conservative editable motion.json from a static deck",
    )
    auto_plan.add_argument("pptx", type=Path)
    auto_plan.add_argument("output", type=Path)
    auto_plan.add_argument(
        "--slides", help="optional 1-based slide list/ranges; default all slides"
    )
    auto_plan.add_argument(
        "--profile",
        choices=sorted(AUTO_PROFILES),
        default="business",
    )
    auto_plan.add_argument(
        "--transition", choices=["fade", "preserve"], default="fade"
    )
    auto_plan.add_argument(
        "--replace-existing",
        action="store_true",
        help="replace existing object timing; default preserves slides that already animate",
    )
    auto_plan.add_argument("--overwrite", action="store_true")

    original_parser = sub.add_parser(
        "original",
        help="build a well-designed deck without a template (original design system)",
    )
    original_sub = original_parser.add_subparsers(
        dest="original_command", required=True
    )
    original_list = original_sub.add_parser(
        "list", help="list original-design themes and layouts"
    )
    original_list.add_argument("--json", action="store_true", dest="as_json")

    original_scaffold = original_sub.add_parser(
        "scaffold", help="write an editable deck.json scaffold for original design"
    )
    original_scaffold.add_argument("output", type=Path)
    original_scaffold.add_argument(
        "--theme",
        choices=["consulting", "editorial", "sage", "tech", "crimson"],
        default="consulting",
    )
    original_scaffold.add_argument("--overwrite", action="store_true")

    original_build = original_sub.add_parser(
        "build", help="render a deck.json into a polished 16:9 original PPTX"
    )
    original_build.add_argument("spec", type=Path)
    original_build.add_argument("output", type=Path)
    original_build.add_argument("--report", type=Path)
    original_build.add_argument("--overwrite", action="store_true")
    original_build.add_argument(
        "--allow-placeholders",
        action="store_true",
        help="allow building a spec that still contains _todo markers",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    try:
        if args.command == "doctor":
            report = collect_doctor_report(args.library)
            if args.as_json:
                print(json.dumps(report, ensure_ascii=False, indent=2))
            else:
                print_doctor_report(report)
            return 0 if report["ok"] else 1

        if args.command in {"templates", "edits", "build", "original"}:
            return _run_deck_command(args)

        if args.command == "auto-plan":
            if args.output.exists() and not args.overwrite:
                raise MotionError(
                    f"{args.output} already exists; pass --overwrite to replace it"
                )
            numbers = (
                parse_slide_numbers(args.slides, deck_slide_count(args.pptx))
                if args.slides
                else None
            )
            spec, summary = auto_plan_spec(
                args.pptx,
                numbers,
                profile=args.profile,
                transition=args.transition,
                replace_existing=args.replace_existing,
            )
            args.output.parent.mkdir(parents=True, exist_ok=True)
            args.output.write_text(
                json.dumps(spec, ensure_ascii=False, indent=2) + "\n",
                encoding="utf-8",
            )
            summary["output"] = str(args.output)
            print(json.dumps(summary, ensure_ascii=False, indent=2))
            return 0

        if args.command == "inspect":
            if args.slides:
                numbers = parse_slide_numbers(
                    args.slides, deck_slide_count(args.pptx)
                )
                result = inspect_deck(args.pptx, numbers)
                if args.as_json:
                    print(json.dumps(result, ensure_ascii=False, indent=2))
                else:
                    print_inspection(result)
            else:
                result = deck_overview(args.pptx)
                if args.as_json:
                    print(json.dumps(result, ensure_ascii=False, indent=2))
                else:
                    print_overview(result)
            return 0

        if args.command == "scaffold":
            if args.output.exists() and not args.overwrite:
                raise MotionError(
                    f"{args.output} already exists; pass --overwrite to replace it"
                )
            numbers = parse_slide_numbers(
                args.slides, deck_slide_count(args.pptx)
            )
            spec = scaffold_spec(args.pptx, numbers)
            args.output.parent.mkdir(parents=True, exist_ok=True)
            args.output.write_text(
                json.dumps(spec, ensure_ascii=False, indent=2) + "\n",
                encoding="utf-8",
            )
            print(f"wrote {args.output} ({len(spec['slides'])} slide scaffolds)")
            return 0

        if args.command == "apply":
            report = apply_motion_spec(
                args.pptx,
                args.spec,
                args.output,
                allow_in_place=args.in_place,
                report_path=args.report,
            )
            print(json.dumps(report, ensure_ascii=False, indent=2))
            return 0

        if args.command == "validate":
            numbers = (
                parse_slide_numbers(args.slides, deck_slide_count(args.pptx))
                if args.slides
                else None
            )
            result = validate_deck(args.pptx, numbers)
            if args.as_json:
                print(json.dumps(result, ensure_ascii=False, indent=2))
            else:
                print(
                    f"{'OK' if result['ok'] else 'FAILED'}: "
                    f"{result['animation_slides_checked']}/{result['slide_count']} slides checked, "
                    f"{result['xml_parts_parsed']} XML parts, "
                    f"{result['semantic_animation_rows']} readable animation rows"
                )
                for warning in result["warnings"]:
                    print("warning:", warning)
                for error in result["errors"]:
                    print("error:", error)
            return 0 if result["ok"] else 1

        if args.command == "effects":
            if args.describe:
                try:
                    result = anim.describe_animation_effect(args.describe)
                except ValueError as exc:
                    raise MotionError(str(exc)) from exc
                print(json.dumps(result, ensure_ascii=False, indent=2))
                return 0
            keys = list(anim.NATIVE_ANIMATION_KEYS)
            if args.category:
                keys = [
                    key
                    for key in keys
                    if anim.NATIVE_ANIMATIONS[key]["category"] == args.category
                ]
            if args.search:
                needle = args.search.casefold()
                keys = [
                    key
                    for key in keys
                    if needle in key.casefold()
                    or needle in anim.NATIVE_ANIMATIONS[key]["name"].casefold()
                ]
            if args.as_json:
                print(json.dumps(keys, ensure_ascii=False, indent=2))
            else:
                for key in keys:
                    info = anim.NATIVE_ANIMATIONS[key]
                    print(f"{key:<34} {info['name']}")
            return 0

        if args.command == "transitions":
            if args.describe:
                try:
                    result = trans.describe_transition_effect(args.describe)
                except ValueError as exc:
                    raise MotionError(str(exc)) from exc
                print(json.dumps(result, ensure_ascii=False, indent=2))
                return 0
            if args.as_json:
                print(json.dumps(list(trans.NATIVE_TRANSITION_KEYS), indent=2))
            else:
                for key in trans.NATIVE_TRANSITION_KEYS:
                    print(f"{key:<20} {trans.NATIVE_TRANSITIONS[key]['name']}")
            return 0
    except MotionError as exc:
        print(f"motion-ppt error: {exc}", file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
