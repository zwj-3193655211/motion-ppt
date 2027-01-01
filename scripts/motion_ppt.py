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
import subprocess
import sys
import tempfile
import zipfile
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import Any, Iterable, Mapping, Sequence

from lxml import etree

import pptx_animations as anim
import pptx_transitions as trans
import animation_library as pattern_library
import pptx_visual_audit as visual
import asset_sources as sources
import svg_assets as svg
import font_kit

SKILL_VERSION = "1.15.0"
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
        raw_rotation = xfrm.get("rot") if xfrm is not None else None
        try:
            rotation_degrees = (
                round(int(raw_rotation) / 60000.0, 3)
                if raw_rotation is not None
                else 0.0
            )
        except (TypeError, ValueError):
            rotation_degrees = None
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
                "rotation_deg": rotation_degrees,
                "flip_h": xfrm.get("flipH") in {"1", "true"}
                if xfrm is not None
                else False,
                "flip_v": xfrm.get("flipV") in {"1", "true"}
                if xfrm is not None
                else False,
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
    reader_errors: list[str] = []
    parse_mode = "none"
    try:
        sequence = anim.read_slide_animation_sequence(
            etree.tostring(root), require_supported_effects=False
        )
        rows = [_row_to_dict(row, records) for row in sequence.rows]
        parse_mode = "strict"
    except Exception as exc:
        reader_error = str(exc)
        # PowerPoint-authored files sometimes violate the writer's strict
        # invariants (for example accel + decel > 100%, an entrance effect
        # without transition="in", or repeatCount="indefinite").  Those are
        # warnings for learning and inspection, not a reason to throw away
        # every otherwise-readable row on the slide.  Read the projected
        # timing branch tolerantly and retain both the rows and the errors.
        try:
            projected = anim._select_supported_timing_branch(
                anim.ET.fromstring(etree.tostring(root))
            )
            tolerant_errors: list[str] = []
            tolerant_rows = anim._animation_rows(
                projected,
                tolerant_errors,
                require_behavior_signatures=False,
            )
            reader_errors = list(dict.fromkeys(tolerant_errors))
            rows = [_row_to_dict(row, records) for row in tolerant_rows]
            if rows:
                parse_mode = "tolerant"
        except Exception as tolerant_exc:
            reader_errors.append(f"tolerant reader failed: {tolerant_exc}")
        if not rows:
            parse_mode = "fallback"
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
        "parse_mode": parse_mode,
    }
    if reader_error:
        result["reader_warning"] = reader_error
    if reader_errors:
        result["reader_errors"] = reader_errors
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


def slide_notes_text(package: zipfile.ZipFile, ref: Mapping[str, Any]) -> str:
    """Return the speaker-notes body text of one slide (empty when absent)."""
    part = str(ref.get("part") or "")
    if not part:
        return ""
    rels_part = posixpath.join(
        posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels"
    )
    try:
        rels = parse_xml(package.read(rels_part))
    except KeyError:
        return ""
    target = ""
    for rel in rels.xpath("./pr:Relationship", namespaces=NS):
        if str(rel.get("Type") or "").endswith("/notesSlide"):
            target = str(rel.get("Target") or "")
            break
    if not target:
        return ""
    notes_part = (
        target.lstrip("/")
        if target.startswith("/")
        else posixpath.normpath(posixpath.join(posixpath.dirname(part), target))
    )
    try:
        root = parse_xml(package.read(notes_part))
    except KeyError:
        return ""
    lines: list[str] = []
    for shape in root.xpath(".//p:sp", namespaces=NS):
        placeholder = shape.xpath("./p:nvSpPr/p:nvPr/p:ph", namespaces=NS)
        if not placeholder or placeholder[0].get("type") != "body":
            continue
        lines.extend(
            text.strip()
            for text in shape.xpath(".//a:t/text()", namespaces=NS)
            if text and text.strip()
        )
    return "\n".join(lines)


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
            slide_data = inspect_slide(root, ref)
            slide_data["notes"] = slide_notes_text(package, ref)
            slides.append(slide_data)
        size = parse_xml(package.read("ppt/presentation.xml")).find(qn("p", "sldSz"))
        slide_size = (
            {"cx": int(size.get("cx")), "cy": int(size.get("cy"))}
            if size is not None
            else None
        )
    return {
        "path": str(path.resolve()),
        "slide_size": slide_size,
        "slides": slides,
    }


def rehearsal_slide(slide: Mapping[str, Any]) -> dict[str, Any]:
    """Group read-back rows by the event that starts their local clock."""
    events: dict[tuple[str, int], dict[str, Any]] = {}
    clicks = 0
    warnings = [slide["reader_warning"]] if slide.get("reader_warning") else []
    if slide.get("media_timing"):
        warnings.append("媒体或命令的播放时间不计入对象动画。")
    for row in slide["rows"]:
        if row.get("fallback_parse"):
            continue  # No reliable timing; keep the reader warning instead.
        button = row["trigger_shape_id"]
        if button is not None:
            key = ("shape", button)
            label = f"点选 {row['trigger_shape_name']} (#{button})"
        else:
            if row["trigger"] == "on-click":
                clicks += 1
            key = ("click" if clicks else "entry", clicks)
            label = f"单击 {clicks}" if clicks else "入页自动"
        event = events.setdefault(key, {
            "kind": key[0], "index": key[1], "label": label,
            "end_ms": 0, "rows": [],
        })
        start = row["offset_ms"]
        span = row["playback_duration_ms"]
        end = start + span if span is not None else None
        event["rows"].append({
            "start_ms": start, "end_ms": end, "shape_id": row["shape_id"],
            "shape": row["shape_name"], "effect": row["effect"],
        })
        if end is None or event["end_ms"] is None:
            event["end_ms"] = None
        else:
            event["end_ms"] = max(event["end_ms"], end)
    for event in events.values():
        event["rows"].sort(key=lambda item: item["start_ms"])
    transition = slide["transition"]
    if transition.get("parse_warning"):
        warnings.append(transition["parse_warning"])
    if transition.get("advance_after_ms") is not None and (
        clicks or any(kind == "shape" for kind, _ in events)
    ):
        warnings.append("本页同时有互动和自动换页，现场讲解前请核对计时。")
    return {
        "slide": slide["slide"], "transition": slide["transition"],
        "main_clicks": clicks, "events": list(events.values()), "warnings": warnings,
    }


def rehearse_deck(
    path: Path, spec_path: Path | None = None, slide_numbers: list[int] | None = None
) -> dict[str, Any]:
    """Dry-run the actual writer on a disposable copy, or review a saved deck."""
    if spec_path is None:
        inspected = inspect_deck(path, slide_numbers)
    else:
        with tempfile.TemporaryDirectory(prefix="motion-ppt-") as tmp:
            preview = Path(tmp) / "rehearsal.pptx"
            apply_motion_spec(path, spec_path, preview)
            inspected = inspect_deck(preview, slide_numbers)
    return {"slides": [rehearsal_slide(slide) for slide in inspected["slides"]]}


def print_rehearsal(report: Mapping[str, Any]) -> None:
    print("时间相对各自触发点，单位 ms。转场、等待点击和阅读时间另计。")
    for slide in report["slides"]:
        settings = slide["transition"]
        transition = settings.get("effect") or "无"
        advance = "可单击换页" if settings.get("advance_on_click") is not False else "禁用单击换页"
        after = settings.get("advance_after_ms")
        if after is not None:
            advance += f"，自动换页 {after} ms"
        if settings.get("parse_warning"):
            advance = "换页设置未能解析"
        print(f"\n第 {slide['slide']} 页  转场 {transition}  主序列单击 {slide['main_clicks']} 次  {advance}")
        for warning in slide["warnings"]:
            print(f"  注意  {warning}")
        for event in slide["events"]:
            print(f"  {event['label']}")
            for row in event["rows"]:
                end = row["end_ms"] if row["end_ms"] is not None else "?"
                print(f"    {row['start_ms']:>5}–{end:<5}  {row['shape']} "
                      f"(#{row['shape_id']})  {row['effect'] or '?'}")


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
    path: Path,
    slide_numbers: list[int] | None = None,
    *,
    require_animation: bool = False,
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
            animated_slides_checked = 0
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
                        if rows:
                            animated_slides_checked += 1
                    except Exception as exc:
                        warnings.append(
                            f"slide {ref['slide']}: semantic reader skipped: {exc}"
                        )
                trans_errors = trans.validate_slide_transition_structure(root)
                for error in trans_errors:
                    errors.append(f"slide {ref['slide']} transition: {error}")
    except (OSError, zipfile.BadZipFile, MotionError) as exc:
        raise MotionError(f"cannot validate PPTX package {path}: {exc}") from exc
    if require_animation and total_rows == 0:
        errors.append(
            "animation required, but no readable object-animation rows were found "
            "in the selected slides"
        )
    return {
        "path": str(path.resolve()),
        "ok": not errors,
        "xml_parts_parsed": xml_parts,
        "slide_count": len(refs),
        "animation_slides_checked": len(selected_refs),
        "animated_slides_checked": animated_slides_checked,
        "require_animation": require_animation,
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
    # Reading-first: pure fades, tight budget, no directional motion.
    "calm": {
        "max_shapes": 4,
        "lead_ms": 520,
        "beat_ms": 700,
        "stagger_ms": 140,
        "duration": 0.5,
        "visual_effect": "fade",
        "hero_mode": None,
        "hero_duration": 0.7,
        "fly_duration": 0.7,
        "fly_decelerate": 0.4,
        "transition_duration": 0.35,
    },
    # Proposal default: fades for text, side fly-ins for pictures/charts.
    "business": {
        "max_shapes": 5,
        "lead_ms": 500,
        "beat_ms": 620,
        "stagger_ms": 120,
        "duration": 0.55,
        "visual_effect": "fly",
        "hero_mode": None,
        "hero_duration": 0.7,
        "fly_duration": 0.7,
        "fly_decelerate": 0.45,
        "transition_duration": 0.35,
    },
    # Classroom: one extra object, slightly slower stagger.
    "teaching": {
        "max_shapes": 6,
        "lead_ms": 500,
        "beat_ms": 760,
        "stagger_ms": 140,
        "duration": 0.5,
        "visual_effect": "fly",
        "hero_mode": None,
        "hero_duration": 0.7,
        "fly_duration": 0.65,
        "fly_decelerate": 0.45,
        "transition_duration": 0.3,
    },
    # Launch/showreel: hero zooms, pictures zoom, faster stagger.
    "showcase": {
        "max_shapes": 7,
        "lead_ms": 450,
        "beat_ms": 520,
        "stagger_ms": 100,
        "duration": 0.55,
        "visual_effect": "zoom",
        "hero_mode": "zoom",
        "hero_duration": 0.75,
        "fly_duration": 0.75,
        "fly_decelerate": 0.5,
        "transition_duration": 0.45,
    },
    # Learned from the 500-page animated template deck: denser 8-object budget,
    # 0.5s text fades, 0.75s decelerated side fly-ins for visuals, zoom hero,
    # 150ms stagger. Every effect is a true entrance that ends on layout.
    "commercial": {
        "max_shapes": 8,
        "lead_ms": 450,
        "beat_ms": 560,
        "stagger_ms": 150,
        "duration": 0.5,
        "visual_effect": "fly",
        "hero_mode": "zoom",
        "hero_duration": 0.75,
        "fly_duration": 0.75,
        "fly_decelerate": 0.6,
        "transition_duration": 0.45,
    },
    # Cinematic: learned from real keynote-style decks. Slow, uniform fades,
    # objects on the same horizontal band enter together, no default paths.
    # max_shapes here is a band (animation beat) budget, not a raw shape count.
    "cinematic": {
        "max_shapes": 5,
        "lead_ms": 600,
        "beat_ms": 820,
        "stagger_ms": 250,
        "duration": 0.9,
        "visual_effect": "fade",
        "hero_mode": None,
        "hero_duration": 0.9,
        "fly_duration": 0.9,
        "fly_decelerate": 0.35,
        "transition_duration": 0.6,
        "entrance_effect": "entrance_fade",
        "group_by_band": True,
        "band_tolerance_emu": 600000,
        "first_group_delay_ms": 300,
        "title_duration": 0.8,
        "decelerate": 0.35,
        "morph_duration": 0.9,
    },
}


def _cinematic_effects(
    candidates: list[dict[str, Any]],
    settings: Mapping[str, Any],
    base_delay_ms: int = 0,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Plan at the band level: same-row objects enter together, never split.

    Header bands (Kicker/Title) are always kept. When same-kind content bands
    exceed the beat budget, all content stays static rather than half-animating.
    """
    tol = int(settings.get("band_tolerance_emu", 600000))
    ordered = sorted(
        candidates,
        key=lambda s: (
            int(s.get("y") or 0) // tol,
            int(s.get("x") or 0),
            int(s.get("id") or 0),
        ),
    )
    bands: dict[int, list[dict[str, Any]]] = {}
    for shape in ordered:
        bands.setdefault(int(shape.get("y") or 0) // tol, []).append(shape)
    band_keys = sorted(bands)

    def is_header(shape: Mapping[str, Any]) -> bool:
        return str(shape.get("name") or "").strip() in {"Title", "Kicker"}

    header_set = {
        key for key in band_keys if any(is_header(m) for m in bands[key])
    }
    content_keys = [key for key in band_keys if key not in header_set]

    def name_prefix(shape: Mapping[str, Any]) -> str:
        return re.sub(r"\s*\d+$", "", str(shape.get("name") or "")).strip()

    keep = [key for key in band_keys if key in header_set]
    room = int(settings["max_shapes"]) - len(keep)
    if content_keys:
        prefixes = {
            name_prefix(member)
            for key in content_keys
            for member in bands[key]
        }
        # Uniform kind over budget: keep content fully static (keynote behavior).
        if not (len(content_keys) > room and len(prefixes) == 1):
            keep.extend(content_keys[: max(0, room)])

    effect = settings.get("entrance_effect", "entrance_fade")
    first_delay = int(settings.get("first_group_delay_ms", 300))
    stagger = int(settings["stagger_ms"])
    decel = settings.get("decelerate")
    effects: list[dict[str, Any]] = []
    final: list[dict[str, Any]] = []
    for beat, key in enumerate(keep):
        delay = (
            base_delay_ms
            if beat == 0
            else base_delay_ms + first_delay + (beat - 1) * stagger
        )
        duration = (
            float(settings["title_duration"])
            if key in header_set
            else float(settings["duration"])
        )
        for member in bands[key]:
            row: dict[str, Any] = {
                "shape_id": int(member["id"]),
                "effect": effect,
                "trigger": "with-previous",
                "delay_ms": delay,
                "duration": duration,
            }
            if decel is not None:
                row["decelerate"] = float(decel)
            effects.append(row)
            final.append(member)
    return effects, final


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


def _is_visual_shape(shape: Mapping[str, Any]) -> bool:
    return str(shape.get("type") or "") in {"pic", "graphicFrame"}


def _fly_direction_for(
    shape: Mapping[str, Any], candidates: Sequence[Mapping[str, Any]]
) -> str:
    """Pick the edge an object should fly in from.

    ``direction`` names the ORIGIN edge, not the travel direction. Measured on a
    PowerPoint video export: ``fly left`` starts off the left edge, ``fly right``
    off the right edge, ``fly down`` below the slide. An object on the left
    therefore flies in from the left; a centred visual rises from below.
    """
    bbox = _shape_bbox(shape)
    boxes = [b for b in (_shape_bbox(c) for c in candidates) if b]
    if not bbox or not boxes:
        return "left"
    lo = min(b[0] for b in boxes)
    hi = max(b[0] + b[2] for b in boxes)
    span = max(1, hi - lo)
    center = bbox[0] + bbox[2] / 2
    mid = (lo + hi) / 2
    if center < mid - span * 0.12:
        return "left"
    if center > mid + span * 0.12:
        return "right"
    return "down"


def _entrance_plan(
    chosen: Sequence[Mapping[str, Any]],
    candidates: Sequence[Mapping[str, Any]],
    settings: Mapping[str, Any],
    base_delay_ms: int = 0,
    skip_first: bool = True,
) -> tuple[list[dict[str, Any]], int | None]:
    """Kind-aware, layout-neutral entrance plan for one slide.

    All rows are true entrance effects (fade / zoom / fly): PowerPoint ends each
    of them exactly at the shape's layout position. Motion paths are deliberately
    not used as "landing" partners because preset paths hold at their end offset
    and would silently shift the final layout.
    """
    visual_effect = str(settings.get("visual_effect", "fade"))
    hero_mode = settings.get("hero_mode")
    hero_id: int | None = None
    if len(chosen) >= 2 and (hero_mode or visual_effect != "fade"):
        # When the header beat already claimed the title, every remaining
        # object is content and the largest one is the visual anchor.
        pool = chosen[1:] if skip_first else chosen
        hero = max(
            pool,
            key=lambda shape: int((_shape_bbox(shape) or (0, 0, 0, 0))[2])
            * int((_shape_bbox(shape) or (0, 0, 0, 0))[3]),
        )
        hero_id = int(hero["id"])

    effects: list[dict[str, Any]] = []
    for index, shape in enumerate(chosen):
        shape_id = int(shape["id"])
        delay_ms = base_delay_ms + index * int(settings["stagger_ms"])
        is_hero = shape_id == hero_id
        visual = _is_visual_shape(shape)
        options: dict[str, Any] | None = None
        decelerate: float | None = None
        if is_hero and hero_mode == "zoom":
            effect = "entrance_zoom"
            duration = float(settings.get("hero_duration", 0.75))
            options = {"direction": "in"}
            decelerate = 0.5
        elif visual and visual_effect == "fly":
            effect = "entrance_fly"
            duration = float(settings.get("fly_duration", 0.75))
            options = {"direction": _fly_direction_for(shape, candidates)}
            decelerate = float(settings.get("fly_decelerate", 0.5))
        elif visual and visual_effect == "zoom":
            effect = "entrance_zoom"
            duration = 0.65
            options = {"direction": "in"}
            decelerate = 0.4
        else:
            effect = "entrance_fade"
            if index == 0:
                duration = 0.45
            elif is_hero:
                duration = float(settings.get("hero_duration", 0.7))
            else:
                duration = float(settings["duration"])
        row: dict[str, Any] = {
            "shape_id": shape_id,
            "effect": effect,
            "trigger": "with-previous",
            "delay_ms": delay_ms,
            "duration": duration,
        }
        if options:
            row["effect_options"] = options
        if decelerate is not None:
            row["decelerate"] = decelerate
        effects.append(row)
    return effects, hero_id


def _shape_name_map(slide: Mapping[str, Any]) -> dict[str, Mapping[str, Any]]:
    return {
        str(shape.get("name") or "").strip(): shape
        for shape in slide.get("shapes", [])
        if shape.get("id") is not None
    }


def _numbered_shapes(
    slide: Mapping[str, Any], prefix: str
) -> list[tuple[int, Mapping[str, Any]]]:
    pattern = re.compile(rf"^{re.escape(prefix)} (\d+)$")
    found: list[tuple[int, Mapping[str, Any]]] = []
    for shape in slide.get("shapes", []):
        match = pattern.match(str(shape.get("name") or "").strip())
        if match and shape.get("id") is not None:
            found.append((int(match.group(1)), shape))
    found.sort(key=lambda item: item[0])
    return found


def _timeline_effects(
    slide: Mapping[str, Any]
) -> tuple[list[dict[str, Any]], set[int], str] | None:
    """Line grows left-to-right while nodes, dots and labels land in sequence."""
    by_name = _shape_name_map(slide)
    axis = by_name.get("Decoration Timeline Axis")
    if axis is None:
        return None
    nodes = _numbered_shapes(slide, "Decoration Timeline Node")
    dots = _numbered_shapes(slide, "Decoration Timeline Dot")
    steps = _numbered_shapes(slide, "Timeline Step")
    if not nodes or not steps:
        return None
    count = len(nodes)
    line_duration = max(0.9, 0.45 * (count - 1))
    start_ms = 450
    interval_ms = int(round(line_duration * 1000 / max(1, count - 1)))
    effects: list[dict[str, Any]] = [
        {
            "shape_id": int(axis["id"]),
            "effect": "entrance_wipe",
            "trigger": "with-previous",
            "delay_ms": start_ms,
            "duration": round(line_duration, 3),
            "effect_options": {"direction": "left"},
        }
    ]
    used: set[int] = {int(axis["id"])}
    for index, (_, node) in enumerate(nodes):
        delay = start_ms + index * interval_ms
        effects.append(
            {
                "shape_id": int(node["id"]),
                "effect": "entrance_zoom",
                "trigger": "with-previous",
                "delay_ms": delay,
                "duration": 0.45,
                "effect_options": {"direction": "in"},
                "decelerate": 0.4,
            }
        )
        used.add(int(node["id"]))
        if index < len(dots):
            dot = dots[index][1]
            effects.append(
                {
                    "shape_id": int(dot["id"]),
                    "effect": "entrance_fade",
                    "trigger": "with-previous",
                    "delay_ms": delay,
                    "duration": 0.3,
                }
            )
            used.add(int(dot["id"]))
        if index < len(steps):
            step = steps[index][1]
            effects.append(
                {
                    "shape_id": int(step["id"]),
                    "effect": "entrance_rise_up",
                    "trigger": "with-previous",
                    "delay_ms": delay + 130,
                    "duration": 0.65,
                    "decelerate": 0.35,
                }
            )
            used.add(int(step["id"]))
    return effects, used, "semantic-timeline"


def _hero_media_effects(
    slide: Mapping[str, Any]
) -> tuple[list[dict[str, Any]], set[int], str] | None:
    by_name = _shape_name_map(slide)
    hero = by_name.get("Media Hero")
    if hero is None:
        return None
    effects: list[dict[str, Any]] = [
        {
            "shape_id": int(hero["id"]),
            # A full-bleed picture must not zoom in from a tiny centred copy:
            # that leaves the slide almost empty for the first second. Fade the
            # whole frame in and let the overlay land with it.
            "effect": "entrance_fade",
            "trigger": "with-previous",
            "delay_ms": 0,
            "duration": 0.8,
        }
    ]
    used: set[int] = {int(hero["id"])}
    overlay = by_name.get("Media Hero Overlay")
    if overlay is not None:
        effects.append(
            {
                "shape_id": int(overlay["id"]),
                "effect": "entrance_fade",
                "trigger": "with-previous",
                "delay_ms": 0,
                "duration": 0.6,
            }
        )
        used.add(int(overlay["id"]))
    caption = by_name.get("Media Caption")
    if caption is not None:
        effects.append(
            {
                "shape_id": int(caption["id"]),
                "effect": "entrance_fade",
                "trigger": "with-previous",
                "delay_ms": 200,
                "duration": 0.4,
            }
        )
        used.add(int(caption["id"]))
    return effects, used, "semantic-hero"


def _gallery_effects(
    slide: Mapping[str, Any]
) -> tuple[list[dict[str, Any]], set[int], str] | None:
    media = _numbered_shapes(slide, "Media")
    if len(media) < 2:
        return None
    by_name = _shape_name_map(slide)
    effects: list[dict[str, Any]] = []
    used: set[int] = set()
    for index, (number, shape) in enumerate(media):
        delay = 300 + index * 150
        effects.append(
            {
                "shape_id": int(shape["id"]),
                "effect": "entrance_zoom",
                "trigger": "with-previous",
                "delay_ms": delay,
                "duration": 0.65,
                "effect_options": {"direction": "in"},
                "decelerate": 0.4,
            }
        )
        used.add(int(shape["id"]))
        caption = by_name.get(f"Media Caption {number}")
        if caption is not None:
            effects.append(
                {
                    "shape_id": int(caption["id"]),
                    "effect": "entrance_fade",
                    "trigger": "with-previous",
                    "delay_ms": delay + 120,
                    "duration": 0.4,
                }
            )
            used.add(int(caption["id"]))
    return effects, used, "semantic-gallery"


def _split_media_effects(
    slide: Mapping[str, Any],
    settings: Mapping[str, Any] | None = None,
) -> tuple[list[dict[str, Any]], set[int], str] | None:
    settings = settings or {}
    by_name = _shape_name_map(slide)
    media = by_name.get("Media Split")
    if media is None:
        return None
    bbox = _shape_bbox(media)
    direction = "left"
    if bbox:
        center = bbox[0] + bbox[2] / 2
        # The picture enters from its own side of the page.
        direction = "right" if center > 6_096_000 else "left"
    effects: list[dict[str, Any]] = [
        {
            "shape_id": int(media["id"]),
            "effect": "entrance_fly",
            "trigger": "with-previous",
            "delay_ms": 300,
            "duration": 0.75,
            "effect_options": {"direction": direction},
            "decelerate": 0.5,
        }
    ]
    used: set[int] = {int(media["id"])}
    caption = by_name.get("Media Caption")
    if caption is not None:
        effects.append(
            {
                "shape_id": int(caption["id"]),
                "effect": "entrance_fade",
                "trigger": "with-previous",
                "delay_ms": 450,
                "duration": 0.4,
            }
        )
        used.add(int(caption["id"]))
    points = _numbered_shapes(slide, "Point")
    if len(points) >= 2:
        # The picture states the context; the points then land one per beat.
        item_effects, item_used = _item_beat_rows(
            points,
            dict(_numbered_shapes(slide, "Decoration Point Rule")),
            lead=int(settings.get("lead_ms", DEFAULT_LEAD_MS)) + 200,
            beat=int(settings.get("beat_ms", DEFAULT_BEAT_MS)),
            effect="entrance_rise_up",
            duration=0.55,
        )
        effects.extend(item_effects)
        used |= item_used
    return effects, used, "semantic-image"


DEFAULT_LEAD_MS = 500
DEFAULT_BEAT_MS = 600

# The header always lands first, as one beat. A page whose title arrives after
# its content reads as assembled, not presented. The section divider belongs to
# that beat: the number states where we are, the rule draws the boundary.
_HEADER_BEAT = (
    ("Section Number", 0, 0.45, "entrance_fade", None),
    ("Decoration Section Divider", 120, 0.5, "entrance_wipe", {"direction": "up"}),
    ("Kicker", 0, 0.35, "entrance_fade", None),
    ("Title", 60, 0.45, "entrance_fade", None),
    ("Subtitle", 180, 0.45, "entrance_fade", None),
    ("Meta", 260, 0.4, "entrance_fade", None),
)


def _header_effects(
    slide: Mapping[str, Any]
) -> tuple[list[dict[str, Any]], set[int]]:
    by_name = _shape_name_map(slide)
    effects: list[dict[str, Any]] = []
    used: set[int] = set()
    for name, delay_ms, duration, effect, options in _HEADER_BEAT:
        shape = by_name.get(name)
        if shape is None:
            continue
        row: dict[str, Any] = {
            "shape_id": int(shape["id"]),
            "effect": effect,
            "trigger": "with-previous",
            "delay_ms": delay_ms,
            "duration": duration,
        }
        if options:
            row["effect_options"] = dict(options)
        effects.append(row)
        used.add(int(shape["id"]))
    return effects, used


def _item_beat_rows(
    items: Sequence[tuple[int, Mapping[str, Any]]],
    rules: Mapping[int, Mapping[str, Any]],
    *,
    lead: int,
    beat: int,
    effect: str,
    duration: float,
) -> tuple[list[dict[str, Any]], set[int]]:
    """One beat per parallel item, and every part of an item inside that beat.

    Peers share one effect, one duration and an equal gap: the rhythm itself
    says "these are the same level". Splitting an item across beats would say
    the opposite, so its rule and its text always land together.
    """
    effects: list[dict[str, Any]] = []
    used: set[int] = set()
    for index, (number, shape) in enumerate(items):
        delay = lead + index * beat
        rule = rules.get(number)
        if rule is not None:
            effects.append(
                {
                    "shape_id": int(rule["id"]),
                    "effect": "entrance_wipe",
                    "trigger": "with-previous",
                    "delay_ms": delay,
                    "duration": 0.4,
                    "effect_options": {"direction": "left"},
                }
            )
            used.add(int(rule["id"]))
        row: dict[str, Any] = {
            "shape_id": int(shape["id"]),
            "effect": effect,
            "trigger": "with-previous",
            "delay_ms": delay + 60,
            "duration": duration,
            "decelerate": 0.35,
        }
        if effect == "entrance_zoom":
            row["effect_options"] = {"direction": "in"}
        effects.append(row)
        used.add(int(shape["id"]))
    return effects, used


# (item prefix, rule prefix, effect, duration). The effect follows what the
# item IS, not what the profile feels like: list entries rise into place, a
# metric's number lands with weight.
_PARALLEL_ITEM_KINDS = (
    ("Agenda Item", "Decoration Agenda Rule", "entrance_rise_up", 0.55),
    ("Point", "Decoration Point Rule", "entrance_rise_up", 0.55),
    ("Card", "Decoration Card Rule", "entrance_rise_up", 0.55),
    ("Metric", "Decoration Metric Rule", "entrance_zoom", 0.55),
)


def _parallel_item_effects(
    slide: Mapping[str, Any],
    settings: Mapping[str, Any],
) -> tuple[list[dict[str, Any]], set[int], str] | None:
    """Parallel items land one per beat; a takeaway closes the page."""
    lead = int(settings.get("lead_ms", DEFAULT_LEAD_MS))
    beat = int(settings.get("beat_ms", DEFAULT_BEAT_MS))
    for item_prefix, rule_prefix, effect, duration in _PARALLEL_ITEM_KINDS:
        items = _numbered_shapes(slide, item_prefix)
        if len(items) < 2:
            continue
        effects, used = _item_beat_rows(
            items,
            dict(_numbered_shapes(slide, rule_prefix)),
            lead=lead,
            beat=beat,
            effect=effect,
            duration=duration,
        )
        by_name = _shape_name_map(slide)
        takeaway = by_name.get("Takeaway")
        if takeaway is not None:
            # A conclusion never shares a beat with the evidence it follows.
            tail = lead + len(items) * beat
            takeaway_rule = by_name.get("Decoration Takeaway Rule")
            if takeaway_rule is not None:
                effects.append(
                    {
                        "shape_id": int(takeaway_rule["id"]),
                        "effect": "entrance_wipe",
                        "trigger": "with-previous",
                        "delay_ms": tail,
                        "duration": 0.5,
                        "effect_options": {"direction": "left"},
                    }
                )
                used.add(int(takeaway_rule["id"]))
            effects.append(
                {
                    "shape_id": int(takeaway["id"]),
                    "effect": "entrance_rise_up",
                    "trigger": "with-previous",
                    "delay_ms": tail + 80,
                    "duration": 0.6,
                    "decelerate": 0.35,
                }
            )
            used.add(int(takeaway["id"]))
        return effects, used, "semantic-parallel"
    return None


def _column_effects(
    slide: Mapping[str, Any],
    settings: Mapping[str, Any],
) -> tuple[list[dict[str, Any]], set[int], str] | None:
    """Two columns: each side unfolds from its own edge, then the contrast lands.

    A comparison is a three-beat sentence — side A, side B, "versus". Fading
    both columns in together states nothing, and putting the VS first states
    the conclusion before its evidence.
    """
    by_name = _shape_name_map(slide)
    left = by_name.get("Column 1")
    right = by_name.get("Column 2")
    if left is None or right is None:
        return None
    divider = by_name.get("Decoration Comparison Divider")
    vs = by_name.get("Decoration VS Label")
    comparison = divider is not None or vs is not None
    lead = int(settings.get("lead_ms", DEFAULT_LEAD_MS))
    beat = int(settings.get("beat_ms", DEFAULT_BEAT_MS))
    effects: list[dict[str, Any]] = []
    used: set[int] = set()
    for index, (side, shape, origin) in enumerate(
        ((1, left, "left"), (2, right, "right"))
    ):
        delay = lead + index * beat
        rule = by_name.get(f"Decoration Column Rule {side}")
        if rule is not None:
            effects.append(
                {
                    "shape_id": int(rule["id"]),
                    "effect": "entrance_wipe",
                    "trigger": "with-previous",
                    "delay_ms": delay,
                    "duration": 0.4,
                    "effect_options": {"direction": origin},
                }
            )
            used.add(int(rule["id"]))
        effects.append(
            {
                "shape_id": int(shape["id"]),
                "effect": "entrance_wipe",
                "trigger": "with-previous",
                "delay_ms": delay + 60,
                "duration": 0.6,
                "effect_options": {"direction": origin},
            }
        )
        used.add(int(shape["id"]))
    if not comparison:
        return effects, used, "semantic-columns"
    tail = lead + 2 * beat
    if divider is not None:
        effects.append(
            {
                "shape_id": int(divider["id"]),
                "effect": "entrance_wipe",
                "trigger": "with-previous",
                "delay_ms": tail,
                "duration": 0.5,
                "effect_options": {"direction": "up"},
            }
        )
        used.add(int(divider["id"]))
    if vs is not None:
        effects.append(
            {
                "shape_id": int(vs["id"]),
                "effect": "entrance_zoom",
                "trigger": "with-previous",
                "delay_ms": tail + 120,
                "duration": 0.45,
                "effect_options": {"direction": "in"},
                "decelerate": 0.4,
            }
        )
        used.add(int(vs["id"]))
    return effects, used, "semantic-comparison"


_THEME_GROUP_RE = re.compile(r"^Theme (\d+) ")


def _theme_gallery_effects(
    slide: Mapping[str, Any],
    settings: Mapping[str, Any],
) -> tuple[list[dict[str, Any]], set[int], str] | None:
    """Each theme card is one unit and one beat; its parts never split."""
    groups: dict[int, list[Mapping[str, Any]]] = {}
    for shape in slide.get("shapes", []):
        match = _THEME_GROUP_RE.match(str(shape.get("name") or "").strip())
        if match and shape.get("id") is not None:
            groups.setdefault(int(match.group(1)), []).append(shape)
    if len(groups) < 2:
        return None
    lead = int(settings.get("lead_ms", DEFAULT_LEAD_MS))
    beat = int(settings.get("beat_ms", DEFAULT_BEAT_MS))
    effects: list[dict[str, Any]] = []
    used: set[int] = set()
    for index, number in enumerate(sorted(groups)):
        delay = lead + index * beat
        members = sorted(
            groups[number],
            key=lambda shape: (
                int(shape.get("y") or 0),
                int(shape.get("x") or 0),
                int(shape["id"]),
            ),
        )
        for shape in members:
            effects.append(
                {
                    "shape_id": int(shape["id"]),
                    "effect": "entrance_rise_up",
                    "trigger": "with-previous",
                    "delay_ms": delay,
                    "duration": 0.55,
                    "decelerate": 0.35,
                }
            )
            used.add(int(shape["id"]))
    return effects, used, "semantic-theme-gallery"


def _semantic_effects(
    slide: Mapping[str, Any],
    settings: Mapping[str, Any] | None = None,
) -> tuple[list[dict[str, Any]], set[int], str] | None:
    settings = settings or {}
    for planner in (
        _timeline_effects,
        _hero_media_effects,
        _gallery_effects,
    ):
        result = planner(slide)
        if result is not None:
            return result
    for planner in (
        _split_media_effects,
        _column_effects,
        _parallel_item_effects,
        _theme_gallery_effects,
    ):
        result = planner(slide, settings)
        if result is not None:
            return result
    return None


BEAT_GAP_MS = 300

_HEADER_NAMES = {
    "Section Number",
    "Decoration Section Divider",
    "Kicker",
    "Title",
    "Subtitle",
    "Meta",
}
_CONCLUSION_NAMES = {
    "Takeaway",
    "Decoration Takeaway Rule",
    "Decoration VS Label",
}
_PEER_NAME_RE = re.compile(r"^(.*?) (\d+)$")
_SEMANTIC_NAME_RE = re.compile(
    r"^(?:Title|Kicker|Subtitle|Meta|Section Number|Takeaway|"
    r"Decoration\b.*|Agenda Item \d+|Point \d+|Card \d+|Metric \d+|"
    r"Column \d+|Timeline Step \d+|Media\b.*|Theme \d+\b.*)$"
)


def _row_delay(row: Mapping[str, Any]) -> int:
    try:
        return max(0, int(row.get("delay_ms") or 0))
    except (TypeError, ValueError):
        return 0


def _row_effect(row: Mapping[str, Any]) -> str:
    return str(row.get("effect") or "")


def split_beats(
    rows: Sequence[Mapping[str, Any]], gap_ms: int = BEAT_GAP_MS
) -> list[list[dict[str, Any]]]:
    """Group rows into semantic beats the way PowerPoint groups them.

    An ``on-click`` row starts a new beat (one presenter click), and so does an
    ``after-previous`` row. In an automatic timeline every row is
    ``with-previous``, so rows that start within ``gap_ms`` of the previous row
    share a beat: a rule and its text are one meaning unit, while the next item
    is a full ``beat_ms`` away.
    """
    items = [dict(row) for row in rows]
    if any(
        str(row.get("trigger") or "") in {"on-click", "after-previous"}
        for row in items
    ):
        beats: list[list[dict[str, Any]]] = []
        for row in items:
            trigger = str(row.get("trigger") or "")
            if not beats or trigger in {"on-click", "after-previous"}:
                beats.append([row])
            else:
                beats[-1].append(row)
        return beats
    ordered = sorted(items, key=_row_delay)
    beats: list[list[dict[str, Any]]] = []
    for row in ordered:
        if not beats or _row_delay(row) - _row_delay(beats[-1][-1]) > gap_ms:
            beats.append([row])
        else:
            beats[-1].append(row)
    return beats


def to_click_beats(
    rows: Sequence[Mapping[str, Any]], gap_ms: int = BEAT_GAP_MS
) -> tuple[list[dict[str, Any]], int]:
    """Rewrite rows so that one beat becomes one presenter click.

    The first row of each beat becomes ``on-click`` with ``delay_ms: 0`` and its
    siblings stay ``with-previous`` with delays relative to that click, which is
    exactly how ``_build_mixed_main_steps`` groups rows.
    """
    beats = split_beats(rows, gap_ms)
    rewritten: list[dict[str, Any]] = []
    for beat in beats:
        start = _row_delay(beat[0])
        for index, row in enumerate(beat):
            new_row = dict(row)
            new_row["delay_ms"] = _row_delay(row) - start
            new_row["trigger"] = "on-click" if index == 0 else "with-previous"
            rewritten.append(new_row)
    return rewritten, len(beats)


def split_sentences(text: str) -> list[str]:
    """Split speaker notes into sentences (one sentence = one beat of speech)."""
    parts = re.split(r"[。！？!?；;\n]+", str(text or ""))
    return [part.strip() for part in parts if part.strip()]


def _resolve_row_shape(
    row: Mapping[str, Any],
    by_id: Mapping[int, Mapping[str, Any]],
    by_name: Mapping[str, Mapping[str, Any]],
) -> Mapping[str, Any] | None:
    if "shape_id" in row:
        try:
            return by_id.get(int(row["shape_id"]))
        except (TypeError, ValueError):
            return None
    return by_name.get(str(row.get("shape") or "").strip())


def lint_slide_rows(
    slide: Mapping[str, Any],
    rows: Sequence[Mapping[str, Any]],
    *,
    slide_size: Mapping[str, Any] | None = None,
) -> list[dict[str, Any]]:
    """Check one slide's rows against the semantic-motion rules."""
    findings: list[dict[str, Any]] = []
    shapes = slide.get("shapes", [])
    by_id = {int(item["id"]): item for item in shapes if item.get("id") is not None}
    by_name = {str(item.get("name") or "").strip(): item for item in shapes}
    resolved: list[tuple[Mapping[str, Any], Mapping[str, Any] | None, str]] = []
    for row in rows:
        shape = _resolve_row_shape(row, by_id, by_name)
        name = str((shape or {}).get("name") or row.get("shape") or "?")
        resolved.append((row, shape, name))

    def add(rule: str, severity: str, detail: str, shape_name: str = "") -> None:
        findings.append(
            {
                "rule": rule,
                "severity": severity,
                "shape": shape_name,
                "detail": detail,
            }
        )

    for row, _shape, name in resolved:
        if _row_effect(row).startswith("path_"):
            add(
                "path-as-entrance",
                "warn",
                "path_* 播完会停在偏移终点，不能当入场落位",
                name,
            )

    emphasis = [item for item in resolved if _row_effect(item[0]).startswith("emphasis_")]
    if len(emphasis) > 2:
        add("emphasis-overuse", "warn", f"{len(emphasis)} 行强调；强调只应落在焦点对象上")
    entrance_ids = {
        int(shape["id"])
        for row, shape, _name in resolved
        if shape is not None and _row_effect(row).startswith("entrance_")
    }
    for _row, shape, name in emphasis:
        if shape is not None and int(shape["id"]) in entrance_ids:
            add(
                "emphasis-on-entrance",
                "warn",
                "同一对象既入场又叠强调，动画窗格会出现同名重复行",
                name,
            )

    # Beats are grouped exactly like the writer groups them, and every row keeps
    # its own identity: a shape can carry both an entrance and an emphasis row.
    auto_mode = not any(
        str(row.get("trigger") or "") in {"on-click", "after-previous"}
        for row in rows
    )
    if auto_mode:
        ordered_items = sorted(resolved, key=lambda item: _row_delay(item[0]))
        beat_items: list[list[tuple[Mapping[str, Any], Any, str]]] = []
        for item in ordered_items:
            if (
                not beat_items
                or _row_delay(item[0]) - _row_delay(beat_items[-1][-1][0])
                > BEAT_GAP_MS
            ):
                beat_items.append([item])
            else:
                beat_items[-1].append(item)
    else:
        beat_items = []
        for item in resolved:
            trigger = str(item[0].get("trigger") or "")
            if not beat_items or trigger in {"on-click", "after-previous"}:
                beat_items.append([item])
            else:
                beat_items[-1].append(item)
    row_beat = {
        id(row): index
        for index, beat in enumerate(beat_items)
        for row, _shape, _name in beat
    }
    header_beats = [
        row_beat[id(row)] for row, _shape, name in resolved if name in _HEADER_NAMES
    ]
    content_beats = len(beat_items) - (
        1 if header_beats and min(header_beats) == 0 else 0
    )
    if content_beats > 5:
        add(
            "beat-count",
            "warn",
            f"{content_beats} 个内容拍（不含页眉）；超过 5 拍应拆页，"
            "或用 with-previous（与上一动画同时）/ after-previous（在上一动画后）自动按序播放",
        )
    main_clicks = sum(
        1 for row in rows
        if str(row.get("trigger") or "") == "on-click"
        and "trigger_shape" not in row
        and "trigger_shape_id" not in row
    )
    if main_clicks > 2:
        add(
            "click-budget",
            "info",
            f"主序列需点击 {main_clicks} 次；默认每页 ≤ 2 次点击，"
            "其余动画应用 with-previous（与上一动画同时）/ after-previous（在上一动画后）按序自动播放",
        )

    generic_effects = {
        _row_effect(row)
        for row, _shape, _name in resolved
        if _row_effect(row).startswith("entrance_")
        and not _SEMANTIC_NAME_RE.match(_name)
    }
    if len(generic_effects) > 2:
        add(
            "mixed-effects",
            "warn",
            f"通用规则对象混用 {len(generic_effects)} 种入场效果："
            + ", ".join(sorted(generic_effects))
            + "；语义版式的对象各有用法，不计入",
        )

    groups: dict[str, list[tuple[int, Mapping[str, Any], str, float]]] = {}
    for row, _shape, name in resolved:
        if re.match(r"^Theme \d+ .+", name):
            # Parts of one theme card are one unit, not peers.
            continue
        if not _row_effect(row).startswith("entrance_"):
            # Emphasis and path rows are checked by their own rules.
            continue
        match = _PEER_NAME_RE.match(name)
        if not match:
            continue
        prefix = match.group(1)
        number = int(match.group(2))
        try:
            duration = float(row.get("duration") or 0)
        except (TypeError, ValueError):
            duration = 0.0
        groups.setdefault(prefix, []).append(
            (number, row, _row_effect(row), duration)
        )
    for prefix, members in groups.items():
        if len(members) < 2:
            continue
        members.sort(key=lambda member: member[0])
        effects = {member[2] for member in members}
        durations = {round(member[3], 3) for member in members}
        if len(effects) > 1:
            add(
                "peer-effect-mismatch",
                "warn",
                f"{prefix} N 的效果不一致：" + ", ".join(sorted(effects)),
                f"{prefix} N",
            )
        if len(durations) > 1:
            add(
                "peer-duration-mismatch",
                "warn",
                f"{prefix} N 的时长不一致：{sorted(durations)}",
                f"{prefix} N",
            )
        # Automatic offsets share a clock. Padding them with a large synthetic
        # beat index masked uneven gaps (e.g. 500 ms followed by 1100 ms).
        # Independent clicks have no comparable wall-clock time.
        if not auto_mode and len({row_beat[id(m[1])] for m in members}) > 1:
            continue
        starts = [_row_delay(member[1]) for member in members]
        gaps = [b - a for a, b in zip(starts, starts[1:])]
        if gaps and min(gaps) < 0:
            add(
                "peer-order", "warn",
                f"{prefix} N 的播放顺序与编号相反，起点为 {starts}ms",
                f"{prefix} N",
            )
        elif gaps and min(gaps) < 60:
            add(
                "peer-simultaneous",
                "warn",
                f"{prefix} N 的同级对象几乎同时出现（最小间隔 {min(gaps)}ms）",
                f"{prefix} N",
            )
        elif gaps and max(gaps) - min(gaps) > max(60, 0.15 * max(gaps)):
            add(
                "peer-gap-mismatch",
                "warn",
                f"{prefix} N 的间隔不等：{gaps}",
                f"{prefix} N",
            )

    width = int((slide_size or {}).get("cx") or 0)
    for row, shape, name in resolved:
        options = row.get("effect_options") or {}
        direction = str(options.get("direction") or "")
        bbox = _shape_bbox(shape) if shape is not None else None
        if not direction or not bbox:
            continue
        x, _y, cx, cy = bbox
        effect = _row_effect(row)
        if effect == "entrance_wipe":
            if cy > cx * 1.5 and direction in {"left", "right"}:
                add(
                    "direction-mismatch",
                    "warn",
                    f"竖向对象用 {direction} 擦除；应使用 up/down",
                    name,
                )
            elif cx > cy * 1.5 and direction in {"up", "down"}:
                add(
                    "direction-mismatch",
                    "warn",
                    f"横向对象用 {direction} 擦除；应使用 left/right",
                    name,
                )
        elif effect == "entrance_fly" and width:
            center = x + cx / 2
            if direction == "right" and center < width * 0.35:
                add(
                    "direction-mismatch",
                    "warn",
                    "左侧对象从右边缘飞入会横穿整页",
                    name,
                )
            elif direction == "left" and center > width * 0.65:
                add(
                    "direction-mismatch",
                    "warn",
                    "右侧对象从左边缘飞入会横穿整页",
                    name,
                )

    header_rows = [row for row, _shape, name in resolved if name in _HEADER_NAMES]
    if header_rows:
        first_header_beat = min(row_beat[id(row)] for row in header_rows)
        first_header_delay = min(_row_delay(row) for row in header_rows)
        for row, _shape, name in resolved:
            if name in _HEADER_NAMES:
                continue
            earlier_beat = row_beat[id(row)] < first_header_beat
            earlier_delay = auto_mode and _row_delay(row) < first_header_delay
            if earlier_beat or earlier_delay:
                add(
                    "header-not-first",
                    "warn",
                    f"内容（{_row_delay(row)}ms）早于页眉（{first_header_delay}ms）",
                    name,
                )

    conclusion_rows = [
        row for row, _shape, name in resolved if name in _CONCLUSION_NAMES
    ]
    if conclusion_rows:
        last_conclusion_beat = max(row_beat[id(row)] for row in conclusion_rows)
        other_rows = [row for row, _shape, name in resolved if name not in _CONCLUSION_NAMES]
        if len(beat_items) > 1 and last_conclusion_beat < len(beat_items) - 1:
            add(
                "conclusion-not-last",
                "warn",
                f"结论/VS 落在第 {last_conclusion_beat + 1} 拍，早于它所依据的证据",
                "Takeaway/VS",
            )
        elif (
            auto_mode
            and other_rows
            and min(_row_delay(row) for row in conclusion_rows)
            < max(_row_delay(row) for row in other_rows)
        ):
            add(
                "conclusion-not-last",
                "warn",
                "结论/VS 的延迟早于它所依据的证据",
                "Takeaway/VS",
            )

    sentences = split_sentences(slide.get("notes") or "")
    if sentences and len(sentences) != len(beat_items):
        add(
            "notes-beat-mismatch",
            "info",
            f"讲稿 {len(sentences)} 句，动画 {len(beat_items)} 拍",
        )
    return findings


def lint_motion_spec(
    path: Path,
    spec: Mapping[str, Any],
    slide_numbers: list[int] | None = None,
) -> dict[str, Any]:
    """Lint a motion spec against the deck it targets."""
    if not isinstance(spec, Mapping):
        raise MotionError("motion spec must be an object")
    inspected = inspect_deck(path, slide_numbers)
    slide_size = inspected.get("slide_size")
    by_number = {int(item["slide"]): item for item in inspected["slides"]}
    findings: list[dict[str, Any]] = []
    checked = 0
    for entry in spec.get("slides", []) or []:
        if not isinstance(entry, Mapping):
            continue
        try:
            number = int(entry.get("slide"))
        except (TypeError, ValueError):
            continue
        rows = entry.get("effects") or []
        if not rows:
            continue
        slide_data = by_number.get(number)
        if slide_data is None:
            continue
        checked += 1
        # Inherit the same slide and deck defaults as apply_motion_spec.
        defaults = spec.get("defaults", {})
        effective = []
        for row in rows:
            trigger = entry.get("trigger", defaults.get("trigger", "with-previous"))
            if "trigger_shape" in row or "trigger_shape_id" in row:
                trigger = "on-click"
            effective.append({
                "trigger": trigger,
                "duration": entry.get("duration", defaults.get("duration", 0.6)),
                **row,
            })
        for finding in lint_slide_rows(slide_data, effective, slide_size=slide_size):
            findings.append({"slide": number, **finding})
    warn_count = sum(1 for item in findings if item["severity"] == "warn")
    return {
        "path": str(Path(path).resolve()),
        "slides_checked": checked,
        "ok": warn_count == 0,
        "warn_count": warn_count,
        "info_count": len(findings) - warn_count,
        "findings": findings,
    }


def auto_plan_spec(
    path: Path,
    slide_numbers: list[int] | None = None,
    *,
    profile: str = "business",
    transition: str = "fade",
    replace_existing: bool = False,
    beats: str = "auto",
) -> tuple[dict[str, Any], dict[str, Any]]:
    """Create a conservative, editable motion spec from a static deck."""
    if profile not in AUTO_PROFILES:
        raise MotionError(
            f"unknown auto-plan profile {profile!r}; "
            f"choose from {', '.join(AUTO_PROFILES)}"
        )
    if transition not in {"fade", "preserve", "morph"}:
        raise MotionError(
            "auto-plan transition must be 'fade', 'preserve', or 'morph'"
        )
    if beats not in {"auto", "click"}:
        raise MotionError("auto-plan beats must be 'auto' or 'click'")
    settings = AUTO_PROFILES[profile]
    if slide_numbers is None:
        slide_numbers = list(range(1, deck_slide_count(path) + 1))
    inspected_deck = inspect_deck(path, slide_numbers)
    inspected = inspected_deck["slides"]
    slide_size = inspected_deck.get("slide_size")

    # Persistent roles that may flow across slides via Morph pairs.
    morph_roles = ("Title", "Kicker")
    morph_duration = float(settings.get("morph_duration", 0.9))

    def _name_index(slide_data: Mapping[str, Any]) -> dict[str, int]:
        index: dict[str, int] = {}
        for shape in slide_data.get("shapes", []):
            name = str(shape.get("name") or "").strip()
            if name and shape.get("id") is not None:
                index[name] = int(shape["id"])
        return index

    name_index = {int(s["slide"]): _name_index(s) for s in inspected}
    slides: list[dict[str, Any]] = []
    summary_slides: list[dict[str, Any]] = []
    lint_findings: list[dict[str, Any]] = []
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
        if transition in {"fade", "morph"}:
            slide_entry["transition"] = (
                {"effect": "morph", "duration": morph_duration}
                if transition == "morph"
                else {
                    "effect": "fade",
                    "duration": settings["transition_duration"],
                }
            )
        if has_existing and not replace_existing:
            preserved_existing.append(slide_number)
            if transition in {"fade", "morph"}:
                slides.append(slide_entry)
            summary_slides.append(
                {
                    "slide": slide_number,
                    "mode": "preserve-existing",
                    "effects": 0,
                }
            )
            continue

        header_effects, header_ids = _header_effects(slide)
        # Content beats wait for the header to land; the tail of the last
        # header element may still be fading, but no beat may start before it.
        plan_settings = dict(settings)
        if header_effects:
            header_end = max(
                int(row["delay_ms"]) + int(round(float(row["duration"]) * 1000))
                for row in header_effects
            )
            plan_settings["lead_ms"] = max(
                int(settings.get("lead_ms", DEFAULT_LEAD_MS)), header_end - 150
            )

        semantic = _semantic_effects(slide, plan_settings)
        semantic_effects: list[dict[str, Any]] = []
        semantic_ids: set[int] = set()
        semantic_mode: str | None = None
        if semantic is not None:
            semantic_effects, semantic_ids, semantic_mode = semantic

        candidates = [
            shape
            for shape in slide.get("shapes", [])
            if _auto_candidate(shape)
            and int(shape.get("id") or 0) not in semantic_ids
            and int(shape.get("id") or 0) not in header_ids
        ]
        if not candidates and not semantic_effects and not header_effects:
            if transition in {"fade", "morph"}:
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

        chosen: list[Mapping[str, Any]] = []
        generic_effects: list[dict[str, Any]] = []
        hero_id: int | None = None
        # Anything the semantic planners did not claim waits for them: a caption
        # or conclusion that lands before its evidence reads as a mistake.
        base_delay_ms = 0
        if header_effects:
            base_delay_ms = max(int(row["delay_ms"]) for row in header_effects) + 200
        if semantic_effects:
            base_delay_ms = max(
                base_delay_ms,
                max(int(row.get("delay_ms") or 0) for row in semantic_effects)
                + int(settings.get("beat_ms", DEFAULT_BEAT_MS)),
            )
        if candidates:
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
            if settings.get("group_by_band"):
                generic_effects, chosen = _cinematic_effects(
                    candidates, settings, base_delay_ms
                )
            else:
                generic_effects, hero_id = _entrance_plan(
                    chosen,
                    candidates,
                    settings,
                    base_delay_ms,
                    skip_first=not header_effects,
                )
        effects = header_effects + generic_effects + semantic_effects
        # Morph: pair same-role objects on the previous slide, rename both to
        # !!key, and let the transition carry them instead of an entrance row.
        paired_ids: set[int] = set()
        if transition == "morph" and slide_number > 1:
            prev_map = name_index.get(slide_number - 1, {})
            cur_map = name_index.get(slide_number, {})
            pairs: list[dict[str, Any]] = []
            for role in morph_roles:
                if role in prev_map and role in cur_map:
                    pairs.append(
                        {
                            "key": role.lower(),
                            "from_shape_id": prev_map[role],
                            "to_shape_id": cur_map[role],
                        }
                    )
                    paired_ids.add(cur_map[role])
            if pairs:
                slide_entry["morph_pairs"] = pairs
                effects = [
                    row for row in effects if row.get("shape_id") not in paired_ids
                ]

        slide_entry["effects"] = effects
        slides.append(slide_entry)
        effects_total += len(effects)
        if beats == "click":
            effects, beat_count = to_click_beats(effects)
            slide_entry["effects"] = effects
        else:
            beat_count = len(split_beats(effects))
        lint_findings.extend(
            {"slide": slide_number, **finding}
            for finding in lint_slide_rows(slide, effects, slide_size=slide_size)
        )
        summary_slides.append(
            {
                "slide": slide_number,
                "mode": semantic_mode or "auto",
                "effects": len(effects),
                "beats": beat_count,
                "shapes": sorted(header_ids)
                + [int(shape["id"]) for shape in chosen]
                + sorted(semantic_ids),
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
        "beats_mode": beats,
        "slides_considered": len(inspected),
        "slides_planned": len(slides),
        "effects_planned": effects_total,
        "preserved_existing_slides": preserved_existing,
        "skipped_media_slides": skipped_media,
        "slides": summary_slides,
        "lint": {
            "warn_count": sum(
                1 for item in lint_findings if item["severity"] == "warn"
            ),
            "info_count": sum(
                1 for item in lint_findings if item["severity"] == "info"
            ),
            "findings": lint_findings,
        },
    }
    return spec, summary


def _run_deck_command(args: argparse.Namespace) -> int:
    try:
        import pptx_decks as decks
        import original_decks as original
        import reference_deck as reference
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
        if args.command == "imitate":
            if args.imitate_command == "rebuild":
                import image_deck as image_deck

                report = image_deck.rebuild_image_deck(
                    args.pptx, args.output,
                    mode=args.mode,
                    regions_path=args.regions,
                    slides=args.slides,
                    ocr_lang=args.ocr_lang,
                    inpaint=args.inpaint,
                    assets_dir=args.assets_dir,
                )
                image_deck._write_report(report, args.report)
                if args.as_json:
                    print(json.dumps(report, ensure_ascii=False, indent=2))
                else:
                    print(image_deck.format_rebuild_report(report), end="")
                return 0
            if args.imitate_command == "analyze":
                report = reference.analyze_reference(args.pptx)
                if args.out:
                    args.out.parent.mkdir(parents=True, exist_ok=True)
                    args.out.write_text(
                        json.dumps(report, ensure_ascii=False, indent=2) + "\n",
                        encoding="utf-8",
                    )
                if args.report:
                    args.report.parent.mkdir(parents=True, exist_ok=True)
                    args.report.write_text(reference.format_report(report), encoding="utf-8")
                if args.as_json:
                    print(json.dumps(report, ensure_ascii=False, indent=2))
                else:
                    print(reference.format_report(report), end="")
                return 0
            if args.imitate_command == "backup":
                result = reference.backup_source(args.pptx, args.backup_dir)
                print(json.dumps(result, ensure_ascii=False, indent=2))
                return 0
            if args.in_place:
                result = reference.imitate_in_place(
                    args.pptx, args.edits,
                    backup_dir=args.backup_dir,
                    strict=args.strict,
                    no_lint=args.no_lint,
                    fail_on_overflow=args.fail_on_overflow,
                    allow_partial=args.allow_partial,
                    allow_animation_loss=args.allow_animation_loss,
                )
                print(json.dumps(result, ensure_ascii=False, indent=2))
                return 0
            if args.output is None:
                raise MotionError("imitate build requires --output or --in-place")
            result = decks.build_deck(
                args.pptx, args.edits, args.output,
                strict=args.strict,
                no_lint=args.no_lint,
                fail_on_overflow=args.fail_on_overflow,
                allow_partial=args.allow_partial,
                overwrite=True,
            )
            print(json.dumps(result, ensure_ascii=False, indent=2))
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
            if args.original_command == "preview":
                report = original.build_theme_preview(
                    args.output,
                    spec_path=args.spec,
                    report_path=args.report,
                    overwrite=args.overwrite,
                )
                print(json.dumps(report, ensure_ascii=False, indent=2))
                return 0
            if args.original_command == "lint":
                try:
                    spec = json.loads(args.spec.read_text(encoding="utf-8"))
                except (OSError, json.JSONDecodeError) as exc:
                    raise MotionError(
                        f"cannot read deck spec {args.spec}: {exc}"
                    ) from exc
                if not isinstance(spec, dict):
                    raise MotionError("deck spec root must be an object")
                result = original.lint_original_deck(spec, spec_path=args.spec)
                if args.as_json:
                    print(json.dumps(result, ensure_ascii=False, indent=2))
                else:
                    print(
                        f"{'OK' if result['ok'] else 'WARN'}: "
                        f"{result['slides_checked']} slides linted, "
                        f"{result['warn_count']} warning(s), "
                        f"{result['info_count']} note(s)"
                    )
                    for finding in result["findings"]:
                        where = (
                            f"slide {finding['slide']}"
                            if finding.get("slide") is not None
                            else "deck"
                        )
                        print(
                            f"  {where} [{finding['severity']}] "
                            f"{finding['rule']}: {finding['detail']}"
                        )
                return 0 if result["ok"] else 1
            if args.original_command == "build":
                report = original.build_original_deck(
                    args.spec,
                    args.output,
                    overwrite=args.overwrite,
                    allow_placeholders=args.allow_placeholders,
                    report_path=args.report,
                    fail_on_overflow=args.fail_on_overflow,
                )
                print(json.dumps(report, ensure_ascii=False, indent=2))
                return 0
    except (decks.DeckError, original.OriginalDeckError) as exc:
        raise MotionError(str(exc)) from exc
    return 0


def _backup_existing(path: Path) -> Path | None:
    """Keep a timestamped snapshot before replacing an existing deliverable."""
    if not path.is_file():
        return None
    backup_dir = path.parent / "backup"
    backup_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    dest = backup_dir / f"{path.stem}.{stamp}{path.suffix}"
    index = 1
    while dest.exists():
        dest = backup_dir / f"{path.stem}.{stamp}-{index}{path.suffix}"
        index += 1
    shutil.copy2(path, dest)
    return dest


def _render_preview(pptx: Path, preview_dir: Path) -> dict[str, Any]:
    """Optional PowerPoint COM PDF/PNG export for visual acceptance."""
    if os.name != "nt":
        return {"status": "skipped", "reason": "Windows PowerPoint COM required"}
    script = SKILL_ROOT / "scripts" / "render_pptx_preview.ps1"
    if not script.is_file():
        return {"status": "skipped", "reason": "render_pptx_preview.ps1 not found"}
    preview_dir.mkdir(parents=True, exist_ok=True)
    command = [
        "powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
        "-File", str(script), "-Pptx", str(pptx),
        "-OutDir", str(preview_dir), "-Pdf", str(preview_dir / "preview.pdf"),
    ]
    try:
        completed = subprocess.run(
            command, capture_output=True, text=True, timeout=240, check=False
        )
    except (OSError, subprocess.SubprocessError) as exc:
        return {"status": "skipped", "reason": str(exc)}
    if completed.returncode != 0:
        return {
            "status": "failed",
            "reason": (completed.stderr or completed.stdout or "export failed").strip()[:400],
        }
    return {"status": "ok", "out_dir": str(preview_dir)}


def _publish_checked_deck(
    draft: Path,
    output: Path,
    *,
    require_animation: bool = False,
    strict: bool = False,
    preview_dir: Path | None = None,
) -> dict[str, Any]:
    """Validate and audit a draft, then atomically publish it with a backup."""
    validation = validate_deck(draft, require_animation=require_animation)
    if not validation["ok"]:
        raise MotionError(
            "publish blocked by validation: "
            + "; ".join(validation["errors"][:5])
        )
    audit = visual.audit_pptx(draft, strict=strict)
    if not audit["ok"]:
        raise MotionError(
            f"publish blocked by visual audit: {audit['warn_count']} warning(s) "
            "(inspect with visual-audit)"
        )
    preview = _render_preview(draft, preview_dir) if preview_dir else {"status": "skipped", "reason": "not requested"}
    output.parent.mkdir(parents=True, exist_ok=True)
    backup = _backup_existing(output)
    temp_out = output.parent / f".{output.name}.publish-{os.getpid()}.tmp"
    try:
        shutil.copy2(draft, temp_out)
        os.replace(temp_out, output)
    finally:
        if temp_out.exists():
            temp_out.unlink()
    return {
        "published": str(output),
        "backup": str(backup) if backup else None,
        "validation": {
            "ok": validation["ok"],
            "animation_slides_checked": validation["animation_slides_checked"],
            "semantic_animation_rows": validation["semantic_animation_rows"],
        },
        "visual_audit": {
            "ok": audit["ok"],
            "warn_count": audit["warn_count"],
            "info_count": audit["info_count"],
            "typography": audit["typography"],
        },
        "preview": preview,
    }


def run_quick_verify(args: argparse.Namespace) -> int:
    """One-command verification and staged publication of a draft deck."""
    base: Path = args.pptx
    output: Path = args.output
    spec_path: Path | None = getattr(args, "spec", None)
    if not base.is_file():
        raise MotionError(f"input PPTX not found: {base}")
    if output.exists() and not args.overwrite:
        raise MotionError(f"{output} already exists; pass --overwrite to replace it")
    if output.resolve() == base.resolve() and spec_path is not None:
        raise MotionError("refusing to overwrite the source deck with its own motion plan")

    report: dict[str, Any] = {"mode": args.command, "source": str(base)}
    numbers = None
    if args.slides:
        numbers = parse_slide_numbers(args.slides, deck_slide_count(base))
        report["slides"] = numbers

    with tempfile.TemporaryDirectory(prefix="motion-ppt-verify-") as tmp_dir:
        draft = base
        if spec_path is not None:
            try:
                spec = json.loads(spec_path.read_text(encoding="utf-8"))
            except (OSError, json.JSONDecodeError) as exc:
                raise MotionError(f"cannot read motion spec {spec_path}: {exc}") from exc
            lint_result = lint_motion_spec(base, spec, numbers)
            report["lint"] = {
                "ok": lint_result["ok"],
                "warn_count": lint_result["warn_count"],
                "info_count": lint_result["info_count"],
            }
            if args.strict and not lint_result["ok"]:
                raise MotionError(
                    f"verify blocked by motion lint: {lint_result['warn_count']} warning(s)"
                )
            rehearsal = rehearse_deck(base, spec_path, numbers)
            report["rehearsal"] = {
                "slides": len(rehearsal["slides"]),
                "main_clicks": sum(
                    slide.get("main_clicks", 0) for slide in rehearsal["slides"]
                ),
                "events": sum(len(slide.get("events", [])) for slide in rehearsal["slides"]),
            }
            draft = Path(tmp_dir) / "draft.pptx"
            apply_report = apply_motion_spec(base, spec_path, draft)
            report["apply"] = {
                "effects_written": apply_report.get("effects_written"),
                "modified_slides": apply_report.get("modified_slides"),
            }
        result = _publish_checked_deck(
            draft,
            output,
            require_animation=spec_path is not None,
            strict=args.strict,
            preview_dir=args.preview_dir,
        )
        report.update(result)
        report["ok"] = True
        if args.report:
            args.report.parent.mkdir(parents=True, exist_ok=True)
            args.report.write_text(
                json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
            )
        if args.as_json:
            print(json.dumps(report, ensure_ascii=False, indent=2))
        else:
            typo = result["visual_audit"]["typography"]
            print(
                f"OK: published {result['published']} "
                f"(backup={result['backup'] or 'none'}, "
                f"validate={result['validation']['ok']}, "
                f"visual_warn={result['visual_audit']['warn_count']}, "
                f"typography_p50={typo['p50_pt']}pt, "
                f"preview={result['preview']['status']})"
            )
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

    try:
        animation_catalog = pattern_library.load_catalog()
        animation_engine_counts = Counter(
            engine
            for pattern in animation_catalog["patterns"]
            for engine in pattern["engines"]
        )
        add(
            "animation-playbooks",
            len(animation_catalog["patterns"]) >= 13,
            f"{len(animation_catalog['patterns'])} patterns: "
            + ", ".join(
                f"{engine}={animation_engine_counts.get(engine, 0)}"
                for engine in ("timing", "morph", "media", "transition")
            ),
        )
    except pattern_library.AnimationLibraryError as exc:
        add("animation-playbooks", False, str(exc))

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
                theme_count == 6 and layout_count == 16,
                f"{theme_count} themes, {layout_count} layouts",
            )
        except Exception as exc:  # pragma: no cover - depends on environment
            add("original-design", False, f"cannot import original_decks: {exc}")
    else:
        add("original-design", False, "skipped: python-pptx is not installed")

    add(
        "visual-audit",
        len(visual.AUDIT_RULES) == 9,
        f"{len(visual.AUDIT_RULES)} advisory visual craft rules",
    )

    source_report = sources.probe()
    ready_sources = sum(
        1 for cap in source_report["capabilities"].values() if cap["status"] == "ready"
    )
    add(
        "asset-sources",
        source_report["capabilities"]["svg"]["status"] == "ready",
        f"{ready_sources} ready sources; svg/code/skill probing is portable (no hardcoded API)",
        required=False,
    )

    try:
        import image_deck as image_deck

        rebuild_caps = image_deck.probe_capabilities()
        inpaint_ready = (
            "cv2" if rebuild_caps["cv2_inpaint"]
            else ("neighbor" if rebuild_caps["neighbor_inpaint"] else "off")
        )
        add(
            "image-deck",
            bool(rebuild_caps["pillow"]),
            f"raster rebuild backend pillow={rebuild_caps['pillow']}; "
            f"ocr={','.join(rebuild_caps['ocr_backends']) or 'regions.json'}; inpaint={inpaint_ready}",
            required=False,
        )
    except Exception as exc:  # pragma: no cover - depends on environment
        add("image-deck", False, f"cannot import image_deck: {exc}", required=False)

    font_probe = font_kit.probe_fonts()
    ready_roles = sum(1 for item in font_probe["roles"].values() if item["primary"])
    add(
        "font-system",
        font_probe["ok"],
        f"{ready_roles}/{len(font_probe['roles'])} typography roles resolved; "
        f"platform={font_probe['platform']}; fonts={font_probe['installed_count']}",
        required=False,
    )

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


def _theme_choices() -> list[str] | None:
    """Theme keys for `--theme`, read from the design system when available.

    python-pptx is optional for the animation-only commands, so the parser has
    to build even when original_decks cannot be imported; in that case the
    theme is validated later by original_decks itself.
    """
    try:
        import original_decks as original
    except ImportError:
        return None
    return list(original.THEMES)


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
    validate_parser.add_argument(
        "--require-animation",
        action="store_true",
        help="fail when the selected slides contain no readable object-animation rows",
    )
    validate_parser.add_argument("--json", action="store_true", dest="as_json")

    visual_parser = sub.add_parser(
        "visual-audit",
        help="advisory PPTX visual craft audit (overflow, panels, rules, contrast, typography)",
    )
    visual_parser.add_argument("pptx", type=Path)
    visual_parser.add_argument("--slides", help="optional 1-based slide list/ranges")
    visual_parser.add_argument(
        "--strict", action="store_true", help="return non-zero when warnings exist"
    )
    visual_parser.add_argument("--json", action="store_true", dest="as_json")

    quick_parser = sub.add_parser(
        "quick-verify",
        help="one-command lint -> rehearse -> apply -> validate -> visual-audit -> staged publish",
    )
    quick_parser.add_argument("pptx", type=Path, help="static base deck")
    quick_parser.add_argument("--spec", type=Path, help="optional motion.json to apply")
    quick_parser.add_argument("output", type=Path, help="final verified deliverable")
    quick_parser.add_argument("--slides", help="optional 1-based slide list/ranges")
    quick_parser.add_argument("--report", type=Path, help="write a structured JSON report")
    quick_parser.add_argument(
        "--strict", action="store_true", help="treat motion lint and visual warnings as blocking"
    )
    quick_parser.add_argument(
        "--preview-dir", type=Path, help="export PDF/PNG previews via PowerPoint COM"
    )
    quick_parser.add_argument("--overwrite", action="store_true")
    quick_parser.add_argument("--json", action="store_true", dest="as_json")

    publish_parser = sub.add_parser(
        "publish-draft",
        help="validate + visual-audit a finished draft, then publish atomically with backup",
    )
    publish_parser.add_argument("draft", type=Path)
    publish_parser.add_argument("output", type=Path)
    publish_parser.add_argument("--report", type=Path)
    publish_parser.add_argument(
        "--strict", action="store_true", help="treat visual warnings as blocking"
    )
    publish_parser.add_argument("--preview-dir", type=Path)
    publish_parser.add_argument("--require-animation", action="store_true")
    publish_parser.add_argument("--overwrite", action="store_true")
    publish_parser.add_argument("--json", action="store_true", dest="as_json")

    lint_parser = sub.add_parser(
        "lint",
        help="check a motion.json against the semantic-motion rules (beats, peers, directions)",
    )
    lint_parser.add_argument("pptx", type=Path)
    lint_parser.add_argument("spec", type=Path)
    lint_parser.add_argument("--slides", help="optional 1-based slide list/ranges")
    lint_parser.add_argument("--json", action="store_true", dest="as_json")

    rehearsal = sub.add_parser(
        "rehearse", help="show playback cues by slide entry, presenter click and shape trigger"
    )
    rehearsal.add_argument("pptx", type=Path)
    rehearsal.add_argument("spec", type=Path, nargs="?", help="optional plan to apply on a temporary copy")
    rehearsal.add_argument("--slides", help="limit displayed slides (the full plan is checked)")
    rehearsal.add_argument("--json", action="store_true", dest="as_json")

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

    animations_parser = sub.add_parser(
        "animations",
        help="search the curated animation playbooks and open a production guide",
    )
    animations_sub = animations_parser.add_subparsers(
        dest="animations_command", required=True
    )
    animations_list = animations_sub.add_parser(
        "list", help="list curated animation patterns"
    )
    animations_list.add_argument("--tag", help="filter by intent or content tag")
    animations_list.add_argument(
        "--engine",
        choices=["timing", "morph", "media", "transition"],
        help="filter by engine",
    )
    animations_list.add_argument(
        "--layer", choices=["card", "pattern"], help="per-template card or generic mechanism"
    )
    animations_list.add_argument("--limit", type=int, default=50)
    animations_list.add_argument("--json", action="store_true", dest="as_json")

    animations_search = animations_sub.add_parser(
        "search", help="search an animation card or mechanism by purpose or Chinese alias"
    )
    animations_search.add_argument("query")
    animations_search.add_argument(
        "--engine",
        choices=["timing", "morph", "media", "transition"],
        help="filter by engine",
    )
    animations_search.add_argument(
        "--layer", choices=["card", "pattern"], help="per-template card or generic mechanism"
    )
    animations_search.add_argument("--limit", type=int, default=8)
    animations_search.add_argument("--json", action="store_true", dest="as_json")

    animations_show = animations_sub.add_parser(
        "show", help="print one animation playbook or its resolved metadata"
    )
    animations_show.add_argument("pattern", help="pattern id, Chinese name, or alias")
    animations_show.add_argument("--json", action="store_true", dest="as_json")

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

    imitate_parser = sub.add_parser(
        "imitate",
        help="dissect a reference PPTX and imitate it (with mandatory backup for in-place edits)",
    )
    imitate_sub = imitate_parser.add_subparsers(dest="imitate_command", required=True)
    imitate_rebuild = imitate_sub.add_parser(
        "rebuild", help="rebuild an editable base PPTX from an image-only (raster) reference deck"
    )
    imitate_rebuild.add_argument("pptx", type=Path, help="source PPTX (never modified)")
    imitate_rebuild.add_argument("--output", type=Path, required=True, help="target editable base .pptx")
    imitate_rebuild.add_argument(
        "--mode", choices=("image", "text", "elements"), default="text",
        help="image=background only; text=+OCR text boxes; elements=+regions.json cut-out pictures",
    )
    imitate_rebuild.add_argument(
        "--regions", type=Path,
        help="JSON annotation of text/image/erase boxes per slide (inches or pixels); overrides OCR",
    )
    imitate_rebuild.add_argument("--slides", help="page selection, e.g. 1,3-5")
    imitate_rebuild.add_argument("--ocr-lang", default="chi_sim+eng", help="OCR language codes")
    imitate_rebuild.add_argument(
        "--inpaint", choices=("auto", "off", "cv2", "neighbor"), default="auto",
        help="erase text areas from the background before rebuilding (auto prefers cv2)",
    )
    imitate_rebuild.add_argument("--assets-dir", type=Path, help="where extracted background/cut-out PNGs go")
    imitate_rebuild.add_argument("--report", type=Path, help="write JSON report")
    imitate_rebuild.add_argument("--json", dest="as_json", action="store_true")
    imitate_analyze = imitate_sub.add_parser(
        "analyze", help="analyze structure, layers, animation and logic of a reference PPTX"
    )
    imitate_analyze.add_argument("pptx", type=Path)
    imitate_analyze.add_argument("--json", dest="as_json", action="store_true")
    imitate_analyze.add_argument("--out", type=Path, help="write JSON report")
    imitate_analyze.add_argument("--report", type=Path, help="write Markdown report")
    imitate_backup = imitate_sub.add_parser(
        "backup", help="create a SHA256-verified backup of a source PPTX"
    )
    imitate_backup.add_argument("pptx", type=Path)
    imitate_backup.add_argument("--backup-dir", type=Path)
    imitate_build = imitate_sub.add_parser(
        "build", help="apply edits to a reference PPTX, optionally in place after backup"
    )
    imitate_build.add_argument("pptx", type=Path)
    imitate_build.add_argument("edits", type=Path)
    imitate_build.add_argument(
        "--in-place", action="store_true",
        help="modify the source PPTX directly; a verified backup is mandatory",
    )
    imitate_build.add_argument("--output", type=Path, help="target path when not --in-place")
    imitate_build.add_argument("--backup-dir", type=Path)
    imitate_build.add_argument("--strict", action="store_true")
    imitate_build.add_argument("--no-lint", action="store_true")
    imitate_build.add_argument("--fail-on-overflow", action="store_true")
    imitate_build.add_argument("--allow-partial", action="store_true")
    imitate_build.add_argument(
        "--allow-animation-loss",
        action="store_true",
        help="proceed even if retained slides lose animations/transitions (not recommended)",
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
        "--transition",
        choices=["fade", "preserve", "morph"],
        default="fade",
    )
    auto_plan.add_argument(
        "--beats",
        choices=["auto", "click"],
        default="auto",
        help="auto = one timeline; click = one presenter click per semantic beat",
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
        choices=_theme_choices(),
        required=True,
        help="explicit theme; ask the user after showing `original preview`",
    )
    original_scaffold.add_argument("--overwrite", action="store_true")

    original_preview = original_sub.add_parser(
        "preview",
        help="build a sample deck covering every theme so the user can choose a direction",
    )
    original_preview.add_argument("output", type=Path)
    original_preview.add_argument("--spec", type=Path)
    original_preview.add_argument("--report", type=Path)
    original_preview.add_argument("--overwrite", action="store_true")

    original_lint = original_sub.add_parser(
        "lint",
        help="pre-flight content checks for deck.json (placeholders, titles, density)",
    )
    original_lint.add_argument("spec", type=Path)
    original_lint.add_argument("--json", action="store_true", dest="as_json")

    original_build = original_sub.add_parser(
        "build", help="render a deck.json into a polished 16:9 original PPTX"
    )
    original_build.add_argument("spec", type=Path)
    original_build.add_argument("output", type=Path)
    original_build.add_argument("--report", type=Path)
    original_build.add_argument("--overwrite", action="store_true")
    original_build.add_argument(
        "--fail-on-overflow",
        action="store_true",
        help="fail the build when text cannot fit its box or a shape leaves the canvas",
    )
    original_build.add_argument(
        "--allow-placeholders",
        action="store_true",
        help="allow building a spec that still contains _todo markers",
    )

    source_parser = sub.add_parser(
        "asset-sources",
        help="probe portable image/diagram sources and print the user question",
    )
    source_parser.add_argument("--json", dest="as_json", action="store_true")

    svg_parser = sub.add_parser("svg", help="SVG vector diagram/render asset tools")
    svg_sub = svg_parser.add_subparsers(dest="svg_command", required=True)
    svg_sub.add_parser("presets", help="list diagram kinds and supported SVG subset")
    svg_dia = svg_sub.add_parser("diagram", help="generate SVG + PNG diagram asset")
    svg_dia.add_argument("kind", choices=svg.DIAGRAM_KINDS)
    svg_dia.add_argument("spec", type=Path)
    svg_dia.add_argument("out_dir", type=Path)
    svg_dia.add_argument("--name", default="diagram")
    svg_dia.add_argument("--theme", default="consulting")
    svg_dia.add_argument("--register", type=Path)
    svg_dia.add_argument("--asset-id")
    svg_render = svg_sub.add_parser("render", help="render a subset SVG file to PNG")
    svg_render.add_argument("svg", type=Path)
    svg_render.add_argument("png", type=Path)
    svg_render.add_argument("--width", type=int)
    svg_render.add_argument("--height", type=int)

    gen_parser = sub.add_parser(
        "asset-generate",
        help="run a user-configured image tool via asset-sources.json",
    )
    gen_parser.add_argument("tool_id")
    gen_parser.add_argument("prompt")
    gen_parser.add_argument("output", type=Path)
    gen_parser.add_argument("--size", default="1024x1024")
    gen_parser.add_argument("--config", type=Path, help="explicit asset-sources.json")

    fonts_parser = sub.add_parser("fonts", help="font probe, style recommendation and PPTX font audit")
    fonts_sub = fonts_parser.add_subparsers(dest="fonts_command", required=True)
    fonts_probe = fonts_sub.add_parser("probe", help="detect installed fonts for each typography role")
    fonts_probe.add_argument("--json", action="store_true", dest="as_json")
    fonts_recommend = fonts_sub.add_parser("recommend", help="recommend a font stack and size ladder")
    fonts_recommend.add_argument("--style", default="tech",
                                 choices=sorted(font_kit.STYLE_PRESETS))
    fonts_recommend.add_argument("--json", action="store_true", dest="as_json")
    fonts_audit = fonts_sub.add_parser("audit", help="audit explicit fonts and sizes in a PPTX")
    fonts_audit.add_argument("pptx", type=Path)
    fonts_audit.add_argument("--json", action="store_true", dest="as_json")
    fonts_audit.add_argument("--strict", action="store_true", help="exit 1 on font warnings")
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

        if args.command in {"templates", "edits", "build", "original", "imitate"}:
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
                beats=args.beats,
            )
            args.output.parent.mkdir(parents=True, exist_ok=True)
            args.output.write_text(
                json.dumps(spec, ensure_ascii=False, indent=2) + "\n",
                encoding="utf-8",
            )
            summary["output"] = str(args.output)
            print(json.dumps(summary, ensure_ascii=False, indent=2))
            return 0

        if args.command == "rehearse":
            numbers = (
                parse_slide_numbers(args.slides, deck_slide_count(args.pptx))
                if args.slides else None
            )
            result = rehearse_deck(args.pptx, args.spec, numbers)
            if args.as_json:
                print(json.dumps(result, ensure_ascii=False, indent=2))
            else:
                print_rehearsal(result)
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
            result = validate_deck(
                args.pptx,
                numbers,
                require_animation=args.require_animation,
            )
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

        if args.command == "visual-audit":
            numbers = (
                parse_slide_numbers(args.slides, deck_slide_count(args.pptx))
                if args.slides else None
            )
            try:
                result = visual.audit_pptx(args.pptx, slides=numbers, strict=args.strict)
            except visual.VisualAuditError as exc:
                raise MotionError(str(exc)) from exc
            if args.as_json:
                print(json.dumps(result, ensure_ascii=False, indent=2))
            else:
                print(visual.format_audit(result))
            return 0 if result["ok"] else 1

        if args.command == "quick-verify":
            return run_quick_verify(args)

        if args.command == "publish-draft":
            draft: Path = args.draft
            output: Path = args.output
            if not draft.is_file():
                raise MotionError(f"draft PPTX not found: {draft}")
            if output.exists() and not args.overwrite:
                raise MotionError(f"{output} already exists; pass --overwrite to replace it")
            result = _publish_checked_deck(
                draft,
                output,
                require_animation=args.require_animation,
                strict=args.strict,
                preview_dir=args.preview_dir,
            )
            result["ok"] = True
            result["mode"] = "publish-draft"
            if args.report:
                args.report.parent.mkdir(parents=True, exist_ok=True)
                args.report.write_text(
                    json.dumps(result, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
                )
            if args.as_json:
                print(json.dumps(result, ensure_ascii=False, indent=2))
            else:
                print(
                    f"OK: published {result['published']} "
                    f"(backup={result['backup'] or 'none'}, "
                    f"visual_warn={result['visual_audit']['warn_count']})"
                )
            return 0

        if args.command == "lint":
            try:
                spec = json.loads(args.spec.read_text(encoding="utf-8"))
            except (OSError, json.JSONDecodeError) as exc:
                raise MotionError(
                    f"cannot read motion spec {args.spec}: {exc}"
                ) from exc
            numbers = (
                parse_slide_numbers(args.slides, deck_slide_count(args.pptx))
                if args.slides
                else None
            )
            result = lint_motion_spec(args.pptx, spec, numbers)
            if args.as_json:
                print(json.dumps(result, ensure_ascii=False, indent=2))
            else:
                print(
                    f"{'OK' if result['ok'] else 'WARN'}: "
                    f"{result['slides_checked']} slides linted, "
                    f"{result['warn_count']} warning(s), "
                    f"{result['info_count']} note(s)"
                )
                for finding in result["findings"]:
                    shape = f" {finding['shape']}" if finding.get("shape") else ""
                    print(
                        f"  slide {finding['slide']} [{finding['severity']}] "
                        f"{finding['rule']}{shape}: {finding['detail']}"
                    )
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

        if args.command == "animations":
            try:
                if args.animations_command == "list":
                    patterns = pattern_library.search_patterns(
                        tag=args.tag,
                        engine=args.engine,
                        layer=args.layer,
                        limit=args.limit,
                    )
                    if args.as_json:
                        print(json.dumps(patterns, ensure_ascii=False, indent=2))
                    else:
                        print(pattern_library.format_pattern_lines(patterns))
                    return 0
                if args.animations_command == "search":
                    patterns = pattern_library.search_patterns(
                        args.query,
                        engine=args.engine,
                        layer=args.layer,
                        limit=args.limit,
                    )
                    if args.as_json:
                        print(json.dumps(patterns, ensure_ascii=False, indent=2))
                    else:
                        print(pattern_library.format_pattern_lines(patterns))
                    return 0
                pattern, document = pattern_library.pattern_document(args.pattern)
                if args.as_json:
                    payload = dict(pattern)
                    payload["doc_path"] = str(payload["doc_path"])
                    print(json.dumps(payload, ensure_ascii=False, indent=2))
                else:
                    print(document, end="" if document.endswith("\n") else "\n")
                return 0
            except pattern_library.AnimationLibraryError as exc:
                raise MotionError(str(exc)) from exc

        if args.command == "asset-sources":
            report = sources.probe()
            if args.as_json:
                print(json.dumps(report, ensure_ascii=False, indent=2))
            else:
                print(sources.format_probe(report), end="")
            return 0

        if args.command == "fonts":
            if args.fonts_command == "probe":
                report = font_kit.probe_fonts()
                text = (json.dumps(report, ensure_ascii=False, indent=2)
                        if args.as_json else font_kit.format_probe(report))
            elif args.fonts_command == "recommend":
                report = font_kit.recommend_fonts(args.style)
                text = (json.dumps(report, ensure_ascii=False, indent=2)
                        if args.as_json else font_kit.format_recommend(report))
            else:
                report = font_kit.audit_deck_fonts(args.pptx)
                text = (json.dumps(report, ensure_ascii=False, indent=2)
                        if args.as_json else font_kit.format_audit(report))
                if args.strict and report["warn_count"]:
                    print(text, end="" if text.endswith("\n") else "\n")
                    return 1
            print(text, end="" if text.endswith("\n") else "\n")
            return 0

        if args.command == "svg":
            if args.svg_command == "presets":
                return svg.main(["presets"])
            if args.svg_command == "diagram":
                svg_argv = [
                    "diagram", args.kind, str(args.spec), str(args.out_dir),
                    "--name", args.name, "--theme", args.theme,
                ]
                if args.register is not None:
                    svg_argv += ["--register", str(args.register)]
                if args.asset_id is not None:
                    svg_argv += ["--asset-id", args.asset_id]
                return svg.main(svg_argv)
            svg_argv = ["render", str(args.svg), str(args.png)]
            if args.width is not None:
                svg_argv += ["--width", str(args.width)]
            if args.height is not None:
                svg_argv += ["--height", str(args.height)]
            return svg.main(svg_argv)

        if args.command == "asset-generate":
            config = {"MOTION_PPT_ASSET_CONFIG": str(args.config)} if args.config else None
            tools = sources.load_custom_tools(config)
            tool = next((item for item in tools if item["id"] == args.tool_id), None)
            if tool is None:
                raise MotionError(
                    f"unknown configured image tool {args.tool_id!r}; "
                    + ("available: " + ", ".join(t["id"] for t in tools) if tools else "no asset-sources.json found")
                )
            if tool["status"] != "ready":
                raise MotionError(f"image tool {args.tool_id!r} is not ready: {tool['detail']}")
            args.output.parent.mkdir(parents=True, exist_ok=True)
            result = sources.run_custom_tool(
                tool, prompt=args.prompt, size=args.size, output=args.output
            )
            result["asset"] = {
                "path": str(args.output),
                "caption": args.prompt[:60],
                "credit": tool["label"],
                "fit": "cover",
            }
            print(json.dumps(result, ensure_ascii=False, indent=2))
            return 0
    except MotionError as exc:
        print(f"motion-ppt error: {exc}", file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
