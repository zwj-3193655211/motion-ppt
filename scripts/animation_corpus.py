#!/usr/bin/env python3
"""Build and audit the full motion-ppt learning corpus.

The corpus is deliberately page-addressable.  File hashes are used only to
avoid parsing byte-identical copies twice; every discovered PPTX path still
gets file and slide ledger rows that point at the canonical parsed copy.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import math
import os
import posixpath
import re
import sys
import tempfile
import zipfile
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any, Iterable, Mapping, Sequence

from lxml import etree

import motion_ppt as mp


SKILL_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_OUTPUT = SKILL_ROOT / "references" / "animation-library" / "corpus"
DEFAULT_CACHE = SKILL_ROOT / "out" / "animation-corpus-cache"
CACHE_SCHEMA_VERSION = 6

SOURCE_ROOTS: tuple[tuple[str, Path], ...] = (
    (
        "ss",
        SKILL_ROOT
        / "templates"
        / "library"
        / "高端ppt模板屎盆子镶金边PPT素材高端动态快闪年终总结模板",
    ),
    (
        "smooth",
        SKILL_ROOT
        / "templates"
        / "library"
        / "高级感多图旋转平滑切换效果展示动画公司时间轴目录动态ppt模板",
    ),
    (
        "deck500",
        SKILL_ROOT
        / "templates"
        / "library"
        / "最新500页全动画PPT模板",
    ),
)

STATIC_ASSET_WORDS = ("背景", "图标", "箭头", "金字塔")
INSTRUCTION_WORDS = ("修改注意事项", "使用必看", "教程", "说明")
LOCK_PREFIX = "~$"

P_NS = mp.NS["p"]
A_NS = mp.NS["a"]
MC_NS = mp.NS["mc"]
R_NS = mp.NS["r"]
PR_NS = mp.NS["pr"]


def qn(namespace: str, local: str) -> str:
    return f"{{{namespace}}}{local}"


def local_name(value: Any) -> str:
    if isinstance(value, etree._Element):
        return etree.QName(value).localname
    return str(value).rsplit("}", 1)[-1]


def stable_json(value: Any) -> str:
    return json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":"))


def digest(value: Any, length: int = 16) -> str:
    return hashlib.sha256(stable_json(value).encode("utf-8")).hexdigest()[:length]


def text_digest(value: str) -> str:
    return hashlib.sha1(value.encode("utf-8")).hexdigest()[:16]


def atomic_write_text(path: Path, text: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(
        "w", encoding="utf-8", delete=False, dir=path.parent, newline="\n"
    ) as handle:
        handle.write(text)
        temporary = Path(handle.name)
    os.replace(temporary, path)


def write_json(path: Path, value: Any) -> None:
    atomic_write_text(path, json.dumps(value, ensure_ascii=False, indent=2) + "\n")


def write_jsonl(path: Path, records: Iterable[Mapping[str, Any]]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(
        "w", encoding="utf-8", delete=False, dir=path.parent, newline="\n"
    ) as handle:
        for record in records:
            handle.write(json.dumps(record, ensure_ascii=False, sort_keys=True))
            handle.write("\n")
        temporary = Path(handle.name)
    os.replace(temporary, path)


def relative_path(path: Path) -> str:
    return path.resolve().relative_to(SKILL_ROOT).as_posix()


def sha256_file(path: Path) -> str:
    hasher = hashlib.sha256()
    with path.open("rb") as handle:
        while True:
            chunk = handle.read(1024 * 1024)
            if not chunk:
                break
            hasher.update(chunk)
    return hasher.hexdigest()


def discover_entries() -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    files: list[dict[str, Any]] = []
    excluded: list[dict[str, Any]] = []
    for source, root in SOURCE_ROOTS:
        if not root.exists():
            excluded.append(
                {
                    "source": source,
                    "path": relative_path(root),
                    "reason": "source-root-missing",
                }
            )
            continue
        for path in sorted(root.rglob("*")):
            if path.suffix.lower() != ".pptx":
                continue
            rel = relative_path(path)
            if path.name.startswith(LOCK_PREFIX):
                excluded.append(
                    {"source": source, "path": rel, "reason": "office-lock-file"}
                )
                continue
            if path.is_dir():
                excluded.append(
                    {"source": source, "path": rel, "reason": "directory-with-pptx-suffix"}
                )
                continue
            if not path.is_file():
                excluded.append(
                    {"source": source, "path": rel, "reason": "not-a-regular-file"}
                )
                continue
            files.append(
                {
                    "source": source,
                    "path": rel,
                    "absolute_path": str(path.resolve()),
                    "size": path.stat().st_size,
                }
            )
    files.sort(key=lambda item: item["path"].casefold())
    for index, item in enumerate(files, start=1):
        item["file_id"] = f"f{index:04d}"
    return files, excluded


def source_kind(path: str) -> str:
    name = Path(path).name
    if any(word in name for word in STATIC_ASSET_WORDS):
        return "static-asset"
    if any(word in name for word in INSTRUCTION_WORDS):
        return "instruction"
    return "animation-sample"


def _shape_xfrm(element: etree._Element) -> etree._Element | None:
    direct = next(
        iter(
            element.xpath(
                "./p:spPr/a:xfrm | ./p:grpSpPr/a:xfrm | ./p:xfrm",
                namespaces=mp.NS,
            )
        ),
        None,
    )
    if direct is not None:
        return direct
    return next(element.iter(qn(A_NS, "xfrm")), None)


def _creation_id(cnv: etree._Element) -> str | None:
    for node in cnv.iter():
        if local_name(node) != "creationId":
            continue
        value = node.get("id")
        if value:
            return value
    return None


def _numeric(value: Any) -> int | None:
    try:
        return int(value)
    except (TypeError, ValueError):
        return None


def _relationship_map(
    package: zipfile.ZipFile | None, part: str | None
) -> dict[str, str]:
    if package is None or not part:
        return {}
    rels_part = posixpath.join(
        posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels"
    )
    try:
        rels = mp.parse_xml(package.read(rels_part))
    except KeyError:
        return {}
    return {
        str(rel.get("Id")): str(rel.get("Target") or "")
        for rel in rels.xpath("./pr:Relationship", namespaces=mp.NS)
        if rel.get("Id")
    }


def _resolve_related_part(part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(part), target))


def _normalized_xml_bytes(
    node: etree._Element,
    *,
    remove_xpath: Sequence[str] = (),
    clear_text: bool = False,
) -> bytes:
    clone = etree.fromstring(etree.tostring(node))
    for expression in remove_xpath:
        for match in clone.xpath(expression, namespaces=mp.NS):
            parent = match.getparent()
            if parent is not None:
                parent.remove(match)
    if clear_text:
        for text_node in clone.xpath(".//a:t", namespaces=mp.NS):
            text_node.text = ""
    for descendant in clone.iter():
        for attribute in list(descendant.attrib):
            if attribute.startswith(f"{{{R_NS}}}"):
                del descendant.attrib[attribute]
    return etree.tostring(clone, with_tail=False)


def _xml_hash(parts: Iterable[bytes]) -> str | None:
    payload = b"".join(parts)
    return hashlib.sha256(payload).hexdigest()[:16] if payload else None


def _asset_hashes(
    element: etree._Element,
    package: zipfile.ZipFile | None,
    part: str | None,
    relationships: Mapping[str, str],
    asset_cache: dict[str, str],
) -> list[str]:
    hashes: set[str] = set()
    for blip in element.xpath(".//a:blip", namespaces=mp.NS):
        for attribute in (qn(R_NS, "embed"), qn(R_NS, "link")):
            rel_id = blip.get(attribute)
            if not rel_id:
                continue
            target = relationships.get(rel_id)
            if not target:
                hashes.add(f"unresolved:{rel_id}")
                continue
            if target.startswith(("http://", "https://")):
                hashes.add(f"external:{target}")
                continue
            related_part = _resolve_related_part(str(part or ""), target)
            if related_part not in asset_cache:
                try:
                    payload = package.read(related_part) if package is not None else b""
                except KeyError:
                    asset_cache[related_part] = f"missing:{related_part}"
                else:
                    asset_cache[related_part] = hashlib.sha256(payload).hexdigest()[:16]
            hashes.add(asset_cache[related_part])
    return sorted(hashes)


def all_shape_inventory(
    root: etree._Element,
    slide_size: Mapping[str, int] | None,
    *,
    package: zipfile.ZipFile | None = None,
    part: str | None = None,
    asset_cache: dict[str, str] | None = None,
) -> list[dict[str, Any]]:
    """Return shape geometry plus non-text visual state fingerprints."""
    parent_map = {
        child: parent for parent in root.iter() for child in list(parent)
    }
    records: list[dict[str, Any]] = []
    relationships = _relationship_map(package, part)
    asset_cache = asset_cache if asset_cache is not None else {}
    slide_cx = int(slide_size["cx"]) if slide_size else 0
    slide_cy = int(slide_size["cy"]) if slide_size else 0
    top_level_order = 0
    for order, element in enumerate(root.iter(), start=1):
        kind = local_name(element)
        if kind not in mp.SHAPE_TAGS:
            continue
        cnv = next(iter(element.xpath("./*/p:cNvPr[1]", namespaces=mp.NS)), None)
        if cnv is None:
            cnv = next(element.iter(qn(P_NS, "cNvPr")), None)
        if cnv is None or not (cnv.get("id") or "").isdigit():
            continue
        xfrm = _shape_xfrm(element)
        off = xfrm.find(qn(A_NS, "off")) if xfrm is not None else None
        ext = xfrm.find(qn(A_NS, "ext")) if xfrm is not None else None
        x = _numeric(off.get("x")) if off is not None else None
        y = _numeric(off.get("y")) if off is not None else None
        cx = _numeric(ext.get("cx")) if ext is not None else None
        cy = _numeric(ext.get("cy")) if ext is not None else None
        rotation_raw = _numeric(xfrm.get("rot")) if xfrm is not None else None
        rotation = round(rotation_raw / 60000.0, 3) if rotation_raw is not None else 0.0
        text = "".join(element.xpath(".//a:t/text()", namespaces=mp.NS)).strip()
        parent = parent_map.get(element)
        parent_group_id = None
        parent_group_name = None
        while parent is not None:
            if local_name(parent) == "grpSp":
                parent_cnv = next(
                    iter(parent.xpath("./*/p:cNvPr[1]", namespaces=mp.NS)), None
                )
                if parent_cnv is not None:
                    parent_group_id = _numeric(parent_cnv.get("id"))
                    parent_group_name = parent_cnv.get("name", "")
                break
            parent = parent_map.get(parent)
        top_level = parent_group_id is None
        z_order = None
        if top_level:
            top_level_order += 1
            z_order = top_level_order
        area_ratio = None
        full_bleed = False
        if top_level and slide_cx and slide_cy and None not in (x, y, cx, cy):
            area_ratio = round((cx * cy) / float(slide_cx * slide_cy), 6)
            edge_tolerance_x = slide_cx * 0.01
            edge_tolerance_y = slide_cy * 0.01
            touches_edges = (
                x <= edge_tolerance_x
                and y <= edge_tolerance_y
                and x + cx >= slide_cx - edge_tolerance_x
                and y + cy >= slide_cy - edge_tolerance_y
            )
            full_bleed = area_ratio >= 0.75 or touches_edges
        if kind == "pic":
            role = "picture"
        elif kind == "grpSp":
            role = "group"
        elif kind == "cxnSp":
            role = "connector"
        elif text:
            role = "text"
        else:
            role = "shape"
        style_nodes = element.xpath(
            "./p:spPr | ./p:grpSpPr | ./p:style | ./p:blipFill",
            namespaces=mp.NS,
        )
        style_hash = _xml_hash(
            _normalized_xml_bytes(
                node,
                remove_xpath=(".//a:xfrm", ".//a:blip"),
            )
            for node in style_nodes
        )
        text_body_nodes = element.xpath("./p:txBody", namespaces=mp.NS)
        text_style_hash = _xml_hash(
            _normalized_xml_bytes(node, clear_text=True)
            for node in text_body_nodes
        )
        assets = _asset_hashes(
            element, package, part, relationships, asset_cache
        )
        records.append(
            {
                "id": int(cnv.get("id")),
                "name": cnv.get("name", ""),
                "type": kind,
                "role": role,
                "top_level": top_level,
                "parent_group_id": parent_group_id,
                "parent_group_name": parent_group_name,
                "order": order,
                "z_order": z_order,
                "creation_id": _creation_id(cnv),
                "x": x,
                "y": y,
                "cx": cx,
                "cy": cy,
                "rotation_deg": rotation,
                "flip_h": bool(
                    xfrm is not None and xfrm.get("flipH") in {"1", "true"}
                ),
                "flip_v": bool(
                    xfrm is not None and xfrm.get("flipV") in {"1", "true"}
                ),
                "has_text": bool(text),
                "text_length": len(text),
                "text_hash": text_digest(text) if text else None,
                "text_style_hash": text_style_hash,
                "style_hash": style_hash,
                "asset_hashes": assets,
                "hidden": bool(cnv.get("hidden") in {"1", "true"}),
                "area_ratio": area_ratio,
                "full_bleed": full_bleed,
            }
        )
    return records


def _direct_conditions(ctn: etree._Element) -> list[dict[str, Any]]:
    condition_list = ctn.find(qn(P_NS, "stCondLst"))
    if condition_list is None:
        return []
    return [
        {str(key): str(value) for key, value in condition.attrib.items()}
        for condition in condition_list
        if local_name(condition) == "cond"
    ]


def _value_node(node: etree._Element | None) -> dict[str, Any] | None:
    if node is None:
        return None
    for child in node:
        name = local_name(child)
        if name in {"strVal", "fltVal", "intVal", "boolVal"}:
            return {"type": name, "value": child.get("val")}
    return None


def behavior_details(ctn: etree._Element) -> list[dict[str, Any]]:
    """Return formulas, paths, scales, rotations, filters, and visibility sets."""
    details: list[dict[str, Any]] = []
    behavior_names = {
        "set",
        "anim",
        "animEffect",
        "animMotion",
        "animScale",
        "animRot",
        "animClr",
    }
    for node in ctn.iter():
        name = local_name(node)
        if name not in behavior_names:
            continue
        behavior_ctn = next(
            iter(node.xpath("./p:cBhvr/p:cTn[1]", namespaces=mp.NS)), None
        )
        detail: dict[str, Any] = {
            "type": name,
            "duration_ms": (
                _numeric(behavior_ctn.get("dur")) if behavior_ctn is not None else None
            ),
            "fill": behavior_ctn.get("fill") if behavior_ctn is not None else None,
            "speed": behavior_ctn.get("spd") if behavior_ctn is not None else None,
            "target_ids": sorted(
                {
                    int(value)
                    for value in node.xpath(".//p:spTgt/@spid", namespaces=mp.NS)
                    if str(value).isdigit()
                }
            ),
            "attributes": [
                str(value)
                for value in node.xpath(
                    "./p:cBhvr/p:attrNameLst/p:attrName/text()", namespaces=mp.NS
                )
            ],
        }
        if name == "anim":
            detail["calcmode"] = node.get("calcmode")
            detail["value_type"] = node.get("valueType")
            detail["to"] = node.get("to")
            keyframes: list[dict[str, Any]] = []
            for keyframe in node.xpath("./p:tavLst/p:tav", namespaces=mp.NS):
                keyframes.append(
                    {
                        "time": keyframe.get("tm"),
                        "formula": keyframe.get("fmla"),
                        "value": _value_node(keyframe.find(qn(P_NS, "val"))),
                    }
                )
            detail["keyframes"] = keyframes
        elif name == "animEffect":
            detail["transition"] = node.get("transition")
            detail["filter"] = node.get("filter")
        elif name == "animMotion":
            detail["origin"] = node.get("origin")
            detail["path"] = node.get("path")
            detail["path_edit_mode"] = node.get("pathEditMode")
            detail["rotation_angle"] = node.get("rAng")
            detail["point_types"] = node.get("ptsTypes")
            center = node.find(qn(P_NS, "rCtr"))
            detail["relative_center"] = (
                {"x": center.get("x"), "y": center.get("y")}
                if center is not None
                else None
            )
        elif name == "animScale":
            source = node.find(qn(P_NS, "from"))
            target = node.find(qn(P_NS, "to"))
            detail["from"] = (
                {"x": source.get("x"), "y": source.get("y")}
                if source is not None
                else None
            )
            detail["to"] = (
                {"x": target.get("x"), "y": target.get("y")}
                if target is not None
                else None
            )
        elif name == "animRot":
            detail["by"] = node.get("by")
            detail["from"] = node.get("from")
            detail["to"] = node.get("to")
        elif name == "set":
            detail["value"] = _value_node(node.find(qn(P_NS, "to")))
        elif name == "animClr":
            detail["color"] = [
                {"type": local_name(color), "value": color.get("val")}
                for color in node.iter()
                if local_name(color) in {"srgbClr", "schemeClr"}
            ]
        details.append(detail)
    return details


PATH_TOKEN_RE = re.compile(
    r"[A-Za-z]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?"
)


def _normalized_formula(value: Any) -> Any:
    if value is None:
        return None
    return re.sub(r"\s+", "", str(value))


def _rounded_number(value: float, digits: int = 3) -> float:
    rounded = round(float(value), digits)
    return 0.0 if abs(rounded) < 10 ** (-digits) else rounded


def _path_direction(dx: float, dy: float) -> str:
    if abs(dx) < 1e-9 and abs(dy) < 1e-9:
        return "stationary"
    if abs(dx) >= abs(dy) * 2:
        return "right" if dx > 0 else "left"
    if abs(dy) >= abs(dx) * 2:
        return "down" if dy > 0 else "up"
    if dx > 0 and dy > 0:
        return "down-right"
    if dx > 0 and dy < 0:
        return "up-right"
    if dx < 0 and dy > 0:
        return "down-left"
    return "up-left"


def _path_length_bucket(length: float) -> str:
    for upper, label in (
        (0.05, "le005"),
        (0.15, "le015"),
        (0.30, "le030"),
        (0.50, "le050"),
    ):
        if length <= upper:
            return label
    return "gt050"


def normalize_motion_path(value: Any) -> dict[str, Any] | None:
    """Reduce a source path to geometry that is stable across object instances."""
    if value is None:
        return None
    tokens = PATH_TOKEN_RE.findall(str(value))
    commands = [token.upper() for token in tokens if token.isalpha()]
    numbers = [float(token) for token in tokens if not token.isalpha()]
    if not commands:
        return {"commands": "", "numbers": [_rounded_number(number) for number in numbers]}
    if commands == ["M", "L"] and len(numbers) >= 4:
        start = numbers[:2]
        end = numbers[2:4]
        start = [
            0.0 if abs(component) < 0.005 else _rounded_number(component)
            for component in start
        ]
        end = [_rounded_number(component) for component in end]
        delta = [end[index] - start[index] for index in range(2)]
        length = math.hypot(delta[0], delta[1])
        return {
            "commands": "ML",
            "start": start,
            "end": end,
            "delta": [_rounded_number(component) for component in delta],
            "direction": _path_direction(delta[0], delta[1]),
            "length": _rounded_number(length),
            "length_bucket": _path_length_bucket(length),
            "start_bucket": (
                "origin"
                if abs(start[0]) < 0.005 and abs(start[1]) < 0.005
                else "offset"
            ),
        }
    return {
        "commands": "".join(commands),
        "numbers": [_rounded_number(number) for number in numbers],
        "direction": "compound",
        "length_bucket": "compound",
        "start_bucket": "compound",
    }


def canonical_behavior_details(
    details: Sequence[Mapping[str, Any]], *, family: bool = False
) -> list[dict[str, Any]]:
    """Remove object-instance identifiers while preserving the animation mechanism."""
    reduced: list[dict[str, Any]] = []
    for source in details:
        detail: dict[str, Any] = {
            "type": source.get("type"),
            "duration_ms": (
                duration_bucket(source.get("duration_ms"))
                if family
                else source.get("duration_ms")
            ),
            "fill": source.get("fill"),
            "speed": source.get("speed"),
            "attributes": sorted(
                str(value) for value in source.get("attributes", []) or []
            ),
        }
        kind = source.get("type")
        if kind == "anim":
            detail["calcmode"] = source.get("calcmode")
            detail["value_type"] = source.get("value_type")
            detail["to"] = _normalized_formula(source.get("to"))
            keyframes: list[dict[str, Any]] = []
            for keyframe in source.get("keyframes", []) or []:
                value = keyframe.get("value") or {}
                keyframes.append(
                    {
                        "time": keyframe.get("time"),
                        "formula": _normalized_formula(keyframe.get("formula")),
                        "value": {
                            "type": value.get("type"),
                            "value": _normalized_formula(value.get("value")),
                        },
                    }
                )
            detail["keyframes"] = keyframes
        elif kind == "animEffect":
            detail["transition"] = source.get("transition")
            detail["filter"] = source.get("filter")
        elif kind == "animMotion":
            path = normalize_motion_path(source.get("path"))
            detail["origin"] = source.get("origin")
            detail["path_edit_mode"] = source.get("path_edit_mode")
            detail["rotation_angle"] = source.get("rotation_angle")
            detail["point_types"] = source.get("point_types")
            detail["has_relative_center"] = source.get("relative_center") is not None
            if family and path is not None:
                detail["path"] = {
                    "commands": path.get("commands"),
                    "direction": path.get("direction"),
                    "length_bucket": path.get("length_bucket"),
                    "start_bucket": path.get("start_bucket"),
                }
            else:
                detail["path"] = path
        elif kind == "animScale":
            detail["from"] = source.get("from")
            detail["to"] = source.get("to")
        elif kind == "animRot":
            detail["by"] = source.get("by")
            detail["from"] = source.get("from")
            detail["to"] = source.get("to")
        elif kind == "set":
            value = source.get("value") or {}
            detail["value"] = {
                "type": value.get("type"),
                "value": _normalized_formula(value.get("value")),
            }
        elif kind == "animClr":
            detail["color"] = source.get("color", [])
        reduced.append(detail)
    return reduced


def custom_effect_name(
    row: Mapping[str, Any], details: Sequence[Mapping[str, Any]]
) -> str | None:
    """Name a source-only custom effect without pretending it is a native preset."""
    if row.get("effect"):
        return None
    behavior_types = {str(item.get("type")) for item in details}
    attributes = {
        attribute
        for item in details
        for attribute in item.get("attributes", [])
    }
    filters = {
        str(item.get("filter"))
        for item in details
        if item.get("type") == "animEffect" and item.get("filter")
    }
    preset_class = row.get("preset_class")
    if preset_class == "path" and "animMotion" in behavior_types:
        paths = [
            normalize_motion_path(item.get("path"))
            for item in details
            if item.get("type") == "animMotion" and item.get("path")
        ]
        directions = {
            str(path.get("direction"))
            for path in paths
            if path is not None and path.get("direction")
        }
        if len(directions) == 1:
            return f"path_custom_{next(iter(directions)).replace('-', '_')}"
        return "path_custom_compound"
    if preset_class == "entr":
        if {"ppt_w", "ppt_h"} <= attributes and "fade" in filters:
            formulas = {
                _normalized_formula(keyframe.get("formula"))
                for item in details
                if item.get("type") == "anim"
                for keyframe in item.get("keyframes", []) or []
                if keyframe.get("formula")
            }
            if any("*" in str(formula) and "(1-$)^" in str(formula) for formula in formulas):
                return "entrance_custom_shrink_fade"
            return "entrance_custom_scale_fade"
        if "animScale" in behavior_types:
            return "entrance_custom_scale"
        if "animRot" in behavior_types:
            return "entrance_custom_rotation"
        if "ppt_x" in attributes and "fade" in filters:
            return "entrance_custom_micro_slide_fade"
        if filters:
            return "entrance_custom_filter"
    if preset_class == "exit":
        if "animMotion" in behavior_types:
            return "exit_custom_path"
        if filters:
            return "exit_custom_filter"
    if preset_class == "emph":
        if "animScale" in behavior_types:
            return "emphasis_custom_scale"
        if "animRot" in behavior_types:
            return "emphasis_custom_rotation"
    return None


def normalize_trigger(value: Any) -> str | None:
    return {
        "clickEffect": "on-click",
        "withEffect": "with-previous",
        "afterEffect": "after-previous",
        "on-click": "on-click",
        "with-previous": "with-previous",
        "after-previous": "after-previous",
    }.get(str(value))


def enrich_rows_with_raw(
    rows: Sequence[Mapping[str, Any]], raw_effects: Sequence[Mapping[str, Any]]
) -> list[dict[str, Any]]:
    """Attach source behavior evidence and stable names for custom effects."""
    remaining = list(range(len(raw_effects)))
    enriched: list[dict[str, Any]] = []
    for row in rows:
        result = dict(row)
        candidates = []
        for raw_index in remaining:
            raw = raw_effects[raw_index]
            if (
                raw.get("preset_class") == row.get("preset_class")
                and raw.get("preset_id") == row.get("preset_id")
                and raw.get("preset_subtype") == row.get("preset_subtype")
                and normalize_trigger(raw.get("node_type"))
                == normalize_trigger(row.get("trigger"))
                and row.get("shape_id") in (raw.get("targets") or [None])
            ):
                candidates.append(raw_index)
        raw_index = candidates[0] if candidates else None
        details: list[dict[str, Any]] = []
        source_timing: dict[str, Any] | None = None
        if raw_index is not None:
            remaining.remove(raw_index)
            raw_effect = raw_effects[raw_index]
            details = list(raw_effect.get("behavior_details") or [])
            source_timing = {
                key: raw_effect.get(key)
                for key in (
                    "id",
                    "node_type",
                    "duration_ms",
                    "repeat_count",
                    "repeat_duration_ms",
                    "auto_reverse",
                    "fill",
                    "restart",
                    "accelerate",
                    "accelerate_raw",
                    "decelerate",
                    "decelerate_raw",
                    "bounce_end",
                    "bounce_end_raw",
                    "filters",
                    "behaviors",
                    "conditions",
                    "ancestor_node_types",
                    "ancestor_delays",
                    "sound_node_count",
                )
            }
        result["behavior_details"] = details
        result["source_timing"] = source_timing
        if source_timing is not None:
            for key in (
                "accelerate",
                "decelerate",
                "bounce_end",
                "restart",
            ):
                if result.get(key) is None:
                    result[key] = source_timing.get(key)
        custom_name = custom_effect_name(result, details)
        if custom_name:
            result["legacy_effect"] = (
                "entrance_custom_scale_fade"
                if custom_name == "entrance_custom_shrink_fade"
                else "entrance_custom_filter"
                if custom_name == "entrance_custom_micro_slide_fade"
                else "path_custom"
                if custom_name.startswith("path_custom")
                else None
            )
            result["effect"] = custom_name
            result["custom_effect"] = True
            result["effect_source"] = "source-authored-custom"
        elif not result.get("effect"):
            result["custom_effect"] = True
            result["effect_source"] = "unresolved-preset"
        else:
            result["custom_effect"] = False
            result["effect_source"] = "native-preset"
        enriched.append(result)
    return enriched


def raw_timing_features(root: etree._Element) -> dict[str, Any]:
    """Capture timing evidence even when the modern preset reader rejects it."""
    carriers = mp.timing_roots(root)
    all_timings = list(root.iter(qn(P_NS, "timing")))
    effects: list[dict[str, Any]] = []
    sequence_counts: Counter[str] = Counter()
    condition_events: Counter[str] = Counter()
    behavior_counts: Counter[str] = Counter()
    media_nodes: Counter[str] = Counter()
    media_details: list[dict[str, Any]] = []
    sound_nodes = 0
    sound_details: list[dict[str, Any]] = []
    builds: list[dict[str, Any]] = []
    for timing in carriers:
        parent_map = {
            child: parent for parent in timing.iter() for child in list(parent)
        }
        for node in timing.iter():
            name = local_name(node)
            if name in {"set", "anim", "animEffect", "animMotion", "animScale", "animRot", "animClr"}:
                behavior_counts[name] += 1
            if name in mp.TIMING_MEDIA_TAGS:
                media_nodes[name] += 1
                media_ctn = next(
                    iter(node.xpath(".//p:cTn[1]", namespaces=mp.NS)), None
                )
                media_node = next(
                    iter(node.xpath("./p:cMediaNode[1]", namespaces=mp.NS)), None
                )
                media_details.append(
                    {
                        "type": name,
                        "attributes": {
                            str(key): str(value)
                            for key, value in node.attrib.items()
                        },
                        "media_node": (
                            {
                                str(key): str(value)
                                for key, value in media_node.attrib.items()
                            }
                            if media_node is not None
                            else None
                        ),
                        "duration_ms": (
                            _numeric(media_ctn.get("dur"))
                            if media_ctn is not None
                            else None
                        ),
                        "repeat_count": (
                            media_ctn.get("repeatCount")
                            if media_ctn is not None
                            else None
                        ),
                        "fill": (
                            media_ctn.get("fill") if media_ctn is not None else None
                        ),
                        "display": (
                            media_ctn.get("display")
                            if media_ctn is not None
                            else None
                        ),
                        "start_conditions": (
                            _direct_conditions(media_ctn)
                            if media_ctn is not None
                            else []
                        ),
                        "end_conditions": (
                            [
                                {
                                    str(key): str(value)
                                    for key, value in condition.attrib.items()
                                }
                                for condition in media_ctn.xpath(
                                    "./p:endCondLst/p:cond", namespaces=mp.NS
                                )
                            ]
                            if media_ctn is not None
                            else []
                        ),
                        "target_ids": sorted(
                            {
                                int(value)
                                for value in node.xpath(
                                    ".//p:spTgt/@spid", namespaces=mp.NS
                                )
                                if str(value).isdigit()
                            }
                        ),
                    }
                )
            if name == "sndTgt":
                sound_nodes += 1
                sound_details.append(
                    {
                        str(key): str(value)
                        for key, value in node.attrib.items()
                    }
                )
            if name == "bldP":
                builds.append({str(key): str(value) for key, value in node.attrib.items()})
        for ctn in timing.iter(qn(P_NS, "cTn")):
            node_type = ctn.get("nodeType")
            if node_type:
                sequence_counts[node_type] += 1
            for condition in _direct_conditions(ctn):
                event = condition.get("evt")
                if event:
                    condition_events[event] += 1
            if not (ctn.get("presetClass") or ctn.get("presetID")):
                continue
            targets = sorted(
                {
                    int(value)
                    for value in ctn.xpath(".//p:spTgt/@spid", namespaces=mp.NS)
                    if str(value).isdigit()
                }
            )
            filters = sorted(
                {
                    str(value)
                    for value in ctn.xpath(".//p:animEffect/@filter", namespaces=mp.NS)
                    if value
                }
            )
            behaviors = Counter(
                local_name(node)
                for node in ctn.iter()
                if local_name(node)
                in {"set", "anim", "animEffect", "animMotion", "animScale", "animRot", "animClr"}
            )
            bounce_values = [
                _numeric(value)
                for value in ctn.xpath(
                    ".//@p14:bounceEnd | .//@p14:presetBounceEnd",
                    namespaces=mp.NS,
                )
            ]
            bounce_values = [value for value in bounce_values if value is not None]
            ancestor_node_types: list[str] = []
            ancestor_delays: list[str] = []
            current = parent_map.get(ctn)
            while current is not None and current is not timing:
                if local_name(current) == "cTn":
                    node_name = current.get("nodeType")
                    if node_name:
                        ancestor_node_types.append(node_name)
                    for condition in _direct_conditions(current):
                        delay = condition.get("delay")
                        if delay is not None:
                            ancestor_delays.append(delay)
                current = parent_map.get(current)
            effects.append(
                {
                    "id": _numeric(ctn.get("id")),
                    "preset_class": ctn.get("presetClass"),
                    "preset_id": _numeric(ctn.get("presetID")),
                    "preset_subtype": _numeric(ctn.get("presetSubtype")),
                    "node_type": node_type,
                    "duration_ms": _numeric(ctn.get("dur")),
                    "repeat_count": _numeric(ctn.get("repeatCount")),
                    "repeat_duration_ms": _numeric(ctn.get("repeatDur")),
                    "auto_reverse": ctn.get("autoRev") == "1",
                    "fill": ctn.get("fill"),
                    "restart": ctn.get("restart"),
                    "accelerate": (
                        _numeric(ctn.get("accel")) / 100000.0
                        if _numeric(ctn.get("accel")) is not None
                        else None
                    ),
                    "accelerate_raw": _numeric(ctn.get("accel")),
                    "decelerate": (
                        _numeric(ctn.get("decel")) / 100000.0
                        if _numeric(ctn.get("decel")) is not None
                        else None
                    ),
                    "decelerate_raw": _numeric(ctn.get("decel")),
                    "bounce_end": (
                        max(bounce_values) / 100000.0 if bounce_values else None
                    ),
                    "bounce_end_raw": max(bounce_values) if bounce_values else None,
                    "targets": targets,
                    "filters": filters,
                    "behaviors": dict(sorted(behaviors.items())),
                    "conditions": _direct_conditions(ctn),
                    "ancestor_node_types": ancestor_node_types,
                    "ancestor_delays": ancestor_delays,
                    "behavior_details": behavior_details(ctn),
                    "sound_node_count": len(
                        ctn.xpath(".//p:sndTgt", namespaces=mp.NS)
                    ),
                }
            )
    timing_xml = b"".join(etree.tostring(node) for node in carriers)
    return {
        "active_carrier_count": len(carriers),
        "timing_element_count": len(all_timings),
        "alternate_timing": len(all_timings) > len(carriers),
        "timing_xml_sha256": hashlib.sha256(timing_xml).hexdigest() if timing_xml else None,
        "effects": effects,
        "sequence_counts": dict(sorted(sequence_counts.items())),
        "condition_events": dict(sorted(condition_events.items())),
        "behavior_counts": dict(sorted(behavior_counts.items())),
        "media_nodes": dict(sorted(media_nodes.items())),
        "media_details": media_details,
        "sound_node_count": sound_nodes,
        "sound_details": sound_details,
        "builds": builds,
    }


def _match_shapes(
    previous: Sequence[Mapping[str, Any]], current: Sequence[Mapping[str, Any]]
) -> tuple[list[tuple[Mapping[str, Any], Mapping[str, Any], str]], list[Mapping[str, Any]], list[Mapping[str, Any]]]:
    remaining_previous = {int(item["id"]): item for item in previous}
    remaining_current = {int(item["id"]): item for item in current}
    matches: list[tuple[Mapping[str, Any], Mapping[str, Any], str]] = []

    def take(previous_id: int, current_id: int, method: str) -> None:
        if previous_id not in remaining_previous or current_id not in remaining_current:
            return
        left = remaining_previous.pop(previous_id)
        right = remaining_current.pop(current_id)
        matches.append((left, right, method))

    def unique_index(items: Iterable[Mapping[str, Any]], key: str) -> dict[Any, list[Mapping[str, Any]]]:
        result: dict[Any, list[Mapping[str, Any]]] = defaultdict(list)
        for item in items:
            value = item.get(key)
            if value not in {None, ""}:
                result[value].append(item)
        return result

    previous_forced = unique_index(remaining_previous.values(), "name")
    current_forced = unique_index(remaining_current.values(), "name")
    for name in sorted(set(previous_forced) & set(current_forced)):
        if not str(name).startswith("!!"):
            continue
        if len(previous_forced[name]) != 1 or len(current_forced[name]) != 1:
            continue
        left = previous_forced[name][0]
        right = current_forced[name][0]
        if left["type"] == right["type"]:
            take(int(left["id"]), int(right["id"]), "forced-name")

    previous_creation = unique_index(remaining_previous.values(), "creation_id")
    current_creation = unique_index(remaining_current.values(), "creation_id")
    for creation_id in sorted(set(previous_creation) & set(current_creation)):
        if len(previous_creation[creation_id]) != 1 or len(current_creation[creation_id]) != 1:
            continue
        left = previous_creation[creation_id][0]
        right = current_creation[creation_id][0]
        if left["type"] == right["type"]:
            take(int(left["id"]), int(right["id"]), "creation-id")

    previous_name = unique_index(remaining_previous.values(), "name")
    current_name = unique_index(remaining_current.values(), "name")
    for name in sorted(set(previous_name) & set(current_name), key=str):
        if len(previous_name[name]) != 1 or len(current_name[name]) != 1:
            continue
        left = previous_name[name][0]
        right = current_name[name][0]
        if left["type"] == right["type"]:
            take(int(left["id"]), int(right["id"]), "exact-name")

    previous_identity = {
        (
            int(item["id"]),
            item["type"],
            item.get("text_hash"),
        ): item
        for item in remaining_previous.values()
    }
    current_identity = {
        (
            int(item["id"]),
            item["type"],
            item.get("text_hash"),
        ): item
        for item in remaining_current.values()
    }
    for identity in sorted(
        set(previous_identity) & set(current_identity),
        key=lambda value: (value[0], value[1], str(value[2])),
    ):
        left = previous_identity[identity]
        right = current_identity[identity]
        take(int(left["id"]), int(right["id"]), "same-id-type-text")

    return (
        matches,
        list(remaining_previous.values()),
        list(remaining_current.values()),
    )


def morph_summary(
    previous: Sequence[Mapping[str, Any]], current: Sequence[Mapping[str, Any]]
) -> dict[str, Any]:
    matches, exited, entered = _match_shapes(previous, current)
    pairs: list[dict[str, Any]] = []
    counts: Counter[str] = Counter()
    directions: Counter[str] = Counter()
    for left, right, method in matches:
        dx = (right["x"] - left["x"]) if None not in (left["x"], right["x"]) else None
        dy = (right["y"] - left["y"]) if None not in (left["y"], right["y"]) else None
        dcx = (right["cx"] - left["cx"]) if None not in (left["cx"], right["cx"]) else None
        dcy = (right["cy"] - left["cy"]) if None not in (left["cy"], right["cy"]) else None
        drot = round(
            float(right["rotation_deg"]) - float(left["rotation_deg"]), 3
        )
        scale_x = (
            float(right["cx"]) / float(left["cx"])
            if left["cx"] not in {None, 0} and right["cx"] is not None
            else None
        )
        scale_y = (
            float(right["cy"]) / float(left["cy"])
            if left["cy"] not in {None, 0} and right["cy"] is not None
            else None
        )
        moved = bool((dx or 0) or (dy or 0))
        scaled = bool((dcx or 0) or (dcy or 0))
        rotated = abs(drot) > 0.001
        flipped = bool(left["flip_h"] != right["flip_h"] or left["flip_v"] != right["flip_v"])
        text_changed = left.get("text_hash") != right.get("text_hash")
        text_style_changed = left.get("text_style_hash") != right.get("text_style_hash")
        style_changed = left.get("style_hash") != right.get("style_hash")
        asset_changed = left.get("asset_hashes") != right.get("asset_hashes")
        hidden_changed = bool(left.get("hidden")) != bool(right.get("hidden"))
        z_order_changed = (
            left.get("z_order") is not None
            and right.get("z_order") is not None
            and left.get("z_order") != right.get("z_order")
        )
        visual_changed = any(
            (
                text_changed,
                text_style_changed,
                style_changed,
                asset_changed,
                hidden_changed,
                z_order_changed,
            )
        )
        if moved:
            counts["moved"] += 1
            horizontal = "right" if (dx or 0) > 0 else "left" if (dx or 0) < 0 else ""
            vertical = "down" if (dy or 0) > 0 else "up" if (dy or 0) < 0 else ""
            directions["+".join(value for value in (horizontal, vertical) if value) or "none"] += 1
        if scaled:
            counts["scaled"] += 1
            if scale_x is not None and scale_y is not None:
                if scale_x > 1.001 or scale_y > 1.001:
                    directions["grow"] += 1
                if scale_x < 0.999 or scale_y < 0.999:
                    directions["shrink"] += 1
        if rotated:
            counts["rotated"] += 1
            directions["rotate-positive" if drot > 0 else "rotate-negative"] += 1
        if flipped:
            counts["flipped"] += 1
        if text_changed:
            counts["text_changed"] += 1
        if text_style_changed:
            counts["text_style_changed"] += 1
        if style_changed:
            counts["style_changed"] += 1
        if asset_changed:
            counts["asset_changed"] += 1
        if hidden_changed:
            counts["hidden_changed"] += 1
        if z_order_changed:
            counts["z_order_changed"] += 1
        if visual_changed:
            counts["visual_changed"] += 1
        pairs.append(
            {
                "from_id": left["id"],
                "to_id": right["id"],
                "from_name": left["name"],
                "to_name": right["name"],
                "type": right["type"],
                "role": right["role"],
                "match": method,
                "dx": dx,
                "dy": dy,
                "dcx": dcx,
                "dcy": dcy,
                "scale_x": round(scale_x, 6) if scale_x is not None else None,
                "scale_y": round(scale_y, 6) if scale_y is not None else None,
                "rotation_delta_deg": drot,
                "rotation_delta_shortest_deg": round(
                    ((drot + 180.0) % 360.0) - 180.0, 3
                ),
                "flip_changed": flipped,
                "text_changed": text_changed,
                "text_style_changed": text_style_changed,
                "style_changed": style_changed,
                "asset_changed": asset_changed,
                "hidden_changed": hidden_changed,
                "z_order_changed": z_order_changed,
                "visual_changed": visual_changed,
                "moved": moved,
                "scaled": scaled,
                "rotated": rotated,
            }
        )
    counts["matched"] = len(matches)
    counts["entered"] = len(entered)
    counts["exited"] = len(exited)
    return {
        "counts": dict(sorted(counts.items())),
        "directions": dict(sorted(directions.items())),
        "pairs": pairs,
        "entered": [
            {"id": item["id"], "name": item["name"], "type": item["type"], "role": item["role"]}
            for item in entered
        ],
        "exited": [
            {"id": item["id"], "name": item["name"], "type": item["type"], "role": item["role"]}
            for item in exited
        ],
    }


def duration_bucket(value: Any) -> str:
    number = _numeric(value)
    if number is None:
        return "unknown"
    for upper, label in (
        (100, "le100"),
        (300, "le300"),
        (600, "le600"),
        (1000, "le1000"),
        (1500, "le1500"),
        (2500, "le2500"),
        (5000, "le5000"),
    ):
        if number <= upper:
            return label
    return "gt5000"


def offset_pattern(offsets: Sequence[int]) -> str:
    unique = sorted(set(offsets))
    if not unique:
        return "none"
    if len(unique) == 1:
        return "simultaneous"
    gaps = [right - left for left, right in zip(unique, unique[1:])]
    if len(set(gaps)) == 1:
        return f"equal-stagger:{gaps[0]}"
    return "staged-irregular"


def row_token(row: Mapping[str, Any], shape_by_id: Mapping[int, Mapping[str, Any]]) -> dict[str, Any]:
    shape = shape_by_id.get(row.get("shape_id"))
    effect = row.get("effect")
    if not effect:
        effect = (
            "raw:"
            f"{row.get('preset_class')}:{row.get('preset_id')}:"
            f"{row.get('preset_subtype')}:{row.get('filter')}"
        )
    token = {
        "effect": effect,
        "preset_class": row.get("preset_class"),
        "preset_id": row.get("preset_id"),
        "preset_subtype": row.get("preset_subtype"),
        "trigger": row.get("trigger"),
        "offset_ms": row.get("offset_ms"),
        "delay_ms": row.get("delay_ms"),
        "duration_ms": row.get("duration_ms"),
        "playback_duration_ms": row.get("playback_duration_ms"),
        "filter": row.get("filter"),
        "role": shape.get("role") if shape else None,
        "shape_type": shape.get("type") if shape else None,
        "options": dict(sorted((row.get("effect_options") or {}).items())),
        "repeat_count": row.get("repeat_count"),
        "repeat_duration_ms": row.get("repeat_duration_ms"),
        "auto_reverse": bool(row.get("auto_reverse")),
        "rewind": bool(row.get("rewind")),
        "accelerate": row.get("accelerate"),
        "decelerate": row.get("decelerate"),
        "bounce_end": row.get("bounce_end"),
        "restart": row.get("restart"),
        "after_effect": row.get("after_effect"),
        "trigger_role": (
            shape_by_id.get(row.get("trigger_shape_id"), {}).get("role")
            if row.get("trigger_shape_id") is not None
            else None
        ),
    }
    if row.get("custom_effect"):
        details = list(row.get("behavior_details", []) or [])
        token["behavior_details"] = canonical_behavior_details(details)
        token["behavior_family"] = canonical_behavior_details(details, family=True)
        token["effect_source"] = row.get("effect_source")
        if row.get("legacy_effect"):
            token["legacy_effect"] = row.get("legacy_effect")
    return token


def timing_signatures(
    rows: Sequence[Mapping[str, Any]],
    raw: Mapping[str, Any],
    inventory: Sequence[Mapping[str, Any]],
) -> dict[str, Any]:
    shape_by_id = {int(item["id"]): item for item in inventory}
    use_rows = list(rows)
    if not use_rows and raw.get("effects"):
        fallback_rows = [
            {
                "shape_id": (effect.get("targets") or [None])[0],
                "effect": None,
                "preset_class": effect.get("preset_class"),
                "preset_id": effect.get("preset_id"),
                "preset_subtype": effect.get("preset_subtype"),
                "filter": (effect.get("filters") or [None])[0],
                "trigger": normalize_trigger(effect.get("node_type")),
                "offset_ms": None,
                "duration_ms": effect.get("duration_ms"),
                "effect_options": {},
                "repeat_count": (
                    effect.get("repeat_count") / 1000.0
                    if effect.get("repeat_count") is not None
                    else None
                ),
                "repeat_duration_ms": effect.get("repeat_duration_ms"),
                "auto_reverse": effect.get("auto_reverse"),
                "rewind": effect.get("fill") == "remove",
                "after_effect": "none",
                "trigger_shape_id": None,
            }
            for effect in raw["effects"]
        ]
        use_rows = enrich_rows_with_raw(fallback_rows, raw["effects"])
    tokens = [row_token(row, shape_by_id) for row in use_rows]
    chains: list[dict[str, Any]] = []
    chain_index: dict[Any, dict[str, Any]] = {}
    for index, (row, token) in enumerate(zip(use_rows, tokens)):
        key = row.get("shape_id")
        if key is None:
            key = f"row-{index}"
        chain = chain_index.get(key)
        if chain is None:
            shape = shape_by_id.get(row.get("shape_id"))
            chain = {
                "shape_id": row.get("shape_id"),
                "role": shape.get("role") if shape else None,
                "shape_type": shape.get("type") if shape else None,
                "first_index": index,
                "rows": [],
            }
            chain_index[key] = chain
            chains.append(chain)
        chain["rows"].append(token)
    exact = [
        {
            "role": chain["role"],
            "shape_type": chain["shape_type"],
            "rows": chain["rows"],
        }
        for chain in chains
    ]
    family_chain_counts: Counter[str] = Counter()
    for chain in chains:
        reduced = []
        for token in chain["rows"]:
            reduced_token = {
                "effect": token["effect"],
                "trigger": token["trigger"],
                "options": token["options"],
                "repeat": token["repeat_count"] is not None,
                "auto_reverse": token["auto_reverse"],
                "rewind": token["rewind"],
                "accelerate": token["accelerate"],
                "decelerate": token["decelerate"],
                "bounce_end": token["bounce_end"],
                "restart": token["restart"],
                "after_effect": token["after_effect"],
            }
            if "behavior_family" in token:
                reduced_token["behavior_family"] = token["behavior_family"]
            reduced.append(reduced_token)
        family_chain_counts[stable_json(reduced)] += 1
    effect_counts = Counter(token["effect"] for token in tokens)
    trigger_counts = Counter(str(token["trigger"]) for token in tokens)
    duration_counts = Counter(duration_bucket(token["duration_ms"]) for token in tokens)
    offsets = [
        int(token["offset_ms"])
        for token in tokens
        if isinstance(token.get("offset_ms"), int)
    ]
    family = {
        "chains": dict(sorted(family_chain_counts.items())),
        "effects": dict(sorted(effect_counts.items())),
        "triggers": dict(sorted(trigger_counts.items())),
        "durations": dict(sorted(duration_counts.items())),
        "offset_pattern": offset_pattern(offsets),
        "chain_count": len(chains),
        "compound_chain_count": sum(1 for chain in chains if len(chain["rows"]) > 1),
        "interactive_row_count": sum(
            1 for row in use_rows if row.get("trigger_shape_id") is not None
        ),
        "repeat_row_count": sum(1 for token in tokens if token["repeat_count"] is not None),
        "auto_reverse_row_count": sum(1 for token in tokens if token["auto_reverse"]),
        "rewind_row_count": sum(1 for token in tokens if token["rewind"]),
    }
    return {
        "row_count": len(tokens),
        "chain_count": len(chains),
        "exact": exact,
        "exact_id": digest(exact),
        "family": family,
        "family_id": digest(family),
    }


def morph_signature(summary: Mapping[str, Any] | None) -> dict[str, Any] | None:
    if summary is None:
        return None
    counts = summary["counts"]
    directions = summary["directions"]
    reduced = {
        "matched": counts.get("matched", 0),
        "moved": counts.get("moved", 0),
        "scaled": counts.get("scaled", 0),
        "rotated": counts.get("rotated", 0),
        "flipped": counts.get("flipped", 0),
        "text_changed": counts.get("text_changed", 0),
        "text_style_changed": counts.get("text_style_changed", 0),
        "style_changed": counts.get("style_changed", 0),
        "asset_changed": counts.get("asset_changed", 0),
        "hidden_changed": counts.get("hidden_changed", 0),
        "z_order_changed": counts.get("z_order_changed", 0),
        "visual_changed": counts.get("visual_changed", 0),
        "entered": counts.get("entered", 0),
        "exited": counts.get("exited", 0),
        "directions": directions,
        "roles": dict(
            sorted(
                Counter(
                    pair["role"] or "unknown"
                    for pair in summary["pairs"]
                    if pair["moved"]
                    or pair["scaled"]
                    or pair["rotated"]
                    or pair["flip_changed"]
                    or pair["visual_changed"]
                ).items()
            )
        ),
    }
    return {"value": reduced, "id": digest(reduced)}


def transition_signature(transition: Mapping[str, Any]) -> dict[str, Any]:
    reduced = {
        "effect": transition.get("effect"),
        "duration_bucket": duration_bucket(transition.get("duration_ms")),
        "options": dict(sorted((transition.get("effect_options") or {}).items())),
        "advance_on_click": transition.get("advance_on_click"),
        "auto_advance": transition.get("advance_after_ms") is not None,
        "fallback_effect": transition.get("fallback_effect"),
    }
    return {"value": reduced, "id": digest(reduced)}


def static_signature(inventory: Sequence[Mapping[str, Any]]) -> dict[str, Any]:
    top_level = [item for item in inventory if item["top_level"]]
    reduced = {
        "top_level_count": len(top_level),
        "all_shape_count": len(inventory),
        "roles": dict(sorted(Counter(item["role"] for item in top_level).items())),
        "types": dict(sorted(Counter(item["type"] for item in top_level).items())),
        "text_shapes": sum(1 for item in top_level if item["has_text"]),
        "full_bleed": sum(1 for item in top_level if item["full_bleed"]),
        "rotated": sum(1 for item in top_level if abs(float(item["rotation_deg"])) > 0.001),
    }
    return {"value": reduced, "id": digest(reduced)}


def extract_file(file_entry: Mapping[str, Any]) -> dict[str, Any]:
    path = Path(file_entry["absolute_path"])
    try:
        package = zipfile.ZipFile(path)
    except (OSError, zipfile.BadZipFile) as exc:
        return {
            "file": dict(file_entry),
            "parse_status": "invalid-package",
            "error": str(exc),
            "slides": [],
            "morph_edges": [],
        }
    with package:
        try:
            refs = mp.resolve_slide_parts(package)
            presentation = mp.parse_xml(package.read("ppt/presentation.xml"))
            size = presentation.find(qn(P_NS, "sldSz"))
            slide_size = (
                {"cx": int(size.get("cx")), "cy": int(size.get("cy"))}
                if size is not None
                else None
            )
        except Exception as exc:  # malformed package structure is evidence too
            return {
                "file": dict(file_entry),
                "parse_status": "invalid-presentation",
                "error": str(exc),
                "slides": [],
                "morph_edges": [],
            }
        slides: list[dict[str, Any]] = []
        inventories: list[list[dict[str, Any]]] = []
        asset_cache: dict[str, str] = {}
        for ref in refs:
            try:
                root = mp.parse_xml(package.read(ref["part"]))
                inspected = mp.inspect_slide(root, ref)
                notes = mp.slide_notes_text(package, ref)
                inventory = all_shape_inventory(
                    root,
                    slide_size,
                    package=package,
                    part=ref["part"],
                    asset_cache=asset_cache,
                )
                raw = raw_timing_features(root)
                inspected["rows"] = enrich_rows_with_raw(
                    inspected["rows"], raw["effects"]
                )
                timing = timing_signatures(inspected["rows"], raw, inventory)
                transition = inspected["transition"]
                record = {
                    "slide": ref["slide"],
                    "part": ref["part"],
                    "hidden_slide": root.get("show") in {"0", "false"},
                    "shape_count": inspected["shape_count"],
                    "inventory_count": len(inventory),
                    "timing_present": inspected["timing_present"],
                    "effect_count": inspected["effect_count"],
                    "parse_mode": inspected.get("parse_mode", "none"),
                    "reader_warning": inspected.get("reader_warning"),
                    "reader_errors": inspected.get("reader_errors", []),
                    "fallback_row_count": sum(
                        1 for row in inspected["rows"] if row.get("fallback_parse")
                    ),
                    "media_timing": inspected["media_timing"],
                    "transition": transition,
                    "transition_signature": transition_signature(transition),
                    "rows": inspected["rows"],
                    "raw_timing": raw,
                    "timing_signature": timing,
                    "static_signature": static_signature(inventory),
                    "shapes": inventory,
                    "notes_length": len(notes),
                    "notes_hash": text_digest(notes) if notes else None,
                }
                slides.append(record)
                inventories.append(inventory)
            except Exception as exc:
                slides.append(
                    {
                        "slide": ref["slide"],
                        "part": ref["part"],
                        "hidden_slide": False,
                        "slide_error": str(exc),
                        "shape_count": 0,
                        "inventory_count": 0,
                        "timing_present": False,
                        "effect_count": 0,
                        "parse_mode": "slide-error",
                        "reader_warning": None,
                        "reader_errors": [],
                        "fallback_row_count": 0,
                        "media_timing": [],
                        "transition": {"effect": None, "parse_warning": str(exc)},
                        "transition_signature": transition_signature(
                            {"effect": None, "parse_warning": str(exc)}
                        ),
                        "rows": [],
                        "raw_timing": {},
                        "timing_signature": {
                            "row_count": 0,
                            "chain_count": 0,
                            "exact": [],
                            "exact_id": digest([]),
                            "family": {},
                            "family_id": digest({}),
                        },
                        "static_signature": static_signature([]),
                        "shapes": [],
                        "notes_length": 0,
                        "notes_hash": None,
                    }
                )
                inventories.append([])
        morph_edges: list[dict[str, Any]] = []
        for index in range(1, len(slides)):
            current = slides[index]
            if current["transition"].get("effect") != "morph":
                continue
            summary = morph_summary(inventories[index - 1], inventories[index])
            signature = morph_signature(summary)
            edge_id = (
                f"{file_entry['file_id']}:m{index:04d}-{index + 1:04d}"
            )
            edge = {
                "edge_id": edge_id,
                "file_id": file_entry["file_id"],
                "from_slide": index,
                "to_slide": index + 1,
                "duration_ms": current["transition"].get("duration_ms"),
                "effect_options": current["transition"].get("effect_options", {}),
                "summary": summary,
                "signature": signature,
            }
            morph_edges.append(edge)
            slides[index - 1]["morph_out"] = {
                "edge_id": edge_id,
                "to_slide": index + 1,
                "signature": signature,
                "counts": summary["counts"],
            }
            current["morph_in"] = {
                "edge_id": edge_id,
                "from_slide": index,
                "signature": signature,
                "counts": summary["counts"],
            }
        for slide in slides:
            timing_present = bool(
                slide["timing_present"]
                and (
                    slide["rows"]
                    or slide["raw_timing"].get("effects")
                )
            )
            has_morph = bool(slide.get("morph_in") or slide.get("morph_out"))
            transition_effect = slide["transition"].get("effect")
            has_transition = transition_effect not in {None, "none"}
            has_media = bool(
                slide["media_timing"] or slide["raw_timing"].get("media_nodes")
            )
            engines = []
            if timing_present:
                engines.append("timing")
            if has_morph:
                engines.append("morph")
            if has_transition:
                engines.append("transition")
            if has_media:
                engines.append("media")
            if not engines:
                engines.append("static")
            slide["engines"] = engines
            family = {
                "engines": engines,
                "hidden_slide": bool(slide.get("hidden_slide")),
                "timing_family": slide["timing_signature"]["family"],
                "transition": slide["transition_signature"]["value"],
                "morph_in": (
                    slide["morph_in"]["signature"]["value"]
                    if slide.get("morph_in")
                    else None
                ),
                "morph_out": (
                    slide["morph_out"]["signature"]["value"]
                    if slide.get("morph_out")
                    else None
                ),
                "media": bool(has_media),
                "reader_warning": bool(slide.get("reader_warning")),
            }
            exact = {
                "engines": engines,
                "hidden_slide": bool(slide.get("hidden_slide")),
                "timing_exact": slide["timing_signature"]["exact"],
                "transition": slide["transition_signature"]["value"],
                "morph_in": (
                    slide["morph_in"]["signature"]["id"]
                    if slide.get("morph_in")
                    else None
                ),
                "morph_out": (
                    slide["morph_out"]["signature"]["id"]
                    if slide.get("morph_out")
                    else None
                ),
                "media": bool(has_media),
                "reader_warning": slide.get("reader_warning"),
            }
            slide["page_family"] = family
            slide["page_family_id"] = digest(family)
            slide["page_exact"] = exact
            slide["page_exact_id"] = digest(exact)
        return {
            "file": dict(file_entry),
            "parse_status": "parsed",
            "error": None,
            "slide_size": slide_size,
            "slide_count": len(slides),
            "slides": slides,
            "morph_edges": morph_edges,
        }


def load_cached_file(cache_root: Path, sha256: str) -> dict[str, Any] | None:
    path = cache_root / f"v{CACHE_SCHEMA_VERSION}-{sha256}.json"
    if not path.is_file():
        return None
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return None


def save_cached_file(cache_root: Path, sha256: str, value: Mapping[str, Any]) -> None:
    write_json(cache_root / f"v{CACHE_SCHEMA_VERSION}-{sha256}.json", value)


def file_record(entry: Mapping[str, Any]) -> dict[str, Any]:
    return {
        "file_id": entry["file_id"],
        "source": entry["source"],
        "path": entry["path"],
        "size": entry["size"],
        "sha256": entry.get("sha256"),
        "canonical_file_id": entry.get("canonical_file_id"),
        "duplicate_of": entry.get("duplicate_of"),
        "kind": source_kind(entry["path"]),
        "parse_status": entry.get("parse_status"),
        "slide_count": entry.get("slide_count"),
        "error": entry.get("error"),
    }


def slide_ledger_record(
    file_entry: Mapping[str, Any],
    slide: Mapping[str, Any],
    canonical_file_id: str,
    canonical_slide: int,
) -> dict[str, Any]:
    return {
        "file_id": file_entry["file_id"],
        "path": file_entry["path"],
        "source": file_entry["source"],
        "canonical_file_id": canonical_file_id,
        "canonical_slide": canonical_slide,
        "duplicate_file": file_entry["file_id"] != canonical_file_id,
        "slide": slide["slide"],
        "part": slide["part"],
        "hidden_slide": bool(slide.get("hidden_slide")),
        "slide_error": slide.get("slide_error"),
        "engines": slide["engines"],
        "shape_count": slide["shape_count"],
        "inventory_count": slide["inventory_count"],
        "timing_present": slide["timing_present"],
        "effect_count": slide["effect_count"],
        "parse_mode": slide.get("parse_mode", "none"),
        "reader_warning": slide.get("reader_warning"),
        "reader_errors": slide.get("reader_errors", []),
        "fallback_row_count": slide["fallback_row_count"],
        "media_timing": slide["media_timing"],
        "transition": slide["transition"],
        "timing_exact_id": slide["timing_signature"]["exact_id"],
        "timing_family_id": slide["timing_signature"]["family_id"],
        "page_exact_id": slide["page_exact_id"],
        "page_family_id": slide["page_family_id"],
        "static_signature_id": slide["static_signature"]["id"],
        "morph_in": slide.get("morph_in"),
        "morph_out": slide.get("morph_out"),
        "notes_length": slide["notes_length"],
        "notes_hash": slide["notes_hash"],
        "rows": slide["rows"],
        "raw_timing": slide["raw_timing"],
        "timing_signature": slide["timing_signature"],
        "static_signature": slide["static_signature"],
        "shapes": slide["shapes"],
        "page_family": slide["page_family"],
        "page_exact": slide["page_exact"],
    }


def cluster_records(records: Sequence[Mapping[str, Any]], key: str) -> list[dict[str, Any]]:
    grouped: dict[str, list[Mapping[str, Any]]] = defaultdict(list)
    for record in records:
        grouped[str(record[key])].append(record)
    clusters = []
    for cluster_id, members in grouped.items():
        clusters.append(
            {
                "cluster_id": cluster_id,
                "count": len(members),
                "sources": dict(sorted(Counter(item["source"] for item in members).items())),
                "files": len({item["file_id"] for item in members}),
                "examples": [
                    {
                        "file_id": item["file_id"],
                        "path": item["path"],
                        "slide": item["slide"],
                    }
                    for item in members[:12]
                ],
                "member_refs": [
                    {
                        "file_id": item["file_id"],
                        "slide": item["slide"],
                    }
                    for item in members
                ],
            }
        )
    clusters.sort(key=lambda item: (-item["count"], item["cluster_id"]))
    return clusters


def build_clusters(slides: Sequence[Mapping[str, Any]], edges: Sequence[Mapping[str, Any]]) -> dict[str, Any]:
    canonical_slides = [item for item in slides if not item["duplicate_file"]]
    exact = cluster_records(canonical_slides, "page_exact_id")
    family = cluster_records(canonical_slides, "page_family_id")
    timing_exact = cluster_records(canonical_slides, "timing_exact_id")
    timing_family = cluster_records(canonical_slides, "timing_family_id")
    edge_groups: dict[str, list[Mapping[str, Any]]] = defaultdict(list)
    for edge in edges:
        edge_groups[str(edge["signature"]["id"])].append(edge)
    morph_clusters = []
    for signature_id, members in edge_groups.items():
        morph_clusters.append(
            {
                "cluster_id": signature_id,
                "count": len(members),
                "sources": dict(sorted(Counter(item["source"] for item in members).items())),
                "files": len({item["file_id"] for item in members}),
                "examples": [
                    {
                        "file_id": item["file_id"],
                        "path": item["path"],
                        "from_slide": item["from_slide"],
                        "to_slide": item["to_slide"],
                    }
                    for item in members[:12]
                ],
                "member_refs": [
                    {
                        "file_id": item["file_id"],
                        "from_slide": item["from_slide"],
                        "to_slide": item["to_slide"],
                    }
                    for item in members
                ],
                "signature": members[0]["signature"]["value"],
            }
        )
    morph_clusters.sort(key=lambda item: (-item["count"], item["cluster_id"]))
    return {
        "page_exact": exact,
        "page_family": family,
        "timing_exact": timing_exact,
        "timing_family": timing_family,
        "morph_edges": morph_clusters,
    }


def scan(output: Path, cache_root: Path, use_cache: bool) -> dict[str, Any]:
    files, excluded = discover_entries()
    previous_hashes: dict[str, tuple[int, str]] = {}
    previous_files_path = output / "files.jsonl"
    if previous_files_path.is_file():
        try:
            for item in load_jsonl(previous_files_path):
                if item.get("sha256"):
                    previous_hashes[str(item["path"])] = (
                        int(item["size"]),
                        str(item["sha256"]),
                    )
        except (OSError, ValueError, json.JSONDecodeError):
            previous_hashes = {}
    by_hash: dict[str, str] = {}
    for entry in files:
        previous = previous_hashes.get(entry["path"])
        if previous is not None and previous[0] == int(entry["size"]):
            entry["sha256"] = previous[1]
        else:
            entry["sha256"] = sha256_file(Path(entry["absolute_path"]))
        canonical = by_hash.setdefault(entry["sha256"], entry["file_id"])
        entry["canonical_file_id"] = canonical
        entry["duplicate_of"] = canonical if canonical != entry["file_id"] else None

    parsed_by_file_id: dict[str, dict[str, Any]] = {}
    for entry in files:
        if entry["duplicate_of"]:
            continue
        cached = load_cached_file(cache_root, entry["sha256"]) if use_cache else None
        if cached is not None:
            parsed = cached
            parsed["file"] = dict(entry)
            parsed["cache_hit"] = True
        else:
            parsed = extract_file(entry)
            parsed["cache_hit"] = False
            save_cached_file(cache_root, entry["sha256"], parsed)
        parsed_by_file_id[entry["file_id"]] = parsed

    file_rows: list[dict[str, Any]] = []
    slide_rows: list[dict[str, Any]] = []
    edge_rows: list[dict[str, Any]] = []
    for entry in files:
        canonical_id = entry["canonical_file_id"]
        parsed = parsed_by_file_id[canonical_id]
        entry["parse_status"] = parsed["parse_status"]
        entry["slide_count"] = parsed.get("slide_count", 0)
        entry["error"] = parsed.get("error")
        file_rows.append(file_record(entry))
        for slide in parsed["slides"]:
            slide_rows.append(
                slide_ledger_record(
                    entry,
                    slide,
                    canonical_id,
                    int(slide["slide"]),
                )
            )
        if entry["file_id"] == canonical_id:
            for edge in parsed["morph_edges"]:
                edge_rows.append(
                    {
                        **edge,
                        "path": entry["path"],
                        "source": entry["source"],
                        "duplicate_paths": [
                            item["path"]
                            for item in files
                            if item["canonical_file_id"] == canonical_id
                            and item["file_id"] != canonical_id
                        ],
                    }
                )

    clusters = build_clusters(slide_rows, edge_rows)
    engine_counts = Counter(
        engine for slide in slide_rows for engine in slide["engines"]
    )
    parse_counts = Counter(item["parse_status"] for item in file_rows)
    manifest = {
        "version": 1,
        "source_roots": [
            {"source": source, "path": relative_path(root)}
            for source, root in SOURCE_ROOTS
        ],
        "file_path_count": len(file_rows),
        "unique_hash_count": len(by_hash),
        "duplicate_path_count": sum(1 for item in file_rows if item["duplicate_of"]),
        "excluded_path_count": len(excluded),
        "slide_path_count": len(slide_rows),
        "canonical_slide_count": sum(
            1 for item in slide_rows if not item["duplicate_file"]
        ),
        "morph_edge_count": len(edge_rows),
        "parse_status": dict(sorted(parse_counts.items())),
        "engine_slide_counts": dict(sorted(engine_counts.items())),
        "cluster_counts": {
            key: len(value) for key, value in clusters.items()
        },
        "files": {
            "path": "files.jsonl",
            "records": len(file_rows),
        },
        "slides": {
            "path": "slides.jsonl",
            "records": len(slide_rows),
        },
        "morph_edges": {
            "path": "morph-edges.jsonl",
            "records": len(edge_rows),
        },
        "excluded": {
            "path": "excluded.jsonl",
            "records": len(excluded),
        },
        "clusters": {
            "path": "clusters.json",
        },
    }
    output.mkdir(parents=True, exist_ok=True)
    write_jsonl(output / "files.jsonl", file_rows)
    write_jsonl(output / "slides.jsonl", slide_rows)
    write_jsonl(output / "morph-edges.jsonl", edge_rows)
    write_jsonl(output / "excluded.jsonl", excluded)
    write_json(output / "clusters.json", clusters)
    write_json(output / "manifest.json", manifest)
    return manifest


def load_jsonl(path: Path) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []
    with path.open("r", encoding="utf-8") as handle:
        for line in handle:
            line = line.strip()
            if line:
                records.append(json.loads(line))
    return records


def summarize(output: Path) -> dict[str, Any]:
    manifest = json.loads((output / "manifest.json").read_text(encoding="utf-8"))
    slides = load_jsonl(output / "slides.jsonl")
    files = load_jsonl(output / "files.jsonl")
    by_source: dict[str, Counter[str]] = defaultdict(Counter)
    for slide in slides:
        by_source[slide["source"]]["slides"] += 1
        by_source[slide["source"]]["timing"] += "timing" in slide["engines"]
        by_source[slide["source"]]["morph"] += "morph" in slide["engines"]
        by_source[slide["source"]]["transition"] += "transition" in slide["engines"]
        by_source[slide["source"]]["media"] += "media" in slide["engines"]
        by_source[slide["source"]]["static"] += slide["engines"] == ["static"]
        by_source[slide["source"]]["reader_warning"] += bool(slide["reader_warning"])
        by_source[slide["source"]]["slide_error"] += bool(slide["slide_error"])
    file_by_source: dict[str, Counter[str]] = defaultdict(Counter)
    for item in files:
        file_by_source[item["source"]]["files"] += 1
        file_by_source[item["source"]]["slides"] += int(item["slide_count"] or 0)
        file_by_source[item["source"]]["duplicates"] += bool(item["duplicate_of"])
        file_by_source[item["source"]]["invalid"] += item["parse_status"] != "parsed"
    report = {
        "manifest": manifest,
        "files_by_source": {
            source: dict(sorted(counter.items()))
            for source, counter in sorted(file_by_source.items())
        },
        "slides_by_source": {
            source: dict(sorted(counter.items()))
            for source, counter in sorted(by_source.items())
        },
    }
    write_json(output / "summary.json", report)
    return report


def verify(output: Path) -> list[str]:
    problems: list[str] = []
    manifest_path = output / "manifest.json"
    if not manifest_path.is_file():
        return ["manifest.json is missing"]
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    files = load_jsonl(output / "files.jsonl")
    slides = load_jsonl(output / "slides.jsonl")
    edges = load_jsonl(output / "morph-edges.jsonl")
    excluded = load_jsonl(output / "excluded.jsonl")
    if len(files) != manifest["file_path_count"]:
        problems.append("file ledger count does not match manifest")
    if len(slides) != manifest["slide_path_count"]:
        problems.append("slide ledger count does not match manifest")
    if len(edges) != manifest["morph_edge_count"]:
        problems.append("morph edge count does not match manifest")
    if len(excluded) != manifest["excluded_path_count"]:
        problems.append("excluded path count does not match manifest")
    file_ids = {item["file_id"] for item in files}
    if len(file_ids) != len(files):
        problems.append("file ids are not unique")
    expected_slides = sum(int(item["slide_count"] or 0) for item in files)
    if expected_slides != len(slides):
        problems.append(
            f"slide ledger has {len(slides)} rows but files declare {expected_slides}"
        )
    seen: set[tuple[str, int]] = set()
    for slide in slides:
        key = (slide["file_id"], int(slide["slide"]))
        if key in seen:
            problems.append(f"duplicate slide ledger key: {key}")
        seen.add(key)
        if slide["file_id"] not in file_ids:
            problems.append(f"slide references unknown file id: {slide['file_id']}")
        if slide["canonical_file_id"] not in file_ids:
            problems.append(
                f"slide references unknown canonical file id: {slide['canonical_file_id']}"
            )
    for edge in edges:
        if edge["file_id"] not in file_ids:
            problems.append(f"morph edge references unknown file id: {edge['file_id']}")
    return problems


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="animation_corpus.py",
        description="Extract, fingerprint, cluster, and audit the full PPT animation corpus.",
    )
    sub = parser.add_subparsers(dest="command", required=True)
    scan_parser = sub.add_parser("scan", help="scan every PPTX path and write the ledger")
    scan_parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    scan_parser.add_argument("--cache", type=Path, default=DEFAULT_CACHE)
    scan_parser.add_argument("--no-cache", action="store_true")
    summarize_parser = sub.add_parser("summarize", help="write a compact source summary")
    summarize_parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    verify_parser = sub.add_parser("verify", help="verify ledger consistency")
    verify_parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    return parser


def main() -> int:
    args = build_parser().parse_args()
    if args.command == "scan":
        manifest = scan(args.output.resolve(), args.cache.resolve(), not args.no_cache)
        print(json.dumps(manifest, ensure_ascii=False, indent=2))
        return 0
    if args.command == "summarize":
        print(json.dumps(summarize(args.output.resolve()), ensure_ascii=False, indent=2))
        return 0
    if args.command == "verify":
        problems = verify(args.output.resolve())
        if problems:
            print("FAIL")
            for problem in problems:
                print(f"- {problem}")
            return 1
        print("OK")
        return 0
    raise AssertionError(f"unhandled command: {args.command}")


if __name__ == "__main__":
    sys.exit(main())
