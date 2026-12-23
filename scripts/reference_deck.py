#!/usr/bin/env python3
"""Dissect a reference PPTX into an imitation blueprint (structure, layers, motion, logic).

This module combines the template slot analyzer (`pptx_decks`) and the native
motion inspector (`motion_ppt`) with raw OOXML z-order/group traversal. It does
not modify the source deck. `backup_source` and `imitate_in_place` implement the
mandatory backup-before-modify workflow.
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import sys
import zipfile
from collections import Counter
from collections.abc import Mapping
from datetime import datetime
from pathlib import Path
from typing import Any

from lxml import etree

SKILL_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(SKILL_ROOT / "scripts"))

import motion_ppt as motion  # noqa: E402
import pptx_decks as decks  # noqa: E402

NS = motion.NS
EMU_PER_INCH = 914400
SECTION_TOKENS = ("第一部分", "第二部分", "第三部分", "第", "chapter", "part ", "section ")


class ReferenceError(ValueError):
    """Raised when a reference deck cannot be analyzed or safely modified."""


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with Path(path).open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def backup_source(path: Path, backup_dir: Path | None = None) -> dict[str, Any]:
    """Create a verified backup before any in-place modification."""
    path = Path(path).expanduser().resolve()
    if not path.is_file():
        raise ReferenceError(f"source PPTX not found: {path}")
    original_sha = sha256_file(path)
    target_dir = (backup_dir or path.parent / "backup").expanduser().resolve()
    target_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    dest = target_dir / f"{path.stem}.{stamp}{path.suffix}"
    index = 1
    while dest.exists():
        dest = target_dir / f"{path.stem}.{stamp}-{index}{path.suffix}"
        index += 1
    shutil.copy2(path, dest)
    backup_sha = sha256_file(dest)
    if backup_sha != original_sha:
        dest.unlink(missing_ok=True)
        raise ReferenceError("backup verification failed; refusing to modify the source deck")
    return {
        "ok": True,
        "source": str(path),
        "backup": str(dest),
        "sha256": original_sha,
        "verified": True,
    }


def _local(tag: str) -> str:
    return etree.QName(tag).localname if isinstance(tag, str) else ""


def _num(value: str | None, default: float = 0.0) -> float:
    try:
        return float(value or default)
    except (TypeError, ValueError):
        return default


def _box_from_xfrm(xfrm: etree._Element | None) -> tuple[float, float, float, float] | None:
    if xfrm is None:
        return None
    off = xfrm.find(f"{{{NS['a']}}}off")
    ext = xfrm.find(f"{{{NS['a']}}}ext")
    if off is None or ext is None:
        return None
    return (
        _num(off.get("x")) / EMU_PER_INCH,
        _num(off.get("y")) / EMU_PER_INCH,
        _num(ext.get("cx")) / EMU_PER_INCH,
        _num(ext.get("cy")) / EMU_PER_INCH,
    )


def _shape_node_info(node: etree._Element, z: int, depth: int, parent: str | None) -> dict[str, Any]:
    kind = _local(node.tag)
    nv = None
    for tag in ("nvSpPr", "nvPicPr", "nvGraphicFramePr", "nvGrpSpPr", "nvCxnSpPr"):
        nv = node.find(f"{{{NS['p']}}}{tag}")
        if nv is not None:
            break
    cnv = nv.find(f"{{{NS['p']}}}cNvPr") if nv is not None else None
    shape_id = int(cnv.get("id", "0")) if cnv is not None else 0
    name = str(cnv.get("name") or kind) if cnv is not None else kind
    xfrm = node.find(f"{{{NS['p']}}}spPr/{{{NS['a']}}}xfrm")
    if xfrm is None:
        xfrm = node.find(f"{{{NS['p']}}}grpSpPr/{{{NS['a']}}}xfrm")
    if xfrm is None:
        xfrm = node.find(f"{{{NS['p']}}}xfrm")
    box = _box_from_xfrm(xfrm)
    texts = [str(item.text or "") for item in node.findall(f".//{{{NS['a']}}}t")]
    text = re.sub(r"\s+", " ", " ".join(texts)).strip()
    fills = sorted({str(item.get("val")) for item in node.findall(
        f"{{{NS['p']}}}spPr/{{{NS['a']}}}solidFill/{{{NS['a']}}}srgbClr"
    )})
    sp_pr = node.find(f"{{{NS['p']}}}spPr")
    fill_kind = "none"
    if sp_pr is not None:
        for tag in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"):
            if sp_pr.find(f"{{{NS['a']}}}{tag}") is not None:
                fill_kind = "none" if tag == "noFill" else tag.replace("Fill", "")
                break
        else:
            # python-pptx auto-shapes and many templates use p:style/a:fillRef (theme fill).
            style = node.find(f"{{{NS['p']}}}style")
            if style is not None and style.find(f"{{{NS['a']}}}fillRef") is not None:
                fill_kind = "theme"
    return {
        "z": z,
        "depth": depth,
        "parent": parent,
        "id": shape_id,
        "name": name,
        "kind": kind,
        "box_in": [round(value, 3) for value in box] if box else None,
        "coord_space": "group" if depth > 0 else "slide",
        "text": text[:80],
        "fills": fills,
        "fill_kind": fill_kind,
        "is_group": kind == "grpSp",
    }


def _overlap_ratio(a: list[float], b: list[float]) -> float:
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    if min(aw, ah, bw, bh) <= 0:
        return 0.0
    ix = max(0.0, min(ax + aw, bx + bw) - max(ax, bx))
    iy = max(0.0, min(ay + ah, by + bh) - max(ay, by))
    return (ix * iy) / max(1e-6, min(aw * ah, bw * bh))


def _layer_relations(items: list[dict[str, Any]]) -> dict[str, Any]:
    """Derive occlusion and text-companion hints from z-order and geometry."""
    absolute = [item for item in items if item["box_in"] and item["coord_space"] == "slide"]
    occlusions: list[dict[str, Any]] = []
    for upper in absolute:
        if upper["is_group"] or upper["fill_kind"] != "none":
            for lower in absolute:
                if lower["id"] == upper["id"] or lower["z"] >= upper["z"]:
                    continue
                if _overlap_ratio(upper["box_in"], lower["box_in"]) >= 0.6:
                    occlusions.append({
                        "above": upper["name"], "below": lower["name"],
                        "ratio": round(_overlap_ratio(upper["box_in"], lower["box_in"]), 2),
                        "kind": "background" if upper["box_in"][2] * upper["box_in"][3] > 60 else "occlusion",
                    })
    texts = [item for item in absolute if item["text"] and not item["is_group"]]
    companions: list[dict[str, Any]] = []
    for text_item in texts:
        tx, ty, tw, th = text_item["box_in"]
        nearby = []
        for shape in absolute:
            if shape["id"] == text_item["id"] or shape["text"] or shape["is_group"]:
                continue
            sx, sy, sw, sh = shape["box_in"]
            cx, cy = tx + tw / 2, ty + th / 2
            if (sx - 0.35 <= cx <= sx + sw + 0.35) and (sy - 0.35 <= cy <= sy + sh + 0.35):
                nearby.append(shape["name"])
        if nearby:
            companions.append({
                "text": text_item["name"],
                "companions": nearby[:6],
                "rule": "同拍入场，避免框先亮、字后到",
            })
    return {"occlusions": occlusions[:12], "companion_hints": companions[:10]}


def read_layer_tree(path: Path) -> list[dict[str, Any]]:
    """Return z-ordered shape trees and layer relations for every slide."""
    result: list[dict[str, Any]] = []
    with zipfile.ZipFile(path) as package:
        refs = motion.resolve_slide_parts(package)
        for ref in refs:
            root = motion.parse_xml(package.read(ref["part"]))
            tree = root.find(f"{{{NS['p']}}}cSld/{{{NS['p']}}}spTree")
            items: list[dict[str, Any]] = []
            if tree is not None:
                counter = [0]

                def walk(container: etree._Element, depth: int, parent: str | None) -> None:
                    for node in list(container):
                        local = _local(node.tag)
                        if local in {"nvGrpSpPr", "grpSpPr"}:
                            continue
                        if local not in {"sp", "grpSp", "pic", "graphicFrame", "cxnSp", "contentPart"}:
                            continue
                        counter[0] += 1
                        info = _shape_node_info(node, counter[0], depth, parent)
                        items.append(info)
                        if local == "grpSp":
                            walk(node, depth + 1, info["name"])

                walk(tree, 0, None)
            relations = _layer_relations(items)
            result.append({
                "slide": ref["slide"],
                "top_level_count": sum(1 for item in items if item["depth"] == 0),
                "group_count": sum(1 for item in items if item["is_group"]),
                "z_order": items,
                **relations,
            })
    return result


def _clusters(detail: dict[str, Any], layers: list[dict[str, Any]]) -> list[dict[str, Any]]:
    groups: dict[str, list[int]] = {}
    for page, layer in zip(detail.get("pages", []), layers):
        number = int(page["slide_number"])
        kinds = "|".join(item["kind"] for item in layer["z_order"] if item["depth"] == 0)
        signature = f"{page['role']}:{layer['top_level_count']}:{kinds[:90]}"
        groups.setdefault(signature, []).append(number)
    families = [
        {"signature": signature, "members": numbers, "representative": numbers[0]}
        for signature, numbers in sorted(groups.items(), key=lambda item: -len(item[1]))
    ]
    return families


def _logic_flow(detail: dict[str, Any], overview: dict[str, Any], inspected: list[dict[str, Any]]) -> list[dict[str, Any]]:
    by_slide = {int(s["slide"]): s for s in inspected}
    transitions = {int(row["slide"]): row.get("transition") or "none" for row in overview.get("slides", [])}
    page_meta = {int(page["slide_number"]): page for page in detail.get("pages", [])}
    flow: list[dict[str, Any]] = []
    chapter = 0
    for number, page in sorted(page_meta.items()):
        role = page["role"]
        slots = page.get("text_slots") or []
        title = ""
        if page.get("title_slot_id"):
            title = next(
                (str(s["current_text"])[:60] for s in slots if s["slot_id"] == page["title_slot_id"]),
                "",
            )
        joined = " ".join(str(s.get("current_text") or "") for s in slots[:4]).casefold()
        if role == "content" and len(slots) <= 4 and any(tok in joined for tok in SECTION_TOKENS):
            role = "section_divider"
        if role == "section_divider":
            chapter += 1
        info = by_slide.get(number, {})
        tr = transitions.get(number, "none")
        tr_effect = tr.get("effect") if isinstance(tr, Mapping) else str(tr)
        tr_by = (tr.get("effect_options") or {}).get("morph_by") if isinstance(tr, Mapping) else None
        flow.append({
            "slide": number,
            "role": role,
            "chapter": chapter,
            "title_hint": title,
            "effect_count": len(info.get("rows") or []),
            "transition": tr_effect or "none",
            "morph_by": tr_by,
            "media_timing": bool(info.get("media_timing")),
        })
    return flow


def _visual_dna(detail: dict[str, Any], layers: list[dict[str, Any]]) -> dict[str, Any]:
    colors: Counter[str] = Counter()
    counts: Counter[str] = Counter()
    for slide in layers:
        for item in slide["z_order"]:
            counts[item["kind"]] += 1
            for color in item["fills"]:
                colors[color.upper()] += 1
    boxes = [
        item["box_in"] for slide in layers for item in slide["z_order"]
        if item["box_in"] and item["coord_space"] == "slide" and item["kind"] in {"sp", "pic"}
    ]
    return {
        "aspect": detail.get("aspect"),
        "slide_size_cm": detail.get("slide_size_cm"),
        "fonts": (detail.get("fonts") or {}).get("detected") or [],
        "type_scale": detail.get("type_scale") or [],
        "fill_colors": [{"hex": color, "count": count} for color, count in colors.most_common(10)],
        "shape_kinds": dict(counts),
        "data_charts": detail.get("data_charts") or [],
        "note": "颜色统计只含显式 srgbClr；主题色/渐变需打开源稿目检",
    }


def _animation_dna(overview: dict[str, Any], inspected: list[dict[str, Any]]) -> dict[str, Any]:
    effects: Counter[str] = Counter()
    triggers: Counter[str] = Counter()
    risks: list[str] = []
    for slide in inspected:
        for row in slide.get("rows") or []:
            if row.get("effect"):
                effects[str(row["effect"])] += 1
            if row.get("trigger"):
                triggers[str(row["trigger"])] += 1
            effect = str(row.get("effect") or "")
            if effect.startswith("path_"):
                risks.append(f"第 {slide['slide']} 页含 path_*（{effect}）：fill=hold 停在偏移终点")
            elif effect.startswith("entrance_custom") or row.get("fallback_parse"):
                risks.append(f"第 {slide['slide']} 页含未完整解析的自定义动画")
            if row.get("trigger_shape_name"):
                risks.append(f"第 {slide['slide']} 页含点选触发器：{row['trigger_shape_name']}")
    if overview.get("media_timing_slides"):
        risks.append(f"{overview['media_timing_slides']} 页含媒体/命令 timing，motion spec 会拒绝覆盖")
    return {
        "object_effect_count": overview.get("object_effect_count", 0),
        "slides_with_object_animation": overview.get("slides_with_object_animation", 0),
        "preset_by_class": overview.get("preset_by_class") or {},
        "transitions": overview.get("transitions") or {},
        "morph_slides": overview.get("morph_slides", 0),
        "media_timing_slides": overview.get("media_timing_slides", 0),
        "top_effects": [{"effect": key, "count": count} for key, count in effects.most_common(10)],
        "triggers": dict(triggers),
        "risks": list(dict.fromkeys(risks))[:12],
    }


def analyze_reference(path: Path) -> dict[str, Any]:
    path = Path(path).expanduser().resolve()
    if not path.is_file():
        raise ReferenceError(f"reference PPTX not found: {path}")
    try:
        detail = decks.analyze_presentation(path)
        overview = motion.deck_overview(path)
        inspected = motion.inspect_deck(path, None)["slides"]
        layers = read_layer_tree(path)
    except Exception as exc:
        raise ReferenceError(f"cannot analyze {path}: {exc}") from exc

    flow = _logic_flow(detail, overview, inspected)
    families = _clusters(detail, layers)
    visual = _visual_dna(detail, layers)
    anim = _animation_dna(overview, inspected)
    recommended = [int(num) for num in detail.get("recommended_pages_for_short_deck") or []]
    skip = [int(num) for num in detail.get("skip_pages") or []]
    slot_total = sum(len(page.get("text_slots") or []) for page in detail.get("pages", []))
    blueprint = {
        "recommended_slides": recommended,
        "skip_slides": skip,
        "preserve_master_and_layouts": True,
        "preserve_object_animations": anim["object_effect_count"] > 0,
        "rewrite_text_slots": slot_total,
        "layout_families": len(families),
        "notes": [
            "直接模仿路线：复制参考稿为副本，按 text_slots 替换主题文案，保留母版、图层、原生图表与动画。",
            "若目标页数不同，用 selected_slides 选页；跳过的宣传页见 skip_slides。",
            "原位修改前必须先跑 imitate backup 或 imitate build --in-place，备份经 SHA256 校验后才写回。",
            "若原稿含 path_*、媒体 timing 或点选触发，新增动画时不要覆盖这些页的既有 timing。",
        ],
        "next_commands": [
            '& $py -X utf8 $cli imitate backup "<参考稿.pptx>" --backup-dir "backup"',
            '& $py -X utf8 $cli edits scaffold "<参考稿.pptx>" "out\\edits.json" --slides <页码>',
            '& $py -X utf8 $cli imitate build "<参考稿.pptx>" "out\\edits.json" --in-place --strict',
        ],
    }
    return {
        "ok": True,
        "source": str(path),
        "sha256": sha256_file(path),
        "slide_count": int(detail.get("slide_count") or 0),
        "page_roles": detail.get("page_roles") or {},
        "logic_flow": flow,
        "layout_families": families,
        "visual_dna": visual,
        "layers": layers,
        "animation_dna": anim,
        "text_slot_count": slot_total,
        "blueprint": blueprint,
        "analysis_scope": (
            "OOXML z-order/组合关系、文本槽、主题配色、原生动画与转场的静态解析；"
            "视觉节奏与真实放映仍需在 PowerPoint/WPS 中目检。"
        ),
    }


def format_report(report: Mapping[str, Any]) -> str:
    lines = [
        "# 参考 PPT 解剖报告",
        "",
        f"- 源文件：`{report['source']}`",
        f"- 规模：{report['slide_count']} 页，{report['text_slot_count']} 个可改文本槽，"
        f"{report['animation_dna']['object_effect_count']} 行原生动画",
        f"- SHA256：`{report['sha256'][:16]}…`",
        "",
        "## 逻辑结构",
        "",
        "| 页 | 角色 | 章 | 标题线索 | 动画行 | 转场 |",
        "|---:|---|---:|---|---:|---|",
    ]
    for item in report["logic_flow"]:
        title = str(item["title_hint"] or "").replace("|", "/")[:48]
        lines.append(
            f"| {item['slide']} | {item['role']} | {item['chapter']} | {title} | "
            f"{item['effect_count']} | {item['transition']} |"
        )
    lines += ["", "## 版式家族（同构页聚类）", ""]
    for family in report["layout_families"][:10]:
        lines.append(
            f"- 代表页 {family['representative']}，共 {len(family['members'])} 页："
            f"第 {', '.join(map(str, family['members'][:12]))} 页 · `{family['signature']}`"
        )
    visual = report["visual_dna"]
    lines += [
        "", "## 视觉 DNA", "",
        f"- 尺寸：{visual['aspect']}（{visual['slide_size_cm']} cm）",
        f"- 字体：{', '.join(visual['fonts']) or '未显式指定'}",
        "- 主要填充色：" + ", ".join(
            f"#{item['hex']}×{item['count']}" for item in visual["fill_colors"][:8]
        ),
        "- 字号层级：" + ", ".join(
            f"L{item['level']}={item['size_pt']}pt×{item['slot_count']}"
            for item in visual["type_scale"][:6]
        ),
        "", "## 图层与组合关系（按页）", "",
    ]
    for layer in report["layers"][:16]:
        top = [f"{i['z']}:{i['name']}({i['kind']})" for i in layer["z_order"] if i["depth"] == 0][:8]
        lines.append(
            f"- 第 {layer['slide']} 页：{layer['top_level_count']} 个顶层形状，"
            f"{layer['group_count']} 个组合；z 序（底→顶）：{' → '.join(top)}"
        )
        for occ in layer["occlusions"][:2]:
            lines.append(f"  - {occ['kind']}：{occ['above']} 覆盖 {occ['below']}（{occ['ratio']}）")
        for comp in layer["companion_hints"][:2]:
            lines.append(f"  - 配套组件：{comp['text']} ↔ {', '.join(comp['companions'])}")
    anim = report["animation_dna"]
    lines += [
        "", "## 动画与转场", "",
        f"- 对象动画页 {anim['slides_with_object_animation']}，Morph 页 {anim['morph_slides']}，"
        f"媒体 timing 页 {anim['media_timing_slides']}",
        "- 高频效果：" + ", ".join(
            f"{item['effect']}×{item['count']}" for item in anim["top_effects"][:8]
        ) or "无",
        "- 转场：" + ", ".join(f"{k}={v}" for k, v in anim["transitions"].items()),
    ]
    for risk in anim["risks"][:8]:
        lines.append(f"- 风险：{risk}")
    bp = report["blueprint"]
    lines += [
        "", "## 模仿蓝图", "",
        f"- 推荐选页：第 {', '.join(map(str, bp['recommended_slides']))} 页",
        f"- 建议跳过：{', '.join(map(str, bp['skip_slides'])) or '无'}",
        f"- 保留母版/版式：是；保留对象动画：{'是' if bp['preserve_object_animations'] else '否'}",
        *[f"- {note}" for note in bp["notes"]],
        "",
        report["analysis_scope"],
        "",
    ]
    return "\n".join(lines)


def _animation_preservation(before: dict[str, Any], after: dict[str, Any], edits_path: Path) -> dict[str, Any]:
    """Compare animation rows on retained slides before/after python-pptx rebuild."""
    try:
        spec = json.loads(edits_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {"checked": False, "reason": "cannot read edits.json"}
    raw = spec.get("selected_slides")
    before_by_slide = {int(item["slide"]): item for item in before.get("slides", [])}
    after_by_slide = {int(item["slide"]): item for item in after.get("slides", [])}
    if not raw:
        selected = list(range(1, before.get("slide_count", 0) + 1))
    else:
        try:
            selected = decks._parse_slide_selection(raw, before.get("slide_count", 0), dedupe=False) or []
        except Exception:
            return {"checked": False, "reason": "cannot parse selected_slides"}
    mismatches = []
    for new_number, old_number in enumerate(selected, start=1):
        old = before_by_slide.get(old_number) or {}
        new = after_by_slide.get(new_number) or {}
        if old.get("effect_count") != new.get("effect_count") or old.get("transition") != new.get("transition"):
            mismatches.append({
                "from_slide": old_number, "to_slide": new_number,
                "before": [old.get("effect_count"), old.get("transition")],
                "after": [new.get("effect_count"), new.get("transition")],
            })
    return {
        "checked": True,
        "retained_slides": len(selected),
        "preserved": not mismatches,
        "mismatches": mismatches[:8],
    }


def imitate_in_place(
    source: Path,
    edits_path: Path,
    *,
    backup_dir: Path | None = None,
    strict: bool = False,
    no_lint: bool = False,
    fail_on_overflow: bool = False,
    allow_partial: bool = False,
    allow_animation_loss: bool = False,
) -> dict[str, Any]:
    """Back up first, then rebuild on a temp copy and atomically replace the source."""
    source = Path(source).expanduser().resolve()
    edits_path = Path(edits_path).expanduser().resolve()
    if not source.is_file():
        raise ReferenceError(f"source PPTX not found: {source}")
    if source.suffix.lower() != ".pptx":
        raise ReferenceError("in-place imitation requires a .pptx source")

    # Mandatory backup, verified byte-for-byte before any write happens.
    backup = backup_source(source, backup_dir)

    before_overview = motion.deck_overview(source)
    workdir = source.parent / f".imitate-{source.stem}-{os.getpid()}"
    workdir.mkdir(parents=True, exist_ok=True)
    temp_input = workdir / "source.pptx"
    temp_output = workdir / "result.pptx"
    shutil.copy2(source, temp_input)
    try:
        build_report = decks.build_deck(
            temp_input, edits_path, temp_output,
            strict=strict, no_lint=no_lint,
            fail_on_overflow=fail_on_overflow,
            allow_partial=allow_partial,
            overwrite=True,
        )
        motion.validate_deck(temp_output, require_animation=False)
        after_overview = motion.deck_overview(temp_output)
        preservation = _animation_preservation(before_overview, after_overview, edits_path)
        if preservation.get("checked") and not preservation["preserved"] and not allow_animation_loss:
            raise ReferenceError(
                "in-place imitation aborted: animation/transition loss detected on retained slides; "
                f"backup kept at {backup['backup']} ({preservation['mismatches']}). "
                "Pass --allow-animation-loss only after reviewing the loss."
            )
        # The temp workspace is deleted in `finally`; do not leak dead temp paths in the report.
        if isinstance(build_report.get("template"), dict):
            build_report["template"]["path"] = str(source)
        build_report["output"] = str(source)
        os.replace(temp_output, source)
        return {
            "ok": True,
            "in_place": True,
            "source": str(source),
            "backup": backup,
            "build": build_report,
            "animation_preservation": preservation,
            "validated": True,
        }
    finally:
        shutil.rmtree(workdir, ignore_errors=True)
