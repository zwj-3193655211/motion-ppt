#!/usr/bin/env python3
"""Print compact mechanism statistics for the full animation corpus."""
from __future__ import annotations

import argparse
import json
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any

from animation_corpus import canonical_behavior_details


SKILL_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_CORPUS = SKILL_ROOT / "references" / "animation-library" / "corpus"


def load_jsonl(path: Path) -> list[dict[str, Any]]:
    with path.open("r", encoding="utf-8") as handle:
        return [json.loads(line) for line in handle if line.strip()]


def without_instance_ids(value: Any) -> Any:
    if isinstance(value, dict):
        return {
            key: without_instance_ids(item)
            for key, item in value.items()
            if key not in {"target_ids"}
        }
    if isinstance(value, list):
        return [without_instance_ids(item) for item in value]
    return value


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--corpus", type=Path, default=DEFAULT_CORPUS)
    parser.add_argument("--top", type=int, default=160)
    parser.add_argument("--output", type=Path)
    args = parser.parse_args()
    slides = load_jsonl(args.corpus / "slides.jsonl")
    files = load_jsonl(args.corpus / "files.jsonl")
    edges = load_jsonl(args.corpus / "morph-edges.jsonl")
    clusters = json.loads((args.corpus / "clusters.json").read_text(encoding="utf-8"))
    canonical = [slide for slide in slides if not slide["duplicate_file"]]
    file_kind = {item["file_id"]: item["kind"] for item in files}
    effects: Counter[str] = Counter()
    chains: Counter[str] = Counter()
    triggers: Counter[str] = Counter()
    transitions: Counter[str] = Counter()
    engines: Counter[str] = Counter()
    parse_modes: Counter[str] = Counter()
    custom: Counter[str] = Counter()
    attributes: Counter[str] = Counter()
    filters: Counter[str] = Counter()
    behaviors: Counter[str] = Counter()
    custom_signatures: dict[str, dict[str, Any]] = {}
    custom_formulas: Counter[str] = Counter()
    custom_paths: Counter[str] = Counter()
    effect_records: dict[str, dict[str, Any]] = {}
    chain_records: dict[str, dict[str, Any]] = {}
    static_reasons: Counter[str] = Counter()
    static_examples: dict[str, list[dict[str, Any]]] = defaultdict(list)
    file_reports: dict[str, dict[str, Any]] = {}
    slide_by_key = {
        (slide["file_id"], int(slide["slide"])): slide for slide in canonical
    }
    for slide in canonical:
        file_report = file_reports.setdefault(
            slide["file_id"],
            {
                "path": slide["path"],
                "source": slide["source"],
                "slides": 0,
                "engines": Counter(),
                "effects": Counter(),
                "chains": Counter(),
                "transitions": Counter(),
                "morph_edges": 0,
                "examples": {},
            },
        )
        file_report["slides"] += 1
        file_report["engines"].update(slide["engines"])
        file_report["transitions"][
            str((slide.get("transition") or {}).get("effect"))
        ] += 1
        engines.update(slide["engines"])
        if slide["engines"] == ["static"]:
            raw = slide.get("raw_timing") or {}
            if file_kind.get(slide["file_id"]) == "static-asset":
                reason = "static-asset-file"
            elif file_kind.get(slide["file_id"]) == "instruction":
                reason = "instruction-file"
            elif slide.get("hidden_slide"):
                reason = "hidden-static-slide"
            elif int(slide.get("shape_count") or 0) == 0:
                reason = "empty-slide"
            elif slide.get("timing_present") or raw.get("active_carrier_count"):
                reason = "timing-present-without-readable-effect"
            elif raw.get("sound_node_count") or raw.get("media_nodes"):
                reason = "media-or-sound-only"
            else:
                reason = "static-layout-no-motion"
            static_reasons[reason] += 1
            if len(static_examples[reason]) < 12:
                static_examples[reason].append(
                    {
                        "file_id": slide["file_id"],
                        "path": slide["path"],
                        "slide": slide["slide"],
                        "shape_count": slide["shape_count"],
                    }
                )
        parse_modes[str(slide.get("parse_mode"))] += 1
        transitions[str((slide.get("transition") or {}).get("effect"))] += 1
        by_shape: dict[Any, list[dict[str, Any]]] = defaultdict(list)
        for row in slide["rows"]:
            effects[str(row.get("effect"))] += 1
            triggers[str(row.get("trigger"))] += 1
            by_shape[row.get("shape_id")].append(row)
            effect_name = str(row.get("effect"))
            effect_record = effect_records.setdefault(
                effect_name,
                {
                    "count": 0,
                    "sources": Counter(),
                    "files": set(),
                    "examples": [],
                    "variants": Counter(),
                },
            )
            effect_record["count"] += 1
            effect_record["sources"][slide["source"]] += 1
            effect_record["files"].add(slide["file_id"])
            if len(effect_record["examples"]) < 12:
                effect_record["examples"].append(
                    {
                        "file_id": slide["file_id"],
                        "path": slide["path"],
                        "slide": slide["slide"],
                        "shape_id": row.get("shape_id"),
                    }
                )
            variant = {
                "trigger": row.get("trigger"),
                "duration_ms": row.get("duration_ms"),
                "options": row.get("effect_options") or {},
                "repeat_count": row.get("repeat_count"),
                "repeat_duration_ms": row.get("repeat_duration_ms"),
                "auto_reverse": bool(row.get("auto_reverse")),
                "rewind": bool(row.get("rewind")),
                "accelerate": row.get("accelerate"),
                "decelerate": row.get("decelerate"),
                "bounce_end": row.get("bounce_end"),
                "restart": row.get("restart"),
                "after_effect": row.get("after_effect"),
                "behavior_family": (
                    canonical_behavior_details(
                        row.get("behavior_details") or [], family=True
                    )
                    if row.get("custom_effect")
                    else None
                ),
            }
            effect_record["variants"][
                json.dumps(
                    variant,
                    ensure_ascii=False,
                    sort_keys=True,
                    separators=(",", ":"),
                )
            ] += 1
            if row.get("custom_effect"):
                custom[str(row.get("effect"))] += 1
                details = without_instance_ids(row.get("behavior_details") or [])
                signature = json.dumps(
                    details, ensure_ascii=False, sort_keys=True, separators=(",", ":")
                )
                record = custom_signatures.setdefault(
                    signature,
                    {
                        "count": 0,
                        "effects": Counter(),
                        "examples": [],
                    },
                )
                record["count"] += 1
                record["effects"][str(row.get("effect"))] += 1
                if len(record["examples"]) < 8:
                    record["examples"].append(
                        {
                            "file_id": slide["file_id"],
                            "path": slide["path"],
                            "slide": slide["slide"],
                            "shape_id": row.get("shape_id"),
                        }
                    )
                for detail in row.get("behavior_details") or []:
                    behaviors[str(detail.get("type"))] += 1
                    attributes.update(str(value) for value in detail.get("attributes") or [])
                    if detail.get("filter"):
                        filters[str(detail.get("filter"))] += 1
                    for keyframe in detail.get("keyframes") or []:
                        if keyframe.get("formula"):
                            custom_formulas[str(keyframe["formula"])] += 1
                    if detail.get("path"):
                        custom_paths[str(detail["path"])] += 1
        for rows in by_shape.values():
            chain = " > ".join(str(row.get("effect")) for row in rows)
            chains[chain] += 1
            file_report["chains"][chain] += 1
            chain_record = chain_records.setdefault(
                chain,
                {
                    "count": 0,
                    "sources": Counter(),
                    "files": set(),
                    "examples": [],
                    "variants": Counter(),
                },
            )
            chain_record["count"] += 1
            chain_record["sources"][slide["source"]] += 1
            chain_record["files"].add(slide["file_id"])
            if len(chain_record["examples"]) < 12:
                chain_record["examples"].append(
                    {
                        "file_id": slide["file_id"],
                        "path": slide["path"],
                        "slide": slide["slide"],
                        "shape_id": rows[0].get("shape_id"),
                    }
                )
            chain_variant = [
                {
                    "effect": row.get("effect"),
                    "trigger": row.get("trigger"),
                    "offset_ms": row.get("offset_ms"),
                    "duration_ms": row.get("duration_ms"),
                    "options": row.get("effect_options") or {},
                    "repeat_count": row.get("repeat_count"),
                    "auto_reverse": bool(row.get("auto_reverse")),
                    "accelerate": row.get("accelerate"),
                    "decelerate": row.get("decelerate"),
                    "bounce_end": row.get("bounce_end"),
                    "after_effect": row.get("after_effect"),
                    "behavior_family": (
                        canonical_behavior_details(
                            row.get("behavior_details") or [], family=True
                        )
                        if row.get("custom_effect")
                        else None
                    ),
                }
                for row in rows
            ]
            chain_record["variants"][
                json.dumps(
                    chain_variant,
                    ensure_ascii=False,
                    sort_keys=True,
                    separators=(",", ":"),
                )
            ] += 1
        for row in slide["rows"]:
            file_report["effects"][str(row.get("effect"))] += 1
        for engine in slide["engines"]:
            file_report["examples"].setdefault(
                engine,
                {"file_id": slide["file_id"], "slide": slide["slide"]},
            )
    for edge in edges:
        if edge["file_id"] in file_reports:
            file_reports[edge["file_id"]]["morph_edges"] += 1

    def cluster_report(name: str) -> list[dict[str, Any]]:
        output = []
        for cluster in clusters[name][: args.top]:
            item = dict(cluster)
            if name.startswith("timing"):
                ref = cluster["member_refs"][0]
                slide = slide_by_key[(ref["file_id"], int(ref["slide"]))]
                signature = slide["timing_signature"]
                item["signature"] = (
                    signature["family"] if name.endswith("family") else signature["exact"]
                )
            output.append(item)
        return output

    report = {
        "slides": len(slides),
        "canonical_slides": len(canonical),
        "engines": dict(engines),
        "parse_modes": dict(parse_modes),
        "effects": dict(effects.most_common()),
        "chains": dict(chains.most_common(args.top)),
        "triggers": dict(triggers),
        "transitions": dict(transitions),
        "custom": dict(custom),
        "behaviors": dict(behaviors),
        "attributes": dict(attributes),
        "filters": dict(filters),
        "custom_formulas": dict(custom_formulas.most_common()),
        "custom_paths": dict(custom_paths.most_common()),
        "custom_signatures": [
            {
                "count": record["count"],
                "effects": dict(record["effects"]),
                "examples": record["examples"],
                "details": json.loads(signature),
            }
            for signature, record in sorted(
                custom_signatures.items(),
                key=lambda item: (-item[1]["count"], item[0]),
            )[: args.top]
        ],
        "files": [
            {
                "file_id": file_id,
                "path": item["path"],
                "source": item["source"],
                "slides": item["slides"],
                "engines": dict(item["engines"]),
                "effects": dict(item["effects"].most_common()),
                "chains": dict(item["chains"].most_common()),
                "transitions": dict(item["transitions"]),
                "morph_edges": item["morph_edges"],
                "examples": item["examples"],
            }
            for file_id, item in sorted(file_reports.items())
        ],
        "effect_records": [
            {
                "effect": effect,
                "count": item["count"],
                "sources": dict(item["sources"]),
                "files": len(item["files"]),
                "examples": item["examples"],
                "variants": [
                    {"count": count, "value": json.loads(value)}
                    for value, count in item["variants"].most_common(args.top)
                ],
            }
            for effect, item in sorted(
                effect_records.items(), key=lambda pair: (-pair[1]["count"], pair[0])
            )
        ],
        "chain_records": [
            {
                "chain": chain,
                "count": item["count"],
                "sources": dict(item["sources"]),
                "files": len(item["files"]),
                "examples": item["examples"],
                "variants": [
                    {"count": count, "value": json.loads(value)}
                    for value, count in item["variants"].most_common(args.top)
                ],
            }
            for chain, item in sorted(
                chain_records.items(), key=lambda pair: (-pair[1]["count"], pair[0])
            )
        ],
        "timing_family_clusters": cluster_report("timing_family"),
        "timing_exact_clusters": cluster_report("timing_exact"),
        "morph_clusters": clusters["morph_edges"][: args.top],
        "reader_warning_pages": sum(bool(slide.get("reader_warning")) for slide in canonical),
        "slide_error_pages": sum(bool(slide.get("slide_error")) for slide in canonical),
        "static_reasons": dict(static_reasons),
        "static_examples": {key: value for key, value in static_examples.items()},
    }
    text = json.dumps(report, ensure_ascii=False, indent=2)
    if args.output:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(text + "\n", encoding="utf-8")
        print(args.output)
    else:
        print(text)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
