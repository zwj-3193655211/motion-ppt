#!/usr/bin/env python3
"""Index and search the curated motion-ppt animation pattern library."""
from __future__ import annotations

import json
import re
import unicodedata
from collections.abc import Iterable, Mapping
from pathlib import Path
from typing import Any

SKILL_ROOT = Path(__file__).resolve().parent.parent
LIBRARY_ROOT = SKILL_ROOT / "references" / "animation-library"
CATALOG_PATH = LIBRARY_ROOT / "index.json"


class AnimationLibraryError(ValueError):
    """Raised when the curated animation index cannot be used safely."""


def _normalize(value: object) -> str:
    text = unicodedata.normalize("NFKC", str(value or "")).casefold()
    return re.sub(r"\s+", " ", text).strip()


def _cjk_grams(value: str) -> set[str]:
    grams: set[str] = set()
    for run in re.findall(r"[\u3400-\u9fff]+", value):
        if len(run) == 1:
            grams.add(run)
        else:
            grams.update(run[index : index + 2] for index in range(len(run) - 1))
    return grams


def _query_units(query: str) -> list[str]:
    normalized = _normalize(query)
    if not normalized:
        return []
    units = [part for part in normalized.split(" ") if part]
    expanded: list[str] = []
    for unit in units:
        expanded.append(unit)
        if re.search(r"[\u3400-\u9fff]", unit):
            expanded.extend(sorted(_cjk_grams(unit)))
    return list(dict.fromkeys(expanded))


def _resolve_doc(root: Path, raw: object) -> Path:
    if not isinstance(raw, str) or not raw.strip():
        raise AnimationLibraryError("pattern doc must be a non-empty relative path")
    relative = Path(raw)
    if relative.is_absolute() or ".." in relative.parts:
        raise AnimationLibraryError(f"pattern doc escapes the skill root: {raw}")
    target = (root / relative).resolve()
    library = (root / "references" / "animation-library").resolve()
    try:
        target.relative_to(library)
    except ValueError as exc:
        raise AnimationLibraryError(
            f"pattern doc must stay inside references/animation-library: {raw}"
        ) from exc
    if not target.is_file():
        raise AnimationLibraryError(f"pattern doc does not exist: {raw}")
    return target


def validate_catalog(data: Mapping[str, Any], root: Path = SKILL_ROOT) -> list[str]:
    """Return every structural problem in an animation catalog."""
    problems: list[str] = []
    if not isinstance(data, Mapping):
        return ["catalog root must be a JSON object"]
    if data.get("version") != 1:
        problems.append("catalog version must be 1")
    sources = data.get("sources")
    if not isinstance(sources, Mapping) or not sources:
        problems.append("catalog sources must be a non-empty object")
        sources = {}
    patterns = data.get("patterns")
    if not isinstance(patterns, list) or not patterns:
        problems.append("catalog patterns must be a non-empty array")
        return problems

    ids: set[str] = set()
    names: set[str] = set()
    for index, pattern in enumerate(patterns):
        label = f"patterns[{index}]"
        if not isinstance(pattern, Mapping):
            problems.append(f"{label} must be an object")
            continue
        pattern_id = pattern.get("id")
        if not isinstance(pattern_id, str) or not re.fullmatch(
            r"[a-z0-9]+(?:-[a-z0-9]+)*", pattern_id
        ):
            problems.append(f"{label}.id must use lowercase kebab-case")
            pattern_id = label
        elif pattern_id in ids:
            problems.append(f"duplicate pattern id: {pattern_id}")
        ids.add(str(pattern_id))

        name = pattern.get("name")
        if not isinstance(name, str) or not name.strip():
            problems.append(f"{label}.name is required")
        elif _normalize(name) in names:
            problems.append(f"duplicate pattern name: {name}")
        else:
            names.add(_normalize(name))

        for field in ("summary", "category", "duration", "doc"):
            if not isinstance(pattern.get(field), str) or not str(pattern[field]).strip():
                problems.append(f"{label}.{field} is required")
        for field in ("aliases", "engines", "tags", "best_for", "avoid_when"):
            value = pattern.get(field)
            if not isinstance(value, list) or not value or not all(
                isinstance(item, str) and item.strip() for item in value
            ):
                problems.append(f"{label}.{field} must be a non-empty string array")
        engines = pattern.get("engines")
        if isinstance(engines, list):
            invalid_engines = sorted(
                set(engines) - {"timing", "morph", "media", "transition"}
            )
            if invalid_engines:
                problems.append(
                    f"{label}.engines has unknown values: {invalid_engines}"
                )
        difficulty = pattern.get("difficulty")
        if not isinstance(difficulty, int) or isinstance(difficulty, bool) or not (
            1 <= difficulty <= 3
        ):
            problems.append(f"{label}.difficulty must be 1, 2, or 3")
        try:
            _resolve_doc(root, pattern.get("doc"))
        except AnimationLibraryError as exc:
            problems.append(f"{label}: {exc}")
        evidence = pattern.get("evidence")
        if not isinstance(evidence, list) or not evidence:
            problems.append(f"{label}.evidence must be a non-empty array")
        else:
            for evidence_index, item in enumerate(evidence):
                item_label = f"{label}.evidence[{evidence_index}]"
                if not isinstance(item, Mapping):
                    problems.append(f"{item_label} must be an object")
                    continue
                source = item.get("source")
                if source not in sources:
                    problems.append(f"{item_label} uses unknown source: {source!r}")
                slides = item.get("slides")
                if not isinstance(slides, list) or not slides or not all(
                    isinstance(number, int)
                    and not isinstance(number, bool)
                    and number > 0
                    for number in slides
                ):
                    problems.append(
                        f"{item_label}.slides must be a non-empty positive integer array"
                    )
    return problems


def load_catalog(
    path: Path = CATALOG_PATH, root: Path = SKILL_ROOT
) -> dict[str, Any]:
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise AnimationLibraryError(f"cannot read animation catalog {path}: {exc}") from exc
    problems = validate_catalog(data, root)
    if problems:
        raise AnimationLibraryError(
            "invalid animation catalog: " + "; ".join(problems)
        )
    return dict(data)


def _alias_records(patterns: Iterable[Mapping[str, Any]]) -> dict[str, Mapping[str, Any]]:
    records: dict[str, Mapping[str, Any]] = {}
    for pattern in patterns:
        for key in [pattern["id"], pattern["name"], *pattern["aliases"]]:
            records[_normalize(key)] = pattern
    return records


def get_pattern(
    identifier: str, *, catalog: Mapping[str, Any] | None = None
) -> dict[str, Any]:
    data = catalog or load_catalog()
    record = _alias_records(data["patterns"]).get(_normalize(identifier))
    if record is None:
        known = ", ".join(pattern["id"] for pattern in data["patterns"])
        raise AnimationLibraryError(
            f"unknown animation pattern {identifier!r}; available: {known}"
        )
    result = dict(record)
    result["doc_path"] = _resolve_doc(SKILL_ROOT, result["doc"])
    return result


def pattern_document(
    identifier: str, *, catalog: Mapping[str, Any] | None = None
) -> tuple[dict[str, Any], str]:
    pattern = get_pattern(identifier, catalog=catalog)
    return pattern, Path(pattern["doc_path"]).read_text(encoding="utf-8")


def _score_pattern(pattern: Mapping[str, Any], units: list[str]) -> int:
    pattern_id = _normalize(pattern["id"])
    name = _normalize(pattern["name"])
    aliases = [_normalize(alias) for alias in pattern["aliases"]]
    tags = [_normalize(tag) for tag in pattern["tags"]]
    other = _normalize(
        " ".join(
            [
                pattern["summary"],
                pattern["category"],
                *pattern["best_for"],
                *pattern["avoid_when"],
            ]
        )
    )
    score = 0
    for unit in units:
        if unit == pattern_id or unit == name or unit in aliases:
            score += 120
        elif unit in pattern_id:
            score += 55
        elif unit in name:
            score += 48
        elif any(unit in alias for alias in aliases):
            score += 36
        elif unit in tags:
            score += 30
        elif any(unit in tag for tag in tags):
            score += 20
        elif unit in other:
            score += 8
    return score


def search_patterns(
    query: str = "",
    *,
    tag: str | None = None,
    engine: str | None = None,
    layer: str | None = None,
    limit: int = 8,
    catalog: Mapping[str, Any] | None = None,
) -> list[dict[str, Any]]:
    data = catalog or load_catalog()
    patterns = list(data["patterns"])
    if layer:
        if layer not in {"card", "pattern"}:
            raise AnimationLibraryError(f"unknown animation layer: {layer}")
        patterns = [
            pattern for pattern in patterns
            if ("card" if pattern.get("layer") == "card" else "pattern") == layer
        ]
    if tag:
        needle = _normalize(tag)
        patterns = [
            pattern
            for pattern in patterns
            if needle
            in {
                _normalize(value)
                for value in [
                    pattern["category"],
                    *pattern["tags"],
                    *pattern["best_for"],
                ]
            }
            or any(needle in _normalize(value) for value in pattern["tags"])
        ]
    if engine:
        needle = _normalize(engine)
        patterns = [pattern for pattern in patterns if needle in pattern["engines"]]
    units = _query_units(query)
    if units:
        scored = []
        for pattern in patterns:
            score = _score_pattern(pattern, units)
            if score <= 0:
                continue
            # Parsed, actionable cards rank ahead of honest "needs manual study" cards.
            unparsed = 1 if pattern.get("unparsed") else 0
            scored.append((max(1, score - 20 * unparsed), unparsed, pattern))
        scored.sort(key=lambda item: (-item[0], item[1], item[2]["id"]))
        patterns = [item[2] for item in scored]
    else:
        patterns.sort(key=lambda pattern: pattern["id"])
    if limit >= 0:
        patterns = patterns[:limit]
    return [dict(pattern) for pattern in patterns]


def format_pattern_lines(patterns: Iterable[Mapping[str, Any]]) -> str:
    lines: list[str] = []
    for pattern in patterns:
        engines = "+".join(pattern["engines"])
        layer = "卡片" if pattern.get("layer") == "card" else "机制"
        lines.append(
            f"{pattern['id']:<44} [{layer}] [{engines:<8}] {pattern['name']}\n"
            f"  {pattern['summary']}\n"
            f"  {pattern['doc']}"
        )
    return "\n".join(lines) if lines else "没有匹配的动画条目。"

