#!/usr/bin/env python3
"""Consistency checks for skill docs, templates, registries, and the doctor command."""
from __future__ import annotations

import argparse
import json
import re
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
CLI = SCRIPTS / "motion_ppt.py"
SUMMARY_PATH = ROOT / "tests" / "output_assets_summary.json"
sys.path.insert(0, str(SCRIPTS))

import motion_ppt as motion  # noqa: E402
import original_decks as original  # noqa: E402
import pptx_animations as anim  # noqa: E402
import pptx_transitions as trans  # noqa: E402
import animation_library as patterns  # noqa: E402


def run_cli(*args: object) -> subprocess.CompletedProcess[str]:
    command = [sys.executable, "-X", "utf8", str(CLI), *(str(a) for a in args)]
    return subprocess.run(
        command,
        cwd=str(ROOT),
        capture_output=True,
        text=True,
        encoding="utf-8",
    )


def local_links(markdown_path: Path) -> list[str]:
    text = markdown_path.read_text(encoding="utf-8")
    links = re.findall(r"\]\(([^)]+)\)", text)
    return [link for link in links if not link.startswith(("http://", "https://", "#"))]


def check_markdown_links(problems: list[str]) -> int:
    count = 0
    for name in ("SKILL.md", "README.md"):
        path = ROOT / name
        for link in local_links(path):
            target = link.split("#", 1)[0]
            if not target:
                continue
            count += 1
            if not (ROOT / target).exists():
                problems.append(f"{name}: broken link {link}")
    return count


def check_documented_commands(problems: list[str]) -> int:
    skill_text = (ROOT / "SKILL.md").read_text(encoding="utf-8")
    parser = motion.build_parser()
    subparsers = next(
        action
        for action in parser._actions
        if isinstance(action, argparse._SubParsersAction)
    )
    commands = set(subparsers.choices)
    for command in sorted(commands):
        if (
            f"`{command}" not in skill_text
            and f"{command} " not in skill_text
            and f"|{command}" not in skill_text
        ):
            problems.append(f"SKILL.md does not mention subcommand: {command}")
    return len(commands)


def check_no_parent_relative_paths(problems: list[str]) -> int:
    docs = [
        ROOT / "SKILL.md",
        ROOT / "README.md",
        ROOT / "templates" / "library" / "INDEX.md",
        *sorted((ROOT / "references").glob("*.md")),
        *sorted((ROOT / "references" / "animation-library").rglob("*.md")),
    ]
    docs = [path for path in docs if path.is_file()]
    for path in docs:
        text = path.read_text(encoding="utf-8")
        if "motion-ppt\\scripts\\" in text or "motion-ppt\\tests\\" in text:
            problems.append(
                f"{path.relative_to(ROOT)} uses a parent-relative path "
                "(motion-ppt\\...); define $skill from SKILL.md location instead"
            )
    return len(docs)


def check_references(problems: list[str]) -> int:
    skill_text = (ROOT / "SKILL.md").read_text(encoding="utf-8")
    ref_dir = ROOT / "references"
    files = sorted(ref_dir.glob("*.md"))
    for path in files:
        if path.name not in skill_text:
            problems.append(f"reference not linked from SKILL.md: references/{path.name}")
    return len(files)


def check_templates(problems: list[str]) -> int:
    """Check any template packs present in templates/library/.

    The public repository does not ship third-party template assets, so an
    absent or empty library is valid; if packs are present they must be complete.
    """
    library = ROOT / "templates" / "library"
    if not library.is_dir():
        return 0
    packs = sorted(path for path in library.iterdir() if path.is_dir())
    pack_markers = {"template.pptx", "detail.json", "intro.md", "preview.png"}
    for pack in packs:
        present = {path.name for path in pack.iterdir()}
        # The library also holds user-supplied animation source folders.  A
        # directory is only a template pack when it contains at least one pack
        # marker; raw sources may use any internal structure.
        if not (present & pack_markers):
            continue
        for required in ("template.pptx", "detail.json", "intro.md", "preview.png"):
            if not (pack / required).is_file():
                problems.append(f"template {pack.name}: missing {required}")
        detail_path = pack / "detail.json"
        if detail_path.is_file():
            try:
                json.loads(detail_path.read_text(encoding="utf-8"))
            except Exception as exc:
                problems.append(f"template {pack.name}: invalid detail.json: {exc}")
    return len(packs)


def check_registries(problems: list[str]) -> None:
    counts: dict[str, int] = {}
    for info in anim.NATIVE_ANIMATIONS.values():
        category = info.get("category", "?")
        counts[category] = counts.get(category, 0) + 1
    expected = {"entrance": 53, "emphasis": 33, "path": 64, "exit": 53}
    if len(anim.NATIVE_ANIMATIONS) != 203 or counts != expected:
        problems.append(f"animation presets mismatch: total={len(anim.NATIVE_ANIMATIONS)} counts={counts}")
    if len(trans.NATIVE_TRANSITION_KEYS) != 48 or "morph" not in trans.NATIVE_TRANSITION_KEYS:
        problems.append(f"transition registry mismatch: {len(trans.NATIVE_TRANSITION_KEYS)} entries")
    if len(original.THEMES) != 6 or len(original.LAYOUTS) != 16:
        problems.append(f"original design mismatch: themes={len(original.THEMES)} layouts={len(original.LAYOUTS)}")
    missing_image_layouts = original.IMAGE_LAYOUTS - set(original.LAYOUTS)
    if missing_image_layouts:
        problems.append(f"image layouts missing from LAYOUTS: {sorted(missing_image_layouts)}")
    # The theme is a user decision: there is no silent default any more.
    try:
        original.original_deck_scaffold()
    except original.OriginalDeckError:
        pass
    else:
        problems.append("original scaffold still accepts a missing theme")
    if original.original_deck_scaffold("tech")["theme"] != "tech":
        problems.append("original scaffold ignored the explicit theme")


def check_animation_library(problems: list[str]) -> int:
    """Validate the curated pattern index and every linked playbook."""
    try:
        catalog = patterns.load_catalog()
    except patterns.AnimationLibraryError as exc:
        problems.append(str(exc))
        return 0
    library = ROOT / "references" / "animation-library"
    markdown = sorted(library.rglob("*.md"))
    json_examples = 0
    for path in markdown:
        for link in local_links(path):
            target = link.split("#", 1)[0]
            if target and not (path.parent / target).resolve().is_file():
                problems.append(
                    f"{path.relative_to(ROOT)}: broken link {link}"
                )
        text = path.read_text(encoding="utf-8")
        for block_number, block in enumerate(
            re.findall(r"```json\n(.*?)\n```", text, re.DOTALL), start=1
        ):
            try:
                example = json.loads(block)
            except json.JSONDecodeError as exc:
                problems.append(
                    f"{path.relative_to(ROOT)} JSON block {block_number}: {exc}"
                )
                continue
            json_examples += 1
            snippets = (
                [example]
                if isinstance(example, dict) and "effect" in example
                else []
            )
            if isinstance(example, dict) and isinstance(example.get("slides"), list):
                for slide in example["slides"]:
                    transition = slide.get("transition") if isinstance(slide, dict) else None
                    if isinstance(transition, dict):
                        try:
                            trans.normalize_transition_effect_request(
                                transition.get("effect"),
                                transition.get("effect_options"),
                            )
                        except Exception as exc:
                            problems.append(
                                f"{path.relative_to(ROOT)} invalid transition example: {exc}"
                            )
                snippets.extend(
                    effect
                    for slide in example["slides"]
                    if isinstance(slide, dict)
                    for effect in slide.get("effects", [])
                    if isinstance(effect, dict)
                )
            for snippet in snippets:
                try:
                    anim.normalize_animation_effect_request(
                        snippet.get("effect"), snippet.get("effect_options")
                    )
                    anim.normalize_animation_trigger(
                        snippet.get("trigger", "with-previous")
                    )
                except Exception as exc:
                    problems.append(
                        f"{path.relative_to(ROOT)} invalid animation example: {exc}"
                    )
    if len(catalog["patterns"]) < 10:
        problems.append(
            f"animation library has too few patterns: {len(catalog['patterns'])}"
        )
    required_sections = {
        "调用场景",
        "样本证据",
        "原理",
        "制作方法",
        "常见误用",
        "验收",
    }
    for pattern in catalog["patterns"]:
        text = (ROOT / pattern["doc"]).read_text(encoding="utf-8")
        missing_sections = sorted(
            section
            for section in required_sections
            if f"## {section}" not in text
        )
        if missing_sections:
            problems.append(
                f"{pattern['id']} playbook missing sections: {missing_sections}"
            )
    if patterns.search_patterns("四张卡片 依次出现", limit=1)[0]["id"] != (
        "content-stagger-assembly"
    ):
        problems.append("animation search did not resolve the stagger pattern")
    if patterns.search_patterns("目录 旋转", engine="morph", layer="pattern", limit=1)[0]["id"] != (
        "turntable-morph-navigation"
    ):
        problems.append("animation search did not rank turntable first in mechanism layer")
    cards = patterns.search_patterns("目录 旋转", engine="morph", layer="card", limit=3)
    if not cards or cards[0].get("layer") != "card":
        problems.append("animation search did not resolve per-template cards")
    flash = patterns.search_patterns("快闪", layer="card", limit=1)
    if not flash:
        problems.append("animation search did not resolve source-alias cards")
    elif flash[0].get("unparsed"):
        problems.append("parsed cards should rank ahead of unparsed study placeholders")
    cards_dir = library / "cards"
    for name in ("INDEX.md", "cards.json", "by-template.json"):
        if not (cards_dir / name).is_file():
            problems.append(f"missing animation cards index: {name}")
    generic_names = {"素材", "PPT", "ppt", "目录页", "模板修改注意事项（必读）"}
    for pattern in catalog["patterns"]:
        if pattern.get("layer") != "card":
            continue
        if pattern["name"] in generic_names:
            problems.append(f"card uses a generic name: {pattern['id']}")
        recipe_ref = pattern.get("recipe")
        if not recipe_ref:
            continue
        recipe_file = ROOT / recipe_ref
        if not recipe_file.is_file():
            problems.append(f"missing card recipe: {recipe_ref}")
            continue
        try:
            recipe = json.loads(recipe_file.read_text(encoding="utf-8"))
        except json.JSONDecodeError as exc:
            problems.append(f"invalid card recipe {recipe_ref}: {exc}")
            continue
        for entry in recipe.get("slides", []):
            effects = entry.get("effects") or []
            if len(effects) > 6:
                problems.append(f"{recipe_ref} has more than 6 effects")
            seen_shapes: set[str] = set()
            for row in effects:
                effect = str(row.get("effect") or "")
                if effect.startswith("path_"):
                    problems.append(f"{recipe_ref} still contains unsafe path: {effect}")
                if float(row.get("duration") or 0) > 1.5:
                    problems.append(f"{recipe_ref} exceeds safe 1.5s duration")
                shape = str(row.get("shape") or "")
                if shape in seen_shapes:
                    problems.append(f"{recipe_ref} repeats shape in one slide: {shape}")
                seen_shapes.add(shape)
    if json_examples < 13:
        problems.append(
            f"expected at least 13 checked JSON examples, found {json_examples}"
        )
    search_result = run_cli(
        "animations", "search", "四张卡片 依次出现", "--json", "--limit", "1"
    )
    try:
        matches = json.loads(search_result.stdout)
        if search_result.returncode != 0 or matches[0]["id"] != "content-stagger-assembly":
            problems.append("animations search CLI did not resolve the stagger pattern")
    except Exception as exc:
        problems.append(f"animations search CLI returned invalid JSON: {exc}")
    show_result = run_cli(
        "animations", "show", "content-stagger-assembly", "--json"
    )
    try:
        shown = json.loads(show_result.stdout)
        if show_result.returncode != 0 or not Path(shown["doc_path"]).is_file():
            problems.append("animations show CLI did not resolve its Markdown document")
    except Exception as exc:
        problems.append(f"animations show CLI returned invalid JSON: {exc}")
    return len(markdown)


def check_animation_library_coverage(problems: list[str]) -> dict[str, object]:
    """Verify that the generated library accounts for every source slide."""
    library = ROOT / "references" / "animation-library"
    corpus = library / "corpus"
    try:
        manifest = json.loads((corpus / "manifest.json").read_text(encoding="utf-8"))
        coverage = json.loads((library / "coverage.json").read_text(encoding="utf-8"))
        catalog = json.loads((library / "index.json").read_text(encoding="utf-8"))
        page_map = [
            json.loads(line)
            for line in (library / "page-map.jsonl").read_text(encoding="utf-8").splitlines()
            if line.strip()
        ]
        review_queue = [
            line
            for line in (library / "review-queue.jsonl")
            .read_text(encoding="utf-8")
            .splitlines()
            if line.strip()
        ]
    except (OSError, json.JSONDecodeError) as exc:
        problems.append(f"animation learning ledger is unreadable: {exc}")
        return {"pages": 0}

    expected_pages = int(manifest["slide_path_count"])
    if len(page_map) != expected_pages:
        problems.append(
            f"page-map covers {len(page_map)} pages, expected {expected_pages}"
        )
    keys = [(record["file_id"], record["slide"]) for record in page_map]
    if len(keys) != len(set(keys)):
        problems.append("page-map has duplicate file_id/slide targets")
    if review_queue or coverage.get("needs_review") != 0:
        problems.append("animation review queue is not empty")
    if coverage.get("corpus", {}).get("slide_path_count") != expected_pages:
        problems.append("coverage report disagrees with corpus manifest")
    if not all(coverage.get("mapping_invariants", {}).values()):
        problems.append("coverage mapping invariants contain a false value")

    catalog_patterns = {
        pattern["id"]: pattern for pattern in catalog.get("patterns", [])
    }
    generated = {
        pattern_id: pattern
        for pattern_id, pattern in catalog_patterns.items()
        if pattern.get("generated")
    }
    referenced = {
        pattern_id
        for record in page_map
        for pattern_id in record.get("pattern_ids", [])
    }
    missing = sorted(referenced - set(catalog_patterns))
    if missing:
        problems.append(f"page-map references missing patterns: {missing}")
    categories = {str(pattern["category"]) for pattern in generated.values()}
    for category in (
        "entrance-sequence",
        "timing-grammar",
        "morph-state",
        "transition",
        "media",
    ):
        if category not in categories:
            problems.append(f"generated catalog is missing category: {category}")

    for record in page_map:
        status = record.get("status")
        if status not in {"classified", "excluded", "needs-review"}:
            problems.append(f"unknown page status at {record.get('file_id')}:{record.get('slide')}")
        if status == "classified" and not record.get("pattern_ids"):
            problems.append(
                f"classified page has no mechanism: {record.get('file_id')}:{record.get('slide')}"
            )
        if status == "excluded" and not record.get("exclusion_reason"):
            problems.append(
                f"excluded page has no reason: {record.get('file_id')}:{record.get('slide')}"
            )
        patterns_on_page = record.get("pattern_ids") or []
        engines = set(record.get("engines") or [])
        if status == "classified":
            if "morph" in engines and not any(
                item.startswith("morph-") for item in patterns_on_page
            ):
                problems.append(
                    f"Morph page has no semantic guide: {record['file_id']}:{record['slide']}"
                )
            if "media" in engines and not any(
                item.startswith("media-") for item in patterns_on_page
            ):
                problems.append(
                    f"media page has no media guide: {record['file_id']}:{record['slide']}"
                )
            if "timing" in engines and record.get("chain_signatures") and not any(
                item.startswith("chain-") for item in patterns_on_page
            ):
                problems.append(
                    f"timing page has no object chain: {record['file_id']}:{record['slide']}"
                )

    by_key = {
        (record["file_id"], int(record["slide"])): record for record in page_map
    }
    expected_instruction_pages = (
        ("f0008", 1),
        ("f0040", 1),
        ("f0041", 2),
        ("f0054", 1),
        ("f0058", 1),
    )
    for key in expected_instruction_pages:
        record = by_key.get(key)
        if not record or record.get("exclusion_reason") != "instruction-page-within-sample":
            problems.append(f"visual tutorial exclusion missing: {key}")
    expected_animation_pages = (("f0040", 5), ("f0041", 1), ("f0058", 3))
    for key in expected_animation_pages:
        record = by_key.get(key)
        if not record or record.get("status") != "classified":
            problems.append(f"real animation page was wrongly excluded: {key}")

    generated_docs = {
        Path(str(pattern["doc"])).name for pattern in generated.values()
    }
    for path in (library / "patterns").glob("*.md"):
        text = path.read_text(encoding="utf-8")
        if (
            "generated by scripts/build_animation_library.py" in text
            and path.name not in generated_docs
        ):
            problems.append(f"orphan generated pattern document: {path.name}")
    return {
        "pages": len(page_map),
        "generated_patterns": len(generated),
        "catalog_patterns": len(catalog_patterns),
        "statuses": coverage.get("statuses", {}),
    }


def check_example_spec(problems: list[str]) -> None:
    spec_path = ROOT / "templates" / "original-deck-example.json"
    try:
        data = json.loads(spec_path.read_text(encoding="utf-8"))
    except Exception as exc:
        problems.append(f"example spec unreadable: {exc}")
        return
    if data.get("_todo"):
        problems.append("example spec still contains _todo")
    if not data.get("slides"):
        problems.append("example spec has no slides")


def check_doctor(problems: list[str]) -> dict:
    version = run_cli("--version")
    if version.returncode != 0 or "motion-ppt" not in version.stdout:
        problems.append(f"--version failed: {version.stdout!r} {version.stderr!r}")
    completed = run_cli("doctor", "--json")
    if completed.returncode != 0:
        problems.append(f"doctor exited {completed.returncode}: {completed.stdout} {completed.stderr}")
        return {}
    try:
        report = json.loads(completed.stdout)
    except Exception as exc:
        problems.append(f"doctor --json output not valid JSON: {exc}")
        return {}
    if not report.get("ok"):
        problems.append("doctor report ok=false")
    names = {check["name"] for check in report.get("checks", [])}
    for required in (
        "python",
        "lxml",
        "python-pptx",
        "animation-presets",
        "transitions",
        "animation-playbooks",
        "builtin-templates",
        "example-deck",
        "original-design",
        "font-system",
    ):
        if required not in names:
            problems.append(f"doctor report missing check: {required}")
    return report


def main() -> int:
    problems: list[str] = []
    summary = {
        "links_checked": check_markdown_links(problems),
        "commands_checked": check_documented_commands(problems),
        "docs_paths_checked": check_no_parent_relative_paths(problems),
        "references_checked": check_references(problems),
        "animation_playbooks_checked": check_animation_library(problems),
        "animation_coverage_checked": check_animation_library_coverage(problems),
        "templates_checked": check_templates(problems),
        "registries_checked": True,
        "doctor": check_doctor(problems),
    }
    check_registries(problems)
    check_example_spec(problems)
    summary["ok"] = not problems
    summary["problems"] = problems
    SUMMARY_PATH.write_text(
        json.dumps(summary, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0 if not problems else 1


if __name__ == "__main__":
    raise SystemExit(main())
