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
    for pack in packs:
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
        "builtin-templates",
        "example-deck",
        "original-design",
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
