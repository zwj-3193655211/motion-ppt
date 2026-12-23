#!/usr/bin/env python3
"""End-to-end tests for visual craft audit, quick-verify, and staged publishing."""
from __future__ import annotations

import json
import subprocess
import sys
import tempfile
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt


ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
CLI = SCRIPTS / "motion_ppt.py"
sys.path.insert(0, str(SCRIPTS))

import motion_ppt as motion  # noqa: E402
import pptx_visual_audit as visual  # noqa: E402


def run_cli(*args: object, expect: int = 0) -> subprocess.CompletedProcess[str]:
    command = [sys.executable, "-X", "utf8", str(CLI), *(str(a) for a in args)]
    completed = subprocess.run(
        command,
        cwd=str(ROOT),
        capture_output=True,
        text=True,
        encoding="utf-8",
    )
    if completed.returncode != expect:
        raise AssertionError(
            f"command failed ({completed.returncode}!={expect}): {command}\n"
            f"stdout:\n{completed.stdout}\nstderr:\n{completed.stderr}"
        )
    return completed


def add_text(slide, text: str, x: float, y: float, w: float, h: float,
             pt: float, color: tuple[int, int, int], fill: tuple[int, int, int] | None = None):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h)
    )
    if fill is None:
        shape.fill.background()
    else:
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor(*fill)
    shape.line.fill.background()
    frame = shape.text_frame
    frame.word_wrap = True
    para = frame.paragraphs[0]
    run = para.add_run()
    run.text = text
    run.font.size = Pt(pt)
    run.font.color.rgb = RGBColor(*color)
    return shape


def build_problem_deck(path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_text(slide, "这是一段浅色背景上的白色文字", 0.6, 0.5, 6.0, 0.6,
             20, (255, 255, 255))
    add_text(slide, "小字号测试", 0.6, 1.4, 4.0, 0.4,
             8, (30, 30, 30))
    left = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(2.4), Inches(2.0), Inches(1.2))
    left.fill.solid()
    left.fill.fore_color.rgb = RGBColor(20, 40, 80)
    left.line.fill.background()
    right = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(2.65), Inches(2.4), Inches(2.0), Inches(1.2))
    right.fill.solid()
    right.fill.fore_color.rgb = RGBColor(20, 40, 80)
    right.line.fill.background()
    add_text(slide, "被横线穿过的正文内容", 0.6, 4.4, 6.0, 0.8, 18, (20, 20, 20))
    rule = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(4.75), Inches(6.0), Inches(0.02))
    rule.fill.solid()
    rule.fill.fore_color.rgb = RGBColor(200, 30, 30)
    rule.line.fill.background()
    prs.save(path)


def build_clean_deck(path: Path) -> list[str]:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    names: list[str] = []
    for index in range(2):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        title = add_text(slide, f"第 {index + 1} 页：清晰的标题", 0.6, 0.6, 8.0, 0.8,
                         28, (20, 20, 20))
        body = add_text(slide, "正文内容使用足够对比度与舒适行距。", 0.6, 1.8, 8.0, 1.0,
                        18, (40, 40, 40))
        if index == 0:
            names = [title.name, body.name]
    prs.save(path)
    return names


def main() -> int:
    with tempfile.TemporaryDirectory(prefix="motion-ppt-audit-test-") as tmp:
        work = Path(tmp)
        problem = work / "problem.pptx"
        clean = work / "clean.pptx"
        build_problem_deck(problem)
        clean_names = build_clean_deck(clean)

        result = visual.audit_pptx(problem)
        rules = {item["rule"] for item in result["findings"]}
        for expected in (
            "contrast-floor",
            "typography-tiny",
            "crowded_sibling_panels",
            "rule_crosses_text",
        ):
            assert expected in rules, (expected, sorted(rules))
        assert not visual.audit_pptx(problem, strict=True)["ok"]
        assert visual.audit_pptx(clean, strict=True)["ok"]
        assert visual.audit_pptx(ROOT / "skill intro.pptx", strict=True)["ok"]
        assert visual.audit_pptx(ROOT / "templates/demo-native-motion.pptx", strict=True)["ok"]

        run_cli("visual-audit", problem, "--json")
        run_cli("visual-audit", problem, "--strict", expect=1)

        spec = work / "motion.json"
        spec.write_text(json.dumps({
            "version": 1,
            "slides": [
                {
                    "slide": 1,
                    "effects": [
                        {"shape": clean_names[0], "effect": "entrance_fade", "trigger": "on-click"},
                        {"shape": clean_names[1], "effect": "entrance_fade", "trigger": "on-click"},
                    ],
                }
            ],
        }, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        final = work / "final.pptx"
        report = work / "verify-report.json"
        run_cli("quick-verify", clean, "--spec", spec, final, "--strict", "--report", report)
        payload = json.loads(report.read_text(encoding="utf-8"))
        assert payload["ok"] and payload["published"] == str(final)
        assert payload["validation"]["animation_slides_checked"] >= 1
        assert payload["visual_audit"]["warn_count"] == 0
        assert payload["backup"] is None

        # Overwriting creates a timestamped backup with the previous content.
        before = final.read_bytes()
        run_cli("publish-draft", clean, final, "--overwrite", "--json")
        backups = list((work / "backup").glob("final.*.pptx"))
        assert len(backups) == 1 and backups[0].read_bytes() == before

        # Strict publish refuses a deck with visual warnings and leaves output untouched.
        blocked = work / "blocked.pptx"
        run_cli("publish-draft", problem, blocked, "--strict", expect=2)
        assert not blocked.exists()

        # Doctor advertises the visual audit rules.
        doctor = json.loads(run_cli("doctor", "--json").stdout)
        assert any(c["name"] == "visual-audit" and c["ok"] for c in doctor["checks"])
        assert motion.SKILL_VERSION == "1.13.0"

    print(json.dumps({"ok": True, "tests": "visual-audit, quick-verify, publish-draft, backup"}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
