#!/usr/bin/env python3
"""Tests for reference-deck dissection, imitation and mandatory backup-before-modify."""
from __future__ import annotations

import json
import subprocess
import sys
import tempfile
from pathlib import Path
from unittest.mock import patch

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
CLI = SCRIPTS / "motion_ppt.py"
sys.path.insert(0, str(SCRIPTS))

import motion_ppt as motion  # noqa: E402
import pptx_decks as decks  # noqa: E402
import reference_deck as reference  # noqa: E402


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


def add_textbox(slide, name: str, text: str, x: float, y: float, w: float, h: float, pt: int = 20):
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    shape.name = name
    frame = shape.text_frame
    frame.word_wrap = True
    frame.text = text
    for paragraph in frame.paragraphs:
        for run in paragraph.runs:
            run.font.size = Pt(pt)
    return shape


def build_reference(path: Path) -> Path:
    """A 3-slide reference deck with group, text slots and native animations."""
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    s1 = prs.slides.add_slide(blank)
    badge = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.2), Inches(0.2), Inches(0.6), Inches(0.6))
    badge.name = "Accent Badge"
    band = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(1.2))
    band.name = "Top Band"
    add_textbox(s1, "Deck Title", "参考模板标题", 1.0, 1.6, 9.0, 1.0, 36)
    add_textbox(s1, "Deck Subtitle", "参考模板副标题", 1.0, 2.9, 8.0, 0.7, 20)

    s2 = prs.slides.add_slide(blank)
    group = s2.shapes.add_group_shape()
    group.name = "Content Group"
    group.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.0), Inches(5.0), Inches(3.0))
    add_textbox(s2, "Point One", "第一部分：背景", 1.1, 1.4, 4.2, 0.8, 24)
    add_textbox(s2, "Point Two", "第二部分：方法", 1.1, 2.5, 4.2, 0.8, 24)

    s3 = prs.slides.add_slide(blank)
    add_textbox(s3, "Closing Title", "谢谢观看", 3.0, 3.0, 7.0, 1.0, 32)
    prs.save(path)

    spec, plan = motion.auto_plan_spec(path, profile="business", transition="fade")
    assert plan["effects_planned"] > 0
    spec_path = path.with_suffix(".motion.json")
    spec_path.write_text(json.dumps(spec, ensure_ascii=False, indent=2), encoding="utf-8")
    animated = path.with_name("animated.pptx")
    motion.apply_motion_spec(path, spec_path, animated)
    return animated


def make_edits(source: Path, edits_path: Path, replacement: str = "模仿后的新标题") -> dict:
    scaffold = decks.scaffold_edits(source, edits_path, overwrite=True)
    assert scaffold["edits"]
    scaffold["edits"][0]["new_text"] = replacement
    for entry in scaffold["edits"]:
        entry.pop("_todo", None)
    edits_path.write_text(json.dumps(scaffold, ensure_ascii=False, indent=2), encoding="utf-8")
    return scaffold


def test_analyze_reference_reports_structure_layers_motion_logic():
    with tempfile.TemporaryDirectory() as tmp:
        source = build_reference(Path(tmp) / "raw.pptx")
        report = reference.analyze_reference(source)
        assert report["ok"] is True
        assert report["slide_count"] == 3
        assert report["text_slot_count"] >= 5
        assert len(report["logic_flow"]) == 3
        assert all("role" in row and "transition" in row for row in report["logic_flow"])

        assert len(report["layers"]) == 3
        z0 = report["layers"][0]["z_order"]
        assert [item["name"] for item in z0 if item["depth"] == 0][:2] == ["Accent Badge", "Top Band"]
        assert any(item["is_group"] for item in report["layers"][1]["z_order"])
        assert any(item["depth"] == 1 for item in report["layers"][1]["z_order"])
        assert any(
            occ["kind"] == "occlusion" and occ["above"] == "Top Band"
            for occ in report["layers"][0]["occlusions"]
        )

        assert report["animation_dna"]["object_effect_count"] > 0
        assert report["animation_dna"]["slides_with_object_animation"] >= 1
        assert report["animation_dna"]["top_effects"]
        assert report["blueprint"]["preserve_master_and_layouts"] is True
        assert any("备份" in note for note in report["blueprint"]["notes"])

        markdown = reference.format_report(report)
        for heading in ("# 参考 PPT 解剖报告", "## 逻辑结构", "## 版式家族", "## 视觉 DNA",
                        "## 图层与组合关系", "## 动画与转场", "## 模仿蓝图"):
            assert heading in markdown


def test_backup_source_verified_sha256():
    with tempfile.TemporaryDirectory() as tmp:
        source = build_reference(Path(tmp) / "raw.pptx")
        before = source.read_bytes()
        backup_dir = Path(tmp) / "safe_backup"
        result = reference.backup_source(source, backup_dir)
        assert result["ok"] is True and result["verified"] is True
        assert result["sha256"] == reference.sha256_file(source)
        backup = Path(result["backup"])
        assert backup.is_file() and backup.parent == backup_dir
        assert backup.read_bytes() == before
        assert source.read_bytes() == before


def test_imitate_in_place_backs_up_and_preserves_animations():
    with tempfile.TemporaryDirectory() as tmp:
        source = build_reference(Path(tmp) / "raw.pptx")
        before_bytes = source.read_bytes()
        before_sha = reference.sha256_file(source)
        edits_path = Path(tmp) / "edits.json"
        make_edits(source, edits_path)
        backup_dir = Path(tmp) / "backup"

        result = reference.imitate_in_place(source, edits_path, backup_dir=backup_dir)
        assert result["ok"] is True and result["in_place"] is True
        assert result["backup"]["verified"] is True
        assert result["backup"]["sha256"] == before_sha
        assert Path(result["backup"]["backup"]).read_bytes() == before_bytes
        assert result["animation_preservation"]["checked"] is True
        assert result["animation_preservation"]["preserved"] is True
        assert result["validated"] is True
        # Report must not expose deleted temp workspace paths.
        assert ".imitate-" not in result["build"]["output"]
        assert ".imitate-" not in result["build"]["template"]["path"]
        assert motion.validate_deck(source)["ok"]

        prs = Presentation(source)
        texts = [shape.text for shape in prs.slides[0].shapes if shape.has_text_frame]
        assert "模仿后的新标题" in texts


def test_imitate_in_place_failure_keeps_source_intact():
    with tempfile.TemporaryDirectory() as tmp:
        source = build_reference(Path(tmp) / "raw.pptx")
        before = source.read_bytes()
        edits_path = Path(tmp) / "edits.json"
        spec = make_edits(source, edits_path)
        spec["selected_slides"] = [1, 99]
        edits_path.write_text(json.dumps(spec, ensure_ascii=False, indent=2), encoding="utf-8")
        backup_dir = Path(tmp) / "backup"

        try:
            reference.imitate_in_place(source, edits_path, backup_dir=backup_dir)
        except Exception as exc:
            assert "slide" in str(exc).lower() or "selected" in str(exc).lower()
        else:
            raise AssertionError("invalid selected_slides were accepted")
        assert source.read_bytes() == before
        assert len(list(backup_dir.glob("*.pptx"))) == 1


def test_animation_loss_gate_blocks_overwrite_unless_explicit():
    with tempfile.TemporaryDirectory() as tmp:
        source = build_reference(Path(tmp) / "raw.pptx")
        before = source.read_bytes()
        edits_path = Path(tmp) / "edits.json"
        make_edits(source, edits_path)
        backup_dir = Path(tmp) / "backup"
        fake_loss = {"checked": True, "retained_slides": 3, "preserved": False, "mismatches": [{"from_slide": 1}]}

        with patch.object(reference, "_animation_preservation", return_value=fake_loss):
            try:
                reference.imitate_in_place(source, edits_path, backup_dir=backup_dir)
            except reference.ReferenceError as exc:
                assert "animation/transition loss" in str(exc)
            else:
                raise AssertionError("animation loss was silently accepted")
            assert source.read_bytes() == before
            assert len(list(backup_dir.glob("*.pptx"))) == 1

            result = reference.imitate_in_place(
                source, edits_path, backup_dir=backup_dir, allow_animation_loss=True
            )
            assert result["ok"] is True
            assert result["animation_preservation"]["preserved"] is False
            assert source.read_bytes() != before


def test_imitate_cli_end_to_end():
    with tempfile.TemporaryDirectory() as tmp:
        source = build_reference(Path(tmp) / "raw.pptx")
        report_md = Path(tmp) / "anatomy.md"
        report_json = Path(tmp) / "anatomy.json"
        run_cli("imitate", "analyze", source, "--report", report_md, "--out", report_json)
        anatomy = json.loads(report_json.read_text(encoding="utf-8"))
        assert anatomy["slide_count"] == 3
        assert "## 模仿蓝图" in report_md.read_text(encoding="utf-8")

        backup_dir = Path(tmp) / "cli_backup"
        backup_result = json.loads(
            run_cli("imitate", "backup", source, "--backup-dir", backup_dir).stdout
        )
        assert backup_result["verified"] is True
        assert Path(backup_result["backup"]).is_file()

        edits_path = Path(tmp) / "edits.json"
        make_edits(source, edits_path, "命令行原位模仿")
        build_result = json.loads(
            run_cli(
                "imitate", "build", source, edits_path,
                "--in-place", "--backup-dir", backup_dir,
            ).stdout
        )
        assert build_result["ok"] is True
        assert build_result["animation_preservation"]["preserved"] is True
        prs = Presentation(source)
        assert any(
            shape.has_text_frame and "命令行原位模仿" in shape.text
            for shape in prs.slides[0].shapes
        )


if __name__ == "__main__":
    tests = [value for key, value in sorted(globals().items()) if key.startswith("test_")]
    for test in tests:
        test()
        print("PASS", test.__name__)
