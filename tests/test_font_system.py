#!/usr/bin/env python3
"""Tests for the typography system and click-budget lint rule."""
from __future__ import annotations

import json
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

import font_kit  # noqa: E402
import motion_ppt as motion  # noqa: E402

PY = sys.executable
CLI = ROOT / "scripts" / "motion_ppt.py"


def run_cli(*args: object, expect: int = 0) -> subprocess.CompletedProcess[str]:
    proc = subprocess.run(
        [PY, "-X", "utf8", str(CLI), *map(str, args)],
        capture_output=True,
        text=True,
        encoding="utf-8",
    )
    assert proc.returncode == expect, (args, proc.returncode, proc.stdout, proc.stderr)
    return proc


def _write_font_set(folder: Path, stems: list[str]) -> dict[str, str]:
    folder.mkdir(parents=True, exist_ok=True)
    for stem in stems:
        (folder / f"{stem}.ttf").write_bytes(b"fake")
    return {"MOTION_PPT_FONT_DIRS": str(folder)}


def test_probe_uses_portable_dirs_and_aliases():
    with tempfile.TemporaryDirectory() as tmp:
        env = _write_font_set(
            Path(tmp) / "fonts",
            ["msyh", "msyhbd", "simsun", "seguisb", "segoeui", "consola"],
        )
        report = font_kit.probe_fonts(env=env)
        assert report["ok"] is True
        roles = report["roles"]
        assert roles["display_cn"]["primary"] == "Microsoft YaHei"
        assert roles["body_cn"]["primary"] == "Microsoft YaHei"
        assert roles["serif_cn"]["primary"] == "SimSun"
        assert roles["display_en"]["primary"] == "Segoe UI Semibold"
        assert roles["body_en"]["primary"] == "Segoe UI"
        assert roles["mono"]["primary"] == "Consolas"


def test_recommend_styles_and_size_ladder():
    with tempfile.TemporaryDirectory() as tmp:
        env = _write_font_set(Path(tmp) / "fonts", ["msyh", "simsun", "seguisb", "segoeui", "consola"])
        for style in font_kit.STYLE_PRESETS:
            report = font_kit.recommend_fonts(style, env=env)
            assert report["ok"] and report["style"] == style
            assert set(report["fonts"]) >= {"display_cn", "body_cn", "display_en", "body_en", "mono"}
            assert report["size_ladder_pt"]["body"]["min"] == font_kit.BODY_FLOOR_PT
            assert report["size_ladder_pt"]["caption"]["min"] == font_kit.HARD_FLOOR_PT
        try:
            font_kit.recommend_fonts("unknown-style", env=env)
        except ValueError:
            pass
        else:
            raise AssertionError("unknown style should raise ValueError")


def _make_deck(path: Path, runs: list[tuple[str, str, float | None]]) -> None:
    from pptx import Presentation
    from pptx.util import Inches, Pt

    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(3))
    para = box.text_frame.paragraphs[0]
    for family, ea_family, pt in runs:
        run = para.add_run()
        run.text = "Sample"
        run.font.name = family
        if pt is not None:
            run.font.size = Pt(pt)
        if ea_family:
            ns = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
            ea = font_kit.etree.SubElement(run._r.get_or_add_rPr(), f"{ns}ea")
            ea.set("typeface", ea_family)
    prs.save(path)


def test_audit_detects_small_missing_and_sprawl():
    with tempfile.TemporaryDirectory() as tmp:
        deck = Path(tmp) / "bad.pptx"
        _make_deck(
            deck,
            [
                ("Microsoft YaHei", "Microsoft YaHei", 9.0),
                ("Segoe UI", None, 14.0),
                ("Arial", None, 16.0),
                ("imaginary-font-xyz", None, 12.0),
            ],
        )
        report = font_kit.audit_deck_fonts(deck)
        rules = {item["rule"] for item in report["findings"]}
        assert "font-too-small" in rules
        assert "font-unavailable" in rules
        assert report["ok"] is False

        good = Path(tmp) / "good.pptx"
        _make_deck(
            good,
            [
                ("Microsoft YaHei", "Microsoft YaHei", 14.0),
                ("Consolas", None, 11.0),
            ],
        )
        clean = font_kit.audit_deck_fonts(good)
        assert clean["ok"] and clean["warn_count"] == 0


def test_click_budget_lint_rewards_cascade_and_flags_click_heavy_slides():
    slide = {"shapes": [{"id": i + 1, "name": f"Card {i + 1}"} for i in range(6)]}
    cascade = [
        {"shape": "Card 1", "effect": "entrance_fade", "trigger": "on-click", "delay_ms": 0},
        *[
            {"shape": f"Card {i}", "effect": "entrance_fade",
             "trigger": "with-previous", "delay_ms": i * 80}
            for i in range(2, 7)
        ],
    ]
    assert not [f for f in motion.lint_slide_rows(slide, cascade) if f["rule"] == "click-budget"]

    click_heavy = [
        {"shape": f"Card {i}", "effect": "entrance_fade",
         "trigger": "on-click", "delay_ms": 0}
        for i in range(1, 7)
    ]
    findings = motion.lint_slide_rows(slide, click_heavy)
    assert any(f["rule"] == "click-budget" and f["severity"] == "info" for f in findings)
    assert any(f["rule"] == "beat-count" for f in findings)

    interactive = [
        {"shape": "Card 1", "effect": "entrance_fade",
         "trigger": "on-click", "trigger_shape": "Button A", "delay_ms": 0},
        {"shape": "Card 2", "effect": "exit_fade",
         "trigger": "on-click", "trigger_shape": "Button B", "delay_ms": 0},
    ]
    assert not [f for f in motion.lint_slide_rows(slide, interactive) if f["rule"] == "click-budget"]


def test_fonts_cli_end_to_end():
    probe = json.loads(run_cli("fonts", "probe", "--json").stdout)
    assert probe["ok"] and probe["roles"]
    rec = json.loads(run_cli("fonts", "recommend", "--style", "business", "--json").stdout)
    assert rec["style"] == "business" and rec["size_ladder_pt"]
    doctor = json.loads(run_cli("doctor", "--json").stdout)
    assert any(c["name"] == "font-system" and c["ok"] for c in doctor["checks"])
    with tempfile.TemporaryDirectory() as tmp:
        deck = Path(tmp) / "good.pptx"
        _make_deck(deck, [("Microsoft YaHei", "Microsoft YaHei", 14.0)])
        audit = json.loads(run_cli("fonts", "audit", deck, "--strict", "--json").stdout)
        assert audit["ok"] and audit["warn_count"] == 0
