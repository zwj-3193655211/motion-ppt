#!/usr/bin/env python3
"""End-to-end structural self-test for motion-ppt.

This validates OOXML semantics and package preservation. It does not claim to
play the deck in Microsoft PowerPoint; final visual playback still belongs in
PowerPoint Slide Show / Animation Pane.
"""
from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import zipfile
from collections import Counter
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches


ROOT = Path(__file__).resolve().parents[1]
WORKSPACE = ROOT.parent
SCRIPTS = ROOT / "scripts"
OUT = ROOT / "tests" / "output"
CLI = SCRIPTS / "motion_ppt.py"
sys.path.insert(0, str(SCRIPTS))

import pptx_animations as anim  # noqa: E402
import pptx_transitions as trans  # noqa: E402
import motion_ppt as motion  # noqa: E402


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


def add_box(slide, name: str, text: str, x: float, y: float, w: float, h: float, color):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(x),
        Inches(y),
        Inches(w),
        Inches(h),
    )
    shape.name = name
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(*color)
    shape.line.color.rgb = RGBColor(255, 255, 255)
    frame = shape.text_frame
    frame.text = text
    for paragraph in frame.paragraphs:
        for run in paragraph.runs:
            run.font.color.rgb = RGBColor(255, 255, 255)
            run.font.size = Inches(0.22)
    return shape


def build_sample_deck(path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    slide1 = prs.slides.add_slide(blank)
    add_box(slide1, "Title", "Motion", 0.8, 0.6, 6.4, 1.0, (24, 52, 92))
    add_box(slide1, "Hero", "HERO", 1.1, 2.0, 5.2, 3.4, (19, 122, 147))
    add_box(slide1, "Caption", "Native PowerPoint animation", 7.0, 2.7, 5.1, 1.2, (79, 91, 112))

    slide2 = prs.slides.add_slide(blank)
    add_box(slide2, "Title", "Morph + pulse", 1.6, 0.7, 8.4, 1.0, (24, 52, 92))
    add_box(slide2, "Hero", "HERO", 5.8, 2.0, 6.3, 3.9, (19, 122, 147))
    add_box(slide2, "Card", "Exit", 0.8, 2.3, 3.6, 1.8, (179, 92, 59))

    slide3 = prs.slides.add_slide(blank)
    add_box(slide3, "Reveal", "Hidden until Button is clicked", 3.6, 2.5, 6.2, 2.1, (43, 102, 78))
    add_box(slide3, "Button", "SHOW", 0.8, 1.0, 2.2, 1.0, (179, 92, 59))
    add_box(slide3, "Subnote", "Follows the same button with a delay", 3.6, 4.9, 4.8, 0.8, (79, 91, 112))
    add_box(slide3, "Footer", "Timed advance example", 0.8, 6.3, 4.8, 0.7, (79, 91, 112))

    slide4 = prs.slides.add_slide(blank)
    add_box(slide4, "Untouched", "Must remain byte-identical", 1.0, 2.0, 6.0, 2.0, (79, 91, 112))
    prs.save(path)


def write_spec(path: Path) -> None:
    spec = {
        "version": 1,
        "defaults": {"trigger": "with-previous", "duration": 0.6},
        "slides": [
            {
                "slide": 1,
                "transition": {"effect": "fade", "duration": 0.35},
                "effects": [
                    {"shape": "Title", "effect": "entrance_fade", "delay_ms": 0, "duration": 0.45},
                    {
                        "shape": "Hero",
                        "effect": "entrance_fade",
                        "delay_ms": 150,
                        "duration": 0.75,
                        "accelerate": 0.2,
                        "decelerate": 0.3,
                    },
                    {
                        "shape": "Hero",
                        "effect": "path_up",
                        "delay_ms": 150,
                        "duration": 1.1,
                        "bounce_end": 0.3,
                        "effect_options": {"relative": True},
                    },
                    {"shape": "Caption", "effect": "entrance_fade", "delay_ms": 350, "duration": 0.5},
                ],
            },
            {
                "slide": 2,
                "transition": {
                    "effect": "morph",
                    "duration": 1.0,
                    "effect_options": {"morph_by": "object"},
                },
                "morph_pairs": [
                    {"key": "hero", "from_shape": "Hero", "to_shape": "Hero"}
                ],
                "effects": [
                    {
                        "shape": "Title",
                        "effect": "entrance_wipe",
                        "effect_options": {"direction": "right"},
                        "delay_ms": 0,
                        "duration": 0.4,
                    },
                    {
                        "shape": "Hero",
                        "effect": "emphasis_grow_shrink",
                        "effect_options": {"size": 108},
                        "delay_ms": 200,
                        "duration": 0.5,
                        "repeat_count": 2,
                        "auto_reverse": True,
                    },
                    {
                        "shape": "Card",
                        "effect": "exit_fade",
                        "delay_ms": 800,
                        "duration": 0.4,
                        "after_effect": "hide",
                    },
                ],
            },
            {
                "slide": 3,
                "transition": {
                    "effect": "fade",
                    "duration": 0.4,
                    "advance_mode": "both",
                    "advance_after": 3.0,
                },
                "effects": [
                    {
                        "shape": "Reveal",
                        "trigger_shape": "Button",
                        "effect": "entrance_zoom",
                        "effect_options": {"direction": "in"},
                        "trigger": "on-click",
                        "delay_ms": 100,
                        "duration": 0.5,
                    },
                    {
                        "shape": "Subnote",
                        "trigger_shape": "Button",
                        "effect": "entrance_fade",
                        "trigger": "on-click",
                        "delay_ms": 250,
                        "duration": 0.4,
                    },
                    {
                        "shape": "Footer",
                        "effect": "entrance_fade",
                        "trigger": "after-previous",
                        "duration": 0.4,
                    },
                ],
            },
        ],
    }
    path.write_text(json.dumps(spec, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def xml_part(path: Path, part: str) -> bytes:
    with zipfile.ZipFile(path) as package:
        return package.read(part)


def main() -> int:
    if OUT.exists():
        shutil.rmtree(OUT)
    OUT.mkdir(parents=True)

    # Registry integrity.
    categories = Counter(
        info["category"] for info in anim.NATIVE_ANIMATIONS.values()
    )
    assert len(anim.NATIVE_ANIMATIONS) == 203
    assert categories == Counter(
        {"entrance": 53, "emphasis": 33, "path": 64, "exit": 53}
    ), categories
    assert "morph" in trans.NATIVE_TRANSITIONS

    source = OUT / "sample_input.pptx"
    spec = OUT / "sample_spec.json"
    output = OUT / "sample_output.pptx"
    report_path = OUT / "sample_report.json"
    build_sample_deck(source)
    write_spec(spec)

    before_rehearsal = source.read_bytes()
    preview = json.loads(run_cli("rehearse", source, spec, "--json").stdout)
    assert source.read_bytes() == before_rehearsal
    pages = preview["slides"]
    assert pages[1]["events"][0]["end_ms"] == 2200  # two reversed cycles + delay
    assert pages[2]["main_clicks"] == 0
    auto, button = pages[2]["events"]
    assert auto["kind"] == "entry" and button["kind"] == "shape"
    assert [r["start_ms"] for r in button["rows"]] == [100, 250]
    assert button["end_ms"] == 650
    assert pages[2]["warnings"] and not pages[0]["warnings"]
    assert "3000 ms" in run_cli("rehearse", source, spec, "--slides", "3").stdout
    assert pages[3]["events"] == []

    clicked = OUT / "clicked.json"
    clicked.write_text(json.dumps({
        "version": 1, "defaults": {"trigger": "on-click", "duration": 0.4},
        "slides": [{"slide": 1, "effects": [
            {"shape": "Title", "effect": "entrance_fade"},
            {"shape": "Hero", "effect": "entrance_fade", "trigger": "with-previous", "delay_ms": 100},
            {"shape": "Caption", "effect": "entrance_fade", "trigger": "after-previous", "delay_ms": 50},
            {"shape": "Hero", "effect": "exit_fade"},
        ]}],
    }), encoding="utf-8")
    cues = json.loads(run_cli("rehearse", source, clicked, "--slides", "1", "--json").stdout)
    first, second = cues["slides"][0]["events"]
    assert [r["start_ms"] for r in first["rows"]] == [0, 100, 550]
    assert first["end_ms"] == 950 and second["end_ms"] == 400
    assert second["index"] == 2

    def peer_rules(starts):
        rows = [
            {"shape": f"Point {i}", "effect": "entrance_fade", "delay_ms": start}
            for i, start in enumerate(starts, 1)
        ]
        return {item["rule"] for item in motion.lint_slide_rows({}, rows)}

    assert "peer-gap-mismatch" in peer_rules([0, 500, 1600])
    assert "peer-order" in peer_rules([0, 900, 500])
    assert not peer_rules([0, 500, 1000])

    applied = run_cli(
        "apply", source, spec, output, "--report", report_path
    )
    report = json.loads(report_path.read_text(encoding="utf-8"))
    assert report["effects_written"] == 10, report
    assert json.loads(run_cli("rehearse", output, "--json").stdout) == preview
    assert len(report["morph_pairs"]) == 1
    assert set(report["modified_slides"]) == {1, 2, 3}
    assert "4" not in [str(x) for x in report["modified_slides"]]

    # The slide omitted from the spec is untouched at package-part byte level.
    with zipfile.ZipFile(source) as before, zipfile.ZipFile(output) as after:
        slide_parts = [
            name
            for name in before.namelist()
            if re.fullmatch(r"ppt/slides/slide\d+\.xml", name)
        ]
        changed_parts = [
            name for name in slide_parts if before.read(name) != after.read(name)
        ]
        assert len(changed_parts) == 3, changed_parts
        assert any(name.endswith("slide4.xml") for name in slide_parts)
        assert all(
            before.read(name) == after.read(name)
            for name in before.namelist()
            if name not in report["modified_parts"]
        )

    validated = run_cli("validate", output, "--json")
    validation = json.loads(validated.stdout)
    assert validation["ok"], validation
    assert not validation["errors"]

    inspected = json.loads(
        run_cli("inspect", output, "--slides", "1-3", "--json").stdout
    )["slides"]
    s1, s2, s3 = inspected
    assert [row["effect"] for row in s1["rows"]] == [
        "entrance_fade",
        "entrance_fade",
        "path_up",
        "entrance_fade",
    ]
    assert {row["trigger"] for row in s1["rows"]} == {"with-previous"}
    assert s2["transition"]["effect"] == "morph"
    assert s2["transition"]["effect_options"]["morph_by"] == "object"
    assert [row["effect"] for row in s2["rows"]] == [
        "entrance_wipe",
        "emphasis_grow_shrink",
        "exit_fade",
    ]
    pulse = s2["rows"][1]
    assert pulse["repeat_count"] == 2 and pulse["auto_reverse"] is True
    assert pulse["effect_options"]["size"] == 108
    assert any(shape["name"] == "!!hero" for shape in s2["shapes"])
    s2_xml = etree.fromstring(xml_part(output, "ppt/slides/slide2.xml"))
    assert s2_xml.xpath(
        ".//mc:Choice[@Requires='p159']/p:transition/p159:morph[@option='byObject']",
        namespaces=motion.NS,
    )
    s3_rows = {row["shape_name"]: row for row in s3["rows"]}
    assert set(s3_rows) == {"Footer", "Reveal", "Subnote"}
    assert s3_rows["Reveal"]["effect"] == "entrance_zoom"
    assert s3_rows["Reveal"]["trigger_shape_name"] == "Button"
    assert s3_rows["Reveal"]["trigger"] == "on-click"
    assert s3_rows["Subnote"]["effect"] == "entrance_fade"
    assert s3_rows["Subnote"]["trigger_shape_name"] == "Button"
    assert s3_rows["Subnote"]["trigger"] == "on-click"
    assert s3_rows["Footer"]["trigger"] == "after-previous"
    assert s3["transition"]["effect"] == "fade"
    assert s3["transition"]["duration_ms"] == 400
    assert s3["transition"]["advance_after_ms"] == 3000
    assert s3["transition"]["advance_on_click"] is True

    # IDs inside every written timing branch are unique.
    for slide_part in ("ppt/slides/slide1.xml", "ppt/slides/slide2.xml", "ppt/slides/slide3.xml"):
        root = etree.fromstring(xml_part(output, slide_part))
        ids: list[str] = []
        for timing in motion.timing_roots(root):
            ids.extend(timing.xpath(".//p:cTn/@id", namespaces=motion.NS))
        assert len(ids) == len(set(ids)), (slide_part, ids)

    # The first slide uses p14:bounceEnd (MCE timing) and a direct fade
    # transition. Transition must precede the MCE timing carrier.
    s1_root = etree.fromstring(xml_part(output, "ppt/slides/slide1.xml"))
    child_names = [etree.QName(child).localname for child in s1_root]
    assert child_names == ["cSld", "clrMapOvr", "transition", "AlternateContent"], child_names
    assert s1_root.xpath(
        "./mc:AlternateContent/mc:Choice[@Requires='p14']/p:timing//p:cTn[@p14:presetBounceEnd]",
        namespaces=motion.NS,
    )

    # A transition-only edit on a slide whose existing timing is wrapped in
    # MCE must preserve that timing and keep transition before timing.
    transition_only_spec = OUT / "transition_only_on_mce.json"
    transition_only_out = OUT / "transition_only_on_mce.pptx"
    transition_only_spec.write_text(
        json.dumps(
            {
                "version": 1,
                "slides": [
                    {"slide": 1, "transition": {"effect": "push", "duration": 0.4}}
                ],
            }
        ),
        encoding="utf-8",
    )
    run_cli("apply", output, transition_only_spec, transition_only_out)
    out_root = etree.fromstring(xml_part(transition_only_out, "ppt/slides/slide1.xml"))
    out_names = [etree.QName(child).localname for child in out_root]
    assert out_names == ["cSld", "clrMapOvr", "transition", "AlternateContent"], out_names
    assert anim.object_animation_fingerprint(
        xml_part(output, "ppt/slides/slide1.xml")
    ) == anim.object_animation_fingerprint(
        xml_part(transition_only_out, "ppt/slides/slide1.xml")
    )

    # python-pptx round-trip keeps the generated timing fingerprints.
    roundtrip = OUT / "sample_pythonpptx_roundtrip.pptx"
    presentation = Presentation(output)
    presentation.save(roundtrip)
    with zipfile.ZipFile(output) as before, zipfile.ZipFile(roundtrip) as after:
        for slide_part in ("ppt/slides/slide1.xml", "ppt/slides/slide2.xml", "ppt/slides/slide3.xml"):
            assert anim.object_animation_fingerprint(
                before.read(slide_part)
            ) == anim.object_animation_fingerprint(after.read(slide_part))

    # Gorden compatibility: transition-only edit preserves existing click
    # animations, and python-pptx round-trip preserves all template timing.
    gorden_candidates = [
        WORKSPACE / "GordenPPTSkill" / "templates",
        Path.home() / ".agents" / "skills" / "GordenPPTSkill" / "templates",
    ]
    for chunk in os.environ.get("MOTION_PPT_TEMPLATE_LIBRARIES", "").split(os.pathsep):
        if chunk.strip():
            gorden_candidates.append(Path(chunk))
    gorden_root = next(
        (
            candidate
            for candidate in gorden_candidates
            if (candidate / "red-teaching-models" / "template.pptx").is_file()
        ),
        None,
    )
    gorden = (
        gorden_root / "red-teaching-models" / "template.pptx"
        if gorden_root is not None
        else WORKSPACE / "GordenPPTSkill" / "templates" / "red-teaching-models" / "template.pptx"
    )
    if gorden.is_file():
        gorden_out = OUT / "gorden_transition_only.pptx"
        gorden_spec = OUT / "gorden_spec.json"
        gorden_report = OUT / "gorden_report.json"
        gorden_spec.write_text(
            json.dumps(
                {
                    "version": 1,
                    "slides": [{"slide": 1, "transition": {"effect": "push", "duration": 0.4}}],
                },
                indent=2,
            ),
            encoding="utf-8",
        )
        run_cli(
            "apply",
            gorden,
            gorden_spec,
            gorden_out,
            "--report",
            gorden_report,
        )
        greport = json.loads(gorden_report.read_text(encoding="utf-8"))
        assert greport["modified_parts"] == ["ppt/slides/slide1.xml"], greport
        with zipfile.ZipFile(gorden) as before, zipfile.ZipFile(gorden_out) as after:
            slide_names = [
                n
                for n in before.namelist()
                if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)
            ]
            assert len(slide_names) == 30
            for name in slide_names:
                assert anim.object_animation_fingerprint(
                    before.read(name)
                ) == anim.object_animation_fingerprint(after.read(name)), name
            assert all(
                before.read(name) == after.read(name)
                for name in before.namelist()
                if name != "ppt/slides/slide1.xml"
            )
            # cSld content (everything except transition) stayed identical.
            roots_before = etree.fromstring(before.read("ppt/slides/slide1.xml"))
            roots_after = etree.fromstring(after.read("ppt/slides/slide1.xml"))
            c1 = roots_before.find(f"./{{{motion.NS['p']}}}cSld")
            c2 = roots_after.find(f"./{{{motion.NS['p']}}}cSld")
            assert etree.tostring(c1) == etree.tostring(c2)

        gorden_roundtrip = OUT / "gorden_roundtrip.pptx"
        prs = Presentation(gorden)
        prs.save(gorden_roundtrip)
        with zipfile.ZipFile(gorden) as before, zipfile.ZipFile(gorden_roundtrip) as after:
            for name in slide_names:
                assert anim.object_animation_fingerprint(
                    before.read(name)
                ) == anim.object_animation_fingerprint(after.read(name)), name

    # MCE (mc:AlternateContent) shape IDs may legitimately repeat across
    # mutually exclusive Choice/Fallback branches, but must stay unique inside
    # a branch and against the surrounding spTree. Validation also runs on
    # slides without timing.
    p_ns = motion.NS["p"]
    a_ns = motion.NS["a"]
    mc_ns = anim._MC_NS

    def mce_slide(choice_id: int, fallback_id: int, outer_id: int = 3) -> etree._Element:
        xml = f'''<p:sld xmlns:p="{p_ns}" xmlns:a="{a_ns}" xmlns:mc="{mc_ns}">
          <p:cSld><p:spTree>
            <mc:AlternateContent>
              <mc:Choice Requires="a14">
                <p:sp><p:nvSpPr><p:cNvPr id="{choice_id}" name="Choice"/></p:nvSpPr></p:sp>
              </mc:Choice>
              <mc:Fallback>
                <p:sp><p:nvSpPr><p:cNvPr id="{fallback_id}" name="Fallback"/></p:nvSpPr></p:sp>
              </mc:Fallback>
            </mc:AlternateContent>
            <p:sp><p:nvSpPr><p:cNvPr id="{outer_id}" name="Outer"/></p:nvSpPr></p:sp>
          </p:spTree></p:cSld>
        </p:sld>'''
        return etree.fromstring(xml.encode("utf-8"))

    assert anim.validate_slide_animation_structure(mce_slide(2, 2)) == []
    assert any(
        "duplicate p:cNvPr@id 3" in err
        for err in anim.validate_slide_animation_structure(mce_slide(2, 3))
    )
    same_branch = etree.fromstring(f'''<p:sld xmlns:p="{p_ns}" xmlns:a="{a_ns}" xmlns:mc="{mc_ns}">
      <p:cSld><p:spTree>
        <mc:AlternateContent>
          <mc:Choice Requires="a14">
            <p:sp><p:nvSpPr><p:cNvPr id="2" name="A"/></p:nvSpPr></p:sp>
            <p:sp><p:nvSpPr><p:cNvPr id="2" name="B"/></p:nvSpPr></p:sp>
          </mc:Choice>
          <mc:Fallback><p:sp><p:nvSpPr><p:cNvPr id="2" name="C"/></p:nvSpPr></p:sp></mc:Fallback>
        </mc:AlternateContent>
      </p:spTree></p:cSld>
    </p:sld>'''.encode("utf-8"))
    assert any(
        "duplicate p:cNvPr@id 2" in err
        for err in anim.validate_slide_animation_structure(same_branch)
    )

    summary = {
        "ok": True,
        "registry": {"object_presets": 203, "categories": dict(categories)},
        "sample": {
            "slides": 4,
            "modified_slides": [1, 2, 3],
            "effects_written": report["effects_written"],
            "morph_prefix": "Morph MCE p159:Choice + fade Fallback",
            "trigger_reveal": "slide 3 Button -> Reveal",
            "two_rows_one_button": "slide 3 Button -> Reveal + Subnote",
            "repeat_pulse": "slide 2 Hero, repeat_count=2, auto_reverse=true",
            "untouched_slide": "slide 4 package part byte-identical",
        },
        "gorden_compatibility": {
            "template_tested": bool(gorden.is_file()),
            "transition_only_preserved_30_slide_timing": True if gorden.is_file() else None,
            "python_pptx_roundtrip_preserved_timing": True if gorden.is_file() else None,
        },
        "validation_scope": (
            "OOXML structure, semantic read-back, ZIP/XML integrity, and package "
            "part preservation. Microsoft PowerPoint slideshow playback remains "
            "a separate visual acceptance step."
        ),
    }
    summary_path = OUT / "selftest_summary.json"
    summary_path.write_text(
        json.dumps(summary, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
