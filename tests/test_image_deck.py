#!/usr/bin/env python3
"""Tests for rebuilding an editable base PPTX from an image-only reference deck."""
from __future__ import annotations

import io
import json
import os
import subprocess
import sys
import tempfile
from pathlib import Path

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
CLI = SCRIPTS / "motion_ppt.py"
sys.path.insert(0, str(SCRIPTS))

import image_deck as deck  # noqa: E402
import motion_ppt as motion  # noqa: E402
import pptx_decks as decks  # noqa: E402
import reference_deck as reference  # noqa: E402


def run_cli(*args: object, env: dict[str, str] | None = None, expect: int = 0) -> subprocess.CompletedProcess[str]:
    command = [sys.executable, "-X", "utf8", str(CLI), *(str(a) for a in args)]
    merged = dict(os.environ)
    if env:
        merged.update(env)
    completed = subprocess.run(
        command, cwd=str(ROOT), env=merged,
        capture_output=True, text=True, encoding="utf-8",
    )
    if completed.returncode != expect:
        raise AssertionError(
            f"command failed ({completed.returncode}!={expect}): {command}\n"
            f"stdout:\n{completed.stdout}\nstderr:\n{completed.stderr}"
        )
    return completed


def _picture_bytes(color: tuple[int, int, int], text: str = "") -> bytes:
    img = Image.new("RGB", (1600, 900), color)
    draw = ImageDraw.Draw(img)
    if text:
        draw.rectangle((120, 120, 1180, 260), fill=(245, 245, 245))
        draw.text((160, 165), text, fill=(15, 15, 15))
    draw.rectangle((1200, 300, 1500, 700), fill=(255, 80, 120))
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def build_raster_source(path: Path) -> Path:
    """A 3-slide deck: 1 flat picture, 1 picture + native text, 1 native-only."""
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    s1 = prs.slides.add_slide(blank)
    s1.shapes.add_picture(io.BytesIO(_picture_bytes((20, 24, 40), "ANNUAL REPORT")), 0, 0,
                          width=prs.slide_width, height=prs.slide_height)

    s2 = prs.slides.add_slide(blank)
    s2.shapes.add_picture(io.BytesIO(_picture_bytes((28, 32, 48))), 0, 0,
                          width=prs.slide_width, height=prs.slide_height)
    note = s2.shapes.add_textbox(Inches(0.8), Inches(0.6), Inches(5.0), Inches(0.6))
    note.name = "Native Note"
    note.text_frame.text = "原生备注"

    s3 = prs.slides.add_slide(blank)
    title = s3.shapes.add_textbox(Inches(1.0), Inches(1.0), Inches(8.0), Inches(1.0))
    title.name = "Native Title"
    title.text_frame.text = "原生标题"
    for paragraph in title.text_frame.paragraphs:
        for run in paragraph.runs:
            run.font.size = Pt(28)

    prs.save(path)
    return path


def test_detect_raster_slides_classifies_all_three_kinds():
    with tempfile.TemporaryDirectory() as tmp:
        source = build_raster_source(Path(tmp) / "flat.pptx")
        info = deck.detect_raster_slides(source)
        assert info["slide_size_in"] == [13.333, 7.5]
        assert [item["kind"] for item in info["slides"]] == ["raster", "mixed", "native"]
        assert info["counts"] == {"raster": 1, "mixed": 1, "native": 1}
        assert info["slides"][0]["full_bleed_pics"][0]["coverage"] >= 0.99


def test_probe_capabilities_is_portable():
    caps = deck.probe_capabilities(env={}, cwd=Path(tempfile.gettempdir()))
    assert caps["ok"] is True
    assert isinstance(caps["ocr_backends"], list)
    assert caps["ocr_status"] in {"ready", "unavailable"}
    assert caps["custom_ocr"] is None


def test_rebuild_image_mode_keeps_source_and_makes_editable_background():
    with tempfile.TemporaryDirectory() as tmp:
        source = build_raster_source(Path(tmp) / "flat.pptx")
        before = source.read_bytes()
        output = Path(tmp) / "base-image.pptx"
        report = deck.rebuild_image_deck(source, output, mode="image", inpaint="off")
        assert report["processed_slides"] == 1
        assert report["rebuilt_text_boxes"] == 0
        assert source.read_bytes() == before
        assert motion.validate_deck(output)["ok"]

        prs = Presentation(output)
        assert [sh.name for sh in prs.slides[0].shapes] == ["Rebuilt Background 1"]
        assert any(sh.name == "Native Note" for sh in prs.slides[1].shapes)
        assert any(sh.name == "Native Title" for sh in prs.slides[2].shapes)


def test_rebuild_elements_with_regions_reconstructs_text_images_and_inpainting():
    with tempfile.TemporaryDirectory() as tmp:
        source = build_raster_source(Path(tmp) / "flat.pptx")
        before = source.read_bytes()
        regions = {
            "slides": [{
                "slide": 1,
                "text": [{"box_in": [1.0, 1.0, 8.8, 1.2], "text": "年度工作汇报", "size_pt": 32}],
                "images": [{"box_in": [10.0, 2.5, 2.5, 3.33]}],
                "erase": [{"box_in": [1.0, 5.5, 4.0, 0.8]}],
            }]
        }
        regions_path = Path(tmp) / "regions.json"
        regions_path.write_text(json.dumps(regions, ensure_ascii=False), encoding="utf-8")
        output = Path(tmp) / "base-elements.pptx"
        report_path = Path(tmp) / "report.json"
        report = deck.rebuild_image_deck(
            source, output, mode="elements", regions_path=regions_path,
            inpaint="auto", assets_dir=Path(tmp) / "assets",
        )
        deck._write_report(report, report_path)
        assert report["processed_slides"] == 1
        assert report["rebuilt_text_boxes"] == 1
        assert report["rebuilt_images"] == 1
        assert report["pages"][0]["background"] in {"reconstructed", "approximate"}
        assert source.read_bytes() == before
        assert json.loads(report_path.read_text(encoding="utf-8"))["ok"] is True

        prs = Presentation(output)
        names = [sh.name for sh in prs.slides[0].shapes]
        assert names == ["Rebuilt Background 1", "Rebuilt Image 1-1", "Rebuilt Text 1-1"]
        text_shape = next(sh for sh in prs.slides[0].shapes if sh.name == "Rebuilt Text 1-1")
        assert text_shape.text == "年度工作汇报"
        assert text_shape.text_frame.paragraphs[0].runs[0].font.size.pt == 32.0
        assert (Path(tmp) / "assets" / "slide-01-background.png").is_file()
        assert (Path(tmp) / "assets" / "slide-01-image-01.png").is_file()

        # Inpainting must actually erase the text area from the background.
        bg = Image.open(Path(tmp) / "assets" / "slide-01-background.png")
        assert bg.getpixel((300, 210)) != (245, 245, 245)

        # The rebuilt base plugs straight into edits scaffold + strict build + imitate analyze.
        edits_path = Path(tmp) / "edits.json"
        spec = decks.scaffold_edits(output, edits_path, overwrite=True)
        assert spec["edits"]
        spec["edits"][0]["new_text"] = "新主题汇报"
        for entry in spec["edits"]:
            entry.pop("_todo", None)
        edits_path.write_text(json.dumps(spec, ensure_ascii=False), encoding="utf-8")
        final = Path(tmp) / "final.pptx"
        decks.build_deck(output, edits_path, final, strict=True)
        assert any(
            sh.has_text_frame and "新主题汇报" in sh.text
            for sh in Presentation(final).slides[0].shapes
        )
        anatomy = reference.analyze_reference(output)
        assert anatomy["slide_count"] == 3
        assert anatomy["text_slot_count"] >= 3


def test_custom_ocr_command_bridge_and_gates():
    with tempfile.TemporaryDirectory() as tmp:
        source = build_raster_source(Path(tmp) / "flat.pptx")
        ocr_script = Path(tmp) / "fake_ocr.py"
        ocr_script.write_text(
            "import json, sys\n"
            "out = sys.argv[2]\n"
            "json.dump({'regions': [{'box_px': [120, 120, 1060, 140], "
            "'text': 'CUSTOM OCR', 'confidence': 92.0}]}, open(out, 'w', encoding='utf-8'))\n",
            encoding="ascii",
        )
        env = {"MOTION_PPT_OCR_COMMAND": json.dumps(
            [sys.executable, str(ocr_script), "{input}", "{output}", "{lang}"]
        )}
        caps = deck.probe_capabilities(env=env, cwd=Path(tmp))
        assert "custom-command" in caps["ocr_backends"]
        output = Path(tmp) / "base-ocr.pptx"
        report = deck.rebuild_image_deck(source, output, mode="text", inpaint="off", env=env, cwd=Path(tmp))
        assert report["rebuilt_text_boxes"] == 1
        assert report["pages"][0]["ocr_backend"] == "MOTION_PPT_OCR_COMMAND"
        assert report["pages"][1]["processed"] is False
        assert any(
            sh.has_text_frame and sh.text == "CUSTOM OCR"
            for sh in Presentation(output).slides[0].shapes
        )
        assert any(sh.name == "Native Note" for sh in Presentation(output).slides[1].shapes)

        # Without OCR or regions, --mode text fails with an actionable message.
        try:
            deck.rebuild_image_deck(source, Path(tmp) / "blocked.pptx", mode="text", env={}, cwd=Path(tmp))
        except deck.ImageDeckError as exc:
            assert "--regions" in str(exc)
        else:
            raise AssertionError("missing OCR backend was silently accepted")

        # Never overwrite the source deck.
        try:
            deck.rebuild_image_deck(source, source, mode="image")
        except deck.ImageDeckError as exc:
            assert "never overwrites" in str(exc)
        else:
            raise AssertionError("source overwrite was accepted")


def test_imitate_rebuild_cli_end_to_end():
    with tempfile.TemporaryDirectory() as tmp:
        source = build_raster_source(Path(tmp) / "flat.pptx")
        output = Path(tmp) / "cli-base.pptx"
        report_path = Path(tmp) / "cli-report.json"
        result = json.loads(run_cli(
            "imitate", "rebuild", source, "--output", output,
            "--mode", "image", "--slides", "1", "--inpaint", "off",
            "--report", report_path, "--json",
        ).stdout)
        assert result["ok"] is True
        assert result["processed_slides"] == 1
        assert json.loads(report_path.read_text(encoding="utf-8"))["output"] == str(output)
        markdown = run_cli("imitate", "rebuild", source, "--output", Path(tmp) / "cli-base2.pptx",
                           "--mode", "image").stdout
        assert "# 图片版 PPT → 可编辑底稿重建报告" in markdown


if __name__ == "__main__":
    tests = [value for key, value in sorted(globals().items()) if key.startswith("test_")]
    for test in tests:
        test()
        print("PASS", test.__name__)
