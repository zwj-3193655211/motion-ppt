#!/usr/bin/env python3
"""End-to-end tests for template composition + auto-plan + native animation."""
from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.util import Inches, Pt


ROOT = Path(__file__).resolve().parents[1]
WORKSPACE = ROOT.parent
SCRIPTS = ROOT / "scripts"
OUT = ROOT / "tests" / "output_deck"
CLI = SCRIPTS / "motion_ppt.py"
sys.path.insert(0, str(SCRIPTS))

import motion_ppt as motion  # noqa: E402
import original_decks as original  # noqa: E402
import pptx_animations as anim  # noqa: E402
import pptx_decks as decks  # noqa: E402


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


def find_shape(shapes, shape_id: int):
    for shape in shapes:
        if shape.shape_id == shape_id:
            return shape
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            found = find_shape(shape.shapes, shape_id)
            if found is not None:
                return found
    return None


def add_textbox(slide, name: str, text: str, x: float, y: float, w: float, h: float, pt: int):
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    shape.name = name
    frame = shape.text_frame
    frame.word_wrap = True
    frame.text = text
    for paragraph in frame.paragraphs:
        for run in paragraph.runs:
            run.font.size = Pt(pt)
    return shape


def build_user_template(path: Path) -> int:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    slide1 = prs.slides.add_slide(blank)
    add_textbox(slide1, "User Title", "原始标题", 1.0, 1.3, 7.0, 1.0, 30)
    add_textbox(slide1, "User Subtitle", "旧副标题", 1.0, 2.6, 6.0, 0.7, 18)

    slide2 = prs.slides.add_slide(blank)
    add_textbox(slide2, "Point A", "要点一", 0.8, 0.8, 4.5, 0.8, 20)
    add_textbox(slide2, "Point B", "要点二", 0.8, 1.9, 4.5, 0.8, 20)
    chart_data = CategoryChartData()
    chart_data.categories = ["Q1", "Q2"]
    chart_data.add_series("收入", (10, 14))
    chart = slide2.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(6.0),
        Inches(1.0),
        Inches(5.5),
        Inches(3.6),
        chart_data,
    )
    chart.name = "Revenue Chart"
    chart_shape_id = int(chart.shape_id)

    slide3 = prs.slides.add_slide(blank)
    add_textbox(slide3, "Ending", "谢谢聆听", 3.0, 2.5, 6.0, 1.2, 34)
    prs.save(path)
    return chart_shape_id


def fill_scaffold(path: Path, mapping: dict[str, str] | None = None) -> None:
    data = json.loads(path.read_text(encoding="utf-8"))
    for entry in data["edits"]:
        if mapping and entry.get("slot_id") in mapping:
            entry["new_text"] = mapping[entry["slot_id"]]
        entry.pop("_todo", None)
    path.write_text(
        json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )


def original_all_layouts_spec(theme_key: str = "editorial") -> dict:
    return {
        "version": 1,
        "theme": theme_key,
        "title": "无模板原创设计演示",
        "slides": [
            {
                "layout": "cover",
                "kicker": "2027 · STRATEGY BRIEF",
                "title": "把复杂问题讲清楚",
                "subtitle": "无需模板的原创演示系统：统一版式、清晰层级、原生动画",
                "meta": "页问 · 产品与设计 · 2027.01",
                "motif": "BRIEF",
            },
            {
                "layout": "agenda",
                "kicker": "AGENDA",
                "title": "今天讲四件事",
                "items": [
                    {"title": "为什么现在", "subtitle": "背景与约束"},
                    {"title": "核心判断", "subtitle": "三条关键结论"},
                    {"title": "推进路径", "subtitle": "四个阶段的节奏"},
                    {"title": "下一步", "subtitle": "决策与资源请求"},
                ],
            },
            {
                "layout": "section",
                "number": "01",
                "title": "为什么现在",
                "subtitle": "从业务信号出发，而不是从版式出发",
            },
            {
                "layout": "bullets",
                "kicker": "CONTEXT",
                "title": "三个正在发生的变化",
                "items": [
                    {"title": "注意力变短", "text": "观众先判断结构，再决定是否阅读细节。"},
                    {"title": "信息更密集", "text": "复杂材料需要清晰的层级与留白来降低理解成本。"},
                    {"title": "交付更频繁", "text": "内容更新快，静态套版无法覆盖所有表达场景。"},
                    {"title": "播放器更多", "text": "原生对象动画比视频更容易继续编辑与复用。"},
                ],
            },
            {
                "layout": "cards",
                "kicker": "THREE MOVES",
                "title": "三条核心举措",
                "cards": [
                    {"number": "01", "title": "先定结构", "text": "一页只表达一个主结论，用标题说明观点。"},
                    {"number": "02", "title": "再做层级", "text": "用字号、间距和一个强调色建立阅读顺序。"},
                    {"number": "03", "title": "最后编排", "text": "让对象按讲述节奏入场，而不是逐个飞入。"},
                ],
            },
            {
                "layout": "two-column",
                "kicker": "CHOICE",
                "title": "模板与原创如何选择",
                "left": {
                    "heading": "使用模板",
                    "items": ["需要成熟视觉风格", "内容结构接近既有页面", "希望快速得到稳定成稿"],
                },
                "right": {
                    "heading": "原创设计",
                    "items": ["没有合适模板", "需要为观点定制结构", "强调简洁与信息清晰"],
                },
            },
            {
                "layout": "metrics",
                "kicker": "SIGNALS",
                "title": "关键结果",
                "metrics": [
                    {"value": "+38%", "label": "理解效率", "note": "读完一页所需时间下降"},
                    {"value": "4.7/5", "label": "演示评分", "note": "结构与视觉一致性"},
                    {"value": "12", "label": "原创版式", "note": "覆盖常见内容结构"},
                ],
                "takeaway": "好设计不是装饰更多，而是让重点更快被看见。",
            },
            {
                "layout": "timeline",
                "kicker": "ROADMAP",
                "title": "四个阶段的推进节奏",
                "steps": [
                    {"label": "01", "title": "定稿", "text": "先完成内容与叙事结构。"},
                    {"label": "02", "title": "成稿", "text": "用模板或原创版式完成静态稿。"},
                    {"label": "03", "title": "编排", "text": "生成并审查动画计划。"},
                    {"label": "04", "title": "验收", "text": "目标播放器检查并交付。"},
                ],
            },
            {
                "layout": "comparison",
                "kicker": "BEFORE / AFTER",
                "title": "从“放得下”到“看得懂”",
                "left": {
                    "heading": "常见做法",
                    "items": ["每个元素都加飞入", "标题与正文抢注意力", "转场种类频繁切换"],
                },
                "right": {
                    "heading": "推荐做法",
                    "items": ["按逻辑单元错峰入场", "主视觉只保留一个运动锚点", "转场克制且服务内容"],
                },
            },
            {
                "layout": "statement",
                "kicker": "ONE IDEA",
                "title": "没有模板，不等于没有设计系统。",
                "body": "原创模式用稳定的配色、字体、网格和版式组件，让每次生成都保持一致的完成度。",
                "accents": [
                    {"label": "统一主题", "text": "五套可直接使用的色彩系统"},
                    {"label": "结构优先", "text": "十二种内容版式按语义选择"},
                    {"label": "动效衔接", "text": "自动生成计划后再精修"},
                ],
            },
            {
                "layout": "quote",
                "kicker": "PERSPECTIVE",
                "quote": "先让静态稿值得被阅读，再让动画帮助它被理解。",
                "attribution": "motion-ppt 设计原则",
            },
            {
                "layout": "closing",
                "kicker": "THANK YOU",
                "title": "感谢聆听",
                "subtitle": "下一步：把内容变成一份真正会动的演示",
                "meta": "motion-ppt · 原创模式",
                "motif": "END",
            },
        ],
    }


def discover_gorden_templates() -> Path | None:
    """Locate an optional Gorden template library for extra coverage."""
    candidates: list[Path] = []
    for chunk in os.environ.get("MOTION_PPT_TEMPLATE_LIBRARIES", "").split(os.pathsep):
        if chunk.strip():
            candidates.append(Path(chunk))
    candidates.extend(
        [
            WORKSPACE / "GordenPPTSkill" / "templates",
            Path.home() / ".agents" / "skills" / "GordenPPTSkill" / "templates",
        ]
    )
    for candidate in candidates:
        if not candidate.is_dir():
            continue
        if (candidate / "template.pptx").is_file():
            return candidate
        if any(
            child.is_dir() and (child / "template.pptx").is_file()
            for child in candidate.iterdir()
        ):
            return candidate
    return None


def main() -> int:
    if OUT.exists():
        shutil.rmtree(OUT)
    OUT.mkdir(parents=True)

    # 1. Template discovery: optional bundled library plus optional external library.
    gorden_templates = discover_gorden_templates()
    template_libraries: list[Path] = (
        [gorden_templates] if gorden_templates is not None else []
    )
    available = decks.list_templates(template_libraries)
    available_slugs = {entry["slug"] for entry in available}
    bundled_slugs = {entry["slug"] for entry in available if entry.get("source") == "builtin"}
    external_slugs = {entry["slug"] for entry in available if entry.get("source") != "builtin"}
    has_template_route = {
        "minimal-business-summary",
        "red-teaching-models",
    } <= available_slugs
    if has_template_route:
        animated = {entry["slug"]: entry["animated_pages"] for entry in available}
        if "red-teaching-models" in animated:
            assert animated["red-teaching-models"] == 30
        if "geometric-summary" in animated:
            assert animated["geometric-summary"] == 20
    if "top-thesis" in external_slugs:
        assert "architecture-deck" in external_slugs

    if has_template_route:
        # 2. Scaffold, fill, build from a built-in template, strict coverage.
        edits_path = OUT / "business_edits.json"
        scaffold = decks.scaffold_edits(
            "minimal-business-summary",
            edits_path,
            slides="1,2,4,16",
            libraries=template_libraries,
        )
        assert scaffold["selected_slides"] == [1, 2, 4, 16]
        assert len(scaffold["edits"]) == 22
        assert all(entry["_todo"] is True for entry in scaffold["edits"])
        mapping = {
            "cover_title_en": "Motion Review",
            "cover_title_cn": "2027 年度工作复盘",
            "agenda_title_cn": "目录",
            "agenda_title_en": "Contents",
            "agenda_ch1_cn": "年度成果",
            "agenda_ch1_en": "Results",
            "agenda_ch2_cn": "关键经验",
            "agenda_ch2_en": "Lessons",
            "agenda_ch3_cn": "成长方向",
            "agenda_ch3_en": "Direction",
            "agenda_ch4_cn": "未来计划",
            "agenda_ch4_en": "Roadmap",
        }
        fill_scaffold(edits_path, mapping)
        base_path = OUT / "business_base.pptx"
        report_path = OUT / "business_build_report.json"
        report = decks.build_deck(
            "minimal-business-summary",
            edits_path,
            base_path,
            strict=True,
            report_path=report_path,
            libraries=template_libraries,
        )
        assert report["slides_written"] == 4
        assert report["edits_applied"] == 22
        assert not report["warnings"], report["warnings"]

        template_prs = Presentation(
            decks.resolve_template("minimal-business-summary", template_libraries).template_path
        )
        output_prs = Presentation(base_path)
        assert len(output_prs.slides) == 4
        slide1_text = "\n".join(
            shape.text for shape in output_prs.slides[0].shapes if shape.has_text_frame
        )
        assert "Motion Review" in slide1_text
        assert "2027 年度工作复盘" in slide1_text
        title_template = find_shape(template_prs.slides[0].shapes, 46)
        title_output = find_shape(output_prs.slides[0].shapes, 46)
        assert title_template is not None and title_output is not None
        assert (
            title_template.left,
            title_template.top,
            title_template.width,
            title_template.height,
        ) == (
            title_output.left,
            title_output.top,
            title_output.width,
            title_output.height,
        )

        # Strict coverage must fail when a selected page still has _todo or misses slots.
        todo_path = OUT / "todo_edits.json"
        decks.scaffold_edits(
            "minimal-business-summary",
            todo_path,
            slides="1,2",
            overwrite=True,
            libraries=template_libraries,
        )
        try:
            decks.build_deck(
                "minimal-business-summary",
                todo_path,
                OUT / "todo_should_fail.pptx",
                strict=True,
                libraries=template_libraries,
            )
        except decks.DeckError as exc:
            assert "todo" in str(exc).lower() or "slot" in str(exc).lower()
        else:
            raise AssertionError("strict build accepted pending scaffold items")

        partial = json.loads(todo_path.read_text(encoding="utf-8"))
        partial["selected_slides"] = [1, 2]
        partial["edits"] = [entry for entry in partial["edits"] if entry["slide"] == 1]
        for entry in partial["edits"]:
            entry.pop("_todo", None)
        partial_path = OUT / "partial_edits.json"
        partial_path.write_text(
            json.dumps(partial, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
        )
        try:
            decks.build_deck(
                "minimal-business-summary",
                partial_path,
                OUT / "partial_should_fail.pptx",
                strict=True,
                libraries=template_libraries,
            )
        except decks.DeckError as exc:
            assert "slot" in str(exc).lower()
        else:
            raise AssertionError("strict build accepted unfilled slots")

        # Duplicate selected slides are rejected instead of silently collapsing.
        duplicate = json.loads(edits_path.read_text(encoding="utf-8"))
        duplicate["selected_slides"] = [1, 1]
        duplicate["edits"] = [entry for entry in duplicate["edits"] if entry["slide"] == 1]
        duplicate_path = OUT / "duplicate_edits.json"
        duplicate_path.write_text(
            json.dumps(duplicate, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
        )
        try:
            decks.build_deck(
                "minimal-business-summary",
                duplicate_path,
                OUT / "duplicate_should_fail.pptx",
                libraries=template_libraries,
            )
        except decks.DeckError as exc:
            assert "duplicate" in str(exc).lower()
        else:
            raise AssertionError("duplicate selected slides were accepted")

        # 3. Auto-plan + apply + validate on the composed deck.
        motion_spec, plan_summary = motion.auto_plan_spec(
            base_path, profile="business", transition="fade"
        )
        assert plan_summary["effects_planned"] > 0
        assert all(item["effects"] > 0 for item in plan_summary["slides"])
        motion_spec_path = OUT / "business_motion.json"
        motion_spec_path.write_text(
            json.dumps(motion_spec, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
        )
        final_path = OUT / "business_final.pptx"
        apply_report = motion.apply_motion_spec(
            base_path,
            motion_spec_path,
            final_path,
            report_path=OUT / "business_apply_report.json",
        )
        assert apply_report["effects_written"] == plan_summary["effects_planned"]
        validation = motion.validate_deck(final_path)
        assert validation["ok"], validation
        inspected = motion.inspect_deck(final_path, [1, 2])["slides"]
        assert inspected[0]["rows"]
        assert any(row["effect"].startswith("path_") for row in inspected[1]["rows"])

        # CLI wiring for auto-plan and templates list.
        cli_plan = OUT / "cli_motion.json"
        run_cli(
            "auto-plan",
            base_path,
            cli_plan,
            "--profile",
            "calm",
            "--transition",
            "preserve",
        )
        assert json.loads(cli_plan.read_text(encoding="utf-8"))["version"] == 1
        listed = json.loads(run_cli("templates", "list", "--json").stdout)
        assert len(listed) == len(decks.list_templates())

        # 4. Existing animations survive template text editing and slide pruning.
        animated_edits = OUT / "animated_edits.json"
        decks.scaffold_edits(
            "red-teaching-models",
            animated_edits,
            slides="1",
            libraries=template_libraries,
        )
        fill_scaffold(animated_edits)
        animated_out = OUT / "animated_template_output.pptx"
        animated_report = decks.build_deck(
            "red-teaching-models",
            animated_edits,
            animated_out,
            strict=True,
            libraries=template_libraries,
        )
        assert animated_report["slides_written"] == 1
        original_template = decks.resolve_template(
            "red-teaching-models", template_libraries
        ).template_path
        with zipfile.ZipFile(original_template) as before, zipfile.ZipFile(animated_out) as after:
            assert anim.object_animation_fingerprint(
                before.read("ppt/slides/slide1.xml")
            ) == anim.object_animation_fingerprint(after.read("ppt/slides/slide1.xml"))
        animated_inspection = motion.inspect_deck(animated_out, [1])["slides"][0]
        assert animated_inspection["effect_count"] == 10


    # 5. User-provided PPTX: direct use, pack extraction, chart update.
    user_template = OUT / "user_template.pptx"
    chart_shape_id = build_user_template(user_template)
    analyzed = decks.analyze_presentation(
        user_template, slug="user-demo", name="用户模板测试"
    )
    assert analyzed["slide_count"] == 3
    assert analyzed["slide_size_cm"][0] > 30
    assert any(chart["shape_id"] == chart_shape_id for chart in analyzed["data_charts"])
    assert analyzed["pages"][0]["role"] == "cover"
    assert analyzed["pages"][2]["role"] == "ending"

    user_edits_path = OUT / "user_edits.json"
    user_scaffold = decks.scaffold_edits(
        user_template, user_edits_path, slides="1,2"
    )
    assert [entry["slide"] for entry in user_scaffold["edits"]].count(1) >= 2
    user_filled = json.loads(user_edits_path.read_text(encoding="utf-8"))
    by_slide_text_count = {"1": 0, "2": 0}
    for entry in user_filled["edits"]:
        key = str(entry["slide"])
        idx = by_slide_text_count[key]
        by_slide_text_count[key] += 1
        if entry["slide"] == 1 and idx == 0:
            entry["new_text"] = "自定义模板演示"
        elif entry["slide"] == 1 and idx == 1:
            entry["new_text"] = "换字后仍保留版式"
        else:
            entry["new_text"] = "新要点" if idx % 2 == 0 else "更新内容"
        entry.pop("_todo", None)
    user_filled["edits"].append(
        {
            "slide": 2,
            "address": {"shape_id": chart_shape_id},
            "chart_title": "季度收入趋势",
            "chart_data": {
                "categories": ["一月", "二月", "三月"],
                "series": [{"name": "营收", "values": [12, 18, 26]}],
            },
        }
    )
    user_edits_path.write_text(
        json.dumps(user_filled, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    user_todo_path = OUT / "user_todo_edits.json"
    decks.scaffold_edits(user_template, user_todo_path, slides="1", overwrite=True)
    try:
        decks.build_deck(
            user_template,
            user_todo_path,
            OUT / "user_todo_should_fail.pptx",
            strict=True,
        )
    except decks.DeckError as exc:
        assert "todo" in str(exc).lower() or "slot" in str(exc).lower()
    else:
        raise AssertionError("strict build accepted pending scaffold items (user template)")

    user_out = OUT / "user_output.pptx"
    user_report = decks.build_deck(
        user_template, user_edits_path, user_out, strict=True
    )
    assert user_report["slides_written"] == 2
    assert len(user_report["charts_updated"]) == 1
    assert user_report["charts_updated"][0]["chart_data_updated"] is True
    user_prs = Presentation(user_out)
    assert len(user_prs.slides) == 2
    user_text = "\n".join(
        shape.text for shape in user_prs.slides[0].shapes if shape.has_text_frame
    )
    assert "自定义模板演示" in user_text
    output_chart = find_shape(user_prs.slides[1].shapes, chart_shape_id)
    assert output_chart is not None and output_chart.has_chart
    assert len(output_chart.chart.plots[0].categories) == 3
    assert output_chart.chart.series[0].values == (12.0, 18.0, 26.0)
    assert output_chart.chart.chart_title.text_frame.text == "季度收入趋势"

    pack_dir = OUT / "user_pack"
    pack = decks.extract_template_pack(
        user_template, pack_dir, slug="my-user-pack", name="用户模板包"
    )
    assert pack["text_slots"] >= 3
    assert (pack_dir / "template.pptx").is_file()
    assert (pack_dir / "detail.json").is_file()
    assert (pack_dir / "intro.md").is_file()
    resolved = decks.resolve_template("my-user-pack", [OUT])
    assert resolved.slug == "my-user-pack"
    pack_out = OUT / "user_pack_output.pptx"
    pack_report = decks.build_deck(
        pack_dir, user_edits_path, pack_out, strict=True
    )
    assert pack_report["slides_written"] == 2
    assert pack_report["charts_updated"][0]["shape_id"] == chart_shape_id

    # 6. No-template original design mode: all layouts, geometry, animation, CLI.
    info = original.list_themes_and_layouts()
    assert len(info["themes"]) == 5
    assert len(info["layouts"]) == 12
    scaffold_original = original.original_deck_scaffold("sage")
    scaffold_original_path = OUT / "original_scaffold.json"
    scaffold_original_path.write_text(
        json.dumps(scaffold_original, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    try:
        original.build_original_deck(
            scaffold_original_path, OUT / "original_todo_should_fail.pptx"
        )
    except original.OriginalDeckError as exc:
        assert "placeholder" in str(exc).lower() or "_todo" in str(exc)
    else:
        raise AssertionError("original build accepted _todo placeholders")

    original_spec = original_all_layouts_spec("editorial")
    original_spec_path = OUT / "original_all_layouts.json"
    original_spec_path.write_text(
        json.dumps(original_spec, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    original_out = OUT / "original_all_layouts.pptx"
    original_report = json.loads(
        run_cli("original", "build", original_spec_path, original_out).stdout
    )
    assert original_report["ok"] is True
    assert original_report["slides_written"] == 12
    assert original_report["layouts"]["cover"] == 1
    assert original_report["layouts"]["timeline"] == 1

    original_prs = Presentation(original_out)
    assert len(original_prs.slides) == 12
    slide_w = int(original_prs.slide_width)
    slide_h = int(original_prs.slide_height)
    for slide_index, slide in enumerate(original_prs.slides, start=1):
        assert len(slide.shapes) >= 2, slide_index
        for shape in slide.shapes:
            assert shape.left >= -1000, (slide_index, shape.name, shape.left)
            assert shape.top >= -1000, (slide_index, shape.name, shape.top)
            assert shape.left + shape.width <= slide_w + 1000, (
                slide_index,
                shape.name,
                shape.left + shape.width,
                slide_w,
            )
            assert shape.top + shape.height <= slide_h + 1000, (
                slide_index,
                shape.name,
                shape.top + shape.height,
                slide_h,
            )
    original_slide1_text = "\n".join(
        shape.text
        for shape in original_prs.slides[0].shapes
        if getattr(shape, "has_text_frame", False)
    )
    assert "把复杂问题讲清楚" in original_slide1_text
    assert "无需模板的原创演示系统" in original_slide1_text

    original_motion_spec, original_plan = motion.auto_plan_spec(
        original_out, profile="showcase", transition="fade"
    )
    assert original_plan["effects_planned"] > 20
    for slide_entry in original_motion_spec["slides"]:
        assert slide_entry.get("effects")
    original_plan_path = OUT / "original_motion.json"
    original_plan_path.write_text(
        json.dumps(original_motion_spec, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    original_final = OUT / "original_all_layouts_final.pptx"
    original_apply = motion.apply_motion_spec(
        original_out, original_plan_path, original_final
    )
    assert original_apply["effects_written"] == original_plan["effects_planned"]
    original_validation = motion.validate_deck(original_final)
    assert original_validation["ok"], original_validation
    original_inspection = motion.inspect_deck(original_final, None)["slides"]
    for slide in original_inspection:
        id_to_name = {shape["id"]: shape["name"] for shape in slide["shapes"]}
        for row in slide["rows"]:
            name = id_to_name.get(row.get("shape_id"), "")
            assert not name.startswith(("Chrome", "Decoration")), (slide["slide"], name)

    cli_original_info = json.loads(
        run_cli("original", "list", "--json").stdout
    )
    assert len(cli_original_info["themes"]) == 5
    assert len(cli_original_info["layouts"]) == 12

    # Dark tech theme with statement + two-column to exercise alternate palette.
    tech_spec = {
        "version": 1,
        "theme": "tech",
        "title": "Tech Theme Check",
        "slides": [
            original_all_layouts_spec("tech")["slides"][9],
            original_all_layouts_spec("tech")["slides"][7],
        ],
    }
    tech_spec_path = OUT / "original_tech.json"
    tech_spec_path.write_text(
        json.dumps(tech_spec, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    tech_out = OUT / "original_tech.pptx"
    tech_report = original.build_original_deck(tech_spec_path, tech_out)
    assert tech_report["theme"] == "tech"
    assert tech_report["slides_written"] == 2
    for theme_key in ("consulting", "sage", "crimson"):
        mini = original_all_layouts_spec(theme_key)
        mini["slides"] = [mini["slides"][0], mini["slides"][4], mini["slides"][-1]]
        mini_path = OUT / f"original_{theme_key}.json"
        mini_path.write_text(
            json.dumps(mini, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        mini_report = original.build_original_deck(
            mini_path, OUT / f"original_{theme_key}.pptx"
        )
        assert mini_report["theme"] == theme_key
        assert mini_report["slides_written"] == 3

    summary = {
        "ok": True,
        "bundled_templates": len(bundled_slugs),
        "external_library_templates": len(external_slugs) if gorden_templates is not None else None,
        "template_route_tested": has_template_route,
        "user_template": {
            "direct_build": True,
            "pack_extracted": True,
            "chart_updated": True,
            "slides_written": user_report["slides_written"],
        },
        "original_mode": {
            "themes": 5,
            "layouts": 12,
            "slides_built": original_report["slides_written"],
            "geometry_within_canvas": True,
            "effects_planned": original_plan["effects_planned"],
            "validated": original_validation["ok"],
            "chrome_not_animated": True,
        },
        "validation_scope": (
            "Template composition, text/chart replacement, slide pruning, "
            "animation plan/apply/read-back, and package integrity. Desktop "
            "PowerPoint visual playback is not available in this environment."
        ),
    }
    if has_template_route:
        summary["business_build"] = {
            "slides": report["slides_written"],
            "edits": report["edits_applied"],
            "layout_preserved": True,
        }
        summary["auto_plan_apply"] = {
            "profile": plan_summary["profile"],
            "effects": plan_summary["effects_planned"],
            "validated": validation["ok"],
        }
        summary["animated_template_preservation"] = {
            "template": "red-teaching-models",
            "slide1_effects": animated_inspection["effect_count"],
            "fingerprint_equal": True,
        }
    (OUT / "deck_workflow_summary.json").write_text(
        json.dumps(summary, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
