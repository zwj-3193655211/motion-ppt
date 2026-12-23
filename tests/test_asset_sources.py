#!/usr/bin/env python3
"""Tests for portable asset-source probing, SVG assets, and pending placeholders."""
from __future__ import annotations

import json
import sys
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

import asset_sources as sources  # noqa: E402
import original_decks as original  # noqa: E402
import svg_assets as svg  # noqa: E402


def check(condition: bool, label: str) -> None:
    if not condition:
        raise AssertionError(label)


def test_probe_is_portable() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        home = Path(tmp) / "home"
        home.mkdir()
        env = {"PATH": "", "MOTION_PPT_SKILL_DIRS": str(home / "skills")}
        report = sources.probe(env=env, cwd=home, home=home)
        check(report["ok"] and report["portable"], "probe ok/portable")
        check(len(report["options"]) == 8, "eight canonical source options")
        check(report["capabilities"]["web"]["status"] == "agent-dependent", "web agent-dependent")
        check(
            report["capabilities"]["agent-native"]["status"] == "agent-dependent",
            "agent-native agent-dependent",
        )
        check(not report["skills"] and not report["custom_tools"], "no skills leaked from isolated home")
        question = report["question"]
        check(len(question["group_a"]["options"]) == 4, "group A has 4 options")
        check(len(question["group_b"]["options"]) == 4, "group B has 4 options")
        serialized = json.dumps(report, ensure_ascii=False)
        check("faroapi" not in serialized, "no hardcoded faroapi skill")
        check("C:\\Users\\" not in serialized, "no hardcoded user path")


def test_discover_skill_and_custom_tool() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        root = Path(tmp)
        home = root / "home"
        skill = home / ".agents" / "skills" / "demo-image-gen"
        (skill / "scripts").mkdir(parents=True)
        (skill / "SKILL.md").write_text(
            "---\nname: demo-image-gen\ndescription: Generate images for slides\n---\n# Demo\n",
            encoding="utf-8",
        )
        (skill / "scripts" / "gen.py").write_text("print('ok')\n", encoding="utf-8")
        (skill / ".env").write_text("DEMO_API_KEY=secret-value\n", encoding="utf-8")
        found = sources.discover_draw_skills(
            env={"HOME": str(home), "MOTION_PPT_SKILL_DIRS": str(home / ".agents" / "skills")},
            home=home,
        )
        check(len(found) == 1 and found[0]["status"] == "ready", "discovered configured skill")
        check("secret-value" not in json.dumps(found, ensure_ascii=False), "credentials never exposed")

        config = root / "asset-sources.json"
        marker = root / "out.png"
        command = [
            sys.executable, "-c",
            "import sys; open(sys.argv[1], 'w', encoding='utf-8').write('PNG')",
            "{output}",
        ]
        config.write_text(json.dumps({
            "version": 1,
            "tools": [{"id": "demo", "label": "演示绘图", "command": command}],
        }, ensure_ascii=False), encoding="utf-8")
        tools = sources.load_custom_tools(
            {"MOTION_PPT_ASSET_CONFIG": str(config)}, cwd=root, home=home
        )
        check(len(tools) == 1 and tools[0]["status"] == "ready", "custom tool probed")
        result = sources.run_custom_tool(
            tools[0], prompt="示意图", size="1024x1024", output=marker
        )
        check(result["ok"] and marker.is_file(), "custom tool executed")


def test_svg_diagram_kinds_and_render() -> None:
    if not sources._has_module("PIL"):  # pragma: no cover - optional backend
        return
    with tempfile.TemporaryDirectory() as tmp:
        root = Path(tmp)
        spec = root / "spec.json"
        spec.write_text(json.dumps({
            "title": "素材管线",
            "items": [{"title": "一", "text": "A"}, {"title": "二", "text": "B"}, {"title": "三", "text": "C"}],
        }, ensure_ascii=False), encoding="utf-8")
        deck = root / "deck.json"
        for kind in svg.DIAGRAM_KINDS:
            result = svg.write_diagram(
                kind, json.loads(spec.read_text(encoding="utf-8")), root / "assets",
                name=f"d-{kind}", theme="consulting", register=deck, asset_id=kind,
            )
            check(result["png"] and Path(result["png"]).is_file(), f"{kind} PNG written")
            check(Path(result["svg"]).is_file(), f"{kind} SVG written")
            ET.parse(result["svg"])
        registered = json.loads(deck.read_text(encoding="utf-8"))["assets"]
        check(len(registered) == len(svg.DIAGRAM_KINDS), "all diagrams registered")
        check("assets/d-flow.png" == registered["flow"]["path"], "asset path relative to deck.json")
        check("assets/d-flow.svg" == registered["flow"]["svg"], "svg source registered")

        external = root / "external.svg"
        external.write_text(
            '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 400 200">'
            '<defs/><rect x="10" y="10" width="380" height="180" fill="#FFFFFF"/>'
            '<text x="40" y="90" font-size="24" fill="#18262D">矢量</text></svg>',
            encoding="utf-8",
        )
        rendered = svg.render_svg_file(external, root / "external.png", width=800)
        check(rendered["width"] == 800 and (root / "external.png").is_file(), "external SVG rendered")
        check(any("defs" in warn for warn in rendered["warnings"]), "unsupported element warned")
        try:
            svg.parse_svg_subset("<svg><defs/></svg>")
        except svg.SvgAssetError:
            pass
        else:
            raise AssertionError("empty SVG must be rejected")


def test_pending_asset_placeholder_in_build() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        root = Path(tmp)
        spec = {
            "title": "占位验证",
            "theme": "consulting",
            "assets": {"later": {"status": "pending", "caption": "后期照片"}},
            "slides": [
                {"layout": "image-split", "image": "later", "title": "先排版",
                 "items": [{"title": "定结构"}, {"title": "后补图"}]}
            ],
        }
        spec_path = root / "deck.json"
        spec_path.write_text(json.dumps(spec, ensure_ascii=False), encoding="utf-8")
        lint = original.lint_original_deck(spec, spec_path)
        check(not any(f["rule"] == "missing-asset" for f in lint["findings"]), "pending is not missing-asset")
        check(any(f["rule"] == "pending-asset" for f in lint["findings"]), "pending-asset info emitted")
        output = root / "base.pptx"
        report = original.build_original_deck(spec_path, output)
        check(report["pending_assets"] == ["后期照片"], "pending_assets in build report")
        check(output.is_file(), "pending deck built")
        try:
            original._resolve_asset(spec, "later", root)
        except original.OriginalDeckError:
            pass
        else:
            raise AssertionError("pending asset without path must still fail direct _resolve_asset")


def main() -> int:
    test_probe_is_portable()
    test_discover_skill_and_custom_tool()
    test_svg_diagram_kinds_and_render()
    test_pending_asset_placeholder_in_build()
    print(json.dumps({"ok": True, "tests": "asset-sources, svg-assets, pending-placeholder"}))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
