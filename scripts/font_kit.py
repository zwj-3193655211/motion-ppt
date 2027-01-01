#!/usr/bin/env python3
"""Portable font system for motion-ppt: probe, recommend and audit PPT fonts.

Typography is a primary carrier of hierarchy, tone and legibility in a deck.
This module makes font choice explicit instead of inheriting whatever a template
happens to contain, while staying portable across Windows / macOS / Linux and
across different agents.
"""
from __future__ import annotations

import json
import platform
import re
import sys
import zipfile
from collections import Counter
from pathlib import Path
from typing import Any, Mapping

try:
    from lxml import etree
except ImportError:  # pragma: no cover - lxml is a documented dependency
    import xml.etree.ElementTree as etree  # type: ignore[no-redef]

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"

# Font roles every deck should assign explicitly.
FONT_ROLES: dict[str, dict[str, Any]] = {
    "display_cn": {
        "label": "中文标题",
        "candidates": ["Microsoft YaHei", "微软雅黑", "PingFang SC", "Source Han Sans SC",
                       "Noto Sans CJK SC", "SimHei", "黑体", "WenQuanYi Micro Hei"],
    },
    "body_cn": {
        "label": "中文正文",
        "candidates": ["Microsoft YaHei", "微软雅黑", "PingFang SC", "Source Han Sans SC",
                       "Noto Sans CJK SC", "SimSun", "宋体"],
    },
    "serif_cn": {
        "label": "中文衬线 / 引用",
        "candidates": ["SimSun", "宋体", "STSong", "Source Han Serif SC",
                       "Noto Serif CJK SC", "FangSong", "仿宋"],
    },
    "display_en": {
        "label": "西文标题 / 数字",
        "candidates": ["Aptos Display", "Segoe UI Semibold", "Arial", "Helvetica Neue",
                       "DejaVu Sans", "Liberation Sans"],
    },
    "body_en": {
        "label": "西文正文",
        "candidates": ["Aptos", "Segoe UI", "Calibri", "Arial", "Helvetica Neue",
                       "DejaVu Sans", "Liberation Sans"],
    },
    "mono": {
        "label": "等宽 / 代码 / 页码",
        "candidates": ["Consolas", "Cascadia Mono", "SF Mono", "Menlo",
                       "DejaVu Sans Mono", "Liberation Mono", "Courier New"],
    },
}

# Size ladder for 16:9 (13.333 x 7.5 in), in points.
SIZE_LADDER: dict[str, tuple[float, float]] = {
    "cover_title": (44.0, 60.0),
    "section_title": (46.0, 64.0),
    "slide_title": (26.0, 34.0),
    "subtitle": (13.0, 16.0),
    "card_head": (15.0, 19.0),
    "body": (12.0, 15.0),
    "caption": (10.5, 11.5),
    "footer": (10.0, 11.5),
}
BODY_FLOOR_PT = 12.0
HARD_FLOOR_PT = 10.5

STYLE_PRESETS: dict[str, dict[str, Any]] = {
    "tech": {
        "label": "科技 / 数据简报",
        "roles": {
            "display_cn": ["Microsoft YaHei", "PingFang SC", "Source Han Sans SC", "Noto Sans CJK SC"],
            "body_cn": ["Microsoft YaHei", "PingFang SC", "Source Han Sans SC", "Noto Sans CJK SC"],
            "display_en": ["Aptos Display", "Segoe UI Semibold", "Arial"],
            "body_en": ["Aptos", "Segoe UI", "Arial"],
            "mono": ["Consolas", "Cascadia Mono", "DejaVu Sans Mono"],
        },
        "note": "无衬线几何感 + 等宽数据标签，数字与英文用独立字体强化指标辨识度。",
    },
    "business": {
        "label": "商务 / 管理汇报",
        "roles": {
            "display_cn": ["Microsoft YaHei", "PingFang SC", "Source Han Sans SC"],
            "body_cn": ["Microsoft YaHei", "PingFang SC", "Source Han Sans SC"],
            "display_en": ["Aptos Display", "Calibri", "Arial"],
            "body_en": ["Aptos", "Calibri", "Arial"],
            "mono": ["Consolas", "DejaVu Sans Mono"],
        },
        "note": "克制统一，标题与正文同级字族，靠字重与字号拉开层级。",
    },
    "academic": {
        "label": "学术 / 科研答辩",
        "roles": {
            "display_cn": ["Microsoft YaHei", "Source Han Sans SC", "SimHei"],
            "body_cn": ["SimSun", "Source Han Serif SC", "Noto Serif CJK SC"],
            "serif_cn": ["SimSun", "Source Han Serif SC", "Noto Serif CJK SC"],
            "display_en": ["Times New Roman", "Cambria", "Liberation Serif"],
            "body_en": ["Times New Roman", "Cambria", "Liberation Serif"],
            "mono": ["Consolas", "DejaVu Sans Mono"],
        },
        "note": "标题无衬线、正文衬线，贴近论文阅读习惯；公式与代码保持等宽。",
    },
    "government": {
        "label": "政务 / 党建 / 红色文化",
        "roles": {
            "display_cn": ["Microsoft YaHei", "SimHei", "Source Han Sans SC"],
            "body_cn": ["SimSun", "FangSong", "Source Han Serif SC"],
            "serif_cn": ["FangSong", "SimSun", "Source Han Serif SC"],
            "display_en": ["Arial", "Times New Roman"],
            "body_en": ["Times New Roman", "Arial"],
            "mono": ["Consolas", "Courier New"],
        },
        "note": "标题庄重、正文端正；避免过度装饰字体，保证大屏与打印都清晰。",
    },
    "creative": {
        "label": "创意 / 发布 / 路演",
        "roles": {
            "display_cn": ["Microsoft YaHei", "PingFang SC", "Source Han Sans SC"],
            "body_cn": ["Microsoft YaHei", "PingFang SC", "Source Han Sans SC"],
            "display_en": ["Aptos Display", "Segoe UI Semibold", "Arial Black"],
            "body_en": ["Aptos", "Segoe UI", "Arial"],
            "mono": ["Cascadia Mono", "Consolas"],
        },
        "note": "大字号 + 高对比字重；一页不超过两种字族，避免花哨字体破坏可读性。",
    },
}


def font_dirs(env: dict[str, str] | None = None) -> list[Path]:
    """Candidate OS font directories without hardcoding a single machine path."""
    import os
    environ = env if env is not None else os.environ
    system = platform.system()
    dirs: list[Path] = []
    extra = environ.get("MOTION_PPT_FONT_DIRS")
    if extra:
        dirs.extend(Path(p).expanduser() for p in extra.split(";") if p.strip())
    if system == "Windows":
        root = Path(environ.get("WINDIR", "C:/Windows"))
        dirs.append(root / "Fonts")
        local = environ.get("LOCALAPPDATA")
        if local:
            dirs.append(Path(local) / "Microsoft" / "Windows" / "Fonts")
    elif system == "Darwin":
        dirs.extend([Path("/System/Library/Fonts"), Path("/Library/Fonts"),
                     Path.home() / "Library" / "Fonts"])
    else:
        dirs.extend([Path("/usr/share/fonts"), Path("/usr/local/share/fonts"),
                     Path.home() / ".fonts"])
    return [d for d in dirs if d.is_dir()]


def installed_font_names(env: dict[str, str] | None = None) -> set[str]:
    """Collect lowercase font family/file stems available on this machine."""
    names: set[str] = set()
    for directory in font_dirs(env):
        try:
            for entry in directory.iterdir():
                if entry.is_file() and entry.suffix.lower() in {".ttf", ".otf", ".ttc", ".otc"}:
                    names.add(entry.stem.lower())
        except OSError:
            continue
    return names


def _match(name: str, installed: set[str]) -> bool:
    low = name.lower()
    if low in installed:
        return True
    # Font files often use "msyh.ttc" / "msyhbd.ttc" while the family is "Microsoft YaHei".
    aliases = {
        "microsoft yahei": ("msyh",),
        "微软雅黑": ("msyh",),
        "simsun": ("simsun",),
        "宋体": ("simsun",),
        "simhei": ("simhei",),
        "黑体": ("simhei",),
        "fangsong": ("simfang",),
        "仿宋": ("simfang",),
        "consolas": ("consola",),
        "segoe ui": ("segoeui",),
        "segoe ui semibold": ("seguisb",),
        "aptos": ("aptos",),
        "aptos display": ("aptosdisplay",),
        "times new roman": ("times",),
        "arial": ("arial",),
        "calibri": ("calibri",),
        "cascadia mono": ("cascadiamono",),
        "pingfang sc": ("pingfang",),
        "source han sans sc": ("sourcehansans", "notosanscjk"),
        "noto sans cjk sc": ("notosanscjk",),
        "source han serif sc": ("sourcehanserif", "notoserifcjk"),
        "noto serif cjk sc": ("notoserifcjk",),
        "dejavu sans": ("dejavusans",),
        "dejavu sans mono": ("dejavusansmono",),
        "liberation sans": ("liberationsans",),
        "liberation serif": ("liberationserif",),
        "liberation mono": ("liberationmono",),
        "courier new": ("cour",),
    }
    return any(token in installed for token in aliases.get(low, (low,)))


def probe_fonts(env: dict[str, str] | None = None) -> dict[str, Any]:
    """Report which role candidate fonts are installed locally."""
    installed = installed_font_names(env)
    roles: dict[str, Any] = {}
    for role, spec in FONT_ROLES.items():
        matched = [name for name in spec["candidates"] if _match(name, installed)]
        roles[role] = {
            "label": spec["label"],
            "available": matched,
            "primary": matched[0] if matched else None,
            "status": "ready" if matched else "missing",
        }
    return {
        "ok": all(item["primary"] for item in roles.values()),
        "platform": platform.system(),
        "font_dirs": [str(d) for d in font_dirs(env)],
        "installed_count": len(installed),
        "roles": roles,
    }


def recommend_fonts(
    style: str = "tech", *, env: dict[str, str] | None = None
) -> dict[str, Any]:
    """Recommend a concrete font stack and size ladder for a presentation style."""
    preset = STYLE_PRESETS.get(style)
    if preset is None:
        raise ValueError(f"unknown font style {style!r}; choose from {', '.join(STYLE_PRESETS)}")
    installed = installed_font_names(env)
    resolved: dict[str, Any] = {}
    missing: list[str] = []
    for role, candidates in preset["roles"].items():
        found = next((name for name in candidates if _match(name, installed)), None)
        resolved[role] = {
            "label": FONT_ROLES.get(role, {}).get("label", role),
            "chosen": found or candidates[0],
            "installed": found is not None,
            "fallbacks": candidates,
        }
        if found is None:
            missing.append(candidates[0])
    return {
        "ok": True,
        "style": style,
        "label": preset["label"],
        "note": preset["note"],
        "fonts": resolved,
        "missing_on_this_machine": missing,
        "size_ladder_pt": {k: {"min": v[0], "max": v[1]} for k, v in SIZE_LADDER.items()},
        "rules": [
            "一页不超过 2 个中文字族 + 1 个等宽字族；标题与正文靠字号/字重分层，不靠换字体堆砌。",
            f"正文 ≥ {BODY_FLOOR_PT:g}pt，任何文字 ≥ {HARD_FLOOR_PT:g}pt；投影场景宁可少字也不要小字。",
            "中英文分别指定 ea / latin 字族，避免 PowerPoint 自动回退到不一致的默认字体。",
            "用户机器可能没有你的字体：优先使用系统自带字体或随稿附字体说明，并保留 fallback 列表。",
        ],
    }


def audit_deck_fonts(path: Path) -> dict[str, Any]:
    """Inspect explicit font families and sizes inside a PPTX package."""
    path = Path(path)
    if not path.is_file():
        raise FileNotFoundError(f"PPTX not found: {path}")
    families: Counter[str] = Counter()
    sizes: Counter[float] = Counter()
    slide_families: dict[int, set[str]] = {}
    tiny: list[dict[str, Any]] = []
    slides = 0
    with zipfile.ZipFile(path, "r") as package:
        names = sorted(
            n for n in package.namelist()
            if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)
        )
        slides = len(names)
        for part in names:
            number = int(re.search(r"slide(\d+)\.xml$", part).group(1))
            root = etree.fromstring(package.read(part))
            local_fams = slide_families.setdefault(number, set())
            for run in root.iter(f"{{{NS_A}}}rPr"):
                sz = run.get("sz")
                if sz:
                    pt = round(int(sz) / 100.0, 2)
                    sizes[pt] += 1
                    if pt < HARD_FLOOR_PT:
                        tiny.append({"slide": number, "pt": pt})
                for tag in ("latin", "ea", "cs"):
                    node = run.find(f"{{{NS_A}}}{tag}")
                    face = node.get("typeface") if node is not None else None
                    if face and face not in {"+mn-lt", "+mj-lt", "+mn-ea", "+mj-ea"}:
                        families[face] += 1
                        local_fams.add(face)
    installed = installed_font_names()
    unavailable = sorted(f for f in families if not _match(f, installed))
    findings: list[dict[str, Any]] = []
    if tiny:
        findings.append({
            "rule": "font-too-small", "severity": "warn",
            "message": f"{len(tiny)} 个文字 run 小于 {HARD_FLOOR_PT:g}pt（最小 {min(x['pt'] for x in tiny):g}pt）",
        })
    if unavailable:
        findings.append({
            "rule": "font-unavailable", "severity": "warn",
            "message": "本机未检测到字体：" + ", ".join(unavailable)
                       + "；跨机打开可能回退，需在交付说明中附字体清单或替换为本机可用字族",
        })
    heavy = [n for n, fs in slide_families.items() if len(fs) > 3]
    if heavy:
        findings.append({
            "rule": "font-sprawl", "severity": "info",
            "message": f"单页显式字体超过 3 种：第 {', '.join(map(str, heavy[:8]))} 页；建议收敛为标题/正文/等宽三角色",
        })
    return {
        "ok": not any(f["severity"] == "warn" for f in findings),
        "path": str(path.resolve()),
        "slides": slides,
        "families": dict(families.most_common()),
        "sizes_pt": {str(k): v for k, v in sorted(sizes.items())},
        "tiny_runs": tiny[:20],
        "unavailable_fonts": unavailable,
        "findings": findings,
        "warn_count": sum(1 for f in findings if f["severity"] == "warn"),
    }


def format_probe(report: Mapping[str, Any]) -> str:
    lines = [f"字体探测（{report['platform']}，扫描 {report['installed_count']} 个字体文件）"]
    for role, item in report["roles"].items():
        status = "OK " if item["primary"] else "MISS"
        lines.append(f"  {status} {role:12s} {item['label']}: {item['primary'] or '未找到'}")
    return "\n".join(lines) + "\n"


def format_recommend(report: Mapping[str, Any]) -> str:
    lines = [f"字体建议 · {report['label']}（{report['style']}）", report["note"]]
    for role, item in report["fonts"].items():
        flag = "" if item["installed"] else "  [本机缺失，需替换或附字体说明]"
        lines.append(f"  {role:12s} {item['chosen']}{flag}")
    lines.append("字号阶梯 (pt): " + ", ".join(
        f"{k} {v['min']:g}-{v['max']:g}" for k, v in report["size_ladder_pt"].items()))
    lines.extend("- " + rule for rule in report["rules"])
    return "\n".join(lines) + "\n"


def format_audit(report: Mapping[str, Any]) -> str:
    lines = [f"字体审计：{report['slides']} 页，显式字体 {len(report['families'])} 种"]
    if report["families"]:
        lines.append("  字族: " + ", ".join(f"{k}×{v}" for k, v in report["families"].items()))
    lines.append("  字号: " + ", ".join(f"{k}pt×{v}" for k, v in report["sizes_pt"].items()))
    for item in report["findings"]:
        lines.append(f"  [{item['severity']}] {item['rule']}: {item['message']}")
    if not report["findings"]:
        lines.append("  OK: 无字体告警")
    return "\n".join(lines) + "\n"
