#!/usr/bin/env python3
"""Build per-template animation study cards from the full OOXML corpus.

Each named animation template in templates/library/ becomes one detailed
playbook (Markdown + runnable motion.json recipe) with exact sample pages,
measured parameters, mechanism explanation, usage guidance, and safe-rewrite
notes. Card entries are merged into index.json so `animations search/show`
resolves a concrete template directly before falling back to generic patterns.
"""
from __future__ import annotations

import argparse
import json
import re
import statistics
import sys
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any

import pptx_animations as anim
import pptx_transitions as trans

SKILL_ROOT = Path(__file__).resolve().parent.parent
LIBRARY_ROOT = SKILL_ROOT / "references" / "animation-library"
CORPUS = LIBRARY_ROOT / "corpus"
CARDS_DIR = LIBRARY_ROOT / "cards"
INDEX_PATH = LIBRARY_ROOT / "index.json"

STATIC_ASSET_HINTS = (
    "金字塔图形", "年会背景", "医疗图标", "国风背景", "白色背景",
    "3D类箭头", "模板修改注意事项", "使用说明",
)
SOURCE_LABELS = {
    "ss": "高端动态快闪年终总结模板（SS 60 套）",
    "smooth": "高级感多图旋转平滑切换 / 时间轴目录模板",
    "deck500": "最新 500 页全动画 PPT 模板",
}
SOURCE_ALIASES = {
    "ss": ["快闪", "年终总结", "屎盆子镶金边", "SS 合集"],
    "smooth": ["平滑切换", "多图旋转", "时间轴目录"],
    "deck500": ["500页全动画", "500页模板", "创意图文排版"],
}
KEYWORD_TAGS = (
    "爱心拼图", "轮播", "转盘", "抽拉", "时间轴", "目录", "封面", "开场",
    "结尾", "过渡", "聚光灯", "图片墙", "走马灯", "放大", "旋转", "快闪",
    "丝滑", "撕纸", "风车", "圆环", "圆圈", "多图片", "平滑", "上下闭合",
    "镂空", "文字分点", "发展", "历程", "平滑移动",
)
DIRECTION_CN = {
    "left": "左侧入场 / 向左生长", "right": "右侧入场 / 向右生长",
    "up": "顶部入场 / 向上生长", "down": "底部入场 / 向下生长",
    "vertical_out": "纵向展开", "horizontal_out": "横向展开",
    "vertical_in": "纵向收拢", "horizontal_in": "横向收拢",
}
EFFECT_CN = {
    "entrance_fade": "淡入", "entrance_fly": "飞入", "entrance_zoom": "缩放进入",
    "entrance_wipe": "擦除进入", "entrance_rise_up": "上浮进入",
    "entrance_ascend": "上升进入", "entrance_split": "劈裂进入",
    "emphasis_grow_shrink": "放大/缩小强调", "emphasis_spin": "旋转强调",
    "path_up": "向上路径", "path_down": "向下路径", "path_left": "向左路径",
    "path_right": "向右路径", "exit_fade": "淡出",
}
DECK500_COLOR_ALIASES = {"f0008": "f0007", "f0009": "f0007", "f0010": "f0007", "f0011": "f0007"}
GENERIC_STEMS = {"素材", "PPT", "ppt", "目录页", "模板修改注意事项（必读）"}


class CardBuildError(Exception):
    """Raised when the corpus cannot produce a consistent card set."""


def _load_page_map() -> dict[tuple[str, int], dict[str, Any]]:
    target = LIBRARY_ROOT / "page-map.jsonl"
    if not target.is_file():
        raise CardBuildError(f"missing page map: {target}")
    result: dict[tuple[str, int], dict[str, Any]] = {}
    for line in target.read_text(encoding="utf-8").splitlines():
        if line.strip():
            record = json.loads(line)
            result[(str(record["file_id"]), int(record["slide"]))] = record
    return result


def _load_files() -> list[dict[str, Any]]:
    target = CORPUS / "files.jsonl"
    if not target.is_file():
        raise CardBuildError(f"missing corpus files: {target}")
    return [json.loads(line) for line in target.read_text(encoding="utf-8").splitlines() if line.strip()]


def _load_slides() -> dict[str, list[dict[str, Any]]]:
    target = CORPUS / "slides.jsonl"
    if not target.is_file():
        raise CardBuildError(f"missing corpus slides: {target}")
    grouped: dict[str, list[dict[str, Any]]] = defaultdict(list)
    needed = {
        "effect", "trigger", "offset_ms", "duration_ms", "delay_ms",
        "effect_options", "shape_name", "shape_id", "repeat_count",
        "auto_reverse", "decelerate", "accelerate", "trigger_shape_name",
        "behavior_details",
    }
    with target.open(encoding="utf-8") as handle:
        for line in handle:
            if not line.strip():
                continue
            record = json.loads(line)
            rows = [
                {key: row.get(key) for key in needed}
                for row in (record.get("rows") or [])
                if isinstance(row, dict)
            ]
            compact = {
                "file_id": record["file_id"],
                "slide": record["slide"],
                "path": record["path"],
                "source": record["source"],
                "engines": record.get("engines") or [],
                "rows": rows,
                "transition": record.get("transition") or {},
                "morph_out": record.get("morph_out"),
                "morph_in": record.get("morph_in"),
                "shape_count": record.get("shape_count", 0),
                "media_timing": record.get("media_timing") or [],
                "reader_warning": record.get("reader_warning"),
            }
            grouped[str(record["file_id"])].append(compact)
    for slides in grouped.values():
        slides.sort(key=lambda item: item["slide"])
    return dict(grouped)


def _slug(text: str) -> str:
    ascii_part = re.sub(r"[^a-z0-9]+", "-", text.lower()).strip("-")
    return ascii_part[:60] if ascii_part else "animation"


def _stem_name(path: str) -> str:
    return Path(path).stem.strip()


def _clean_segment(text: str) -> str:
    text = re.sub(r"^0-【精选4款】/", "", text.strip())
    text = re.sub(r"^\d+-", "", text).strip()
    text = re.sub(r"\s+", " ", text)
    if text.count("（") > text.count("）"):
        text = text.rsplit("（", 1)[0]
    if text.count("(") > text.count(")"):
        text = text.rsplit("(", 1)[0]
    return text.strip()


def _norm_compare(text: str) -> str:
    return re.sub(r"[^a-z0-9\u3400-\u9fff]+", "", text.casefold())


def _shared_cjk_runs(parent: str, stem: str) -> list[str]:
    return [
        run for run in re.findall(r"[\u3400-\u9fff]+", parent)
        if len(run) >= 4 and run in stem
    ]


def _display_name(parent: str, stem: str) -> str:
    clean_parent = _clean_segment(parent)
    stem = _clean_segment(stem)
    if not clean_parent:
        return stem
    if stem in GENERIC_STEMS:
        return clean_parent if clean_parent not in GENERIC_STEMS else stem
    p_key, s_key = _norm_compare(clean_parent), _norm_compare(stem)
    if not p_key or not s_key:
        return clean_parent if len(clean_parent) >= len(stem) else stem
    if p_key in s_key or s_key in p_key:
        return stem if len(stem) >= len(clean_parent) else clean_parent
    shared_runs = _shared_cjk_runs(clean_parent, stem)
    # Parent and stem describe the same animation with only a prefix/detail difference.
    if shared_runs and max(len(run) for run in shared_runs) >= max(len(p_key), len(s_key)) * 0.45:
        return min((clean_parent, stem), key=len)
    # Parent is the series name, stem repeats that series plus a variant suffix.
    common = 0
    for left, right in zip(p_key, s_key):
        if left != right:
            break
        common += 1
    if common >= 4:
        pos = 0
        for char in stem:
            if _norm_compare(char):
                pos += 1
                if pos == common:
                    tail = stem[stem.index(char) + 1 :].strip(" -_（(）)")
                    break
        else:
            tail = ""
        if tail and _norm_compare(tail) not in {p_key, s_key}:
            parent_rest = p_key[common:]
            if parent_rest and parent_rest in _norm_compare(tail):
                return stem
            return f"{clean_parent}（{tail}）"
    if shared_runs:
        head = clean_parent.split(shared_runs[0], 1)[0].strip(" -_（(）)")
        if len(_norm_compare(head)) >= 4:
            return f"{head}（{stem}）"
        return stem if len(stem) >= len(clean_parent) else clean_parent
    return f"{clean_parent}（{stem}）"


def _keywords(text: str) -> list[str]:
    found = [tag for tag in KEYWORD_TAGS if tag in text]
    return found


def _card_id(file_id: str, path: str) -> str:
    parent = Path(path).parent.name
    name = _stem_name(path)
    base = _slug(parent + "-" + name) or file_id
    return f"card-{file_id.lstrip('f')}-{base[:54]}"


def _median(values: list[float]) -> float:
    return round(statistics.median(values), 1) if values else 0.0


def _format_ms(values: list[float]) -> str:
    if not values:
        return "无"
    return f"{min(values):.0f}–{max(values):.0f} ms（中位 {_median(values):.0f} ms）"


def _analyze(slides: list[dict[str, Any]], page_map: dict[tuple[str, int], dict[str, Any]], file_id: str) -> dict[str, Any]:
    timing_pages = [s for s in slides if s["rows"]]
    morph_pages = [s for s in slides if s["morph_out"] or s["morph_in"]]
    transition_pages = [s for s in slides if (s["transition"] or {}).get("effect")]
    all_rows = [row for s in timing_pages for row in s["rows"]]
    effects = Counter(row.get("effect") for row in all_rows)
    triggers = Counter(row.get("trigger") for row in all_rows)
    directions = Counter(
        str((row.get("effect_options") or {}).get("direction"))
        for row in all_rows
        if (row.get("effect_options") or {}).get("direction")
    )
    durations = [float(row["duration_ms"]) for row in all_rows if isinstance(row.get("duration_ms"), (int, float))]
    path_rows = sum(1 for row in all_rows if str(row.get("effect") or "").startswith("path_"))
    custom_rows = sum(1 for row in all_rows if str(row.get("effect") or "").startswith("entrance_custom"))
    interactive_rows = sum(1 for row in all_rows if row.get("trigger_shape_name"))
    repeat_rows = sum(1 for row in all_rows if (row.get("repeat_count") or 0) > 1)
    auto_reverse_rows = sum(1 for row in all_rows if row.get("auto_reverse"))
    morph_durations = [
        float((s["transition"] or {}).get("duration_ms"))
        for s in transition_pages
        if isinstance((s["transition"] or {}).get("duration_ms"), (int, float))
    ]
    morph_counts: Counter[str] = Counter()
    morph_dirs: Counter[str] = Counter()
    for s in morph_pages:
        edge = s.get("morph_out")
        if not isinstance(edge, dict):
            continue
        counts = edge.get("counts") or {}
        for key in ("matched", "moved", "scaled", "rotated", "entered", "exited", "asset_changed"):
            morph_counts[key] += int(counts.get(key, 0))
        sig = (edge.get("signature") or {}).get("value") or {}
        for key, val in (sig.get("directions") or {}).items():
            morph_dirs[key] += int(val or 0)

    pattern_counts: Counter[str] = Counter()
    for s in slides:
        entry = page_map.get((file_id, s["slide"]))
        if entry:
            for pid in entry.get("pattern_ids") or []:
                pattern_counts[pid] += 1

    return {
        "slide_count": len(slides),
        "timing_pages": timing_pages,
        "morph_pages": morph_pages,
        "transition_pages": transition_pages,
        "effect_count": len(all_rows),
        "effects": effects,
        "triggers": triggers,
        "directions": directions,
        "durations": durations,
        "path_rows": path_rows,
        "custom_rows": custom_rows,
        "interactive_rows": interactive_rows,
        "repeat_rows": repeat_rows,
        "auto_reverse_rows": auto_reverse_rows,
        "morph_durations": morph_durations,
        "morph_counts": morph_counts,
        "morph_dirs": morph_dirs,
        "pattern_counts": pattern_counts,
        "media_pages": sum(1 for s in slides if s["media_timing"]),
    }


def _choose_representative(stats: dict[str, Any], engine: str) -> dict[str, Any] | None:
    if engine == "morph":
        candidates = [
            s for s in stats["morph_pages"]
            if 2 <= s["slide"] <= max(2, stats["slide_count"] - 1)
            and ((s.get("morph_out") or {}).get("counts") or {}).get("matched", 0) >= 2
        ]
        if not candidates:
            candidates = stats["morph_pages"]
        if not candidates:
            return None
        return max(
            candidates,
            key=lambda s: (
                ((s.get("morph_out") or {}).get("counts") or {}).get("moved", 0)
                + ((s.get("morph_out") or {}).get("counts") or {}).get("scaled", 0)
                + ((s.get("morph_out") or {}).get("counts") or {}).get("rotated", 0),
                -s["slide"],
            ),
        )
    if engine == "transition":
        return stats["transition_pages"][0] if stats["transition_pages"] else None
    candidates = [
        s for s in stats["timing_pages"]
        if 2 <= len(s["rows"]) <= 14
        and sum(1 for r in s["rows"] if r.get("effect") in anim.NATIVE_ANIMATIONS) >= 2
    ]
    if not candidates:
        candidates = [s for s in stats["timing_pages"] if s["rows"]]
    if not candidates:
        return None
    return max(
        candidates,
        key=lambda s: (
            sum(1 for r in s["rows"] if r.get("effect") in anim.NATIVE_ANIMATIONS),
            -abs(len(s["rows"]) - 6),
            -s["slide"],
        ),
    )


def _safe_options(effect: str, options: Any) -> dict[str, Any]:
    if not isinstance(options, dict):
        return {}
    allowed = {"direction"}
    cleaned = {key: value for key, value in options.items() if key in allowed and value is not None}
    if not cleaned:
        return {}
    try:
        anim.normalize_animation_effect_request(effect, cleaned)
    except Exception:
        return {}
    return cleaned


PATH_SAFE_ENTRANCE = {
    "path_left": ("entrance_fly", "right"),
    "path_right": ("entrance_fly", "left"),
    "path_up": ("entrance_fly", "down"),
    "path_down": ("entrance_fly", "up"),
}


def _recipe_from_timing(rep: dict[str, Any]) -> dict[str, Any]:
    """Produce a safe, lint-clean rewrite instead of copying raw path/loop rows."""
    candidates: list[tuple[dict[str, Any], str, dict[str, Any]]] = []
    seen_shapes: set[str] = set()
    for row in rep["rows"]:
        effect = row.get("effect")
        shape = row.get("shape_name")
        if not shape or shape in seen_shapes:
            continue
        options = dict(_safe_options(effect, row.get("effect_options")))
        if effect in PATH_SAFE_ENTRANCE:
            effect, direction = PATH_SAFE_ENTRANCE[effect]
            options = {"direction": direction}
        elif effect not in anim.NATIVE_ANIMATIONS or not str(effect).startswith("entrance_"):
            # Exit/emphasis/custom rows are explained in the card, not copied:
            # they depend on the source's loop clock or stack duplicate rows.
            continue
        try:
            anim.normalize_animation_effect_request(effect, options)
        except Exception:
            continue
        seen_shapes.add(shape)
        candidates.append((row, effect, options))
        if len(candidates) >= 6:
            break

    offsets = sorted({int(row.get("offset_ms") or 0) for row, _, _ in candidates})
    step = 350 if len(offsets) > 1 else 0
    offset_map = {offset: index * step for index, offset in enumerate(offsets)}
    effects: list[dict[str, Any]] = []
    for row, effect, options in candidates:
        trigger = str(row.get("trigger") or "with-previous")
        if trigger not in {"on-click", "with-previous", "after-previous"}:
            trigger = "with-previous"
        item: dict[str, Any] = {
            "shape": row["shape_name"],
            "effect": effect,
            "trigger": trigger,
            "delay_ms": 0 if trigger == "on-click" else offset_map.get(int(row.get("offset_ms") or 0), 0),
        }
        dur = row.get("duration_ms")
        if isinstance(dur, (int, float)):
            seconds = round(float(dur) / 1000.0, 2)
            item["duration"] = 0.8 if seconds > 3.0 else round(min(max(seconds, 0.4), 1.5), 2)
        else:
            item["duration"] = 0.8
        if options:
            item["effect_options"] = options
        effects.append(item)
    return {"version": 1, "slides": [{"slide": rep["slide"], "effects": effects}]}


def _recipe_from_morph(rep: dict[str, Any]) -> dict[str, Any]:
    to_slide = int((rep.get("morph_out") or {}).get("to_slide") or rep["slide"] + 1)
    duration = (rep.get("transition") or {}).get("duration_ms")
    seconds = round(duration / 1000.0, 2) if isinstance(duration, (int, float)) and 200 <= duration <= 6000 else 1.4
    return {
        "version": 1,
        "slides": [
            {
                "slide": to_slide,
                "transition": {"effect": "morph", "duration": seconds, "effect_options": {"morph_by": "object"}},
            }
        ],
    }


def _describe_direction(directions: Counter[str], morph_dirs: Counter[str]) -> str:
    parts = []
    for direction, count in directions.most_common(4):
        parts.append(f"{direction}={DIRECTION_CN.get(direction, direction)}（{count} 行）")
    if not parts and morph_dirs:
        parts = [f"{key}×{value}" for key, value in morph_dirs.most_common(5)]
    return "；".join(parts) if parts else "无显式方向参数"


def _formula(name: str, engine: str, stats: dict[str, Any]) -> str:
    top_effects = " + ".join(
        f"{EFFECT_CN.get(key, key)}" for key, _ in stats["effects"].most_common(3)
    )
    if engine == "morph" or (stats["morph_pages"] and not stats["timing_pages"]):
        labels = (
            ("matched", "同名对象匹配"), ("moved", "位移"), ("scaled", "缩放"),
            ("rotated", "旋转"), ("asset_changed", "换图"),
            ("entered", "新进入"), ("exited", "退出"),
        )
        parts = [f"{label} {stats['morph_counts'].get(key, 0)} 个" for key, label in labels if stats['morph_counts'].get(key, 0)]
        return (
            f"{name} 靠相邻状态页之间的 Morph 连续插值推进："
            + "、".join(parts[:4])
            + "；运动由两页同名对象的坐标/尺寸/角度差承担，而非逐对象弹入。"
        )
    if top_effects:
        if stats["path_rows"]:
            landing = (
                f"含 {stats['path_rows']} 行 path_* 路径（fill=hold 停在偏移终点，"
                "复刻时须预偏移或改用真正入场效果）"
            )
        else:
            landing = "对象最终回到静态版式原位"
        return (
            f"{name} 以 {top_effects} 组成页内动画链，共 {stats['effect_count']} 行，"
            f"时长 {_format_ms(stats['durations'])}；按触发组逐拍揭示，{landing}。"
        )
    if stats["transition_pages"]:
        return f"{name} 通过页面级 {stats['transition_pages'][0]['transition'].get('effect')} 转场完成状态交接。"
    return f"{name} 的动画结构尚未完整解析，见原样张复核。"


def _usage(name: str, tags: list[str], engine: str, stats: dict[str, Any]) -> tuple[list[str], list[str], str]:
    suitable: list[str] = []
    avoid: list[str] = []
    if any(k in name for k in ("轮播", "图片", "多图", "照片", "作品")):
        suitable.append("作品集、团队照片、产品多图展示与案例轮播")
        shape = "多个同级图片或图片组合 + 可选焦点大图"
    elif any(k in name for k in ("时间轴", "历程", "发展")):
        suitable.append("发展历程、年度复盘、项目里程碑与阶段推进")
        shape = "统一轴线 / 圆弧轨道 + 按时间排序的节点与卡片"
    elif any(k in name for k in ("目录", "抽拉", "过渡")):
        suitable.append("章节导航、目录揭示与章节间丝滑过渡")
        shape = "固定目录栏或状态页骨架 + 可换位的标题/内容卡"
    elif any(k in name for k in ("转盘", "旋转", "圆环", "圆圈", "风车")):
        suitable.append("多章节环形导航、要点均分展示与中心聚焦切换")
        shape = "绕同一圆心的等分扇区/图片 + 中心信息区"
    elif any(k in name for k in ("封面", "开场", "结尾")):
        suitable.append("开场定调、章节封面与收束致谢")
        shape = "大字标题 + 主视觉锚点 + 简短副标题"
    else:
        suitable.append("需要按讲述节奏逐项揭示的内容页")
        shape = "按阅读顺序排列的同级文本/图形单元"
    if engine == "morph" or stats["morph_pages"]:
        suitable.append("前后状态共享对象、希望连续位移/缩放/旋转而非闪现的场景")
        avoid.append("相邻页对象类型不同或无法保持同名配对时（会退化为淡化）")
    if stats["path_rows"]:
        avoid.append("直接照搬 path_* 落位：默认 fill=hold，会停在偏移终点")
    if stats["custom_rows"]:
        avoid.append("直接照搬自定义 OOXML 效果：203 个原生预设里没有对应项")
    if stats["media_pages"]:
        avoid.append("用 motion spec 覆盖带媒体 timing 的页（需要先保留原媒体节点）")
    avoid.append("信息量过大的正文页；先精简为一页一个结论再做动效")
    return suitable, avoid, shape


def _render_md(card: dict[str, Any]) -> str:
    stats = card["_stats"]
    rep = card["_rep"]
    recipe = card["_recipe"]
    name = card["name"]
    engine = card["engine"]
    tags = card["tags"]
    suitable, avoid, shape = _usage(name, tags, engine, stats)
    lines: list[str] = [
        f"# {name}（`{card['id']}`）",
        "",
        f"> **一句话公式**：{card['summary']}",
        "",
        "## 调用场景",
        "",
        "- 适合：" + "；".join(suitable[:2]),
        "- 不适合：" + "；".join(avoid[:2]),
        f"- 内容形状：{shape}",
        f"- 来源套系：{SOURCE_LABELS.get(card['source'], card['source'])}",
        "",
        "## 样本证据",
        "",
        f"- 源文件：`{card['source_path']}`",
        *(
            [f"- 同源换色版：{', '.join(extra.upper() for extra in card['_extra_sources'])}（机制相同，不另建卡）"]
            if card.get("_extra_sources") else []
        ),
        f"- 页面规模：{stats['slide_count']} 页，对象动画页 {len(stats['timing_pages'])}，"
        f"Morph 边 {len(stats['morph_pages'])}，转场页 {len(stats['transition_pages'])}",
        f"- 代表页：第 {rep['slide']} 页"
        + (f" → 第 {(rep.get('morph_out') or {}).get('to_slide', rep['slide'] + 1)} 页" if engine == "morph" else ""),
    ]
    other_pages = [s["slide"] for s in stats["timing_pages"] or stats["morph_pages"] if s["slide"] != rep["slide"]][:6]
    if other_pages:
        lines.append(f"- 同类可复核页：第 {', '.join(map(str, other_pages))} 页")
    lines.append(f"- 引擎：{card['engines_label']}")
    if stats["effects"]:
        effect_list = "、".join(f"{EFFECT_CN.get(k, k)} `{k}`×{v}" for k, v in stats["effects"].most_common(6))
        lines.append(f"- 效果链：{effect_list}（共 {stats['effect_count']} 行）")
    lines.append(f"- 时长：{_format_ms(stats['durations'])}")
    if stats["triggers"]:
        lines.append(
            "- 触发：" + "、".join(f"{k}×{v}" for k, v in stats["triggers"].most_common(4))
            + (f"；点选触发 {stats['interactive_rows']} 行" if stats["interactive_rows"] else "")
        )
    lines.append(f"- 方向/状态差：{_describe_direction(stats['directions'], stats['morph_dirs'])}")
    if stats["morph_counts"]:
        mc = stats["morph_counts"]
        lines.append(
            f"- Morph 统计：匹配 {mc.get('matched', 0)}、移动 {mc.get('moved', 0)}、"
            f"缩放 {mc.get('scaled', 0)}、旋转 {mc.get('rotated', 0)}、"
            f"换图 {mc.get('asset_changed', 0)}"
            + (f"；转场时长 {_format_ms(stats['morph_durations'])}" if stats["morph_durations"] else "")
        )
    if stats["path_rows"]:
        lines.append(f"- 风险参数：`path_*` 共 {stats['path_rows']} 行（会停在终点偏移）")
    if stats["custom_rows"]:
        lines.append(f"- 风险参数：自定义效果 {stats['custom_rows']} 行（未进入 203 预设）")

    lines += ["", "## 原理"]
    if engine == "morph" or (stats["morph_pages"] and not stats["timing_pages"]):
        lines += [
            "这套动画的运动不是靠页内 `p:timing` 逐对象补间，而是靠相邻两页之间**同名对象的几何差**："
            "模板先做出第 N 页和第 N+1 页两张完整静态稿，只改变对象的 `x / y / cx / cy / rotation`，"
            "由 Morph 在页面交接时连续插值。对象名（或 `!!key`）一致、对象类型一致是成立的前提；"
            "一旦相邻页换了形状类型或名字对不上，就只能交叉淡化。",
        ]
    elif stats["path_rows"] >= max(2, stats["effect_count"] // 3):
        lines += [
            "模板把「淡入/擦除建形」与「运动路径把对象从画外推回版式位」串在同一对象上："
            "淡入负责可见性，路径负责位移。原版式通常在静态页里预先把对象摆在偏移位置，"
            "路径 `fill=hold` 播完就停在那里，所以观众看到的是「到位」而非「飞过又弹回」。",
            "复刻到普通成稿时不能仅复制路径行，必须要么同步预偏移静态排版，"
            "要么改用 `entrance_fly` / `entrance_rise_up` 等真正回到原位的入场效果。",
        ]
    else:
        lines += [
            "页面先以静态布局定好终态，再通过 `p:timing` 把同级对象按阅读顺序拆成拍："
            "每拍共享触发事件与起点，拍内部件用 `with-previous` + 微差形成整体感，"
            "拍与拍之间用点击或等差延迟推进。对象最终停在版式原位，不依赖路径终点。",
        ]
    if stats["morph_pages"] and stats["timing_pages"]:
        lines.append("本模板同时含跨页 Morph 与页内 timing：Morph 负责状态之间的连续换位，timing 负责状态内的局部强调或补充揭示，制作时两者分开写，不要叠在同一对象上。")

    lines += ["", "## 制作方法"]
    if engine == "morph" or (stats["morph_pages"] and not stats["timing_pages"]):
        lines += [
            "1. **静态状态页**：按状态数量复制页面，只移动/缩放/旋转延续对象，保持对象类型不变。",
            "2. **命名配对**：给延续对象统一强制名，例如 `!!item-01`、`!!panel-01`、`!!photo-01`；链式页面要沿用上一拍已经改成的 `!!key`，或用 `morph_pairs` 显式配对。",
            "3. **写入转场**：只在目标页写 `transition`，不要写 `effects`；常规汇报用 1.2–1.5s，原模板节奏见样本证据。",
            "4. **避免打架**：正在 Morph 的对象不要再叠入场、退出或路径动画。",
        ]
    else:
        lines += [
            "1. **静态布局与命名**：先把终态排好，按语义给对象命名（`Title`、`Card 1`、`Photo 1` 等），同组部件与底板/序号一起归为一个意思单元。",
            "2. **按拍编排**：一拍一个意思单元，拍内用 `with-previous` + 0–120ms 微差，拍间用点击或等差延迟；并列条目效果、时长、间隔必须一致。",
            "3. **落位安全**：用 `entrance_fade/fly/zoom/rise_up/wipe` 回到原位，不把 `path_*` 当落位；强调不要叠在刚入场的行上。",
            "4. **注入验收**：把下面的配方 JSON 中的 `shape` 改成目标对象名，再执行 `lint` → `rehearse` → `apply` → `validate`。",
        ]
    lines += [
        "",
        f"**代表页第 {rep['slide']} 页的安全配方**（`cards/json/{card['id']}.json`）：",
        "",
        "```json",
        json.dumps(recipe, ensure_ascii=False, indent=2),
        "```",
        "",
        "```powershell",
        f'& $py -X utf8 $cli lint "out\\base.pptx" "cards\\json\\{card["id"]}.json"',
        f'& $py -X utf8 $cli rehearse "out\\base.pptx" "cards\\json\\{card["id"]}.json"',
        f'& $py -X utf8 $cli apply "out\\base.pptx" "cards\\json\\{card["id"]}.json" "out\\final.pptx"',
        "& $py -X utf8 $cli validate \"out\\final.pptx\"",
        "```",
        "",
        "## 原样本与安全改写",
        "",
    ]
    if engine == "timing" or (stats["timing_pages"] and stats["effects"]):
        lines.append(
            "- 下方代表页配方是**安全改写版**：原样本的 `path_*` 路径已按运动方向换成 `entrance_fly`，"
            "超长轮播时长压到 0.4–1.5s，同一对象的 exit/emphasis 行已去重；"
            "把 `shape` 改成目标对象名后可直接跑 `lint` → `rehearse` → `apply`。"
        )
    if stats["path_rows"]:
        lines.append(
            f"- 原样本有 {stats['path_rows']} 行路径动画，依靠画外预偏移 + `fill=hold` 完成「飞入落位」。"
            "普通成稿若没有预偏移，请改为 `entrance_fly`（按所在侧取方向）或 `entrance_rise_up`，不要直接搬路径。"
        )
    if stats["custom_rows"]:
        lines.append(
            f"- 原样本有 {stats['custom_rows']} 行自定义 OOXML 效果，无法用 203 预设无损复写；"
            "上述配方已过滤为合法预设，视觉细节需在 PowerPoint 中对照原样张微调。"
        )
    if stats["morph_pages"]:
        lines.append(
            "原模板依赖同名对象与整页状态复制；迁移到普通成稿时优先主动命名 `!!key`，"
            "并确保相邻页的对象类型（图片对图片、组合对组合）一致。"
        )
    if stats["interactive_rows"]:
        lines.append(
            f"原样本有 {stats['interactive_rows']} 行点选触发；改写时目标行须 `on-click` 并配 `trigger_shape`，"
            "按钮与目标不要是同一对象。"
        )
    if stats["media_pages"]:
        lines.append("原样本含媒体 timing；motion spec 会拒绝覆盖该页，需要保留媒体节点或单独处理。")
    if len(lines) == 0 or all(not item.startswith("- ") for item in lines[-4:]):
        lines.append("- 原样本结构较干净，按上述参数范围与命名规范复刻即可；不要添加原稿没有的强调或循环。")

    lines += ["", "## 常见误用"]
    for item in avoid:
        lines.append(f"- {item}")
    lines += [
        "- 只按文件名判断动画：文件名带“动画”不等于真有运动；以样本证据中的页号、引擎和参数为准。",
        "- 把换色版当新动画：同一套版式的五色版共享机制，不另造条目。",
        "",
        "## 验收",
        "",
        "- 结构：`validate` 通过，`inspect --slides ...` 回读对象名、触发、起点和转场与配方一致。",
        "- 节奏：`rehearse` 核对每拍起止、并列间隔与点击组；自动换页不要抢在讲述前揭晓结论。",
        "- 画面：在目标 PowerPoint / WPS 中看首屏、动作中途、末帧和回退；Morph 逐对确认 `!!key` 与旋转方向。本档案的样本证据来自 OOXML 结构与静态巡检，尚未逐帧放映全部源页。",
        "",
        "## 关联机制文档",
        "",
    ]
    for pid, count in stats["pattern_counts"].most_common(5):
        doc = LIBRARY_ROOT / "patterns" / f"{pid}.md"
        if doc.is_file():
            lines.append(f"- [{pid}](../patterns/{pid}.md) · 覆盖 {count} 页")
    if not any("../patterns/" in line for line in lines[-6:]):
        lines.append("- 见 [动画制作索引](../INDEX.md) 按意图检索上位机制。")
    lines.append("")
    return "\n".join(lines)


def _unparsed_card(
    file_id: str,
    path: str,
    parent: str,
    source: str,
    file_slides: list[dict[str, Any]],
    tags: list[str],
    aliases: list[str],
    reason: str,
) -> dict[str, Any]:
    """Create an honest study placeholder instead of guessing from a filename."""
    card_id = _card_id(file_id, path)
    name = _display_name(parent, _stem_name(path))
    engines = sorted({
        engine for s in file_slides for engine in (s.get("engines") or [])
        if engine in {"timing", "morph", "media", "transition"}
    }) or ["transition"]
    roles = "、".join(
        f"第 {s['slide']} 页（{'+'.join(s.get('engines') or ['static'])}）" for s in file_slides[:6]
    )
    summary = (
        f"{name} 的页内动画链尚未从 OOXML 完整解析（{reason}）；"
        "不凭文件名推断效果，需打开源 PPTX 在 PowerPoint 中放映后人工补写制作文档。"
    )
    doc = f"references/animation-library/cards/{card_id}.md"
    text = "\n".join([
        f"# {name}（`{card_id}`） · 待人工精学",
        "",
        f"> **状态**：{summary}",
        "",
        "## 调用场景",
        "",
        "- 适合：暂不作为自动复刻依据；仅用于按文件名定位源文件并人工学习。",
        "- 不适合：直接生成 `motion.json` 或宣称已掌握其动画机制。",
        "- 内容形状：需放映确认。",
        f"- 来源套系：{SOURCE_LABELS.get(source, source)}",
        "",
        "## 样本证据",
        "",
        f"- 源文件：`{path}`",
        f"- file_id：`{file_id.upper()}`，共 {len(file_slides)} 页",
        f"- 已识别页角色：{roles}",
        f"- 排除/待学原因：`{reason}`",
        "",
        "## 原理",
        "",
        "本轮全量 OOXML 解析没有读出可复刻的 `p:timing` 对象链或 Morph 状态差"
        "（常见原因：媒体/命令 timing、自定义 OOXML 效果、或整页其实是静态版式）。"
        "为避免「文件名带动画就当成学会」，这里不编造配方。",
        "",
        "## 制作方法",
        "",
        "暂不提供可执行配方；补学步骤：在 PowerPoint 中打开源文件→查看动画窗格与触发器→记录代表页号、"
        "效果名、时长与对象关系→按 [动画条目模板](../PATTERN_TEMPLATE.md) 补写本文并移除 `unparsed` 标记。",
        "",
        "## 常见误用",
        "",
        "- 根据文件名猜效果并生成 `motion.json`；未解析前应视为「尚未学会」。",
        "",
        "## 验收",
        "",
        "- 只有补齐代表页证据、原理、安全复刻配方后，才能从待学清单转入正式索引。",
        "",
    ])
    (CARDS_DIR / f"{card_id}.md").write_text(text, encoding="utf-8")
    return {
        "id": card_id,
        "layer": "card",
        "unparsed": True,
        "name": name,
        "summary": summary,
        "category": "entrance-sequence",
        "duration": "未解析",
        "doc": doc,
        "aliases": aliases,
        "engines": engines,
        "tags": tags or [SOURCE_LABELS.get(source, source)],
        "best_for": ["按文件名定位源样张供人工精学"],
        "avoid_when": ["直接作为自动复刻配方"],
        "difficulty": 3,
        "evidence": [{"source": file_id, "slides": [1]}],
        "source_path": path,
        "generated": True,
        "top_effects": [],
    }


def _catalog_entry(card: dict[str, Any]) -> dict[str, Any]:
    stats = card["_stats"]
    rep = card["_rep"]
    source = card["source"]
    evidence_slides = sorted({rep["slide"]} | {s["slide"] for s in (stats["timing_pages"] or stats["morph_pages"])[:3]})
    source_key = card["file_id"]
    top_effects = [key for key, _ in stats["effects"].most_common(4)]
    duration = (
        f"{min(stats['durations'])/1000:.2f}-{max(stats['durations'])/1000:.2f}s"
        if stats["durations"] else "1.2-2.0s"
    )
    category = {
        "timing": "entrance-sequence",
        "morph": "morph-state",
        "transition": "transition",
        "media": "media",
    }.get(card["engine"], "entrance-sequence")
    return {
        "id": card["id"],
        "layer": "card",
        "name": card["name"],
        "summary": card["summary"],
        "category": category,
        "duration": duration,
        "doc": card["doc"],
        "recipe": card["recipe_path"],
        "aliases": card["aliases"],
        "engines": card["engines"],
        "tags": card["tags"],
        "best_for": card["best_for"],
        "avoid_when": card["avoid_when"],
        "difficulty": 2 if (stats["morph_pages"] and stats["timing_pages"]) else 1,
        "evidence": [{"source": source_key, "slides": evidence_slides}]
        + [{"source": extra, "slides": [rep["slide"]]} for extra in card.get("_extra_sources", [])],
        "source_path": card["source_path"],
        "generated": True,
        "top_effects": top_effects,
    }


def build() -> dict[str, Any]:
    files = _load_files()
    page_map = _load_page_map()
    slides = _load_slides()
    cards_dir = CARDS_DIR
    json_dir = cards_dir / "json"
    json_dir.mkdir(parents=True, exist_ok=True)

    catalog = json.loads(INDEX_PATH.read_text(encoding="utf-8"))
    sources = catalog["sources"]
    base_patterns = [p for p in catalog["patterns"] if p.get("layer") != "card"]
    entries: list[dict[str, Any]] = []
    by_template: list[dict[str, Any]] = []
    markdown_rows: list[dict[str, Any]] = []
    card_by_file: dict[str, str] = {}
    used_names: set[str] = set()

    for file_info in files:
        file_id = str(file_info["file_id"])
        path = str(file_info["path"])
        stem = _stem_name(path)
        parent = Path(path).parent.name
        source = str(file_info["source"])
        file_slides = slides.get(file_id, [])
        if file_id in DECK500_COLOR_ALIASES:
            canonical = DECK500_COLOR_ALIASES[file_id]
            by_template.append({
                "file_id": file_id, "source": source, "path": path,
                "status": "alias", "alias_of": canonical,
                "cards": [card_by_file[canonical]] if canonical in card_by_file else [],
                "reason": "color-variant-of-deck500",
            })
            continue
        display_parent = _clean_segment(parent)
        tags = list(dict.fromkeys(_keywords(parent + " " + stem)))
        aliases = list(dict.fromkeys([
            stem, _display_name(parent, stem), display_parent, file_id.upper(),
            *tags, *SOURCE_ALIASES.get(source, []),
        ]))
        aliases = [a for a in aliases if a and len(a) >= 2]
        is_static_asset = any(hint in path for hint in STATIC_ASSET_HINTS)
        if is_static_asset or not file_slides:
            by_template.append({
                "file_id": file_id, "source": source, "path": path,
                "status": "excluded", "reason": "static-asset-or-instructions",
                "cards": [],
            })
            continue

        stats = _analyze(file_slides, page_map, file_id)
        if stats["effect_count"] == 0 and not stats["morph_pages"] and not stats["transition_pages"]:
            entry = _unparsed_card(file_id, path, parent, source, file_slides, tags, aliases, "no-readable-motion")
            entries.append(entry)
            by_template.append({
                "file_id": file_id, "source": source, "path": path,
                "status": "unparsed", "reason": "no-readable-motion",
                "cards": [entry["id"]],
            })
            continue

        engines = sorted(
            {engine for engine, flag in (
                ("timing", bool(stats["timing_pages"])),
                ("morph", bool(stats["morph_pages"])),
                ("transition", bool(stats["transition_pages"])),
                ("media", bool(file_slides[0]["media_timing"])),
            ) if flag}
        )
        if not engines:
            engines = ["transition"]
        engine = "morph" if "morph" in engines and not stats["timing_pages"] else (
            "timing" if stats["timing_pages"] else engines[0]
        )
        rep = _choose_representative(stats, engine)
        if rep is None:
            entry = _unparsed_card(file_id, path, parent, source, file_slides, tags, aliases, "no-representative-page")
            entries.append(entry)
            by_template.append({
                "file_id": file_id, "source": source, "path": path,
                "status": "unparsed", "reason": "no-representative-page",
                "cards": [entry["id"]],
            })
            continue

        card_id = _card_id(file_id, path)
        name = (
            "【动画版】500页创意图文排版PPT模板（500页全动画）"
            if file_id == "f0007" else _display_name(parent, stem)
        )
        if name.casefold() in used_names:
            name = f"{re.sub(r'^\d+-', '', parent).strip()}（{stem}）"
        used_names.add(name.casefold())
        summary = _formula(name, engine, stats)
        suitable, avoid, shape = _usage(name, tags, engine, stats)
        recipe = _recipe_from_morph(rep) if engine == "morph" else (
            _recipe_from_timing(rep) if engine == "timing"
            else {"version": 1, "slides": [{"slide": rep["slide"], "transition": {
                "effect": (rep["transition"] or {}).get("effect", "fade"),
                "duration": 0.6,
            }}]}
        )
        trans.normalize_transition_effect_request(
            recipe["slides"][0]["transition"]["effect"] if "transition" in recipe["slides"][0] else "fade"
        )
        card = {
            "id": card_id,
            "name": name,
            "file_id": file_id,
            "source": source,
            "source_path": path,
            "doc": f"references/animation-library/cards/{card_id}.md",
            "recipe_path": f"references/animation-library/cards/json/{card_id}.json",
            "engine": engine,
            "engines": engines,
            "engines_label": "+".join(engines),
            "summary": summary,
            "aliases": aliases,
            "tags": tags or [SOURCE_LABELS.get(source, source)],
            "best_for": suitable[:2],
            "avoid_when": avoid[:2],
            "_stats": stats,
            "_rep": rep,
            "_recipe": recipe,
            "_extra_sources": ["f0008", "f0009", "f0010", "f0011"] if file_id == "f0007" else [],
        }
        card_by_file[file_id] = card_id
        (cards_dir / f"{card_id}.md").write_text(_render_md(card), encoding="utf-8")
        (json_dir / f"{card_id}.json").write_text(
            json.dumps(recipe, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
        )
        entry = _catalog_entry(card)
        entries.append(entry)
        markdown_rows.append({
            "id": card_id, "name": name, "source": source,
            "engines": card["engines_label"], "rep_slide": rep["slide"],
            "summary": summary, "doc": f"{card_id}.md",
        })
        by_template.append({
            "file_id": file_id, "source": source, "path": path,
            "status": "card", "cards": [card_id],
            "representative_slide": rep["slide"],
            "aliases": aliases,
        })

    # Merge cards into the unified catalog so animations search/show finds them first.
    catalog["patterns"] = entries + base_patterns
    catalog["layers"] = {"card": len(entries), "pattern": len(base_patterns)}
    INDEX_PATH.write_text(json.dumps(catalog, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    (cards_dir / "cards.json").write_text(
        json.dumps(entries, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    (cards_dir / "by-template.json").write_text(
        json.dumps({"version": 1, "files": by_template}, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    index_lines = [
        "# 逐模板动画精学索引",
        "",
        "每个具名动画模板对应一篇制作文档（`cards/<id>.md`）和一份可直接改名的配方 JSON（`cards/json/<id>.json`）。",
        "先用 `animations search \"中文动画名或模板名\"` 定位，再 `animations show <id>` 打开全文；机制层见 [INDEX.md](../INDEX.md)。",
        "",
        "```powershell",
        '& $py -X utf8 $cli animations search "图片轮播"',
        '& $py -X utf8 $cli animations search "抽拉"',
        '& $py -X utf8 $cli animations show "SS31 图片轮播效果 升级版"',
        "```",
        "",
        f"共 {len(entries)} 张动画卡；另有 {sum(1 for item in by_template if item['status'] == 'alias')} 份换色版映射到同源卡片，"
        f"{sum(1 for item in by_template if item['status'] == 'unparsed')} 份待人工精学，"
        f"{sum(1 for item in by_template if item['status'] == 'excluded')} 份静态素材/说明文件已明确排除。",
        "",
    ]
    for source, label in SOURCE_LABELS.items():
        group = [row for row in markdown_rows if row["source"] == source]
        if not group:
            continue
        index_lines += [f"## {label}（{len(group)} 张）", "", "| 动画模板 | id | 引擎 | 代表页 | 一句话公式 |", "|---|---|---|---:|---|"]
        for row in group:
            formula = row["summary"].replace("|", "/")
            index_lines.append(
                f"| [{row['name']}]({row['doc']}) | `{row['id']}` | {row['engines']} | {row['rep_slide']} | {formula} |"
            )
        index_lines.append("")
    unparsed = [item for item in by_template if item["status"] == "unparsed"]
    if unparsed:
        index_lines += [
            "## 未能从 OOXML 完整解析的具名模板（待人工精学）",
            "",
            "| 待学卡 | file_id | 原因 |",
            "|---|---|---|",
        ]
        for item in unparsed:
            card_doc = f"{item['cards'][0]}.md" if item.get("cards") else ""
            label = f"[{Path(item['path']).stem}]({card_doc})" if card_doc else f"`{Path(item['path']).stem}`"
            index_lines.append(
                f"| {label} | {item['file_id'].upper()} | {item['reason']}（不凭文件名猜测动画） |"
            )
        index_lines.append("")
    (cards_dir / "INDEX.md").write_text("\n".join(index_lines), encoding="utf-8")

    return {
        "ok": True,
        "cards": len(entries),
        "excluded_files": sum(1 for item in by_template if item["status"] != "card"),
        "catalog_patterns": len(catalog["patterns"]),
        "cards_dir": str(cards_dir.relative_to(SKILL_ROOT)),
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.parse_args(argv)
    try:
        result = build()
    except CardBuildError as exc:
        print(f"build animation cards error: {exc}", file=sys.stderr)
        return 2
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
