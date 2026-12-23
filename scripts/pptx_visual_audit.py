#!/usr/bin/env python3
"""Advisory visual craft audit for native PPTX decks.

Reads OOXML directly (lxml + zipfile only) and reports layout/typography
issues that structural validation cannot see: text overflow, orphan CJK wraps,
crowded sibling panels, near-axis slanted lines, rules crossing text, tiny type,
low contrast, and flat visual rhythm. Rules are adapted from ppt-master v8.x's
SVG quality checkers (MIT) and rewritten for PresentationML shapes.

Findings are advisory unless the caller requests ``strict=True``.
"""
from __future__ import annotations

import math
import re
import zipfile
from collections import Counter
from pathlib import Path
from typing import Any, Iterable, Mapping

from lxml import etree

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}
EMU_PER_PX = 9525  # 96 dpi reference: 13.333in -> 1280px
CJK_RE = re.compile(r"[\u2e80-\u9fff\uf900-\ufaff\uff00-\uffef]")
PUNCT_RE = re.compile(r"[，。、；：！？）】》」』,.!?;:)\]]")


AUDIT_RULES = (
    "text_container_overflow",
    "cjk_orphan_wrap",
    "contrast-floor",
    "crowded_sibling_panels",
    "near_axis_slanted_line",
    "rule_crosses_text",
    "typography-tiny",
    "deck_flat_visual_craft",
    "deck_table_overuse",
)


class VisualAuditError(Exception):
    """Raised when a PPTX package cannot be read for visual audit."""


def _qn(prefix: str, local: str) -> str:
    return f"{{{NS[prefix]}}}{local}"


def _num(value: str | None, default: float = 0.0) -> float:
    if value is None:
        return default
    try:
        return float(value)
    except ValueError:
        return default


def _color_luminance(hex_color: str) -> float | None:
    raw = hex_color.strip().lstrip("#")
    if not re.fullmatch(r"[0-9a-fA-F]{6}", raw):
        return None
    channels = []
    for index in (0, 2, 4):
        c = int(raw[index:index + 2], 16) / 255.0
        channels.append(c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4)
    return 0.2126 * channels[0] + 0.7152 * channels[1] + 0.0722 * channels[2]


def _contrast_ratio(fg: str, bg: str) -> float | None:
    l1, l2 = _color_luminance(fg), _color_luminance(bg)
    if l1 is None or l2 is None:
        return None
    return (max(l1, l2) + 0.05) / (min(l1, l2) + 0.05)


def _percentile(counts: Mapping[float, int], total: int, percentile: int) -> float | None:
    if total <= 0:
        return None
    rank = (total * percentile + 99) // 100
    for pt, count in sorted(counts.items()):
        rank -= count
        if rank <= 0:
            return round(pt, 1)
    return None


def _slide_order(zf: zipfile.ZipFile) -> tuple[list[str], tuple[int, int]]:
    try:
        pres = etree.fromstring(zf.read("ppt/presentation.xml"))
        rels = etree.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
    except (KeyError, etree.XMLSyntaxError) as exc:
        raise VisualAuditError(f"cannot read presentation.xml: {exc}") from exc
    size = pres.find("p:sldSz", NS)
    cx = int(_num(size.get("cx"), 12192000)) if size is not None else 12192000
    cy = int(_num(size.get("cy"), 6858000)) if size is not None else 6858000
    targets = {
        rel.get("Id"): rel.get("Target", "")
        for rel in rels.findall("rel:Relationship", NS)
    }
    paths: list[str] = []
    for sld_id in pres.findall("p:sldIdLst/p:sldId", NS):
        target = targets.get(sld_id.get(_qn("r", "id"), ""), "")
        name = target.lstrip("/") if target.startswith("/") else "ppt/" + target
        if name in zf.namelist():
            paths.append(name)
    if not paths:
        paths = sorted(
            (n for n in zf.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)),
            key=lambda n: int(re.search(r"(\d+)\.xml$", n).group(1)),
        )
    return paths, (cx, cy)


def _theme_light(zf: zipfile.ZipFile) -> str:
    try:
        theme = etree.fromstring(zf.read("ppt/theme/theme1.xml"))
    except (KeyError, etree.XMLSyntaxError):
        return "FFFFFF"
    lt1 = theme.find("a:themeElements/a:clrScheme/a:lt1", NS)
    if lt1 is None:
        return "FFFFFF"
    srgb = lt1.find("a:srgbClr", NS)
    if srgb is not None:
        return srgb.get("val", "FFFFFF")
    sys_clr = lt1.find("a:sysClr", NS)
    if sys_clr is not None:
        return sys_clr.get("lastClr", "FFFFFF")
    return "FFFFFF"


def _shape_fill_color(sp_pr: etree._Element | None) -> str | None:
    if sp_pr is None:
        return None
    solid = sp_pr.find("a:solidFill", NS)
    if solid is None:
        return None
    srgb = solid.find("a:srgbClr", NS)
    return srgb.get("val") if srgb is not None else None


def _xfrm_px(node: etree._Element, scale: float) -> tuple[float, float, float, float, float] | None:
    xfrm = node.find("p:spPr/a:xfrm", NS)
    if xfrm is None:
        xfrm = node.find("p:xfrm", NS)
    if xfrm is None:
        return None
    off, ext = xfrm.find("a:off", NS), xfrm.find("a:ext", NS)
    if off is None or ext is None:
        return None
    x = _num(off.get("x")) / EMU_PER_PX * scale
    y = _num(off.get("y")) / EMU_PER_PX * scale
    w = _num(ext.get("cx")) / EMU_PER_PX * scale
    h = _num(ext.get("cy")) / EMU_PER_PX * scale
    rot = _num(xfrm.get("rot")) / 60000.0
    return x, y, w, h, rot


def _estimate_lines(text: str, width_px: float, font_px: float) -> list[str]:
    """Estimate visual line wrapping for CJK/Latin mixed text."""
    if width_px <= 0 or font_px <= 0:
        return [text] if text else []
    lines: list[str] = []
    current: list[str] = []
    used = 0.0
    for char in text:
        if char == "\n":
            lines.append("".join(current))
            current, used = [], 0.0
            continue
        adv = font_px * (1.0 if CJK_RE.match(char) else 0.56 if char.strip() else 0.35)
        if current and used + adv > width_px:
            lines.append("".join(current))
            current, used = [char], adv
        else:
            current.append(char)
            used += adv
    if current or not lines:
        lines.append("".join(current))
    return lines


def _read_shape(
    node: etree._Element, scale: float
) -> dict[str, Any] | None:
    tag = etree.QName(node).localname
    if tag not in {"sp", "pic", "graphicFrame", "cxnSp"}:
        return None
    c_nv = node.find(".//p:cNvPr", NS)
    if c_nv is None:
        return None
    box = _xfrm_px(node, scale)
    if box is None:
        return None
    x, y, w, h, rot = box
    sp_pr = node.find("p:spPr", NS)
    prst = ""
    geom = sp_pr.find("a:prstGeom", NS) if sp_pr is not None else None
    if geom is not None:
        prst = geom.get("prst", "")
    if tag == "sp":
        has_fill = sp_pr is not None and (
            sp_pr.find("a:solidFill", NS) is not None
            or sp_pr.find("a:gradFill", NS) is not None
        )
    else:
        has_fill = tag in {"pic", "graphicFrame"}
    line_fill = sp_pr.find("a:ln/a:solidFill/a:srgbClr", NS) if sp_pr is not None else None
    has_line = (
        line_fill is not None
        and line_fill.get("val", "").upper() != "FFFFFF"
    )
    fill_color = _shape_fill_color(sp_pr)
    text_runs: list[tuple[str, float, str | None]] = []
    paragraphs: list[list[tuple[str, float, str | None]]] = []
    tx_body = node.find("p:txBody", NS)
    if tx_body is not None:
        for para in tx_body.findall("a:p", NS):
            runs: list[tuple[str, float, str | None]] = []
            for run in list(para.findall("a:r", NS)) + list(para.findall("a:fld", NS)):
                t_node = run.find("a:t", NS)
                text = (t_node.text or "") if t_node is not None else ""
                if not text:
                    continue
                r_pr = run.find("a:rPr", NS)
                sz = _num(r_pr.get("sz"), 1800) / 100.0 if r_pr is not None else 18.0
                color_node = r_pr.find("a:solidFill/a:srgbClr", NS) if r_pr is not None else None
                runs.append((text, sz, color_node.get("val") if color_node is not None else None))
            paragraphs.append(runs)
            text_runs.extend(runs)
    return {
        "id": c_nv.get("id", ""),
        "name": c_nv.get("name", ""),
        "tag": tag,
        "box": (x, y, w, h),
        "rot": rot,
        "prst": prst,
        "has_fill": bool(has_fill),
        "has_line": bool(has_line),
        "fill_color": fill_color,
        "runs": text_runs,
        "paragraphs": paragraphs,
        "text": "".join(t for t, _, _ in text_runs),
        "is_table": node.find(".//a:tbl", NS) is not None,
    }


def _collect_shapes(root: etree._Element, scale: float) -> list[dict[str, Any]]:
    """Collect shapes with group transforms resolved into normalized px."""
    collected: list[dict[str, Any]] = []

    def walk(
        container: etree._Element,
        ax: float = 0.0,
        ay: float = 0.0,
        sx: float = 1.0,
        sy: float = 1.0,
    ) -> None:
        for node in list(container):
            local = etree.QName(node).localname
            if local == "grpSp":
                xfrm = node.find("p:grpSpPr/a:xfrm", NS)
                if xfrm is None:
                    continue
                off, ext = xfrm.find("a:off", NS), xfrm.find("a:ext", NS)
                ch_off, ch_ext = xfrm.find("a:chOff", NS), xfrm.find("a:chExt", NS)
                if None in (off, ext, ch_off, ch_ext):
                    continue
                gx, gy = _num(off.get("x")) / EMU_PER_PX * scale, _num(off.get("y")) / EMU_PER_PX * scale
                gw, gh = _num(ext.get("cx")) / EMU_PER_PX * scale, _num(ext.get("cy")) / EMU_PER_PX * scale
                cx0, cy0 = _num(ch_off.get("x")) / EMU_PER_PX * scale, _num(ch_off.get("y")) / EMU_PER_PX * scale
                ch_w, ch_h = _num(ch_ext.get("cx")) / EMU_PER_PX * scale, _num(ch_ext.get("cy")) / EMU_PER_PX * scale
                if ch_w <= 0 or ch_h <= 0:
                    continue
                nsx, nsy = sx * gw / ch_w, sy * gh / ch_h
                walk(node, ax + sx * (gx - cx0 * gw / ch_w), ay + sy * (gy - cy0 * gh / ch_h), nsx, nsy)
            else:
                shape = _read_shape(node, scale)
                if shape is None:
                    continue
                x, y, w, h = shape["box"]
                shape["box"] = (ax + sx * x, ay + sy * y, sx * w, sy * h)
                collected.append(shape)

    tree = root.find("p:cSld/p:spTree", NS)
    if tree is not None:
        walk(tree)
    return collected


def _slide_background(
    root: etree._Element, default_bg: str, shapes: list[dict[str, Any]]
) -> str:
    bg = root.find("p:cSld/p:bg/p:bgPr/a:solidFill/a:srgbClr", NS)
    if bg is not None:
        return bg.get("val", default_bg)
    # A full-bleed filled rectangle acts as the visual background.
    for sh in shapes:
        x, y, w, h = sh["box"]
        if (
            sh["has_fill"]
            and sh["fill_color"]
            and w * h >= 0.75 * 1280 * 720
            and x <= 1 and y <= 1
            and x + w >= 1279 and y + h >= 719
        ):
            return sh["fill_color"]
    return default_bg


def _audit_slide(
    slide_no: int,
    root: etree._Element,
    scale: float,
    default_bg: str,
) -> tuple[list[dict[str, Any]], dict[float, int], dict[str, Any]]:
    findings: list[dict[str, Any]] = []
    histogram: Counter[float] = Counter()
    shapes = _collect_shapes(root, scale)
    bg_color = _slide_background(root, default_bg, shapes)
    wrapped_any = False

    def host_color(sh: dict[str, Any]) -> str | None:
        """Infer the smallest filled panel enclosing a text shape (infer_host)."""
        if sh["fill_color"]:
            return sh["fill_color"]
        x, y, w, h = sh["box"]
        cx, cy = x + w / 2.0, y + h / 2.0
        candidates = []
        for panel in shapes:
            if not panel["fill_color"] or panel is sh:
                continue
            px, py, pw, ph = panel["box"]
            if (
                px <= cx <= px + pw
                and py <= cy <= py + ph
                and pw * ph > w * h
                and ph > 4
            ):
                candidates.append((pw * ph, panel["fill_color"]))
        return min(candidates)[1] if candidates else None

    def record(
        severity: str,
        rule: str,
        shape: str,
        detail: str,
        metrics: dict[str, Any] | None = None,
    ) -> None:
        findings.append(
            {
                "slide": slide_no,
                "severity": severity,
                "rule": rule,
                "shape": shape,
                "detail": detail,
                "metrics": metrics or {},
            }
        )

    # Typography histogram + text container overflow + orphan CJK wrap + contrast.
    for sh in shapes:
        if not sh["runs"] or sh["name"].startswith(("Decoration", "Chrome")):
            continue
        x, y, w, h = sh["box"]
        for text, pt, _ in sh["runs"]:
            histogram[pt] += len(text)
        inset = min(9.6, w * 0.1) if w > 20 else 0.0
        inner_w = max(1.0, w - 2 * inset)
        needed_h = 0.0
        last_line = ""
        max_font_px = 0.0
        for para in sh["paragraphs"]:
            if not para:
                needed_h += 6.0
                continue
            pt = max(pt for _, pt, _ in para)
            font_px = pt * 96.0 / 72.0
            max_font_px = max(max_font_px, font_px)
            para_text = "".join(t for t, _, _ in para)
            wrapped = _estimate_lines(para_text, inner_w, font_px)
            if len(wrapped) >= 2:
                wrapped_any = True
            needed_h += len(wrapped) * font_px * 1.15
            if len(sh["paragraphs"]) > 1:
                needed_h += font_px * 0.15
            last_line = wrapped[-1] if wrapped else ""
        tolerance = max(6.0, 0.35 * max_font_px)
        if needed_h > h + tolerance and h > 0:
            record(
                "warn",
                "text_container_overflow",
                sh["name"],
                f"estimated text height {needed_h:.0f}px exceeds box {h:.0f}px "
                f"(short by {needed_h - h:.0f}px); shorten copy or enlarge the frame",
                {"needed_px": round(needed_h, 1), "box_px": round(h, 1)},
            )
        if wrapped_any and last_line:
            plain = last_line.strip()
            if (
                len(plain) == 1
                and CJK_RE.match(plain)
                and len(sh["text"].strip()) >= 10
                and max_font_px > 0
            ):
                record(
                    "info",
                    "cjk_orphan_wrap",
                    sh["name"],
                    f"last wrapped line leaves a single character {plain!r}; "
                    "adjust copy or frame width",
                    {"char": plain},
                )
        effective_bg = host_color(sh) or bg_color
        for text, pt, color in sh["runs"]:
            if color and pt >= 12 and len(text.strip()) >= 3:
                ratio = _contrast_ratio(color, effective_bg)
                if ratio is not None and ratio < 4.5:
                    record(
                        "warn",
                        "contrast-floor",
                        sh["name"],
                        f"text color #{color} on background #{effective_bg} has "
                        f"{ratio:.1f}:1 contrast (<4.5:1)",
                        {"ratio": round(ratio, 2), "fg": color, "bg": effective_bg},
                    )

    # Independent filled panels with narrow gutters (adapted from panel_spacing).
    panels = [
        sh for sh in shapes
        if sh["has_fill"] and sh["prst"] in {"rect", "roundRect", ""}
        and 40 <= sh["box"][2] < 0.92 * 1280
        and 20 <= sh["box"][3] < 0.90 * 720
    ]
    panels.sort(key=lambda sh: sh["box"][2] * sh["box"][3], reverse=True)
    outer: list[dict[str, Any]] = []
    for sh in panels:
        bx = sh["box"]
        if not any(
            o["box"][0] <= bx[0] and o["box"][1] <= bx[1]
            and bx[0] + bx[2] <= o["box"][0] + o["box"][2]
            and bx[1] + bx[3] <= o["box"][1] + o["box"][3]
            for o in outer
        ):
            outer.append(sh)
    def bounds(sh: dict[str, Any]) -> tuple[float, float, float, float]:
        x, y, w, h = sh["box"]
        return x, y, x + w, y + h

    gutter_starts, gutter_ends = set(), set()
    tightest = None
    for i, a in enumerate(outer):
        for b in outer[i + 1:]:
            ba, bb = bounds(a), bounds(b)
            for axis, cross in ((0, 1), (1, 0)):
                first, last = (a, b) if ba[axis] < bb[axis] else (b, a)
                bf, bl = (ba, bb) if first is a else (bb, ba)
                start, end = bf[axis + 2], bl[axis]
                gap = end - start
                if not 1.0 < gap < 12.0:
                    continue
                lo, hi = cross, cross + 2
                overlap = min(bf[hi], bl[hi]) - max(bf[lo], bl[lo])
                shorter = min(bf[hi] - bf[lo], bl[hi] - bl[lo])
                if overlap < 0.40 * shorter or shorter <= 0:
                    continue
                gutter_starts.add((axis, round(start, 1)))
                gutter_ends.add((axis, round(end, 1)))
                if tightest is None or gap < tightest[0]:
                    tightest = (gap, axis, first, last)
    if tightest is not None:
        gap, axis, first, last = tightest
        if gap <= 8.0 or min(len(gutter_starts), len(gutter_ends)) >= 2:
            record(
                "warn",
                "crowded_sibling_panels",
                first["name"],
                f"independent panels separated by {gap:.1f}px "
                f"({first['name']} -> {last['name']}); widen to 16-20px",
                {"gap_px": round(gap, 1), "axis": "xy"[axis]},
            )

    # Near-axis slanted lines and horizontal rules crossing text.
    slanted = []
    rules: list[tuple[float, float, float, dict[str, Any]]] = []
    text_boxes = [sh for sh in shapes if sh["runs"] and sh["box"][2] > 0 and sh["box"][3] > 0]
    for sh in shapes:
        x, y, w, h = sh["box"]
        rot = abs(sh["rot"])
        if (sh["prst"] == "line" or sh["tag"] == "cxnSp") and 0.5 < rot < 15.0 and max(w, h) >= 120:
            slanted.append((rot, sh))
        is_rule = (
            sh["prst"] == "line"
            or (h <= 6.0 and w >= 80.0 and not sh["runs"] and (sh["has_fill"] or sh["has_line"]))
        )
        if is_rule and sh["prst"] != "line":
            rules.append((x, x + w, y + h / 2.0, sh))
    if slanted:
        angle, sh = slanted[0]
        record(
            "warn",
            "near_axis_slanted_line",
            sh["name"],
            f"line is {angle:.1f} degrees off axis; snap to 0/90 degrees "
            "or use a deliberate diagonal",
            {"angle_deg": round(angle, 2)},
        )
    crossings = []
    for x1, x2, ry, rule in rules:
        for sh in text_boxes:
            tx, ty, tw, th = sh["box"]
            overlap_x = min(x2, tx + tw) - max(x1, tx)
            if overlap_x < min(20.0, 0.5 * tw) or overlap_x <= 0:
                continue
            if ty + 0.18 * th < ry < ty + 0.82 * th:
                crossings.append((ry, rule, sh))
    if crossings:
        ry, rule, sh = crossings[0]
        record(
            "warn",
            "rule_crosses_text",
            rule["name"],
            f"horizontal rule at y={ry:.0f}px cuts through text {sh['name']!r}; "
            "move the rule or the text apart",
            {"rule_y_px": round(ry, 1), "text": sh["name"]},
        )

    table_count = sum(1 for sh in shapes if sh["is_table"])
    metrics = {
        "visible_chars": sum(histogram.values()),
        "shape_count": len(shapes),
        "table_count": table_count,
    }
    return findings, dict(histogram), metrics


def audit_pptx(
    path: str | Path,
    *,
    slides: Iterable[int] | None = None,
    strict: bool = False,
) -> dict[str, Any]:
    """Audit a PPTX for advisory visual and typography craft issues."""
    target = Path(path)
    if not target.is_file():
        raise VisualAuditError(f"pptx not found: {target}")
    selected = set(slides) if slides else None
    try:
        with zipfile.ZipFile(target) as zf:
            slide_paths, (cx, cy) = _slide_order(zf)
            default_bg = _theme_light(zf)
            findings: list[dict[str, Any]] = []
            histograms: dict[int, Counter[float]] = {}
            page_metrics: list[dict[str, Any]] = []
            checked = 0
            for number, name in enumerate(slide_paths, start=1):
                if selected is not None and number not in selected:
                    continue
                root = etree.fromstring(zf.read(name))
                scale = (1280.0 * EMU_PER_PX) / cx
                page_findings, hist, metrics = _audit_slide(number, root, scale, default_bg)
                findings.extend(page_findings)
                histograms[number] = Counter(hist)
                page_metrics.append({"slide": number, **metrics})
                checked += 1
    except (zipfile.BadZipFile, etree.XMLSyntaxError, KeyError) as exc:
        raise VisualAuditError(f"cannot audit {target}: {exc}") from exc

    deck_counter: Counter[float] = Counter()
    for hist in histograms.values():
        deck_counter.update(hist)
    total = sum(deck_counter.values())
    rows = []
    for number, hist in histograms.items():
        row_total = sum(hist.values())
        rows.append(
            {
                "slide": number,
                "visible_chars": row_total,
                "p50_pt": _percentile(hist, row_total, 50),
                "pct_below_11pt": round(
                    100 * sum(n for pt, n in hist.items() if pt < 11) / row_total, 1
                ) if row_total else 0.0,
            }
        )
    typography = {
        "total_visible_chars": total,
        "p10_pt": _percentile(deck_counter, total, 10),
        "p50_pt": _percentile(deck_counter, total, 50),
        "p90_pt": _percentile(deck_counter, total, 90),
        "pct_below_11pt": round(
            100 * sum(n for pt, n in deck_counter.items() if pt < 11) / total, 1
        ) if total else 0.0,
        "pct_below_12pt": round(
            100 * sum(n for pt, n in deck_counter.items() if pt < 12) / total, 1
        ) if total else 0.0,
        "smallest_slides": sorted(
            (row for row in rows if row["p50_pt"] is not None),
            key=lambda row: row["p50_pt"],
        )[:3],
        "densest_slides": sorted(rows, key=lambda row: -row["visible_chars"])[:3],
    }
    if typography["pct_below_11pt"] > 5.0:
        findings.append(
            {
                "slide": 0,
                "severity": "warn",
                "rule": "typography-tiny",
                "shape": "",
                "detail": (
                    f"{typography['pct_below_11pt']:.1f}% of text is below 11pt; "
                    "raise body text or reduce dense footnotes"
                ),
                "metrics": {"pct_below_11pt": typography["pct_below_11pt"]},
            }
        )

    # Deck-level flatness: near-uniform density and few type sizes.
    if len(page_metrics) >= 4:
        densities = [m["visible_chars"] for m in page_metrics]
        mean = sum(densities) / len(densities)
        cv = (sum((d - mean) ** 2 for d in densities) / len(densities)) ** 0.5 / mean if mean else 0
        size_tiers = sum(1 for pt, n in deck_counter.items() if n >= max(10, total * 0.01))
        shape_kinds = len({m["shape_count"] for m in page_metrics})
        if cv < 0.15 and size_tiers <= 2 and shape_kinds <= 2:
            findings.append(
                {
                    "slide": 0,
                    "severity": "info",
                    "rule": "deck_flat_visual_craft",
                    "shape": "",
                    "detail": (
                        "pages have near-identical text density and few type tiers; "
                        "add a rhythm-changing cover, statement, or visual anchor"
                    ),
                    "metrics": {"density_cv": round(cv, 2), "size_tiers": size_tiers},
                }
            )
        tables = sum(m["table_count"] for m in page_metrics)
        if tables > 0.4 * len(page_metrics):
            findings.append(
                {
                    "slide": 0,
                    "severity": "info",
                    "rule": "deck_table_overuse",
                    "shape": "",
                    "detail": f"{tables} tables across {len(page_metrics)} slides; consider charts or cards",
                    "metrics": {"tables": tables, "slides": len(page_metrics)},
                }
            )

    warn_count = sum(1 for f in findings if f["severity"] == "warn")
    info_count = sum(1 for f in findings if f["severity"] == "info")
    return {
        "ok": not (strict and warn_count > 0),
        "file": str(target),
        "slides_checked": checked,
        "slide_count": len(slide_paths),
        "typography": typography,
        "findings": findings,
        "warn_count": warn_count,
        "info_count": info_count,
        "strict": strict,
    }


def format_audit(result: Mapping[str, Any]) -> str:
    """Render a compact human-readable audit summary."""
    typo = result["typography"]
    sizes = " ".join(
        f"P{p}={typo[f'p{p}_pt']:.1f}" if typo[f"p{p}_pt"] is not None else f"P{p}=n/a"
        for p in (10, 50, 90)
    )
    lines = [
        f"{'OK' if result['ok'] else 'WARN'}: {result['slides_checked']}/{result['slide_count']} slides audited, "
        f"{result['warn_count']} warning(s), {result['info_count']} note(s)",
        f"Typography (pt): {sizes} | <11pt={typo['pct_below_11pt']:.1f}% "
        f"<12pt={typo['pct_below_12pt']:.1f}%",
    ]
    for item in result["findings"]:
        slide = f"slide {item['slide']}" if item["slide"] else "deck"
        shape = f" {item['shape']}" if item["shape"] else ""
        lines.append(
            f"  {slide} [{item['severity']}] {item['rule']}{shape}: {item['detail']}"
        )
    return "\n".join(lines)
