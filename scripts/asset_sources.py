#!/usr/bin/env python3
"""Discover portable image/diagram sources and help agents ask the user.

Nothing here assumes a particular machine, agent, paid API, or installed skill.
Capabilities are probed at runtime; anything that depends on the agent itself
(web search MCP, built-in image generation) is reported as agent-dependent.
"""
from __future__ import annotations

import importlib.util
import json
import os
import re
import shutil
import subprocess
from collections.abc import Mapping
from pathlib import Path
from typing import Any

SKILL_ROOT = Path(__file__).resolve().parent.parent

SOURCE_OPTIONS: tuple[dict[str, str], ...] = (
    {"id": "none", "label": "不使用配图", "when": "纯文字/数据版式更清晰，或用户明确不要图"},
    {"id": "user-provided", "label": "用户前期提供素材", "when": "已有截图、照片、旧稿导出图、品牌视觉"},
    {"id": "pending", "label": "用户后期自行补充", "when": "先出带占位框的版式与清单，后续替换"},
    {"id": "svg", "label": "SVG 矢量绘图", "when": "流程图、架构图、示意图、图标等需要可编辑矢量"},
    {"id": "code", "label": "代码绘图", "when": "Pillow / matplotlib 绘制数据图与结构图"},
    {"id": "web", "label": "联网搜索", "when": "需要真实人物/地点/物体，且能确认授权与署名"},
    {"id": "skill", "label": "调用用户指定的工具 / skill 绘图", "when": "用户本机有绘图 skill、CLI 或 API"},
    {"id": "agent-native", "label": "当前 agent 自带绘图能力", "when": "如豆包、Codex 等自带生图/绘图工具"},
)

DRAW_SKILL_KEYWORDS = (
    "image", "生图", "绘图", "画图", "图片生成", "配图", "diagram",
    "svg", "draw", "illustration", "picture", "media-gen", "flux", "midjourney",
)
PLACEHOLDERS = {"prompt", "size", "output"}


class AssetSourceError(ValueError):
    """Raised when a configured custom image tool cannot be used safely."""


def _has_module(name: str) -> bool:
    try:
        return importlib.util.find_spec(name) is not None
    except (ImportError, ValueError):
        return False


def _skill_roots(env: dict[str, str], home: Path) -> list[Path]:
    roots: list[Path] = []
    extra = env.get("MOTION_PPT_SKILL_DIRS") or ""
    explicit = [Path(part.strip()).expanduser() for part in re.split(r"[;:]", extra) if part.strip()]
    if explicit:
        roots.extend(explicit)
    else:
        roots.extend([
            home / ".agents" / "skills",
            home / ".workbuddy" / "skills",
            SKILL_ROOT.parent,
        ])
    seen: set[Path] = set()
    result: list[Path] = []
    for root in roots:
        resolved = root.resolve()
        if resolved not in seen and resolved.is_dir():
            seen.add(resolved)
            result.append(resolved)
    return result


def _read_skill_meta(skill_md: Path) -> tuple[str, str]:
    text = skill_md.read_text(encoding="utf-8", errors="replace")
    head = text[:4000]
    name = ""
    description = ""
    if head.startswith("---"):
        end = head.find("\n---", 3)
        front = head[3:end if end > 0 else 1200]
        for line in front.splitlines():
            if line.startswith("name:"):
                name = line.split(":", 1)[1].strip().strip('"\'')
            elif line.startswith("description:"):
                description = line.split(":", 1)[1].strip().strip('"\'')
    if not name:
        for line in head.splitlines():
            if line.startswith("# "):
                name = line[2:].strip().split("（")[0].split("(")[0]
                break
    return name or skill_md.parent.name, description


def _skill_credential_state(skill_dir: Path, env: dict[str, str]) -> tuple[str, str]:
    """Report credential presence without reading or exposing secret values."""
    env_file = skill_dir / ".env"
    if env_file.is_file():
        try:
            content = env_file.read_text(encoding="utf-8", errors="replace")
        except OSError:
            return "discovered", "无法读取 .env"
        for line in content.splitlines():
            match = re.match(r"\s*([A-Za-z_][A-Za-z0-9_]*)\s*=\s*(.*)$", line)
            if not match:
                continue
            key, value = match.group(1), match.group(2).strip().strip('"\'')
            if any(token in key.upper() for token in ("KEY", "TOKEN", "SECRET")):
                if value and not value.startswith("${"):
                    return "ready", f".env 已配置 {key}"
                if env.get(key):
                    return "ready", f"环境变量已配置 {key}"
                return "needs-credentials", f".env 中 {key} 为空"
    if any(
        any(token in key.upper() for token in ("IMAGE_API_KEY", "FARO_API_KEY", "OPENAI_API_KEY", "DRAW_API_KEY"))
        for key in env
    ):
        return "ready", "环境变量已配置绘图 API key"
    return "discovered", "未检测到凭据文件（可能是 agent 内置或免密工具）"


def discover_draw_skills(
    env: dict[str, str] | None = None, home: Path | None = None
) -> list[dict[str, Any]]:
    env = env or dict(os.environ)
    home = (home or Path.home()).expanduser()
    found: list[dict[str, Any]] = []
    for root in _skill_roots(env, home):
        for skill_md in sorted(root.glob("*/SKILL.md")):
            skill_dir = skill_md.parent
            if skill_dir.resolve() == SKILL_ROOT.resolve():
                continue
            name, description = _read_skill_meta(skill_md)
            haystack = f"{skill_dir.name} {name} {description}".casefold()
            if not any(keyword.casefold() in haystack for keyword in DRAW_SKILL_KEYWORDS):
                continue
            scripts = [
                path for path in (skill_dir / "scripts").glob("*")
                if path.is_file() and path.suffix in {".py", ".js", ".ts", ".mjs", ".sh", ".ps1"}
            ] if (skill_dir / "scripts").is_dir() else []
            status, detail = _skill_credential_state(skill_dir, env)
            found.append({
                "name": name,
                "dir": str(skill_dir),
                "skill_md": str(skill_md),
                "has_scripts": bool(scripts),
                "status": status,
                "detail": detail,
            })
    found.sort(key=lambda item: ({"ready": 0, "needs-credentials": 1, "discovered": 2}.get(item["status"], 3), item["name"]))
    return found


def config_paths(
    env: dict[str, str] | None = None,
    *,
    cwd: Path | None = None,
    home: Path | None = None,
) -> list[Path]:
    env = env or dict(os.environ)
    home = (home or Path.home()).expanduser()
    candidates: list[Path] = []
    explicit = env.get("MOTION_PPT_ASSET_CONFIG")
    if explicit:
        candidates.append(Path(explicit).expanduser())
    candidates.extend([
        (cwd or Path.cwd()) / "asset-sources.json",
        SKILL_ROOT / "asset-sources.json",
        home / ".workbuddy" / "asset-sources.json",
    ])
    return [path for path in dict.fromkeys(candidates) if path.is_file()]


def load_custom_tools(
    env: dict[str, str] | None = None,
    *,
    cwd: Path | None = None,
    home: Path | None = None,
) -> list[dict[str, Any]]:
    env = env or dict(os.environ)
    tools: list[dict[str, Any]] = []
    seen: set[str] = set()
    for path in config_paths(env, cwd=cwd, home=home):
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            continue
        for item in data.get("tools", []) if isinstance(data, dict) else []:
            if not isinstance(item, dict):
                continue
            tool_id = str(item.get("id") or "").strip()
            label = str(item.get("label") or tool_id).strip()
            command = item.get("command")
            if not tool_id or tool_id in seen or not isinstance(command, list) or not command:
                continue
            if not all(isinstance(part, str) and part.strip() for part in command):
                continue
            used = set(re.findall(r"\{([a-z]+)\}", " ".join(command)))
            if used - PLACEHOLDERS:
                continue
            resolved = shutil.which(command[0].replace("{output}", "").split()[0]) is not None
            tools.append({
                "id": tool_id,
                "label": label,
                "command": command,
                "config": str(path),
                "status": "ready" if resolved else "missing-binary",
                "detail": f"入口 {command[0]} " + ("可用" if resolved else "不在 PATH 中"),
            })
            seen.add(tool_id)
    return tools


def probe(
    env: dict[str, str] | None = None,
    *,
    cwd: Path | None = None,
    home: Path | None = None,
) -> dict[str, Any]:
    env = env or dict(os.environ)
    home = (home or Path.home()).expanduser()
    pillow = _has_module("PIL")
    cairo = _has_module("cairosvg")
    matplotlib = _has_module("matplotlib")
    external_svg = next(
        (name for name in ("rsvg-convert", "inkscape", "magick") if shutil.which(name)),
        None,
    )
    skills = discover_draw_skills(env, home=home)
    custom = load_custom_tools(env, cwd=cwd, home=home)
    ready_skills = [s for s in skills if s["status"] == "ready"]
    ready_custom = [t for t in custom if t["status"] == "ready"]
    has_skill = bool(ready_skills or ready_custom)

    capabilities = {
        "none": {"status": "ready", "detail": "始终可用"},
        "user-provided": {"status": "ready", "detail": "用户提供路径后复制到 assets/"},
        "pending": {"status": "ready", "detail": "assets 标 pending 后生成占位框，不伪造图片"},
        "svg": {
            "status": "ready" if (pillow or cairo or external_svg) else "unavailable",
            "detail": (
                "内置 SVG 图示模板 + 子集渲染（Pillow）"
                if pillow else
                ("cairosvg 可用" if cairo else (f"{external_svg} 可用" if external_svg else "缺少 SVG 渲染后端"))
            ),
        },
        "code": {
            "status": "ready" if (pillow or matplotlib) else "unavailable",
            "detail": "Pillow / matplotlib 可用" if (pillow or matplotlib) else "缺少 Pillow / matplotlib",
        },
        "skill": {
            "status": "ready" if has_skill else ("needs-credentials" if skills else "unavailable"),
            "detail": (
                f"已探测到 {len(ready_skills)} 个绘图 skill、{len(ready_custom)} 个自定义命令"
                if has_skill else
                ("发现绘图 skill 但尚未配置凭据" if skills else "未发现可用绘图 skill 或自定义命令")
            ),
        },
        "web": {"status": "agent-dependent", "detail": "取决于当前 agent 是否具备联网搜索/图片检索能力"},
        "agent-native": {"status": "agent-dependent", "detail": "取决于当前 agent 是否自带生图/绘图工具"},
    }
    return {
        "ok": True,
        "portable": True,
        "options": SOURCE_OPTIONS,
        "capabilities": capabilities,
        "skills": skills,
        "custom_tools": custom,
        "config_paths": [str(path) for path in config_paths(env, cwd=cwd, home=home)],
        "question": format_question(capabilities, skills, custom),
    }


def format_question(
    capabilities: dict[str, dict[str, str]],
    skills: list[dict[str, Any]] | None = None,
    custom: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """Build a 2-question prompt that fits 2-4 options per question."""
    skills = skills or []
    custom = custom or []
    detected = [s["name"] for s in skills[:3]]
    detected += [t["label"] for t in custom[:2]]
    hint = "（本机探测到：" + "、".join(detected) + "）" if detected else "（本机未探测到额外绘图 skill/API）"

    return {
        "group_a": {
            "question": "这批 PPT 的配图怎么处理？（先定要不要图、素材谁出）",
            "options": [
                "A 不使用配图（纯文字/版式更利落）",
                "B 我前期提供素材（给路径或拖进来）",
                "C 先留占位，我后期自行补充",
                "D 由 AI 生成或检索（继续选下面一类）",
            ],
        },
        "group_b": {
            "question": "若选 D，AI 生成/检索走哪条路？" + hint,
            "options": [
                "A 当前 agent 自带绘图能力（如豆包 / Codex）",
                "B SVG 矢量绘图（流程图、架构图、示意图）",
                "C 代码绘图（Pillow / matplotlib）",
                "D 联网搜索 / 调用我指定的工具或 skill（请说明来源与授权）",
            ],
        },
        "full_checklist": [f"{item['id']}: {item['label']}" for item in SOURCE_OPTIONS],
        "hard_gates": [
            "必须先向用户提出组 A / 组 B 并复述确认，未获答复不得替用户选来源、不得跳过配图；只有用户明确选「A 不使用配图」才允许零图片稿。",
            "配图是视觉质量主干：封面、章节页与数据主视觉页无图或pending占位即视为不合格，不能以「纯矢量更利落」事后合理化。",
            "付费生图前必须列出模型与单价并等用户同意；不要把本机密钥或 skill 路径写成硬编码依赖。",
            "联网图片只取授权清晰、可署名的来源，并在 assets.credit 写明。",
            "选择「后期自行补充」时生成可见占位框与待补清单，不谎称已完成配图。",
            "agent 自带绘图能力时直接用其产物并登记 assets，不必强求调用外部 skill。",
        ],
    }


def build_custom_command(
    tool: dict[str, Any], *, prompt: str, size: str, output: Path
) -> list[str]:
    """Expand a configured tool command; no shell interpolation is used."""
    values = {"prompt": prompt, "size": size, "output": str(output)}
    return [part.format(**values) for part in tool["command"]]


def run_custom_tool(
    tool: dict[str, Any], *, prompt: str, size: str, output: Path
) -> dict[str, Any]:
    argv = build_custom_command(tool, prompt=prompt, size=size, output=output)
    proc = subprocess.run(argv, capture_output=True, text=True, encoding="utf-8", errors="replace")
    if proc.returncode != 0 or not output.is_file():
        raise AssetSourceError(
            f"custom image tool {tool['id']!r} failed (exit {proc.returncode}): "
            f"{(proc.stderr or proc.stdout or '').strip()[:400]}"
        )
    return {
        "ok": True,
        "tool": tool["id"],
        "output": str(output),
        "command": argv,
    }


def format_probe(result: Mapping[str, Any]) -> str:
    lines = ["配图来源探测（按当前环境，不依赖特定用户或 agent）", ""]
    for option in result["options"]:
        cap = result["capabilities"][option["id"]]
        lines.append(
            f"  {option['id']:<14} [{cap['status']:<16}] {option['label']} —— {cap['detail']}"
        )
    if result["skills"]:
        lines += ["", "发现的绘图 skill："]
        for skill in result["skills"]:
            lines.append(f"  - {skill['name']} [{skill['status']}] {skill['detail']}")
    if result["custom_tools"]:
        lines += ["", "配置的自定义绘图命令："]
        for tool in result["custom_tools"]:
            lines.append(f"  - {tool['id']} [{tool['status']}] {tool['detail']}")
    q = result["question"]
    lines += [
        "",
        q["group_a"]["question"],
        *[f"    {opt}" for opt in q["group_a"]["options"]],
        "",
        q["group_b"]["question"],
        *[f"    {opt}" for opt in q["group_b"]["options"]],
    ]
    return "\n".join(lines) + "\n"
