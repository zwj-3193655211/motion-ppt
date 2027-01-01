# 配图管线：先探测、先询问，再找素材排版

**配图是 PPT 视觉质量的主干，不是可选装饰。** 没有配图的原创 PPT 会显得像一份模板说明书：封面、章节页与数据主视觉缺少视觉锚点，信息层次和记忆点都立不起来。因此**「全页原生形状 + 零图片」默认视为不合格交付**；只有用户明确选择「A 不使用配图」时才允许退回纯文字版式。

**先定来源，再走素材管线，最后决定版式；且必须先问用户，不能替用户决定。** 典型违规：探测到本机有绘图 skill 就自行调用、认为「SVG/代码绘图更省事」直接开做、或者做完才发现一张图都没有再事后补图。正确顺序永远是 `asset-sources` 探测 → 组 A / 组 B 询问（含素材路径）→ 复述确认卡 → 按选定来源生成/复制素材 → 登记 `assets` → 排版。

这套 skill 面向**任意用户与任意 agent**：有的 agent（豆包、Codex 等）自带绘图能力，不需要额外 skill；有的电脑装了生图 skill 和 API，有的什么都没有。因此**禁止硬编码某个用户的 skill 路径、API 或密钥**，必须先探测、再询问。

## 1. 先探测、再询问

```powershell
& $py -X utf8 $cli asset-sources            # 人读报告 + 询问话术
& $py -X utf8 $cli asset-sources --json     # 结构化结果
```

`asset-sources` 按运行时环境报告 8 类来源：`none`、`user-provided`、`pending`、`svg`、`code`、`skill`、`web`、`agent-native`。其中 `svg` / `code` / `skill` 由 CLI 实测（含 Pillow/matplotlib、SVG 渲染后端、扫描 `~/.agents/skills`、`~/.workbuddy/skills`、`MOTION_PPT_SKILL_DIRS` 里的绘图技能与凭据状态、以及 `asset-sources.json` 中的自定义命令）；`web` 和 `agent-native` 标为 `agent-dependent`，由 agent 自己判断。

按当前 agent 能力问用户（每轮 2–4 个选项）：

- **组 A**：A 不使用配图 / B 我前期提供素材 / C 先留占位、后期自行补充 / D 由 AI 生成或检索；
- **组 B（若选 D）**：A 当前 agent 自带绘图能力 / B SVG 矢量绘图 / C 代码绘图 / D 联网搜索或调用我指定的工具或 skill。

## 2. 八类来源怎么执行

| 来源 | 什么时候用 | 执行方式与注意 |
|---|---|---|
| `none` 不使用配图 | 纯文字、数据结论更利落 | 退回 `statement` / `bullets` / `metrics` 等版式，不硬塞图 |
| `user-provided` 用户前期提供 | 已有截图、照片、旧稿导出图 | 直接复制到项目 `assets/`，不重新压缩，保留原文件名 |
| `pending` 后期自行补充 | 先定版式与图文结构，素材以后再给 | `assets` 条目写 `"status": "pending"`，构建时画可见占位框并在报告 `pending_assets` 列出，**不谎称完成** |
| `svg` SVG 矢量绘图 | 流程图、架构图、示意图、图标 | `svg diagram` 生成 SVG + PNG 双份或与主题一致的配色；`svg render` 渲染已有 SVG 子集；SVG 作为**资产**，页面仍是原生可编辑形状 |
| `code` 代码绘图 | 数据图、结构图、精确示意图 | Pillow / matplotlib 直接出 PNG，线宽与配色跟主题一致 |
| `web` 联网搜索 | 真实人物、地点、物体 | 只取授权清晰、可署名的图片，`credit` 写来源与作者；取决于 agent 是否具备检索能力 |
| `skill` 指定工具 / skill | 用户本机有绘图 skill、CLI 或 API | 在 `asset-sources.json` 登记命令模板后 `asset-generate` 调用；探测到的技能仅为候选，由用户确认 |
| `agent-native` agent 自带绘图 | 豆包、Codex 等自带生图/绘图工具 | 直接用该工具产物并登记 `assets`，无需再调用外部 skill |

付费生图模型必须先列模型与单价、用户同意后再调用，生成后报告实际张数与花费。以本机探测到的 `faroapi-image-gen` 为例：先 `--list-models` 拉实时价格，再生成；脚本默认 `b64_json` 返回并在写盘前校验文件头（临时 URL 曾出现 HTTP 200 但下载 403）。**这只是一个环境示例，不是本技能的依赖；换台机器时应重新 `asset-sources` 探测。**

## 3. `assets` 清单

顶层 `assets` 是一份“素材登记表”，版式里用 id 引用：

```json
{
  "assets": {
    "hero": {
      "path": "assets/generated/hero.png",
      "caption": "封面配图 · 生图模型",
      "credit": "gpt-image-2",
      "fit": "cover"
    },
    "flow": {
      "path": "assets/code/flow.png",
      "caption": "素材管线",
      "fit": "contain"
    }
  },
  "slides": [
    {"layout": "hero-image", "image": "hero", "title": "…"},
    {"layout": "gallery", "images": ["hero", "flow"], "aspect": "16:9"}
  ]
}
```

- `path`：相对 `deck.json` 所在目录，或绝对路径；文件不存在时 `original build` 直接报错，不会静默跳过；
- `caption` / `credit`：会渲染成页面上的小字说明（图注），来源写清楚；
- `fit`：`cover`（默认，铺满并裁切）或 `contain`（完整显示、不裁切）。**截图、流程图、整页缩略图一律用 `contain`**；
- 引用方式三选一：id（`"image": "hero"`）、直接路径（`"image": "assets/x.png"`）、内联对象（`{"path": "...", "caption": "..."}`）；
- `svg`：可选字段，保留矢量源文件路径（渲染后的 PNG 仍由 `path` 指向）；
- 后期补充：`"status": "pending"` 时可没有 `path`，构建生成可见占位框；若同时给了 `path` 且文件存在，则正常插入真图。

构建报告里的 `assets_used` 列出实际用到的素材，`pending_assets` 列出尚未补齐的占位，交付时据此核对来源。

## 4. SVG 矢量绘图与渲染

SVG 是重要的矢量补充，但**不是把整页 PPT 压成 SVG**：页面仍由 `original_decks.py` 生成原生可编辑形状，SVG 只产出图示/插图资产。

```powershell
# 内置 7 种主题配色图示：flow / layers / cycle / timeline / quadrant / funnel / grid
& $py -X utf8 $cli svg presets
& $py -X utf8 $cli svg diagram flow "out\diagram-spec.json" "assets\svg" `
  --name pipeline --theme consulting --register "out\deck.json" --asset-id pipeline

# 渲染已有 SVG（支持 rect / circle / ellipse / line / polyline / polygon / path(M/L/Z) / text / translate）
& $py -X utf8 $cli svg render "assets\svg\custom.svg" "assets\svg\custom.png" --width 1600
```

- 每次生成同时保留 `.svg` 矢量源与 `.png` 渲染件；`--register` 会自动按 `deck.json` 所在目录规范化相对路径并写入 `assets`；
- 渲染器仅依赖 Pillow，使用系统 CJK 字体；渐变、滤镜、剪裁、复杂贝塞尔路径会明确警告或拒绝，不静默产出坏图；
- 若环境没有 Pillow，仍写出 SVG 并提示 PNG 未渲染；
- SVG 图示适合流程图、分层架构、循环、时间轴、象限、漏斗与卡片网格；需要真实场景/情绪图时仍走生图或检索。

## 5. 用户指定的绘图工具 / skill

不写死任何本机路径。用户在 `asset-sources.json`（可放当前目录、skill 根目录、`~/.workbuddy/`，或用 `MOTION_PPT_ASSET_CONFIG` 指定）登记命令模板：

```json
{
  "version": 1,
  "tools": [
    {
      "id": "my-draw-cli",
      "label": "我的绘图工具",
      "command": ["python", "D:/tools/gen.py", "--prompt", "{prompt}", "--size", "{size}", "--output", "{output}"]
    }
  ]
}
```

占位符只允许 `{prompt}` / `{size}` / `{output}`，命令以参数数组执行（不经过 shell 拼接）。`asset-sources` 会检查入口是否在 PATH 中；`asset-generate my-draw-cli "提示词" "assets/gen/a.png" --size 1024x1024` 调用并输出可登记进 `assets` 的条目。若用户选择的是 agent 自带绘图能力，直接用 agent 产物登记即可，无需配置此文件。

## 6. 四种配图版式

| 版式 | 字段 | 用途 | 动效（auto-plan 自动生成） |
|---|---|---|---|
| `hero-image` | `image`、`title`、`kicker?`、`subtitle?`、`meta?`、`motif?`、`overlay_opacity?` | 封面、章节主视觉、结束页 | 整幅图 `entrance_fade` 0.8s + 遮罩同拍淡入 + 图注淡入 |
| `image-split` | `image`、`items: [{title, text}]`（1–4 条）、`image_position: left/right` | 图文并排的说明页 | 配图按所在侧 `entrance_fly`，图注 450ms 淡入 |
| `gallery` | `images`（2–4 张）、`columns?`、`aspect?`（如 `"16:9"`）、`fit?` | 素材对比、案例墙 | 每张 `entrance_zoom` 0.65s，间隔 150ms，图注晚 120ms |
| `theme-gallery` | `themes`（2–5 个主题 key）、`notes?` | 让用户一次看全所有主题 | 通用规则 |

`hero-image` 的 `overlay_opacity` 默认 0.58；图片本身很暗时可以调低到 0.45，图片很亮时调高到 0.65，保证白色标题可读。

## 7. 尺寸与裁切

- 封面/结束页用 16:9 或更大的图，`fit: cover` 会从中心裁切；主体不要放在边缘；
- `gallery` 建议给 `aspect`（例如 `"16:9"`），让三张图等高并垂直居中；不给 `aspect` 时会拉满可用高度，宽图会被裁得很厉害；
- 方图（生图模型常见 1024×1024）放进 `image-split` 的 5.92×4.32 英寸框时按 `cover` 裁切，主体居中即可；
- 任何时候都不要为了“填满”而拉伸图片：`add_picture` 只做裁切或等比缩放，不会变形。

## 8. 交付前检查

1. 每张图都能在 `assets_used` 里找到对应的 `path` / `credit`；
2. 截图与流程图没有被裁掉关键信息（`contain` 或调 `aspect`）；
3. 图注文字没有压到页脚或图片主体；
4. 深色图上的白色文字对比度足够（必要时调 `overlay_opacity`）；
5. 生成图里的“伪文字”没有出现在标题位置（生成模型不擅长写中文）；
6. 若有 `pending_assets`，在交付说明里明确列出哪些页还是占位、替换路径是什么。

## 9. 实测记录（v1.6 展示稿）

- 封面、视觉系统、素材示例、结束页共 4 张来自生图模型（`gpt-image-2`，1024×1024，合计约 $0.40），1 张来自代码绘制，1 张是用户提供的参考页截图；
- 生图脚本默认 `b64_json` 返回：早期用临时 URL 时出现过 HTTP 200 但下载 403，改成 base64 后稳定；脚本 v1.4 起写盘前校验文件头，拿到错误页会报错而不是留下坏 PNG；
- `hero-image` 的整幅图最初用 `entrance_zoom`，导出视频后发现前 1 秒几乎是空页（图片从中心放大），改为 `entrance_fade` 后正常；
- `gallery` 里的宽图最初被裁掉两侧，加上 `"fit": "contain"` 与 `"aspect": "16:9"` 后完整显示。
