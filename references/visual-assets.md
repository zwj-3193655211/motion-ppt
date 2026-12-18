# 配图管线：先找素材，再排版

没有配图的原创 PPT 会显得像一份模板说明书。**能配图的页面先走素材管线，再决定版式**；只有确实没有合适素材时才退回纯文字版式。

## 1. 五条管线，按可得性排序

| 优先级 | 来源 | 什么时候用 | 注意 |
|---:|---|---|---|
| 1 | **用户提供的素材** | 用户给了截图、照片、旧 PPT 导出图 | 直接复制到项目 `assets/`，不要重新压缩；保留原文件名方便追溯 |
| 2 | **生图模型** | 需要情绪、氛围、概念图 | 先列模型与单价再生成；按页面用途选 16:9 或方图；失败时重试并如实报告 |
| 3 | **网络检索** | 需要真实对象、地点、人物 | 只取授权清晰、可署名的图片，`credit` 写来源与作者；不要把来源不明的图放进成稿 |
| 4 | **代码绘制** | 流程图、结构图、示意图、数据图 | 用 Pillow / matplotlib / SVG 导出 PNG，线宽与配色跟主题一致；比生成图更可控 |
| 5 | **其它 skill / MCP** | 环境里有绘图、截图、图表工具 | 直接调用，并把产物登记进 `assets` |

生图模型的调用方式取决于本机安装的 skill。以 `faroapi-image-gen` 为例：先 `--list-models` 列出模型与价格，再生成；脚本默认用 `b64_json` 返回，不依赖临时下载链接（曾出现 HTTP 200 但下载 403），写盘前会校验文件头，坏图不会落进 `assets/`。需要图片链接时显式加 `--response-format url`。**生成前必须把模型与单价告诉用户，生成后报告实际张数与花费。**

## 2. `assets` 清单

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
- 引用方式三选一：id（`"image": "hero"`）、直接路径（`"image": "assets/x.png"`）、内联对象（`{"path": "...", "caption": "..."}`）。

构建报告里的 `assets_used` 会列出实际用到的素材，交付时据此核对来源。

## 3. 四种配图版式

| 版式 | 字段 | 用途 | 动效（auto-plan 自动生成） |
|---|---|---|---|
| `hero-image` | `image`、`title`、`kicker?`、`subtitle?`、`meta?`、`motif?`、`overlay_opacity?` | 封面、章节主视觉、结束页 | 整幅图 `entrance_fade` 0.8s + 遮罩同拍淡入 + 图注淡入 |
| `image-split` | `image`、`items: [{title, text}]`（1–4 条）、`image_position: left/right` | 图文并排的说明页 | 配图按所在侧 `entrance_fly`，图注 450ms 淡入 |
| `gallery` | `images`（2–4 张）、`columns?`、`aspect?`（如 `"16:9"`）、`fit?` | 素材对比、案例墙 | 每张 `entrance_zoom` 0.65s，间隔 150ms，图注晚 120ms |
| `theme-gallery` | `themes`（2–5 个主题 key）、`notes?` | 让用户一次看全所有主题 | 通用规则 |

`hero-image` 的 `overlay_opacity` 默认 0.58；图片本身很暗时可以调低到 0.45，图片很亮时调高到 0.65，保证白色标题可读。

## 4. 尺寸与裁切

- 封面/结束页用 16:9 或更大的图，`fit: cover` 会从中心裁切；主体不要放在边缘；
- `gallery` 建议给 `aspect`（例如 `"16:9"`），让三张图等高并垂直居中；不给 `aspect` 时会拉满可用高度，宽图会被裁得很厉害；
- 方图（生图模型常见 1024×1024）放进 `image-split` 的 5.92×4.32 英寸框时按 `cover` 裁切，主体居中即可；
- 任何时候都不要为了“填满”而拉伸图片：`add_picture` 只做裁切或等比缩放，不会变形。

## 5. 交付前检查

1. 每张图都能在 `assets_used` 里找到对应的 `path` / `credit`；
2. 截图与流程图没有被裁掉关键信息（`contain` 或调 `aspect`）；
3. 图注文字没有压到页脚或图片主体；
4. 深色图上的白色文字对比度足够（必要时调 `overlay_opacity`）；
5. 生成图里的“伪文字”没有出现在标题位置（生成模型不擅长写中文）。

## 6. 实测记录（v1.6 展示稿）

- 封面、视觉系统、素材示例、结束页共 4 张来自生图模型（`gpt-image-2`，1024×1024，合计约 $0.40），1 张来自代码绘制，1 张是用户提供的参考页截图；
- 生图脚本默认 `b64_json` 返回：早期用临时 URL 时出现过 HTTP 200 但下载 403，改成 base64 后稳定；脚本 v1.4 起写盘前校验文件头，拿到错误页会报错而不是留下坏 PNG；
- `hero-image` 的整幅图最初用 `entrance_zoom`，导出视频后发现前 1 秒几乎是空页（图片从中心放大），改为 `entrance_fade` 后正常；
- `gallery` 里的宽图最初被裁掉两侧，加上 `"fit": "contain"` 与 `"aspect": "16:9"` 后完整显示。
