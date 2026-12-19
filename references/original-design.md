# 原创模式：不指定模板也能成稿

`original` 命令实现了一条不依赖任何模板文件的生成路线。它把 GordenPPTSkill 模式 C 的克制原则扩展成可复用设计系统：**用户选定的主题、16 种语义版式（含 4 种配图版式）、开放网格、可编辑原生形状、随后接原生动画**。

## 1. 什么时候用原创模式

- 用户明确说“不要模板 / 原创 / 简洁干净 / 按内容设计”；
- 用户没有指定模板，而可用模板的风格或结构不合适（或本地没有模板库）；
- 内容页类型特殊，强行套模板会牺牲叙事；
- 需要快速生成统一、专业、可继续编辑的静态稿。

有非常匹配的模板时，模板路线通常更快、视觉更丰富；两者不是互斥，可在同一技能里按任务选择。

## 2. 设计原则

1. **一页一个主结论**：标题写观点，不写“背景介绍”“情况说明”这类空标签；
2. **版面保持开放**：卡片、要点、指标、时间轴与对照默认用细规则、字级和留白分区，不给每个逻辑单元套圆角面板；
3. **信息密度受控**：卡片 1–6 项、要点 1–6 项、时间轴 3–5 步、指标 2–4 个。每张开放卡片只承担一个短判断；
4. **一个视觉锚点**：大数字、主标题或主判断只能有一个。其余元素通过缩小、变灰和留白退后；
5. **主题由用户决定**：没有默认主题。AI、数据和产品题材不需要自动对应深色科技风，只有用户明确要暗色演示或画面确实受益时才选 `tech`；
6. **配图先于排版**：能配图的页面先走素材管线（见 [`visual-assets.md`](visual-assets.md)），再决定用哪种版式；
7. **原生可编辑**：所有内容都是 PowerPoint 文本与形状，不用整页图片冒充页面；
8. **先静态后动画**：先让页面在完全静止时层级清楚，再用 `auto-plan` 或手工 spec 编排。

## 3. 六套主题与选择流程

用 `original list` 查看；**先跑 `original preview` 出样张让用户选，再写 `deck.json`**：

| key | 视觉方向 | 适合 |
|---|---|---|
| `consulting` | 暖纸底、深青、朱砂 | 商务汇报、咨询、复盘 |
| `editorial` | 暖纸、墨色、松石、朱砂 | 产品、技术、设计、年度总结与编辑式提案 |
| `sage` | 米白、松绿、陶土 | 学术、教育、研究、可持续发展 |
| `tech` | 深空蓝、青、暖橙 | 技术发布、AI、数据与创新 |
| `crimson` | 米白、绛红、暖金 | 正式汇报、党建、典礼风格 |
| `azure` | 纯白、钴蓝、云蓝 | 产品介绍、技术方案、发布会 |

主题同时定义浅色内容页与深色结束页/章节/引用页的配色；正文、标题、脚注、开放分栏与强调色自动一致，每套主题还有自己的装饰签名（`consulting` 左侧竖条、`sage` 圆环、`tech` 点阵、`crimson` 双线、`azure` 右侧细轨与方点）。题材不能替用户决定明暗。

**没有默认主题**：

- `original scaffold` 的 `--theme` 是必填参数，缺省直接失败；
- `original build` 遇到既没有顶层 `theme`、又不是每页都有 `theme` 的 spec 时直接报错；
- 全稿混排时顶层可以省略 `theme`，但每一页都要写；报告里的 `themes_used` 会列出实际用到的主题；
- 成稿前先 `original preview` 生成 18 页样张（6 套主题 × 封面/卡片/时间轴），把渲染图给用户看并问清楚选哪一套。

## 4. 工作流

```powershell
$py = "C:\Python313\python.exe"
$skill = "<本 SKILL.md 所在目录>"           # 例如 C:\Users\31936\.agents\skills\motion-ppt
$cli = "$skill\scripts\motion_ppt.py"

& $py -X utf8 $cli original list
& $py -X utf8 $cli original preview "out\theme-preview.pptx"
# 渲染样张给用户看，确认主题后再继续
& $py -X utf8 $cli original scaffold "out\deck.json" --theme editorial
# 编辑 deck.json：替换占位内容并删除顶层 "_todo": true
& $py -X utf8 $cli original lint "out\deck.json"
& $py -X utf8 $cli original build "out\deck.json" "out\base.pptx" `
  --report "out\original-report.json"

& $py -X utf8 $cli auto-plan "out\base.pptx" "out\motion.json" --profile business
# 审阅 motion.json
& $py -X utf8 $cli apply "out\base.pptx" "out\motion.json" "out\final.pptx"
& $py -X utf8 $cli validate "out\final.pptx"
```

`scaffold` 给出一个 8 页可编辑示例（主题由 `--theme` 决定）。AI 也可以直接按下面的 schema 写 `deck.json`，不必从脚手架的示例页开始。

`original lint "out\deck.json"` 是构建前的内容预检（有 `warn` 返回码为 1，`info` 不阻断）：`todo-marker`、`placeholder-text`、`generic-title`、`title-too-long`、`duplicate-title`、`dense-text`、`missing-asset`，以及 `layout-monotony`、`notes-beats`（info）。它只读 spec，不渲染文件；阈值与修法见 [`content-and-narrative.md`](content-and-narrative.md) 第 3、7 节。加 `--json` 输出 `findings`、`warn_count`、`info_count`、`slides_checked`。

## 5. `deck.json` 结构

```json
{
  "version": 1,
  "theme": "editorial",
  "title": "演示标题（用于页脚）",
  "assets": {
    "hero": {"path": "assets/cover.png", "caption": "封面配图", "credit": "生图模型"}
  },
  "slides": [
    {"layout": "cover", "kicker": "2027 · REVIEW", "title": "真正的主标题", "subtitle": "一句副标题", "meta": "汇报人 · 部门 · 日期", "motif": "REVIEW"},
    {"layout": "cards", "kicker": "KEY MOVES", "title": "三条核心举措", "cards": [{"number": "01", "title": "举措一", "text": "说明动作与结果"}]},
    {"layout": "hero-image", "theme": "tech", "image": "hero", "title": "整幅配图页", "subtitle": "图片建立情绪，文字只留一个结论。"}
  ]
}
```

- 顶层必须有 `slides`；`theme` 要么写在顶层，要么每页都写；`title` 只用于页脚。
- 配图版式通过顶层 `assets` 清单引用素材，字段与来源标注见 [`visual-assets.md`](visual-assets.md)。
- 每页可选 `notes`（字符串或句子数组）：写进**备注页**，作为讲稿；`auto-plan --beats click` 按句对照拍点，`lint` 会在句数与拍数不一致时给出 `notes-beat-mismatch`。
- `original build` 默认拒绝仍含 `_todo: true` 的 spec，避免把占位稿当成品；调试时可用 `--allow-placeholders`。
- 输出默认拒绝覆盖已有文件；使用 `--overwrite` 显式允许。
- `original build` 会估算每个文本框的容量并检查画布边界，报告里的 `fit_warnings` / `text_overflow_count` / `canvas_overflow_count` 列出问题；`--fail-on-overflow` 把出框当错误并且不写文件。估算按 1em 中文 + 字形宽度西文、单行只算字面高度，抓的是“装不下”，不是精确排版。

## 6. 十六种版式

### `cover`

`kicker`（眉题）、`title`、`subtitle`、`meta`、`motif`（右侧短词）。

### `agenda`

`kicker`、`title`、`subtitle?`、`items: [{title, subtitle, number?}]`，1–8 项，两列阅读顺序。

### `section`

`number`、`title`、`subtitle?`，深色章节页。

### `bullets`

`kicker`、`title`、`subtitle?`、`items: [{title, text}]`，1–6 项。每项是一个开放文本行，用编号、标题与细分隔线组织，不再套整行圆角面板。

### `cards`

`kicker`、`title`、`subtitle?`、`cards: [{number?, tag?, title, text?}]`，1–6 项。渲染器把它排成开放式分栏：每栏只有顶部规则线、大编号、标题和短正文。第一栏使用强调色，其余栏使用主色，不放整块圆角底色。

### `two-column`

`kicker`、`title`、`subtitle?`，左右为 `left` / `right`：

```json
{
  "layout": "two-column",
  "title": "模板与原创如何选择",
  "left": {"heading": "使用模板", "items": ["成熟风格", "快速成稿"]},
  "right": {"heading": "原创设计", "items": ["定制结构", "简洁清晰"]}
}
```

每侧最多 5 项；也兼容 `left_title/left_items`。左右内容以细规则线和编号列表呈现，不填充大面板。

### `metrics`

`kicker`、`title`、`subtitle?`、`metrics: [{value, label, note?}]` 2–4 个、`takeaway?`。指标使用大数字加顶部规则线，结论写在另一条横线下方。

### `timeline`

`kicker`、`title`、`subtitle?`、`steps: [{label?, period?, title, text?}]`，3–5 步。节点、时间轴和开放步骤列共同表达顺序，不给每一步套卡片。

### `comparison`

与 `two-column` 相同的数据结构；左右使用不同标题色，中间以细竖线和小号 `VS` 分隔，适合前后或方案对比。

### `statement`

`kicker?`、`title`（一句核心判断）、`body?`、`accents?: [{label, text?}]` 1–3 个。适合“一页只讲一句话”。

### `quote`

`kicker?`、`quote`、`attribution?`。深色引用页。

### `closing`

`kicker`、`title`、`subtitle?`、`meta?`、`motif?`。与封面同结构，形成首尾呼应。

### `hero-image`

`image`（`assets` 里的 id、路径或内联对象）、`title`、`kicker?`、`subtitle?`、`meta?`、`motif?`、`overlay_opacity?`（默认 0.58）、`fit?`。整幅图片铺满 16:9，文字压在深色遮罩上；不渲染页脚。适合封面、章节主视觉和结束页。

### `image-split`

`image`、`items: [{title, text?}]`（1–4 条）、`image_position: left|right`（默认 `right`）、`fit?`。配图 5.92×4.32 英寸，文字栏用细规则线组织。

### `gallery`

`images`（2–4 张）、`columns?`（默认 2 张时 2 列、3–4 张时 3 列）、`aspect?`（如 `"16:9"`，给了就按该比例定框并整体垂直居中）、`fit?`（单张素材可在 `assets` 里写 `fit`）。每张图下方一行图注。

### `theme-gallery`

`themes`（2–5 个主题 key）、`notes?`（与 `themes` 等长的说明数组，缺省用各主题的适用场景）。一屏并排展示主题底色、主色/强调色/中性色与说明，是“让用户挑主题”的正式页面。

## 7. 形状命名与动画协作

原创模式生成可被 `auto-plan` 直接识别的形状：

- 内容对象命名为 `Title`、`Kicker`、`Card 1`、`Metric 1`、`Timeline Step 1`、`Point 1` 等；
- 页脚、规则线、时间轴节点等静态装饰以 `Chrome` 或 `Decoration` 开头；
- `auto-plan` 会跳过 `Chrome` / `Decoration`，按阅读顺序选择内容对象；
- 卡片、要点、指标、双栏与时间轴步骤都是**单个带文字的原生文本框**，所以一个逻辑单元只产生一组动画，不会把标题/正文拆散乱飞。
- 顶部规则线、时间轴和页脚以 `Decoration` / `Chrome` 开头，不会进入自动动画。
- 语义化版式有专属命名：`Decoration Timeline Axis` / `Node N` / `Dot N`、`Media Hero` / `Media Hero Overlay` / `Media Split` / `Media N` / `Media Caption`。`auto-plan` 的语义规划器靠这些名字编排（时间轴轴线生长、整幅图淡入、图库逐张缩放），不会被通用规则打乱。

需要更细的动画控制时，静态稿构建后用 `inspect` 查看实际 `shape_id`，按 [`motion-cookbook.md`](motion-cookbook.md) 手工写 spec。

## 8. 质量检查

自动测试已检查：

- 6 个主题与 16 个版式都能成功生成，配图版式会校验素材文件是否存在；
- `original lint` 对示例 spec 无告警，对含占位词、标签式标题、过长/重复标题、过密文案、缺失素材、连续同版式和超长讲稿的坏样例能给出对应规则；
- 所有顶层形状几何位于 16:9 画布内；
- 生成稿可继续 `auto-plan → apply → validate`；
- 讲稿会写进备注页并能读回；超长文案会被容量检查报警，`--fail-on-overflow` 会拒绝出框的稿子；
- 页脚与装饰形状不会被自动动画选中（时间轴的轴线与节点由语义规划器显式编排）；
- 缺少主题的 spec 会被拒绝，`original preview` 能生成 18 页六主题样张。

生成后至少检查一页封面、一页信息最密页和一页数字页：标题是否只表达一个判断，正文是否仍在支撑标题，页面是否只剩颜色和字号两种层级，长中文是否出现孤字或孤标点。若当前 Windows 环境有 PowerPoint COM，应导出目标 PNG 逐页查看。结构测试通过不能替代真实视觉检查。
