# 原创模式：不指定模板也能成稿

`original` 命令实现了一条不依赖任何模板文件的生成路线。它把 GordenPPTSkill 模式 C 的克制原则扩展成可复用设计系统：**统一主题、12 种语义版式、可编辑原生形状、随后接原生动画**。

## 1. 什么时候用原创模式

- 用户明确说“不要模板 / 原创 / 简洁干净 / 按内容设计”；
- 用户没有指定模板，而可用模板的风格或结构不合适（或本地没有模板库）；
- 内容页类型特殊，强行套模板会牺牲叙事；
- 需要快速生成统一、专业、可继续编辑的静态稿。

有非常匹配的模板时，模板路线通常更快、视觉更丰富；两者不是互斥，可在同一技能里按任务选择。

## 2. 设计原则

1. **一页一个主结论**：标题写观点，不写“背景介绍”“情况说明”这类空标签；
2. **信息密度受控**：卡片 1–6 项、要点 1–6 项、时间轴 3–5 步、指标 2–4 个；
3. **统一视觉系统**：一个主题贯穿全稿，一个主色 + 一个强调色，颜色对比明确；
4. **留白与对齐**：统一左右边距、标题位置和页码；避免卡片套卡片与无意义装饰；
5. **原生可编辑**：所有内容都是 PowerPoint 文本与形状，不用整页图片冒充页面；
6. **先静态后动画**：先让页面在完全静止时层级清楚，再用 `auto-plan` 或手工 spec 编排。

## 3. 五套主题

用 `original list` 查看；`deck.json` 顶层 `theme` 选择其一：

| key | 视觉方向 | 适合 |
|---|---|---|
| `consulting` | 暖纸底、深青、朱砂 | 商务汇报、咨询、复盘 |
| `editorial` | 冷白、钴蓝、琥珀 | 通用提案、产品、年度总结 |
| `sage` | 米白、松绿、陶土 | 学术、教育、研究、可持续发展 |
| `tech` | 深空蓝、青、暖橙 | 技术发布、AI、数据与创新 |
| `crimson` | 米白、绛红、暖金 | 正式汇报、党建、典礼风格 |

主题同时定义浅色页面与深色封面/章节/引用页的配色；正文、标题、脚注、卡片、图表强调都自动一致。

## 4. 工作流

```powershell
$py = "C:\Python313\python.exe"
$skill = "<本 SKILL.md 所在目录>"           # 例如 C:\Users\31936\.agents\skills\motion-ppt
$cli = "$skill\scripts\motion_ppt.py"

& $py -X utf8 $cli original list
& $py -X utf8 $cli original scaffold "out\deck.json" --theme consulting
# 编辑 deck.json：替换占位内容并删除顶层 "_todo": true
& $py -X utf8 $cli original build "out\deck.json" "out\base.pptx" `
  --report "out\original-report.json"

& $py -X utf8 $cli auto-plan "out\base.pptx" "out\motion.json" --profile business
# 审阅 motion.json
& $py -X utf8 $cli apply "out\base.pptx" "out\motion.json" "out\final.pptx"
& $py -X utf8 $cli validate "out\final.pptx"
```

`scaffold` 给出一个 8 页可编辑示例。AI 也可以直接按下面的 schema 写 `deck.json`，不必从脚手架的示例页开始。

## 5. `deck.json` 结构

```json
{
  "version": 1,
  "theme": "editorial",
  "title": "演示标题（用于页脚）",
  "slides": [
    {"layout": "cover", "kicker": "2027 · REVIEW", "title": "真正的主标题", "subtitle": "一句副标题", "meta": "汇报人 · 部门 · 日期", "motif": "REVIEW"},
    {"layout": "cards", "kicker": "KEY MOVES", "title": "三条核心举措", "cards": [{"number": "01", "title": "举措一", "text": "说明动作与结果"}]}
  ]
}
```

- 顶层必须有 `theme` 和 `slides`；`title` 只用于页脚。
- `original build` 默认拒绝仍含 `_todo: true` 的 spec，避免把占位稿当成品；调试时可用 `--allow-placeholders`。
- 输出默认拒绝覆盖已有文件；使用 `--overwrite` 显式允许。

## 6. 十二种版式

### `cover`

`kicker`（眉题）、`title`、`subtitle`、`meta`、`motif`（右侧短词）。

### `agenda`

`kicker`、`title`、`subtitle?`、`items: [{title, subtitle, number?}]`，1–8 项，两列阅读顺序。

### `section`

`number`、`title`、`subtitle?`，深色章节页。

### `bullets`

`kicker`、`title`、`subtitle?`、`items: [{title, text}]`，1–6 项，适合逐条说明或 5 个以上并列点。

### `cards`

`kicker`、`title`、`subtitle?`、`cards: [{number?, tag?, title, text?}]`，1–6 张；第一张自动作为主色重点卡。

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

每侧最多 5 项；也兼容 `left_title/left_items`。

### `metrics`

`kicker`、`title`、`subtitle?`、`metrics: [{value, label, note?}]` 2–4 个、`takeaway?`。

### `timeline`

`kicker`、`title`、`subtitle?`、`steps: [{label?, period?, title, text?}]`，3–5 步。

### `comparison`

与 `two-column` 相同的数据结构；右侧用主色反白，中间 `VS`，适合前后/方案对比。

### `statement`

`kicker?`、`title`（一句核心判断）、`body?`、`accents?: [{label, text?}]` 1–3 个。适合“一页只讲一句话”。

### `quote`

`kicker?`、`quote`、`attribution?`。深色引用页。

### `closing`

`kicker`、`title`、`subtitle?`、`meta?`、`motif?`。与封面同结构，形成首尾呼应。

## 7. 形状命名与动画协作

原创模式生成可被 `auto-plan` 直接识别的形状：

- 内容对象命名为 `Title`、`Kicker`、`Card 1`、`Metric 1`、`Timeline Step 1`、`Point 1` 等；
- 页脚、规则线、时间轴节点等静态装饰以 `Chrome` 或 `Decoration` 开头；
- `auto-plan` 会跳过 `Chrome` / `Decoration`，按阅读顺序选择内容对象；
- 卡片、指标、双栏面板都是**单个带文字的形状**，所以一个逻辑单元只产生一组动画，不会把标题/正文拆散乱飞。

需要更细的动画控制时，静态稿构建后用 `inspect` 查看实际 `shape_id`，按 [`motion-cookbook.md`](motion-cookbook.md) 手工写 spec。

## 8. 质量检查

自动测试已检查：

- 5 个主题与 12 个版式都能成功生成；
- 所有顶层形状几何位于 16:9 画布内；
- 生成稿可继续 `auto-plan → apply → validate`；
- 页脚与装饰形状不会被自动动画选中。

当前环境无法启动桌面 PowerPoint，所以字体实际回退、复杂中文换行、投影色差仍需在目标 PowerPoint/WPS 中做最终视觉检查。不要用“结构测试通过”替代人工放映。
