# `auto-plan`：从静态稿生成可审阅的动画计划

`auto-plan` 不是黑盒导出，而是先写一份正常的 `motion.json`。AI 或用户可以逐行修改它，再交给 `apply`。它的目标是让“没有手写动画经验”的成稿也有合理的错峰、层级与转场。

## 1. 命令

```powershell
$py = "C:\Python313\python.exe"
$cli = "<本 SKILL.md 所在目录>\scripts\motion_ppt.py"
& $py -X utf8 $cli auto-plan "out\base.pptx" "out\motion.json" --profile commercial
```

常用参数：

- `--profile calm|business|teaching|showcase|commercial|cinematic`，默认 `business`；
- `--transition fade|preserve|morph`，默认 `fade`；`preserve` 不给任何页写转场；`morph` 见 2.2 节；
- `--beats auto|click`，默认 `auto`；`click` 把每一拍改写成一次点击（拍首 `on-click`、`delay_ms: 0`，同拍部件 `with-previous` 相对偏移）；
- `--slides 1,3-5` 只规划指定页；
- `--replace-existing` 替换已有对象动画；默认保留已有动画页，只补转场；
- `--overwrite` 允许覆盖已有输出 spec。

## 2. 六个风格档

| profile | 预算/页 | 错峰 | 文字对象 | 图片/图表 | 最大内容块（主对象） | 适合 |
|---|---:|---:|---|---|---|---|
| `calm` | 4 对象 | 140ms | `entrance_fade` 0.5s | `entrance_fade` | 淡入 | 汇报、答辩、正式阅读稿 |
| `business` | 5 对象 | 120ms | `entrance_fade` 0.55s | `entrance_fly` 0.70s 减速 0.45 | 淡入 | 商务提案、复盘、默认 |
| `teaching` | 6 对象 | 140ms | `entrance_fade` 0.5s | `entrance_fly` 0.65s 减速 0.45 | 淡入 | 教学、分步讲解 |
| `showcase` | 7 对象 | 100ms | `entrance_fade` 0.55s | `entrance_zoom` 0.65s | `entrance_zoom` 0.75s | 发布、创意、自动演出 |
| `commercial` | 8 对象 | 150ms | `entrance_fade` 0.5s | `entrance_fly` 0.75s 减速 0.6 | `entrance_zoom` 0.75s | 商业模板风、快节奏图文 |
| `cinematic` | 5 个拍点（band） | 250ms | 整组 `entrance_fade` 0.8–0.9s 缓出 0.35 | 同左，按 band 整组 | 同左（不缩放） | 高级 keynote、电影感、正式宣讲 |

语义拍（`semantic-*` 规划器与页眉拍）另有一套节拍参数，`stagger_ms` 只管通用规则里的对象：

| profile | 起拍 `lead_ms` | 拍间隔 `beat_ms` |
|---|---:|---:|
| `calm` | 520 | 700 |
| `business` | 500 | 620 |
| `teaching` | 500 | 760 |
| `showcase` | 450 | 520 |
| `commercial` | 450 | 560 |
| `cinematic` | 600 | 820 |

第 n 拍延迟 = `lead_ms + (n − 1) × beat_ms`；**同级拍间隔必须相等**，这是“它们是同一层”的节奏声明。页眉永远第一拍，内容拍起点 = `max(lead_ms, 页眉结束 − 150ms)`。选效果与排拍的完整规则见 [`semantic-motion.md`](semantic-motion.md)。

前五档**按对象类型选入场**（`_entrance_plan`）：

- 标题（阅读顺序第一个对象）`entrance_fade` 约 0.45s；
- 文字/卡片/数据条目 `entrance_fade`，时长取 profile 的 `duration`；
- 图片、图表、表格等可视对象（`pic` / `graphicFrame`）在 `business` / `teaching` / `commercial` 下用 `entrance_fly`：按对象在版式中的位置选方向（偏左→`right` 从左侧向右飞入，偏右→`left`，居中→`up` 从下方升起），减速 0.45–0.6；
- `showcase` / `commercial` 下最大的内容块作为主对象用 `entrance_zoom`（`direction: in`，0.75s，减速 0.5），其余可视对象在 `showcase` 也用 `entrance_zoom`（0.65s）；
- 每行 `with-previous`，延迟 = 阅读序号 × `stagger_ms`；全页同一套直线式节拍，不出现“这页从左飞那页从下飞”的混搭。

**全部是真正的入场效果，播放结束回到版式原位。`auto-plan` 不再输出 `path_*` 作为“落位”**：`path_up/down/left/right` 是保持型运动路径，播完停在偏移后的终点（如 `path_up` = `M 0 0 L 0 -0.25`，永久上移页面高度的 25%），会让静态版式错位。自动计划的旧版本曾用它配淡入“上浮”，这就是排版跑位的根因。路径只用于确实希望对象**停在别处**的手写设计。

输出统一配克制的 `fade` 转场（0.30–0.45s，`cinematic` 0.6s）。

### 2.1 `commercial`：从 500 页动画模板学到的节奏

对《最新500页全动画PPT模板》主样本（606 页、588 页有动画，按活动分支去重后 6,534 个对象动画：入口 4,585 / 路径 1,753 / 强调 196；原始 XML 行 7,622 含 MCE fallback 副本）的统计结论，被固化为 `commercial` 档：

- 行数最多的是“文字 0.5s 淡入 + 视觉 0.75s 减速飞入”，错峰 100–300ms（常见 150/200/300ms），一页 6–8 个对象；
- 样本里的 `path_*` 与淡入成对出现（最高频的 `entrance_fade + path_down` 642 次），但那些页面本身是**版式就按偏移后位置设计**的模板；直接套在普通静态稿上会破坏对齐，所以技能只吸收它的时长、错峰与类型分工，不吸收“路径落位”；
- 强调行（`emphasis_grow_shrink` 等）在样本中只占约 2.5%，集中在环、光晕、状态点等装饰上；不要给每个卡片都叠一行强调。

### 2.2 `--transition morph`：让标题在页面间平滑流动

Morph（平滑）是 PowerPoint 最高级的转场：它不只是切页特效，而是对相邻两页的同一对象做位置、尺寸、颜色的连续插值。`auto-plan --transition morph` 会自动完成配对，无需手写 `morph_pairs`：

1. 每页转场写为 `morph`，时长取 profile 的 `morph_duration`（默认 0.9s）；
2. 扫描相邻页的持久角色——目前是 `Title`（标题）与 `Kicker`（眉题），同名即配对，输出 `morph_pairs`（`key` 为 `title`/`kicker`），`apply` 时把两页对象统一改名为 `!!title` / `!!kicker` 强制 1:1 配对；
3. 配对的目标页对象自动从 `effects` 中移除，避免 Morph 之后又淡入造成闪烁；未配对的正文、卡片仍按 profile 正常编排；
4. 某页缺少对应角色（如 section 页无 `Kicker`、quote 页无 `Title`）时只配对存在的角色，第一页无前序页不配对。

推荐与 `cinematic` 搭配：`--profile cinematic --transition morph`。标题在深浅色页之间平滑位移、变色，内容组慢淡入，整体是 keynote 式的克制语言，而不是多方向飞入。

注意：Morph 只对**相邻**页生效；配对对象必须是同 OOXML 类型（文本框对文本框），这由 `apply` 校验。放映需使用支持 Morph 的 PowerPoint（2019/365 及以上）。

### 2.3 `cinematic`：以 band 为单位

`cinematic` 以横向 band（同一水平带）为单位：

- 同一行的卡片、指标、时间轴步骤整组同时淡入，逻辑单元绝不拆散，因此不会出现“乱飞”；
- 标题区（`Kicker`/`Title`）始终保留；内容统一 `entrance_fade`，时长 0.8–0.9s，`decelerate=0.35` 缓出；
- 当同类内容 band（如纵向 6 个 `Point`）超过拍点预算时，内容整体保持静态、只动标题，避免同类对象半动半静；
- 默认不生成任何路径与缩放，转场统一 `fade` 0.6s。

### 2.4 轮播/转盘跨页：用 Morph，不要用路径与退出硬拼

参考《小平小道 微团课》第 9–14 页的轮播段：连续 6 页共享同一个版式，第 10–13 页用 `morph`（`byObject`，`spd="slow"`，`p14:dur="1500"`），页内没有任何 `path_*` 或 `exit_*` 对象动画：

- 5 个圆点 `!!dot1..!!dot5` 每页沿环形轨道前进一格（例：`!!dot4` 在第 12 页的坐标正是 `!!dot1` 在第 9 页的坐标；`!!dot1` 的 y 从 3.59 一路移到 -1.27）；
- 竖排文字组 `!!text1` 每页整体上移、文本框拉高（y 2.96 → -2.19 → -2.68 → -3.37 → -3.91），Morph 把它插值成“文字向上滚动”；
- 背景图在相邻页间放大换位，年份标签 `矩形 17..21` 跟着圆点走位。

同一个 `!!key` 名字在相邻页之间就是“同一个对象”，位置变化由 Morph 连续补间。做轮播、转盘、时间轴推进时优先复制页 + 改坐标 + 同名，而不是用 `path_*` 与 `exit_*` 逐项编排（配方见 `references/motion-cookbook.md` 配方 J）。`auto-plan` 只自动配对 `Title`/`Kicker`，轮播页仍需手写 `morph_pairs`。

## 3. 对象选择规则

1. 只考虑带文字的对象，或图片/图表/框架对象；
2. 忽略纯数字页码式短文本、`Chrome*` 与 `Decoration*` 形状；
3. 前五档根据文本长度、内容类型与块面积打分，限制每页对象数量；
4. `cinematic` 不按对象打分，而是按横向 band 分组后以拍点预算选择，同 band 整组保留；
5. 选中后按从上到下、从左到右的阅读顺序排序；超过预算时保留信息更完整的标题块、正文块、图片和图表。

这不是语义理解模型：它不知道“哪张图最重要”。因此生成后要检查主对象、顺序和数量。

## 3.1 语义化版式：先于通用规则

原创模式的对象带语义命名，`auto-plan` 会先用**语义规划器**编排它们，再把剩下的对象交给通用规则（摘要里的 `mode` 会标成 `semantic-*`）。语义规划器用到的形状不会再被通用规则选中，所以不会出现“轴线被淡入、节点被飞入”的混搭。规划顺序：`timeline` → `hero-image` → `gallery` → `image-split` → `two-column`/`comparison` → `agenda`/`bullets`/`cards`/`metrics` → `theme-gallery`，命中即停。

模板路线与用户自带 `.pptx` 没有这些语义命名，只有页眉拍 + 通用规则；要语义拍就按 [`semantic-motion.md`](semantic-motion.md) 手写 `effects`。

### 页眉拍（每页都有）

`Section Number` / `Decoration Section Divider` / `Kicker` / `Title` / `Subtitle` / `Meta` 全部 `with-previous` 在 0–260ms 内先落定，`Decoration Section Divider` 用 `entrance_wipe` `direction: up`（竖线从顶部往下画）。标题晚于内容的页读起来是“拼出来的”，不是“讲出来的”，所以页眉永远第一拍；内容拍的 `lead_ms` 取 `max(profile.lead_ms, 页眉结束 − 150ms)`。

### 时间轴（`semantic-timeline`）

目标：**轴线从左向右生长，节点、圆点、步骤跟着线条一个一个落位。**

| 对象 | 效果 | 延迟 | 时长 |
|---|---|---|---|
| `Decoration Timeline Axis` | `entrance_wipe`，`effect_options.direction = "left"` | 450ms | `max(0.9, 0.45 × (节点数 − 1))` 秒 |
| `Decoration Timeline Node N` | `entrance_zoom`（`direction: in`，减速 0.4） | 450ms + N × 间隔 | 0.45s |
| `Decoration Timeline Dot N` | `entrance_fade` | 与同序号节点相同 | 0.3s |
| `Timeline Step N` | `entrance_rise_up`（减速 0.35） | 节点延迟 + 130ms | 0.65s |

间隔 = 轴线时长 ÷（节点数 − 1），所以 5 个节点时正好是 450 / 900 / 1350 / 1800 / 2250ms，轴线在 2250ms 画完。全部 `with-previous`，整页只有一条时间线，不需要 `after-previous` 串行。

`direction: "left"` 是**从左向右生长**：已用 PowerPoint COM 导出视频逐帧实测（`presetSubtype=8` / `filter="wipe(left)"` 时左边缘不动、右边缘向外延伸；`direction: "right"` 相反）。改方向时不要凭直觉猜，直接看导出视频。

### 整幅配图（`semantic-hero`）

`Media Hero` 用 `entrance_fade` 0.8s，`Media Hero Overlay` 同拍淡入，`Media Caption` 200ms 后淡入。**不要给整幅图用 `entrance_zoom`**：图片会从中心放大，前 1 秒页面几乎是空的（v1.6 展示稿实测后改掉了）。缩放只适合图库里的中等尺寸图片。

### 图库（`semantic-gallery`）

`Media N` 依次 `entrance_zoom` 0.65s（起始 300ms、间隔 150ms），`Media Caption N` 晚 120ms 淡入。

### 图文并排（`semantic-image`）

`Media Split` 按所在半区 `entrance_fly`（图在右半边用 `right`，在左半边用 `left`），0.75s、减速 0.5；`Media Caption` 450ms 淡入。

> `direction` 命名的是**来源边**：右半边的图写 `right` = 从右边缘外进来。旧文档写的“右图用 `left`”是把来源边当成了运动方向，已按 PowerPoint 导出视频实测改正。通用规则里 `_fly_direction_for` 给出 `left` / `right` / `down`（居中对象从下方升起）。

`Point N` ≥ 2 个时，图片说明语境、条目再一拍一个：`Decoration Point Rule N` 用 `entrance_wipe` `left` 领拍，正文 `entrance_rise_up` 晚 60ms，起点 `lead_ms + 200`，间隔 `beat_ms`。

### 并列条目（`semantic-parallel`）

`Agenda Item N` / `Point N` / `Card N` / `Metric N` ≥ 2 个时命中（按此顺序，先匹配先算）：**一拍一个条目**，同级的效果、时长、间隔完全相同；`Decoration * Rule N` 在同一拍内用 `entrance_wipe` `left` 领拍，正文晚 60ms。条目用 `entrance_rise_up` 0.55s（减速 0.35），`Metric N` 用 `entrance_zoom` 0.55s——数字要“落”下来，列表要“升”上来。

`Takeaway` 与 `Decoration Takeaway Rule` 永远单独最后一拍（`lead + 条目数 × beat`），结论不与它所依据的证据同拍。

### 两栏与对比（`semantic-columns` / `semantic-comparison`）

存在 `Column 1` 与 `Column 2` 时命中。左栏 `entrance_wipe` `direction: left`（从左边展开），右栏 `direction: right`（从右边展开），各带自己的 `Decoration Column Rule N`；有 `Decoration Comparison Divider` 或 `Decoration VS Label` 时是 `semantic-comparison`，第三拍补上分隔线 `wipe` `up` → `VS` `entrance_zoom`。

对比是一句三拍的话：A、B、versus。两栏同时淡入什么都没说；VS 先出等于结论先于证据。

### 主题样张（`semantic-theme-gallery`）

`Theme N *` 形状 ≥ 2 组时命中：每套主题的所有部件同拍 `entrance_rise_up` 0.55s，组与组之间间隔 `beat_ms`。一套主题是一个意思单元，绝不拆成多拍。

手工调整时只改 `delay_ms` / `duration`，不要删掉轴线那一行——没有轴线生长，节点就变成“凭空出现”。

## 4. 已有动画与媒体页

- 默认遇到已有 `p:timing` 的页面不覆盖对象动画；只在必要时添加转场；
- `--replace-existing` 才会重写这些页的对象动画；
- 含 audio/video/cmd timing 的页面一律跳过，并写入 `skipped_media_slides`；不要用自动计划破坏媒体。

## 5. 审阅清单

打开生成的 `motion.json`，逐页检查：

1. 目标是不是逻辑单元：标题、卡片整体、主视觉，而不是句子碎片；
2. 主对象是否唯一；主对象只有 `showcase`/`commercial` 用缩放，其余是淡入；
3. 是否有任何 `path_*` 行被当成“落位”生成了（`auto-plan` 应为 0 行）；需要路径请手写并确认对象应停在终点；
4. 延迟是否 3–4 个拍点以内，而不是几十行连续飞入；
5. 需要讲解停顿的地方是否应改为 `on-click` 或 `trigger_shape`；
6. 自动翻页的页面时间是否覆盖全部动画；
7. 同一对象是否被同时安排了入场与第二轮强调（动画窗格会出现同名重复行，看起来像“退出”）——除非确实要呼吸节奏，否则不要叠行；
8. 重要数据/关键词是否需要单独强调或交互触发，且强调只落在装饰/焦点对象上；
9. 这一页拆成了几拍？是否 2–5 拍、每拍都能说成一句完整的话；
10. 并列对象的效果、时长、间隔是否完全一致（不一致就等于层级乱了）；
11. 页眉是否最先落定、结论（`Takeaway` / `VS` / 关键数字）是否单独最后一拍；
12. 方向词是否按**来源边**写（`left` = 从左边缘外进来，不是“向左运动”）。

完整的意图 → 效果决策表与 10 条反模式见 [`semantic-motion.md`](semantic-motion.md)。

审阅完再跑一次 `lint`（`& $py -X utf8 $cli lint "out\base.pptx" "out\motion.json"`）；`auto-plan` 的摘要里已经带着同一套检查的 `lint.warn_count`。

修改后运行：

```powershell
& $py -X utf8 $cli apply "out\base.pptx" "out\motion.json" "out\final.pptx" --report "out\motion-report.json"
& $py -X utf8 $cli validate "out\final.pptx"
```

自动计划保证结构和预设合法；拍点是否符合讲述节奏、首帧是否闪烁、Morph 是否顺滑，仍需目标 PowerPoint 放映验收。
