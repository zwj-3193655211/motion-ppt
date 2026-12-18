# 动效配方与编排手册

下面的配方来自主样本的参数统计与专项样本的结构，不是把模板逐页复制。默认目标是**清楚、可读、能被演讲者控制**；炫技强度高的模板只在明确需要“自动演出”时使用。

先记住两条硬约束，它们来自 `小平小道 微团课` 与 500 页模板的实测对比：

- **落位只用真正的入场效果**：`entrance_fade / fly / zoom / wipe / rise_up` 播完都回到版式原位；`path_*` 是保持型运动路径，播完停在偏移后的终点（`path_up` 即永久上移 25% 页高），拿它配淡入当“上浮落位”会让静态排版错位。
- **轮播优先 Morph 跨页**：把状态复制成相邻页、同名 `!!key`、改坐标，用 1.2–1.5s 的 Morph 连续补间；不要用 `path_*` + `exit_*` 逐项硬拼（见配方 J）。

## 1. 先决定运动职责

给每个逻辑单元只分配一个主要职责：

| 页面任务 | 首选 | 避免 |
|---|---|---|
| 新信息进入阅读顺序 | `entrance_fade`、`entrance_fly`、`entrance_wipe` | 每个要点换一种夸张入口 |
| 页面出现的视觉焦点 | `entrance_zoom`（0.75s 减速），或纯淡入 | 同时飞、转、闪、弹 |
| 视觉对象与文字的分工 | 文字 fade 0.45–0.55s，图片/图表 fly 0.65–0.75s 减速 | 文字也跟着飞、或全页只有一种淡入 |
| 数字/卡片被强调 | `emphasis_grow_shrink`、`emphasis_change_fill_color` | 强调还没出现的目标；给刚入场的对象再叠一行强调 |
| 展示方向/流程/时间 | `after-previous` 接续 + `entrance_wipe/zoom` | 同一时刻所有路径抢跑 |
| 讲解者控制揭示 | `on-click` 或 `trigger_shape` | 在需要讲解停顿的地方全自动播完 |
| 轮播/转盘/状态推进 | 相邻页复制 + 同名 `!!key` + Morph（配方 J） | 用多个路径与退出拼出“轮播” |
| 固定前景上的呼吸/旋转氛围 | 只放在环、光晕、状态点等装饰上，`auto_reverse` + 少量重复 | 给正文或卡片持续抖动、拉长缩放 |

“动画单元”应该是意义单元：标题 + 副标题作为一组；三张并列卡片可同拍；四步流程按步骤先后；一个图表先整体入场再强调序列，而不是拆成几十个碎片乱飞。

## 2. 从主样本提炼的默认时间尺度

| 类型 | 时长 | 延迟/错峰 | 缓动 |
|---|---|---|---|
| 小元素、标签、装饰线 | 0.25–0.45s | 80–200ms | 以减速为主 |
| 普通标题/卡片/正文组 | 0.45–0.75s | 120–300ms | `decelerate: 0.3–0.5` 或默认 |
| 主视觉/大图/核心数字 | 0.8–1.5s | 可同时 + 350–600ms 后再进下一层 | 首尾都柔：`accelerate: 0.2, decelerate: 0.3` |
| 文字淡入 / 视觉飞入（500 页模板） | 0.5s / 0.75s | 150–300ms 错峰，一页 6–8 个对象 | 视觉 `decelerate: 0.5–0.6` |
| 轮播/转盘跨页（Morph） | 1.2–1.5s（样本 `p14:dur="1500"`） | 0（转场自带节拍） | Morph 线性插值，靠时长与目标坐标控制 |
| 电影式主视觉组合 | 1.2–2.0s | 与淡入同起点，后续内容晚 250ms | 缓动见下 |
| 呼吸脉冲 | 0.5–0.9s，2–3 次 | 按节拍错开 200–600ms | `auto_reverse: true` |
| 自动页面总时长 | 多数 1.5–4s | 给阅读留白 | 40 个以上效果的页面才考虑 6–10s+ |

主样本的延迟常见值：0、50、100、150、200、250、300、400、500、750、1000、1250、1500ms。不要机械地以 50ms 递增贯穿整页；通常只需三到四个清晰拍点。

## 3. 配方 A：克制的标题—内容—结论

适用于报告、答辩、复盘等普通内容页。

```json
{
  "slide": 3,
  "duration": 0.55,
  "trigger": "with-previous",
  "effects": [
    {"shape": "Title", "effect": "entrance_fade", "delay_ms": 0, "duration": 0.45},
    {"shape": "Subtitle", "effect": "entrance_fade", "delay_ms": 120, "duration": 0.45},
    {"shape": "Content", "effect": "entrance_fade", "delay_ms": 260, "duration": 0.65, "decelerate": 0.4},
    {"shape": "Card 1", "effect": "entrance_fade", "delay_ms": 330, "duration": 0.55},
    {"shape": "Card 2", "effect": "entrance_fade", "delay_ms": 430, "duration": 0.55},
    {"shape": "Card 3", "effect": "entrance_fade", "delay_ms": 530, "duration": 0.55}
  ]
}
```

要点：全页同一 beat，靠 `delay_ms` 错峰；同组卡片等步长；不把所有东西用不同方向飞进来。

## 4. 配方 B：文字淡入 + 视觉飞入（500 页模板的节奏，去掉路径落位）

对 500 页模板的统计（按活动分支去重）：606 页里 588 页有动画，6,534 个对象动画（入口 4,585 / 路径 1,753 / 强调 196；原始 XML 行 7,622 含 MCE fallback 副本）中，最高频的是“文字 `entrance_fade` 0.5s + 视觉 0.75s 减速运动”，错峰 150–300ms，一页 6–8 个对象。原模板把 `entrance_fade` 与 `path_up` 成对使用（最高频的 `entrance_fade + path_down` 642 次、`entrance_fade + path_up` 457 次），但那些页面的静态排版本来就是按偏移后的位置设计的；同一对放到普通成稿上，`path_up` 播完停在 25% 页高的上方，排版就乱了。

因此技能吸收它的**时长、类型分工与错峰**，不吸收“路径落位”——文字用淡入，图片/图表/表格用 `entrance_fly` 按所在侧飞入，播完精确回到版式原位：

```json
{
  "slide": 5,
  "duration": 0.6,
  "trigger": "with-previous",
  "effects": [
    {"shape": "Headline", "effect": "entrance_fade", "delay_ms": 0, "duration": 0.5},
    {"shape": "Body", "effect": "entrance_fade", "delay_ms": 150, "duration": 0.5},
    {
      "shape": "Chart",
      "effect": "entrance_fly",
      "effect_options": {"direction": "up"},
      "delay_ms": 300,
      "duration": 0.75,
      "decelerate": 0.6
    },
    {
      "shape": "Key Stat",
      "effect": "entrance_zoom",
      "effect_options": {"direction": "in"},
      "delay_ms": 450,
      "duration": 0.75,
      "decelerate": 0.5
    }
  ]
}
```

要点：同一行节拍内只错峰一次；`entrance_fly` 的 `direction` 是“运动朝哪边走”（居中视觉用 `up` 从下方升起，左侧对象用 `right`，右侧对象用 `left`）；只有最大的内容块才用 `entrance_zoom`。确实需要对象**最终停在别处**时才手写 `path_*`，并确认终点位置就是设计意图。

## 5. 配方 C：主视觉聚焦（约 1.2–1.5 秒）

500 页第 115 页用“淡入 + 2.0s 路径上行 + 同拍缩放强调”做持续 2 秒的镜头感；那是模板页面的展示动作。普通讲解页用**一个** `entrance_zoom` 聚焦主视觉即可，细节晚 350ms 淡入：

```json
{
  "slide": 7,
  "duration": 0.8,
  "trigger": "with-previous",
  "effects": [
    {
      "shape": "Hero",
      "effect": "entrance_zoom",
      "effect_options": {"direction": "in"},
      "delay_ms": 0,
      "duration": 0.75,
      "decelerate": 0.5
    },
    {"shape": "Detail", "effect": "entrance_fade", "delay_ms": 350, "duration": 0.6}
  ]
}
```

注意：

- 不要在同一主对象后追加 `emphasis_grow_shrink` 做“呼吸”：它会在动画窗格里留下同名第二行，看起来像又给对象加了退出/重复动画，节奏也变成两拍抢拍。确实需要呼吸氛围时，把强调放在独立的装饰环/光晕/状态点上（配方 G），不要放在正文或内容卡片上；
- 需要自定义缩放或路径时，先在 PowerPoint 里验证预设选项，不要凭空手写路径坐标；路径不是落位工具；
- 也不要在同一个 hero 上再叠 Fly + Spin + Bounce。

## 6. 配方 D：方向性入场与对称夹入

```json
{
  "slide": 9,
  "effects": [
    {
      "shape": "Image Left",
      "effect": "entrance_fly",
      "effect_options": {"direction": "left"},
      "delay_ms": 300,
      "duration": 0.75,
      "decelerate": 0.4
    },
    {
      "shape": "Image Right",
      "effect": "entrance_fly",
      "effect_options": {"direction": "right"},
      "delay_ms": 300,
      "duration": 0.75,
      "decelerate": 0.4
    },
    {
      "shape": "Center Stat",
      "effect": "entrance_zoom",
      "effect_options": {"direction": "in"},
      "delay_ms": 550,
      "duration": 0.55
    }
  ]
}
```

`direction` 的方向语义是“运动朝哪边走”：`right` 即从左侧进入并向右侧移动。先运行 `effects --describe entrance_fly` 看当前版本的选项枚举。

## 7. 配方 E：自动时间轴（with 与 after 混用）

适用于发展历程、流程步骤、产品路线图。

```json
{
  "slide": 12,
  "effects": [
    {"shape": "Axis", "effect": "entrance_wipe", "effect_options": {"direction": "left"}, "trigger": "with-previous", "duration": 0.8},
    {"shape": "Milestone 1", "effect": "entrance_zoom", "trigger": "after-previous", "delay_ms": 100, "duration": 0.45},
    {"shape": "Label 1", "effect": "entrance_fade", "trigger": "with-previous", "delay_ms": 100, "duration": 0.4},
    {"shape": "Milestone 2", "effect": "entrance_zoom", "trigger": "after-previous", "delay_ms": 150, "duration": 0.45},
    {"shape": "Label 2", "effect": "entrance_fade", "trigger": "with-previous", "delay_ms": 150, "duration": 0.4},
    {"shape": "Milestone 3", "effect": "entrance_zoom", "trigger": "after-previous", "delay_ms": 150, "duration": 0.45},
    {"shape": "Label 3", "effect": "entrance_fade", "trigger": "with-previous", "delay_ms": 150, "duration": 0.4}
  ]
}
```

读法：

- 时间轴先 `with-previous` 画出；
- 第一个节点 `after-previous` 等轴画完，再延迟 100ms；
- 标签用 `with-previous` 与该节点同拍；
- 下一个节点再等上一拍完全结束，再延迟 150ms。

SS29 的 804 个 `afterEffect` 与 611 个 `withEffect` 正是这种“接续 + 同步强调”的混合。`with-previous` 的 delay 从该 beat 起点算，不是从上一行结束算。

**方向别猜**：`entrance_wipe` 的 `direction: "left"` 是**从左向右生长**（`presetSubtype=8` / `filter="wipe(left)"`），`direction: "right"` 才是从右向左。v1.6 用 PowerPoint COM 导出视频逐帧实测过：左边缘不动、右边缘向外延伸。写反了整条时间轴就会倒着长。

**原创模式不用手写这一段**：`timeline` 版式的轴线、节点、圆点、步骤由 `auto-plan` 的语义规划器按“轴线 450ms 起、节点等间隔、步骤晚 130ms”自动生成（见 [`auto-motion-profiles.md`](auto-motion-profiles.md) 3.1 节），摘要里会标 `semantic-timeline`。上面的手写版本用于模板稿或需要 `after-previous` 串行节奏的页面。

## 8. 配方 F：点击对象触发

当讲解者需要先解释按钮/卡片，再点它揭示答案：

```json
{
  "slide": 15,
  "effects": [
    {
      "shape": "Answer",
      "trigger_shape": "Question Card",
      "trigger": "on-click",
      "effect": "entrance_zoom",
      "effect_options": {"direction": "in"},
      "delay_ms": 0,
      "duration": 0.45
    },
    {
      "shape": "Hint",
      "trigger_shape": "Question Card",
      "trigger": "on-click",
      "effect": "entrance_fade",
      "delay_ms": 150,
      "duration": 0.4
    }
  ]
}
```

`trigger_shape` 才决定由谁触发。两行都指向同一个 `Question Card`，并用不同 `delay_ms` 形成错峰；写入器会为每个带 `trigger_shape_id` 的动画行建立 `interactiveSeq`，两次点击事件都由同一按钮触发。注意把按钮和答案设为不同形状；带 `trigger_shape` 的行必须用 `trigger: "on-click"`，不能用 `with-previous` 或 `after-previous`。

普通点击式讲解（不指定按钮）则写 `"trigger": "on-click"`，每行成为主序列的一步。

## 9. 配方 G：呼吸/持续氛围

```json
{
  "slide": 18,
  "effects": [
    {
      "shape": "Focus Ring",
      "effect": "emphasis_grow_shrink",
      "effect_options": {"size": 106},
      "delay_ms": 450,
      "duration": 0.8,
      "repeat_count": 3,
      "auto_reverse": true
    },
    {
      "shape": "Secondary Glow",
      "effect": "emphasis_grow_shrink",
      "effect_options": {"size": 104},
      "delay_ms": 650,
      "duration": 0.8,
      "repeat_count": 3,
      "auto_reverse": true
    }
  ]
}
```

主样本有 4 行动画使用 `autoRev`；适合环、光晕、状态点或静音背景物。正文持续缩放会降低可读性。自动循环会影响页面退出时间；需要定时翻页时，把动画总时长计入 `transition.advance_after`。

## 10. 配方 H：Morph 卡片到详情

先在 PowerPoint/模板中准备两张相邻页：

- 第 1 页卡片尺寸小、在网格中；
- 第 2 页同类型对象放大、移位成详情主视觉；
- 两页其余内容保持合理稳定，避免所有元素同时乱飞。

```json
{
  "slide": 22,
  "transition": {
    "effect": "morph",
    "duration": 0.8,
    "effect_options": {"morph_by": "object"}
  },
  "morph_pairs": [
    {
      "key": "hero-card",
      "from_shape": "Card 01",
      "to_shape": "Detail Hero"
    }
  ]
}
```

结果：两页对应对象都命名为 `!!hero-card`，目标页为 Morph by Object。若两页上还有其它共享 `!!` 名字但没有声明，PowerPoint 会按名称强制匹配，容易产生意外；技能的文档建议每个共享 `!!key` 都声明。

连续动作用三页链：准备 → 执行 → 停顿/收回；只有两页能表达的动作不要硬拆成很多对象动画。

Morph 限制：

- 仅 PowerPoint 2019 / Microsoft 365 有主效果；旧版本会看到 MCE 的 fade Fallback；
- 形状↔图片、裸形状↔多子项组合通常只是交叉淡化，不会插值几何；
- WPS、Keynote、网页端对 Morph 与 timing 的兼容性不一致，交付前要指定目标播放器。

## 11. 配方 I：逐个放大展示（无法用 Morph 时的退路）

SS32 用 60 个效果做“逐个放大展示”：每个状态大致经历路径进入、放大强调、退出让位。这套写法只在**单页内**成立（对象本就停在路径终点或被隐藏），可迁移原则：

1. 同一时刻只让一个或一组卡片是主角；
2. 用固定节拍重复同样的三拍，而不是每张卡不同；
3. 能跨页时优先用下面的配方 J：相邻页复制 + 同名 `!!key` + Morph，不靠手写曲线路径；
4. 需要观众控制时就改成 `trigger_shape`，不要自动循环到演讲者跟不上。

## 11.5 配方 J：Morph 轮播/转盘（来自《小平小道 微团课》第 9–14 页）

样本是一份 22 页微团课，转场统计为 fade 4、morph 12、reveal 1、wipe 4。其中第 9–14 页连续 6 页共享同一版式，组成一套“圆点轨道 + 文字上滚 + 年份标签跟随”的轮播：

- 第 10–13 页的转场是 `p159:morph option="byObject"`，`spd="slow"` 且 `p14:dur="1500"`（1.5s）；首尾第 9、14 页是 `spd="med"` 的 Morph；
- 这 6 页**没有任何 `path_*` 或 `exit_*` 对象动画**，所有连续运动都来自相邻页同名对象的位置/尺寸差；
- 圆点 `!!dot1..!!dot5` 每页沿环形轨道前进一格：第 12 页的 `!!dot4`（x 4.61, y 3.59）正好是第 9 页 `!!dot1` 的位置；`!!dot1` 的 y 依次为 3.59 → 1.71 → -0.59 → -0.98 → -1.27；
- 竖排文字组 `!!text1` 每页整体上移并拉高（y 2.96 → -2.19 → -2.68 → -3.37 → -3.91；高 6.50 → 11.89 → 12.67），Morph 把它读成“文字向上滚动”；
- 年份标签 `矩形 17..21` 不强制改 `!!`，同名一样会被 Morph 按位置连续补间，跟着圆点走位；背景图在两页间放大换位。

怎么在技能里复刻：

1. **先做静态状态页**：把状态 1 的版面做成第 N 页，复制成 N+1、N+2…，每页只改圆点/文字组/标签的坐标与尺寸（用 PowerPoint 的“复制幻灯片”或自己复制页）；
2. **每个跨页延续的对象都写一对 `morph_pairs`**，放在后一页的 spec 里：

```json
{
  "slide": 3,
  "transition": {
    "effect": "morph",
    "duration": 1.5,
    "effect_options": {"morph_by": "object"}
  },
  "morph_pairs": [
    {"key": "dot1", "from_shape": "!!dot1", "to_shape": "Dot 1"},
    {"key": "roll-text", "from_shape": "!!roll-text", "to_shape": "Text Column"}
  ]
}
```

   注意链式规则：第 2 页的 `morph_pairs` 已把第 1、2 页的圆点改名成 `!!dot1`；写第 3 页的配对时，上一页（第 2 页）的 `from_shape` 要用改名后的 `!!dot1`，或用 `from_shape_id`。新出现的对象用原始名字即可。

3. **不要给这些对象再加入场/路径/退出**：`effects` 对这些页可以整体省略，`Morph` 本身就是动画；只有新出现的内容才 `entrance_fade`；
4. 时长 1.2–1.5s；每页的位移距离控制在一屏内，让相邻两拍有“顺过去”的连续感，而不是瞬移；
5. 限制：只对相邻页生效；配对对象须同 OOXML 类型；照片换图时名称不同只会交叉淡化，不会几何变形；需要 PowerPoint 2019/365。

## 12. 退出与交接

当旧结论要让位给新结论：

```json
{
  "shape": "Old Chart",
  "effect": "exit_fade",
  "delay_ms": 600,
  "duration": 0.35,
  "after_effect": "hide"
}
```

- 退出前先让新信息出现或即将出现，避免页面空窗；
- 同一时刻的退场不要超过 1–2 个大对象；
- `after_effect: "hide"` 让退出后真正隐藏；`dim` 配颜色可用于强调当前项；
- 退出效果不会自动删除形状，只是运行时行为。

## 13. 页面转场

- 普通同节续页：`fade` 0.4–0.6s；
- 线性步骤/章节推进：`push` 或 `wipe`；
- 同一对象跨页延续：`morph` 0.7–1.0s；轮播/转盘整段：`morph` 1.2–1.5s（配方 J 样本 1500ms）；
- 明显分段：`split` / `reveal` / `cut`；
- 需要定时自动翻页：`advance_mode: "after"` 或 `"both"`，并设 `advance_after`；
- 自动演出页总时长 = 最后一个 beat 结束时间 + 阅读停留，且要加上循环动画的完整时长。

转场语汇很大，但日常演示多数页用 fade/none，只在关系变化时用方向或 Morph。

## 14. 编排检查清单

- 标题、主视觉、正文、结论的阅读顺序是否清楚？
- 同一目标的复合效果是否同拍开始、同拍结束或有意接续？
- 一组同层级对象是否保持相同时长、步长、缓动？
- 是否每页都在重复同一套入场？不同页面职责应有变化。
- 自动演出是否超过页面阅读节奏？是否需要关键步骤改点击？
- 循环动画是否计入页面停留时间？
- 是否有对象动画指向不存在的 id、同名目标或未验证组合？
- 是否有把 `path_*` 当成入场“落位”（播完停在偏移终点）？跨页轮播是否用相邻页复制 + 同名 `!!key` + Morph，而不是路径与退出硬拼？
- 是否给刚入场的对象又叠了一行 `emphasis_grow_shrink` 等强调（动画窗格出现同名重复行，看起来像退出动画）？
- 是否有把“整段页面轮播”写成单页内几十行动画导致节奏失控？
- 是否在 PowerPoint 动画窗格中确认行顺序与分组？

最后一关始终是目标 PowerPoint 版本中的实际放映；“XML 通过”只能证明结构与意图一致。
