# 动效配方与编排手册

下面的配方来自主样本的参数统计与专项样本的结构，不是把模板逐页复制。默认目标是**清楚、可读、能被演讲者控制**；炫技强度高的模板只在明确需要“自动演出”时使用。

## 1. 先决定运动职责

给每个逻辑单元只分配一个主要职责：

| 页面任务 | 首选 | 避免 |
|---|---|---|
| 新信息进入阅读顺序 | `entrance_fade`、`entrance_fly`、`entrance_wipe` | 每个要点换一种夸张入口 |
| 页面出现的视觉焦点 | `entrance_zoom`，或 fade + 短 path | 同时飞、转、闪、弹 |
| 数字/卡片被强调 | `emphasis_grow_shrink`、`emphasis_change_fill_color` | 强调还没出现的目标 |
| 展示方向/流程/时间 | `path_*`、`after-previous` | 同一时刻所有路径抢跑 |
| 讲解者控制揭示 | `on-click` 或 `trigger_shape` | 在需要讲解停顿的地方全自动播完 |
| 两页讲同一对象的连续变化 | Morph + `morph_pairs` | 用多个路径硬拼精确位移 |
| 固定前景上的呼吸/旋转氛围 | `auto_reverse` + 少量重复 | 给正文持续抖动 |

“动画单元”应该是意义单元：标题 + 副标题作为一组；三张并列卡片可同拍；四步流程按步骤先后；一个图表先整体入场再强调序列，而不是拆成几十个碎片乱飞。

## 2. 从主样本提炼的默认时间尺度

| 类型 | 时长 | 延迟/错峰 | 缓动 |
|---|---|---|---|
| 小元素、标签、装饰线 | 0.25–0.45s | 80–200ms | 以减速为主 |
| 普通标题/卡片/正文组 | 0.45–0.75s | 120–300ms | `decelerate: 0.3–0.5` 或默认 |
| 主视觉/大图/核心数字 | 0.8–1.5s | 可同时 + 350–600ms 后再进下一层 | 首尾都柔：`accelerate: 0.2, decelerate: 0.3` |
| 电影式主视觉组合 | 1.2–2.0s | 与淡入同起点，后续内容晚 250ms | 路径/缩放共用缓动 |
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

## 4. 配方 B：淡入 + 短位移，像“落位”

这是 500 页样本最高频的复合节奏。

```json
{
  "slide": 5,
  "duration": 0.6,
  "trigger": "with-previous",
  "effects": [
    {
      "shape": "Headline",
      "effect": "entrance_fade",
      "delay_ms": 0,
      "duration": 0.5
    },
    {
      "shape": "Headline",
      "effect": "path_down",
      "delay_ms": 0,
      "duration": 1.25,
      "decelerate": 0.5,
      "effect_options": {"relative": true}
    },
    {
      "shape": "Body",
      "effect": "entrance_fade",
      "delay_ms": 250,
      "duration": 0.5
    },
    {
      "shape": "Body",
      "effect": "path_down",
      "delay_ms": 250,
      "duration": 1.25,
      "decelerate": 0.5,
      "effect_options": {"relative": true}
    }
  ]
}
```

要点：同一个目标的两行必须**同延迟启动**，视觉才像一个动作。若第二行延迟 250ms，会先出现再跳一下。`path_up/down/left/right` 的内置路径长度较克制，适合落位；精确位置变化优先 Morph。

## 5. 配方 C：主视觉聚焦（约 2 秒）

来自 500 页第 115 页的结构抽象：淡入 + 路径 + 缩放共用一个镜头节奏。

```json
{
  "slide": 7,
  "duration": 0.8,
  "trigger": "with-previous",
  "effects": [
    {
      "shape": "Hero",
      "effect": "entrance_fade",
      "delay_ms": 0,
      "duration": 0.75,
      "accelerate": 0.5,
      "decelerate": 0.5
    },
    {
      "shape": "Hero",
      "effect": "path_up",
      "delay_ms": 0,
      "duration": 2.0,
      "accelerate": 0.5,
      "decelerate": 0.5,
      "effect_options": {"relative": true}
    },
    {
      "shape": "Hero",
      "effect": "emphasis_grow_shrink",
      "delay_ms": 0,
      "duration": 2.0,
      "accelerate": 0.5,
      "decelerate": 0.5,
      "effect_options": {"size": 108}
    },
    {"shape": "Detail", "effect": "entrance_fade", "delay_ms": 350, "duration": 0.6}
  ]
}
```

注意：`path_up` 在本 API 中表示对象沿“向上”的路径行进；内置位移方向在不同版本里容易和“从某边进入”的语言混淆。若要精确控制从 45.9% 缩到 100% 或自定义路径，直接使用 PowerPoint 验证过的预设/选项，不要凭空手写路径坐标。也不要在同一个 hero 上再加 Fly + Spin + Bounce。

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
    {"shape": "Axis", "effect": "entrance_wipe", "effect_options": {"direction": "right"}, "trigger": "with-previous", "duration": 0.8},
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

## 11. 配方 I：轮播/状态机

SS32 用 60 个效果做“逐个放大展示”：每个状态大致经历 `path_*` 进入、`emph` 放大强调、`exit_*` 退出。可迁移原则：

1. 同一时刻只让一个或一组卡片是主角；
2. 用固定节拍重复同样的三拍，而不是每张卡不同；
3. 如果要“精确绕圈、无缝换位”，优先 Morph 两页状态，不靠手写曲线路径；
4. 需要观众控制时就改成 `trigger_shape`，不要自动循环到演讲者跟不上。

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
- 同一对象跨页延续：`morph` 0.7–1.0s；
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
- 是否在 PowerPoint 动画窗格中确认行顺序与分组？

最后一关始终是目标 PowerPoint 版本中的实际放映；“XML 通过”只能证明结构与意图一致。
