# 语义动效：先决定“这页在说什么”，再选效果

这份文档是 `motion-ppt` 编排动画时的**第一原则**。无论用 `auto-plan` 还是手写 `motion.json`，都按这里的顺序思考：

> 这一页要观众理解什么 → 这句话拆成几个意思单元（一拍一个） → 每个单元用最能表达它的效果 → 同级对象统一效果、时长、间隔 → 结论最后。

如果一个效果换成别的效果，这页的意思不会变，那它就是装饰性动画。装饰性动画要删掉。

## 1. 六条硬规则

1. **一拍 = 一个意思单元。** 一拍播完，观众应该能说出一句完整的话。做不到就说明这一拍拆错了。
2. **一页 2–5 拍。** 超过 5 个意思单元，不是排版问题就是分页问题：拆页，或把后半段改成点击触发。
3. **同级同拍。** 并列的条目、卡片、指标用**同一个效果、同一个时长、完全相等的间隔**。节奏本身就是“它们同级”的声明；间隔忽长忽短，层级就乱了。
4. **一拍之内不拆件。** 一个条目的规则线、序号、正文必须落在同一拍（部件之间最多 60–120ms 微差）。把一个卡片拆成两拍，意思就变成“它是两个东西”。
5. **页眉第一拍，结论最后一拍。** `Section Number` / `Decoration Section Divider` / `Kicker` / `Title` / `Subtitle` / `Meta` 永远先落定；`Takeaway`、`VS`、关键数字永远最后，且**不与它所依据的证据同拍**。
6. **方向有含义，且方向名是“来源边”。** 见第 6 节的实测结论：想从左边进来就写 `left`，不要凭直觉猜。

## 2. 意图 → 效果决策表

先判断这一拍属于哪一类，再查表。不要先挑效果再找理由。

| 想表达的意思 | 用什么 | 为什么 | 不要这样 |
|---|---|---|---|
| **并列**（条目、卡片、指标） | 同一效果 + 同一时长 + 等间隔，一拍一个；规则线 `entrance_wipe` 领拍，文字晚 60ms | 等间隔的重复节奏 = 同级 | 同页混用 fly / fade / zoom；间隔 400/700/500 随手改 |
| **先后 / 流程**（时间轴、步骤） | 轴线 `entrance_wipe`（`direction: left`，从左向右生长）→ 节点 `entrance_zoom` → 圆点 `entrance_fade` → 步骤 `entrance_rise_up` | 线条生长给出时间方向，节点跟着线走 | 轴线淡入、节点乱序飞入、节点先于轴线 |
| **对比**（A/B 两栏） | 左栏 `entrance_wipe` `direction: left` → 右栏 `entrance_wipe` `direction: right` → 分隔线 `wipe` `up` → `VS` `entrance_zoom` | 两侧从各自边缘展开，视觉上对立；三拍成句：A、B、versus | 两栏同时淡入（什么都没说）；VS 先出（结论先于证据） |
| **强调**（关键词、数字） | 入场完成后单独一拍 `emphasis_grow_shrink` / `emphasis_bold_flash` / `emphasis_change_font_color` | 强调必须独占一拍才成立 | 每个卡片都叠一行强调（模板里强调只占 ~2.5%） |
| **因果 / 推导** | 前因一拍 → 箭头 `entrance_wipe` 沿因果方向 → 结果下一拍 | 顺序就是逻辑 | 结果先出、箭头同时淡入 |
| **指标 / 数据** | 数字 `entrance_zoom`（`direction: in`），单位与说明同拍或晚 60–120ms | 数字要“落”下来，有分量 | 数字用 `entrance_fly` 飘进来 |
| **整幅氛围图** | `entrance_fade` 0.8s，遮罩同拍，图注晚 200ms | 淡入不抢戏，页面不会空 | 整幅图 `entrance_zoom`（前 1 秒几乎是空页） |
| **图库 / 多图** | 每张 `entrance_zoom` 0.65s，等间隔；图注晚 120ms | 中等尺寸图片才适合缩放 | 整页图片用同一方向飞入 |
| **图文并排** | 图片按所在半区 `entrance_fly`（右半区 `right`、左半区 `left`；通用规则里居中的对象用 `down` 从下方升起），图注晚 450ms | 从它所在的那一侧进来 | 图片从对侧横穿整页 |
| **收束 / 结论** | `Takeaway` 单独最后一拍 `entrance_rise_up`，`Decoration Takeaway Rule` 用 `wipe` `left` 领拍 | 结论与证据分开，观众才记得住 | 结论与最后一条证据同拍 |
| **跨页同一对象**（轮播、标题流动） | Morph 转场 + `!!key` 配对，不写入场行 | 连续性由转场承担 | 用 `path_*` + `exit_*` 硬拼 |

## 3. 拍点（beat）怎么排

- **页眉拍**：所有页眉元素在同一起点入场（`with-previous`，部件间 0–260ms 微差）。内容拍的起点不早于页眉落定——`auto-plan` 用 `lead_ms = max(profile.lead_ms, header_end − 150ms)` 自动保证。
- **内容拍**：第 n 拍延迟 = `lead_ms + (n − 1) × beat_ms`。**不要手改成不等的间隔**，除非你有意把某一拍变成“停顿”（那应该用 `on-click`，见第 5 节）。
- **同级拍间隔取 profile 的 `beat_ms`**：

  | profile | 起拍 `lead_ms` | 拍间隔 `beat_ms` |
  |---|---:|---:|
  | `calm` | 520 | 700 |
  | `business` | 500 | 620 |
  | `teaching` | 500 | 760 |
  | `showcase` | 450 | 520 |
  | `commercial` | 450 | 560 |
  | `cinematic` | 600 | 820 |

- **语义规划器没认领的对象排在语义拍之后**（`base_delay_ms` = 最后一拍的延迟 + `beat_ms`）。图注、补充说明抢在证据前面出现，读起来像错误。
- **动画顺序 = 讲述顺序。** 讲稿里先讲 A 再讲 B，动画就不能 B 先出。

## 4. `auto-plan` 已经按语义编排的版式

原创模式的对象命名带语义，`auto-plan` 先跑语义规划器，再把剩下的对象交给通用规则（摘要 `mode` 标 `semantic-*`）。规划器用过的形状不会被通用规则重复选中，所以不会出现“轴线淡入、节点飞入”的混搭。

| mode | 版式 / 触发条件 | 编排 |
|---|---|---|
| 页眉拍（每页都有，不单列 mode） | 存在 `Title` / `Kicker` / `Subtitle` / `Meta` / `Section Number` / `Decoration Section Divider` | 全部 `with-previous` 先落定；分隔线 `wipe` `up` |
| `semantic-timeline` | `timeline` | 轴线从左向右生长，节点 / 圆点 / 步骤逐个落位（详见 [`auto-motion-profiles.md`](auto-motion-profiles.md) 3.1） |
| `semantic-hero` | `hero-image` | 整幅图淡入 0.8s，遮罩同拍，图注晚 200ms |
| `semantic-gallery` | `gallery` | 每张图 `entrance_zoom` 0.65s，等间隔，图注晚 120ms |
| `semantic-image` | `image-split` | 图片按所在侧飞入，图注晚 450ms，随后 `Point N` 一拍一个 |
| `semantic-columns` | `two-column` | 左栏从左边展开 → 右栏从右边展开（各带自己的 `Decoration Column Rule N`） |
| `semantic-comparison` | `comparison` | 左右栏之后：分隔线 `wipe` `up` → `VS` `entrance_zoom` |
| `semantic-parallel` | `agenda` / `bullets` / `cards` / `metrics`（`Agenda Item` / `Point` / `Card` / `Metric` ≥ 2 个） | 一拍一个条目：规则线 `wipe` `left` 领拍，正文晚 60ms（条目用 `entrance_rise_up` 0.55s，`Metric` 用 `entrance_zoom` 0.55s）；`Takeaway` 单独收尾 |
| `semantic-theme-gallery` | `theme-gallery` | 每套主题的所有部件同拍 `entrance_rise_up`，整套不拆 |

其余对象（未命名的图注、补充块）走通用规则，起点排在语义拍之后。

**模板路线 / 用户自带 `.pptx` 没有这些语义命名**，不会触发语义规划器，只有页眉拍 + 通用规则。要在这种稿子上得到语义拍，按第 2 节手写 `effects`，或先用 `original` 重排成语义版式。

## 5. 把“一拍”写成一次点击

自动播放时全部用 `with-previous` + 递增 `delay_ms`。需要讲解停顿时，把一拍改成一次点击——**一拍一次点击，不是每个对象一次点击**：

```json
{
  "slide": 7,
  "effects": [
    {"shape": "Title", "effect": "entrance_fade", "trigger": "on-click", "delay_ms": 0, "duration": 0.45},
    {"shape": "Decoration Section Divider", "effect": "entrance_wipe", "trigger": "with-previous", "delay_ms": 120,
     "duration": 0.5, "effect_options": {"direction": "up"}},

    {"shape": "Card 1", "effect": "entrance_rise_up", "trigger": "on-click", "delay_ms": 0, "duration": 0.55, "decelerate": 0.35},
    {"shape": "Decoration Card Rule 1", "effect": "entrance_wipe", "trigger": "with-previous", "delay_ms": 0,
     "duration": 0.4, "effect_options": {"direction": "left"}},

    {"shape": "Card 2", "effect": "entrance_rise_up", "trigger": "on-click", "delay_ms": 0, "duration": 0.55, "decelerate": 0.35},
    {"shape": "Decoration Card Rule 2", "effect": "entrance_wipe", "trigger": "with-previous", "delay_ms": 0,
     "duration": 0.4, "effect_options": {"direction": "left"}}
  ]
}
```

写入规则（`scripts/pptx_animations.py` 的 `_build_mixed_main_steps` / `_main_target_offsets`）：

- `on-click` 行**开启一个新的点击组**，组内时间从 0 重新计算；
- 同一组里 `with-previous` 行共享这个起点，各自的 `delay_ms` 相对起点累加；
- `after-previous` 行另起一个 beat，起点是前面所有行的结束时间；
- 所以“一拍”= 一行 `on-click`（`delay_ms: 0`）+ 若干 `with-previous` 兄弟行；下一页的下一拍再写一行 `on-click`。

不要把同一拍里的部件写成 `after-previous`——那会把一个意思单元拆成两段。

不想手写时，`auto-plan --beats click` 会自动把每一拍改写成这种形式（拍首 `on-click`、同拍部件 `with-previous`）。

## 6. 方向：实测结论（不要凭直觉）

`effect_options.direction` 命名的是**来源边（origin edge）**，不是运动方向。PowerPoint 界面里的 “From Left / From Right / From Top / From Bottom” 也是来源边。用 PowerPoint COM 导出视频逐帧实测（8 个用例）得到的对应关系：

| `direction` | `presetSubtype`（fly / wipe） | PowerPoint 界面 | 实际表现 |
|---|---:|---|---|
| `left` | 8 | From Left | 从**左**边缘外飞入 / 从**左**边开始生长 |
| `right` | 2 | From Right | 从**右**边缘外飞入 / 从**右**边开始生长 |
| `up` | 1 | From Top | 从**上**方飞入 / 从**上**边开始生长 |
| `down` | 4 | From Bottom | 从**下**方飞入 / 从**下**边开始生长 |

推论（写计划时直接用）：

- 时间轴、横向规则线要“从左向右生长” → `direction: left`；
- 左右对比：左栏 `left`、右栏 `right`，两侧各自从自己的边缘展开；
- 竖向分隔线从顶部往下画 → `direction: up`；
- 居中的图片从下方升起 → `entrance_fly` + `direction: down`。

改方向时不要猜，直接导出视频或逐帧看图确认。

## 7. 反模式清单

看到下面任何一条，先改再交付：

1. **整页同一个 `entrance_fade` + 100ms 错峰**：这是“排队”，不是语义。并列、先后、对比都被抹平了。
2. **一页里混用 3 种以上入场效果**：观众会以为不同效果代表不同含义。
3. **同级对象间隔不等**：节奏一乱，层级就乱。
4. **一个逻辑单元被拆成两拍**（规则线一拍、文字一拍）：读作“两个东西”。
5. **结论 / VS / Takeaway 与证据同拍**：结论必须单独一拍。
6. **装饰乱动**：`Chrome*`（页脚、页码）永不入场；有语义的 `Decoration*`（轴线、规则线、分隔线、VS）才参与编排。
7. **用 `path_*` 当“落位”**：预设运动路径播完会停在偏移终点，静态版式直接跑位。要“进来”就用 `entrance_fly` / `entrance_zoom` / `entrance_rise_up`。
8. **随手叠强调行**：同一对象入场后又叠一行 `emphasis_*`，动画窗格里会出现同名重复行，看起来像退出。
9. **方向写反**：`left` / `right` / `up` / `down` 是来源边，凭直觉写十有八九反。
10. **用行数当质量**：动画行多不等于动效好。16 页 170 行如果都是同一种淡入，仍然是“没有动画”。
11. **配套组件等文本**：给文本加动画时没有考虑它**周围的配套组件**（卡片底板、色块、序号圆牌、图标、引号、装饰线框），结果组件固定在屏幕上、文本几秒后才落进去，观众看着一个空位等字。凡是承载这段文本的配套组件，必须与它**同一 `delay_ms`**、同一拍；只有整屏底图、页脚、页码、纯分隔线才是真的不动。
12. **序号与条目脱节**：条目文字逐条入场，前面的 `01/02/03` 或符号却始终固定在屏幕上。序号属于条目本身，必须跟该条目同拍；多条并列时要么全部同拍、要么按同一间隔逐条，不能一部分动、一部分不动。
13. **同排不同组被并成一拍**：宫格里的 `01–06`、两栏的左右标题处在同一水平线，但分属不同卡片/不同论点。按纵向位置分组会把它们合并成一次入场，观众看到“六个序号先齐刷刷出来、卡片还没到”。同排不同组必须按所属卡片分组。
14. **连排文本靠容差分组**：诗词、歌词、要点行距常只有 0.1in，小于常见的分组容差（0.2in 左右），结果整块一次蹦出。这类页面必须一句一拍显式指定间隔，不要用几何容差猜。

## 8. 交付前自检

逐页问一遍，答不上来就回去改：

1. 这一页观众要记住的那一句话是什么？
2. 这句话拆成了几拍？2–5 拍吗？每拍能说成一句话吗？
3. 并列的对象效果、时长、间隔是否完全一致？
4. 每一拍内部的部件是否落在同一拍（≤120ms 微差）？
5. 页眉是否最先落定？结论是否最后、且单独一拍？
6. 每个方向词是否按“来源边”写的？
7. 有没有 `path_*` 被当成落位？有没有成片的 `emphasis_*`？
8. 需要讲解停顿的地方，是否已经改成“一次点击一拍”？

## 9. 让工具替你查

`auto-plan` 生成后会对自己跑一遍规则检查，摘要里的 `lint.warn_count` 应该是 0；手写或改过的计划用 `lint` 复查：

```powershell
& $py -X utf8 $cli lint "out\base.pptx" "out\motion.json"
```

它检查的是本页的硬规则：`path_*` 落位、强调乱叠、同级效果/时长/间隔不一致、几乎同时出现、内容拍超过 5 拍、方向与形状朝向不符、内容早于页眉、结论早于证据，以及讲稿句数与拍数不一致。规则清单见 SKILL.md 4.4 节。`lint` 通过只说明没有违反硬规则；拍点是否贴合讲述节奏，仍然只有放映时才知道。

结构与预设合法性由 `validate` 保证；**拍点是否符合讲述节奏，只有放映时才看得出来**，所以交付前必须在目标 PowerPoint 里实际放一遍。
