---
name: motion-ppt
description: 制作、编辑和动效化 PowerPoint/PPTX，覆盖模板库、无模板原创设计、用户自带模板三种路线。能用 `--library` 指定的外部模板库或用户自带 `.pptx` 选页、换字、更新原生图表并保持版式（仓库不内置第三方模板素材）；没有合适模板时，用 5 套主题与 12 种原创版式直接生成专业静态稿；随后可自动生成或手工编写原生对象动画、错峰、运动路径、循环、点击触发器、时间轴与 Morph 平滑切换。Use when the user wants to create, generate, edit, restyle, or animate a PPT / PowerPoint / .pptx, with a template library, a user-provided template, or no template at all.
---

# motion-ppt

这是一个完整的 **“做 PPT + 做原生动画”** 技能。它既能从零生成静态成稿，也能把已有演示文稿变成在 PowerPoint“动画窗格”里可继续编辑的原生动画；不靠视频或 GIF 模拟。

核心路线：

**确定内容结构 → 选模板 / 原创设计 → 生成静态成稿 → 检查文字与版式 →（仅当用户要动画/动效时）编排动画 → 写入 timing/转场 → 语义回读 → PowerPoint 放映验收**

## 1. 先选路线

| 用户情况 | 路线 |
|---|---|
| 指定了模板 slug、模板库、模板文件或“用我给的模板” | **A. 模板成稿** |
| 没指定模板，要求原创、简洁、按内容设计，或可用模板不合适 | **B. 原创设计** |
| 已有一份静态 `.pptx`，只要求加/改动画 | **C. 纯动效** |
| 已有带动画模板，只改转场/Morph 或保留原动画 | `apply` 中只写 `transition`，省略 `effects` |

用户没指定模板时，不要默认强套模板。先判断题材与风格：有可用的外部模板库时可推荐；要求原创、没有合适模板或内容结构特殊时，直接走原创模式。

**模板库不在仓库内**：出于素材授权，本仓库不随附 Gorden 模板包（14 套/21 套均不内置）。模板路线通过 `--library <模板库目录>`（模板包目录或其 `templates/` 父目录）或环境变量 `MOTION_PPT_TEMPLATE_LIBRARIES`（Windows 用 `;` 分隔）加载本地模板库；用户自带 `.pptx` 则直接传路径。

用户只要静态成稿（没有提动画、动效、转场或演示节奏）时，做到 `out\base.pptx` 就交付，**不要默认继续生成动画**。

命令约定（不依赖当前工作目录）：

```powershell
$py = "C:\Python313\python.exe"          # 本机 Python；其它机器换成当前 Python 3.10+
$skill = "<本 SKILL.md 所在目录>"        # 例如 C:\Users\31936\.agents\skills\motion-ppt
$cli = "$skill\scripts\motion_ppt.py"
& $py -X utf8 $cli doctor                # 环境/依赖/模板库自检，退出码 0 才开始
```

所有 `out\...` 输出写到用户指定的位置；用户没指定时写当前项目目录下的 `out\`，不要写进技能目录，也不要覆盖输入文件。

## 2. 路线 A：用模板库或用户模板做 PPT

### 2.1 看模板并选页

```powershell
& $py -X utf8 $cli templates list
& $py -X utf8 $cli templates show minimal-business-summary
& $py -X utf8 $cli templates show minimal-business-summary --slides 1,2,4,16
```

- 仓库不内置模板包；先 `templates list` 看当前可用库，为空时用 `--library` 指向本地模板库（如 GordenPPTSkill 的 `templates/`），或改用用户 `.pptx` / `original`；
- 模板包至少含 `template.pptx`；带 `detail.json`、`intro.md`、`preview.png` 时信息更完整（`templates extract` 可从任意 pptx 生成）；
- 展示给用户时可参考 `preview.png`；
- 读 `page_roles`、`use_for`、`skip_pages`、`cautions` 和 `detail.json` 槽信息；
- 模板有封面/目录/章节/结束角色才用对应页，不拿内容页硬凑角色；
- 改了目录章节名，要同步改对应分页与页面面包屑；同级标题保持字号一致。

加载 Gorden 模板库或自建外部模板库：

```powershell
& $py -X utf8 $cli templates list --library "<GordenPPTSkill 目录>\templates"
# 例：--library "C:\Users\31936\.agents\skills\GordenPPTSkill\templates"
```

> 模板来自外部库且未设 `MOTION_PPT_TEMPLATE_LIBRARIES` 时，`show` / `edits scaffold` / `build` 都要加 `--library <目录>`；模板放在 `templates/library/` 或直接用 `.pptx` 时不需要。

### 2.2 生成并填写 `edits.json`

```powershell
& $py -X utf8 $cli edits scaffold minimal-business-summary `
  "out\edits.json" --slides 1,2,4,16
```

脚手架为每个可编辑槽生成 `new_text`、`current_text`、`role`、`address`、`_todo`、`max_chars` 与 `guidance`。

- 把 `new_text` 改成最终文案；
- 全部处理完后删除 `_todo`；
- 不保留示例占位词；装饰性 `editable:false` 序号通常不改；
- **只换字，不调整位置、尺寸、字体、字号与颜色**；
- `max_chars` 是软提示，不是截断线；**禁止用省略号或“等等”截断半句话**，太长就重写成完整、精炼表达，或换更宽的版式；
- 原生图表可用 `chart_data` / `chart_title` 更新，详见 [`references/templates-and-composition.md`](references/templates-and-composition.md)。

### 2.3 构建静态成稿

```powershell
& $py -X utf8 $cli build minimal-business-summary `
  "out\edits.json" "out\base.pptx" `
  --strict --report "out\build-report.json"
```

`build` 按 `selected_slides` 裁剪模板并换字/改图表。`--strict` 会检查：

- `slot_id`、形状、段落、run 是否存在；
- `current_text` / `expected_text` 是否匹配；
- 所有选中页的可编辑槽是否都已覆盖；
- 脚手架是否仍有 `_todo: true`。

容量偏长与疑似省略号始终是提示；只有额外加 `--fail-on-overflow` 才会因容量问题阻断。`--allow-partial` 可配合 `--strict` 放行未填项；`--overwrite` 才允许覆盖已有输出。

### 2.4 用户自带 `.pptx` 模板

无需先转换，直接把路径当模板：

```powershell
& $py -X utf8 $cli templates show "D:\deck\我的模板.pptx" --slides 1-5
& $py -X utf8 $cli edits scaffold "D:\deck\我的模板.pptx" `
  "out\my-edits.json" --slides 1,3,5,7
& $py -X utf8 $cli build "D:\deck\我的模板.pptx" `
  "out\my-edits.json" "out\my-base.pptx" --strict
```

没有 `detail.json` 时会自动分析形状、段落、容量和页面角色，slot id 为 `s{页号}_sh{shape_id}_p{段落}`。角色与容量是启发式结果，重要模板应先核对。

要复用模板，可打包成外部模板包：

```powershell
& $py -X utf8 $cli templates extract "D:\deck\我的模板.pptx" `
  "D:\templates\my-pack" --slug my-pack --name "我的模板"
& $py -X utf8 $cli build my-pack "out\edits.json" "out\base.pptx" `
  --library "D:\templates" --strict
```

限制：当前 `selected_slides` 必须唯一，不能克隆同一模板页；表格单元格尚不是可替换 slot；装饰性圆环/箭头不会随文字自动改变比例。

## 3. 路线 B：不指定模板，直接用原创设计系统

没有模板也能生成完整、统一、可编辑的 16:9 成稿。原创模式提供 **5 套主题 + 12 种版式**，输出原生文字、卡片、形状，不把页面压成图片。

### 3.1 先看主题和版式，再写 `deck.json`

```powershell
& $py -X utf8 $cli original list
& $py -X utf8 $cli original scaffold "out\deck.json" --theme consulting
```

也可以跳过脚手架，直接按内容写 `deck.json`：

```json
{
  "version": 1,
  "theme": "editorial",
  "title": "2027 年度工作复盘",
  "slides": [
    {
      "layout": "cover",
      "kicker": "2027 · ANNUAL REVIEW",
      "title": "把复杂问题讲清楚",
      "subtitle": "年度复盘与下一步计划",
      "meta": "汇报人 · 部门 · 日期",
      "motif": "REVIEW"
    },
    {
      "layout": "cards",
      "kicker": "KEY MOVES",
      "title": "三条核心举措",
      "cards": [
        {"number": "01", "title": "先定结构", "text": "一页只表达一个主结论。"},
        {"number": "02", "title": "再做层级", "text": "用字号、间距与强调色建立顺序。"},
        {"number": "03", "title": "最后编排", "text": "让对象按讲述节奏入场。"}
      ]
    }
  ]
}
```

- 主题：`consulting`、`editorial`、`sage`、`tech`、`crimson`；
- 版式：`cover`、`agenda`、`section`、`bullets`、`cards`、`two-column`、`metrics`、`timeline`、`comparison`、`statement`、`quote`、`closing`；
- `original scaffold` 自带 `_todo:true`，替换占位内容后必须删除；`original build` 默认拒绝占位稿；
- 每页只讲一个主结论；并列点超过 4 个时改用 `bullets`，流程用 `timeline`，一句话观点用 `statement`。

完整字段、主题和每种版式的数据格式见 [`references/original-design.md`](references/original-design.md)。

### 3.2 构建原创静态稿

```powershell
& $py -X utf8 $cli original build "out\deck.json" "out\base.pptx" `
  --report "out\original-report.json"
```

原创模式自动处理：

- 背景、标题层级、页边距、卡片/面板、页码与统一配色；
- 深色封面/章节/引用页与浅色内容页的节奏；
- 内容对象命名（`Title`、`Card 1`、`Metric 1` 等）与静态装饰命名（`Chrome*`、`Decoration*`），方便自动动画跳过页脚和装饰；
- 卡片/指标/时间轴步骤是单个带文字形状，逻辑单元不会被拆散；
- 输出重新打开校验、原子写入与单页内容边界检查。

## 4. 给静态成稿加动画

无论来自模板还是原创模式，都先得到 `out\base.pptx`。**只有用户明确要动画/动效/演示效果时才继续动起来**；只要静态稿就交付 `base.pptx`。

### 4.1 自动生成可编辑的动画计划

```powershell
& $py -X utf8 $cli auto-plan "out\base.pptx" "out\motion.json" `
  --profile business
```

| profile | 风格 | 每页对象上限 | 错峰 |
|---|---|---:|---:|
| `calm` | 正式汇报、答辩 | 4 | 140ms |
| `business` | 商务提案、复盘（默认） | 5 | 120ms |
| `teaching` | 教学、分步讲解 | 6 | 140ms |
| `showcase` | 发布、创意、自动演出 | 7 | 100ms |

默认 `with-previous` 错峰淡入，主对象叠加短路径/缩放，转场用克制 `fade`。已有对象动画的页默认保留，只补转场；含音视频 timing 的页跳过。`--replace-existing` 才重写已有动画。常用选项：`--slides 2,4-6` 只编排指定页；`--transition preserve` 保留已有转场（默认 `fade`）。

**必须审阅生成的 `motion.json`**：删掉不重要的对象、调整主视觉、把需要讲解停顿的地方改成点击触发。它不是不可修改的成品。详见 [`references/auto-motion-profiles.md`](references/auto-motion-profiles.md)。

### 4.2 查看并手工编排

```powershell
& $py -X utf8 $cli inspect "out\base.pptx" --slides 1,3-5
& $py -X utf8 $cli scaffold "out\base.pptx" "out\motion.json" --slides 1,3-5
& $py -X utf8 $cli effects --search grow
& $py -X utf8 $cli transitions --describe morph
```

`scaffold` 的 `shapes`/`existing` 是元数据。写 `effects` 是**整页替换**；省略 `effects` 表示保留原 timing；`effects: []` 表示清空。

常用字段：

- 目标：`shape` 或整数 `shape_id`；同名对象必须用 id；
- `effect`：203 个预设，如 `entrance_fade`、`entrance_fly`、`entrance_zoom`、`path_up`、`emphasis_grow_shrink`、`exit_fade`；
- `trigger`：`with-previous`、`after-previous`、`on-click`；
- `delay_ms`（毫秒）、`duration`（秒）、`effect_options`；
- `trigger_shape` / `trigger_shape_id`：点击另一对象触发，该行须 `on-click`；
- 计时：`repeat_count`、`auto_reverse`、`rewind`、`accelerate`、`decelerate`、`bounce_end`、`after_effect`；
- 转场：`transition` 字符串或对象；Morph 用 `morph_pairs` 在目标页配置 `!!key` 配对；
- `inspect ... --json`、`validate ... --json` 输出结构化结果，便于脚本或批量核对。

节奏基线：标题 0.4–0.5s，普通组 0.45–0.75s，主视觉 0.8–1.5s；错峰 100–300ms；同目标的 fade 与 path/scale 共享同一 `delay_ms`。配方见 [`references/motion-cookbook.md`](references/motion-cookbook.md)。

### 4.3 写入并验证

```powershell
& $py -X utf8 $cli apply "out\base.pptx" "out\motion.json" `
  "out\final.pptx" --report "out\motion-report.json"
& $py -X utf8 $cli validate "out\final.pptx"
```

`apply` 只修改 spec 指定页，其它 ZIP 条目按字节保留；会检测媒体 timing、形状快照、`cTn@id` 唯一性、目标 `spid` 与语义回读。默认拒绝覆盖输入，`--in-place` 才允许原地更新。

## 5. 路线 C：已有 PPT 只做动画

```powershell
& $py -X utf8 $cli inspect "existing.pptx"
& $py -X utf8 $cli scaffold "existing.pptx" "motion.json" --slides 2,4-6
# 编辑 motion.json
& $py -X utf8 $cli apply "existing.pptx" "motion.json" "existing-motion.pptx"
& $py -X utf8 $cli validate "existing-motion.pptx"
```

只改转场或 Morph、保留原对象动画时，spec 写成：

```json
{
  "version": 1,
  "slides": [{"slide": 1, "transition": {"effect": "push", "duration": 0.4}}]
}
```

不要写 `effects`，否则会整页替换对象动画。

## 6. 命令与脚本

```text
scripts/motion_ppt.py        统一 CLI
scripts/pptx_decks.py        模板库、用户模板分析、text/chart 替换、容量检查
scripts/original_decks.py    原创主题与 12 版式生成器
scripts/pptx_animations.py   203 原生对象预设、timing 写入/读回（来自 ppt-master，MIT）
scripts/pptx_transitions.py  48 原生转场、Morph/MCE（来自 ppt-master，MIT）
scripts/pptx_sounds.py       音效文件完整性校验（WAV 用标准库，其它格式需 ffprobe；CLI 暂不开放声音写入）
scripts/pptx_animation_presets.json
templates/library/           可选：自备/外部模板包目录（仓库不内置第三方模板素材）
templates/original-deck-example.json
templates/motion-recipes.json
templates/demo-original-motion.pptx
tests/selftest.py            动画结构自测
tests/test_deck_workflow.py  模板/原创/用户模板/自动动画端到端测试
tests/test_skill_assets.py   文档链接/模板完整性/注册表/doctor 一致性测试
```

`motion_ppt.py` 子命令：

```text
doctor [--library DIR] [--json]
templates list|show|extract
edits scaffold
build
original list|scaffold|build
auto-plan
inspect|scaffold|apply|validate
effects|transitions
```

`--version` 打印技能版本号。

依赖：Python 3.10+、`lxml`、`python-pptx>=1.0`（`templates` / `edits` / `build` / `original` 命令需要 python-pptx；纯动画读取/写入只用 lxml）。

## 7. 必读参考

- 模板选择、换字、容量与用户自带模板：
  [`references/templates-and-composition.md`](references/templates-and-composition.md)
- 无模板原创主题、12 版式与 `deck.json`：
  [`references/original-design.md`](references/original-design.md)
- 自动动画计划档位与审阅：
  [`references/auto-motion-profiles.md`](references/auto-motion-profiles.md)
- 素材学习图谱与优先级：
  [`references/animation-atlas.md`](references/animation-atlas.md)
- timing/MCE/Morph XML：
  [`references/animation-anatomy.md`](references/animation-anatomy.md)
- 编排配方：
  [`references/motion-cookbook.md`](references/motion-cookbook.md)
- 与 GordenPPTSkill 的关系与实测：
  [`references/gorden-compatibility.md`](references/gorden-compatibility.md)
- 兼容性、测试与故障：
  [`references/compatibility-and-qa.md`](references/compatibility-and-qa.md)
- 教程、规范、开源归属：
  [`references/tutorials-and-sources.md`](references/tutorials-and-sources.md)

## 8. 重要边界与验收

- **效果库**：203 个对象预设（53 入口 / 33 强调 / 64 路径 / 53 退出）+ 48 个转场（含 Morph）；
- **环境自检**：`doctor` 一次性检查 Python、lxml、python-pptx、203 预设、48 转场、模板库（可缺失，标 WARN/PASS 说明）与示例 spec，退出码 0 才代表环境就绪；
- **静态交付边界**：用户只要静态成稿时，不自动追加动画；
- **整页替换语义**：`effects` 数组重写整页对象 timing，不隐式追加；
- **媒体保护**：检测到 audio/video/cmd timing 时拒绝覆盖；
- **源文件保护**：`build` / `original` / `apply` 默认都不覆盖输入；
- **无声音打包**：spec 不开放 `sound`，需要音画结合时先在 PowerPoint 中配置音频；
- **无重复模板页**：`selected_slides` 每页最多一次；
- **Morph 版本**：PowerPoint 2019/M365 原生，旧版可能走 fade Fallback；WPS/Keynote/网页端需单独验收；
- **结构验证 ≠ 视觉验收**：本环境能证明 OOXML、包结构和几何，但不能启动桌面 PowerPoint；最终必须在目标 PowerPoint 中打开、查看动画窗格并放映，确认没有“修复”提示、占位词、换行溢出、闪烁或节奏错误；
- **版权**：仓库不随附 Gorden 模板素材；如需使用请从上游 GordenPPTSkill 本地加载，仍受“仅供个人学习研究、禁止商业使用/二次分发”约束；ppt-master 与 Gorden 源码按 MIT 归属，详见 `THIRD_PARTY_NOTICES.md`、`LICENSE-ppt-master.txt`、`LICENSE-GordenPPTSkill.txt`。

交付前最少自检：

1. `build --strict` 或 `original build` 成功，报告无 `_todo`、无未填槽；
2. 若加动画：`apply` 报告的 `effects_written` 与 spec 相符，`validate` 输出 `OK`；
3. 用 `inspect final.pptx --slides ...` 抽查关键页的动画行与触发器；
4. 在目标 PowerPoint/WPS 中打开并放映验收（结构校验 ≠ 视觉验收）。

## 9. 快速故障表

| 情况 | 处理 |
|---|---|
| 换机器/换 Python 后报导入错误 | 先跑 `doctor`，按 `FAIL` 项安装依赖或修路径 |
| 模板 show 太长 | 加 `--slides` 只看目标页；或 `--json` 交脚本处理 |
| `build --strict` 报未填槽 | 补齐 `edits`，或加 `--allow-partial` 临时放行 |
| 文本偏长 | 重写得更精炼或换版式；不要缩小字号或加省略号 |
| 用户模板角色判断不准 | 直接看 `templates show --json` 的 slot/current_text，必要时 `templates extract` 后手改 `detail.json` |
| 没有合适模板 | 走 `original`；不要硬套不匹配的模板 |
| `templates list` 为空 | 仓库不内置模板；加 `--library "<GordenPPTSkill 目录>\templates"` 或设 `MOTION_PPT_TEMPLATE_LIBRARIES`，再或走 `original` / 用户模板 |
| 自动动画选中了装饰/页脚 | 检查形状名；`Chrome*`/`Decoration*` 会自动跳过，否则从 spec 删除对应行 |
| 同名形状 | 用 `inspect` 查 `shape_id` |
| 画面中途跳位 | 同目标的 fade 与 path 使用相同 `delay_ms` |
| 点击按钮却翻页 | 检查 `trigger_shape` 与目标不同，且该行 `trigger=on-click` |
| Morph 只淡化 | 查两端 OOXML 类型、`!!key` 唯一性、PowerPoint 版本 |
| 有媒体 timing 被拒 | 保留该页原 timing，不写 `effects`，或另行处理媒体 |
| WPS 节奏不同 | 改用 fade/fly/zoom/wipe、简单路径与触发，并在 WPS 实测 |
