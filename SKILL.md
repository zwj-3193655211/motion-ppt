---
name: motion-ppt
description: 制作、修改或动效化 PowerPoint 演示文稿（PPT / PPTX）。支持原创排版、按外部模板或用户原稿改字和图表、给已有文件添加可编辑的原生动画。内置按意图检索的动画制作库，可复用逐项提炼的入场、图库、转盘、时间轴与 Morph 方案。需要按讲稿分拍、点击揭晓、平滑切换、排练或检查放映节奏时使用。
---

# motion-ppt

这是一个完整的 **“做 PPT + 做原生动画”** 技能。它既能从零生成静态成稿，也能把已有演示文稿变成在 PowerPoint“动画窗格”里可继续编辑的原生动画；不靠视频或 GIF 模拟。

核心路线：

**确定内容结构 → 选模板 / 原创设计 → 生成静态成稿 → 检查文字与版式 →（仅当用户要动画/动效时）查动画索引并读命中的制作文档 → 改写对象/计划 → 写入 timing/转场 → 语义回读 → PowerPoint 放映验收**

## 0. 先沟通，再定内容与叙事

**先问清楚再动手**：满意的 PPT 来自对用户需求与意图的充分了解，不是最快出文件。动手前用一组 3–5 个带选项的问题确认：**听众、目标（听完做什么决定）、场合与时长、交付形态（只要静态稿还是带动画）、页数体量、已有素材、视觉方向、播放环境与截止时间**。能从用户消息、上下文、附件里读到的不要重复问；用户说“你决定”时按默认做，但在交付说明里写清你选了什么、为什么。

确认后在回复里先复述一张**需求确认卡**（主题目标 / 交付 / 素材 / 视觉方向 / 播放环境 / 暂按默认项），再开工。四个确认门：**需求 → 内容大纲（每页一句结论标题）→ 视觉方向（`original preview` 六主题样张，或模板 3 候选 + 预览 + 换一批）→ 动效（仅当用户要动画）**；未确认不推进。遇到主题/模板未选、要不要动画没讲清、缺关键数据、要生图付费、要覆盖已有文件、模板不匹配需换路线等情况，**必须停下来问**，不要自行决定。完整清单、确认卡格式、硬门与常见场景话术见 [`references/user-communication.md`](references/user-communication.md)。

模板和版式是“怎么排”，不是“讲什么”。对齐需求后选一种叙事骨架——**结论先行**（汇报/决策）、**故事线**（发布/愿景）、**教学**（培训/教程）、**展示**（作品/能力）、**简报**（进展/同步）——把每章压成一句结论式标题，一句观点一页，再按“内容形状”选版式（并列用 `cards`/`bullets`，对比用 `comparison`，数字用 `metrics`，流程用 `timeline`，一句话用 `statement`）。完整方法、页数节奏、版式映射、讲稿 `notes` 与拍点的配合、字号与图表选型、交付前质检清单见 [`references/content-and-narrative.md`](references/content-and-narrative.md)。

原创路线写完 `deck.json` 后必须跑 `original lint`（见 3.1）：它不替代结构校验，而是在构建前抓出占位词、标签式标题、过长标题、重复标题、过密文案与缺失素材。

## 1. 先选路线

| 用户情况 | 路线 |
|---|---|
| 指定了模板 slug、模板库、模板文件或“用我给的模板” | **A. 模板成稿** |
| 给了一份被模仿的 PPT / 参考稿，要求看懂结构、图层、动画、逻辑后仿做新稿或直接在原稿上改 | **A2. 参考 PPT 深度模仿（先备份）**，见 2.5 |
| 给的是图片版 / 扫描版 PPT（整页压成图片、改不了字），要先重建可编辑底稿 | **A3. 图片版重建**，见 2.6 |
| 没指定模板，要求原创、简洁、按内容设计，或可用模板不合适 | **B. 原创设计** |
| 已有一份静态 `.pptx`，只要求加/改动画 | **C. 纯动效** |
| 已有带动画模板，只改转场/Morph 或保留原动画 | `apply` 中只写 `transition`，省略 `effects` |

用户没指定模板时，不要默认强套模板。先判断题材与风格：有可用的外部模板库时可推荐；要求原创、没有合适模板或内容结构特殊时，直接走原创模式。

**模板库不在仓库内**：出于素材授权，本仓库不随附 Gorden 模板包（14 套/21 套均不内置）。模板路线通过 `--library <模板库目录>`（模板包目录或其 `templates/` 父目录）或环境变量 `MOTION_PPT_TEMPLATE_LIBRARIES`（Windows 用 `;` 分隔）加载本地模板库；用户自带 `.pptx` 则直接传路径。

用户只要静态成稿（没有提动画、动效、转场或演示节奏）时，做到 `out\base.pptx` 就交付，**不要默认继续生成动画**。但用户要求“介绍 motion-ppt / showcase 这个 skill / 演示原生动画能力”时，任务本身已经把动起来列为展示内容，必须继续完成 `auto-plan` 或手工动效、`apply`、`validate --require-animation` 与目标 PowerPoint 播放检查，不能停在静态稿。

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
- **让用户挑模板，而不是替他定**：从 `templates list` 按题材和风格筛出 **3 个候选**，每个给“模板名 + 风格/适用场景 + 预览图或 `preview.png` 路径”，并告诉用户可以**换一批**；没有 `preview.png` 时先 `templates show` 或用 `render_pptx_preview.ps1` 渲染首页。用户选定后才 `edits scaffold`，用户说“你决定”时在交付说明里写明理由；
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

### 2.5 路线 A2：参考 PPT 深度解剖 + 模仿 + 先备份原位改

用户给的是「一份需要被模仿的 PPT + 自己的主题/需求」时，不要直接换字。先解剖，再按蓝图模仿：

```powershell
& $py -X utf8 $cli imitate analyze "D:\deck\参考稿.pptx" `
  --report "out\anatomy.md" --out "out\anatomy.json"
& $py -X utf8 $cli edits scaffold "D:\deck\参考稿.pptx" "out\edits.json" --slides 1,2,4,16
# 填 new_text、删除 _todo 后，二选一：
& $py -X utf8 $cli imitate build "D:\deck\参考稿.pptx" "out\edits.json" `
  --output "out\my-deck.pptx" --strict
& $py -X utf8 $cli imitate build "D:\deck\参考稿.pptx" "out\edits.json" `
  --in-place --strict --backup-dir "D:\deck\backup"
```

- `imitate analyze` 同时解析逻辑流、版式家族、视觉 DNA、OOXML 图层 z-order/组合与遮挡/配套组件、原生动画与转场、媒体 timing 风险，输出可直接执行的「模仿蓝图」；
- **原位修改硬规则**：`imitate build --in-place` 与 `imitate backup` 都会先生成 SHA256 校验过的备份，校验失败或保留页动画/转场丢失即拒绝写回；失败时源稿字节不变、备份保留；
- 默认生成新副本，只有用户明确要求「直接在这份 PPT 上改」且已确认允许覆盖时才用 `--in-place`（覆盖已有文件仍需先问用户）；
- 完整字段说明、三种模仿深度与安全契约见 [`references/reference-imitation.md`](references/reference-imitation.md)。

### 2.6 路线 A3：图片版 / 扫描版 PPT 重建可编辑底稿

在线 AI 生成的「图片版 PPT」、PDF 导出的整页图片、扫描稿，看起来完整但每页只是一张图，无法改字换图。先重建原生底稿，再接 2.1–2.5 的编辑与模仿链路：

```powershell
& $py -X utf8 $cli imitate rebuild "D:\deck\图片版.pptx" `
  --output "out\editable-base.pptx" --mode text
# 有 Agent/用户逐页标注时（无 OCR 引擎也能拆出独立图片）：
& $py -X utf8 $cli imitate rebuild "D:\deck\图片版.pptx" `
  --output "out\editable-base.pptx" --mode elements `
  --regions "out\regions.json" --inpaint auto --report "out\rebuild-report.json"
```

- 三档 `--mode`：`image` 只规整底图；`text`（默认）用 OCR 重建原生文本框并擦除底图文字区；`elements` 按 `--regions` 把配图/图标裁成独立可移动图片对象。
- **不绑定任何在线服务**：OCR 后端运行时探测（tesseract / easyocr / paddleocr / `MOTION_PPT_OCR_COMMAND` 或 `asset-sources.json` 的 `ocr` 命令）；没有 OCR 时提供 `--regions` 即可，由 Agent 看图逐页标注 `text` / `images` / `erase` 三类区域（`box_in` 英寸或 `box_px` 像素）。
- **背景修补**：`--inpaint auto` 优先 OpenCV TELEA，退化为 Pillow 邻域均值（报告标 `approximate`）；`--inpaint off` 保留原底图。重建后移动文字不会留下原字残影。
- **保守原则**：只处理纯整页图片页；含原生对象的混合页默认保持原样，仅在显式 `--regions` 时替换底图并保留原生形状；**从不修改源稿**，输出写新文件并先过 `validate_deck`。
- 重建底稿可直接接 `edits scaffold` → `imitate build` 或 `auto-plan` → `apply`；照片里的文字、光效倒影、渐隐遮挡图形仍可能留在底图，须目检复核（详见 [`references/reference-imitation.md`](references/reference-imitation.md) 第 6 节）。

## 3. 路线 B：不指定模板，直接用原创设计系统

没有模板也能生成完整、统一、可编辑的 16:9 成稿。原创模式提供 **6 套主题 + 16 种版式**（其中 4 种是配图版式），输出原生文字与形状，不把页面压成图片。视觉语言是开放网格、细规则线、大字号结论、单一视觉锚点和充足留白；卡片/指标/时间轴不套圆角面板。

- **主题必须先问用户**：没有默认主题。成稿前先跑 `original preview` 生成六套主题样张（封面 + 卡片 + 时间轴各一页），把预览图或 PDF 给用户看，问清楚要哪一套（或者明确要求混排）。`original scaffold --theme` 是必填参数；`original build` 遇到没有主题的 spec 会直接报错。
- 题材不等于皮肤。不要因为内容是 AI、Agent、数据或发布会就自动选 `tech` 深色皮肤；暗场只在用户明确要求或画面确实受益时使用。
- 支持**每页单独指定 `theme`**（章节页一种主题、内容页另一种），报告里会写 `themes_used`；全稿混排时顶层可以省略 `theme`，但每一页都必须有。
- 封面、内容页和结束页应有节奏差异。内容页标题写观点，正文只留支撑证据，避免“标题 + 大面板 + 小字说明”的组件库观感。
- 每次原创成稿至少渲染或检查封面、信息最密页和数字/时间轴页，重点看孤字、孤标点、空置大卡片和层级是否只剩“颜色不同”。

### 3.1 先出主题预览并确认，再写 `deck.json`

```powershell
& $py -X utf8 $cli original list
& $py -X utf8 $cli original preview "out\theme-preview.pptx" `
  --report "out\theme-preview-report.json"
# 渲染成图片给用户看，问清楚选哪一套（或是否混排）
powershell -NoProfile -ExecutionPolicy Bypass -File "$skill\scripts\render_pptx_preview.ps1" `
  -Pptx "out\theme-preview.pptx" -OutDir "out\theme-preview" -Pdf "out\theme-preview.pdf"
& $py -X utf8 $cli original scaffold "out\deck.json" --theme editorial
# 按内容替换占位文字并删除 _todo，然后构建前先做内容预检
& $py -X utf8 $cli original lint "out\deck.json"
```

`original preview` 会写出一份 18 页样张（6 套主题 × 封面/卡片/时间轴），不会改动任何已有文件。**在用户选定之前不要开始正式成稿**；用户明确说“你决定”时，把决定写进交付说明里。

`original lint "out\deck.json"` 检查内容与叙事层面的问题（有 `warn` 返回码为 1，`info` 不阻断）：`todo-marker`、`placeholder-text`、`generic-title`（标签式标题）、`title-too-long`、`duplicate-title`、`dense-text`、`missing-asset`，以及 `layout-monotony` / `notes-beats`（info）。它不检查几何与主题，只帮你在 `build` 前把空话、占位词、过长标题和过密文案改掉；规则与阈值见 [`references/content-and-narrative.md`](references/content-and-narrative.md) 第 3、7 节。

也可以跳过脚手架，直接按内容写 `deck.json`（配图版式通过顶层 `assets` 清单引用素材）：

```json
{
  "version": 1,
  "theme": "editorial",
  "title": "2027 年度工作复盘",
  "assets": {
    "hero": {"path": "assets/cover.png", "caption": "封面配图", "credit": "生图模型"}
  },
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
      ],
      "notes": ["先讲结构，再讲层级，最后讲编排。", "每条只留一个动作。"]
    },
    {
      "layout": "hero-image",
      "theme": "tech",
      "image": "hero",
      "kicker": "KEY VISUAL",
      "title": "整幅配图页",
      "subtitle": "图片建立情绪，文字只留一个结论。"
    }
  ]
}
```

- 主题：`editorial`、`consulting`、`sage`、`tech`、`crimson`、`azure`（蓝白；没有默认，必须由用户确认）；
- 讲稿：每页可选 `notes`（字符串或句子列表），会写进**备注页**；`auto-plan --beats click` 按句对照拍点，讲稿句数与拍数不一致时 `lint` 会给出 `notes-beat-mismatch`；
- 版式：`cover`、`agenda`、`section`、`bullets`、`cards`、`two-column`、`metrics`、`timeline`、`comparison`、`statement`、`quote`、`closing`，以及配图版式 `hero-image`、`image-split`、`gallery`、`theme-gallery`；
- `original scaffold` 自带 `_todo:true`，替换占位内容后必须删除；`original build` 默认拒绝占位稿；
- 每页只讲一个主结论；并列点超过 4 个时改用 `bullets`，流程用 `timeline`，一句话观点用 `statement`。

完整字段、主题和每种版式的数据格式见 [`references/original-design.md`](references/original-design.md)。

### 3.2 配图：先探测、再询问、然后才排版（硬门禁）

**配图是 PPT 视觉质量的主干，不是装饰性可选项**：整份稿子全靠原生矩形、文字和线条堆出来，会像一份模板说明书，缺乏视觉锚点、记忆点与信息层次。封面、章节页与数据主视觉页**必须配图或明确登记「用户选择不使用」**，不允许因为「没想起来」或「纯矢量更省事」静默跳过。

**必须先问用户、拿到答复再排版**，这是强制流程，不是建议：

1. 跑 `asset-sources` 探测；
2. 用组 A / 组 B 询问用户配图来源与素材路径（**用户给了图片路径就走 `user-provided`；用户选 AI 生成才进入组 B**）；
3. 把答复写进「需求确认卡」复述给用户；
4. 只有用户明确选「A 不使用配图」时，才允许出零图片稿；其余选择都必须在成品中有可见图片、可见 `pending` 占位框或已登记的素材清单。

**禁止自作主张替用户选来源**：探测到本机有某个绘图 skill，只能作为候选写进询问选项，**不能因为「它 ready」就直接调用**；付费生图还必须单独列模型与单价并等用户确认。

来源因用户与 agent 而异：豆包、Codex 等 agent 自带绘图能力，不需要额外 skill；别的 agent 或别的电脑可能既没有生图 skill 也没有 API。因此**不要假定某个绘图 skill / 密钥一定存在，也不要硬编码本机路径**。动手前先探测：

```powershell
& $py -X utf8 $cli asset-sources            # 人读：能力清单 + 发现的本机绘图 skill + 询问话术
& $py -X utf8 $cli asset-sources --json     # 机器读：capabilities / skills / custom_tools / question
```

探测按运行时环境报告：`svg`、`code`（Pillow / matplotlib）、`skill`（扫描 `~/.agents/skills`、`~/.workbuddy/skills` 及 `MOTION_PPT_SKILL_DIRS` 中含绘图关键词的技能与凭据状态）、`custom_tools`（`asset-sources.json` 配置的绘图命令）；`web` 与 `agent-native` 属于 **`agent-dependent`**，CLI 探测不到，必须问当前 agent / 用户。

探测后按当前 agent 能力问用户（每组 2–4 个选项，完整清单见 [`visual-assets.md`](references/visual-assets.md)）：

- **组 A（要不要图、谁出）**：A 不使用配图 / B 用户前期提供素材 / C 先留占位、后期自行补充 / D 由 AI 生成或检索；
- **组 B（若选 D，走哪条路）**：A 当前 agent 自带绘图（直接用其产物登记 `assets`，无需外部 skill） / B SVG 矢量绘图 / C 代码绘图 / D 联网搜索或调用用户指定的工具 / skill。

选项确定后按来源执行：

1. **用户提供的素材**：复制到 `assets/`，保留原文件名；
2. **后期自行补充**：在 `assets` 登记 `{"status": "pending", "caption": "..."}`，构建时生成可见的原生占位框并在报告 `pending_assets` 列出，**不谎称已完成配图**；
3. **SVG 矢量绘图**（流程图、架构图、示意图、图标）：用 `svg diagram` 生成与主题配色一致的 SVG 源 + PNG 渲染双份文件，或用 `svg render` 把已有 SVG（子集）渲染成 PNG，再登记进 `assets`；SVG 作为**资产来源**，幻灯片仍是原生可编辑形状，不把整页压成 SVG；
4. **代码绘图**（Pillow / matplotlib）：数据图、结构图优先自绘，线宽与配色跟主题一致；
5. **联网搜索**：只取授权清晰、可署名的图片，`credit` 写来源与作者；
6. **用户指定的工具 / skill 绘图**：在 `asset-sources.json` 里登记命令模板（`{prompt}` / `{size}` / `{output}`），用 `asset-generate` 调用；本机探测到的技能只是**候选示例**，是否使用由用户决定；
7. **生图模型付费 API**：先列模型与单价，用户同意后再生成，生成后报告实际张数与花费；
8. **不使用配图**：退回纯文字/数据版式，不硬塞图。

每张图都要登记 `path` / `caption` / `credit`，SVG 还可附 `svg` 字段保留矢量源；宽图（截图、流程图）在 `gallery` 里用 `"fit": "contain"` 避免被裁掉。详见 [`references/visual-assets.md`](references/visual-assets.md)。

### 3.2.1 字体系统：先定字体再排版（硬门禁）

**字体是 PPT 的骨架，不是最后一步继承的默认字体。** 版式、配图、动效都做对了，如果字体靠模板默认值或一页混用四五套字体，层级、风格与投影可读性都会塌掉。

动手前必须完成：

1. 跑 `fonts probe` 与 `fonts recommend --style <风格>` 探测本机可用字体并取角色字族 / 字号阶梯；
2. 把「字体偏好」写进需求确认卡并复述（品牌字体 / 按风格推荐 / 用户指定），同时确认标题、正文、等宽字族与字号下限；
3. 全稿用常量统一设置 `latin` 与 `ea` 字族：≤2 个中文字族 + 1 个等宽字族；正文 ≥12pt、任何文字 ≥10.5pt；
4. 成稿跑 `fonts audit "out\final.pptx" [--strict]` 核对字体家族数、字号下限与跨机缺失字体，缺字体须附字体说明或替换为本机可用字族。

```powershell
& $py -X utf8 $cli fonts probe
& $py -X utf8 $cli fonts recommend --style tech
& $py -X utf8 $cli fonts audit "out\final.pptx" --strict
```

风格栈、字号阶梯、误用清单见 [`references/typography.md`](references/typography.md)。

### 3.3 构建原创静态稿

```powershell
& $py -X utf8 $cli original build "out\deck.json" "out\base.pptx" `
  --report "out\original-report.json"
```

`original build` 会逐个文本框估算容量并检查画布边界，报告里给出 `fit_warnings` / `text_overflow_count` / `canvas_overflow_count`（启发式，宁可报警也不静默出框）。要把出框当成错误、并且不写出文件，加 `--fail-on-overflow`。中文按 1em、西文按字形宽度估算，单行只算字面高度，所以它抓的是“装不下”，不是精确排版。

Windows 且已安装 PowerPoint 时，成稿后立即导出真实预览并目检，不能把 `original build` 的几何通过当成视觉完成：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File "$skill\scripts\render_pptx_preview.ps1" `
  -Pptx "out\base.pptx" -OutDir "out\preview" -Pdf "out\preview.pdf"
```

至少看封面、信息最密页和数字或时间轴页。发现孤字、孤标点、空置大卡片或所有页面节奏相同，先改 `deck.json` 再构建，不要把问题推给最终用户。

原创模式自动处理：

- 背景、标题层级、页边距、开放分栏、页码与统一配色；
- 深色封面/章节/引用页与浅色内容页的节奏；
- 内容对象命名（`Title`、`Card 1`、`Metric 1` 等）与静态装饰命名（`Chrome*`、`Decoration*`），方便自动动画跳过页脚和装饰；
- 卡片/指标/时间轴步骤是单个带文字的原生文本框，逻辑单元不会被拆散；视觉层级来自字级、细规则与留白，不靠圆角容器；
- 输出重新打开校验、原子写入与单页内容边界检查。

## 4. 给静态成稿加动画

### 4.0 先决定观众每一刻看什么

编排前先读 [从讲稿到放映的动效设计](references/motion-direction.md)。为关键页写一句分镜，交代首屏保留什么、讲到哪个词触发、视线移向哪里、末帧留下什么。静态图文先排好，再拆出有讲述意义的对象。需要灵感时直接放映根目录 `skill intro.pptx`：48 页 / 946 行原生动画 / 26 种效果名 / 11 页 Morph（91 组同名补间）/ 32 种转场 / 59 行点选触发器 / 11 组行星公转 / 0 行 `path_*`。第 5–11 页看拍点与高难入场，第 13–28 页看四组跨页 Morph 连拍（ORBIT / PRISM / GAUGE / PORTAL），第 30–34 页看五页触发器与揭晓实验（五键信号矩阵 / 三路舞台 / 双幕 / XML 抽屉 / 四象限），第 35–48 页看工艺、学习库、配图、路线与闸门。

**不要再从 203 个效果名或整套模板里临场猜，也不要把整套模板一次性喂进上下文后指望“记住”。** `references/animation-library/` 现在是**两层结构**：

1. **卡片层 `cards/`（优先查）**：51 张逐模板精学卡，每张对应 `templates/library/` 里一个具体具名动画，写清**原理、制作方法、调用场景、样本证据（源路径/代表页/同类可复核页/效果链/时长/触发/方向/风险参数）、原样本与安全改写、常见误用、验收**，并附一份可直接改名运行的 `cards/json/<id>.json` 配方。未能从 OOXML 完整解析的模板会生成诚实的「待人工精学」卡，不凭文件名编造效果。
2. **机制层 `patterns/`（回查上位规律）**：13 条人工精编 + 80 条从 3,750 个路径页全量提取的机制文档（对象动画链、时间结构、Morph 状态、转场和媒体），用于把具体卡片抽象成可迁移做法。

调用顺序是**先命中具体卡片，再按需回查机制**：

```powershell
& $py -X utf8 $cli animations search "图片轮播" --layer card
& $py -X utf8 $cli animations search "四张卡片 依次出现" --layer pattern
& $py -X utf8 $cli animations list --engine morph --layer card
& $py -X utf8 $cli animations show "SS31 图片轮播效果 升级版"
```

`animations search` 返回 `id + [卡片]/[机制] + 引擎 + 文档路径`；`animations show <id>` 会直接打印对应条目的原理、样张页号、对象准备、可改名的制作步骤、场景、误用与验收。人读入口分别是 [`cards/INDEX.md`](references/animation-library/cards/INDEX.md)（逐模板卡）与 [`INDEX.md`](references/animation-library/INDEX.md)（机制索引）；`cards/by-template.json` 把每个源文件映射到卡片/换色别名/排除原因。**每页最多选一个主条目和一个备选**；不要把整套 `.pptx` 或整个参考目录再次塞进上下文。条目库明确区分单页 timing、跨页 Morph、页面转场与媒体命令，并标出旧模板中依赖终点偏移、声音或特定版式、不能直接照搬的做法。

每张卡的配方都是**安全改写版**：`path_*` 已按运动方向换成 `entrance_fly`、超长轮播时长压到 0.4–1.5s、同一对象的 exit/emphasis 行已去重；把 `shape` 改成目标对象名后直接 `lint → rehearse → apply → validate`。每个条目都来自具体的样张页号和可复核结构；“索引里有文档”本身不等于已经在这台机器上看过放映。全量账本在 [`coverage.json`](references/animation-library/coverage.json)，每个源路径页的归类/排除在 `page-map.jsonl`，待确认队列由脚本生成。按文档制作后仍以本节后面的排练、结构校验和目标放映为准。学习与新增条目的方法见 [`references/animation-library/LEARNING.md`](references/animation-library/LEARNING.md)，样张统计与反例见 [`references/animation-library/AUDIT.md`](references/animation-library/AUDIT.md)。

- **先找静止的参照。** 比较时保留坐标轴、单位和基准。讲解局部时保留全貌。标题已交代判断时直接显示，只有需要推导或猜测的答案才留到最后。
- **动作服从内容。** 表示顺序时让线抵达节点再出现说明。表示同一物体的状态变化时优先在相邻页配对。一个时刻只让一处需要阅读的新信息抢占视线。
- **按演讲者的停顿切分。** 自动节奏留给连续演示，现场问答留给单击。给翻页笔使用者保留普通单击路线。若观众对大幅移动敏感，改用静态对照、简短淡入和手动翻页。
- **检查中间状态。** 看首屏、动作中途、末帧和回退后的画面。若只看静态预览，容易漏掉空屏、路径穿字、遮挡触发器或 Morph 后闪回。

无论来自模板还是原创模式，都先得到 `out\base.pptx`。**用户要求动效或任务本身要展示动效时才继续**；只要静态稿就交付 `base.pptx`。

### 4.1 自动生成可编辑的动画计划

```powershell
& $py -X utf8 $cli auto-plan "out\base.pptx" "out\motion.json" `
  --profile business --beats click
```

`--beats auto`（默认）输出一条自动时间线；`--beats click` 把**每一拍写成一次点击**（拍首行 `on-click`、`delay_ms: 0`，同拍部件 `with-previous` 相对偏移），适合配合讲稿逐句讲解。摘要里的 `beats` 是每页拍数，`lint` 是对生成结果的自检（`warn_count` 应为 0）。

| profile | 风格 | 每页预算 | 错峰 | 起拍 `lead_ms` | 拍间隔 `beat_ms` |
|---|---|---:|---:|---:|---:|
| `calm` | 正式汇报、答辩 | 4 对象 | 140ms | 520 | 700 |
| `business` | 商务提案、复盘（默认） | 5 对象 | 120ms | 500 | 620 |
| `teaching` | 教学、分步讲解 | 6 对象 | 140ms | 500 | 760 |
| `showcase` | 发布、创意、自动演出 | 7 对象 | 100ms | 450 | 520 |
| `commercial` | 商业模板风、快节奏图文 | 8 对象 | 150ms | 450 | 560 |
| `cinematic` | 高级 keynote、电影感宣讲 | 5 拍点 | 250ms | 600 | 820 |

`lead_ms` / `beat_ms` 是**语义拍**的节拍：第 n 拍延迟 = `lead_ms + (n − 1) × beat_ms`，同级拍间隔必须相等。页眉永远第一拍，内容拍起点不早于页眉落定（`lead_ms = max(profile.lead_ms, 页眉结束 − 150ms)`）。

前五档按对象类型选入场：文字 `entrance_fade`，图片/图表 `entrance_fly`（按所在侧从该侧飞入：左侧对象 `left`、右侧对象 `right`、居中 `down`，0.65–0.75s 减速），最大内容块作为主对象在 `showcase`/`commercial` 用 `entrance_zoom`（0.75s）；`commercial` 额外贴近 500 页模板的 0.5s 文本淡入 + 0.75s 视觉飞入 + 150ms 错峰。**全部是入场效果，播放结束回到版式原位；auto-plan 不再输出 `path_*` 作为“落位”**（预设运动路径会停在 25% 偏移处，破坏静态版式）。转场用克制 `fade`。`cinematic` 以横向 band 为单位编排：同行对象整组同时慢淡入（0.8–0.9s、缓出），不生成路径与缩放，同类内容超预算时整体保持静态只动标题。已有对象动画的页默认保留，只补转场；含音视频 timing 的页跳过。`--replace-existing` 才重写已有动画。常用选项：`--slides 2,4-6` 只编排指定页；`--transition preserve` 保留已有转场（默认 `fade`）。`--transition morph` 自动配对相邻页的 `Title`/`Kicker`（改名 `!!title`/`!!kicker`）并写 Morph 转场，配对对象自动跳过入场动画，推荐与 `cinematic` 搭配，机制详见 [`references/auto-motion-profiles.md`](references/auto-motion-profiles.md) 2.2 节。

**语义化版式有专属编排**（优先于通用规则，摘要里会标 `semantic-*`）：

| 版式 | 编排 | 关键参数 |
|---|---|---|
| 页眉（每页） | `Section Number` / `Decoration Section Divider` / `Kicker` / `Title` / `Subtitle` / `Meta` 全部 `with-previous` 先落定，分隔线 `wipe` `up` | 部件间 0–260ms 微差；内容拍起点不早于页眉结束 |
| `timeline` | 轴线 `entrance_wipe`（`direction: left` = **从左向右生长**，已用 PowerPoint 导出视频实测）→ 节点 `entrance_zoom` → 圆点 `entrance_fade` → 步骤 `entrance_rise_up`（节点 +130ms） | 轴线 450ms 起、时长 0.45s × (节点数 − 1)；节点间隔 = 轴线时长 / (节点数 − 1) |
| `hero-image` | 整幅图 `entrance_fade` 0.8s（**不要用 zoom**：从中心放大时前 1 秒几乎是空页）+ 遮罩同拍淡入 + 图注淡入 | 图注 200ms |
| `gallery` | 每张图 `entrance_zoom` 0.65s，间隔 150ms；图注晚 120ms 淡入 | 起始 300ms |
| `image-split` | 配图按所在半区 `entrance_fly`（左半区 `left`、右半区 `right`），图注 450ms 淡入，随后 `Point N` 一拍一个 | 减速 0.5；条目起拍 = `lead_ms + 200` |
| `agenda` / `bullets` / `cards` / `metrics` | `semantic-parallel`：一拍一个条目，规则线 `wipe` `left` 领拍、正文晚 60ms；`Takeaway` 单独最后一拍 | 条目 `entrance_rise_up` 0.55s，`Metric` 用 `entrance_zoom` 0.55s；间隔 = `beat_ms` |
| `two-column` | `semantic-columns`：左栏 `wipe` `left` → 右栏 `wipe` `right`，各带自己的 `Decoration Column Rule N` | 间隔 = `beat_ms` |
| `comparison` | `semantic-comparison`：左右栏之后分隔线 `wipe` `up` → `VS` `entrance_zoom` | `VS` 晚 120ms |
| `theme-gallery` | `semantic-theme-gallery`：每套主题的全部部件同拍 `entrance_rise_up`，整套不拆 | 间隔 = `beat_ms` |

这些行由语义规划器生成，已经在 `motion.json` 里；需要改节奏时直接改对应 `delay_ms` / `duration`，不要删掉轴线那一行。语义规划器没用到的对象（未命名的图注、补充块）交给通用规则，起点排在语义拍之后，不会抢在证据前面。

**方向是来源边，不是运动方向**：`left` = 从左边缘外进来 / 从左边开始生长，`right` = 从右，`up` = 从上，`down` = 从下（PowerPoint 界面里的 “From Left / From Right / From Top / From Bottom” 同义）。想“从左向右生长”的轴线和规则线写 `direction: left`；居中的图片从下方升起写 `direction: down`。已用 PowerPoint COM 导出视频逐帧实测 8 个用例，映射表见 [`references/semantic-motion.md`](references/semantic-motion.md) 第 6 节。

**选效果之前先读 [`references/semantic-motion.md`](references/semantic-motion.md)**：那里有“意图 → 效果”决策表（并列 / 先后 / 对比 / 强调 / 因果 / 指标 / 氛围 / 收束）、拍点规则、一次点击写成一拍的 JSON 写法、方向实测表和常见反模式。核心是**语义决定效果**：并列必须同效果、同时长、等间隔；对照阅读可同时呈现两边，分别讲解时才分侧展开。新增结论在证据之后揭示。纯装饰保持静止。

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

节奏基线：标题 0.4–0.5s，普通组 0.45–0.75s，主视觉 0.8–1.5s；错峰 100–300ms；同一目标确实要复合时，让入场淡入与缩放共享同一 `delay_ms`（并确认 `effect_options` 支持）。`path_*` 会停在终点偏移、不是入场落位，尽量改用 `entrance_fly/zoom/rise_up`；跨页轮播用 Morph（详见 [`references/auto-motion-profiles.md`](references/auto-motion-profiles.md) 2.4 节与 [`references/motion-cookbook.md`](references/motion-cookbook.md) 配方 J）。配方见 [`references/motion-cookbook.md`](references/motion-cookbook.md)。

**手写时按拍写，不要按对象写；更要克制点击次数（硬规则）**：**每页主序列 ≤ 2 次点击，默认 1 次点击**——第一下触发后，其余动画用 PowerPoint 的「与上一动画同时」（`with-previous`）做同拍微差、「在上一动画后」（`after-previous`）做按序接力，让整页自动依次展开。不要把每个要点、每张卡片、每个组件都写成单独一次 `on-click`：一页点五六下会打断叙事、让演讲者忙于翻页而不是讲解。

- 一拍 = 一个意思单元；同拍内部用 `with-previous` + 递增 `delay_ms`（部件之间 ≤120ms 微差），整套部件一起浮现；
- 单元之间要「先 A 后 B」自动播放时，用 `after-previous` 串接，不额外要点击；
- 只有**讲稿明确需要停顿**、或**按钮交互** `trigger_shape` 才允许额外 `on-click`（全页上限 2 次，交互按钮不计入主序列预算）；
- `on-click` 会开启新的点击组、组内时间从 0 重新计算（见 `scripts/pptx_animations.py` 的 `_build_mixed_main_steps` / `_main_target_offsets`）；同一拍里的部件不要写 `after-previous`，那会把一个意思单元拆成两段；
- `auto-plan --beats auto`（默认）已生成自动按序时间线；`--beats click`（每拍一次点击）**只在用户明确要求逐句控场时使用**；
- `lint` 的 `click-budget` 会在主序列点击 > 2 时给出提示，`rehearse` 用 `主序列单击 N 次` 显示每页点击数，交付前逐页核对。完整写法、决策表与反模式见 [`references/semantic-motion.md`](references/semantic-motion.md)。

**用既有 PPT 做动效时，以下三类结构禁止用几何聚类（按 y 分组 / 面积判定）自动推断，必须逐项显式分组**：

1. **同排不同组**：宫格卡片里的序号 `01–06` 处在同一水平线上但它们属于不同卡片，按 y 分组会让六个序号先一起出现、卡片还没到；
2. **行距极小的连排文本**：诗词、歌词、要点行距常只有 0.1in，小于分组容差，会被并成一拍整块蹦出；
3. **整块卡片**：底板 + 序号 + 标题 + 说明必须作为一个整体同拍，不能把底板判成底图、也不能把说明拆到下一拍。

判定办法很简单：先把 `scaffold` 的对象列表按「阅读顺序」抄成一张**拍 → 对象**草表，人工过一遍再写 `effects`；靠几何阈值猜分组，改一版就会发现一批页面「不如上一版」。

### 4.3 排练、写入并验证

先用 `rehearse` 生成按触发事件分组的排练表。给出计划时，它在临时副本上写入并回读，不改原稿。省略计划时直接读取成稿。组内起止时刻按毫秒显示，已计入反转及重复播放，转场、现场等待和媒体时长另计。若排练表提示有自动换页，检查是否会打断互动。需要保留转场并取消旧计时时，在该页加入 `"transition": {"effect":"preserve","advance_mode":"click"}`。

```powershell
& $py -X utf8 $cli lint "out\base.pptx" "out\motion.json"
& $py -X utf8 $cli rehearse "out\base.pptx" "out\motion.json"
& $py -X utf8 $cli apply "out\base.pptx" "out\motion.json" `
  "out\final.pptx" --report "out\motion-report.json"
& $py -X utf8 $cli rehearse "out\final.pptx" --slides 1 --json
& $py -X utf8 $cli validate "out\final.pptx"
& $py -X utf8 $cli validate "out\final.pptx" --require-animation
```

`apply` 只修改 spec 指定页，其它 ZIP 条目按字节保留；会检测媒体 timing、形状快照、`cTn@id` 唯一性、目标 `spid` 与语义回读。默认拒绝覆盖输入，`--in-place` 才允许原地更新。
`validate --require-animation` 在当前选中页没有任何可读对象动画行时返回失败；用于自介绍、showcase、发布会等“展示动效本身就是任务内容”的成稿。普通静态稿仍用不带该开关的校验。

### 4.4 动效 lint：按语义规则查计划

```powershell
& $py -X utf8 $cli lint "out\base.pptx" "out\motion.json"
& $py -X utf8 $cli lint "out\base.pptx" "out\motion.json" --json
```

`lint` 读成稿的形状几何和 spec 的行，逐页检查 [`references/semantic-motion.md`](references/semantic-motion.md) 里的硬规则；有 `warn` 时返回码为 1：

| 规则 | 触发条件 |
|---|---|
| `path-as-entrance` | 出现 `path_*` 行 |
| `emphasis-on-entrance` / `emphasis-overuse` | 同一对象既入场又叠强调；一页超过 2 行强调 |
| `peer-effect-mismatch` / `peer-duration-mismatch` | 同级对象（`Card N` / `Point N` / `Media N` 等）效果或时长不一致 |
| `peer-simultaneous` / `peer-gap-mismatch` / `peer-order` | 同一计时起点下，同级对象几乎同时出现、间隔不均或顺序与编号相反。独立点击之间不推算时差 |
| `beat-count` | 内容拍超过 5 拍（页眉拍不计） |
| `mixed-effects` | 通用规则对象混用超过 2 种入场效果（语义版式对象各有用法，不计入） |
| `direction-mismatch` | 竖向对象用 `left`/`right` 擦除、横向对象用 `up`/`down`；或对象从对侧飞入横穿整页 |
| `header-not-first` / `conclusion-not-last` | 内容早于页眉；结论 / VS 早于它所依据的证据 |
| `notes-beat-mismatch`（info） | 讲稿句数与动画拍数不一致 |

`auto-plan` 会对自己生成的计划跑同一套检查并写进摘要（`lint.warn_count`），所以生成后先看这一项，再 `apply`。

### 4.5 视觉工艺审计与一键验收

`validate` 查 OOXML 结构、`lint` 查动效语义，但两者都过仍可能出「字挤爆文本框 / 浅底白字 / 卡片贴死 / 细线穿正文」。`visual-audit` 直接读 PPTX 原生形状，按 9 条建议性规则补这一层（规则、阈值与降误报机制见 [`references/visual-audit.md`](references/visual-audit.md)）：

```powershell
& $py -X utf8 $cli visual-audit "out\final.pptx"
& $py -X utf8 $cli visual-audit "out\final.pptx" --slides 1,4-6 --strict --json
```

`quick-verify` 把 `lint → rehearse → apply → validate → visual-audit → 原子发布` 串成一条命令；动效计划先写临时草稿，只有校验全过才发布到 `--output`，覆盖已有终稿前自动备份到 `backup/`。`publish-draft` 则是草稿的发布前把关（只做 `validate` + `visual-audit` + 可选预览 + 原子发布）：

```powershell
& $py -X utf8 $cli quick-verify "out\base.pptx" --spec "out\motion.json" `
  "out\final.pptx" --strict --report "out\verify-report.json" `
  --preview-dir "out\preview"
& $py -X utf8 $cli publish-draft "out\draft.pptx" "out\final.pptx" --strict --overwrite
```

`--preview-dir` 仅在 Windows + PowerPoint COM 环境导出 PDF/PNG，否则报告标 `skipped` 不阻断；`--strict` 才把 motion lint 与视觉 warn 变成硬阻断。建议性审计不能替代 PowerPoint 放映验收。

## 5. 路线 C：已有 PPT 只做动画

```powershell
& $py -X utf8 $cli inspect "existing.pptx"
& $py -X utf8 $cli scaffold "existing.pptx" "motion.json" --slides 2,4-6
# 逐页抄「拍 → 对象」草表并人工确认分组，再编辑 motion.json
& $py -X utf8 $cli rehearse "existing.pptx" "motion.json" --slides 2,4-6
& $py -X utf8 $cli apply "existing.pptx" "motion.json" "existing-motion.pptx"
& $py -X utf8 $cli validate "existing-motion.pptx"
```

标准动作是 **inspect → scaffold → 打印「拍 → 对象」草表 → 显式分组 → apply → validate → 放映**。既有 PPT 的形状名多半是 `文本框 311` 这种自动命名，拿不到语义，所以分组靠人看草表，不靠几何阈值；宫格、诗词、整卡三类必须逐页确认。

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
scripts/original_decks.py    原创主题与 16 版式生成器（含 4 种配图版式与素材清单）
scripts/render_pptx_preview.ps1  可选：用 Windows PowerPoint COM 导出 PDF 与逐页 PNG
scripts/make_contact_sheet.py    可选：把逐页 PNG 拼成一张带页码的对照图（需要 Pillow）
scripts/pptx_animations.py   203 原生对象预设、timing 写入/读回（来自 ppt-master，MIT）
scripts/pptx_transitions.py  48 原生转场、Morph/MCE（来自 ppt-master，MIT）
scripts/pptx_sounds.py       音效文件完整性校验（WAV 用标准库，其它格式需 ffprobe；CLI 暂不开放声音写入）
scripts/pptx_animation_presets.json
scripts/pptx_visual_audit.py  9 条建议性视觉工艺审计（溢出/对比度/间距/线/字号）
scripts/animation_library.py 动画制作库的读取、校验、别名与意图搜索
scripts/animation_corpus.py  全量扫描 PPTX 路径/页面/Morph 边并生成结构账本
scripts/build_animation_library.py  从全量账本生成逐页映射、机制文档、索引与覆盖率
scripts/build_animation_cards.py  从语料库生成逐模板精学卡（md + 安全配方 json）并合并索引
scripts/asset_sources.py     可移植配图来源探测、询问话术与用户自定义绘图工具桥接
scripts/svg_assets.py        SVG 矢量图示模板与子集渲染（SVG + PNG 双份资产）
scripts/reference_deck.py    参考 PPT 深度解剖（结构/图层/动画/逻辑）与先备份原位模仿
templates/library/           可选：自备/外部模板包目录（仓库不内置第三方模板素材）
templates/original-deck-example.json
templates/motion-recipes.json
templates/demo-original-motion.pptx
references/animation-library/  144 篇制作文档（51 张逐模板卡 + 93 篇机制）、逐页映射、覆盖率、索引、来源审计与学习规范
tests/selftest.py            动画结构自测
tests/test_deck_workflow.py  模板/原创/用户模板/自动动画端到端测试
tests/test_skill_assets.py   文档链接/模板完整性/注册表/doctor 一致性测试
tests/test_visual_audit.py   视觉审计规则、一键验收、备份发布测试
tests/test_asset_sources.py  配图来源、SVG 资产与 pending 占位测试
tests/test_reference_deck.py 参考 PPT 解剖、备份与原位模仿测试
```

`motion_ppt.py` 子命令：

```text
doctor [--library DIR] [--json]
templates list|show|extract
edits scaffold
build
original list|preview|scaffold|lint|build
auto-plan
inspect|scaffold|lint|rehearse|apply|validate
visual-audit|quick-verify|publish-draft
effects|transitions
animations list|search|show [--layer card|pattern]
asset-sources [--json]
svg presets|diagram|render
asset-generate <tool_id> <prompt> <output> [--config asset-sources.json]
imitate analyze <pptx> [--json] [--out JSON] [--report MD]
imitate backup <pptx> [--backup-dir DIR]
imitate build <pptx> <edits.json> [--in-place | --output PATH] [--backup-dir DIR] [--strict] [--allow-animation-loss]
```

`--version` 打印技能版本号。

依赖：Python 3.10+、`lxml`、`python-pptx>=1.0`（`templates` / `edits` / `build` / `original` 命令需要 python-pptx；纯动画读取/写入只用 lxml）。

## 7. 按任务查阅参考

- 需求沟通与确认：提问原则、需求确认清单与确认卡、三阶段确认门、必须停下来问的硬门、场景话术、交付回访：
  [`references/user-communication.md`](references/user-communication.md)
- 内容与叙事：沟通契约、五种叙事骨架、素材→大纲、页数节奏与版式映射、讲稿与拍点、设计黄金法则、交付前质检：
  [`references/content-and-narrative.md`](references/content-and-narrative.md)
- 模板选择、换字、容量与用户自带模板：
  [`references/templates-and-composition.md`](references/templates-and-composition.md)
- 参考 PPT 深度解剖、模仿蓝图与先备份原位修改：
  [`references/reference-imitation.md`](references/reference-imitation.md)
- 无模板原创主题、16 版式与 `deck.json`：
  [`references/original-design.md`](references/original-design.md)
- 配图管线、素材清单与来源标注：
  [`references/visual-assets.md`](references/visual-assets.md)
- 字体系统、风格搭配、字号阶梯与跨机审计：
  [`references/typography.md`](references/typography.md)
- 自动动画计划档位与审阅：
  [`references/auto-motion-profiles.md`](references/auto-motion-profiles.md)
- 素材学习图谱与优先级：
  [`references/animation-atlas.md`](references/animation-atlas.md)
- 逐模板动画精学卡（优先查：原理、制作方法、调用场景、样本证据、安全配方）：
  [`references/animation-library/cards/INDEX.md`](references/animation-library/cards/INDEX.md)
- 上位机制动画库、意图索引、原理与制作步骤：
  [`references/animation-library/INDEX.md`](references/animation-library/INDEX.md)
- 视觉工艺审计、排版分布与一键验收/备份发布：
  [`references/visual-audit.md`](references/visual-audit.md)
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
- **环境自检**：`doctor` 一次性检查 Python、lxml、python-pptx、203 预设、48 转场、9 条视觉审计规则、动画制作库、配图来源探测、模板库（可缺失，标 WARN/PASS 说明）与示例 spec，退出码 0 才代表环境就绪；
- **先沟通再动手**：动手前先确认听众、目标、场合与时长、交付形态（是否要动画）、素材、视觉方向、**字体偏好**与播放环境，并复述「需求确认卡」；主题/模板未选、是否要动画未讲清、缺关键数据、配图来源未问、生图付费、覆盖文件时必须停下来问，不要替用户决定；详见 [`references/user-communication.md`](references/user-communication.md)；
- **主题必须问**：原创路线没有默认主题。先 `original preview` 出六套样张并让用户选，再写 `deck.json`；`original scaffold` 缺 `--theme` 会直接失败，`original build` 遇到无主题 spec 也会报错。全稿混排时每页都要写 `theme`；
- **配图是硬门禁，先探测、先询问、再排版**：配图承担视觉锚点与信息层次，纯原生形状堆砌的成稿不合格；`asset-sources` 探测当前环境后**必须向用户询问组 A / 组 B 并复述确认**（含素材路径），未获答复不得替用户选来源、不得直接跳过配图；只有用户明确选「不使用配图」才允许零图片稿；每张图登记 `path` / `caption` / `credit`，SVG 附 `svg` 源路径；付费生图前先确认模型与单价，绝不硬编码某个用户的 skill/API 路径；
- **字体系统硬门禁**：排版前先 `fonts probe` / `fonts recommend` 并复述确认，≤2 个中文字族 + 1 个等宽字族、正文 ≥12pt、任何文字 ≥10.5pt，成稿跑 `fonts audit --strict`；零字体决策、混用过多字族或跨机缺字体未声明均不合格；
- **点击预算硬规则**：每页主序列 ≤2 次点击（默认 1 次），其余用 `with-previous`（与上一动画同时）/ `after-previous`（在上一动画后）自动按序播放；只有讲稿停顿或 `trigger_shape` 交互按钮例外，`--beats click` 仅在用户明确要求逐句控场时使用；
- **静态交付边界**：用户只要静态成稿时，不自动追加动画；
- **跑位安全**：`path_up/down/left/right` 等运动路径会把对象留在偏移后的终点，不适合当“上浮落位”；落位用 `entrance_rise_up` / `entrance_fly` / `entrance_zoom` 等真正入场效果，跨页连续变化用 Morph；
- **强调不叠行**：不要给已有入场的对象随手追加第二行 `emphasis_grow_shrink`（动画窗格会出现同名重复行，看起来像退出）；只在需要呼吸/聚焦节奏且不抢拍时才加；
- **配套组件随文本**：给一段文本加入场动画前，先看它**周围的配套组件**——卡片底板、圆角色块、序号圆牌、图标、引号、装饰线框。这些组件若不跟着一起动，就会出现「其他组件固定在那儿等文本」的观感：框先出来、字几秒后才落进去。凡承载该文本的配套组件，必须与它用同一个触发事件、相同的组内起点同拍入场；只有整屏底图、页脚、页码、纯分隔线才算真装饰。**不要按「有没有文字 / 尺寸大小」过滤对象**：0.08in 的小圆点、0.14in 宽的数字序号都是条目的一部分，被过滤掉就会变成「序号先上屏、文字后到」。`auto-plan` 只编排内容对象，用既有 PPT 做动效时**必须先按配套组件归并一次**：把每段文本与它周围该一起动的组件配成一组，再写 `effects`；
- **底图判定收紧**：只有**整页出血**（≥75% 面积或四边贴满、无留白）才算「随页面出现」的底图。卡片底板、说明条底板、色块面板哪怕占 15%–30% 面积，也是**配套组件**，必须跟着它上面的文字同拍；把卡片底板当底图会让整页出现「框先亮、字后到」；
- **并列一致性**：同一组并列条目（目录项、卡片、时间线节点）要么全部有动画、要么全部没有，效果/时长/间隔统一；条目前的序号属于该条目，不能单独固定或单独入场；
- **整页替换语义**：`effects` 数组重写整页对象 timing，不隐式追加；
- **媒体保护**：检测到 audio/video/cmd timing 时拒绝覆盖；
- **源文件保护**：`build` / `original` / `apply` 默认都不覆盖输入；
- **无声音打包**：spec 不开放 `sound`，需要音画结合时先在 PowerPoint 中配置音频；
- **无重复模板页**：`selected_slides` 每页最多一次；
- **Morph 版本**：PowerPoint 2019/M365 原生，旧版可能走 fade Fallback；WPS/Keynote/网页端需单独验收；
- **结构验证 ≠ 视觉验收**：OOXML、包结构和几何通过后，仍要区分“文件结构正确”和“目标软件真实表现正确”。目标环境若有 PowerPoint COM，就导出 PDF/PNG 逐页检查换行、孤字、对比度与版式；再在 PowerPoint 中打开、查看动画窗格并放映，确认没有“修复”提示、占位词、溢出、闪烁或节奏错误。没有桌面渲染条件时必须明确交付尚未完成视觉验收；
- **先查逐模板动画卡，再回查机制文档**：用户要对象动画、转盘、时间轴、图库、Morph 或开场揭示时，先用 `animations search/list/show --layer card` 命中 `references/animation-library/cards/*.md` 与其 `cards/json/*.json` 配方；需要抽象规律或卡片未覆盖时再 `--layer pattern` 查 `patterns/*.md`。`timing=0` 的页可能是 Morph 动画，不能据此判定静态；旧样张里的保持型路径、声音和特定图层顺序只属原版式，普通成稿采用文档中的安全复刻；
- **版权**：仓库不随附 Gorden 模板素材；如需使用请从上游 GordenPPTSkill 本地加载，仍受“仅供个人学习研究、禁止商业使用/二次分发”约束；ppt-master 与 Gorden 源码按 MIT 归属，详见 `THIRD_PARTY_NOTICES.md`、`LICENSE-ppt-master.txt`、`LICENSE-GordenPPTSkill.txt`。

交付前最少自检：

0. **配图门禁**：已跑 `asset-sources`、已向用户询问并复述配图来源；成品中每页有图或有可见 `pending` 占位框，或用户明确选了「不使用配图」；每张图在 `assets` 清单（或交付说明）中有 `path` / `caption` / `credit`；**零图片且无「用户明确不要图」记录时不得交付**；
1. 原创路线先跑 `original lint "out\deck.json"` 无 `warn`；`build --strict` 或 `original build` 成功，报告无 `_todo`、无未填槽；
2. **写入动画前**用 `rehearse` 逐页核对触发事件、起止时刻和对象分组，确认每拍的成员是同一个意思单元、并列条目无一漏项；宫格、诗词、整卡这三类结构必须逐页人工确认，不能只看汇总行数；
3. 若加动画：`apply` 报告的 `effects_written` 与 spec 相符，`validate` 输出 `OK`；
4. 用 `inspect final.pptx --slides ...` 抽查关键页的动画行与触发器，确认**每段文本与它周围的配套组件（底板/序号/图标）是同一个触发事件且起点相同**、并列条目没有漏项；
5. 跑 `visual-audit "out\final.pptx"` 看溢出、对比度、窄缝、穿字与字号分布；有 `warn` 时先改 `deck.json` 或版式再重建，或用 `quick-verify --strict` 阻断发布；
6. 在目标 PowerPoint/WPS 中打开并放映验收（结构校验 ≠ 视觉验收 ≠ 建议性审计）；
7. 若用了动画制作库，交付前回看条目里的“常见误用”和“验收”两节；Morph 条目还要逐对检查相邻状态的 `!!key`、对象类型和旋转方向。

## 9. 快速故障表

| 情况 | 处理 |
|---|---|
| 换机器/换 Python 后报导入错误 | 先跑 `doctor`，按 `FAIL` 项安装依赖或修路径 |
| 模板 show 太长 | 加 `--slides` 只看目标页；或 `--json` 交脚本处理 |
| `build --strict` 报未填槽 | 补齐 `edits`，或加 `--allow-partial` 临时放行 |
| 文本偏长 | 重写得更精炼或换版式；不要缩小字号或加省略号 |
| 用户模板角色判断不准 | 直接看 `templates show --json` 的 slot/current_text，必要时 `templates extract` 后手改 `detail.json` |
| 没有合适模板 | 走 `original`；不要硬套不匹配的模板 |
| 成稿一张配图都没有 | 先查是否问过用户配图来源；没问就是流程违规，补问并按 `assets` 清单补齐图片或 `pending` 占位，不得用「纯矢量更利落」事后合理化 |
| `templates list` 为空 | 仓库不内置模板；加 `--library "<GordenPPTSkill 目录>\templates"` 或设 `MOTION_PPT_TEMPLATE_LIBRARIES`，再或走 `original` / 用户模板 |
| 自动动画选中了装饰/页脚 | 检查形状名；`Chrome*`/`Decoration*` 会自动跳过，否则从 spec 删除对应行 |
| 同名形状 | 用 `inspect` 查 `shape_id` |
| 画面中途跳位 | 查路径终点及重复入口。需要停在原位时去掉路径，改用入场效果 |
| 点击按钮却翻页 | 检查 `trigger_shape` 与目标不同，且该行 `trigger=on-click` |
| Morph 只淡化 | 查两端 OOXML 类型、`!!key` 唯一性、PowerPoint 版本 |
| 有媒体 timing 被拒 | 保留该页原 timing，不写 `effects`，或另行处理媒体 |
| WPS 节奏不同 | 改用 fade/fly/zoom/wipe、简单路径与触发，并在 WPS 实测 |
