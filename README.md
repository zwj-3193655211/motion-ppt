# motion-ppt

一个完整的本地 PPT 技能：**用模板或原创设计生成/编辑 PowerPoint，并制作 PowerPoint 原生动画与 Morph 转场**。

它不是只能“给已有 PPT 加动画”的插件。现在三条路线都已打通：

1. **指定模板**：外部模板库（如本地 GordenPPTSkill 的 21 套，通过 `--library` 加载；**仓库不随附第三方模板素材**）或用户自带 `.pptx` 模板；选页、换字、更新原生图表、容量提示；
1a. **模仿参考 PPT**：先 `imitate analyze` 读懂结构、图层关系、动画效果与逻辑流，再按模仿蓝图生成新副本；用户要求直接改原稿时，必须先做 SHA256 校验备份再写回；
2. **不用模板**：先用 `original preview` 出 6 套主题样张让用户选定主题（没有默认主题），再用 16 种语义版式（含 4 种配图版式）生成统一、克制、可编辑的 16:9 静态稿；配图可来自生图模型、网络检索、用户素材、代码绘制或其它 skill / MCP；
3. **只做动画**：对任何已有 `.pptx` 审计、自动生成计划、手工编排并写回原生 `p:timing` / 转场。

所有路线最终都可接同一套动画引擎：203 个原生对象预设、48 个转场（含 Morph）、路径、错峰、循环和点击触发。

**配图是硬门禁，不是可选装饰**：整份稿子零图片、全靠原生形状堆砌会像模板说明书，默认视为不合格交付；必须先跑 `asset-sources` 探测、再向用户询问组 A/B 并复述确认，只有用户明确选「不使用配图」才允许零图稿。来源**可移植、不绑定特定用户或 agent**：探测本机可用能力（SVG 图示、代码绘图、已安装绘图 skill、自定义命令），再询问用户配图来源与素材路径（不使用 / 前期提供 / 后期补充占位 / SVG 矢量 / 代码 / 联网 / 指定工具或 skill / agent 自带绘图）；探测到的绘图 skill 只是候选，不得未经同意直接调用。SVG 作为矢量图示资产纳入，页面仍为原生可编辑形状：

```powershell
& $py -X utf8 $cli asset-sources
& $py -X utf8 $cli svg diagram flow "out\spec.json" "assets\svg" --register "out\deck.json" --asset-id pipeline
```

**字体是 PPT 的骨架，同样是硬门禁**：排版前先跑 `fonts probe` 探测本机可用字族、跑 `fonts recommend --style <风格>` 拿到「标题/正文/衬线/西文/等宽」角色与字号阶梯，把字体偏好写进需求确认卡；全稿用常量同时指定 `<a:latin>` 与 `<a:ea>`，≤2 个中文字族 + 1 个等宽字族、正文 ≥12pt、任何文字 ≥10.5pt，成稿跑 `fonts audit --strict`。

```powershell
& $py -X utf8 $cli fonts probe
& $py -X utf8 $cli fonts recommend --style tech        # tech|business|academic|government|creative
& $py -X utf8 $cli fonts audit "out\final.pptx" --strict
```

**点击预算硬规则**：每页主序列 ≤ 2 次点击、默认 1 次；第一下触发后其余动画用「与上一动画同时」（`with-previous`）做同拍微差、「在上一动画后」（`after-previous`）按序接力自动展开，不要把每个要点都写成单独 `on-click`（仅讲稿停顿或 `trigger_shape` 交互按钮例外）。

制作具体动效前先查**逐模板动画精学卡**，再按需回查上位机制文档，不再把整套大模板一次性塞进上下文临场猜效果：

```powershell
$py = "C:\Python313\python.exe"
$cli = "<本 SKILL.md 所在目录>\scripts\motion_ppt.py"
& $py -X utf8 $cli animations search "图片轮播" --layer card
& $py -X utf8 $cli animations search "四张卡片 依次出现" --layer pattern
& $py -X utf8 $cli animations list --engine morph --layer card
& $py -X utf8 $cli animations show "SS31 图片轮播效果 升级版"
```

[`cards/INDEX.md`](references/animation-library/cards/INDEX.md) 收录 51 张逐模板精学卡：每张对应一个具名动画模板，写清原理、制作方法、调用场景、样本证据与安全改写，并附可直接改名运行的 `cards/json/<id>.json` 配方；未能从 OOXML 完整解析的模板给「待人工精学」卡，不凭文件名编造。机制层 [`INDEX.md`](references/animation-library/INDEX.md) 包含 13 条人工精编和 80 条全量生成机制：对象动画链、时间结构、点击状态机、Morph 状态、转场和媒体分开记录。3,750 个源路径页全部进入 `page-map.jsonl`，每页只有“已归类、明确排除、待确认”三种状态；`review-queue.jsonl` 为空表示本轮规则闭环。机器检索由 `animations search/list/show` 完成，后续新增样张按 [`LEARNING.md`](references/animation-library/LEARNING.md) 的循环学习流程扩库。

## 安装依赖

Python 3.10+：

```powershell
C:\Python313\python.exe -m pip install -r requirements.txt
```

## 路线 1A：从模板库做一份带原生动画的 PPT

> 模板库需自备：仓库不随附 Gorden 模板包。可把 `--library` 指向本地 `GordenPPTSkill\templates`（完整 21 套），或设置环境变量 `MOTION_PPT_TEMPLATE_LIBRARIES`（Windows 用 `;` 分隔）；没有模板库时可直接走路线 1B 或使用用户自带 `.pptx`。

```powershell
$py = "C:\Python313\python.exe"
$skill = "C:\Users\31936\.agents\skills\motion-ppt"   # 本仓库/技能目录
$cli = "$skill\scripts\motion_ppt.py"
$lib = "<GordenPPTSkill 目录>\templates"               # 例：C:\Users\31936\.agents\skills\GordenPPTSkill\templates

& $py -X utf8 $cli doctor              # 环境/依赖/模板库自检，退出码 0 再继续
& $py -X utf8 $cli templates list --library $lib
& $py -X utf8 $cli templates show minimal-business-summary --slides 1,2,4,16 --library $lib
& $py -X utf8 $cli edits scaffold minimal-business-summary `
  "out\edits.json" --slides 1,2,4,16 --library $lib
# 填写 edits.json 的 new_text，删掉 _todo
& $py -X utf8 $cli build minimal-business-summary `
  "out\edits.json" "out\base.pptx" --strict --library $lib --report "out\build-report.json"
& $py -X utf8 $cli auto-plan "out\base.pptx" "out\motion.json" --profile business
# 审阅 motion.json 后可修改
& $py -X utf8 $cli apply "out\base.pptx" "out\motion.json" "out\final.pptx"
& $py -X utf8 $cli validate "out\final.pptx"
```

用户自带模板时，把 slug 换成 `.pptx` 路径即可，不需要模板库：

```powershell
& $py -X utf8 $cli edits scaffold "D:\deck\我的模板.pptx" "out\edits.json" --slides 1-6
& $py -X utf8 $cli build "D:\deck\我的模板.pptx" "out\edits.json" "out\base.pptx" --strict
```

也可以把用户模板打包成复用模板包：

```powershell
& $py -X utf8 $cli templates extract "D:\deck\我的模板.pptx" `
  "D:\templates\my-pack" --slug my-pack --name "我的模板"
& $py -X utf8 $cli build my-pack "out\edits.json" "out\base.pptx" `
  --library "D:\templates" --strict
```

## 路线 1A2：先解剖再模仿参考 PPT（原位修改前必须备份）

```powershell
& $py -X utf8 $cli imitate analyze "D:\deck\参考稿.pptx" `
  --report "out\anatomy.md" --out "out\anatomy.json"
& $py -X utf8 $cli edits scaffold "D:\deck\参考稿.pptx" "out\edits.json" --slides 1,2,4,16
# 填写 edits.json 后，生成新副本（默认）：
& $py -X utf8 $cli imitate build "D:\deck\参考稿.pptx" "out\edits.json" `
  --output "out\my-deck.pptx" --strict
# 或按用户授权直接改原稿（强制 SHA256 备份 + 保留页动画守恒闸门）：
& $py -X utf8 $cli imitate backup "D:\deck\参考稿.pptx" --backup-dir "D:\deck\backup"
& $py -X utf8 $cli imitate build "D:\deck\参考稿.pptx" "out\edits.json" `
  --in-place --strict --backup-dir "D:\deck\backup"
```

`imitate analyze` 输出逐页逻辑流、版式家族、视觉 DNA、OOXML 图层 z-order/组合与遮挡、动画与转场、风险清单和模仿蓝图；`--in-place` 在这之前必定完成备份校验，动画/转场丢失或构建失败则拒绝写回、源稿不变。详见 [`references/reference-imitation.md`](references/reference-imitation.md)。

## 路线 1A3：图片版 / 扫描版 PPT 重建可编辑底稿

在线 AI 生成的「图片版 PPTX」、PDF 转出的整页图片、扫描稿，每页只是一张图，改不了字也换不了图。`imitate rebuild` 把它反向拆成原生可编辑底稿，再接回 `edits scaffold` / `imitate build` / `auto-plan` → `apply`。**从不修改源稿**。

```powershell
# 自动 OCR 重建（本机有 tesseract / easyocr / paddleocr 或配置自定义 OCR 命令）
& $py -X utf8 $cli imitate rebuild "D:\deck\图片版.pptx" `
  --output "out\editable-base.pptx" --mode text --report "out\rebuild-report.json"
# 无 OCR 引擎时，由 Agent/用户看图逐页标注文字、独立图片与擦除区域
& $py -X utf8 $cli imitate rebuild "D:\deck\图片版.pptx" `
  --output "out\editable-base.pptx" --mode elements --regions "out\regions.json"
```

三档 `--mode`：`image` 只规整底图；`text` 用 OCR 重建原生文本框并擦除底图文字区；`elements` 再按 `--regions` 把配图/图标裁成独立可移动图片。`--inpaint auto` 优先 OpenCV TELEA，退化为 Pillow 邻域均值（`approximate`）。OCR 后端运行时探测，不绑定任何在线服务或密钥；没有 OCR 时提供 `regions.json` 即可。细节、区域格式与边界见 [`references/reference-imitation.md`](references/reference-imitation.md) 第 6 节。

## 路线 1B：不指定模板，直接原创设计

```powershell
& $py -X utf8 $cli original list
& $py -X utf8 $cli original scaffold "out\deck.json" --theme editorial
# 按大纲替换 deck.json 内容，删除顶层 _todo，然后先做内容预检
& $py -X utf8 $cli original lint "out\deck.json"
& $py -X utf8 $cli original build "out\deck.json" "out\base.pptx"
& $py -X utf8 $cli auto-plan "out\base.pptx" "out\motion.json" --profile showcase
& $py -X utf8 $cli apply "out\base.pptx" "out\motion.json" "out\final.pptx"
& $py -X utf8 $cli validate "out\final.pptx"
```

原创模式包含：

- 主题：`editorial`、`consulting`、`sage`、`tech`、`crimson`、`azure`（蓝白）——**没有默认主题**，先 `original preview` 再问用户；支持每页单独写 `theme` 做混排；
- 版式：`cover`、`agenda`、`section`、`bullets`、`cards`、`two-column`、`metrics`、`timeline`、`comparison`、`statement`、`quote`、`closing`，以及配图版式 `hero-image`、`image-split`、`gallery`、`theme-gallery`；
- 配图与 SVG：顶层 `assets` 清单（`path` / `caption` / `credit` / `fit` / 可选 `svg` / `status: pending` 占位），`asset-sources` 探测来源、`svg diagram|render` 生成 SVG + PNG 双份资产、`asset-generate` 调用用户配置的工具；来源与流程见 [`references/visual-assets.md`](references/visual-assets.md)；
- 讲稿与容量：每页可选 `notes` 写进备注页；`original build` 估算文本容量与画布边界，报告里给 `fit_warnings`，`--fail-on-overflow` 直接拒绝出框的稿子；
- 内容预检：`original lint "out\deck.json"` 在构建前检查占位词、标签式标题、过长/重复标题、过密文案与缺失素材（`warn` 返回码 1，`info` 不阻断），规则与叙事方法见 [`references/content-and-narrative.md`](references/content-and-narrative.md)；
- 语义化动效（语义决定效果，见 [`references/semantic-motion.md`](references/semantic-motion.md)）：页眉永远第一拍；`timeline` 轴线从左向右生长、节点依次落位；`hero-image` 整幅淡入；`gallery` 逐张缩放；`image-split` 按所在半区飞入；`agenda` / `bullets` / `cards` / `metrics` 一拍一个条目、结论单独收尾；`two-column` / `comparison` 左右从各自边缘展开再出分隔线与 VS；`theme-gallery` 每套主题同拍入场（详见 [`references/auto-motion-profiles.md`](references/auto-motion-profiles.md)）；
- 动效档位：`calm / business / teaching / showcase / commercial / cinematic`；前五档按对象类型选入场（文字淡入、图片/图表按所在侧飞入、主对象缩放），全部回到版式原位、不写保持位移的路径；`cinematic` 按横向 band 整组慢淡入；
- 跨页轮播：相邻页复制 + 同名 `!!key` 对象 + Morph（byObject，1.2–1.5s）即可做时间轴轮播/转盘，无需逐项路径与退出（配方见 [`references/motion-cookbook.md`](references/motion-cookbook.md)）；
- 可直接修改的示例 spec：[`templates/original-deck-example.json`](templates/original-deck-example.json)；
- 已生成动画的示例：[`templates/demo-original-motion.pptx`](templates/demo-original-motion.pptx)；
- 根目录的 `skill intro.pptx` 共 48 页、946 行原生对象动画、26 种效果名、11 页 Morph（91 组同名补间）、32 种转场、59 行点选触发器、25 行 repeat/auto_reverse（含 11 组行星持续公转）、0 行 `path_*`，是技能的自我介绍兼高难度动效样张（SIGNAL / NOIR 视觉系统）。第 5–11 页演示三引擎、三拍、六路错峰、强调不叠行、退场揭晓、六种高难入场与装饰循环；第 13–28 页是同名身份法则与四组跨页 Morph 连拍（ORBIT 四态 14–17、PRISM 棱镜 18–21、GAUGE 仪表 22–25、PORTAL 推镜 26–28）；第 30–34 页是五页交互实验（五键信号矩阵、三路引擎舞台、双幕揭晓、XML 抽屉、四象限切换，共 59 行 `trigger_shape`）；第 35–48 页讲交互原则、九条视觉规则、两层动画库、配图来源、SVG/代码绘图、三条路线、原创系统、四道闸门、边界与命令。参见 [动效设计与排练](references/motion-direction.md)。

## 按讲稿排练

```powershell
& $py -X utf8 $cli rehearse "out\base.pptx" "out\motion.json"
& $py -X utf8 $cli rehearse "$skill\skill intro.pptx" --slides 5-10
```

提供计划时在临时副本上试写，省略计划时直接读取成稿。排练表分开列出入页、普通单击和点选对象，显示相对起止毫秒。它能帮你找出同一组部件错开、长循环挡住后续步骤等问题。最终位置和实际手感仍需放映确认。

## 路线 2：已有 PPT 只加动画

```powershell
& $py -X utf8 $cli inspect "deck.pptx"
& $py -X utf8 $cli scaffold "deck.pptx" "motion.json" --slides 2,4-6
& $py -X utf8 $cli apply "deck.pptx" "motion.json" "deck-motion.pptx"
& $py -X utf8 $cli validate "deck-motion.pptx"
```

只改转场或 Morph 而保留原动画时，spec 中省略 `effects`；写 `effects` 数组会整页替换该页对象动画。

## 能力

- 模板成稿：外部模板库（`--library` / `MOTION_PPT_TEMPLATE_LIBRARIES`）与用户自带模板；选页、换字、容量提示、占位检查、原生图表数据替换；仓库不内置模板素材；
- 参考 PPT 深度模仿：`imitate analyze` 解析结构、逻辑流、版式家族、视觉 DNA、图层 z-order/组合/遮挡、动画与转场并给模仿蓝图；`imitate build --in-place` 强制 SHA256 备份、动画守恒闸门与原子写回，构建失败不动源稿（见 [`references/reference-imitation.md`](references/reference-imitation.md)）；
- 图片版 PPT 重建：`imitate rebuild` 从整页图片稿重建可编辑底稿（OCR 或 `regions.json` 标注、文字区背景修补、独立配图裁切），OCR/修补后端可移植探测，源稿只读；
- 原创成稿：6 主题（必须由用户确认）、16 版式（含 4 种配图版式）、语义化形状命名、页脚/装饰自动排除、素材清单与来源标注；`original lint` 做内容与叙事预检；
- 内容与叙事：五种叙事骨架（结论先行/故事线/教学/展示/简报）、沟通契约、素材→大纲、页数节奏与版式映射、讲稿与拍点、设计黄金法则与交付前质检，见 [`references/content-and-narrative.md`](references/content-and-narrative.md)；
- 需求沟通：先问清再做——提问原则（一次 3–5 题带选项）、需求确认清单与确认卡、三阶段确认门（需求→大纲→视觉方向→动效）、必须停下来问的硬门、场景话术与交付回访，见 [`references/user-communication.md`](references/user-communication.md)；
- 动画编排：203 个原生对象预设（53 入口 / 33 强调 / 64 路径 / 53 退出）、48 个转场（含 Morph）；
- 分层精细动画库：144 篇制作文档 = 51 张逐模板精学卡（`cards/*.md` + 可执行安全配方 `cards/json/*.json`）+ 93 篇上位机制（13 条高复用精编 + 80 条全量生成机制）；逐动画覆盖原理、制作方法、调用场景、对象链、时间结构、Morph 状态、转场与媒体命令。`animations search/list/show --layer card|pattern` 按中文模板名、意图和引擎定位到 Markdown 文档；
- 自动动画：`auto-plan` 支持 `calm / business / teaching / showcase / commercial / cinematic`，输出可编辑 JSON；文字淡入、图片/图表按侧飞入、主对象缩放（`showcase`/`commercial`），全部为回到版式原位的入场效果；`cinematic` 为电影感档位，按横向 band 整组慢淡入；`--transition morph` 可自动配对相邻页标题/眉题并生成 Morph 平滑转场；
- 手工动画：错峰、after/with/click、点击某形状触发、循环、自动反转、缓动、bounce-end、Morph 配对；
- 拍点与点击预算：默认每页 1 次主序列点击（`with-previous` / `after-previous` 自动级联），`auto-plan --beats click` 仅在用户明确要求逐句控场时把每一拍写成一次点击；`lint` 按语义规则检查计划（同级一致、拍数、点击预算 `click-budget`、方向、页眉/结论顺序、强调与路径误用、讲稿句数），`auto-plan` 摘要里自带同一套检查；
- 字体系统：`fonts probe` / `fonts recommend --style` / `fonts audit --strict` 覆盖 6 个字体角色与 8 级字号阶梯，审计<10.5pt 小字、跨机缺失字族和单页字体泛滥；`doctor` 含 `font-system` 检查，详见 [`references/typography.md`](references/typography.md)；
- 安全：只改指定内容/页面、媒体 timing 保护、形状快照检查、语义回读、ZIP/XML 校验与原子写出；
- 视觉工艺审计与一键验收：`visual-audit` 用 9 条建议性规则直读 PPTX 原生形状，查文本溢出、对比度、独立面板窄缝、近轴斜线、规则线穿字、CJK 孤字、小字占比与视觉节奏扁平；`quick-verify` 串起 `lint → rehearse → apply → validate → visual-audit → 原子发布`，`publish-draft` 做草稿发布前把关，覆盖已有终稿前自动备份到 `backup/`（见 [`references/visual-audit.md`](references/visual-audit.md)）；
- 自检：`doctor` 检查 Python、lxml、python-pptx、203 预设、48 转场、9 条视觉审计规则、144 条动画制作库、模板库（可缺失）、图片版重建后端、字体系统与示例 spec；覆盖率测试另核对 3,750 页账本、状态和文档映射；`--version` 输出版本号（当前 1.15.0）。

## 验证

```powershell
C:\Python313\python.exe -X utf8 scripts\motion_ppt.py doctor
C:\Python313\python.exe -X utf8 tests\selftest.py
C:\Python313\python.exe -X utf8 tests\test_deck_workflow.py
C:\Python313\python.exe -X utf8 tests\test_skill_assets.py
C:\Python313\python.exe -X utf8 tests\test_visual_audit.py
C:\Python313\python.exe -X utf8 tests\test_asset_sources.py
C:\Python313\python.exe -X utf8 tests\test_reference_deck.py
C:\Python313\python.exe -X utf8 tests\test_image_deck.py
C:\Python313\python.exe -X utf8 -m pytest tests -q   # 含 test_font_system.py（含点击预算 lint）
```

第一套验证 203 预设、Morph/MCE、触发器、循环、未改页字节保持；本机存在 Gorden 模板库时还会验证其动画保真。第二套验证模板换字与版式保持（模板来自内置库或本机 Gorden 模板库，均缺失时自动跳过这几段）、自动动画、用户模板直用与打包、图表更新、原创 16 版式几何与动画链路、主题必填与每页主题混排、`original preview` 样张、语义化时间轴（轴线方向、节点顺序、步骤延迟）、内容预检 `original lint` 的好/坏样例。第三套验证文档链接、文档中列出的子命令、模板包文件完整性（如有）、效果/转场注册表数字与 `doctor` 输出。第四套验证视觉审计规则的命中与降误报、`quick-verify` / `publish-draft` 的原子发布、严格阻断与备份快照。第五套验证可移植来源探测（无硬编码路径/密钥）、本机绘图 skill 与自定义工具桥接、7 种 SVG 图示与子集渲染、以及后期补充占位框构建。第六套验证参考 PPT 的逻辑/图层/动画解剖、SHA256 备份、原位模仿、失败不动源稿、动画丢失闸门与 CLI 端到端链路。第七套验证图片版 PPT 的栅格页识别、显式区域重建、背景修补、自定义 OCR 命令桥接、源稿只读与 `edits scaffold` / `imitate analyze` 接管链路。pytest 另覆盖可移植字体探测/推荐/审计与 `click-budget` 点击预算规则。

结构测试不能替代最终视觉放映。目标环境若有 PowerPoint COM，应导出 PDF/PNG 检查换行、字体、留白与版式；交付前再检查动画窗格和目标播放器节奏。

## 目录

```text
SKILL.md                               Agent 操作入口
scripts/motion_ppt.py                  统一 CLI
scripts/pptx_decks.py                  模板库、换字、容量、图表、用户模板
scripts/original_decks.py              原创主题与版式生成器
scripts/make_contact_sheet.py          逐页 PNG 拼对照图（可选，需 Pillow）
scripts/render_pptx_preview.ps1        PowerShell + PowerPoint COM 导出 PDF 与逐页 PNG（可选）
scripts/pptx_animations.py             203 预设、timing 写入/读回
scripts/pptx_transitions.py            48 转场与 Morph
scripts/pptx_sounds.py                 音效文件完整性校验（可选，需 ffprobe）
scripts/pptx_animation_presets.json
scripts/pptx_visual_audit.py           9 条建议性视觉工艺审计（溢出/对比度/间距/线/字号）
scripts/animation_library.py           动画制作库读取、校验与搜索
scripts/animation_corpus.py            全量扫描 PPTX 路径、页面、Morph 边并生成结构账本
scripts/build_animation_library.py      从全量账本生成逐页映射、机制文档、索引与覆盖率
scripts/build_animation_cards.py        从语料库生成逐模板精学卡与可执行安全配方
scripts/asset_sources.py                可移植配图来源探测、询问话术与自定义工具桥接
scripts/svg_assets.py                   SVG 矢量图示模板与子集渲染（SVG + PNG）
scripts/reference_deck.py               参考 PPT 深度解剖、备份与原位模仿
scripts/image_deck.py                   图片版 PPT 重建可编辑底稿（OCR/区域/修补）
scripts/font_kit.py                     可移植字体探测、风格推荐与 PPTX 字体审计
templates/library/                     可选：自备/外部模板包目录（不随仓库分发）
templates/original-deck-example.json   原创 deck.json 示例
templates/motion-recipes.json          动画编排配方数据
templates/demo-original-motion.pptx    原创模式 + 自动动画示例
templates/demo-native-motion.pptx      动画结构示例
skill intro.pptx                       motion-ppt 自我介绍与原生动效演示
references/user-communication.md
references/content-and-narrative.md
references/templates-and-composition.md
references/reference-imitation.md       参考 PPT 解剖、模仿蓝图与先备份原位修改
references/original-design.md
references/visual-assets.md
references/typography.md                字体角色、字号阶梯与先定字体再排版
references/auto-motion-profiles.md
references/semantic-motion.md
references/animation-atlas.md
references/visual-audit.md             视觉工艺审计规则、一键验收与备份发布
references/animation-library/          逐动画制作文档、逐页映射、覆盖率、索引、审计与循环学习规范
references/animation-anatomy.md
references/motion-cookbook.md
references/gorden-compatibility.md
references/compatibility-and-qa.md
references/tutorials-and-sources.md
tests/selftest.py
tests/test_deck_workflow.py
tests/test_skill_assets.py
tests/test_visual_audit.py
tests/test_asset_sources.py
tests/test_reference_deck.py
tests/test_image_deck.py
tests/test_font_system.py               字体系统 CLI/审计与点击预算 lint
```

## 许可与归属

- motion-ppt 自己的编排、模板构建与原创设计代码为本项目代码；
- `pptx_animations.py`、`pptx_transitions.py`、`pptx_sounds.py`、`pptx_animation_presets.json` 来自 MIT 许可的 `hugohe3/ppt-master`（v7.2.0 基线，另合入 v8.0.1 的 MCE 形状索引修复）；`pptx_visual_audit.py` 的视觉工艺规则思路改写自同一上游 v8.x 的 `svg_quality/*` 与 `typography_summary.py`；
- 模板写回与容量方法参考/改造自 MIT 许可的 `GordenPPTSkill` 源码；
- 内容与叙事方法（Logic First 五种叙事与两阶段确认）参考 MIT 许可的 `hugohe3/ppt-master` 文档理念；设计黄金法则与沟通契约提炼自本机 MiniMax 技能「PPT 大王」的 prompt 规则；两者均为文档层改写，不涉及代码复制；
- 仓库**不随附** Gorden 模板素材；本地加载的 `GordenPPTSkill/templates` 仍受其“仅供个人学习研究、禁止商业使用与二次分发”约束，请从上游仓库自行获取。

详见 [`THIRD_PARTY_NOTICES.md`](THIRD_PARTY_NOTICES.md)、`LICENSE-ppt-master.txt`、`LICENSE-GordenPPTSkill.txt`。
