# motion-ppt

一个完整的本地 PPT 技能：**用模板或原创设计生成/编辑 PowerPoint，并制作 PowerPoint 原生动画与 Morph 转场**。

它不是只能“给已有 PPT 加动画”的插件。现在三条路线都已打通：

1. **指定模板**：外部模板库（如本地 GordenPPTSkill 的 21 套，通过 `--library` 加载；**仓库不随附第三方模板素材**）或用户自带 `.pptx` 模板；选页、换字、更新原生图表、容量提示；
2. **不用模板**：先用 `original preview` 出 6 套主题样张让用户选定主题（没有默认主题），再用 16 种语义版式（含 4 种配图版式）生成统一、克制、可编辑的 16:9 静态稿；配图可来自生图模型、网络检索、用户素材、代码绘制或其它 skill / MCP；
3. **只做动画**：对任何已有 `.pptx` 审计、自动生成计划、手工编排并写回原生 `p:timing` / 转场。

所有路线最终都可接同一套动画引擎：203 个原生对象预设、48 个转场（含 Morph）、路径、错峰、循环和点击触发。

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
- 配图：顶层 `assets` 清单（`path` / `caption` / `credit` / `fit`），来源与流程见 [`references/visual-assets.md`](references/visual-assets.md)；
- 讲稿与容量：每页可选 `notes` 写进备注页；`original build` 估算文本容量与画布边界，报告里给 `fit_warnings`，`--fail-on-overflow` 直接拒绝出框的稿子；
- 内容预检：`original lint "out\deck.json"` 在构建前检查占位词、标签式标题、过长/重复标题、过密文案与缺失素材（`warn` 返回码 1，`info` 不阻断），规则与叙事方法见 [`references/content-and-narrative.md`](references/content-and-narrative.md)；
- 语义化动效（语义决定效果，见 [`references/semantic-motion.md`](references/semantic-motion.md)）：页眉永远第一拍；`timeline` 轴线从左向右生长、节点依次落位；`hero-image` 整幅淡入；`gallery` 逐张缩放；`image-split` 按所在半区飞入；`agenda` / `bullets` / `cards` / `metrics` 一拍一个条目、结论单独收尾；`two-column` / `comparison` 左右从各自边缘展开再出分隔线与 VS；`theme-gallery` 每套主题同拍入场（详见 [`references/auto-motion-profiles.md`](references/auto-motion-profiles.md)）；
- 动效档位：`calm / business / teaching / showcase / commercial / cinematic`；前五档按对象类型选入场（文字淡入、图片/图表按所在侧飞入、主对象缩放），全部回到版式原位、不写保持位移的路径；`cinematic` 按横向 band 整组慢淡入；
- 跨页轮播：相邻页复制 + 同名 `!!key` 对象 + Morph（byObject，1.2–1.5s）即可做时间轴轮播/转盘，无需逐项路径与退出（配方见 [`references/motion-cookbook.md`](references/motion-cookbook.md)）；
- 可直接修改的示例 spec：[`templates/original-deck-example.json`](templates/original-deck-example.json)；
- 已生成动画的示例：[`templates/demo-original-motion.pptx`](templates/demo-original-motion.pptx)；
- 根目录的 `skill intro.pptx` 共 20 页。第 7–13 页演示三拍入场、计时与单击揭晓、跨页放大、点缩略图轮播 C 位、运动路径和排练表。第 14–17 页给出新稿、模板、局部动效与仅改转场的用法。参见 [动效设计与排练](references/motion-direction.md)。

## 按讲稿排练

```powershell
& $py -X utf8 $cli rehearse "out\base.pptx" "out\motion.json"
& $py -X utf8 $cli rehearse "$skill\skill intro.pptx" --slides 7-13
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
- 原创成稿：6 主题（必须由用户确认）、16 版式（含 4 种配图版式）、语义化形状命名、页脚/装饰自动排除、素材清单与来源标注；`original lint` 做内容与叙事预检；
- 内容与叙事：五种叙事骨架（结论先行/故事线/教学/展示/简报）、沟通契约、素材→大纲、页数节奏与版式映射、讲稿与拍点、设计黄金法则与交付前质检，见 [`references/content-and-narrative.md`](references/content-and-narrative.md)；
- 需求沟通：先问清再做——提问原则（一次 3–5 题带选项）、需求确认清单与确认卡、三阶段确认门（需求→大纲→视觉方向→动效）、必须停下来问的硬门、场景话术与交付回访，见 [`references/user-communication.md`](references/user-communication.md)；
- 动画编排：203 个原生对象预设（53 入口 / 33 强调 / 64 路径 / 53 退出）、48 个转场（含 Morph）；
- 自动动画：`auto-plan` 支持 `calm / business / teaching / showcase / commercial / cinematic`，输出可编辑 JSON；文字淡入、图片/图表按侧飞入、主对象缩放（`showcase`/`commercial`），全部为回到版式原位的入场效果；`cinematic` 为电影感档位，按横向 band 整组慢淡入；`--transition morph` 可自动配对相邻页标题/眉题并生成 Morph 平滑转场；
- 手工动画：错峰、after/with/click、点击某形状触发、循环、自动反转、缓动、bounce-end、Morph 配对；
- 拍点与自检：`auto-plan --beats click` 把每一拍写成一次点击；`lint` 按语义规则检查计划（同级一致、拍数、方向、页眉/结论顺序、强调与路径误用、讲稿句数），`auto-plan` 摘要里自带同一套检查；
- 安全：只改指定内容/页面、媒体 timing 保护、形状快照检查、语义回读、ZIP/XML 校验与原子写出；
- 自检：`doctor` 检查 Python、lxml、python-pptx、203 预设、48 转场、模板库（可缺失）与示例 spec；`--version` 输出版本号（当前 1.8.0）。

## 验证

```powershell
C:\Python313\python.exe -X utf8 scripts\motion_ppt.py doctor
C:\Python313\python.exe -X utf8 tests\selftest.py
C:\Python313\python.exe -X utf8 tests\test_deck_workflow.py
C:\Python313\python.exe -X utf8 tests\test_skill_assets.py
```

第一套验证 203 预设、Morph/MCE、触发器、循环、未改页字节保持；本机存在 Gorden 模板库时还会验证其动画保真。第二套验证模板换字与版式保持（模板来自内置库或本机 Gorden 模板库，均缺失时自动跳过这几段）、自动动画、用户模板直用与打包、图表更新、原创 16 版式几何与动画链路、主题必填与每页主题混排、`original preview` 样张、语义化时间轴（轴线方向、节点顺序、步骤延迟）、内容预检 `original lint` 的好/坏样例。第三套验证文档链接、文档中列出的子命令、模板包文件完整性（如有）、效果/转场注册表数字与 `doctor` 输出。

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
templates/library/                     可选：自备/外部模板包目录（不随仓库分发）
templates/original-deck-example.json   原创 deck.json 示例
templates/motion-recipes.json          动画编排配方数据
templates/demo-original-motion.pptx    原创模式 + 自动动画示例
templates/demo-native-motion.pptx      动画结构示例
skill intro.pptx                       motion-ppt 自我介绍与原生动效演示
references/user-communication.md
references/content-and-narrative.md
references/templates-and-composition.md
references/original-design.md
references/visual-assets.md
references/auto-motion-profiles.md
references/semantic-motion.md
references/animation-atlas.md
references/animation-anatomy.md
references/motion-cookbook.md
references/gorden-compatibility.md
references/compatibility-and-qa.md
references/tutorials-and-sources.md
tests/selftest.py
tests/test_deck_workflow.py
tests/test_skill_assets.py
```

## 许可与归属

- motion-ppt 自己的编排、模板构建与原创设计代码为本项目代码；
- `pptx_animations.py`、`pptx_transitions.py`、`pptx_sounds.py`、`pptx_animation_presets.json` 来自 MIT 许可的 `hugohe3/ppt-master` 7.2.0；
- 模板写回与容量方法参考/改造自 MIT 许可的 `GordenPPTSkill` 源码；
- 内容与叙事方法（Logic First 五种叙事与两阶段确认）参考 MIT 许可的 `hugohe3/ppt-master` 文档理念；设计黄金法则与沟通契约提炼自本机 MiniMax 技能「PPT 大王」的 prompt 规则；两者均为文档层改写，不涉及代码复制；
- 仓库**不随附** Gorden 模板素材；本地加载的 `GordenPPTSkill/templates` 仍受其“仅供个人学习研究、禁止商业使用与二次分发”约束，请从上游仓库自行获取。

详见 [`THIRD_PARTY_NOTICES.md`](THIRD_PARTY_NOTICES.md)、`LICENSE-ppt-master.txt`、`LICENSE-GordenPPTSkill.txt`。
