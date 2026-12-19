# 教程、规范与开源实现笔记

访问/核验日期：2026-12-17。优先级：官方规范与产品文档 > 开源实现与源码内验证 > 实操教程 > 社区文章。下面区分“已读正文/源码”和“只核验了来源/URL”。

## 1. Microsoft 官方规范与 API

### 1.1 TimeNodeValues Enum（已读正文）

- URL：https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.presentation.timenodevalues?view=openxml-3.0.1
- 类型：Microsoft Learn / Open XML SDK API。
- 已核验：枚举把 `clickEffect`、`withEffect`、`afterEffect`、`mainSeq`、`interactiveSeq` 等定义为时间节点类型；正好对应本技能输入的 `on-click` / `with-previous` / `after-previous` 及内部序列。
- 用途：确认触发器映射不是自定义语义，而是 PresentationML 的原生节点类型。

### 1.2 ShapeTarget Class（已读正文）

- URL：https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.presentation.shapetarget?view=openxml-3.0.1
- 类型：Microsoft Learn / Open XML SDK API。
- 已核验：`p:spTgt` 自 Office 2007 起可用，是 timing 树指定形状目标的元素。
- 用途：确认所有动画行最终必须通过合法 `spid` 指向同一张 slide 中的对象；本技能会检查每个 id 是否存在。

### 1.3 `[MS-PPTX]: ST_TransitionMorphOption`（已读正文，页面更新 2024-02-20）

- URL：https://learn.microsoft.com/zh-cn/openspecs/office_standards/ms-pptx/22e711ee-35a7-42cb-b87c-1c277ec11070
- 类型：Microsoft 协议规范。
- 关键内容：
  - 命名空间 `http://schemas.microsoft.com/office/powerpoint/2015/09/main`；
  - `byObject`：对象级匹配；
  - `byWord`：对象与词级匹配；
  - `byChar`：对象与字符级匹配。
- 用途：Morph 写入器使用 `p159:morph option="byObject"`；`morph_pairs` 只支持对象级强制配对，避免误把文本级 Morph 当成同一语义。

### 1.4 Open XML 动画行为与 filter 规范（已纳入实现，链接保留）

- `[MS-OE376]` animation filter：
  https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/a96dab70-2e72-4319-928d-0eb4b275ce58
- `p:bldP` 限制：
  https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/40d17b6d-30c0-4c10-b042-b2597824a820
- 用途：解释为什么 `fade`、`wipe(direction)`、`wheel(spokes)` 等 filter 有不同的语法，以及新生成动画不应把 `p:bldP` 写给人眼组合或图片。

### 1.5 PowerPoint VBA 对象模型（交叉核对）

- `MsoAnimEffect`：
  https://learn.microsoft.com/en-us/office/vba/api/powerpoint.msoanimeffect
- `Sequence.AddEffect`：
  https://learn.microsoft.com/en-us/office/vba/api/powerpoint.sequence.addeffect
- `Effect.Exit`：
  https://learn.microsoft.com/en-us/office/vba/api/powerpoint.effect.exit
- 用途：交叉理解 Entrance / Emphasis / MotionPath / Exit 分类、效果参数和退出标记。真正生成文件时仍直接写 OOXML，不依赖本机安装 PowerPoint。

## 2. Microsoft Support 操作教程

### 2.1 在 PowerPoint 中使用平滑切换

- 标题：在 PowerPoint 中使用平滑切换
- 正式 URL（经百度跳转响应核验）：
  https://support.microsoft.com/zh-cn/powerpoint/training/use-the-morph-transition-in-powerpoint
- 类型：微软官方用户教程。
- 学习点：Morph 比较相邻两页中的匹配对象，适合把“同一对象的连续变化”拆成两个静态状态；配合 Selection Pane 的强制配对命名可提高确定性。具体对象命名 `!!` 的做法另由微软 Morph tips 页面说明：
  https://support.microsoft.com/en-us/powerpoint/morph-transition-tips-and-tricks
- 说明：该页在本环境中正文加载超时，但正式 URL 由 HTTP 重定向链核验；不把未读取到的页面细节当独立证据，`byObject/byWord/byChar` 以已读的 MS-PPTX 规范为准。

### 2.2 设置动画效果的启动时间和速度

- 标题：設定動畫效果的啟動時間和速度（Microsoft Support）
- 正式 URL（经跳转响应核验）：
  https://support.microsoft.com/zh-tw/office/%E8%A8%AD%E5%AE%9A%E5%8B%95%E7%95%AB%E6%95%88%E6%9E%9C%E7%9A%84%E5%95%9F%E5%8B%95%E6%99%82%E9%96%93%E5%92%8C%E9%80%9F%E5%BA%A6-bf8c1cb4-c827-48b6-b756-8c1a3e681a60
- 英文 slug（页面重定向核验）：
  https://support.microsoft.com/zh-cn/powerpoint/set-the-start-time-and-speed-of-an-animation-effect
- 学习点：动画的 Start（On Click / With Previous / After Previous）、Duration、Delay 是三个独立维度；主样本大量使用 With Previous + Delay 构造错峰，正对应本技能的 `trigger`、`duration`、`delay_ms`。

## 3. 实操教程

### 3.1 WPS：PPT 动画刷与切换效果进阶

- 标题：PPT动画刷和切换效果进阶：高效复用动画的完整操作指南
- URL：https://www.wps.cn/article/ppt-animation-painter-transition.html
- 发布/页面日期：2026-07-15。
- 类型：WPS 官方教程。
- 已读要点：
  - 动画作用于单页内的具体对象，切换作用于两张幻灯片之间；“一张幻灯片可以有多个对象动画，但只能有一个切换效果”；
  - 动画刷复制效果类型、触发方式、时长、延迟等整套方案，不复制外观；这给 AI 的启示是**同层级对象应共享运动 token**，而不是逐个手调随机参数；
  - 常见切换用法：fade 通用、push 表达推进、shape/Morph 用于关键节点、split 用于对比；
  - 同一演示应控制转场种类，切换服务内容而非炫技。
- 采用情况：纳入 `motion-cookbook.md` 的转场克制原则和“同组同节奏”。

### 3.2 腾讯云：dotnet OpenXML 读取 PPT 动画类型（检索命中，正文反爬）

- 标题：dotnet OpenXML 读取 PPT 动画进入退出强调动画类型
- URL（百度跳转响应核验）：https://cloud.tencent.com/developer/article/1924456
- 类型：腾讯云开发者社区实操文章。
- 可确认主题：从 OpenXML 的动画节点读取入口、强调、退出类型。
- 证据边界：下载正文触发腾讯云反爬脚本，未把页面正文作为关键结论的唯一依据；动画类型最终由本地 753 个文件和开源预设清单交叉验证。

## 4. 开源实现：ppt-master 7.2.0

- 仓库：https://github.com/hugohe3/ppt-master
- 许可证：MIT，Copyright 2025-2026 Hugo He；许可见本技能 `LICENSE-ppt-master.txt`。
- 已下载并阅读的核心文件：
  - `scripts/pptx_animations.py`
  - `scripts/pptx_transitions.py`
  - `scripts/pptx_animation_presets.json`
  - `scripts/docs/pptx-animations.md`
  - `scripts/docs/pptx-transitions.md`
  - `references/animations.md`
- 主要贡献：
  1. **203 个 PowerPoint 原生对象预设**：53 入口、33 强调、64 路径、53 退出；每个都保存 PowerPoint 生成的完整 `p:cTn` 行为树，而不是简化模板。
  2. 48 个原生转场（含 Morph），带 MCE Choice/Fallback 和读回。
  3. `create_sequence_timing_xml`：处理 with/after/click 混排、形状触发器、延迟、缩放时长、重复、自动反转、rewind、缓动、bounceEnd、after-effect。
  4. 语义读回与验证：效果、选项、触发、播放时长、目标、行为树签名、包结构。
  5. 明确的兼容规则：未知效果报错不降级；新输出不给 group/pic 写 `p:bldP`；MCE 前缀不能冲突。
- 边界：其高层流程默认面向 SVG → 新生成 PPTX，直接编辑既有 PPTX 时主要“保留”timing，不提供本技能需要的“按形状/页号重写已有演示”上层接口。
- motion-ppt 的工作：保留 MIT 归属，移除对上游私有控制台/完整性模块的依赖，基于其已验证的写入器/读回/预置库，新增直接 ZIP+lxml 编辑、形状解析、spec、安全覆盖策略、原子写入与端到端测试。

## 4.1 用户本地技能：GordenPPTSkill

- 本地参照来源：本机已安装的 `GordenPPTSkill`（上游：`https://github.com/GordenSun/GordenPPTSkill`）；其模板素材不随本仓库分发
- 已读完整资料：
  - `SKILL.md`（模式 A/B/C、编辑铁律、模板选择规则）；
  - `README.md`、`LICENSE`、`NOTICE.md`；
  - `references/workflow.md`、`pptx-edit-schema.md`、`custom-template-workflow.md`、`chart-editing.md`、`original-design-guide.md`；
  - `scripts/build_pptx.py`、`compute_capacity.py`；
  - `templates/INDEX.md` 与 21 套模板的 `template.pptx` / `detail.json` / `intro.md` / `preview.png`。
- 核心学习点：
  1. 模板模式只替换文本，不破坏位置、字号、字体、颜色；
  2. `selected_slides` 裁剪页面，`edits` 以原模板页号为坐标；
  3. `slot_id` 映射到 `shape_id / paragraph / run`，整段替换时保留首个 run 格式；
  4. 容量估算使用视觉宽度与文本框几何，允许一定容差；
  5. `max_chars` 是软提示，严禁用省略号硬截断；同级标题不私自缩小字号；
  6. 目录章节名要与分章页和正文面包屑一致；
  7. 模板有什么角色用什么角色，不凭空硬造封面/致谢；
  8. 模式 B 通过渲染/查看 shape/run 定位用户模板；
  9. 模式 C 原创设计强调简洁、留白、少颜色、少装饰、标准字号梯度。
- 代码与素材归属：
  - 源码与文档为 MIT，Copyright 2026 GordenSun；
  - `templates/` 视觉素材为独立的“个人学习研究、禁止商业用途/二次分发”声明。
- motion-ppt 的整合：
  - 仓库不内置模板素材；Gorden 完整 21 套模板通过 `--library` 外部加载（也可把模板包放入 `templates/library/`，但需自行遵守其非商业授权）；
  - 将 build/capacity 思路改造成 `pptx_decks.py`，增加直接分析用户 `.pptx`、`edits scaffold`、严格覆盖检查、图表更新、模板打包与原子写出；
  - 将模式 C 扩展成 `original_decks.py`：6 主题（须由用户选定）、16 版式（含 4 种配图版式），生成可直接接原生动画的语义化形状；
  - 新增 `auto-plan`、动画写入/回读与 Gorden 动画保真测试。

## 4.2 内容与设计方法来源（文档层，不涉及代码）

- **ppt-master 7.3.x 的 Logic First 文档**：五种叙事模式（`pyramid` / `narrative` / `instructional` / `showcase` / `briefing`）、audience jobs（按听众确定每一页要完成的任务）、两阶段确认门（先确认内容与叙事，再进入版面与制作）。本技能吸收为 [`content-and-narrative.md`](content-and-narrative.md) 的叙事骨架与沟通契约；其 SVG → DrawingML、图标库、原生图表/公式/旁白等重资产不在本轮范围内，未引入。
- **本机 MiniMax 技能「PPT 大王」**（`<activeDataDir>\skills\ppt`，`_meta.json` 中 name 为 `ppt-master`，与 GitHub 的 `hugohe3/ppt-master` 无关；纯 prompt，无脚本）：需求确认、资料→大纲拆分、设计黄金法则（对齐/亲密性/重复/对比、配色 60-30-10、字号梯度、图表选型、图片要求、场景适配）。本技能提炼为内容规范里的文案规则、视觉速查与 `original lint` 阈值。
- **GordenPPTSkill 的模板选择与编辑铁律**：3 候选 + 预览 + 换一批的模板推荐方式、只换字不改版式、`max_chars` 软提示禁止省略号截断、同级标题同字号——落地在 [`templates-and-composition.md`](templates-and-composition.md) 与 `original lint` 的 `dense-text` / `title-too-long` 规则里。
- **沟通习惯**：把上述需求确认（PPT 大王）、模板候选与预览、两阶段确认门（ppt-master）整合成 [`user-communication.md`](user-communication.md) 的需求确认卡、三阶段确认门与硬门规则，并写进 `SKILL.md` 第 0 节作为动手前的固定流程。

## 5. 从教程到实现的对照

| 学到的规则 | 落到哪里 |
|---|---|
| On Click / With Previous / After Previous 是不同 Start | `trigger` 映射与 `interactiveSeq` |
| 流程/时间轴可用 after 接续，标签用 with 同拍 | 配方 E、SS29 样本规律 |
| 同一页的动画应服务阅读顺序，而非对象顺序 | 配方 A/B、主样本第 112 页 |
| Morph 是两页状态差异，不是 timing 行 | `transition.effect=morph` + `morph_pairs` |
| 对象级 Morph 有三种匹配粒度，强制配对须同类型 | `byObject` + 容器类型检查 |
| 转场与对象动画是两个独立层 | spec 分开 `transition` 与 `effects` |
| 原生效果是行为树 | 203 预置 registry；不手写单一 filter 冒充全效果 |
| 新版属性要带 Fallback | bounceEnd 与 Morph 的 MCE 写入/读取 |
| 结构与目标必须可验证 | `inspect`、`validate`、apply 后语义读回 |
| 模板只换字才能保留成品版式 | `pptx_decks.build_deck` 的 run/段落替换与形状几何检查 |
| 容量是软提示，不能诱导省略号截断 | `check_overflow`、`_looks_truncated` 与 build 报告 |
| 封面/目录/章节角色按模板现有能力使用 | `detail.json.page_roles` 与 scaffold 选页说明 |
| 没有模板时用克制设计系统 | `original_decks.py` 的 6 主题、16 版式与 `deck.json` |
| 静态成稿与动画分层 | `build` / `original build` → `auto-plan` → `apply` → `validate` |
