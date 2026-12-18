# 兼容性、验证与交付

## 1. 本技能已经验证什么

`tests/selftest.py` 每次会创建 4 页原生 `.pptx`，并实际验证：

- 203 个对象预设的分类数量：53 / 33 / 64 / 53；
- 淡入、飞入、擦除、缩放、路径、强调（含 `repeat_count` + `auto_reverse`）、退出（含 `after_effect: hide`）；
- `with-previous`、`after-previous`、`on-click` 与“点击按钮触发”的 `interactiveSeq`；
- 同目标多效果、错峰延迟、加速度/减速度、相对路径、Grow/Shrink 尺寸；
- Morph by Object 的 `p159:Choice` + fade Fallback、`!!key` 强制配对；
- 转场 duration、`advance_on_click`、`advance_after`；
- timing `cTn@id` 唯一、每个 `spTgt` 都存在于本页形状集合；
- 语义回读后的效果、行数、触发、选项、重复、反转与目标；
- 未写入 spec 的 slide 包部件字节完全不变；
- 写入页的文本、形状类型、位置、大小没有被动画流程改动（Morph 只允许预定改名）；
- `python-pptx` 对生成结果再次 load/save 后动画指纹不变；
- 对 Gorden 动画模板做转场-only 修改后，30 页原对象动画指纹与 cSld 均保留；
- 输出 ZIP CRC 与全部 XML 可解析。

`tests/test_deck_workflow.py` 另外验证成稿链路：

- 模板库可被发现：仓库不内置模板包，`--library` 可加载本地 Gorden 库（21 套）；本机存在 Gorden 库时模板换字测试运行，否则自动跳过该段（用户自带 `.pptx` 路线始终覆盖）；
- `edits scaffold → build --strict` 可换字、裁页并保持模板形状几何；
- 未填槽、残留 `_todo`、重复选页会被拒绝；
- `auto-plan → apply → validate` 对模板成稿与原创成稿都能通过；
- `red-teaching-models` 选页并换字后，原 10 个 slide-1 动画效果指纹一致；
- 用户自带 `.pptx` 可直接分析/换字/打包，并可更新原生图表数据与标题；
- 原创模式 6 主题、16 版式（含 4 种配图版式）均生成成功，所有顶层形状位于 16:9 画布内，缺失的素材文件会被拒绝；
- 原创模式的页脚（`Chrome*`）与装饰（`Decoration*`）不会被通用自动动画选中；时间轴的轴线/节点由语义规划器显式编排；
- 语义化时间轴：轴线 `entrance_wipe`（`direction: left`）、节点延迟递增、步骤晚于对应节点；
- 主题必填：`original scaffold` 缺 `--theme` 失败、无主题 spec 构建失败、每页主题混排可用、`original preview` 生成 18 页六主题样张。

`tests/test_skill_assets.py` 校验技能自身的一致性：

- `SKILL.md` / `README.md` 的相对链接全部可解析；
- `SKILL.md` 提到 CLI 的每个子命令都真实存在，且没有写死父目录相对路径；
- `references/` 下每份文档都被 `SKILL.md` 引用；
- 若 `templates/library/` 或本地 Gorden 库存在模板包，各自包含 `template.pptx`、`detail.json`、`intro.md`、`preview.png`，且 `detail.json` 可解析；
- 203 对象预设（53/33/64/53）、48 转场（含 Morph）、6 主题 / 16 版式与文档数字一致，图片版式都在 `LAYOUTS` 里，scaffold 不接受缺省主题。
- `--version` 可运行，`doctor --json` 返回 `ok: true` 且包含全部必需检查项。

它**没有验证**什么：

- 自动测试不依赖桌面 PowerPoint，因此不会自动目测运动曲线、闪帧、字体回退或音画同步；环境里有 PowerPoint COM 时，用 `scripts/render_pptx_preview.ps1` 导出 PDF/PNG，或用 COM 的 `CreateVideo` 导出 MP4 逐帧检查（v1.6 的擦除方向与时间轴节奏就是这样实测的）；
- 没有把“XML 正确”说成“所有播放器都播放一致”；
- 没有自动给新动画补声音文件；`apply` 的 spec 不接受未打包的 `sound` 字段。
- 原创模式未做图像渲染验收；字体实际回退、文字换行和整体视觉平衡必须在目标 PowerPoint/WPS 打开检查。

## 2. 播放器兼容矩阵

| 能力 | Microsoft PowerPoint 2019/365 桌面版 | 旧版 PowerPoint / 兼容模式 | WPS 演示 | Keynote / 网页端 / 移动端 |
|---|---|---|---|---|
| 常规 `p:timing` 入口/强调/路径/退出 | 主目标，原生支持 | 多数旧预设可用；先实测 | 常见效果通常可播，细节可能不同 | 因版本而异，必须实测 |
| 触发器 `interactiveSeq` | 支持 | 支持 | 视版本 | 风险较高 |
| Morph | 支持 | 可能走 MCE fade Fallback | 新版视版本；不要假定等价 | 多不支持或差异大 |
| bounceEnd / p14 扩展 | 支持 Choice 分支 | Fallback 为普通非回弹版本 | 视版本 | 可能降级 |
| 组合/嵌套对象、图表、SmartArt | 原生处理最好 | 视文件 | 图表/组合应实测 | 风险较高 |

因此必须先问清交付播放器：

- 客户/学校固定 Windows PowerPoint：可用完整语法；
- WPS：以 fade/fly/zoom/wipe/路径与简单触发为主，Morph 和复杂预设降级测试；
- Keynote/网页/手机：把运动压缩到常见入口与淡入，避免依赖 `p14/p159`；
- 需要跨播放器稳定播放的视频：应在**目标版本的 PowerPoint**中导出，而不是声称 PPTX timing 等于跨平台视频时间轴。

## 3. 结构验证

```powershell
$py = "C:\Python313\python.exe"
$cli = "<本 SKILL.md 所在目录>\scripts\motion_ppt.py"
& $py -X utf8 $cli validate "out\final.pptx"
```

成功输出示例：

```text
OK: 12/12 slides checked, 58 XML parts, 63 readable animation rows
```

失败时会列出 slide 号、缺失的 `spid`、非法 timing 结构或转场问题。`validate` 接收源模板时可能给出兼容 warning；新写入页在 `apply` 阶段还会做更严格的 `require_supported_effects=True` 回读。

对大型模板，优先只 `inspect --slides ...` 目标页；`inspect` 不带 `--slides` 才扫描全稿。
`validate --slides 3,7-9` 同样只对指定页做深度 timing 检查，ZIP 与 XML 完整性仍扫描全包；对 500 页级文件很有用。

成稿与原创链路自测：

```powershell
& $py -X utf8 $cli doctor
& $py -X utf8 "<本 SKILL.md 所在目录>\tests\selftest.py"
& $py -X utf8 "<本 SKILL.md 所在目录>\tests\test_deck_workflow.py"
& $py -X utf8 "<本 SKILL.md 所在目录>\tests\test_skill_assets.py"
```

## 4. PowerPoint 人工验收步骤

0. 先看静态稿：无占位词、无省略号截断、同级标题字号一致、关键数字/章节名前后一致。
   - 模板路线：文字是否仍在文本框内，是否保持原版式；
   - 原创模式：检查五个主题在目标机器的实际字体回退、浅/深背景对比、卡片文字是否溢出。
1. 用目标桌面 PowerPoint 打开输出，不要看到“修复”提示；若有，立刻停止并保留原文件。
2. 打开“动画 → 动画窗格”：
   - 行数与本页 spec 一致；
   - 图标为入口/强调/路径/退出中预期类型；
   - 开始方式显示“单击时 / 与上一动画同时 / 上一动画之后”；
   - 触发器行显示“单击下列对象时启动效果”并指向正确按钮；
   - 延迟、持续时间、重复、自动反转在“效果选项/计时”里与 spec 一致。
3. Shift+F5 从当前页放映：
   - 看首帧是否提前显形、闪烁或跳位；
   - 检查主视觉与后续内容的拍点；
   - 循环动画是否按时结束；
   - 退出后是否真正隐藏；
   - 点击按钮是否触发正确对象，而不是翻页。
4. 检查 Morph：
   - 前一页与当前页连续放映；
   - 目标对象是平滑移动/缩放，而不是整页交叉淡化；
   - 两端对象类型兼容、名字无重复。
5. 检查自动翻页：总时长必须大于最后一个 beat 完成时间，含 repeat 与 auto-reverse。
6. 保存并重新打开一次，再检查动画窗格，排除播放器打开时自动修复造成的重写。

## 5. 常见故障定位

| 现象 | 常见原因 | 处理 |
|---|---|---|
| 一打开就提前显示所有内容 | 入口预设没有 `set visibility` / 行为树被手写简化 | 使用内置 203 预设，不手写半个 fade |
| 复合动画中途跳一下 | fade 与 path 的 delay 不同 | 同一目标的组合共享同一 `delay_ms` |
| `after-previous` 越排越慢 | 每行都把上一行完整时长当等待 | 同拍标签改用 `with-previous`；after 只放在真正接续处 |
| 点击按钮却翻到下一页 | 没有生成 `interactiveSeq` 或 `trigger_shape` 等于目标自身 | 检查 `inspect` 的 trigger_shape；按钮与目标分开 |
| Morph 变成普通淡入 | 旧版 PowerPoint、`Requires="p159"` 被移除、两端类型不一致、缺少 `!!key` | 用目标版本；运行 `inspect --slides` 查看 transition 与 forced name |
| 页面有音视频后动画消失 | 覆盖 timing 时连带删掉媒体命令 | `apply` 默认会阻止；保留该页原 timing，或回退原文件 |
| WPS 能播但节奏不同 | 扩展属性/复杂行为实现差异 | 简化到常见效果；以目标播放器为验收基准 |
| 输出失败提示媒体 timing | 本页原 timing 中有 audio/video/cmd | 另存副本、拆离媒体或仅改转场，不要盲设 `allow_media_timing_loss` |
| `build --strict` 报未填槽 | 选中页并非所有 editable 槽都在 edits 中 | 补齐脚手架条目或 `--allow-partial`；不要为省事删掉整页 |
| 用户模板角色/容量不准 | 自动分析是启发式 | `templates show --slides --json` 人工核对，必要时 `extract` 后改 `detail.json` |
| 原创稿字体或换行与预期不同 | 当前环境没有 PowerPoint 渲染 | 在目标 PowerPoint/WPS 打开检查，换更稳妥的微软雅黑/Arial，缩短文案 |
| 自动动画选中页脚/装饰 | 形状名不是 `Chrome*`/`Decoration*` | 从 spec 删该行，或重命名/重新生成原创稿 |

## 6. 文件安全策略

- `apply` 默认拒绝输入与输出为同一路径；需要原地覆盖必须显式 `--in-place`。
- `build` / `original build` 默认拒绝覆盖输出，也不允许覆盖模板源或 `edits.json`；`--overwrite` 才可替换已有输出。
- 模板与原创成稿先写临时 `.pptx`，重新打开检查后 `os.replace` 原子替换。
- 先写 `.tmp` ZIP，CRC 检查通过后 `os.replace` 原子替换输出；失败不留下半成品替换目标。
- 只读取/重写 spec 指定的 slide XML；其余 ZIP 条目直接按原字节复制。
- 重写前检测 audio/video/cmd timing；默认拒绝可能破坏媒体的覆盖。
- 修改后检查形状快照（id/type/text/geometry），Morph 改名是唯一容许的 cSld 变化。
- `--report` 保存输入/输出、修改部件、未改部件数、Morph 配对、逐页读回与写入效果数。

## 7. 推荐质量门槛

交付前至少同时满足：

- `doctor` 退出码为 0；
- 静态稿由 `build --strict` 或 `original build` 生成，报告无残留 `_todo` 与未填槽；
- 模板路线无省略号截断、无遗漏占位词；原创路线各页几何在画布内且内容不溢出；
- `apply` 报告中的 `effects_written` 与 spec 相符；
- `validate` 返回 OK；
- 未列入 spec 的页面在报告里不是 `modified_parts`；
- PowerPoint 动画窗格核对通过；
- Morph/触发器/循环三类高风险页逐页放映；
- 保留源文件与 JSON spec，便于按同一参数重建或回退。
