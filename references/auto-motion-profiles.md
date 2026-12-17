# `auto-plan`：从静态稿生成可审阅的动画计划

`auto-plan` 不是黑盒导出，而是先写一份正常的 `motion.json`。AI 或用户可以逐行修改它，再交给 `apply`。它的目标是让“没有手写动画经验”的成稿也有合理的错峰、层级与转场。

## 1. 命令

```powershell
$py = "C:\Python313\python.exe"
$cli = "<本 SKILL.md 所在目录>\scripts\motion_ppt.py"
& $py -X utf8 $cli auto-plan "out\base.pptx" "out\motion.json" --profile business
```

常用参数：

- `--profile calm|business|teaching|showcase`，默认 `business`；
- `--transition fade|preserve`，默认 `fade`；`preserve` 不给任何页写转场；
- `--slides 1,3-5` 只规划指定页；
- `--replace-existing` 替换已有对象动画；默认保留已有动画页，只补转场；
- `--overwrite` 允许覆盖已有输出 spec。

## 2. 四个风格档

| profile | 最多对象/页 | 错峰 | 主对象处理 | 适合 |
|---|---:|---:|---|---|
| `calm` | 4 | 140ms | 只淡入 | 汇报、答辩、正式阅读稿 |
| `business` | 5 | 120ms | 淡入 + 短路径 | 商务提案、复盘、默认 |
| `teaching` | 6 | 140ms | 淡入 + 横向落位 | 教学、分步讲解 |
| `showcase` | 7 | 100ms | 缩放/淡入 + 路径 | 发布、创意、自动演出 |

普通对象组合为：

- 标题：`entrance_fade`，约 0.45s；
- 内容对象：`entrance_fade`，`with-previous`，按阅读顺序错峰；
- 主视觉/最大内容块：淡入或缩放 + 同延迟 `path_up` / `path_left`，路径减速；
- 输出统一配 `fade` 转场，时长 0.30–0.45s。

## 3. 对象选择规则

1. 只考虑带文字的对象，或图片/图表/框架对象；
2. 忽略纯数字页码式短文本、`Chrome*` 与 `Decoration*` 形状；
3. 根据文本长度、内容类型与块面积打分，限制每页数量；
4. 选中后按从上到下、从左到右的阅读顺序排序；
5. 若仍超过数量上限，保留信息更完整的标题块、正文块、图片和图表。

这不是语义理解模型：它不知道“哪张图最重要”。因此生成后要检查主对象、顺序和数量。

## 4. 已有动画与媒体页

- 默认遇到已有 `p:timing` 的页面不覆盖对象动画；只在必要时添加转场；
- `--replace-existing` 才会重写这些页的对象动画；
- 含 audio/video/cmd timing 的页面一律跳过，并写入 `skipped_media_slides`；不要用自动计划破坏媒体。

## 5. 审阅清单

打开生成的 `motion.json`，逐页检查：

1. 目标是不是逻辑单元：标题、卡片整体、主视觉，而不是句子碎片；
2. 主对象是否唯一；`showcase` 不要每页都有强路径；
3. 延迟是否 3–4 个拍点以内，而不是几十行连续飞入；
4. 需要讲解停顿的地方是否应改为 `on-click` 或 `trigger_shape`；
5. 自动翻页的页面时间是否覆盖全部动画；
6. 重要数据/关键词是否需要单独强调或交互触发。

修改后运行：

```powershell
& $py -X utf8 $cli apply "out\base.pptx" "out\motion.json" "out\final.pptx" --report "out\motion-report.json"
& $py -X utf8 $cli validate "out\final.pptx"
```

自动计划保证结构和预设合法；拍点是否符合讲述节奏、首帧是否闪烁、Morph 是否顺滑，仍需目标 PowerPoint 放映验收。
