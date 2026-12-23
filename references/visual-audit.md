# 视觉工艺审计与一键验收

`validate` 查的是 OOXML 结构，`lint` 查的是 `motion.json` 的动效语义。两者都通过，仍可能出现「字挤爆文本框」「白字落在浅色面板上」「两张卡片贴在一起」「细线穿过正文」这类画面问题。`visual-audit` 补的就是这一层：直接读 PPTX 原生形状，给建议性（advisory）诊断，不改动文件。

规则思路改写自 MIT 许可的 `hugohe3/ppt-master` v8.x `svg_quality/*` 与 `typography_summary.py`，已重写为 PresentationML 坐标（统一归一化到 1280×720）与填充/分组变换。

## 1. 九条规则

| 规则 | 级别 | 触发条件 |
|---|---|---|
| `text_container_overflow` | warn | 中文按 1em、西文按 0.56em 估算换行，所需高度超过文本框高度 + `max(6px, 0.35em)` |
| `contrast-floor` | warn | 显式 `srgbClr` 正文（≥12pt、≥3 字）与「宿主面板填充色」WCAG 对比 < 4.5:1 |
| `crowded_sibling_panels` | warn | 两个独立填充面板间净距 1–12px、交叉投影重叠 ≥ 40%，且间距 ≤ 8px 或存在多组同类窄缝 |
| `near_axis_slanted_line` | warn | 直线形状偏离水平/垂直轴 0.5°–15° 且长度 ≥ 120px |
| `rule_crosses_text` | warn | 细横线（高 ≤ 6px、宽 ≥ 80px）落在文本框纵向 18%–82% 区间且横向重叠足够 |
| `cjk_orphan_wrap` | info | 估算发生换行后，最后一行只剩一个 CJK 字 |
| `typography-tiny` | warn | 全稿低于 11pt 的字符占比 > 5% |
| `deck_flat_visual_craft` | info | ≥4 页、文本密度变异系数 < 0.15、字号档位 ≤ 2、形状数量种类 ≤ 2 |
| `deck_table_overuse` | info | 表格数超过页数 40% |

**降误报机制**（与 `SKILL.md` 第 8 节一致）：

- 递归解析 `p:grpSp` 的 `off/ext/chOff/chExt`，把组内形状坐标换算到页面坐标；
- 宿主面板推断：先看文字形状自身实心填充，再找包含文字中心、面积最小的实心填充面板（深色卡片上的白字不会误报）；整页出血矩形或 `p:bg` 作为页面背景；
- 跳过 `Chrome*` / `Decoration*` 的装饰文字，不做容器溢出与孤字判断；
- 全部规则默认 advisory，`--strict` 才把 `warn` 变成非零退出码。

## 2. 命令

```powershell
& $py -X utf8 $cli visual-audit "out\final.pptx"
& $py -X utf8 $cli visual-audit "out\final.pptx" --slides 1,4-6 --strict --json
```

报告字段：`ok` / `slides_checked` / `typography`（`p10_pt`/`p50_pt`/`p90_pt`、`<11pt`、`<12pt`、最小页、最密页）/ `findings` / `warn_count` / `info_count`。

## 3. 一键验收与分阶段发布

```powershell
# 从静态稿 + 动效计划到终稿：lint -> rehearse -> apply -> validate -> visual-audit -> 原子发布
& $py -X utf8 $cli quick-verify "out\base.pptx" --spec "out\motion.json" `
  "out\final.pptx" --strict --report "out\verify-report.json" `
  --preview-dir "out\preview"

# 已有草稿只做发布前把关
& $py -X utf8 $cli publish-draft "out\draft.pptx" "out\final.pptx" `
  --strict --require-animation --overwrite
```

- 动效计划经 `quick-verify` 时先写到临时草稿，**只有全部校验通过才发布**到 `--output`；
- 覆盖已有终稿时，先把旧稿快照到 `--output` 同级的 `backup/<名称>.<时间戳>.pptx`，再在目标目录内原子替换；
- `--preview-dir` 仅在 Windows 且装有 PowerPoint 时通过 COM 导出 PDF/PNG，否则报告里标 `skipped`，不阻断；
- `--strict` 会让 motion `lint` 的 warn 与 `visual-audit` 的 warn 阻断发布；默认只看硬错误（结构、目标形状、媒体保护等）。

## 4. 与现有命令的关系

| 命令 | 检查层 | 会改文件吗 |
|---|---|---|
| `validate` | ZIP/XML、animation/transition 结构、语义回读 | 否 |
| `lint` | `motion.json` 的语义动效规则 | 否 |
| `visual-audit` | 画面工艺（溢出/对比度/间距/线/字号） | 否 |
| `quick-verify` | 以上全部 + 排练 + 应用 + 预览 + 原子发布 | 是（只发布终稿） |
| `publish-draft` | `validate` + `visual-audit` + 预览 + 原子发布 | 是（只发布终稿） |

结构验证与建议性审计都不等于目标软件视觉验收；最后一次放映仍需 PowerPoint/WPS 实看。
