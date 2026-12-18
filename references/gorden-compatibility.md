# 与 GordenPPTSkill 的整合与兼容性

`motion-ppt` 已把 GordenPPTSkill 的“做 PPT”能力并入自身工作流，不再只是动画插件。两条来源路线现在统一到一个 CLI 与同一份技能说明中。

## 1. 已整合的 Gorden 能力

| GordenPPTSkill 能力 | 在 motion-ppt 中的实现 |
|---|---|
| 模式 A：模板库选页、换字 | `templates list/show`、`edits scaffold`、`build`；模板库由 `--library` 加载（仓库不内置模板） |
| Gorden 完整 21 套模板 | 可用 `--library "<GordenPPTSkill 目录>\templates"` 直接加载全部 21 套 |
| 模式 B：用户自带 `.pptx` 模板 | 直接传 `.pptx` 路径，自动分析槽位；也可 `templates extract` 打包 |
| 模式 C：不套模板、原创简洁设计 | `original list/preview/scaffold/build`：6 主题（须由用户选定）、16 版式（含 4 种配图版式）、可继续动画 |
| 只改文字、不动排版 | `build` 只改 run/段落文本与原生图表数据；不改位置、尺寸、颜色、字号 |
| 容量与省略号提醒 | 复用并扩展 `check_overflow` 思路；容量提示默认不阻断 |
| 完整替换占位文字 | 脚手架标记 `_todo`；`build --strict` 检查所有 editable 槽是否覆盖 |
| 页面角色与模板注意事项 | 模板包沿用 `detail.json` 的 `page_roles`、`skip_pages`、`cautions`（如 Gorden 模板包） |
| 保留已有动画 | `python-pptx` 保留 timing；实测带动画的 Gorden 模板换字/裁页后动画指纹保持 |

## 2. 相对原 Gorden 流程的扩展

### 2.1 模板源更灵活

- 同名 slug 可来自 `templates/library/`、`--library DIR` 或 `MOTION_PPT_TEMPLATE_LIBRARIES`；
- `--library` 可指向模板库根目录，也可指向 `GordenPPTSkill` 根目录；
- `templates extract` 把任意用户 `.pptx` 变成含 `template.pptx` / `detail.json` / `intro.md` 的标准模板包；
- 不打包也能直接 `build user.pptx edits.json out.pptx`。

### 2.2 用户模板自动分析

原 Gorden 模式 B 主要让 AI 现场读 shape/run 并写 explicit address。现在
`templates show user.pptx` / `edits scaffold user.pptx` 会自动生成：

- 每页、每段的稳定 slot id：`s{slide}_sh{shape_id}_p{paragraph}`；
- 地址、原文字、字号估计、容量估计、页面角色与原生图表清单；
- 确定的 `detail.json` 结构，可直接打包复用。

启发式角色与容量仍需在重要模板上核对，尤其是组合内形状、艺术字或特殊版式。

### 2.3 校验语义更清晰

`build --strict` 关注交付正确性：

- 缺失 `slot_id` / shape / paragraph / run；
- `expected_text` 不匹配；
- 选中页有可编辑槽没有出现在 `edits`；
- 脚手架条目仍是 `_todo: true`。

容量超限与疑似省略号仍只报告，避免像“硬上限”一样诱导截断；只有
`--fail-on-overflow` 会把容量提示升级为错误。`--allow-partial` 可临时放宽覆盖检查。

### 2.4 与原生动画直接衔接

Gorden 原脚本没有动画编排 API。motion-ppt 新增：

- `auto-plan`：从静态成稿生成可审阅的 `calm / business / teaching / showcase` 动画 spec；
- `inspect / scaffold / apply / validate`：对指定页写原生 timing、路径、循环、点击触发、转场与 Morph；
- `Chrome*` / `Decoration*` 形状不进入自动动画，避免页脚与装饰线被错选。

### 2.5 原创模式增强

保留 Gorden 模式 C 的原则（单一主色 + 强调色、留白、标准字号层级、不堆装饰、不嵌套卡片），并扩展为：

- 6 套完整主题，区分浅色内容页与深色封面/章节/引用页；
- 16 种语义版式（12 种文字版式 + 4 种配图版式）；
- 统一的 `deck.json` schema、脚手架、严格占位检查与原子输出；
- 语义化形状命名与单形状卡片，便于后续原生动画。

与原指南的差别：原指南把所有“颜色丰富/插画/客户提案”都建议优先用模板；本技能仍可给出模板建议，但**不强迫用户选模板**，无模板时随时可用原创系统成稿。

## 3. 已实测的兼容性

1. `python-pptx` load/save `red-teaching-models`：30 页对象动画指纹全部一致；
2. Gorden `build_pptx.py` 实际换字后，原对象动画指纹一致；
3. motion-ppt `build` 从 `red-teaching-models` 选 1 页、保持全部槽文字并输出，slide 1 的 10 个动画效果指纹与模板完全一致；
4. motion-ppt `apply` 对 Gorden 动画模板只改转场：30 页原动画指纹保留，除目标 slide 部件外其余包部件字节不变，目标页 `p:cSld` 不变；
5. 模板成稿、用户模板、原创模式都能继续 `auto-plan → apply → validate`。

这些结果证明 XML、包结构、文本与动画语义保真；最终字体回退、换行和动画播放仍需在目标 PowerPoint 视觉验收。

## 4. 推荐组合流程

### 有模板

```text
模板 slug / 用户 .pptx
  → templates show（选页）
  → edits scaffold（写全部槽）
  → 填文案，删 _todo
  → build --strict（静态成稿）
  → auto-plan（或手写 spec）
  → apply → validate
```

### 无模板

```text
内容大纲
  → 选择主题与每页语义版式
  → 写 deck.json
  → original build（静态成稿）
  → auto-plan（或手写 spec）
  → apply → validate
```

## 5. 迁移差异与注意

- `build` 的输出默认拒绝覆盖已有文件；重复运行时加 `--overwrite`；
- `selected_slides` 必须唯一，当前不支持同一模板页多次复用；原 `detail.json` 中提到“可重复使用扉页”的说明受此实现限制；
- `edits` 中指向未选中页的项会被忽略并计入报告；
- `build` 默认要求 `edits.json` 明确的 `address` 或 `slot_id`，缺失 shape/段落会直接报错，不再静默跳过；
- 模板源文件与 `edits.json` 不会被输出覆盖；
- 仓库不随附 Gorden 模板；本地加载的 Gorden 模板沿用其个人学习研究限制，请从上游 `GordenSun/GordenPPTSkill` 自行获取。

## 6. 归属

GordenPPTSkill 源码为 MIT（Copyright 2026 GordenSun）；模板视觉素材为单独的“非商业、个人学习研究”授权，**不随本仓库分发**。本技能保留 `LICENSE-GordenPPTSkill.txt` 与 `THIRD_PARTY_NOTICES.md`。
