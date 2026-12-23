# 参考 PPT 解剖、模仿与先备份原位修改

当用户给出「一份 PPT 模板 / 一份需要被模仿的 PPT + 自己的主题与需求」，走本流程。区别于 §2 的「按模板换字」：这里**先读懂原稿**，再决定是生成新副本还是直接在原稿上修改；凡原位修改，**必须先做 SHA256 校验备份**。

## 1. 标准流程

```powershell
$py = "C:\Python313\python.exe"          # 当前 Python 3.10+
$skill = "<本 SKILL.md 所在目录>"
$cli = "$skill\scripts\motion_ppt.py"
$ref = "D:\deck\参考稿.pptx"

# 1) 深度解剖：结构、逻辑流、版式家族、视觉 DNA、图层 z-order/组合、动画与转场、模仿蓝图
& $py -X utf8 $cli imitate analyze $ref --report "out\anatomy.md" --out "out\anatomy.json"

# 2) 由解剖报告的模仿蓝图确定 selected_slides 与文本替换范围
& $py -X utf8 $cli edits scaffold $ref "out\edits.json" --slides 1,2,4,16
#    填 new_text、处理 chart_data、删除所有 _todo

# 3) 两条落地路线二选一
#    A. 新副本（默认，不动原稿）
& $py -X utf8 $cli imitate build $ref "out\edits.json" --output "out\my-deck.pptx" --strict

#    B. 原位修改（强制先备份；备份失败或动画丢失检查不通过则拒绝写回）
& $py -X utf8 $cli imitate backup $ref --backup-dir "D:\deck\backup"
& $py -X utf8 $cli imitate build $ref "out\edits.json" --in-place --strict --backup-dir "D:\deck\backup"
```

`imitate build --in-place` 内部**自己也会强制调用 `backup_source()`**，即使跳过第 3 步 A/单独的 `imitate backup` 也不会无备份写回。备份默认落在源 PPT 同级的 `backup/` 目录，命名 `<原名>.<YYYYMMDD-HHMMSS>.pptx`，并逐字节比对 SHA256；校验不一致时删除该备份并中止修改。

## 2. `imitate analyze` 到底读出什么

报告（`--report` Markdown / `--out` JSON）包含：

| 字段 | 内容 | 用途 |
|---|---|---|
| `logic_flow` | 逐页角色、章节号、标题线索、动画行数、转场、Morph 依据、媒体 timing | 判断叙事骨架与哪些页该保留/跳过 |
| `layout_families` | 按「角色 + 顶层形状数 + 形状类型序列」聚类的同构页 | 找到可复用的代表版式，避免选到孤立页 |
| `visual_dna` | 页面尺寸、字体、字号层级、显式填充色、形状类型、原生图表 | 新文案配色/字数沿用原稿视觉约束 |
| `layers` | 每页 OOXML `p:spTree` 与 `p:grpSp` 的 z-order、组合层级、遮挡与配套组件提示 | 知道谁压在谁上面、文字与装饰是否同拍入场 |
| `animation_dna` | 对象动画总数/高频效果、转场、Morph 页、媒体 timing、触发器与 `path_*` 风险 | 决定「保留原 timing」还是「新增动效要避开哪些页」 |
| `blueprint` | 推荐选页、建议跳过、保留母版/动画开关、可改槽总数、后续命令 | 直接转成 `edits.json` 与构建命令 |

说明：颜色统计只含显式 `srgbClr`；主题色与渐变需打开源稿目检。`analysis_scope` 明确写出这是 OOXML 静态解析，真实放映节奏与视觉效果仍需在 PowerPoint / WPS 中检查。

## 3. 三种模仿深度

1. **换文案 + 选页（推荐默认）**：`imitate analyze` → `edits scaffold` → `imitate build`。保留母版、版式、组合、原生图表与保留页上的对象动画/转场。
2. **换文案 + 增补/重排动效**：在上面基础上，对新副本跑 `motion scaffold` → `auto-plan` 或查动画卡 → `rehearse` → `apply` → `validate`。不要覆盖含 `path_*`、媒体 timing 或点选触发的既有 timing 页；详见 [`animation-anatomy.md`](animation-anatomy.md)。
3. **只借鉴视觉 DNA 与逻辑骨架做全新稿**：把报告的 `logic_flow` / `visual_dna` 当输入，走路线 B 原创，或 `templates extract` 打包后复用。

## 4. 原位修改的安全契约

- **备份优先**：`backup_source()` 在任何写盘之前执行，SHA256 校验通过才允许后续构建。
- **失败不破坏源稿**：`edits.json` 非法、`selected_slides` 越界、`build` 失败或 `validate_deck` 失败时，源 PPT 字节不变，备份保留可回滚。
- **动画守恒闸门**：构建完成后比对保留页的动画行数与转场；若出现丢失，默认**中止覆盖**并保留备份，提示 `--allow-animation-loss` 仅在人工确认后才放行。
- **原子写回**：临时目录内构建与校验，最后 `os.replace()` 覆盖源 PPT；临时目录在 `finally` 清理，构建报告中的 `template.path` / `output` 回写为真实源路径，不留已删除的临时路径。
- **不覆盖已有终稿前先问用户**：见 [`user-communication.md`](user-communication.md) 硬门；本工具的备份是安全网，不替代用户授权。

## 5. 已知边界

- 与 `build` 一致：`selected_slides` 必须唯一，不支持克隆同一页；表格单元格暂不作为可替换 slot；
- 动画守恒检查比较的是「保留页动画行数 + 转场」，不是逐行 XML 字节比对；复杂自定义/触发器动画请额外在目标播放器核验；
- 原稿含媒体 timing、`path_*`（`fill=hold`）或点选触发器时，报告会列在 `animation_dna.risks`，新增动效需绕开这些页；
- 静态解析不能证明视觉完成度；本地有 PowerPoint COM 时可用 `render_pptx_preview.ps1` 导出逐页 PNG 目检。
