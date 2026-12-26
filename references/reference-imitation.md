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

## 6. 图片版 PPT → 可编辑底稿（`imitate rebuild`）

很多在线 AI PPT 工具默认交付「图片版 PPTX」：每页一整张图，视觉完整但无法改字、换图、加动画。`imitate rebuild` 把这类文件反向拆成可编辑底稿，再接回上面的模仿链路。**它从不修改源稿**，只写新文件。

```powershell
# 1) 自动 OCR 重建（需要本机 OCR 后端或配置自定义命令）
& $py -X utf8 $cli imitate rebuild "D:\deck\图片版.pptx" `
  --output "out\可编辑底稿.pptx" --mode text --report "out\rebuild-report.json"

# 2) Agent / 用户看图逐页标注（无需 OCR 引擎，可拆出独立图片）
& $py -X utf8 $cli imitate rebuild "D:\deck\图片版.pptx" `
  --output "out\可编辑底稿.pptx" --mode elements `
  --regions "out\regions.json" --inpaint auto --slides 1-10

# 3) 接管底稿
& $py -X utf8 $cli edits scaffold "out\可编辑底稿.pptx" "out\edits.json"
#    填 new_text、删 _todo 后 imitate build；或 auto-plan → apply 加原生动画
```

`regions.json` 格式（每页可给 `text`、`images`、`erase` 三类区域，坐标用英寸 `box_in` 或像素 `box_px` 二选一）：

```json
{
  "slides": [
    {
      "slide": 1,
      "text": [
        {"box_in": [1.0, 1.0, 8.8, 1.2], "text": "年度工作汇报", "size_pt": 32, "color": "FFFFFF", "bold": true}
      ],
      "images": [
        {"box_in": [10.0, 2.5, 2.5, 3.33]}
      ],
      "erase": [
        {"box_in": [1.0, 5.5, 4.0, 0.8]}
      ]
    }
  ]
}
```

| 选项 | 行为 |
|---|---|
| `--mode image` | 只把整页图规整为原生全幅图片并输出结构清单；无 OCR 依赖 |
| `--mode text`（默认） | OCR 识别文字 → 擦除底图文字区 → 重建原生文本框（自动推断字号与对比色） |
| `--mode elements` | 在 `--regions` 下额外把 `images` 区域裁成独立 PPT 图片对象，可移动、可替换 |
| `--inpaint auto/off/cv2/neighbor` | 文字区背景修补；优先 OpenCV TELEA，退化到 Pillow 邻域均值（报告标 `approximate`） |
| `--ocr-lang` | 默认 `chi_sim+eng`，按本机 OCR 后端语言包调整 |

OCR 后端按运行时探测，不硬编码任何服务或密钥：

- `pytesseract` + `tesseract` 可执行文件、`easyocr`、`paddleocr`；
- 环境变量 `MOTION_PPT_OCR_COMMAND`（JSON 数组字符串），或 `asset-sources.json` 中的 `ocr.command`，占位符 `{input}` / `{output}` / `{lang}`，命令把识别结果写成 `{"regions": [{"box_px": [x,y,w,h], "text": "...", "confidence": 90}]}` 到 `{output}`；
- 以上都不可用时，直接传 `--regions` 由 Agent/用户看图标注，同样得到完整可编辑底稿。

**边界与验收**：

- 只处理「纯整页图片页」；含原生对象的混合页默认保持原样，仅在显式 `--regions` 时才替换底图并保留原有原生形状；
- 照片/截图里的文字、融入背景的光效与倒影、渐隐或相互遮挡的图形仍可能留在底图，类似旁门「不可单独编辑」清单；
- 报告会标出 `min_confidence < 60` 的页与 `approximate` 修补页，交付前重点目检；
- 重建底稿已过 `validate_deck`，但视觉完成度与文字换行仍需在 PowerPoint / WPS 核对（可配合 `visual-audit`）。
