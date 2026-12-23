# 模板成稿与用户自带模板

`motion-ppt` 已吸收 `GordenPPTSkill` 的核心思路：**先确定内容与静态版式，再编排动效**。模板路线只改文字与真实图表数据，不移动、缩放或重设形状样式，从而保留模板的视觉完成度。

## 1. 模板写回会做什么

`build` 命令执行四件事：

1. 读取 `edits.json` 的 `selected_slides`，按给定顺序保留模板页面并删除未选页面；
2. 在裁剪前，按原模板页号找到目标形状/段落/run，只替换文字；
3. 可选更新原生 PowerPoint 图表的类别、系列数值与标题；
4. 写出新 `.pptx` 并重新打开校验，不覆盖模板或 `edits.json`。

其它内容——位置、尺寸、字号、字体、颜色、图片、组合、页面关系和未被 `motion-ppt` 重写的 XML——由 `python-pptx` 保留。已有对象动画通常也能原样穿过；已用 Gorden 动画模板实测。

## 2. 查模板

仓库不内置模板包（第三方模板素材有二次分发限制）。模板库由 `--library <目录>` 或环境变量 `MOTION_PPT_TEMPLATE_LIBRARIES` 提供，例如本地 `GordenPPTSkill/templates`（完整 21 套）；也可直接使用用户自带 `.pptx`，或把模板包放进技能的 `templates/library/` 目录。

```powershell
$py = "C:\Python313\python.exe"
$skill = "<本 SKILL.md 所在目录>"           # 例如 C:\Users\31936\.agents\skills\motion-ppt
$cli = "$skill\scripts\motion_ppt.py"
$lib = "<GordenPPTSkill 目录>\templates"     # 例：C:\Users\31936\.agents\skills\GordenPPTSkill\templates

& $py -X utf8 $cli templates list --library $lib
& $py -X utf8 $cli templates show minimal-business-summary --library $lib
& $py -X utf8 $cli templates show minimal-business-summary --slides 1,2,4 --library $lib
```

`templates show` 会给出简介、页面角色、每页推荐用途和可编辑槽数量；加 `--slides` 后显示具体 `slot_id`、`current_text`、`max_chars`、字号层级与 `guidance`。需要机器处理时加 `--json`。

选页原则：

- **先让用户挑模板**：从 `templates list` 按题材和风格筛出 3 个候选，每个给出“模板名 + 风格/适用 + 预览图（`preview.png` 路径或渲染结果）”，并明确告诉用户可以“换一批”；没有 `preview.png` 时先 `templates show` 或用 `render_pptx_preview.ps1` 渲染首页。用户选定后才开始 `edits scaffold`；用户明确说“你决定”时，在交付说明里写明选择理由；
- 先看 `page_roles` 与 `use_for`，按大纲选页；
- 模板有封面/目录/章节页/结束页才使用对应角色，不拿内容页硬充封面；
- 选 `skip_pages` 之外的页面；`editable: false` 的装饰序号通常不改；
- 改了目录章节名，要同步改对应分页与正文面包屑；
- 同层级标题保持相同字号，靠重写措辞控制长度。

## 3. 从外部模板库或用户模板成稿

### 3.1 生成 `edits.json` 脚手架

```powershell
& $py -X utf8 $cli edits scaffold minimal-business-summary `
  "out\edits.json" --slides 1,2,4,16 --library $lib
```

不传 `--slides` 时，优先使用模板的 `recommended_pages_for_short_deck`；没有推荐时使用全部页面。

脚手架为每个 `editable != false` 的槽生成一条：

```json
{
  "slide": 1,
  "slot_id": "cover_title_cn",
  "new_text": "工作计划模板",
  "current_text": "工作计划模板",
  "role": "封面主标题",
  "address": {"shape_id": 46, "paragraph": 1, "run": 0},
  "_todo": true,
  "max_chars": 14,
  "guidance": "6-12 字中文主标题"
}
```

### 3.2 填写内容

- 把每个 `new_text` 改成最终文案；
- 全部替换后删除 `_todo`；
- `current_text`、`role`、`max_chars`、`guidance` 是元数据，`build` 不写回 PPT；
- 某些槽需要保留模板原词（例如“目录”），也保留其 `new_text` 并删除 `_todo`。

编辑铁律与 Gorden 一致：

1. **只替换文字**，不通过改字号、缩小文本框来塞字；
2. **不保留示例占位词**；完成后所有 `editable` 槽都应被覆盖；
3. `max_chars` 是软参考与出框提示，不是截断线；**禁止用 `...`、`…`、`等等` 截断半句话**，太长就重写成完整、精炼的表达，或换更宽的版式；
4. 数字、序号、百分比在 `editable: false` 时默认不动；
5. 同层级标题保持相同字号，章节名前后一致；
6. 装饰性进度条、圆环、箭头不会因文字改了而自动改变形状比例；真实数据优先用原生图表页。

### 3.3 构建静态成稿

```powershell
& $py -X utf8 $cli build minimal-business-summary `
  "out\edits.json" "out\base.pptx" `
  --library $lib --strict --report "out\build-report.json"
```

（模板来自外部库且未设 `MOTION_PPT_TEMPLATE_LIBRARIES` 时，`show` / `edits scaffold` / `build` 都要带 `--library $lib`；模板在 `templates/library/` 或用户 `.pptx` 时不需要。）

`--strict` 的准确含义：

- 缺形状、缺段落、缺 run、`slot_id` 不存在：始终报错；
- `expected_text`/`current_text` 不匹配：`--strict` 时报错，默认只警告；
- 选中页有可编辑槽没有出现在 `edits`：`--strict` 时报错；
- 脚手架条目仍带 `_todo: true`：`--strict` 时报错；
- 容量偏长与疑似省略号：只报告，不会阻断；`--fail-on-overflow` 可单独把容量提示升级为错误。

`--allow-partial` 可配合 `--strict` 放行未填槽与 `_todo`；`--overwrite` 允许覆盖已存在的输出文件；模板源文件与 `edits.json` 永远不能被输出覆盖。

## 4. `edits.json` 完整字段

```json
{
  "template_slug": "minimal-business-summary",
  "selected_slides": [1, 2, 4, 16],
  "edits": [
    {"slide": 1, "slot_id": "cover_title_cn", "new_text": "2027 年度工作复盘"}
  ]
}
```

- `selected_slides`：原模板 1-based 页号，按输出顺序排列；必须唯一。当前版本不支持同一张模板页被克隆多次。
- `slide`：编辑针对的原模板页号，裁剪前应用；未选中页的 edit 会被忽略并计入报告。
- `slot_id`：按 `detail.json` 解析地址，推荐。
- `address`：无 detail 或需要精确控制时使用：
  - `{"shape_id": 46, "paragraph": 1, "run": 0}`：改单个 run；
  - `{"shape_id": 46, "paragraph": 1}`：改整段，写入 run 0 并清空该段其它 run，保留 run 0 的格式。
- `expected_text`：可选校验原文字；不匹配时由 `--strict` 决定是否报错。
- `new_text`：字符串；空字符串表示有意清空。

同一槽多次出现时按顺序应用，最后一次生效。

### 原生图表

`detail.json` 的 `data_charts` 会列出可改图表。写法：

```json
{
  "slide": 8,
  "address": {"shape_id": 12},
  "chart_title": "季度收入趋势",
  "chart_data": {
    "categories": ["一月", "二月", "三月"],
    "series": [{"name": "营收", "values": [12, 18, 26]}]
  }
}
```

`chart.replace_data(...)` 更新数据；图表类型、坐标轴范围与单点配色仍由模板决定。装饰形状组和图片图表不能按数据自动重画。

## 5. 用户自带模板

### 5.1 直接使用 `.pptx`

不需要先转换格式。没有 `detail.json` 时，脚本自动分析形状、段落与容量，并生成确定性的 slot id：`s{页号}_sh{shape_id}_p{段落索引}`。

```powershell
& $py -X utf8 $cli templates show "D:\deck\我的模板.pptx" --slides 1-5
& $py -X utf8 $cli edits scaffold "D:\deck\我的模板.pptx" `
  "out\my-edits.json" --slides 1,3,5,7
& $py -X utf8 $cli build "D:\deck\我的模板.pptx" `
  "out\my-edits.json" "out\my-base.pptx" --strict
```

自动分析会：

- 递归识别普通形状与组合内的文本；
- 以整段为默认替换单位，保留该段首个 run 的字体/字号/颜色；
- 估算文本框容量、字号层级与页面角色；
- 记录原生图表。

自动角色（封面/目录/正文/结束/模板宣传）与容量只是启发式结果，重要模板应查看 `templates show` 或渲染预览后人工校正。

### 5.2 打包成可复用模板

```powershell
& $py -X utf8 $cli templates extract "D:\deck\我的模板.pptx" `
  "D:\templates\my-pack" --slug my-pack --name "我的模板"
& $py -X utf8 $cli templates list --library "D:\templates"
& $py -X utf8 $cli build my-pack "out\edits.json" "out\final.pptx" `
  --library "D:\templates" --strict
```

`extract` 在目标目录写入 `template.pptx`、`detail.json`、`intro.md`；若源 `.pptx` 同目录有同名 `.png`，会复制为 `preview.png`。目标目录非空时需要 `--force`。

Gorden 的完整 21 套模板可以直接作为外部库（仓库不随附）：

```powershell
& $py -X utf8 $cli templates list `
  --library "<GordenPPTSkill 目录>\templates"
```

### 5.3 需要「先解析再模仿」时走路线 A2

如果用户给的是一份**需要被模仿的 PPT**，而不只是换字的模板，先跑 `imitate analyze` 读出结构、图层关系、动画效果与逻辑流，再按模仿蓝图决定选页与改法；要直接在原稿上改时必须先备份（`imitate backup` 或 `imitate build --in-place`，SHA256 校验通过才写回）。详见 [`reference-imitation.md`](reference-imitation.md)。

## 6. 边界

- 当前不支持同一模板页在 `selected_slides` 中重复克隆；
- 不把表格单元格当成 slot；如模板使用原生表格，需先拆成文本框或扩展脚本；
- 不动态修改图表类型、坐标轴、系列数量承诺或单点样式；
- 构建只做文字/图表替换与页面裁剪，不修模板自身的视觉缺陷；
- 模板选择和结构校验不能证明视觉完成度。目标环境若有 PowerPoint COM 或可用渲染器，应导出 PNG/PDF 检查字体回退、换行、溢出与版式；动画仍应在目标播放器检查；
- 仓库不随附 Gorden 模板素材；本地加载 Gorden 模板仍受其“仅供个人学习研究、禁止商业使用/二次分发”授权约束。
