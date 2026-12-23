# SS13 ppt模板聚光灯效果高级感效果动态课件工作汇报（`card-0016-ss13-ppt-ss13-ppt`）

> **一句话公式**：SS13 ppt模板聚光灯效果高级感效果动态课件工作汇报 通过页面级 morph 转场完成状态交接。

## 调用场景

- 适合：需要按讲述节奏逐项揭示的内容页
- 不适合：信息量过大的正文页；先精简为一页一个结论再做动效
- 内容形状：按阅读顺序排列的同级文本/图形单元
- 来源套系：高端动态快闪年终总结模板（SS 60 套）

## 样本证据

- 源文件：`templates/library/高端ppt模板屎盆子镶金边PPT素材高端动态快闪年终总结模板/SS 屎盆子镶金边ppt合集60套/SS13 ppt模板聚光灯效果高级感效果动态课件工作汇报/SS13 ppt模板聚光灯效果高级感效果动态课件工作汇报.pptx`
- 页面规模：6 页，对象动画页 0，Morph 边 0，转场页 6
- 代表页：第 1 页
- 引擎：transition
- 时长：无
- 方向/状态差：无显式方向参数

## 原理
页面先以静态布局定好终态，再通过 `p:timing` 把同级对象按阅读顺序拆成拍：每拍共享触发事件与起点，拍内部件用 `with-previous` + 微差形成整体感，拍与拍之间用点击或等差延迟推进。对象最终停在版式原位，不依赖路径终点。

## 制作方法
1. **静态布局与命名**：先把终态排好，按语义给对象命名（`Title`、`Card 1`、`Photo 1` 等），同组部件与底板/序号一起归为一个意思单元。
2. **按拍编排**：一拍一个意思单元，拍内用 `with-previous` + 0–120ms 微差，拍间用点击或等差延迟；并列条目效果、时长、间隔必须一致。
3. **落位安全**：用 `entrance_fade/fly/zoom/rise_up/wipe` 回到原位，不把 `path_*` 当落位；强调不要叠在刚入场的行上。
4. **注入验收**：把下面的配方 JSON 中的 `shape` 改成目标对象名，再执行 `lint` → `rehearse` → `apply` → `validate`。

**代表页第 1 页的安全配方**（`cards/json/card-0016-ss13-ppt-ss13-ppt.json`）：

```json
{
  "version": 1,
  "slides": [
    {
      "slide": 1,
      "transition": {
        "effect": "morph",
        "duration": 0.6
      }
    }
  ]
}
```

```powershell
& $py -X utf8 $cli lint "out\base.pptx" "cards\json\card-0016-ss13-ppt-ss13-ppt.json"
& $py -X utf8 $cli rehearse "out\base.pptx" "cards\json\card-0016-ss13-ppt-ss13-ppt.json"
& $py -X utf8 $cli apply "out\base.pptx" "cards\json\card-0016-ss13-ppt-ss13-ppt.json" "out\final.pptx"
& $py -X utf8 $cli validate "out\final.pptx"
```

## 原样本与安全改写

- 原样本结构较干净，按上述参数范围与命名规范复刻即可；不要添加原稿没有的强调或循环。

## 常见误用
- 信息量过大的正文页；先精简为一页一个结论再做动效
- 只按文件名判断动画：文件名带“动画”不等于真有运动；以样本证据中的页号、引擎和参数为准。
- 把换色版当新动画：同一套版式的五色版共享机制，不另造条目。

## 验收

- 结构：`validate` 通过，`inspect --slides ...` 回读对象名、触发、起点和转场与配方一致。
- 节奏：`rehearse` 核对每拍起止、并列间隔与点击组；自动换页不要抢在讲述前揭晓结论。
- 画面：在目标 PowerPoint / WPS 中看首屏、动作中途、末帧和回退；Morph 逐对确认 `!!key` 与旋转方向。本档案的样本证据来自 OOXML 结构与静态巡检，尚未逐帧放映全部源页。

## 关联机制文档

- [transition-fade](../patterns/transition-fade.md) · 覆盖 5 页
- [transition-morph](../patterns/transition-morph.md) · 覆盖 1 页
