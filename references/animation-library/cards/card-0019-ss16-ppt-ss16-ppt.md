# SS16 PPT动态创意丝滑切换过渡页模板（`card-0019-ss16-ppt-ss16-ppt`）

> **一句话公式**：SS16 PPT动态创意丝滑切换过渡页模板 靠相邻状态页之间的 Morph 连续插值推进：同名对象匹配 11 个、位移 8 个、缩放 8 个、新进入 67 个；运动由两页同名对象的坐标/尺寸/角度差承担，而非逐对象弹入。

## 调用场景

- 适合：章节导航、目录揭示与章节间丝滑过渡；前后状态共享对象、希望连续位移/缩放/旋转而非闪现的场景
- 不适合：相邻页对象类型不同或无法保持同名配对时（会退化为淡化）；信息量过大的正文页；先精简为一页一个结论再做动效
- 内容形状：固定目录栏或状态页骨架 + 可换位的标题/内容卡
- 来源套系：高端动态快闪年终总结模板（SS 60 套）

## 样本证据

- 源文件：`templates/library/高端ppt模板屎盆子镶金边PPT素材高端动态快闪年终总结模板/SS 屎盆子镶金边ppt合集60套/SS16 PPT动态创意丝滑切换过渡页模板/SS16 PPT动态创意丝滑切换过渡页模板.pptx`
- 页面规模：12 页，对象动画页 0，Morph 边 12，转场页 12
- 代表页：第 5 页 → 第 6 页
- 同类可复核页：第 1, 2, 3, 4, 6, 7 页
- 引擎：morph+transition
- 时长：无
- 方向/状态差：grow×6；left+up×6；shrink×2；left+down×1；right+down×1
- Morph 统计：匹配 11、移动 8、缩放 8、旋转 0、换图 0；转场时长 800–2000 ms（中位 2000 ms）

## 原理
这套动画的运动不是靠页内 `p:timing` 逐对象补间，而是靠相邻两页之间**同名对象的几何差**：模板先做出第 N 页和第 N+1 页两张完整静态稿，只改变对象的 `x / y / cx / cy / rotation`，由 Morph 在页面交接时连续插值。对象名（或 `!!key`）一致、对象类型一致是成立的前提；一旦相邻页换了形状类型或名字对不上，就只能交叉淡化。

## 制作方法
1. **静态状态页**：按状态数量复制页面，只移动/缩放/旋转延续对象，保持对象类型不变。
2. **命名配对**：给延续对象统一强制名，例如 `!!item-01`、`!!panel-01`、`!!photo-01`；链式页面要沿用上一拍已经改成的 `!!key`，或用 `morph_pairs` 显式配对。
3. **写入转场**：只在目标页写 `transition`，不要写 `effects`；常规汇报用 1.2–1.5s，原模板节奏见样本证据。
4. **避免打架**：正在 Morph 的对象不要再叠入场、退出或路径动画。

**代表页第 5 页的安全配方**（`cards/json/card-0019-ss16-ppt-ss16-ppt.json`）：

```json
{
  "version": 1,
  "slides": [
    {
      "slide": 6,
      "transition": {
        "effect": "morph",
        "duration": 1.4,
        "effect_options": {
          "morph_by": "object"
        }
      }
    }
  ]
}
```

```powershell
& $py -X utf8 $cli lint "out\base.pptx" "cards\json\card-0019-ss16-ppt-ss16-ppt.json"
& $py -X utf8 $cli rehearse "out\base.pptx" "cards\json\card-0019-ss16-ppt-ss16-ppt.json"
& $py -X utf8 $cli apply "out\base.pptx" "cards\json\card-0019-ss16-ppt-ss16-ppt.json" "out\final.pptx"
& $py -X utf8 $cli validate "out\final.pptx"
```

## 原样本与安全改写

原模板依赖同名对象与整页状态复制；迁移到普通成稿时优先主动命名 `!!key`，并确保相邻页的对象类型（图片对图片、组合对组合）一致。
- 原样本结构较干净，按上述参数范围与命名规范复刻即可；不要添加原稿没有的强调或循环。

## 常见误用
- 相邻页对象类型不同或无法保持同名配对时（会退化为淡化）
- 信息量过大的正文页；先精简为一页一个结论再做动效
- 只按文件名判断动画：文件名带“动画”不等于真有运动；以样本证据中的页号、引擎和参数为准。
- 把换色版当新动画：同一套版式的五色版共享机制，不另造条目。

## 验收

- 结构：`validate` 通过，`inspect --slides ...` 回读对象名、触发、起点和转场与配方一致。
- 节奏：`rehearse` 核对每拍起止、并列间隔与点击组；自动换页不要抢在讲述前揭晓结论。
- 画面：在目标 PowerPoint / WPS 中看首屏、动作中途、末帧和回退；Morph 逐对确认 `!!key` 与旋转方向。本档案的样本证据来自 OOXML 结构与静态巡检，尚未逐帧放映全部源页。

## 关联机制文档

- [morph-masked-section-transition](../patterns/morph-masked-section-transition.md) · 覆盖 12 页
- [transition-morph](../patterns/transition-morph.md) · 覆盖 6 页
- [transition-push](../patterns/transition-push.md) · 覆盖 1 页
- [transition-shape](../patterns/transition-shape.md) · 覆盖 1 页
- [transition-wipe](../patterns/transition-wipe.md) · 覆盖 1 页
