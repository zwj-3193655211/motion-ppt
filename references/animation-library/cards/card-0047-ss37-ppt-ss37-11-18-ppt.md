# SS37 11.18风车ppt（`card-0047-ss37-ppt-ss37-11-18-ppt`）

> **一句话公式**：SS37 11.18风车ppt 以 上升进入 组成页内动画链，共 4 行，时长 1000–1000 ms（中位 1000 ms）；按触发组逐拍揭示，对象最终回到静态版式原位。

## 调用场景

- 适合：多章节环形导航、要点均分展示与中心聚焦切换；前后状态共享对象、希望连续位移/缩放/旋转而非闪现的场景
- 不适合：相邻页对象类型不同或无法保持同名配对时（会退化为淡化）；信息量过大的正文页；先精简为一页一个结论再做动效
- 内容形状：绕同一圆心的等分扇区/图片 + 中心信息区
- 来源套系：高端动态快闪年终总结模板（SS 60 套）

## 样本证据

- 源文件：`templates/library/高端ppt模板屎盆子镶金边PPT素材高端动态快闪年终总结模板/SS 屎盆子镶金边ppt合集60套/SS37   风车ppt/SS37    11.18风车ppt.pptx`
- 页面规模：4 页，对象动画页 4，Morph 边 4，转场页 3
- 代表页：第 1 页
- 同类可复核页：第 2, 3, 4 页
- 引擎：morph+timing+transition
- 效果链：上升进入 `entrance_ascend`×4（共 4 行）
- 时长：1000–1000 ms（中位 1000 ms）
- 触发：on-click×4
- 方向/状态差：rotate-positive×3
- Morph 统计：匹配 6、移动 0、缩放 0、旋转 3、换图 0；转场时长 2000–2000 ms（中位 2000 ms）

## 原理
页面先以静态布局定好终态，再通过 `p:timing` 把同级对象按阅读顺序拆成拍：每拍共享触发事件与起点，拍内部件用 `with-previous` + 微差形成整体感，拍与拍之间用点击或等差延迟推进。对象最终停在版式原位，不依赖路径终点。
本模板同时含跨页 Morph 与页内 timing：Morph 负责状态之间的连续换位，timing 负责状态内的局部强调或补充揭示，制作时两者分开写，不要叠在同一对象上。

## 制作方法
1. **静态布局与命名**：先把终态排好，按语义给对象命名（`Title`、`Card 1`、`Photo 1` 等），同组部件与底板/序号一起归为一个意思单元。
2. **按拍编排**：一拍一个意思单元，拍内用 `with-previous` + 0–120ms 微差，拍间用点击或等差延迟；并列条目效果、时长、间隔必须一致。
3. **落位安全**：用 `entrance_fade/fly/zoom/rise_up/wipe` 回到原位，不把 `path_*` 当落位；强调不要叠在刚入场的行上。
4. **注入验收**：把下面的配方 JSON 中的 `shape` 改成目标对象名，再执行 `lint` → `rehearse` → `apply` → `validate`。

**代表页第 1 页的安全配方**（`cards/json/card-0047-ss37-ppt-ss37-11-18-ppt.json`）：

```json
{
  "version": 1,
  "slides": [
    {
      "slide": 1,
      "effects": [
        {
          "shape": "文本框 39",
          "effect": "entrance_ascend",
          "trigger": "on-click",
          "delay_ms": 0,
          "duration": 1.0
        }
      ]
    }
  ]
}
```

```powershell
& $py -X utf8 $cli lint "out\base.pptx" "cards\json\card-0047-ss37-ppt-ss37-11-18-ppt.json"
& $py -X utf8 $cli rehearse "out\base.pptx" "cards\json\card-0047-ss37-ppt-ss37-11-18-ppt.json"
& $py -X utf8 $cli apply "out\base.pptx" "cards\json\card-0047-ss37-ppt-ss37-11-18-ppt.json" "out\final.pptx"
& $py -X utf8 $cli validate "out\final.pptx"
```

## 原样本与安全改写

- 下方代表页配方是**安全改写版**：原样本的 `path_*` 路径已按运动方向换成 `entrance_fly`，超长轮播时长压到 0.4–1.5s，同一对象的 exit/emphasis 行已去重；把 `shape` 改成目标对象名后可直接跑 `lint` → `rehearse` → `apply`。
原模板依赖同名对象与整页状态复制；迁移到普通成稿时优先主动命名 `!!key`，并确保相邻页的对象类型（图片对图片、组合对组合）一致。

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

- [chain-entrance-ascend](../patterns/chain-entrance-ascend.md) · 覆盖 4 页
- [timing-click-state-machine](../patterns/timing-click-state-machine.md) · 覆盖 4 页
- [morph-windmill-state](../patterns/morph-windmill-state.md) · 覆盖 4 页
- [transition-morph](../patterns/transition-morph.md) · 覆盖 3 页
