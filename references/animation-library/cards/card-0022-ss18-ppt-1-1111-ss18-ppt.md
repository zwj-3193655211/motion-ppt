# SS18 PPT结尾-愿你我更上一层楼 1结尾用1111（`card-0022-ss18-ppt-1-1111-ss18-ppt`）

> **一句话公式**：SS18 PPT结尾-愿你我更上一层楼 1结尾用1111 以 淡入 + exit_fly + 飞入 组成页内动画链，共 13 行，时长 1000–3000 ms（中位 1000 ms）；按触发组逐拍揭示，对象最终回到静态版式原位。

## 调用场景

- 适合：开场定调、章节封面与收束致谢
- 不适合：用 motion spec 覆盖带媒体 timing 的页（需要先保留原媒体节点）；信息量过大的正文页；先精简为一页一个结论再做动效
- 内容形状：大字标题 + 主视觉锚点 + 简短副标题
- 来源套系：高端动态快闪年终总结模板（SS 60 套）

## 样本证据

- 源文件：`templates/library/高端ppt模板屎盆子镶金边PPT素材高端动态快闪年终总结模板/SS 屎盆子镶金边ppt合集60套/SS18 PPT结尾-愿你我更上一层楼   1结尾用1111/SS18 PPT结尾-愿你我更上一层楼.pptx`
- 页面规模：1 页，对象动画页 1，Morph 边 0，转场页 0
- 代表页：第 1 页
- 引擎：media+timing
- 效果链：淡入 `entrance_fade`×9、exit_fly `exit_fly`×2、飞入 `entrance_fly`×2（共 13 行）
- 时长：1000–3000 ms（中位 1000 ms）
- 触发：with-previous×13
- 方向/状态差：down=底部入场 / 向下生长（3 行）；up=顶部入场 / 向上生长（1 行）

## 原理
页面先以静态布局定好终态，再通过 `p:timing` 把同级对象按阅读顺序拆成拍：每拍共享触发事件与起点，拍内部件用 `with-previous` + 微差形成整体感，拍与拍之间用点击或等差延迟推进。对象最终停在版式原位，不依赖路径终点。

## 制作方法
1. **静态布局与命名**：先把终态排好，按语义给对象命名（`Title`、`Card 1`、`Photo 1` 等），同组部件与底板/序号一起归为一个意思单元。
2. **按拍编排**：一拍一个意思单元，拍内用 `with-previous` + 0–120ms 微差，拍间用点击或等差延迟；并列条目效果、时长、间隔必须一致。
3. **落位安全**：用 `entrance_fade/fly/zoom/rise_up/wipe` 回到原位，不把 `path_*` 当落位；强调不要叠在刚入场的行上。
4. **注入验收**：把下面的配方 JSON 中的 `shape` 改成目标对象名，再执行 `lint` → `rehearse` → `apply` → `validate`。

**代表页第 1 页的安全配方**（`cards/json/card-0022-ss18-ppt-1-1111-ss18-ppt.json`）：

```json
{
  "version": 1,
  "slides": [
    {
      "slide": 1,
      "effects": [
        {
          "shape": "文本框 38",
          "effect": "entrance_fade",
          "trigger": "with-previous",
          "delay_ms": 0,
          "duration": 1.0
        },
        {
          "shape": "文本框 39",
          "effect": "entrance_fade",
          "trigger": "with-previous",
          "delay_ms": 0,
          "duration": 1.0
        },
        {
          "shape": "文本框 40",
          "effect": "entrance_fade",
          "trigger": "with-previous",
          "delay_ms": 0,
          "duration": 1.0
        },
        {
          "shape": "文本框 41",
          "effect": "entrance_fade",
          "trigger": "with-previous",
          "delay_ms": 0,
          "duration": 1.0
        },
        {
          "shape": "文本框 42",
          "effect": "entrance_fade",
          "trigger": "with-previous",
          "delay_ms": 0,
          "duration": 1.0
        },
        {
          "shape": "文本框 43",
          "effect": "entrance_fade",
          "trigger": "with-previous",
          "delay_ms": 0,
          "duration": 1.0
        }
      ]
    }
  ]
}
```

```powershell
& $py -X utf8 $cli lint "out\base.pptx" "cards\json\card-0022-ss18-ppt-1-1111-ss18-ppt.json"
& $py -X utf8 $cli rehearse "out\base.pptx" "cards\json\card-0022-ss18-ppt-1-1111-ss18-ppt.json"
& $py -X utf8 $cli apply "out\base.pptx" "cards\json\card-0022-ss18-ppt-1-1111-ss18-ppt.json" "out\final.pptx"
& $py -X utf8 $cli validate "out\final.pptx"
```

## 原样本与安全改写

- 下方代表页配方是**安全改写版**：原样本的 `path_*` 路径已按运动方向换成 `entrance_fly`，超长轮播时长压到 0.4–1.5s，同一对象的 exit/emphasis 行已去重；把 `shape` 改成目标对象名后可直接跑 `lint` → `rehearse` → `apply`。
原样本含媒体 timing；motion spec 会拒绝覆盖该页，需要保留媒体节点或单独处理。

## 常见误用
- 用 motion spec 覆盖带媒体 timing 的页（需要先保留原媒体节点）
- 信息量过大的正文页；先精简为一页一个结论再做动效
- 只按文件名判断动画：文件名带“动画”不等于真有运动；以样本证据中的页号、引擎和参数为准。
- 把换色版当新动画：同一套版式的五色版共享机制，不另造条目。

## 验收

- 结构：`validate` 通过，`inspect --slides ...` 回读对象名、触发、起点和转场与配方一致。
- 节奏：`rehearse` 核对每拍起止、并列间隔与点击组；自动换页不要抢在讲述前揭晓结论。
- 画面：在目标 PowerPoint / WPS 中看首屏、动作中途、末帧和回退；Morph 逐对确认 `!!key` 与旋转方向。本档案的样本证据来自 OOXML 结构与静态巡检，尚未逐帧放映全部源页。

## 关联机制文档

- [chain-exit-fly](../patterns/chain-exit-fly.md) · 覆盖 1 页
- [chain-entrance-fade](../patterns/chain-entrance-fade.md) · 覆盖 1 页
- [chain-entrance-fly](../patterns/chain-entrance-fly.md) · 覆盖 1 页
- [timing-irregular-stagger](../patterns/timing-irregular-stagger.md) · 覆盖 1 页
- [media-video-playback-commands](../patterns/media-video-playback-commands.md) · 覆盖 1 页
