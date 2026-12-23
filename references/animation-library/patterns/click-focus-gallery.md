# 点击聚焦图库（`click-focus-gallery`）

> **一句话公式**：缩略图保持可见，点击一项后旧主图退场、对应大图放大就位；每次点击只切换一个焦点。

## 调用场景

- 适合：4–8 张作品、案例、产品图，演讲者要按问题选择下一张。
- 不适合：需要自动连续播放的长图库；无法在目标 PowerPoint 使用 Morph 且对象层级很复杂时。
- 内容形状：固定缩略图索引 + 一块主视觉 + 短说明。

## 样本证据

- 样本：`SS32 10张图逐个放大展示效果.pptx`，同结构另有“10张图逐个放大展示效果.pptx”。
- SS32 两页各有 30 个效果：10 张图的路径、退出、放大强调各 10 个；触发结构约 11 个 `clickEffect` 加 19 个 `withEffect`。
- 代表微节奏：每次点击一组卡片向上移动 1500ms、旧卡退出 1000ms、当前卡做 1000ms 放大强调。
- 引擎：单页对象 timing 状态机。

## 原理

一次点击不是只放大目标，还要让上一焦点退出、目标从小卡变成主卡。旧模板把十张卡都留在同一页，用路径终点、退出和强调模拟换位；能工作，但对象多、路径终点与版式强耦合，后续换字换图很容易错位。

## 制作方法

最稳的方案是把每个焦点做成相邻状态页，用 [`depth-stack-gallery`](depth-stack-gallery.md) 的 Morph。只有要求停在同页或播放器没有 Morph 时，才做单页状态机：

1. 缩略图 `Thumb 1…N` 始终可见；准备主图副本 `Focus 1…N`，全部放在同一主视觉槽，并在静态版中让焦点图处于“入场前”。
2. 用缩略图兼作按钮；给每次点击安排“当前焦点退出 + 新焦点进入”，只让一张处于激活态。
3. 下面示例假设第 1 张先显示，点击第 2 个缩略图时切换：

```json
{
  "version": 1,
  "slides": [
    {
      "slide": 1,
      "effects": [
        {"shape": "Focus 1", "effect": "entrance_zoom", "trigger": "with-previous", "delay_ms": 0, "duration": 0.55},
        {"shape": "Focus 1", "effect": "exit_fade", "trigger": "on-click", "trigger_shape": "Thumb 2", "delay_ms": 0, "duration": 0.25},
        {"shape": "Focus 2", "effect": "entrance_zoom", "trigger": "with-previous", "delay_ms": 0, "duration": 0.6},
        {"shape": "Focus 2", "effect": "exit_fade", "trigger": "on-click", "trigger_shape": "Thumb 3", "delay_ms": 0, "duration": 0.25},
        {"shape": "Focus 3", "effect": "entrance_zoom", "trigger": "with-previous", "delay_ms": 0, "duration": 0.6}
      ]
    }
  ]
}
```

4. 真实使用时给 N 张图生成完整切换图，或限定只能按顺序前进。状态机不是任意组合，除非为每个状态各准备图层。
5. 放大强调只用于当前主图；旧图退出时停止强调，不把同一张图反复叠 `path_* + exit_* + emphasis`。
6. 主图说明和编号应属于焦点组，随它一起进出。

## 原样本与安全改写

SS32 是机制样本，不是建议默认模板。它的 10 张图靠多个保持型路径堆出顺序状态；如果在普通成稿里替换素材，路径距离、图层顺序和最终位置都需重调。推荐把“选择哪张”和“怎样连续移动”分开：能用相邻页就用 Morph；必须单页时只保留简单的缩放/淡入淡出。

## 常见误用

- 点击缩略图 2，但 `trigger_shape` 写成了下一页按钮或焦点图本身。
- 新焦点已经放大，旧焦点仍在下面占着图层。
- 把 10 张图片的说明也交给路径，文字随图片移出边界。
- 只需顺序播放却做 30 个触发效果，演讲者漏点后状态不可预测。

## 验收

`rehearse` 应按按钮列出每次点击后的退出与进入对象；逐个点击验证至少前进、连续切换和回退。只用支持触发器的 PowerPoint/WPS 版本验收，不要把结构通过当成点击可用。

