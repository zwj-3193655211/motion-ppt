# 等拍时间轴推进（`paced-after-timeline`）

> **一句话公式**：每个节点、标签和说明作为一个完整拍点，按固定节拍从先到后出现；观众不用点击也能读完顺序。

## 调用场景

- 适合：3–7 个阶段的发展历程、项目里程碑、步骤说明、服务流程。
- 不适合：需要演讲者逐段即兴停顿的复杂论证；超过 7 个节点的时间轴。
- 内容形状：线性或可折叠成线的流程。

## 样本证据

- 样本：`SS29 蓝色时间轴原创超酷发展历程时间轴.pptx`。
- 第 1 页：轴线先擦入，随后 6 组“节点 + 年份 + 说明”每隔 500ms 落地，最后一拍是标题。
- 第 5 页：标题与轴线先出，8 个组合从远端到近端每隔 1000ms `entrance_descend`。
- 第 19 页：节点组沿时间轴以 1000ms 间隔推进；同拍说明使用擦除，整页 36 个效果。
- 引擎：对象 timing；主要是 `after-previous + with-previous` 组合。

## 原理

一条轴线建立“同一过程”，固定节拍让节点像依次被时间点亮。一个节点本身可能有形状、完成标记、年份和说明四件对象，但它们属于同一拍，不能按对象数量决定间隔。

## 制作方法

1. 先画最终时间轴；把每个节点、其引线和文字命名成同一编号组，例如 `Step 1 Marker`、`Step 1 Label`。
2. 长轴先擦入，再推进节点；节点间隔使用统一值。下面以 4 步为例：

```json
{
  "version": 1,
  "slides": [
    {
      "slide": 1,
      "effects": [
        {"shape": "Timeline Axis", "effect": "entrance_wipe", "trigger": "with-previous", "delay_ms": 0, "duration": 0.45, "effect_options": {"direction": "left"}},
        {"shape": "Step 1 Marker", "effect": "entrance_zoom", "trigger": "with-previous", "delay_ms": 450, "duration": 0.4},
        {"shape": "Step 1 Label", "effect": "entrance_rise_up", "trigger": "with-previous", "delay_ms": 450, "duration": 0.5},
        {"shape": "Step 2 Marker", "effect": "entrance_zoom", "trigger": "with-previous", "delay_ms": 850, "duration": 0.4},
        {"shape": "Step 2 Label", "effect": "entrance_rise_up", "trigger": "with-previous", "delay_ms": 850, "duration": 0.5},
        {"shape": "Step 3 Marker", "effect": "entrance_zoom", "trigger": "with-previous", "delay_ms": 1250, "duration": 0.4},
        {"shape": "Step 3 Label", "effect": "entrance_rise_up", "trigger": "with-previous", "delay_ms": 1250, "duration": 0.5},
        {"shape": "Step 4 Marker", "effect": "entrance_zoom", "trigger": "with-previous", "delay_ms": 1650, "duration": 0.4},
        {"shape": "Step 4 Label", "effect": "entrance_rise_up", "trigger": "with-previous", "delay_ms": 1650, "duration": 0.5}
      ]
    }
  ]
}
```

3. 现场讲述时，把每步首行改成 `on-click`，其余同拍部件仍用 `with-previous`；不要继续用 8–10 秒无人干预的自动长线。
4. 节点多时缩短每拍间隔，不缩短到看不清；宁可拆成上下两段。
5. 有方向的长轴可用 `entrance_wipe` 从一端生长；节点本身不用路径落位。

## 原样本与安全改写

SS29 是混合节奏库：有的页 500ms 一拍，有的页 1000ms 一拍，还有 36–38 个效果的密集页；不能把任一个数字当全局标准。它还有 `random` 转场，迁移时用 `fade` 或与内容无关的稳定转场。原模板旧效果名和长路径只学“轴线建立 → 节点等拍推进”的关系。

## 常见误用

- 按效果行数设置间隔，导致同一节点的圆点、年份、说明被拆成三拍。
- 轴线还没到下一节点，说明已经出现；或轴线走完整页后节点才开始。
- `after-previous` 和绝对 `delay_ms` 混用却不看排练表，时长逐拍累积失控。
- 每个节点换一种效果，读者把差异误读成信息类型不同。

## 验收

`rehearse` 中所有节点间隔应相同，最后节点出现后至少保留半秒阅读。`lint` 检查同级效果、时长、间隔一致；放映时确认整条时间轴按讲稿顺序被点亮，末帧没有路径偏移。

