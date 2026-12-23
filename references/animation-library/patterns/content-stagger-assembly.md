# 错峰内容组装（`content-stagger-assembly`）

> **一句话公式**：先让页眉落定，再把完整信息块按阅读顺序逐拍放回原位；每个“卡片/条目”作为一个整体进入。

## 调用场景

- 适合：普通内容页、卡片、左右分栏、数据说明、目录、章节结论。
- 不适合：只有一个主视觉的封面；内容之间有连续位置关系的轮播或转盘。
- 内容形状：3–8 个同级信息块，演讲者希望视线按“标题 → 第一点 → 第二点”移动。

## 样本证据

- 主样本：`最新500页全动画PPT模板/【动画版】500页创意图文排版PPT模板-深青版.pptx`，其余四色版结构相同，只计一套。
- 第 109 页：3 个组合全部 `entrance_fly`，1000ms，起点为 0 / 200 / 400ms。
- 第 112–124 页：文字多为 500ms 淡入，视觉组为 750ms 飞入，常见 250ms 错峰。
- 第 444 页：出现飞入、淡入、强调的复合链，说明高密度样张会用更细的部件级节奏。
- 引擎：单页对象 timing，自动触发。

## 原理

模板没有给 588 页各发明一种动画；它反复使用同一种层级语法：先建立页眉，再按内容块错峰，最后把同块底色、序号、图标和文字一起送入。读者因此把延迟理解为“讲述顺序”，而不是对象各自随机发生。

## 制作方法

1. 先完成静态终版，把卡片底板、序号、图标、标题、正文组合成一个逻辑条目；只有整页底图、页脚和纯装饰不跟读。
2. 给对象稳定命名：`Header`、`Card 1`、`Card 2`、`Metric 1`。
3. 按“一拍一个意思单元”写计划。下面是四张卡片的自动版：

```json
{
  "version": 1,
  "slides": [
    {
      "slide": 1,
      "transition": {"effect": "fade", "duration": 0.35},
      "effects": [
        {"shape": "Header", "effect": "entrance_fade", "trigger": "with-previous", "delay_ms": 0, "duration": 0.45},
        {"shape": "Card 1", "effect": "entrance_rise_up", "trigger": "with-previous", "delay_ms": 350, "duration": 0.55},
        {"shape": "Card 2", "effect": "entrance_rise_up", "trigger": "with-previous", "delay_ms": 600, "duration": 0.55},
        {"shape": "Card 3", "effect": "entrance_rise_up", "trigger": "with-previous", "delay_ms": 850, "duration": 0.55},
        {"shape": "Card 4", "effect": "entrance_rise_up", "trigger": "with-previous", "delay_ms": 1100, "duration": 0.55}
      ]
    }
  ]
}
```

4. 现场讲解需要停顿的地方，把下一拍改成一次 `on-click`，同拍其它部件仍为 `with-previous`。不要把四张卡的一行行文字拆成四个点击。
5. 文字默认淡入；图块和卡片可从所在侧飞入；数字主卡可以用缩放。普通页同级条目保持同效果、同时长、等间隔。

## 原样本与安全改写

原 500 页模板经常叠加 `entrance_fade + path_down/up`，并把静态版式按路径终点摆放。它能成立，是因为路径结束后对象永久留在偏移位置。普通成稿应改用 `entrance_rise_up`、`entrance_fly`、`entrance_fade` 或 `entrance_zoom`，让终帧回到静态版式原位。

## 常见误用

- 只给文字入场，底板、序号、图标停在页面上等它，形成“框先出现、字后落下”。
- 按 y 坐标自动聚组；同排的不同卡片会被误并成一拍。
- 同级卡片使用不同效果或不等间隔，失去顺序含义。
- 一页超过 5 个内容拍仍继续错峰，观众还没看清就开始下一页。

## 验收

`rehearse` 检查每拍的成员和起止时间，`lint` 不应报 `peer-*`、`header-not-first` 或 `coverage` 类分组问题。PowerPoint 中看首屏、第二拍中途和末帧：首屏不应只剩页眉，末帧必须与静态版完全重合。

