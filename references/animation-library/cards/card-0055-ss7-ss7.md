# SS7 多图片轮播（`card-0055-ss7-ss7`）

> **一句话公式**：SS7 多图片轮播 以 向左路径 + 擦除进入 + exit_wipe 组成页内动画链，共 19 行，时长 500–15000 ms（中位 10000 ms）；按触发组逐拍揭示，含 15 行 path_* 路径（fill=hold 停在偏移终点，复刻时须预偏移或改用真正入场效果）。

## 调用场景

- 适合：作品集、团队照片、产品多图展示与案例轮播
- 不适合：直接照搬 path_* 落位：默认 fill=hold，会停在偏移终点；信息量过大的正文页；先精简为一页一个结论再做动效
- 内容形状：多个同级图片或图片组合 + 可选焦点大图
- 来源套系：高端动态快闪年终总结模板（SS 60 套）

## 样本证据

- 源文件：`templates/library/高端ppt模板屎盆子镶金边PPT素材高端动态快闪年终总结模板/SS 屎盆子镶金边ppt合集60套/SS7 多图片轮播/SS7 多图片轮播.pptx`
- 页面规模：15 页，对象动画页 15，Morph 边 0，转场页 0
- 代表页：第 3 页
- 同类可复核页：第 1, 2, 4, 5, 6, 7 页
- 引擎：timing
- 效果链：向左路径 `path_left`×13、擦除进入 `entrance_wipe`×2、exit_wipe `exit_wipe`×2、向右路径 `path_right`×2（共 19 行）
- 时长：500–15000 ms（中位 10000 ms）
- 触发：with-previous×19
- 方向/状态差：up=顶部入场 / 向上生长（2 行）；down=底部入场 / 向下生长（2 行）
- 风险参数：`path_*` 共 15 行（会停在终点偏移）

## 原理
模板把「淡入/擦除建形」与「运动路径把对象从画外推回版式位」串在同一对象上：淡入负责可见性，路径负责位移。原版式通常在静态页里预先把对象摆在偏移位置，路径 `fill=hold` 播完就停在那里，所以观众看到的是「到位」而非「飞过又弹回」。
复刻到普通成稿时不能仅复制路径行，必须要么同步预偏移静态排版，要么改用 `entrance_fly` / `entrance_rise_up` 等真正回到原位的入场效果。

## 制作方法
1. **静态布局与命名**：先把终态排好，按语义给对象命名（`Title`、`Card 1`、`Photo 1` 等），同组部件与底板/序号一起归为一个意思单元。
2. **按拍编排**：一拍一个意思单元，拍内用 `with-previous` + 0–120ms 微差，拍间用点击或等差延迟；并列条目效果、时长、间隔必须一致。
3. **落位安全**：用 `entrance_fade/fly/zoom/rise_up/wipe` 回到原位，不把 `path_*` 当落位；强调不要叠在刚入场的行上。
4. **注入验收**：把下面的配方 JSON 中的 `shape` 改成目标对象名，再执行 `lint` → `rehearse` → `apply` → `validate`。

**代表页第 3 页的安全配方**（`cards/json/card-0055-ss7-ss7.json`）：

```json
{
  "version": 1,
  "slides": [
    {
      "slide": 3,
      "effects": [
        {
          "shape": "组合 34",
          "effect": "entrance_fly",
          "trigger": "with-previous",
          "delay_ms": 0,
          "duration": 0.8,
          "effect_options": {
            "direction": "right"
          }
        },
        {
          "shape": "弧形 40",
          "effect": "entrance_wipe",
          "trigger": "with-previous",
          "delay_ms": 0,
          "duration": 0.5,
          "effect_options": {
            "direction": "up"
          }
        },
        {
          "shape": "弧形 39",
          "effect": "entrance_wipe",
          "trigger": "with-previous",
          "delay_ms": 350,
          "duration": 0.5,
          "effect_options": {
            "direction": "down"
          }
        }
      ]
    }
  ]
}
```

```powershell
& $py -X utf8 $cli lint "out\base.pptx" "cards\json\card-0055-ss7-ss7.json"
& $py -X utf8 $cli rehearse "out\base.pptx" "cards\json\card-0055-ss7-ss7.json"
& $py -X utf8 $cli apply "out\base.pptx" "cards\json\card-0055-ss7-ss7.json" "out\final.pptx"
& $py -X utf8 $cli validate "out\final.pptx"
```

## 原样本与安全改写

- 下方代表页配方是**安全改写版**：原样本的 `path_*` 路径已按运动方向换成 `entrance_fly`，超长轮播时长压到 0.4–1.5s，同一对象的 exit/emphasis 行已去重；把 `shape` 改成目标对象名后可直接跑 `lint` → `rehearse` → `apply`。
- 原样本有 15 行路径动画，依靠画外预偏移 + `fill=hold` 完成「飞入落位」。普通成稿若没有预偏移，请改为 `entrance_fly`（按所在侧取方向）或 `entrance_rise_up`，不要直接搬路径。

## 常见误用
- 直接照搬 path_* 落位：默认 fill=hold，会停在偏移终点
- 信息量过大的正文页；先精简为一页一个结论再做动效
- 只按文件名判断动画：文件名带“动画”不等于真有运动；以样本证据中的页号、引擎和参数为准。
- 把换色版当新动画：同一套版式的五色版共享机制，不另造条目。

## 验收

- 结构：`validate` 通过，`inspect --slides ...` 回读对象名、触发、起点和转场与配方一致。
- 节奏：`rehearse` 核对每拍起止、并列间隔与点击组；自动换页不要抢在讲述前揭晓结论。
- 画面：在目标 PowerPoint / WPS 中看首屏、动作中途、末帧和回退；Morph 逐对确认 `!!key` 与旋转方向。本档案的样本证据来自 OOXML 结构与静态巡检，尚未逐帧放映全部源页。

## 关联机制文档

- [chain-path-left](../patterns/chain-path-left.md) · 覆盖 13 页
- [chain-path-right](../patterns/chain-path-right.md) · 覆盖 2 页
- [chain-entrance-wipe-exit-wipe](../patterns/chain-entrance-wipe-exit-wipe.md) · 覆盖 1 页
- [timing-equal-stagger](../patterns/timing-equal-stagger.md) · 覆盖 1 页
