# 圆环点击旋转图库（`rotating-ring-gallery`）

> **一句话公式**：所有照片绕同一圆心排成一圈，每点一次按钮，整组顺时针转 45°，八次后正好回到起点。

## 调用场景

- 适合：8 张照片、8 个团队成员、8 个案例节点；现场控制浏览位置。
- 不适合：每张图都需放大阅读；12 张以上会拥挤；观众看不到当前是哪一张。
- 内容形状：等权、环形、无严格起终点的一组图片。

## 样本证据

- 样本：`SS19 PPT丨仅8张图圆环旋转滚动轮播照片动画模板素材.pptx`。
- 7 页中 2 页带动画，每页 8 条 `emphasis_spin`；目标都是同一个照片环组合，全部为 `clickEffect`。
- 每条 `amount=45°`、持续 800ms；8 条依次响应点击，8×45°=360°。
- 引擎：单页点击强调，旋转发生在对象原中心。

## 原理

它不移动八张图各自的路径，而是旋转已经排好的整个环。PowerPoint 只需对一个组合做角度插值，八个位置关系因此自然同步。45° 既是八等分角度，也是每次点击的步长，所以一轮点击有明确闭环。

## 制作方法

1. 把 8 张同尺寸图片放在半径相同的圆周上，角度间隔 45°；可以把它们组合成 `Photo Ring`，并确认组中心就是圆心。
2. 放一个独立按钮 `Next Ring`；不要旋转按钮、标题或页码。
3. 复制 8 条同效果，让它们依次由按钮触发：

```json
{
  "version": 1,
  "slides": [
    {
      "slide": 1,
      "effects": [
        {"shape": "Photo Ring", "effect": "emphasis_spin", "trigger": "on-click", "trigger_shape": "Next Ring", "delay_ms": 0, "duration": 0.8, "effect_options": {"amount": 45}},
        {"shape": "Photo Ring", "effect": "emphasis_spin", "trigger": "on-click", "trigger_shape": "Next Ring", "delay_ms": 0, "duration": 0.8, "effect_options": {"amount": 45}},
        {"shape": "Photo Ring", "effect": "emphasis_spin", "trigger": "on-click", "trigger_shape": "Next Ring", "delay_ms": 0, "duration": 0.8, "effect_options": {"amount": 45}},
        {"shape": "Photo Ring", "effect": "emphasis_spin", "trigger": "on-click", "trigger_shape": "Next Ring", "delay_ms": 0, "duration": 0.8, "effect_options": {"amount": 45}},
        {"shape": "Photo Ring", "effect": "emphasis_spin", "trigger": "on-click", "trigger_shape": "Next Ring", "delay_ms": 0, "duration": 0.8, "effect_options": {"amount": 45}},
        {"shape": "Photo Ring", "effect": "emphasis_spin", "trigger": "on-click", "trigger_shape": "Next Ring", "delay_ms": 0, "duration": 0.8, "effect_options": {"amount": 45}},
        {"shape": "Photo Ring", "effect": "emphasis_spin", "trigger": "on-click", "trigger_shape": "Next Ring", "delay_ms": 0, "duration": 0.8, "effect_options": {"amount": 45}},
        {"shape": "Photo Ring", "effect": "emphasis_spin", "trigger": "on-click", "trigger_shape": "Next Ring", "delay_ms": 0, "duration": 0.8, "effect_options": {"amount": 45}}
      ]
    }
  ]
}
```

4. 需要高亮当前照片时，把高亮环做成固定遮罩，或把照片名字也旋转到可读位置；不要给八个照片各自加不同旋转量。
5. 6 张用 60°，5 张用 72°，10 张用 36°；时长 0.6–0.9s。

## 原样本与安全改写

原稿把 8 条点击都放在动画时间线中，靠顺序点击推进；若没有 `trigger_shape`，点击页面任意处也能触发，容易与“下一页”混淆。迁移时增加明确按钮并绑定触发器。该方案是保持型强调，旋转后停在累积角度，这是轮播所需；不必把它替换成入场。

## 常见误用

- 旋转中心落在组合边界而非圆心，环会绕画面公转。
- 按钮也在旋转组内，第二次点击位置已经改变。
- 用 `amount=360` 一次转回原图，观众看不出换了哪个焦点。
- 照片文字写在会旋转的图片内部；转到侧面后不可读。

## 验收

在目标播放器连续点击 8 次：每次约 45°，中途不跳回，第 8 次末帧与首帧完全重合。确认按钮在旋转期间仍绑定同一形状 id，而不是按名称误触发别的对象。

