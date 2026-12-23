# 双翼媒体对称入场（`dual-wing-media-entry`）

> **一句话公式**：标题组先淡入，左右两张主图同拍从各自外缘向版面中心飞入，最后让说明文字落定。

## 调用场景

- 适合：左右对照、双产品、双团队、案例前后、图文拼贴、双图封面。
- 不适合：超过两组图片、竖排长图，或图片本来就贴在同一阅读轴上。
- 内容形状：一个标题 + 两张同级视觉 + 一段短说明。

## 样本证据

- 主样本：500 页深青版第 112 页。标题和摘要分别从 0 / 250ms 淡入 500ms；左右图片同在 350ms 起飞，分别从右、左侧进入，750ms，减速结束。
- 同类页：第 114、124 页重复“文字拍 → 左右图片拍”的层级。
- 高频页：第 503–564 页大量成对 `entrance_fly`，左右方向成镜像，持续时间统一为 1250ms。
- 引擎：单页对象 timing。

## 原理

两张图从相反边缘进入，各自沿最短方向回到自己的静态位置，视觉上像版面从两侧夹拢；因为是同拍、同时长、镜像方向，读者会把它识别成一个整体动作。文字比图片先出现，先交代“为什么看”，再给出“看什么”。

## 制作方法

1. 把左侧图片与其图注、底板合成一组，右侧同理；两组的尺寸层级要相同。
2. 命名 `Header`、`Left Visual`、`Left Caption`、`Right Visual`、`Right Caption`。
3. 文字先、双图同拍；图注晚 120–180ms 出现：

```json
{
  "version": 1,
  "slides": [
    {
      "slide": 1,
      "effects": [
        {"shape": "Header", "effect": "entrance_fade", "trigger": "with-previous", "delay_ms": 0, "duration": 0.5},
        {"shape": "Left Visual", "effect": "entrance_fly", "trigger": "on-click", "delay_ms": 0, "duration": 0.75, "effect_options": {"direction": "left"}},
        {"shape": "Right Visual", "effect": "entrance_fly", "trigger": "with-previous", "delay_ms": 0, "duration": 0.75, "effect_options": {"direction": "right"}},
        {"shape": "Left Caption", "effect": "entrance_fade", "trigger": "with-previous", "delay_ms": 180, "duration": 0.35},
        {"shape": "Right Caption", "effect": "entrance_fade", "trigger": "with-previous", "delay_ms": 180, "duration": 0.35}
      ]
    }
  ]
}
```

4. 若两张图不是同级，改成“主图上浮/缩放 → 辅图淡入”；不要为了对称强迫尺寸相等。
5. 自动演出常用 0.65–0.75s；长度差很大的整页展示可到 1.25s，但普通商务稿不必照搬样张的长飞入。

## 原样本与安全改写

`direction` 表示进入来源边：`left` 是从左侧进入，`right` 是从右侧进入。旧模板有些页同时用路径和缩放制造镜头感；若图片只有一张或已经按终点排版，迁移时保留“文字先、双图同拍”的关系，改用回到原位的入场即可。

## 常见误用

- 左图写 `right`、右图写 `left`，两张图横穿整页并互换位置。
- 图片先飞出、标题很久后才出现，观众不知道图片在证明什么。
- 只动图片底框，图片或图注仍固定不动。
- 同拍使用 `after-previous`，把对称动作拆成两段。

## 验收

`rehearse` 中两张图必须共享同一个点击组和起点；`lint` 的方向检查应通过。放映时观察图片路径没有穿过标题区，末帧左右图回到静态排版，图注没有落后超过半拍。

