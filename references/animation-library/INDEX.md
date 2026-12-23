# 动画制作索引

这是面向制作的唯一入口。先按意图搜索；得到 `id` 后只打开对应 Markdown，不要一次加载整个目录。

```powershell
& $py -X utf8 $cli animations search "四张卡片 依次出现"
& $py -X utf8 $cli animations list --engine morph
& $py -X utf8 $cli animations show content-stagger-assembly
```

## 先看高复用条目

- **错峰内容组装** · `content-stagger-assembly` · timing · [页眉先落定，再把完整卡片按阅读顺序逐拍放回原位。](patterns/content-stagger-assembly.md)
- **双翼媒体对称入场** · `dual-wing-media-entry` · timing · [文字先交代语境，左右两张同级视觉同拍从各自外缘飞回原位。](patterns/dual-wing-media-entry.md)
- **主视觉镜头推进** · `hero-camera-focus` · timing + morph · [一个主视觉从较小尺度淡入放大到终位，次级信息晚半拍落定。](patterns/hero-camera-focus.md)
- **等拍时间轴推进** · `paced-after-timeline` · timing · [轴线先建立，节点连同标签和说明按固定节拍依次出现。](patterns/paced-after-timeline.md)
- **手风琴抽拉目录** · `accordion-drawer-directory` · morph · [当前目录项从画外横移就位，内容列同步换位，用 2 秒 Morph 连成抽拉。](patterns/accordion-drawer-directory.md)
- **转盘 Morph 导航** · `turntable-morph-navigation` · morph · [同一轮盘逐页转到下一组角度，中心内容切换，Morph 负责连续旋转。](patterns/turntable-morph-navigation.md)
- **圆弧轨道时间轴滚动** · `orbit-timeline-scroll` · morph · [年份沿圆弧推进，旧内容卡退出中心、新内容卡补位，由相邻状态 Morph 滚动。](patterns/orbit-timeline-scroll.md)
- **景深叠列图库** · `depth-stack-gallery` · morph · [图片保持一排，当前图扩成约 2.8 倍宽列，其余图收窄让位。](patterns/depth-stack-gallery.md)
- **点击聚焦图库** · `click-focus-gallery` · timing · [缩略图固定，点击后旧大图退出、对应大图放大就位，适合单页状态机。](patterns/click-focus-gallery.md)
- **圆环点击旋转图库** · `rotating-ring-gallery` · timing · [同一圆心周围的照片组成一个环，每次点击顺时针旋转一个等分角。](patterns/rotating-ring-gallery.md)
- **双份长卷走马灯** · `seamless-marquee-wall` · timing · [复制两份序列，移动距离等于单份宽度并循环，接缝两侧完全重合。](patterns/seamless-marquee-wall.md)
- **双幕开合揭示** · `split-curtain-reveal` · timing · [上下或左右幕板从中间向相反方向退出，标题在开口后段出现。](patterns/split-curtain-reveal.md)
- **风车四态旋转** · `windmill-state-rotation` · morph · [同一转体逐页设为 0°、90°、180°、270°，相邻页 Morph 形成四分圈旋转。](patterns/windmill-state-rotation.md)

## 全量样张生成条目

以下条目由逐页账本生成。换色、换文案和换素材不会另造机制；源页面仍全部保留在 `page-map.jsonl` 中。

### 时间结构

- [上一项结束后继续](patterns/timing-after-previous-sequence.md) · `timing-after-previous-sequence` · 78 页 — 后续效果等待前一项播放完成再开始，形成严格串联。
- [点击揭晓状态机](patterns/timing-click-state-machine.md) · `timing-click-state-machine` · 18 页 — 每次普通点击只进入一个新的讲述状态，观众决定何时继续。
- [等间隔错峰入场](patterns/timing-equal-stagger.md) · `timing-equal-stagger` · 1565 页 — 同级对象保持同效果、同时长，以相等时间差依次进入。
- [不等间隔节奏编排](patterns/timing-irregular-stagger.md) · `timing-irregular-stagger` · 637 页 — 对象仍按顺序进入，但时间差随内容重量和讲述停顿变化。
- [自动铺垫加点击推进](patterns/timing-mixed-auto-and-click.md) · `timing-mixed-auto-and-click` · 8 页 — 页眉或背景自动完成，主讲内容随后由点击逐拍揭晓。
- [循环与自动反转](patterns/timing-repeat-autoreverse.md) · `timing-repeat-autoreverse` · 11 页 — 效果重复播放或正反往返，用于背景呼吸、持续旋转和待机提示。
- [同拍同步入场](patterns/timing-simultaneous-entry.md) · `timing-simultaneous-entry` · 814 页 — 一个意思单元的多个对象使用同一触发与起点，作为整体同时出现。

### Morph 状态机制

- [人物姿势与信息版式切换](patterns/morph-character-pose.md) · `morph-character-pose` · 6 页 — 人物在同一视觉轴线上换姿势、换大小，旁边文字和色块同步进入新的讲述状态。
- [圆形光圈状态转场](patterns/morph-circle-aperture.md) · `morph-circle-aperture` · 8 页 — 圆形遮罩、圆环或圆弧改变尺寸与开合，像光圈一样露出下一段内容。
- [中心叠卡轮播 Morph](patterns/morph-depth-stack-carousel.md) · `morph-depth-stack-carousel` · 10 页 — 中央主卡切换，两侧卡片向后退让、旋转和缩小，形成前后景深。
- [方向性章节揭示 Morph](patterns/morph-directional-section-reveal.md) · `morph-directional-section-reveal` · 2 页 — 从黑场或干净底页，把目录、标题和色块滑到固定位置，完成章节揭示。
- [平滑目录状态导航 Morph](patterns/morph-directory-navigation.md) · `morph-directory-navigation` · 14 页 — 目录点、圆环或扇形条目在相邻页中改变高亮位置，右侧内容同步切换。
- [侧边索引抽拉目录 Morph](patterns/morph-drawer-directory.md) · `morph-drawer-directory` · 10 页 — 当前目录项从侧边滑回，旧项缩回或离开，主内容列同步上移。
- [编辑设计版封面序列 Morph](patterns/morph-editorial-sequence.md) · `morph-editorial-sequence` · 8 页 — 大字、图片、印章和色块在相邻页中换位或换材质，形成杂志式连续画面。
- [图片替换式平滑轮播](patterns/morph-image-replacement-carousel.md) · `morph-image-replacement-carousel` · 24 页 — 相邻页保持容器位置，替换容器内图片并配合平移、缩放，让新图滑入焦点。
- [水墨叙事多状态 Morph](patterns/morph-ink-story-state.md) · `morph-ink-story-state` · 22 页 — 水墨背景、标题、人物或图片块在相邻页中连续换位，承担章节与内容状态切换。
- [斜切遮罩章节切换 Morph](patterns/morph-masked-section-transition.md) · `morph-masked-section-transition` · 18 页 — 成对图片与斜切面板改变位置和裁切，前后章节共享同一版式骨架。
- [圆弧轨道时间轴 Morph](patterns/morph-orbit-timeline.md) · `morph-orbit-timeline` · 10 页 — 时间轴节点沿大弧线移动，焦点卡片放大，历史与未来节点在两侧退让。
- [分段圆轮导航 Morph](patterns/morph-segmented-wheel.md) · `morph-segmented-wheel` · 8 页 — 圆环被分成多个扇区，当前扇区旋转到焦点并展开对应信息。
- [条带展宽图库 Morph](patterns/morph-strip-gallery.md) · `morph-strip-gallery` · 39 页 — 一排竖条或画框中，当前条带变宽、邻近条带收窄，文字随状态显隐。
- [转盘章节导航 Morph](patterns/morph-turntable-navigation.md) · `morph-turntable-navigation` · 75 页 — 圆盘、指针、扇形章节和内容面板绕同一中心旋转，当前章节转到阅读位。
- [风车四态旋转 Morph](patterns/morph-windmill-state.md) · `morph-windmill-state` · 4 页 — 四片风叶和四个内容区作为一个状态机旋转，当前叶片转到前景。

### 页面转场

- [硬切（转场）](patterns/transition-cut.md) · `transition-cut` · 1 页 — 整页使用 `cut` 转场，控制上一状态到下一状态的页面级交接。
- [溶解（转场）](patterns/transition-dissolve.md) · `transition-dissolve` · 1 页 — 整页使用 `dissolve` 转场，控制上一状态到下一状态的页面级交接。
- [淡化转场（转场）](patterns/transition-fade.md) · `transition-fade` · 11 页 — 整页使用 `fade` 转场，控制上一状态到下一状态的页面级交接。
- [画廊转场（转场）](patterns/transition-gallery.md) · `transition-gallery` · 1 页 — 整页使用 `gallery` 转场，控制上一状态到下一状态的页面级交接。
- [Morph 转场桥（转场）](patterns/transition-morph.md) · `transition-morph` · 213 页 — 整页使用 `morph` 转场，控制上一状态到下一状态的页面级交接。
- [卷页转场（转场）](patterns/transition-peel-off.md) · `transition-peel-off` · 2 页 — 整页使用 `peel_off` 转场，控制上一状态到下一状态的页面级交接。
- [棱镜转场（转场）](patterns/transition-prism.md) · `transition-prism` · 1 页 — 整页使用 `prism` 转场，控制上一状态到下一状态的页面级交接。
- [推入转场（转场）](patterns/transition-push.md) · `transition-push` · 14 页 — 整页使用 `push` 转场，控制上一状态到下一状态的页面级交接。
- [随机转场（转场）](patterns/transition-random.md) · `transition-random` · 81 页 — 整页使用 `random` 转场，控制上一状态到下一状态的页面级交接。
- [形状转场（转场）](patterns/transition-shape.md) · `transition-shape` · 1 页 — 整页使用 `shape` 转场，控制上一状态到下一状态的页面级交接。
- [切换转场（转场）](patterns/transition-switch.md) · `transition-switch` · 1 页 — 整页使用 `switch` 转场，控制上一状态到下一状态的页面级交接。
- [擦除转场（转场）](patterns/transition-wipe.md) · `transition-wipe` · 3 页 — 整页使用 `wipe` 转场，控制上一状态到下一状态的页面级交接。

### 音视频与命令

- [音频铺底与命令节点](patterns/media-audio-command-bed.md) · `media-audio-command-bed` · 3 页 — 音频作为背景铺底或结尾声音，由命令节点启动、停止或循环。
- [媒体与对象/Morph 混合页](patterns/media-motion-composition.md) · `media-motion-composition` · 2 页 — 同一页同时存在媒体命令、对象 timing、转场或 Morph 状态。
- [视频播放与命令控制](patterns/media-video-playback-commands.md) · `media-video-playback-commands` · 3 页 — 视频对象由媒体 timing 与 play、pause、togglePause 等命令节点控制。

### 对象动画链

- [放大缩小强调动画链](patterns/chain-emphasis-grow-shrink.md) · `chain-emphasis-grow-shrink` · 26 页 — 同一对象的原生效果链：emphasis_grow_shrink；以样张实读的时长、触发和方向为证据。
- [旋转强调 → 旋转强调 → 旋转强调 → 旋转强调 → 旋转强调 → 旋转强调 → 旋转强调 → 旋转强调动画链](patterns/chain-emphasis-spin-emphasis-spin-emphasis-spin-emphas-c36d5612.md) · `chain-emphasis-spin-emphasis-spin-emphasis-spin-emphas-c36d5612` · 2 页 — 同一对象的原生效果链：emphasis_spin → emphasis_spin → emphasis_spin → emphasis_spin → emphasis_spin → emphasis_spin → emphasis_spin → emphasis_spin；以样张实读的时长、触发和方向为证据。
- [上升进入动画链](patterns/chain-entrance-ascend.md) · `chain-entrance-ascend` · 47 页 — 同一对象的原生效果链：entrance_ascend；以样张实读的时长、触发和方向为证据。
- [上升进入 → 淡出动画链](patterns/chain-entrance-ascend-exit-fade.md) · `chain-entrance-ascend-exit-fade` · 1 页 — 同一对象的原生效果链：entrance_ascend → exit_fade；以样张实读的时长、触发和方向为证据。
- [百叶窗进入动画链](patterns/chain-entrance-blinds.md) · `chain-entrance-blinds` · 1 页 — 同一对象的原生效果链：entrance_blinds；以样张实读的时长、触发和方向为证据。
- [微位移淡入动画链](patterns/chain-entrance-custom-micro-slide-fade.md) · `chain-entrance-custom-micro-slide-fade` · 150 页 — 同一对象的原生效果链：entrance_custom_micro_slide_fade；以样张实读的时长、触发和方向为证据。
- [大尺寸收缩淡入动画链](patterns/chain-entrance-custom-shrink-fade.md) · `chain-entrance-custom-shrink-fade` · 240 页 — 同一对象的原生效果链：entrance_custom_shrink_fade；以样张实读的时长、触发和方向为证据。
- [下降进入动画链](patterns/chain-entrance-descend.md) · `chain-entrance-descend` · 8 页 — 同一对象的原生效果链：entrance_descend；以样张实读的时长、触发和方向为证据。
- [淡入动画链](patterns/chain-entrance-fade.md) · `chain-entrance-fade` · 291 页 — 同一对象的原生效果链：entrance_fade；以样张实读的时长、触发和方向为证据。
- [淡入 → 淡入动画链](patterns/chain-entrance-fade-entrance-fade.md) · `chain-entrance-fade-entrance-fade` · 5 页 — 同一对象的原生效果链：entrance_fade → entrance_fade；以样张实读的时长、触发和方向为证据。
- [淡入 → 擦除进入 → 擦除进入 → 擦除进入 → 擦除进入 → 擦除进入 → 擦除进入 → 擦除进入 → 擦除进入动画链](patterns/chain-entrance-fade-entrance-wipe-entrance-wipe-entran-960efdd5.md) · `chain-entrance-fade-entrance-wipe-entrance-wipe-entran-960efdd5` · 5 页 — 同一对象的原生效果链：entrance_fade → entrance_wipe → entrance_wipe → entrance_wipe → entrance_wipe → entrance_wipe → entrance_wipe → entrance_wipe → entrance_wipe；以样张实读的时长、触发和方向为证据。
- [淡入 → 向下弧线路径 → 放大缩小强调动画链](patterns/chain-entrance-fade-path-arc-down-emphasis-grow-shrink.md) · `chain-entrance-fade-path-arc-down-emphasis-grow-shrink` · 10 页 — 同一对象的原生效果链：entrance_fade → path_arc_down → emphasis_grow_shrink；以样张实读的时长、触发和方向为证据。
- [淡入 → 向下路径动画链](patterns/chain-entrance-fade-path-down.md) · `chain-entrance-fade-path-down` · 740 页 — 同一对象的原生效果链：entrance_fade → path_down；以样张实读的时长、触发和方向为证据。
- [淡入 → 向左路径动画链](patterns/chain-entrance-fade-path-left.md) · `chain-entrance-fade-path-left` · 430 页 — 同一对象的原生效果链：entrance_fade → path_left；以样张实读的时长、触发和方向为证据。
- [淡入 → 向右路径动画链](patterns/chain-entrance-fade-path-right.md) · `chain-entrance-fade-path-right` · 330 页 — 同一对象的原生效果链：entrance_fade → path_right；以样张实读的时长、触发和方向为证据。
- [淡入 → 向右路径 → 放大缩小强调动画链](patterns/chain-entrance-fade-path-right-emphasis-grow-shrink.md) · `chain-entrance-fade-path-right-emphasis-grow-shrink` · 105 页 — 同一对象的原生效果链：entrance_fade → path_right → emphasis_grow_shrink；以样张实读的时长、触发和方向为证据。
- [淡入 → 向右路径 → 放大缩小强调 → 旋转强调动画链](patterns/chain-entrance-fade-path-right-emphasis-grow-shrink-em-a770cb78.md) · `chain-entrance-fade-path-right-emphasis-grow-shrink-em-a770cb78` · 5 页 — 同一对象的原生效果链：entrance_fade → path_right → emphasis_grow_shrink → emphasis_spin；以样张实读的时长、触发和方向为证据。
- [淡入 → 向上路径动画链](patterns/chain-entrance-fade-path-up.md) · `chain-entrance-fade-path-up` · 545 页 — 同一对象的原生效果链：entrance_fade → path_up；以样张实读的时长、触发和方向为证据。
- [淡入缩放动画链](patterns/chain-entrance-faded-zoom.md) · `chain-entrance-faded-zoom` · 59 页 — 同一对象的原生效果链：entrance_faded_zoom；以样张实读的时长、触发和方向为证据。
- [飞入动画链](patterns/chain-entrance-fly.md) · `chain-entrance-fly` · 1471 页 — 同一对象的原生效果链：entrance_fly；以样张实读的时长、触发和方向为证据。
- [飞入 → 淡入 → 放大缩小强调 → 放大缩小强调动画链](patterns/chain-entrance-fly-entrance-fade-emphasis-grow-shrink-67e926d6.md) · `chain-entrance-fly-entrance-fade-emphasis-grow-shrink-67e926d6` · 40 页 — 同一对象的原生效果链：entrance_fly → entrance_fade → emphasis_grow_shrink → emphasis_grow_shrink；以样张实读的时长、触发和方向为证据。
- [放大旋转进入动画链](patterns/chain-entrance-grow-and-turn.md) · `chain-entrance-grow-and-turn` · 1 页 — 同一对象的原生效果链：entrance_grow_and_turn；以样张实读的时长、触发和方向为证据。
- [探入动画链](patterns/chain-entrance-peek.md) · `chain-entrance-peek` · 8 页 — 同一对象的原生效果链：entrance_peek；以样张实读的时长、触发和方向为证据。
- [随机条纹进入动画链](patterns/chain-entrance-random-bars.md) · `chain-entrance-random-bars` · 2 页 — 同一对象的原生效果链：entrance_random_bars；以样张实读的时长、触发和方向为证据。
- [随机效果进入动画链](patterns/chain-entrance-random-effects.md) · `chain-entrance-random-effects` · 1 页 — 同一对象的原生效果链：entrance_random_effects；以样张实读的时长、触发和方向为证据。
- [旋转进入动画链](patterns/chain-entrance-spinner.md) · `chain-entrance-spinner` · 5 页 — 同一对象的原生效果链：entrance_spinner；以样张实读的时长、触发和方向为证据。
- [旋转进入 → 向右路径动画链](patterns/chain-entrance-spinner-path-right.md) · `chain-entrance-spinner-path-right` · 5 页 — 同一对象的原生效果链：entrance_spinner → path_right；以样张实读的时长、触发和方向为证据。
- [分割进入动画链](patterns/chain-entrance-split.md) · `chain-entrance-split` · 53 页 — 同一对象的原生效果链：entrance_split；以样张实读的时长、触发和方向为证据。
- [伸展进入动画链](patterns/chain-entrance-stretch.md) · `chain-entrance-stretch` · 15 页 — 同一对象的原生效果链：entrance_stretch；以样张实读的时长、触发和方向为证据。
- [条纹进入动画链](patterns/chain-entrance-strips.md) · `chain-entrance-strips` · 1 页 — 同一对象的原生效果链：entrance_strips；以样张实读的时长、触发和方向为证据。
- [轮辐进入 → 旋转强调动画链](patterns/chain-entrance-wheel-emphasis-spin.md) · `chain-entrance-wheel-emphasis-spin` · 20 页 — 同一对象的原生效果链：entrance_wheel → emphasis_spin；以样张实读的时长、触发和方向为证据。
- [擦除进入动画链](patterns/chain-entrance-wipe.md) · `chain-entrance-wipe` · 309 页 — 同一对象的原生效果链：entrance_wipe；以样张实读的时长、触发和方向为证据。
- [擦除进入 → 擦除退出动画链](patterns/chain-entrance-wipe-exit-wipe.md) · `chain-entrance-wipe-exit-wipe` · 1 页 — 同一对象的原生效果链：entrance_wipe → exit_wipe；以样张实读的时长、触发和方向为证据。
- [缩放进入动画链](patterns/chain-entrance-zoom.md) · `chain-entrance-zoom` · 1216 页 — 同一对象的原生效果链：entrance_zoom；以样张实读的时长、触发和方向为证据。
- [缩放进入 → 旋转强调动画链](patterns/chain-entrance-zoom-emphasis-spin.md) · `chain-entrance-zoom-emphasis-spin` · 15 页 — 同一对象的原生效果链：entrance_zoom → emphasis_spin；以样张实读的时长、触发和方向为证据。
- [飞出动画链](patterns/chain-exit-fly.md) · `chain-exit-fly` · 1 页 — 同一对象的原生效果链：exit_fly；以样张实读的时长、触发和方向为证据。
- [擦除退出动画链](patterns/chain-exit-wipe.md) · `chain-exit-wipe` · 1 页 — 同一对象的原生效果链：exit_wipe；以样张实读的时长、触发和方向为证据。
- [自定义向右路径动画链](patterns/chain-path-custom-right.md) · `chain-path-custom-right` · 2 页 — 同一对象的原生效果链：path_custom_right；以样张实读的时长、触发和方向为证据。
- [向下路径动画链](patterns/chain-path-down.md) · `chain-path-down` · 8 页 — 同一对象的原生效果链：path_down；以样张实读的时长、触发和方向为证据。
- [向左路径动画链](patterns/chain-path-left.md) · `chain-path-left` · 45 页 — 同一对象的原生效果链：path_left；以样张实读的时长、触发和方向为证据。
- [向右路径动画链](patterns/chain-path-right.md) · `chain-path-right` · 7 页 — 同一对象的原生效果链：path_right；以样张实读的时长、触发和方向为证据。
- [向上路径动画链](patterns/chain-path-up.md) · `chain-path-up` · 1 页 — 同一对象的原生效果链：path_up；以样张实读的时长、触发和方向为证据。
- [向上路径 → 下降退出 → 放大缩小强调动画链](patterns/chain-path-up-exit-descend-emphasis-grow-shrink.md) · `chain-path-up-exit-descend-emphasis-grow-shrink` · 2 页 — 同一对象的原生效果链：path_up → exit_descend → emphasis_grow_shrink；以样张实读的时长、触发和方向为证据。

## 账本与审计

- [`page-map.jsonl`](page-map.jsonl)：每个源路径、每一页的状态、机制、排除原因和复核标记。
- [`coverage.json`](coverage.json)：路径页/唯一内容页覆盖率、生成条目数和映射不变量。
- [`review-queue.jsonl`](review-queue.jsonl)：仍无法解释的页面；为空才表示本轮学习闭环。
- [`EXCLUSIONS.md`](EXCLUSIONS.md)：静态素材、教程页、隐藏静态页等明确排除口径。
- [`AUDIT.md`](AUDIT.md)：全量统计、视觉巡检范围、解析降级和目标播放器验收边界。
- [`LEARNING.md`](LEARNING.md)：新增样张后如何继续循环学习。

当前索引共 93 条：13 条人工精编 + 80 条全量生成。
