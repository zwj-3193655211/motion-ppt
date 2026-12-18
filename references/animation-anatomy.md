# PowerPoint 原生动效解剖

这份速查表解释 `motion-ppt` 写入或读取的 OOXML，以及为什么不能把动画简化成一个 `filter`。

## 1. 三类运动不要混在一起

| 运动 | 位置 | 表现 | 本技能入口 |
|---|---|---|---|
| 对象动画 | `p:sld/p:timing` | 单个形状/图片/组合的进入、强调、路径、退出 | `slides[].effects` |
| 页面转场 | `p:sld/p:transition` 或 MCE | 当前页作为整体如何出现；Morph 也在这里 | `slides[].transition` |
| 媒体播放 | `p:timing` 内的 audio/video/cmd，或 `p14:media` | 音视频、自动播放、媒体书签 | 本技能只审计；重写会覆盖它们时默认拒绝 |

对象动画不会出现在 `p:transition` 中；Morph 也不是 Animation Pane 里的一行。电影式连续变形通常属于 Morph，而元素依次出现属于 timing。

## 2. Slide 子节点顺序

生成/改写后的 slide XML 顶层顺序应保持：

```text
p:cSld
p:clrMapOvr
p:transition             （若有）
p:timing                 （若有）
p:extLst                （若有）
```

bounce 的 timing 或 Morph 转场会变成 `mc:AlternateContent`，它仍占据相应逻辑槽位。`motion-ppt` 在 `extLst` 前插入 timing；转场更新由验证过的写入器放在 timing 之前。

## 3. Timing 树怎么读

一个典型的自动序列：

```text
p:timing
└─ p:tnLst / p:par / p:cTn nodeType="tmRoot"
   └─ p:seq / p:cTn nodeType="mainSeq"
      └─ click group（自动页也可用 delay="indefinite" + onBegin 启动）
         └─ beat（同一起跑线）
            ├─ effect row: cTn presetID=10 presetClass=entr nodeType=withEffect
            │  ├─ set            style.visibility = visible
            │  ├─ animEffect     transition=in filter=fade
            │  └─ anim           ppt_x / ppt_y 位移
            └─ effect row: ...
```

- `tmRoot`：整页时间根。
- `mainSeq`：普通自动/点击主序列。
- `clickEffect`：每次点击触发一个步骤。
- `withEffect`：“与上一动画同时”，靠行延迟错峰。
- `afterEffect`：“上一动画之后”，等待同组前序完成再加行延迟。
- `interactiveSeq`：另一套按形状点击的触发序列，条件形如 `cond evt="onClick"` + `spTgt spid="按钮ID"`。

500 页主样本的 6,534 个活动效果全是 `withEffect`。第 112 页不是 6 次点击，而是一个自动 beat 中通过 0 / 250 / 350ms 的行延迟形成三拍。

## 4. 效果是行为树

常用行为节点：

```xml
<p:set>        <!-- 设置 style.visibility 等离散属性 -->
<p:anim>       <!-- ppt_x / ppt_y / ppt_w / ppt_h 等插值 -->
<p:animEffect> <!-- transition="in|out" filter="fade|wipe(...)|..." -->
<p:animMotion> <!-- 运动路径，M/L/C 等命令，相对归一化坐标 -->
<p:animScale>  <!-- 缩放，100000 = 100% -->
<p:animRot>    <!-- 旋转，by="60000" = 1 度 -->
<p:animClr>    <!-- 颜色插值 -->
```

### 例子 A：入口淡入

`entrance_fade` 不是单独一个 `animEffect`，标准原生单位通常还带：

- 一个极短的 `p:set`，把 `style.visibility` 设为 `visible`；
- `p:animEffect transition="in" filter="fade"`，时长按请求缩放；
- 某些预设还会同时带 `ppt_x/ppt_y` 的行为节点。

所以“把 `filter` 换掉”不能正确重做复杂预设。

### 例子 B：淡入 + 位移

500 页模板第 112 页的同一文本框同时有两行：

```json
{"effect": "entrance_fade", "duration": 0.5, "delay_ms": 0}
{"effect": "path_down", "duration": 1.25, "delay_ms": 0, "decelerate": 0.5}
```

各自生成独立效果行，但共享开始时间。路径行为用 `p:animMotion` 写相对布局坐标，`decel` 控制这一段位移的减速。注意：`path_*` 行 `fill="hold"`，播完**停在路径终点**；样本页的静态排版是按偏移后的位置设计的。在普通成稿里想“淡入后回到版式原位”，用 `entrance_fly` / `entrance_zoom` / `entrance_rise_up` 等入场预设，而不是 `entrance_fade + path_down`。

### 例子 C：主视觉聚焦

第 115 页把 `entrance_fade`、`path_up`、`emphasis_grow_shrink` 放在同一目标上，后两者同为约 2 秒并共享缓动；缩小倍率可从 `from`/`to` 节点直接读到，而不是从截图猜。这是模板页的展示动作：`path_up` 让对象停在页高 25% 上方，`emphasis_grow_shrink` 又在动画窗格留下一行同名效果。日常页面的主视觉聚焦可简化为单个 `entrance_zoom`（0.75s、减速 0.5），不要在刚入场的对象上再叠一行强调。

## 5. 单位与常见坑

| 字段 | 单位/范围 | 备注 |
|---|---|---|
| `duration`、`delay`、`repeat_duration` | 秒，必须为正/非负 | 输入用秒；XML 自动换算成毫秒 |
| `delay_ms` | 毫秒，≥ 0 | 行延迟；`with-previous` 以同一 beat 为基准 |
| `dur` | 毫秒 | 不同行为节点可有不同内部时长 |
| `accel` / `decel` / `bounce_end` | 0–1 | XML 写为 0–100000；`accel + decel ≤ 1` |
| `size`（Grow/Shrink） | 百分比数值 | `108` 表示 108%；XML 为 108000 |
| `amount`（Spin） | 度数数值 | XML 按 60000 = 1° 转换 |
| `repeatCount` | PowerPoint 的千分单位 | 3000 对应 3 次；上游 API 接 `repeat_count: 3` |
| 路径坐标 | 相对页面尺寸的归一化小数 | 不是 EMU 或英寸；优先用内置 `path_*` 与 `relative` 选项 |
| `autoRev` | `1` 为自动反转 | 可做呼吸/往返；`rewind` 是另一个字段 |

补充规则：

- `entrance_appear` 是瞬时效果，内部时长可以是 1ms；请求更长的 duration 不会把它变慢。
- `repeat_count` 与 `repeat_duration` 互斥。
- `bounce_end` 与 `decelerate` 互斥，并要求效果有可插值行为。
- `trigger_shape_id` 必须指向另一个顶层形状，且触发方式是 `on-click`。
- 同一目标可以有多行；它们的行顺序就是动画窗格顺序。同一目标同时有入场行和强调/路径行时，窗格里会出现同名多行；若本意只是入场，删掉多余那行可避免被误读成“退出动画”。
- 新生成的内容不对 group/picture 写 `p:bldP`；它只适用于有文本的 `p:sp`。

## 6. 触发器

### 时间顺序触发

```json
{"trigger": "on-click"}         // clickEffect
{"trigger": "with-previous"}    // withEffect
{"trigger": "after-previous"}   // afterEffect
```

### 点击某个对象触发

```json
{
  "shape": "Reveal",
  "trigger_shape": "Button",
  "trigger": "on-click",
  "effect": "entrance_zoom",
  "delay_ms": 100
}
```

写入独立的 `interactiveSeq`，按钮形状是 `spTgt` 的点击目标；`delay_ms` 成为触发后的延迟。按钮和动画目标必须是两个形状。

## 7. 组合/取消组合与目标

动画目标是顶层 `p:cNvPr@id`（组合作为一个整体时为 `p:grpSp`）。组合内部的形状仍可有自己的 id，但直接对内部形状加动画的播放语义更依赖 PowerPoint 的层级处理。`motion-ppt` 优先选择顶层形状或组合：

- 一个整块入场的卡片/图表 → 动画组合本身；
- 内部元素要先后出现 → 在 PowerPoint 中拆分为独立逻辑单元后，以 id 为目标；
- 同名对象无法唯一确定 → 必须用 `shape_id`，不要赌名称。

## 8. MCE：bounce 与 Morph

### bounceEnd timing

当使用 `bounce_end` 时，新版属性是 `p14:bounceEnd` / `p14:presetBounceEnd`。正确形式是：

```xml
<mc:AlternateContent ...>
  <mc:Choice Requires="p14"> ...带 bounceEnd 的 p:timing... </mc:Choice>
  <mc:Fallback> ...去掉 p14 属性的 p:timing... </mc:Fallback>
</mc:AlternateContent>
```

主样本有 186 页采用这个机制（`presetBounceEnd="81000"` 等）。只数 Choice 时为 1,088 个额外效果；把 Choice 和 Fallback 都数进去会虚增。

### Morph

```xml
<mc:AlternateContent>
  <mc:Choice Requires="p159">
    <p:transition p14:dur="1000" spd="slow">
      <p159:morph option="byObject"/>
    </p:transition>
  </mc:Choice>
  <mc:Fallback>
    <p:transition spd="slow"><p:fade/></p:transition>
  </mc:Fallback>
</mc:AlternateContent>
```

强制配对：

- 源、目标页相邻；
- 两端顶层对象改成同一个 Selection Pane 名 `!!<key>`；
- OOXML 容器类型一致，如 `p:sp↔p:sp`、`p:pic↔p:pic`、兼容拓扑的 `p:grpSp↔p:grpSp`；
- `!!<key>` 在同页唯一；
- 目标页的转场是 Morph，且 `morph_by="object"`。

`motion-ppt` 的 `morph_pairs` 会自动改写两页名称并检查类型；`shape` 与 `shape_id` 均可用来定位，且建议用 id 避免同名歧义。

## 9. 写入与验证边界

`motion-ppt` 的 `apply`：

1. 只修改 spec 指定的 slide 部件；其余 ZIP 条目按原始字节复制；
2. 省略 `effects` 表示保留原 timing；写 `effects: []` 才清空对象 timing；
3. 若原 timing 含 audio/video/cmd，默认拒绝覆盖；必须显式承担媒体丢失风险；
4. 新 timing 由 203 个 PowerPoint 原生预设的行为树生成并缩放；
5. 回读核对行数、目标、效果、选项、触发、延迟、总时长；
6. 检查 `cTn@id` 唯一、`spTgt` 存在、形状文本/几何/类型未被意外改动；
7. 最终以临时文件写 ZIP、校验 CRC/XML 后再原子替换输出。

这是结构级证明，不等于在本机实际播放。PowerPoint 桌面版打开后的动画窗格和幻灯片放映仍是最后的视觉验收。
