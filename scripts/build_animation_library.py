#!/usr/bin/env python3
"""Build the page-addressable animation learning library from the full corpus.

The corpus parser reads every PPTX and records what the file structurally
contains.  This builder is the second stage: it maps every slide path to
reusable mechanisms, writes reproducible Markdown playbooks, extends the search
catalog, and leaves an explicit review queue for anything it cannot explain.
"""
from __future__ import annotations

import argparse
import collections
import hashlib
import json
import os
import posixpath
import re
import tempfile
import zipfile
from pathlib import Path
from typing import Any, Iterable, Mapping

from lxml import etree


SKILL_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_CORPUS = SKILL_ROOT / "references" / "animation-library" / "corpus"
DEFAULT_LIBRARY = SKILL_ROOT / "references" / "animation-library"
GENERATED_BY = "scripts/build_animation_library.py"

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

EFFECT_LABELS = {
    "entrance_fade": "淡入",
    "entrance_fly": "飞入",
    "entrance_zoom": "缩放进入",
    "entrance_wipe": "擦除进入",
    "entrance_faded_zoom": "淡入缩放",
    "entrance_custom_micro_slide_fade": "微位移淡入",
    "entrance_custom_shrink_fade": "大尺寸收缩淡入",
    "entrance_ascend": "上升进入",
    "entrance_descend": "下降进入",
    "entrance_split": "分割进入",
    "entrance_peek": "探入",
    "entrance_spinner": "旋转进入",
    "entrance_wheel": "轮辐进入",
    "entrance_stretch": "伸展进入",
    "entrance_random_bars": "随机条纹进入",
    "entrance_random_effects": "随机效果进入",
    "entrance_blinds": "百叶窗进入",
    "entrance_strips": "条纹进入",
    "entrance_grow_and_turn": "放大旋转进入",
    "emphasis_grow_shrink": "放大缩小强调",
    "emphasis_spin": "旋转强调",
    "exit_fade": "淡出",
    "exit_wipe": "擦除退出",
    "exit_fly": "飞出",
    "exit_descend": "下降退出",
    "path_up": "向上路径",
    "path_down": "向下路径",
    "path_left": "向左路径",
    "path_right": "向右路径",
    "path_arc_down": "向下弧线路径",
    "path_custom_right": "自定义向右路径",
}

TRANSITION_LABELS = {
    "cut": "硬切",
    "dissolve": "溶解",
    "fade": "淡化转场",
    "gallery": "画廊转场",
    "morph": "Morph 平滑切换",
    "peel_off": "卷页转场",
    "prism": "棱镜转场",
    "push": "推入转场",
    "random": "随机转场",
    "shape": "形状转场",
    "switch": "切换转场",
    "wipe": "擦除转场",
}

STRONG_INSTRUCTION_SIGNALS = (
    "修改注意事项",
    "模板使用说明",
    "模板说明书",
    "此页为使用说明",
    "此页为说明页",
    "此页是使用说明",
    "编辑说明",
    "操作说明",
    "使用教程",
)
WEAK_INSTRUCTION_SIGNALS = (
    "注意事项",
    "使用说明",
    "教程",
    "请删除",
    "可替换",
    "替换文字",
    "复制此页",
    "保存后再使用",
    "筛选器",
)

# Some tutorial screenshots are stored as flattened pictures, so their text is
# not present in DrawingML and cannot be found by text extraction.  These page
# numbers come from the visual contact-sheet review and are deliberately exact.
VISUAL_INSTRUCTION_PAGES: dict[str, set[int]] = {
    **{
        f"f{number:04d}": {1, 2, 3, 4, 5}
        for number in range(7, 12)
    },
    "f0040": {1, 2, 3, 4},
    "f0041": {2, 3, 4, 5},
    "f0054": {1, 2},
    "f0058": {1, 2, 4, 5, 6},
}

TIMING_SPECS: dict[str, dict[str, Any]] = {
    "timing-simultaneous-entry": {
        "name": "同拍同步入场",
        "summary": "一个意思单元的多个对象使用同一触发与起点，作为整体同时出现。",
        "principle": "同步入场把底板、序号、图标、标题和说明绑定为一个阅读单位。成立条件是它们共享触发事件和组内起点；只统一 trigger 而保留不同 delay 仍会产生拆散感。",
        "steps": [
            "先按语义把卡片底板、序号、图标、标题和正文划为同一单元。",
            "同单元各行都写成 `with-previous`，并把 `delay_ms` 设为同一值；最多给说明文字 0–100ms 的微差。",
            "用 `rehearse` 确认每行落在同一个点击组和同一开始时刻。",
        ],
        "safe": "新稿优先使用同拍淡入、飞入或缩放。不要把整屏底图算进单元，也不要把卡片底板误判成背景。",
        "avoid": "把共享底板的文字和色块拆成两拍；在同一组里用 `after-previous` 串联。",
    },
    "timing-equal-stagger": {
        "name": "等间隔错峰入场",
        "summary": "同级对象保持同效果、同时长，以相等时间差依次进入。",
        "principle": "等间隔让观众形成稳定队列：第一项定义节奏，后续项按同一个间隔推进。起点差通常取 100–300ms，具体值要与对象大小和阅读量匹配。",
        "steps": [
            "让同级对象使用同一效果、时长、方向和缓动。",
            "按阅读顺序计算 `start_i = start_0 + i × gap`，写入绝对 `delay_ms` 或等差的组内偏移。",
            "用 `rehearse` 核对相邻起点差，误差控制在 20ms 内。",
        ],
        "safe": "卡片、目录项、时间节点和图库优先使用等间隔；把 150ms 作为商业模板等节奏的基线，再按讲稿放慢。",
        "avoid": "前后间隔不一致却宣称是同级并列；某一项换成不同效果或时长。",
    },
    "timing-irregular-stagger": {
        "name": "不等间隔节奏编排",
        "summary": "对象仍按顺序进入，但时间差随内容重量和讲述停顿变化。",
        "principle": "不等间隔适合存在主次或讲解停顿的页面。它必须来自信息权重，而不是随手设置：重对象前留长停顿，连续装饰部件用短微差。",
        "steps": [
            "先给每拍写出主讲句，再决定拍与拍之间的停顿。",
            "主结论之前保留较长 gap，同拍配套组件控制在 120ms 内。",
            "若间隔表示讲述停顿，优先拆成多个 `on-click` 组，让演讲者控制。",
        ],
        "safe": "自动演示可以保留不等间隔；现场汇报把主要停顿改成点击触发，避免画面抢在讲述前。",
        "avoid": "对同级并列项使用无意义的随机间隔；为了追模板节奏而省略结论前的停顿。",
    },
    "timing-after-previous-sequence": {
        "name": "上一项结束后继续",
        "summary": "后续效果等待前一项播放完成再开始，形成严格串联。",
        "principle": "`after-previous` 的起点由前一项的播放时长决定。它适合一条轴线上的因果步骤，不适合同拍组件，因为把一段文字拆成底板、标题、说明时会显得逐件拼装。",
        "steps": [
            "把真正的因果步骤各自写成独立一拍。",
            "第一行用 `with-previous` 或 `on-click`，后续步骤用 `after-previous`。",
            "用 `rehearse` 查看结束到下一项开始的边界，必要时插入明确延迟。",
        ],
        "safe": "时间轴、流程图、推导步骤可以使用；并列卡片优先改为等间隔。",
        "avoid": "把一张卡片的底板、序号、标题和正文串成四个 after-previous。",
    },
    "timing-click-state-machine": {
        "name": "点击揭晓状态机",
        "summary": "每次普通点击只进入一个新的讲述状态，观众决定何时继续。",
        "principle": "点击组把时间控制权交给演讲者。一个点击组可以包含多个同步或微错峰对象，但只能表达一个意思单元；下一组不应在上一个结论尚未讲完时自行出现。",
        "steps": [
            "按讲稿句意写拍表，每句对应一个 `on-click` 组。",
            "组首行设 `on-click`、`delay_ms: 0`；同拍兄弟行用 `with-previous` 和不超过 120ms 的微差。",
            "检查自动换页与后台音乐是否会在组间推进；有的话改成点击换片。",
        ],
        "safe": "教学、问答、汇报问答和逐项对比优先使用。放映者仍需能用翻页笔完成整条路线。",
        "avoid": "把每个小部件都做成一次点击；自动循环尚在播放时又要求用户连续点击。",
    },
    "timing-shape-triggered-reveal": {
        "name": "点选对象触发揭晓",
        "summary": "点击指定按钮或卡片触发目标对象，而不是依赖任意位置的普通点击。",
        "principle": "形状触发器把输入位置和目标对象绑定。触发形状本身必须保持静止可见，且目标行使用 `on-click` 并指向正确的 `trigger_shape`。",
        "steps": [
            "选定始终可点的按钮或缩略图，固定其几何和层级。",
            "目标动画写成 `on-click`，填写 `trigger_shape` 或 `trigger_shape_id`。",
            "用 `rehearse` 确认触发源和目标不是同一个被动画化的对象。",
        ],
        "safe": "交互目录、图库缩略图和演示控制适合；普通汇报优先保留页面任意位置单击。",
        "avoid": "触发器自己被上一动作隐藏或移走；不同按钮共用模糊名称导致误触。",
    },
    "timing-repeat-autoreverse": {
        "name": "循环与自动反转",
        "summary": "效果重复播放或正反往返，用于背景呼吸、持续旋转和待机提示。",
        "principle": "循环只负责环境节奏，不应承载必须被读到的信息。自动反转改变每次周期的起止状态；无限循环会在该页后续点击开始后继续占用动画通道。",
        "steps": [
            "只在背景、装饰或明确的等待状态上使用循环。",
            "设置 `repeat_count` 或 `repeat_duration_ms`，需要往返时打开 `auto_reverse`。",
            "用 `rehearse` 计算总周期，确认不会挡住后续点击或自动换页。",
        ],
        "safe": "给循环设置有限次数；主结论、正文和关键图表不做无限重复。",
        "avoid": "无限循环叠加点击状态机；用重复强调掩盖本来就不清晰的版式层级。",
    },
    "timing-mixed-auto-and-click": {
        "name": "自动铺垫加点击推进",
        "summary": "页眉或背景自动完成，主讲内容随后由点击逐拍揭晓。",
        "principle": "把不需要讲述者控制的视觉准备交给自动时间线，把需要解释的结论留给点击。关键在换页前不让自动部分继续生成新信息。",
        "steps": [
            "页眉、规则线和背景只做短促自动入场。",
            "内容第一拍从第一个 `on-click` 开始，后续结论逐组揭晓。",
            "检查所有循环和自动项在最后一个点击组之前已经结束。",
        ],
        "safe": "适合现场汇报。教学时把自动铺垫压到 600ms 内。",
        "avoid": "自动部分已经展示结论，点击组只剩装饰；自动换页抢在主讲人之前翻页。",
    },
}

MORPH_SPECS: dict[str, dict[str, Any]] = {
    "morph-image-replacement-carousel": {
        "name": "图片替换式平滑轮播",
        "summary": "相邻页保持容器位置，替换容器内图片并配合平移、缩放，让新图滑入焦点。",
        "principle": "Morph 会先按 `!!key` 配对容器，再插值位置、尺寸和旋转。图片本身不是稳定的可插值对象时，视觉上有效的是“容器移动 + 图片资产替换”；如果没有配对骨架，PowerPoint 只能淡化或整页切换。",
        "steps": [
            "为每个固定位置的图片槽设置唯一 `!!key`，相邻页重复使用同一个 key。",
            "复制上一状态页，再移动焦点槽并替换图片；不要删掉旧容器后新建。",
            "给目标页设 1–2 秒 Morph，by-object；先用 2–3 张图验证，再扩展到整套。",
        ],
        "safe": "用清晰的裁切容器和有限图片数复刻；缩放过大时 PowerPoint 会优先交叉淡化，先实机验收。",
        "avoid": "把每页所有图片都改成新名；依赖图片内容 Morph 逐像素变形。",
    },
    "morph-strip-gallery": {
        "name": "条带展宽图库 Morph",
        "summary": "一排竖条或画框中，当前条带变宽、邻近条带收窄，文字随状态显隐。",
        "principle": "状态的本质是同一组条带几何的比例变化。Morph 让宽度、位移和旋转连续过渡，覆盖层文字通过隐藏状态或淡入形成聚焦。",
        "steps": [
            "建立固定数量的条带，并为每个条带及其图片、遮罩、文字设置稳定 key。",
            "在目标状态只改变当前条带的 x、宽度、图片裁切层和文字可见性。",
            "使用对象级 Morph；如果文字跳变，给文字层单独建隐藏/显示状态。",
        ],
        "safe": "4–7 个条带最稳定；跨页保持相同层级顺序和形状类型。",
        "avoid": "在相邻页重排形状 z-order；把不同组的条带合并或拆分。",
    },
    "morph-circle-aperture": {
        "name": "圆形光圈状态转场",
        "summary": "圆形遮罩、圆环或圆弧改变尺寸与开合，像光圈一样露出下一段内容。",
        "principle": "圆形视觉靠的是遮罩路径或成组圆弧的尺寸变化。若两端只是不同照片，Morph 的插值对象应是稳定圆形轮廓，而不是照片像素。",
        "steps": [
            "把圆形遮罩、外环、内环和内容层分别命名并设稳定 key。",
            "相邻页只改变圆径、圆心、旋转和遮罩内图片。",
            "在目标 PowerPoint 检查圆形是否真按路径插值；否则改用原生形状转场或淡入。",
        ],
        "safe": "同一 PPTX 内保持圆形类型一致；复杂布尔裁切建议拆成独立遮罩层。",
        "avoid": "把多个裁剪图片合并成一个形状后依赖整图 Morph；在 WPS 未验收时宣称等价。",
    },
    "morph-directional-section-reveal": {
        "name": "方向性章节揭示 Morph",
        "summary": "从黑场或干净底页，把目录、标题和色块滑到固定位置，完成章节揭示。",
        "principle": "起始状态把目标对象预置在画外或压缩位置，结束状态将其放到最终版式。Morph 插值的是同一批对象的位置、尺寸和旋转。",
        "steps": [
            "先做最终版式，再复制到前一页并把参与揭示的对象移到画外。",
            "用 `!!key` 配对标题、目录块和装饰块，确保类型不改。",
            "设 1.2–2 秒 Morph；起始页不要残留会落定的文字。",
        ],
        "safe": "普通成稿保留标题稳定，只让色块和目录项进入；内容少时使用淡入更稳健。",
        "avoid": "前后页对象数量不同导致大量淡入；把画外起点留在最终页。",
    },
    "morph-masked-section-transition": {
        "name": "斜切遮罩章节切换 Morph",
        "summary": "成对图片与斜切面板改变位置和裁切，前后章节共享同一版式骨架。",
        "principle": "遮罩、图片框和章节色块必须作为不同对象各自配对；Morph 负责几何连续，图片替换负责内容更新。",
        "steps": [
            "建立斜切面板、图片槽、标题和计数的稳定 key。",
            "复制状态页，只改变面板位置、图片和当前章节文字。",
            "先检查单个遮罩的裁切是否稳定，再扩展成整套章节。",
        ],
        "safe": "保留 3–5 个固定层；用简单多边形，避免布尔运算频繁改变顶点。",
        "avoid": "把遮罩与图片编为一组后整体替换；在章节页同时改变母版布局。",
    },
    "morph-directory-navigation": {
        "name": "平滑目录状态导航 Morph",
        "summary": "目录点、圆环或扇形条目在相邻页中改变高亮位置，右侧内容同步切换。",
        "principle": "目录项保持身份稳定，高亮态通过位置、颜色、尺寸和可见内容表达。Morph 只负责平滑几何与旋转；文字和图片需要稳定的配对槽。",
        "steps": [
            "为每个目录节点和内容槽建立唯一 key。",
            "每增加一页目录状态，复制上一页，只移动高亮、旋转刻度或替换当前内容。",
            "统一转场时长；逐对检查回退顺序也能回到正确高亮。",
        ],
        "safe": "4–6 个目录点最适合；用状态页代替在每个节点上堆点击动画。",
        "avoid": "每页重建节点；高亮色块从一个形状跳到另一个形状却期待位置插值。",
    },
    "morph-drawer-directory": {
        "name": "侧边索引抽拉目录 Morph",
        "summary": "当前目录项从侧边滑回，旧项缩回或离开，主内容列同步上移。",
        "principle": "抽拉感来自同一条目在前后页中的横向位置变化，以及内容列整体纵向位移。每个目录项必须是同一个对象身份。",
        "steps": [
            "固定四个目录项、对应号码牌和右侧内容列。",
            "复制状态页，只把当前项移到展开位置，把内容列平移到该段。",
            "保持层级与形状类型，用 1–2 秒 Morph 串联所有状态。",
        ],
        "safe": "目录项不超过 6 个；展开宽度变化要留足最长标题的空间。",
        "avoid": "替换目录项文本对象；在相邻页隐藏整组后再新建另一组。",
    },
    "morph-turntable-navigation": {
        "name": "转盘章节导航 Morph",
        "summary": "圆盘、指针、扇形章节和内容面板绕同一中心旋转，当前章节转到阅读位。",
        "principle": "转盘要求所有零件保持同中心、同类型和稳定 key。Morph 对旋转角做连续插值；跨过 180° 时应让目标角接近原角，避免走远路。",
        "steps": [
            "把所有转盘零件做成独立可命名对象，并共用中心参考点。",
            "为每个章节建立相邻状态，只旋转转盘组并切换当前内容层。",
            "检查旋转最短路径、文字倒置和指针遮挡；必要时把文字独立反向旋转。",
        ],
        "safe": "6 个章节以内最稳定；内容用独立面板淡入，转盘承担方向提示。",
        "avoid": "把整页旋转却让文字跟着倒置；用不同形状代替同一扇形。",
    },
    "morph-orbit-timeline": {
        "name": "圆弧轨道时间轴 Morph",
        "summary": "时间轴节点沿大弧线移动，焦点卡片放大，历史与未来节点在两侧退让。",
        "principle": "时间节点围绕固定曲线移动，焦点节点放大并显示说明；Morph 插值节点位置、尺寸、旋转和图片替换，形成连续滚动。",
        "steps": [
            "建立沿弧线排列的固定节点集，为每个节点及文字卡设稳定 key。",
            "复制状态页并整体平移节点参数，把当前节点放大到焦点位。",
            "用 1–2 秒对象级 Morph；检查圆弧两端节点的出入场与遮挡。",
        ],
        "safe": "5–9 个节点可读；小屏演讲保持单节点变化，避免一次滚动半圈。",
        "avoid": "节点离开画布被删除后下一状态又新建；焦点文字与节点换位却共用同一 key。",
    },
    "morph-depth-stack-carousel": {
        "name": "中心叠卡轮播 Morph",
        "summary": "中央主卡切换，两侧卡片向后退让、旋转和缩小，形成前后景深。",
        "principle": "卡片的身份稳定，状态只改变 x、y、缩放、旋转与 z-order。相邻页保持同样的卡片数量，Morph 才能连续插值。",
        "steps": [
            "为每张卡、边框、标题和图片设唯一 key。",
            "状态 A 到 B 只交换主卡角色，并同步调整其余卡的几何和层级。",
            "给 1.2–1.8 秒 Morph，实机检查居中、缩放和图片替换。",
        ],
        "safe": "3–5 张卡最稳定；中心卡加轻微旋转即可，不必追求完整 3D。",
        "avoid": "在两端使用不同图片框尺寸却期待边框 Morph；主卡文字和新图片没有稳定槽。",
    },
    "morph-windmill-state": {
        "name": "风车四态旋转 Morph",
        "summary": "四片风叶和四个内容区作为一个状态机旋转，当前叶片转到前景。",
        "principle": "四片叶片必须保持同一几何模板并共享中心。状态变化主要是旋转角、缩放和当前内容显现；Morph 把离散状态连成连续机械运动。",
        "steps": [
            "绘制四片同形叶片并分别命名，建立固定中心。",
            "每页将目标叶片转到阅读位，其余叶片保持身份但改变角度。",
            "为每个叶片内文字单独设计可读朝向；Morph 后逐态检查。",
        ],
        "safe": "四态、双色和简单图片最容易稳定；文字独立可读比完整旋转更重要。",
        "avoid": "四页分别重画叶片；叶片旋转后文字倒置；使用不等形状导致拉伸。",
    },
    "morph-character-pose": {
        "name": "人物姿势与信息版式切换",
        "summary": "人物在同一视觉轴线上换姿势、换大小，旁边文字和色块同步进入新的讲述状态。",
        "principle": "人物图片本身难以逐像素变形，稳定的是人物容器、遮罩和配文块。人物姿势应视作资产替换；能 Morph 的是容器位置、裁切和周边图形。",
        "steps": [
            "把人物裁切框、人物图片、标题底板和正文槽分开命名。",
            "相邻页保持裁切框类型和 key，只替换框内人物资产并调整容器。",
            "对人物边缘实机检查，必要时降低 Morph 时长或改用淡入换图。",
        ],
        "safe": "同一人物、相近裁切最容易稳定；用版式移动承担连续感。",
        "avoid": "让 Morph 直接变形两套不相干人物照片；把人物和标题合组后整体替换。",
    },
    "morph-editorial-sequence": {
        "name": "编辑设计版封面序列 Morph",
        "summary": "大字、图片、印章和色块在相邻页中换位或换材质，形成杂志式连续画面。",
        "principle": "版面身份来自对象层，而不是截图。只有文字框、图片裁切框和色块的 key 与类型稳定，Morph 才能产生位置和尺寸连续性。",
        "steps": [
            "用原生文字与形状重建三个关键层：大标题、主图框、强调色块。",
            "相邻状态只改变位置、尺寸、旋转、颜色或图片资产。",
            "控制每页变化对象数；若变化过多，拆分中间状态。",
        ],
        "safe": "适合章节封面和作品集；每步只移动 2–4 个主对象。",
        "avoid": "把整页海报作为图片做 Morph；在相邻页更换字体导致文字跳变。",
    },
    "morph-segmented-wheel": {
        "name": "分段圆轮导航 Morph",
        "summary": "圆环被分成多个扇区，当前扇区旋转到焦点并展开对应信息。",
        "principle": "每个扇区和标签都是独立身份。Morph 旋转圆轮并改变焦点扇区的尺寸或高亮，内容面板负责解释当前状态。",
        "steps": [
            "建立等角度扇区、标签和中心内容槽，并为每块设 key。",
            "每次只把目标扇区转到固定阅读角，其他扇区随之旋转。",
            "检查标签朝向和圆环层级；必要时把标签与扇区解绑并独立旋转。",
        ],
        "safe": "5–8 段较清晰；用单一强调色标识当前段。",
        "avoid": "扇形数量在相邻页变化；标签始终跟着圆轮旋转到倒置。",
    },
    "morph-ink-story-state": {
        "name": "水墨叙事多状态 Morph",
        "summary": "水墨背景、标题、人物或图片块在相邻页中连续换位，承担章节与内容状态切换。",
        "principle": "视觉像水墨飞散，结构上仍是若干稳定对象的位置、尺寸、旋转和样式变化。Morph 不复制画笔笔触；它只按对象身份插值。",
        "steps": [
            "拆出稳定背景层、墨迹装饰层、标题层和图片/文字内容层。",
            "只对承担连续性的 3–5 个对象建稳定 key，其余文字用淡入交接。",
            "逐对检查样式、文本样式和 z-order 是否发生跳变；必要时增加中间状态。",
        ],
        "safe": "优先复刻版式运动关系，用简单墨迹或抽象形状替代受版权笔触。",
        "avoid": "期待 Morph 对完全不同墨迹图片做形状变形；一次改变整个背景与所有内容层。",
    },
    "morph-object-matching-transition": {
        "name": "对象配对型通用 Morph",
        "summary": "相邻页用稳定标识匹配同名对象，让位置、尺寸、旋转和样式连续插值。",
        "principle": "Morph 的可预测性来自对象身份、类型、层级和唯一 key。对象不匹配时，PowerPoint 会退化为整页移动或淡入。",
        "steps": [
            "列出前后页对象，把需要连续运动的对象设为唯一的 `!!key`。",
            "复制状态页后只修改几何、样式或资产，不重建形状。",
            "用对象级 Morph，并逐对检查起止对象和回退状态。",
        ],
        "safe": "先做两个相邻状态，再扩展；保持形状类型一致并控制变化数量。",
        "avoid": "把重名对象当作自动配对；依赖 PowerPoint 猜测复杂组合。",
    },
}

MEDIA_SPECS: dict[str, dict[str, Any]] = {
    "media-video-playback-commands": {
        "name": "视频播放与命令控制",
        "summary": "视频对象由媒体 timing 与 play、pause、togglePause 等命令节点控制。",
        "principle": "视频不是普通对象动画。它由媒体节点和命令节点驱动，播放状态、暂停状态和对象可见性分离；覆盖写对象效果常会破坏原 timing。",
        "steps": [
            "在 PowerPoint 中插入并裁剪视频，保留媒体对象名称与稳定页关系。",
            "把播放、暂停和切换命令记录在媒体 timing；不要把这些命令写成普通 effects。",
            "若还要叠加对象动画，单独添加并回读媒体节点，先验证 playFrom 与 togglePause 顺序。",
        ],
        "safe": "普通成稿优先使用点击播放；自动播放只在短循环或展台模式使用。",
        "avoid": "用 `effects` 整页替换含视频命令的 timing；在没有声音权限的播放环境自动出声。",
    },
    "media-audio-command-bed": {
        "name": "音频铺底与命令节点",
        "summary": "音频作为背景铺底或结尾声音，由命令节点启动、停止或循环。",
        "principle": "音频 timing 记录媒体目标、播放命令和循环信息。它跨页持续时，翻页和对象点击不会自动停止，除非另有停止命令或播放设置。",
        "steps": [
            "先确认是否需要声音以及目标播放器是否允许自动播放。",
            "在 PowerPoint 中设置循环和跨页播放，记录停止或淡出位置。",
            "用媒体账本回读音轨节点，再用排练检查其是否覆盖后续点击。",
        ],
        "safe": "默认静音设计；只有用户确认环境和授权后才启用。",
        "avoid": "把循环音频当作对象动画；在没有停止点时自动持续到结尾。",
    },
    "media-motion-composition": {
        "name": "媒体与对象/Morph 混合页",
        "summary": "同一页同时存在媒体命令、对象 timing、转场或 Morph 状态。",
        "principle": "混合页有三套独立时钟：媒体播放、对象动画、页面转场。它们可以配合，但修改其中一套时必须保留另外两套的原始结构。",
        "steps": [
            "先锁定媒体节点和状态页配对，再记录对象动画与转场。",
            "把视频/音频目标、命令类型、Morph 边和对象行写入同一页账本。",
            "在目标 PowerPoint 放映，分别检查声音、媒体画面、对象节奏和翻页。",
        ],
        "safe": "先做无媒体版验证对象与 Morph，再叠加媒体；保留原 timing 进行局部修改。",
        "avoid": "整页重写 effects；把媒体画布当成普通图片删除后重建。",
    },
}


def local_name(value: Any) -> str:
    if isinstance(value, etree._Element):
        return etree.QName(value).localname
    return str(value).rsplit("}", 1)[-1]


def load_jsonl(path: Path) -> list[dict[str, Any]]:
    return [
        json.loads(line)
        for line in path.read_text(encoding="utf-8").splitlines()
        if line.strip()
    ]


def atomic_write_text(path: Path, text: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(
        "w", encoding="utf-8", delete=False, dir=path.parent, newline="\n"
    ) as handle:
        handle.write(text)
        temporary = Path(handle.name)
    os.replace(temporary, path)


def write_json(path: Path, value: Any) -> None:
    atomic_write_text(path, json.dumps(value, ensure_ascii=False, indent=2) + "\n")


def write_jsonl(path: Path, records: Iterable[Mapping[str, Any]]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(
        "w", encoding="utf-8", delete=False, dir=path.parent, newline="\n"
    ) as handle:
        for record in records:
            handle.write(json.dumps(record, ensure_ascii=False, sort_keys=True))
            handle.write("\n")
        temporary = Path(handle.name)
    os.replace(temporary, path)


def slugify(value: str) -> str:
    slug = re.sub(r"[^a-z0-9]+", "-", value.casefold()).strip("-")
    return slug or "motion"


def digest_text(value: str, length: int = 16) -> str:
    return hashlib.sha256(value.encode("utf-8")).hexdigest()[:length]


def effect_label(effect: str) -> str:
    return EFFECT_LABELS.get(effect, effect.replace("_", " "))


def default_best_for(pattern_id: str) -> str:
    if pattern_id.startswith("morph-"):
        return "相邻页共享稳定对象骨架，需要连续表达目录、轮播或章节状态时"
    if pattern_id.startswith("timing-"):
        return "需要明确控制讲述顺序、停顿或交互节奏的页面"
    if pattern_id.startswith("transition-"):
        return "章节交界、氛围转换或需要明确页面级节奏变化时"
    if pattern_id.startswith("media-"):
        return "用户确认播放器支持、声音权限和素材授权后"
    if pattern_id.startswith("chain-"):
        return "同一对象确实有入场、强调、路径或退出连续关系时"
    return "页面关系与条目公式一致时"


def chain_id(signature: str) -> str:
    readable = slugify(signature.replace(">", " "))
    if len(readable) <= 58:
        return "chain-" + readable
    suffix = hashlib.sha1(signature.encode("utf-8")).hexdigest()[:8]
    return f"chain-{readable[:48].rstrip('-')}-{suffix}"


def page_key(record: Mapping[str, Any]) -> tuple[str, int]:
    return str(record["file_id"]), int(record["slide"])


def canonical_key(record: Mapping[str, Any]) -> tuple[str, int]:
    return str(record["canonical_file_id"]), int(record["canonical_slide"])


def group_evidence(
    pages: Iterable[Mapping[str, Any]],
    *,
    max_files: int = 4,
    max_slides_per_file: int = 8,
) -> list[dict[str, Any]]:
    grouped: dict[str, list[int]] = collections.defaultdict(list)
    for page in pages:
        file_id = str(page["file_id"])
        slide = int(page["slide"])
        if slide not in grouped[file_id] and len(grouped[file_id]) < max_slides_per_file:
            grouped[file_id].append(slide)
    evidence: list[dict[str, Any]] = []
    for file_id in sorted(grouped)[:max_files]:
        if grouped[file_id]:
            evidence.append({"source": file_id, "slides": sorted(grouped[file_id])})
    return evidence


def slide_texts_from_pptx(path: Path) -> list[str]:
    """Return slide texts in presentation order without modifying the source."""
    texts: list[str] = []
    with zipfile.ZipFile(path) as archive:
        presentation = etree.fromstring(archive.read("ppt/presentation.xml"))
        rels = etree.fromstring(archive.read("ppt/_rels/presentation.xml.rels"))
        targets = {
            rel.get("Id"): rel.get("Target")
            for rel in rels.iter(f"{{{REL_NS}}}Relationship")
            if rel.get("Id") and rel.get("Target")
        }
        slide_ids = presentation.find(f".//{{{P_NS}}}sldIdLst")
        if slide_ids is None:
            return []
        for slide_id in slide_ids:
            rel_id = slide_id.get(f"{{{R_NS}}}id")
            target = targets.get(rel_id or "")
            if not target:
                texts.append("")
                continue
            target = target.lstrip("/")
            part = (
                target
                if target.startswith("ppt/")
                else posixpath.normpath(posixpath.join("ppt", target))
            )
            try:
                root = etree.fromstring(archive.read(part))
            except (KeyError, etree.XMLSyntaxError):
                texts.append("")
                continue
            values = [
                (node.text or "").strip()
                for node in root.iter(f"{{{A_NS}}}t")
                if (node.text or "").strip()
            ]
            texts.append(" ".join(values))
    return texts


def instruction_signals(text: str) -> list[str]:
    compact = re.sub(r"\s+", "", text)
    strong = [word for word in STRONG_INSTRUCTION_SIGNALS if word in compact]
    if strong:
        return strong
    weak = [word for word in WEAK_INSTRUCTION_SIGNALS if word in compact]
    context = any(word in compact for word in ("PPT", "模板", "页面", "放映", "编辑"))
    return weak if context and len(weak) >= 2 else []


def slide_chain_groups(
    slide: Mapping[str, Any],
) -> list[tuple[str, list[dict[str, Any]]]]:
    grouped: dict[Any, list[str]] = collections.defaultdict(list)
    grouped_rows: dict[Any, list[dict[str, Any]]] = collections.defaultdict(list)
    first_position: dict[Any, int] = {}
    for position, row in enumerate(slide.get("rows") or []):
        shape_id = row.get("shape_id")
        first_position.setdefault(shape_id, position)
        grouped[shape_id].append(str(row.get("effect")))
        grouped_rows[shape_id].append(dict(row))
    if not grouped:
        return []
    ordered = sorted(grouped, key=lambda shape_id: first_position[shape_id])
    unique: dict[str, tuple[str, list[dict[str, Any]]]] = {}
    for shape_id in ordered:
        signature = " > ".join(grouped[shape_id])
        unique.setdefault(signature, (signature, grouped_rows[shape_id]))
    return list(unique.values())


def row_start_ms(row: Mapping[str, Any]) -> int:
    value = row.get("delay_ms")
    if value is None:
        value = row.get("offset_ms")
    try:
        return int(round(float(value or 0)))
    except (TypeError, ValueError):
        return 0


def timing_pattern_ids(rows: list[Mapping[str, Any]]) -> list[str]:
    if not rows:
        return []
    ids: list[str] = []
    triggers = {str(row.get("trigger")) for row in rows}
    if any(row.get("trigger_shape_id") is not None for row in rows):
        ids.append("timing-shape-triggered-reveal")
    if "on-click" in triggers:
        ids.append("timing-click-state-machine")
    if "on-click" in triggers and any(
        trigger in {"with-previous", "after-previous"}
        for trigger in triggers - {"on-click"}
    ):
        ids.append("timing-mixed-auto-and-click")
    if "after-previous" in triggers:
        ids.append("timing-after-previous-sequence")
    automatic = [row for row in rows if row.get("trigger") == "with-previous"]
    if len(automatic) >= 2:
        starts = sorted({row_start_ms(row) for row in automatic})
        if len(starts) <= 1:
            ids.append("timing-simultaneous-entry")
        elif len(starts) >= 3:
            gaps = [right - left for left, right in zip(starts, starts[1:])]
            if max(gaps) - min(gaps) <= 20:
                ids.append("timing-equal-stagger")
            else:
                ids.append("timing-irregular-stagger")
        else:
            ids.append("timing-equal-stagger")
    # A single automatic row belongs to one snapshot; add it to simultaneous
    # only when another row exists.  A one-row page is already explained by its
    # chain document and does not need a timing-family label.
    if any(
        row.get("repeat_count") is not None
        or row.get("repeat_duration_ms") is not None
        or bool(row.get("auto_reverse"))
        for row in rows
    ):
        ids.append("timing-repeat-autoreverse")
    return list(dict.fromkeys(ids))


def unique_sorted(values: Iterable[Any]) -> list[Any]:
    return sorted(set(values), key=lambda item: str(item))


def keyframe_formulas(rows: Iterable[Mapping[str, Any]]) -> list[str]:
    formulas: set[str] = set()
    for row in rows:
        for detail in row.get("behavior_details") or []:
            for keyframe in detail.get("keyframes") or []:
                if keyframe.get("formula"):
                    formulas.add(str(keyframe["formula"]))
            if detail.get("path") and row.get("custom_effect"):
                formulas.add("path: " + str(detail["path"]))
    return sorted(formulas)[:6]


def top_counter_lines(counter: collections.Counter[Any], limit: int = 4) -> str:
    items = counter.most_common(limit)
    return "、".join(f"`{key}`（{count}）" for key, count in items) or "无"


class LibraryBuilder:
    def __init__(self, corpus: Path, library: Path) -> None:
        self.corpus = corpus.resolve()
        self.library = library.resolve()
        self.files = load_jsonl(self.corpus / "files.jsonl")
        self.slides = load_jsonl(self.corpus / "slides.jsonl")
        self.edges = load_jsonl(self.corpus / "morph-edges.jsonl")
        self.file_by_id = {str(item["file_id"]): item for item in self.files}
        self.file_by_path = {
            str(item["path"]): str(item["file_id"]) for item in self.files
        }
        self.slide_texts: dict[str, list[str]] = {}
        self.load_slide_texts()
        self.docs: dict[str, str] = {}
        self.specs: dict[str, dict[str, Any]] = {}
        self.pattern_pages: dict[str, list[dict[str, Any]]] = collections.defaultdict(list)
        self.page_records: list[dict[str, Any]] = []
        self.passes: list[dict[str, Any]] = []

    def load_slide_texts(self) -> None:
        for file_id, item in self.file_by_id.items():
            if item.get("duplicate_of"):
                continue
            source = SKILL_ROOT / str(item["path"])
            try:
                self.slide_texts[file_id] = slide_texts_from_pptx(source)
            except (OSError, KeyError, zipfile.BadZipFile, etree.XMLSyntaxError):
                self.slide_texts[file_id] = []

    def text_for(self, slide: Mapping[str, Any]) -> str:
        texts = self.slide_texts.get(str(slide["canonical_file_id"]), [])
        index = int(slide["canonical_slide"]) - 1
        return texts[index] if 0 <= index < len(texts) else ""

    def exclusion_for(
        self, slide: Mapping[str, Any]
    ) -> tuple[str | None, list[str]]:
        file_record = self.file_by_id[str(slide["file_id"])]
        engines = set(slide.get("engines") or [])
        signals = instruction_signals(self.text_for(slide))
        if int(slide["canonical_slide"]) in VISUAL_INSTRUCTION_PAGES.get(
            str(slide["canonical_file_id"]), set()
        ):
            return "instruction-page-within-sample", ["visual-review-front-matter"]
        if file_record.get("kind") == "instruction":
            return "instruction-file", signals
        if signals:
            return "instruction-page-within-sample", signals
        if engines == {"static"}:
            if file_record.get("kind") == "static-asset":
                return "static-asset-file", signals
            if slide.get("hidden_slide"):
                return "hidden-static-slide", signals
            if int(slide.get("shape_count") or 0) == 0:
                return "empty-slide", signals
            raw = slide.get("raw_timing") or {}
            if raw.get("sound_node_count") or raw.get("media_nodes"):
                return "sound-or-media-only-no-motion", signals
            return "static-layout-no-motion", signals
        return None, signals

    def declared_specs(self) -> None:
        self.specs.update(TIMING_SPECS)
        self.specs.update(MORPH_SPECS)
        self.specs.update(MEDIA_SPECS)

    def classify_once(self) -> list[dict[str, Any]]:
        records: list[dict[str, Any]] = []
        chain_rows: dict[str, list[tuple[Mapping[str, Any], list[Mapping[str, Any]]]]] = (
            collections.defaultdict(list)
        )
        for slide in self.slides:
            patterns: list[str] = []
            review_flags: list[str] = []
            exclusion, signals = self.exclusion_for(slide)
            engines = sorted(slide.get("engines") or [])
            chain_groups = slide_chain_groups(slide)
            chain_signatures = [signature for signature, _ in chain_groups]
            chain_patterns = [
                chain_id(signature) for signature in chain_signatures
            ]
            if exclusion is None:
                rows = list(slide.get("rows") or [])
                for signature, shape_rows in chain_groups:
                    chain_pattern = chain_id(signature)
                    patterns.append(chain_pattern)
                    chain_rows[chain_pattern].append((slide, shape_rows))
                patterns.extend(timing_pattern_ids(rows))
                transition = slide.get("transition") or {}
                transition_effect = transition.get("effect")
                if transition_effect and transition_effect != "none":
                    patterns.append("transition-" + slugify(str(transition_effect)))
                if "morph" in engines:
                    semantic = self.morph_pattern_for(slide)
                    patterns.append(semantic)
                media_values = [str(value) for value in (slide.get("media_timing") or [])]
                if "video" in media_values:
                    patterns.append("media-video-playback-commands")
                if "audio" in media_values:
                    patterns.append("media-audio-command-bed")
                if media_values and (
                    "morph" in engines
                    or (rows and "video" not in media_values and "audio" not in media_values)
                    or (rows and len(engines) > 2)
                ):
                    patterns.append("media-motion-composition")
                patterns = list(dict.fromkeys(patterns))
                if slide.get("slide_error"):
                    review_flags.append("slide-error")
                if slide.get("parse_mode") in {"tolerant", "fallback"}:
                    review_flags.append(f"parse-{slide.get('parse_mode')}")
                if slide.get("reader_warning"):
                    review_flags.append("reader-warning")
                if not patterns:
                    if "timing" in engines:
                        review_flags.append("timing-without-readable-effect")
                    else:
                        review_flags.append("unclassified-engine")
            status = (
                "excluded"
                if exclusion
                else ("needs-review" if review_flags and not patterns else "classified")
            )
            records.append(
                {
                    "version": 1,
                    "file_id": slide["file_id"],
                    "slide": int(slide["slide"]),
                    "path": slide["path"],
                    "source": slide["source"],
                    "canonical_file_id": slide["canonical_file_id"],
                    "canonical_slide": int(slide["canonical_slide"]),
                    "duplicate_file": bool(slide.get("duplicate_file")),
                    "status": status,
                    "pattern_ids": patterns,
                    "curated_pattern_ids": [],
                    "chain_signatures": chain_signatures,
                    "detected_chain_pattern_ids": chain_patterns,
                    "engines": engines,
                    "parse_mode": slide.get("parse_mode"),
                    "review_flags": review_flags,
                    "exclusion_reason": exclusion,
                    "instruction_signals": signals,
                    "hidden_slide": bool(slide.get("hidden_slide")),
                }
            )
        self.page_records = records
        self.add_chain_specs(chain_rows)
        return records

    def morph_pattern_for(self, slide: Mapping[str, Any]) -> str:
        file_id = str(slide["canonical_file_id"])
        mapping = {
            "f0013": "morph-directional-section-reveal",
            "f0015": "morph-image-replacement-carousel",
            "f0019": "morph-masked-section-transition",
            "f0020": "morph-strip-gallery",
            "f0021": "morph-strip-gallery",
            "f0024": "morph-directory-navigation",
            "f0025": "morph-drawer-directory",
            "f0028": "morph-ink-story-state",
            "f0029": "morph-turntable-navigation",
            "f0030": "morph-turntable-navigation",
            "f0031": "morph-turntable-navigation",
            "f0033": "morph-strip-gallery",
            "f0036": "morph-orbit-timeline",
            "f0038": "morph-image-replacement-carousel",
            "f0039": "morph-circle-aperture",
            "f0040": "morph-strip-gallery",
            "f0042": "morph-directory-navigation",
            "f0043": "morph-directory-navigation",
            "f0044": "morph-character-pose",
            "f0046": "morph-depth-stack-carousel",
            "f0047": "morph-windmill-state",
            "f0049": "morph-editorial-sequence",
            "f0050": "morph-segmented-wheel",
            "f0051": "morph-turntable-navigation",
            "f0054": "morph-strip-gallery",
            "f0057": "morph-masked-section-transition",
            "f0060": "morph-depth-stack-carousel",
            "f0061": "morph-turntable-navigation",
            "f0063": "morph-drawer-directory",
            "f0064": "morph-orbit-timeline",
        }
        return mapping.get(file_id, "morph-object-matching-transition")

    def add_chain_specs(
        self,
        chain_rows: Mapping[
            str, list[tuple[Mapping[str, Any], list[Mapping[str, Any]]]]
        ],
    ) -> None:
        for pattern_id, entries in chain_rows.items():
            signature = " > ".join(
                str(row.get("effect")) for row in entries[0][1]
            )
            effects = signature.split(" > ")
            labels = [effect_label(effect) for effect in effects]
            name = " → ".join(labels) + "动画链"
            triggers: collections.Counter[Any] = collections.Counter()
            durations: collections.Counter[Any] = collections.Counter()
            directions: collections.Counter[Any] = collections.Counter()
            offsets: collections.Counter[Any] = collections.Counter()
            bounce_values: collections.Counter[Any] = collections.Counter()
            acceleration: collections.Counter[Any] = collections.Counter()
            deceleration: collections.Counter[Any] = collections.Counter()
            formulas: set[str] = set()
            for _, rows in entries:
                for row in rows:
                    triggers[str(row.get("trigger"))] += 1
                    durations[row.get("duration_ms")] += 1
                    offsets[row.get("offset_ms")] += 1
                    bounce_values[row.get("bounce_end")] += 1
                    acceleration[row.get("accelerate")] += 1
                    deceleration[row.get("decelerate")] += 1
                    options = row.get("effect_options") or {}
                    if "direction" in options:
                        directions[str(options["direction"])] += 1
                    formulas.update(keyframe_formulas([row]))
            effect_families = [effect.split("_", 1)[0] for effect in effects]
            if "path" in effect_families:
                avoid = "把路径终点误当成静态落位；新稿需要原地停留时改用入场效果。"
            elif "emphasis" in effect_families:
                avoid = "给已经入场的对象无条件叠加多个强调；只有讲述需要聚焦时才保留。"
            elif "exit" in effect_families:
                avoid = "在同一阅读单元里只让部分对象退出，导致底板、文字或序号残留。"
            else:
                avoid = "把同一卡片的不同组件拆成不同拍；复用模板的偏移前，先核对静态版式最终是否归位。"
            formulas_text = (
                "；".join(f"`{formula}`" for formula in sorted(formulas)[:4])
                if formulas
                else "未记录自定义公式"
            )
            if len(effects) == 1:
                principle = (
                    f"这条链只有一个 `{effects[0]}`（{effect_label(effects[0])}）效果，"
                    "动作直接作用在目标 shape 上。制作时最重要的是触发、时长、方向、"
                    "缓动或终点；若是路径或强调效果，末帧状态会和静态版式不同。"
                )
            else:
                principle = (
                    "这条链对同一 shape 连续施加 "
                    + "、".join(effects)
                    + "。不同效果共享一个对象身份，但各自占据时间窗；"
                    "含 `path_` 的效果会保留终点，含 `emphasis_` 的效果会改变后续可见状态，"
                    "因此必须按整条链回读，不能只看静态页。"
                )
            self.specs[pattern_id] = {
                "name": name,
                "summary": f"同一对象的原生效果链：{' → '.join(effects)}；以样张实读的时长、触发和方向为证据。",
                "principle": principle,
                "steps": [
                    "先在静态稿中建立稳定对象，必要时按语义拆成标题、图库、遮罩等独立 shape。",
                    "按索引签名顺序逐行写同一目标的效果；普通成稿优先保留必要的一两段，不机械照抄整条长链。",
                    f"参考样本高频触发为 {top_counter_lines(triggers)}，高频时长为 {top_counter_lines(durations)}。",
                    "把方向、偏移、循环或缓动写入 `effect_options`/计时字段，再用 `rehearse`、`lint`、`apply` 和 `validate`。",
                ],
                "safe": (
                    "可以稳定复刻的是效果顺序、触发、时长与方向关系。"
                    "源模板若靠自定义公式、特定路径或底板预偏移完成画面，先用原生预设建立一个可播放的最小版本，再决定是否修改 OOXML。"
                ),
                "avoid": avoid,
                "evidence_note": (
                    f"高频方向：{top_counter_lines(directions)}；"
                    f"高频偏移：{top_counter_lines(offsets)}；"
                    f"高频回弹：{top_counter_lines(bounce_values)}；"
                    f"高频加速：{top_counter_lines(acceleration)}；"
                    f"高频减速：{top_counter_lines(deceleration)}；{formulas_text}。"
                ),
                "signature": signature,
            }

    def extra_specs_from_pages(self) -> None:
        # Transition playbooks are generated from the exact effect vocabulary
        # found in classified pages.  No hand-maintained allow-list can silently
        # drop a new transition.
        transition_pages: dict[str, list[dict[str, Any]]] = collections.defaultdict(list)
        for record in self.page_records:
            if record["status"] != "classified":
                continue
            for pattern_id in record["pattern_ids"]:
                if pattern_id.startswith("transition-"):
                    self.pattern_pages[pattern_id].append(record)
                    transition_pages[pattern_id].append(record)
                else:
                    self.pattern_pages[pattern_id].append(record)
        for pattern_id in sorted(transition_pages):
            effect = pattern_id.removeprefix("transition-").replace("-", "_")
            if effect == "morph":
                label = "Morph 转场桥"
                principle = (
                    "这是跨页 Morph 的通用桥接条目：目标页负责把上一页的稳定对象插值到新状态。"
                    "实际运动语义由同时命中的 `morph-*` 条目决定。"
                )
                safe = "相邻状态保留 `!!key` 和对象类型；先按文件语义条目制作，再启用 Morph。"
                avoid = "以为设置 morph 就自动识别所有对象；把任意两张截图当成同一对象。"
            else:
                label = TRANSITION_LABELS.get(effect, effect.replace("_", " "))
                if effect in {"cut", "random"}:
                    principle = (
                        "这类转场不提供可控的形态插值。`cut` 是瞬时切换；`random` 让播放器随机选择，"
                        "适合强调节奏变化或旧模板展示，不适合需要重复验收的正式汇报。"
                    )
                    safe = "正式成稿改用明确的淡化、推入或 Morph；只有展示随机性时才保留 random。"
                    avoid = "依赖 random 得到某一种固定效果；用硬切掩盖章节信息层级问题。"
                else:
                    principle = (
                        f"{label}作用在整张幻灯片而不是单个 shape 上。它提供页面级连续感，"
                        "通常与页内入场叠加，不能替代对象自身的动画或讲解顺序。"
                    )
                    safe = "章节和氛围页可用 0.4–0.8 秒的单一转场；全稿统一一套方向，关键内容页优先淡化。"
                    avoid = "每页随机换转场；在动画尚未结束时自动换页；用长转场拖慢高频内容页。"
            self.specs[pattern_id] = {
                "name": f"{label}（转场）",
                "summary": f"整页使用 `{effect}` 转场，控制上一状态到下一状态的页面级交接。",
                "principle": principle,
                "steps": [
                    "把当前页设为进入目标状态，选择或写入对应转场。",
                    "设置统一时长、点击换页和必要的 fallback；不要与自动换页意外叠加。",
                    "在目标播放器比较首帧、中段和落定帧，尤其检查文字清晰度。",
                ],
                "safe": safe,
                "avoid": avoid,
            }
        # Any page that has Morph but no semantic file tag is already assigned
        # to the generic Morph spec.  Ensure every declared pattern has at least
        # a placeholder evidence list; only actually used patterns enter the
        # catalog below.

    def link_curated_patterns(self, previous_catalog: Mapping[str, Any]) -> None:
        lookup: dict[tuple[str, int], dict[str, Any]] = {
            canonical_key(record): record for record in self.page_records
        }
        for pattern in previous_catalog.get("patterns", []):
            if pattern.get("generated"):
                continue
            pattern_id = str(pattern.get("id"))
            for evidence in pattern.get("evidence") or []:
                source = str(evidence.get("source"))
                file_id = self.file_by_path.get(source)
                if file_id is None:
                    file_record = self.file_by_id.get(source)
                    file_id = (
                        str(file_record.get("canonical_file_id"))
                        if file_record
                        else None
                    )
                if file_id is None:
                    continue
                for slide in evidence.get("slides") or []:
                    record = lookup.get((str(file_id), int(slide)))
                    if record and record["status"] == "classified":
                        if pattern_id not in record["curated_pattern_ids"]:
                            record["curated_pattern_ids"].append(pattern_id)

    def catalog_entries(self) -> list[dict[str, Any]]:
        entries: list[dict[str, Any]] = []
        for pattern_id in sorted(self.pattern_pages):
            pages = self.pattern_pages[pattern_id]
            if not pages:
                continue
            spec = self.specs.get(pattern_id)
            if spec is None:
                continue
            if pattern_id.startswith("chain-"):
                category = "entrance-sequence"
                tags = ["对象动画链", "原生效果", str(spec.get("signature", ""))]
                engines = ["timing"]
                difficulty = 2 if pages[0]["engines"] else 1
                best_for = default_best_for(pattern_id)
            elif pattern_id.startswith("timing-"):
                category = "timing-grammar"
                tags = ["时间结构", spec["name"]]
                engines = ["timing"]
                difficulty = 2
                best_for = default_best_for(pattern_id)
            elif pattern_id.startswith("morph-"):
                category = "morph-state"
                tags = ["平滑切换", "状态变化", spec["name"]]
                engines = ["morph"]
                difficulty = 3
                best_for = default_best_for(pattern_id)
            elif pattern_id.startswith("transition-"):
                category = "transition"
                tags = ["转场", spec["name"]]
                engines = ["transition"]
                difficulty = 1
                best_for = default_best_for(pattern_id)
            elif pattern_id.startswith("media-"):
                category = "media"
                tags = ["音视频", "媒体命令", spec["name"]]
                engines = ["media"]
                difficulty = 3
                best_for = default_best_for(pattern_id)
            else:
                category = "motion"
                tags = ["动画", spec["name"]]
                engines = ["timing"]
                difficulty = 2
                best_for = default_best_for(pattern_id)
            evidence = group_evidence(pages)
            doc_name = pattern_id + ".md"
            entries.append(
                {
                    "id": pattern_id,
                    "name": spec["name"],
                    "aliases": [spec["name"], pattern_id],
                    "summary": spec["summary"],
                    "category": category,
                    "engines": engines,
                    "duration": "以样本参数与目标讲稿为准",
                    "difficulty": difficulty,
                    "tags": tags,
                    "best_for": [spec.get("best_for", best_for)],
                    "avoid_when": [spec.get("avoid", "误用时先回退到简短淡入和点击")],
                    "doc": f"references/animation-library/patterns/{doc_name}",
                    "evidence": evidence,
                    "generated": True,
                    "generator": GENERATED_BY,
                    "coverage": {
                        "path_pages": len(pages),
                        "unique_content_pages": len(
                            {
                                (
                                    page["canonical_file_id"],
                                    page["canonical_slide"],
                                )
                                for page in pages
                            }
                        ),
                    },
                }
            )
        return entries

    def render_docs(self) -> None:
        for pattern_id in sorted(self.pattern_pages):
            pages = self.pattern_pages[pattern_id]
            spec = self.specs.get(pattern_id)
            if not pages or spec is None:
                continue
            if pattern_id.startswith("chain-"):
                text = self.render_chain_doc(pattern_id, spec, pages)
            elif pattern_id.startswith("transition-"):
                text = self.render_transition_doc(pattern_id, spec, pages)
            else:
                text = self.render_general_doc(pattern_id, spec, pages)
            self.docs[pattern_id] = text

    def evidence_lines(self, pages: list[dict[str, Any]]) -> list[str]:
        total = len(pages)
        canonical = len(
            {
                (page["canonical_file_id"], page["canonical_slide"])
                for page in pages
            }
        )
        files = sorted({str(page["file_id"]) for page in pages})
        examples = []
        for page in sorted(
            pages, key=lambda item: (item["file_id"], item["slide"])
        )[:10]:
            examples.append(f"`{page['file_id']}` 第 {page['slide']} 页")
        lines = [
            f"- 覆盖：{total} 个路径页，{canonical} 个唯一内容页，{len(files)} 个文件路径。",
            "- 代表页：" + "、".join(examples) + "。",
        ]
        return lines

    def render_general_doc(
        self,
        pattern_id: str,
        spec: Mapping[str, Any],
        pages: list[dict[str, Any]],
    ) -> str:
        engines = sorted(
            {
                engine
                for page in pages
                for engine in page.get("engines", [])
                if engine != "static"
            }
        )
        lines = [
            f"# {spec['name']}（`{pattern_id}`）",
            "",
            f"> **一句话公式**：{spec['summary']}",
            "",
            "## 调用场景",
            "",
            f"- 适合：{spec.get('best_for', default_best_for(pattern_id))}。",
            "- 适合：需要把源样张中的结构关系转成可编辑原生效果时。",
            "- 不适合：内容本身只有一个主结论，或讲述者需要完全手动控制每个细节时。",
            "",
            "## 样本证据",
            "",
            *self.evidence_lines(pages),
            f"- 引擎：{'、'.join(engines) or '静态结构'}。",
            "",
            "## 原理",
            "",
            str(spec["principle"]),
            "",
            "## 制作方法",
            "",
            *[f"{index}. {step}" for index, step in enumerate(spec["steps"], 1)],
            "",
            "## 原样本与安全改写",
            "",
            str(spec["safe"]),
            "",
            "## 常见误用",
            "",
            f"- {spec['avoid']}",
            "- 只打开一页静态预览就判定动画成立；应同时检查 OOXML、排练表和目标播放器。",
            "",
            "## 验收",
            "",
            "- 结构：用 `inspect` / `validate` 回读目标对象、时间结构、转场或媒体节点。",
            "- 节奏：用 `rehearse` 核对每拍起止、循环和点击组；自动播放不能抢在讲述前展示结论。",
            "- 画面：在目标 PowerPoint 检查首帧、中段、落定帧和回退；Morph/媒体另按对应平台验收。",
            "",
            f"<!-- generated by {GENERATED_BY}; source=animation-corpus -->",
            "",
        ]
        return "\n".join(lines)

    def render_chain_doc(
        self,
        pattern_id: str,
        spec: Mapping[str, Any],
        pages: list[dict[str, Any]],
    ) -> str:
        lines = [
            f"# {spec['name']}（`{pattern_id}`）",
            "",
            f"> **一句话公式**：{spec['summary']}",
            "",
            "## 调用场景",
            "",
            "- 适合：模板中的同一对象确实需要按该顺序入场、强调、移动或退出时。",
            "- 适合：先把样张的机制拆成最小链，再按当前版式选择必要效果。",
            "- 不适合：为了“看起来更高级”给普通文字叠加整条长链；静态版式没有稳定终点时尤其慎用。",
            "",
            "## 样本证据",
            "",
            *self.evidence_lines(pages),
            f"- 机制签名：`{spec.get('signature')}`。",
            f"- 参数：{spec.get('evidence_note')}",
            "",
            "## 原理",
            "",
            str(spec["principle"]),
            "",
            "## 制作方法",
            "",
            *[f"{index}. {step}" for index, step in enumerate(spec["steps"], 1)],
            "",
            "- 写入后执行 `lint → rehearse → apply → validate → 目标 PowerPoint 放映`。",
            "",
            "## 原样本与安全改写",
            "",
            str(spec["safe"]),
            "",
            "## 常见误用",
            "",
            f"- {spec['avoid']}",
            "- 只看效果名，不看同一 shape 是否还有后续效果；路径终点和强调后的状态会改变后续效果。",
            "",
            "## 验收",
            "",
            "- 结构：确认效果顺序、目标 shape_id、trigger、delay、duration、方向、循环和终点均与计划一致。",
            "- 节奏：用排练表核对同一对象的连续效果没有重叠错位；普通成稿优先保留最能解释内容的两三段。",
            "- 画面：在目标播放器看完整链的末帧；若画面跳回，检查是否把路径效果误当成入场落位。",
            "",
            f"<!-- generated by {GENERATED_BY}; source=animation-corpus -->",
            "",
        ]
        return "\n".join(lines)

    def render_transition_doc(
        self,
        pattern_id: str,
        spec: Mapping[str, Any],
        pages: list[dict[str, Any]],
    ) -> str:
        return self.render_general_doc(pattern_id, spec, pages)

    def counts_for(self, field: str, records: Iterable[Mapping[str, Any]]) -> dict[str, int]:
        counter = collections.Counter(str(record.get(field)) for record in records)
        return dict(sorted(counter.items()))

    def build_coverage(
        self,
        coverage: Mapping[str, Any],
        catalog: Mapping[str, Any],
        excluded_paths: list[dict[str, Any]],
    ) -> dict[str, Any]:
        status_counts = collections.Counter(
            record["status"] for record in self.page_records
        )
        canonical_records: dict[tuple[str, int], dict[str, Any]] = {}
        for record in self.page_records:
            canonical_records.setdefault(canonical_key(record), record)
        canonical_status = collections.Counter(
            record["status"] for record in canonical_records.values()
        )
        pattern_counts = collections.Counter(
            pattern_id
            for record in self.page_records
            if record["status"] == "classified"
            for pattern_id in record["pattern_ids"]
        )
        pattern_entries = {
            pattern["id"]: pattern
            for pattern in catalog["patterns"]
            if pattern.get("generated")
        }
        review_queue = [
            record for record in self.page_records if record["status"] == "needs-review"
        ]
        return {
            "version": 1,
            "generated_by": GENERATED_BY,
            "corpus": {
                "slide_path_count": len(self.page_records),
                "canonical_slide_count": len(canonical_records),
                "file_path_count": len(self.files),
                "unique_hash_count": len({item["sha256"] for item in self.files}),
                "morph_edges": len(self.edges),
                "excluded_file_paths": len(excluded_paths),
            },
            "coverage": coverage,
            "statuses": dict(sorted(status_counts.items())),
            "canonical_statuses": dict(sorted(canonical_status.items())),
            "needs_review": len(review_queue),
            "review_queue": "review-queue.jsonl",
            "generated_pattern_counts": {
                category: sum(
                    1
                    for pattern in pattern_entries.values()
                    if pattern.get("category") == category
                )
                for category in sorted(
                    {str(pattern.get("category")) for pattern in pattern_entries.values()}
                )
            },
            "patterns": {
                pattern_id: {
                    "category": pattern_entries[pattern_id]["category"],
                    "engines": pattern_entries[pattern_id]["engines"],
                    "path_pages": pattern_counts[pattern_id],
                    "doc": pattern_entries[pattern_id]["doc"],
                }
                for pattern_id in sorted(pattern_entries)
            },
            "mapping_invariants": {
                "every_path_page_has_status": len(self.page_records)
                == int(coverage["slide_path_count"]),
                "no_needs_review": not review_queue,
                "every_classified_page_has_pattern": all(
                    record["pattern_ids"]
                    for record in self.page_records
                    if record["status"] == "classified"
                ),
                "every_pattern_has_doc": all(
                    pattern_id in self.docs for pattern_id in pattern_counts
                ),
                "every_pattern_is_in_catalog": all(
                    pattern_id in pattern_entries for pattern_id in pattern_counts
                ),
            },
        }

    def render_index_markdown(self, catalog: Mapping[str, Any]) -> str:
        patterns = list(catalog["patterns"])
        curated = [p for p in patterns if not p.get("generated")]
        generated = [p for p in patterns if p.get("generated")]
        by_category: dict[str, list[Mapping[str, Any]]] = collections.defaultdict(list)
        for pattern in generated:
            by_category[str(pattern["category"])].append(pattern)
        category_titles = {
            "entrance-sequence": "对象动画链",
            "timing-grammar": "时间结构",
            "morph-state": "Morph 状态机制",
            "transition": "页面转场",
            "media": "音视频与命令",
        }
        lines = [
            "# 动画制作索引",
            "",
            "这是面向制作的唯一入口。先按意图搜索；得到 `id` 后只打开对应 Markdown，不要一次加载整个目录。",
            "",
            "```powershell",
            "& $py -X utf8 $cli animations search \"四张卡片 依次出现\"",
            "& $py -X utf8 $cli animations list --engine morph",
            "& $py -X utf8 $cli animations show content-stagger-assembly",
            "```",
            "",
            "## 先看高复用条目",
            "",
        ]
        for pattern in curated:
            doc = Path(str(pattern["doc"])).relative_to("references/animation-library").as_posix()
            lines.append(
                f"- **{pattern['name']}** · `{pattern['id']}` · "
                f"{' + '.join(pattern['engines'])} · [{pattern['summary']}]({doc})"
            )
        lines.extend(
            [
                "",
                "## 全量样张生成条目",
                "",
                "以下条目由逐页账本生成。换色、换文案和换素材不会另造机制；源页面仍全部保留在 `page-map.jsonl` 中。",
                "",
            ]
        )
        for category in (
            "timing-grammar",
            "morph-state",
            "transition",
            "media",
            "entrance-sequence",
        ):
            items = sorted(by_category.get(category, []), key=lambda item: item["id"])
            if not items:
                continue
            lines.extend([f"### {category_titles.get(category, category)}", ""])
            for pattern in items:
                doc = Path(str(pattern["doc"])).relative_to("references/animation-library").as_posix()
                lines.append(
                    f"- [{pattern['name']}]({doc}) · `{pattern['id']}` · "
                    f"{pattern['coverage']['path_pages']} 页 — {pattern['summary']}"
                )
            lines.append("")
        lines.extend(
            [
                "## 账本与审计",
                "",
                "- [`page-map.jsonl`](page-map.jsonl)：每个源路径、每一页的状态、机制、排除原因和复核标记。",
                "- [`coverage.json`](coverage.json)：路径页/唯一内容页覆盖率、生成条目数和映射不变量。",
                "- [`review-queue.jsonl`](review-queue.jsonl)：仍无法解释的页面；为空才表示本轮学习闭环。",
                "- [`EXCLUSIONS.md`](EXCLUSIONS.md)：静态素材、教程页、隐藏静态页等明确排除口径。",
                "- [`AUDIT.md`](AUDIT.md)：全量统计、视觉巡检范围、解析降级和目标播放器验收边界。",
                "- [`LEARNING.md`](LEARNING.md)：新增样张后如何继续循环学习。",
                "",
                f"当前索引共 {len(patterns)} 条：{len(curated)} 条人工精编 + {len(generated)} 条全量生成。",
                "",
            ]
        )
        return "\n".join(lines)

    def render_audit(
        self,
        coverage_report: Mapping[str, Any],
        manifest: Mapping[str, Any],
    ) -> str:
        visual_manifest = (
            SKILL_ROOT
            / "out"
            / "animation-corpus-previews"
            / "manifest.json"
        )
        rendered_files = 0
        if visual_manifest.is_file():
            try:
                preview_manifest = json.loads(
                    visual_manifest.read_text(encoding="utf-8-sig")
                )
                rendered_files = (
                    len(preview_manifest)
                    if isinstance(preview_manifest, list)
                    else len(preview_manifest.get("files", []))
                )
            except (OSError, json.JSONDecodeError):
                rendered_files = 0
        sheets = list(
            (SKILL_ROOT / "out" / "animation-corpus-contact-sheets").glob("*.png")
        )
        statuses = coverage_report["statuses"]
        lines = [
            "# 动画样张审计",
            "",
            "## 覆盖口径",
            "",
            f"- 源根：{len(manifest.get('source_roots', []))} 套。",
            f"- PPTX 路径：{manifest.get('file_path_count')}；SHA-256 唯一文件：{manifest.get('unique_hash_count')}。",
            f"- 路径页：{manifest.get('slide_path_count')}；唯一内容页：{manifest.get('canonical_slide_count')}。",
            f"- 页面归类：`classified={statuses.get('classified', 0)}`，`excluded={statuses.get('excluded', 0)}`，`needs-review={statuses.get('needs-review', 0)}`。",
            f"- Morph 边：{manifest.get('morph_edge_count')}。",
            "",
            "## 已完成的核对",
            "",
            f"- OOXML 全量解析：{manifest.get('parse_status', {}).get('parsed', 0)}/{manifest.get('file_path_count', 0)} 个路径成功打开。",
            f"- 真实 PowerPoint 静态预览：{rendered_files} 个唯一动画样张文件；共检查 {len(sheets)} 张联系表。",
            "- 全量页映射：每个路径页都保留 file_id、slide、canonical 引用、状态、机制和解析标记。",
            "- 机制文档：对象链、时间结构、Morph 状态、转场和媒体分别建档，并由索引引用。",
            "",
            "## 500 页套系的去重边界",
            "",
            "五份 500 页文件按颜色版本保存，动画机制复用同一组版式家族。视觉联系表以一份完整版逐页巡检；其余颜色版仍逐页解析、进入 `page-map.jsonl` 并映射到同一机制。换色不另造动画条目，但不会被从覆盖账本中删掉。",
            "",
            "## 静态预览与真实放映的区别",
            "",
            "- 静态预览可以核对版式、页面角色、教程页和视觉关系，不能证明播放器中的中间帧一定符合预期。",
            "- OOXML 与账本可以核对效果、时长、触发、路径、Morph 配对输入和媒体命令，不能代替目标 PowerPoint/M365 的真实插值与媒体播放。",
            f"- 本次完成的是全量结构核对、逐页归档和静态视觉巡检；尚未把 {manifest.get('canonical_slide_count')} 个唯一内容页逐一在 PowerPoint 中放映录屏。需要制作某条机制时，仍按对应文档做目标环境验收。",
            "",
            "## 已知反例与保护规则",
            "",
            "- timing 为空不一定是静态页：可能是 Morph、页面转场或媒体命令页。",
            "- 动画样张文件中可能混有教程页：按页面文字与文件类型联合排除。",
            "- 静态素材文件中的大量页面属于可替换资源，不作为独立动画学习。",
            "- 路径效果会保留终点；旧版式中的预偏移不能直接复制到普通成稿。",
            "- 文档只保存机制、参数和安全复刻方法，不复制第三方图片、图标或整页版式。",
            "",
        ]
        return "\n".join(lines)

    def render_exclusions(self, coverage_report: Mapping[str, Any]) -> str:
        reasons = collections.Counter(
            str(record["exclusion_reason"])
            for record in self.page_records
            if record["status"] == "excluded"
        )
        descriptions = {
            "instruction-file": "文件类型明确为模板修改说明或教程；整文件不进入动画机制学习。",
            "instruction-page-within-sample": "动画样张中混入的使用说明页；按页面文字识别，保留同文件中的真实动画页。",
            "static-asset-file": "文件名与内容角色表明它是背景、图标、箭头或图形素材，不是动画机制。",
            "hidden-static-slide": "隐藏且没有可读动画的草稿/备用页。",
            "empty-slide": "没有可读形状的空页。",
            "sound-or-media-only-no-motion": "只有媒体/声音节点、没有可读运动对象；由媒体条目单独解释。",
            "static-layout-no-motion": "普通静态版式页，没有对象动画、Morph 或页面转场；从动画样本中排除，但版式仍可人工参考。",
        }
        lines = [
            "# 动画学习排除口径",
            "",
            "排除不等于丢页。每一页仍存在于 `page-map.jsonl`，状态为 `excluded` 并带有明确原因。",
            "",
        ]
        for reason, count in sorted(reasons.items()):
            lines.append(f"- `{reason}`（{count} 页）：{descriptions.get(reason, reason)}")
        lines.extend(
            [
                "",
                "教程页即使带媒体 timing、转场或对象效果，也会先按页面角色排除；不会把这些“讲解如何操作”的节点误写成普通动画机制。",
                "",
            ]
        )
        return "\n".join(lines)

    def merge_catalog(
        self,
        previous_catalog: Mapping[str, Any],
        generated_entries: list[dict[str, Any]],
    ) -> dict[str, Any]:
        sources = dict(previous_catalog.get("sources") or {})
        for file_id, item in sorted(self.file_by_id.items()):
            sources[file_id] = str(item["path"])
        curated = [
            dict(pattern)
            for pattern in previous_catalog.get("patterns", [])
            if not pattern.get("generated")
        ]
        return {
            "version": 1,
            "updated": "2026-12-22",
            "sources": sources,
            "generated": {
                "by": GENERATED_BY,
                "corpus_schema": 6,
                "page_map": "references/animation-library/page-map.jsonl",
                "coverage": "references/animation-library/coverage.json",
            },
            "patterns": curated + generated_entries,
        }

    def build(self) -> int:
        previous_catalog_path = self.library / "index.json"
        previous_catalog = json.loads(
            previous_catalog_path.read_text(encoding="utf-8")
        )
        self.declared_specs()
        last_signature: str | None = None
        for pass_number in range(1, 11):
            records = self.classify_once()
            self.link_curated_patterns(previous_catalog)
            unresolved = [
                (record["file_id"], record["slide"])
                for record in records
                if record["status"] == "needs-review"
            ]
            signature = digest_text(json.dumps(unresolved, ensure_ascii=False))
            self.passes.append(
                {
                    "pass": pass_number,
                    "path_pages": len(records),
                    "unresolved": len(unresolved),
                }
            )
            if not unresolved or signature == last_signature:
                break
            last_signature = signature
        self.extra_specs_from_pages()
        generated_entries = self.catalog_entries()
        catalog = self.merge_catalog(previous_catalog, generated_entries)
        self.render_docs()
        manifest_path = self.corpus / "manifest.json"
        manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        excluded_paths = load_jsonl(self.corpus / "excluded.jsonl")
        coverage = self.build_coverage(manifest, catalog, excluded_paths)
        coverage["learning_loop"] = {
            "passes": len(self.passes),
            "history": self.passes,
            "fixed_point_reached": coverage["needs_review"] == 0,
        }
        coverage["accessibility"] = {
            "pages_with_reader_warning": sum(
                1
                for record in self.page_records
                if "reader-warning" in record["review_flags"]
            ),
            "pages_parsed_in_tolerant_or_fallback_mode": sum(
                1
                for record in self.page_records
                if str(record.get("parse_mode")) in {"tolerant", "fallback"}
            ),
        }
        patterns_dir = self.library / "patterns"
        for pattern_id, text in self.docs.items():
            atomic_write_text(patterns_dir / f"{pattern_id}.md", text)
        current_generated_docs = {
            str((SKILL_ROOT / str(pattern["doc"])).resolve())
            for pattern in generated_entries
        }
        patterns_root = patterns_dir.resolve()
        for pattern in previous_catalog.get("patterns", []):
            if not pattern.get("generated"):
                continue
            candidate = (SKILL_ROOT / str(pattern.get("doc", ""))).resolve()
            try:
                candidate.relative_to(patterns_root)
            except ValueError:
                continue
            if str(candidate) not in current_generated_docs and candidate.is_file():
                candidate.unlink()
        # A failed earlier build can leave a generated document that was
        # written before the catalog was updated.  The ownership marker is
        # explicit, so only builder-owned files are eligible for cleanup.
        for candidate in patterns_dir.glob("*.md"):
            if str(candidate.resolve()) in current_generated_docs:
                continue
            try:
                text = candidate.read_text(encoding="utf-8")
            except OSError:
                continue
            if f"generated by {GENERATED_BY}" in text:
                candidate.unlink()
        write_jsonl(self.library / "page-map.jsonl", self.page_records)
        write_jsonl(
            self.library / "review-queue.jsonl",
            [
                {
                    "file_id": record["file_id"],
                    "slide": record["slide"],
                    "path": record["path"],
                    "engines": record["engines"],
                    "review_flags": record["review_flags"],
                    "parse_mode": record["parse_mode"],
                }
                for record in self.page_records
                if record["status"] == "needs-review"
            ],
        )
        write_json(self.library / "coverage.json", coverage)
        write_json(previous_catalog_path, catalog)
        atomic_write_text(
            self.library / "INDEX.md", self.render_index_markdown(catalog)
        )
        atomic_write_text(
            self.library / "AUDIT.md",
            self.render_audit(coverage, manifest),
        )
        atomic_write_text(
            self.library / "EXCLUSIONS.md", self.render_exclusions(coverage)
        )
        print(
            json.dumps(
                {
                    "ok": coverage["needs_review"] == 0,
                    "path_pages": len(self.page_records),
                    "generated_patterns": len(generated_entries),
                    "catalog_patterns": len(catalog["patterns"]),
                    "statuses": coverage["statuses"],
                    "passes": self.passes,
                    "coverage": str(self.library / "coverage.json"),
                },
                ensure_ascii=False,
                indent=2,
            )
        )
        return 0 if coverage["needs_review"] == 0 else 2


def verify_library(library: Path) -> int:
    coverage_path = library / "coverage.json"
    page_map_path = library / "page-map.jsonl"
    catalog_path = library / "index.json"
    problems: list[str] = []
    try:
        coverage = json.loads(coverage_path.read_text(encoding="utf-8"))
        catalog = json.loads(catalog_path.read_text(encoding="utf-8"))
        page_map = load_jsonl(page_map_path)
    except (OSError, json.JSONDecodeError) as exc:
        print(f"ERROR: {exc}")
        return 1
    expected = int(coverage["corpus"]["slide_path_count"])
    if len(page_map) != expected:
        problems.append(f"page-map has {len(page_map)} rows, expected {expected}")
    keys = [(item["file_id"], item["slide"]) for item in page_map]
    if len(keys) != len(set(keys)):
        problems.append("page-map contains duplicate file_id/slide keys")
    pattern_ids = {pattern["id"] for pattern in catalog.get("patterns", [])}
    referenced = {
        pattern_id
        for record in page_map
        for pattern_id in record.get("pattern_ids", [])
    }
    missing = sorted(referenced - pattern_ids)
    if missing:
        problems.append(f"page-map references missing catalog entries: {missing}")
    if coverage.get("needs_review") != 0:
        problems.append(f"review queue is not empty: {coverage.get('needs_review')}")
    for pattern in catalog.get("patterns", []):
        if not (SKILL_ROOT / pattern["doc"]).is_file():
            problems.append(f"missing doc: {pattern['doc']}")
    counts = collections.Counter(item["status"] for item in page_map)
    if sum(counts.values()) != expected:
        problems.append("status counts do not sum to path pages")
    if problems:
        print(json.dumps({"ok": False, "problems": problems}, ensure_ascii=False, indent=2))
        return 1
    print(
        json.dumps(
            {
                "ok": True,
                "path_pages": len(page_map),
                "statuses": dict(sorted(counts.items())),
                "catalog_patterns": len(pattern_ids),
                "referenced_patterns": len(referenced),
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--corpus", type=Path, default=DEFAULT_CORPUS)
    parser.add_argument("--library", type=Path, default=DEFAULT_LIBRARY)
    parser.add_argument("--verify", action="store_true", help="verify generated outputs")
    args = parser.parse_args()
    library = args.library.resolve()
    if args.verify:
        return verify_library(library)
    builder = LibraryBuilder(args.corpus, library)
    return builder.build()


if __name__ == "__main__":
    raise SystemExit(main())
