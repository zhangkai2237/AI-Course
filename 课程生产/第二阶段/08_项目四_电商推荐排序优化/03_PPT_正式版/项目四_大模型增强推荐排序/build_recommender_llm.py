#!/usr/bin/env python3
"""Build the lecture deck: 大模型增强的电商推荐重排系统.

The --proof mode renders the three approved design anchors before the full deck is authored.
The full zero-argument mode will be extended after the anchor checkpoint.
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
SKILL = Path("/Users/keivn/.codex/skills/slide-maker")
sys.path.insert(0, str(SKILL / "scripts"))

import deckkit as dk  # noqa: E402
import presets  # noqa: E402
from pptx.dml.color import RGBColor  # noqa: E402
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR  # noqa: E402


# The user selected direction B at the direction gate.
STYLE = presets.apply("blueprint")
dk.use_platform_fonts(verbose=True)
dk.set_palette(font="Noto Sans CJK SC", display="Noto Sans CJK SC", mono="Menlo",
               eafont="Noto Sans CJK SC", eadisplay="Noto Sans CJK SC")

OUT = ROOT / "项目四_大模型增强电商推荐重排_正式授课PPT_v1.0.pptx"
PROOF_DIR = ROOT / "anchor_proof"
PROOF_OUT = PROOF_DIR / "项目四_蓝图风格_三页样张.pptx"
TAG = "项目四｜大模型增强电商推荐重排"

# Blueprint palette — text-safe and mark-safe pairs were checked at plan time.
BG = RGBColor(0x0A, 0x1B, 0x38)
PANEL = RGBColor(0x10, 0x2A, 0x50)
PANEL_2 = RGBColor(0x0D, 0x23, 0x45)
GRID = RGBColor(0x18, 0x3A, 0x63)
LINE = RGBColor(0x3F, 0x7D, 0xAE)
CYAN = RGBColor(0x46, 0xB4, 0xE8)
CYAN_2 = RGBColor(0x79, 0xD5, 0xF4)
CORAL = RGBColor(0xF1, 0x76, 0x4E)
INK = RGBColor(0xEA, 0xF2, 0xFF)
MUTED = RGBColor(0x8F, 0xA6, 0xC4)
PALE = RGBColor(0xE7, 0xF4, 0xFF)
PALE_2 = RGBColor(0xD3, 0xE9, 0xF7)
NAVY_TEXT = RGBColor(0x0A, 0x1B, 0x38)
GREEN = RGBColor(0x55, 0xD6, 0xA6)
AMBER = RGBColor(0xF4, 0xC5, 0x63)
RED = RGBColor(0xEE, 0x6B, 0x6E)


def _grid(slide, *, dense: bool = False):
    """Quiet blueprint register signature, drawn behind content."""
    step = 0.34 if dense else 0.50
    x = 0.0
    while x <= 10.0:
        dk.connector(slide, (x, 0.0), (x, 5.625), color=GRID, width=0.35, arrow=False)
        x += step
    y = 0.0
    while y <= 5.625:
        dk.connector(slide, (0.0, y), (10.0, y), color=GRID, width=0.35, arrow=False)
        y += step
    # survey-style corner marks keep the register visible without a loud repeated motif.
    dk.connector(slide, (0.28, 0.28), (0.82, 0.28), color=CYAN, width=1.0, arrow=False)
    dk.connector(slide, (0.28, 0.28), (0.28, 0.65), color=CYAN, width=1.0, arrow=False)
    dk.connector(slide, (9.18, 5.34), (9.72, 5.34), color=CYAN, width=1.0, arrow=False)
    dk.connector(slide, (9.72, 4.97), (9.72, 5.34), color=CYAN, width=1.0, arrow=False)


def _header(slide, title: str, kicker: str, page: int, *, treatment: str = "rail"):
    """Three quiet header treatments; avoids a single stamped title template."""
    if treatment == "tab":
        dk.box(slide, 0.55, 0.28, 1.78, 0.42, fill=CYAN, line=CYAN)
        dk.text(slide, 0.55, 0.28, 1.78, 0.42,
                [[(kicker, 9, NAVY_TEXT, True, False, "Arial")]],
                align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, space_after=0)
        tx = 0.55
    elif treatment == "ordinal":
        dk.text(slide, 0.55, 0.28, 0.75, 0.40,
                [[(f"{page:02d}", 20, CYAN, True, False, "Menlo")]], space_after=0)
        dk.text(slide, 1.28, 0.34, 2.5, 0.28,
                [[(kicker, 9, MUTED, True, False, "Menlo")]], space_after=0)
        tx = 0.55
    else:
        dk.box(slide, 0.55, 0.30, 0.08, 0.70, fill=CYAN, line=CYAN)
        dk.text(slide, 0.78, 0.30, 2.6, 0.28,
                [[(kicker, 9, CYAN_2, True, False, "Menlo")]], space_after=0)
        tx = 0.78
    dk.text(slide, tx, 0.67, 8.55 - (tx - 0.55), 0.55,
            [[(title, 25, INK, True, False, "Noto Sans CJK SC", "Noto Sans CJK SC")]],
            anchor=MSO_ANCHOR.MIDDLE, space_after=0)
    dk.text(slide, 9.10, 0.34, 0.48, 0.28,
            [[(f"{page:02d}", 9, MUTED, True, False, "Menlo")]],
            align=PP_ALIGN.RIGHT, space_after=0)


def _footer(slide, page: int):
    dk.connector(slide, (0.55, 5.27), (9.45, 5.27), color=LINE, width=0.55, arrow=False)
    dk.text(slide, 0.55, 5.31, 7.8, 0.22,
            [[(TAG, 7.5, MUTED, False, False, "Noto Sans CJK SC", "Noto Sans CJK SC")]], space_after=0)
    dk.text(slide, 8.75, 5.31, 0.70, 0.22,
            [[(f"{page:02d}/45", 7.5, MUTED, True, False, "Menlo")]],
            align=PP_ALIGN.RIGHT, space_after=0)


def _lane(slide, rect, title: str, subtitle: str = "", *, accent=CYAN):
    x, y, w, h = rect
    # Outline-only lane boundary: it behaves like a ProcessOn swimlane, not an opaque card.
    # Keeping it unfilled also lets edge-docked connectors cross the lane without being
    # misread as arrows terminating inside a content block.
    dk.box(slide, x, y, w, h, fill=None, line=LINE, line_w=0.8)
    dk.box(slide, x, y, 1.38, h, fill=PANEL, line=LINE, line_w=0.8)
    dk.text(slide, x + 0.15, y + 0.17, 1.08, 0.32,
            [[(title, 12, accent, True, False, "Noto Sans CJK SC", "Noto Sans CJK SC")]], space_after=0)
    if subtitle:
        dk.text(slide, x + 0.15, y + 0.49, 1.08, max(0.28, h - 0.56),
                [[(subtitle, 8.5, MUTED, False, False, "Noto Sans CJK SC", "Noto Sans CJK SC")]],
                space_after=0)


def _flow_node(slide, rect, label: str, sub: str = "", *, focal=False, store=False, optional=False):
    x, y, w, h = rect
    fill = CORAL if focal else PALE
    line = CORAL if focal else CYAN
    shp = dk.box(slide, x, y, w, h, fill=fill, line=line, line_w=1.0)
    if store:
        dk.box(slide, x + w - 0.31, y + 0.08, 0.22, 0.18, fill=PALE_2, line=line, line_w=0.7, round=True)
        dk.text(slide, x + w - 0.31, y + 0.08, 0.22, 0.18,
                [[("DB", 5.5, NAVY_TEXT, True, False, "Menlo")]],
                align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, space_after=0)
    runs = [[(label, 11.0, NAVY_TEXT, True, False, "Noto Sans CJK SC", "Noto Sans CJK SC")]]
    if sub:
        sub_color = NAVY_TEXT if focal else RGBColor(0x4E, 0x63, 0x79)
        runs.append([(sub, 8.0, sub_color, False, False,
                      "Noto Sans CJK SC", "Noto Sans CJK SC")])
    dk.text(slide, x + 0.06, y + 0.03, w - 0.12, h - 0.06, runs,
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, space_after=0)
    if optional:
        dk.text(slide, x + 0.05, y + 0.04, 0.36, 0.18,
                [[("可选", 5.5, NAVY_TEXT, True, False, "Noto Sans CJK SC", "Noto Sans CJK SC")]],
                space_after=0)
    return shp


def _orth(slide, a, b, *, color=CYAN, label="", style="solid", via_y=None, via_x=None,
          width=1.25, arrow=True):
    """ProcessOn-like orthogonal connector, docked to node edges."""
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    ac = (ax + aw / 2, ay + ah / 2)
    bc = (bx + bw / 2, by + bh / 2)
    p0 = dk.edge_point(a, bc, inset=-0.02)
    p1 = dk.edge_point(b, ac, inset=-0.02)
    if via_y is not None:
        pts = [p0, (p0[0], via_y), (p1[0], via_y), p1]
    elif via_x is not None:
        pts = [p0, (via_x, p0[1]), (via_x, p1[1]), p1]
    elif abs(p0[1] - p1[1]) < 0.08 or abs(p0[0] - p1[0]) < 0.08:
        return dk.connector(slide, p0, p1, color=color, width=width, arrow=arrow,
                            label=label, label_c=color, style=style)
    else:
        mx = (p0[0] + p1[0]) / 2
        pts = [p0, (mx, p0[1]), (mx, p1[1]), p1]
    return dk.elbow_connector(slide, pts, color=color, width=width, arrow=arrow,
                              label=label, label_c=color, style=style)


def _pill(slide, x, y, w, text_value, *, fill=PANEL, line=LINE, color=INK):
    dk.box(slide, x, y, w, 0.30, fill=fill, line=line, line_w=0.7, round=True)
    dk.text(slide, x, y, w, 0.30,
            [[(text_value, 8.5, color, True, False, "Noto Sans CJK SC", "Noto Sans CJK SC")]],
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, space_after=0)


def slide_02_signature(prs):
    """role=hook | form=process-flow narrowing path | build: five stages reveal in order |
    takeaway='推荐排序不是全量一次算完，而是把百万商品逐级收敛到十个位置'"""
    s = dk.add_slide(prs)
    _grid(s, dense=True)
    _header(s, "一百万件商品，首页只有十个位置", "OPENING QUESTION", 2, treatment="ordinal")
    _footer(s, 2)

    # Main ProcessOn-style lane and group boundary.
    dk.box(s, 0.55, 1.42, 8.90, 2.65, fill=None, line=LINE, line_w=0.9)
    dk.text(s, 0.78, 1.58, 2.40, 0.30,
            [[("推荐候选收敛链路", 10, CYAN_2, True, False, "Menlo", "Noto Sans CJK SC")]],
            space_after=0)
    dk.text(s, 7.42, 1.58, 1.72, 0.30,
            [[("不是一次全量排序", 9, CORAL, True, False, "Noto Sans CJK SC", "Noto Sans CJK SC")]],
            align=PP_ALIGN.RIGHT, space_after=0)

    labels = [
        ("全量商品池", "1,000,000", 1.72),
        ("多路召回", "5,000", 1.55),
        ("粗排", "500", 1.35),
        ("精排", "50", 1.16),
        ("首页展示", "10", 1.02),
    ]
    rects = []
    x = 0.82
    gap = 0.35
    for i, (lab, val, w) in enumerate(labels):
        rects.append((x, 2.10, w, 1.18))
        x += w + gap

    # Connectors first: professional z-order and edge docking.
    for i in range(len(rects) - 1):
        c = _orth(s, rects[i], rects[i + 1], color=CORAL, width=2.4)
        if isinstance(c, list):
            for seg in c:
                dk.tag_motif(seg, loud=True)
        else:
            dk.tag_motif(c, loud=True)

    for i, ((lab, val, _w), rect) in enumerate(zip(labels, rects)):
        x0, y0, w0, h0 = rect
        focal = i == len(rects) - 1
        dk.box(s, x0, y0, w0, h0, fill=CORAL if focal else PALE,
               line=CORAL if focal else CYAN, line_w=1.0)
        dk.text(s, x0 + 0.06, y0 + 0.10, w0 - 0.12, h0 - 0.20,
                [[(lab, 11.0, NAVY_TEXT, True, False, "Noto Sans CJK SC", "Noto Sans CJK SC")],
                 [(val, 18 if i < 2 else 20, NAVY_TEXT, True, False, "Arial")]],
                align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, space_after=0, wrap=False)
        if i < len(rects) - 1:
            ratio = ["0.5%进入候选", "10%进入粗排", "10%进入精排", "20%最终展示"][i]
            _pill(s, x0 + w0 - 0.02, 3.47, 1.33, ratio, fill=PANEL, line=LINE, color=MUTED)

    dk.box(s, 0.78, 4.30, 8.42, 0.60, fill=PANEL, line=LINE, line_w=0.8)
    dk.text(s, 0.98, 4.30, 8.02, 0.60,
            [[("排序真正要解决的是：", 15, MUTED, False, False, "Noto Sans CJK SC", "Noto Sans CJK SC"),
              ("在有限计算预算内，把最可能有价值的商品留到最后。", 15, INK, True, False, "Noto Sans CJK SC", "Noto Sans CJK SC")]],
            anchor=MSO_ANCHOR.MIDDLE, space_after=0)
    dk.speaker_notes(s, "先问学生：如果平台有一百万件商品，能否对每件商品都运行最复杂的模型？随后沿着珊瑚色路径解释，推荐系统通过召回、粗排、精排逐步缩小候选范围，最终只留下首页的十个位置。数据来源：本页数量为教学流程示意，不代表真实业务口径。")
    dk.design_intent(s, envelope="band", reason="珊瑚色证据轨迹本身就是收敛链路")


def slide_27_architecture(prs):
    """role=method | form=ProcessOn-style swimlane architecture | build: evidence lane, item lane,
    recommendation lane, then feedback | takeaway='场景卡必须同时进入召回、粗排、精排与Top N语义重排'"""
    s = dk.add_slide(prs)
    _grid(s)
    _header(s, "场景卡要进入完整推荐链路，而不是只做最后重排", "SYSTEM ARCHITECTURE", 27, treatment="rail")
    _footer(s, 27)

    lanes = [
        ((0.55, 1.34, 8.90, 1.05), "用户语义层", "行为 → 场景", CORAL),
        ((0.55, 2.50, 8.90, 1.55), "推荐决策层", "召回 → 重排", CYAN),
        ((0.55, 4.16, 8.90, 0.92), "商品语义层", "资料 → 语义", GREEN),
    ]
    for rect, title, sub, acc in lanes:
        _lane(s, rect, title, sub, accent=acc)

    # Rects: all geometry first, then connectors, then nodes, like a real diagram editor.
    behavior = (2.10, 1.55, 1.15, 0.64)
    scene_llm = (3.65, 1.50, 1.36, 0.72)
    scene_store = (5.44, 1.50, 1.28, 0.72)
    trigger = (7.16, 1.55, 1.48, 0.64)

    recall = (1.98, 2.92, 1.08, 0.66)
    coarse = (3.25, 2.92, 1.08, 0.66)
    fine = (4.52, 2.92, 1.08, 0.66)
    semantic = (5.79, 2.83, 1.28, 0.84)
    rerank = (7.28, 2.92, 1.34, 0.66)

    item_db = (2.10, 4.30, 1.15, 0.64)
    item_llm = (3.65, 4.30, 1.36, 0.64)
    item_store = (5.44, 4.30, 1.28, 0.64)

    # Horizontal lane connectors.
    _orth(s, behavior, scene_llm, color=CORAL)
    _orth(s, scene_llm, scene_store, color=CORAL)
    _orth(s, scene_store, trigger, color=CORAL)
    for a, b in zip([recall, coarse, fine, semantic], [coarse, fine, semantic, rerank]):
        _orth(s, a, b, color=CYAN, width=1.6)
    _orth(s, item_db, item_llm, color=GREEN)
    _orth(s, item_llm, item_store, color=GREEN)

    # Cross-lane feature injection: orthogonal dashed links, never diagonal spaghetti.
    _orth(s, scene_store, recall, color=CORAL, style="dashed", via_x=5.18, width=1.1)
    _orth(s, scene_store, fine, color=CORAL, style="dashed", via_x=5.18, width=1.1)
    _orth(s, scene_store, semantic, color=CORAL, style="dashed", via_x=6.92, width=1.1)
    _orth(s, item_store, recall, color=GREEN, style="dashed", via_x=2.32, width=1.0)
    _orth(s, item_store, fine, color=GREEN, style="dashed", via_x=5.18, width=1.0)

    # Feedback path from exposure to trigger service.
    dk.elbow_connector(s, [(8.62, 3.25), (8.92, 3.25), (8.92, 1.86), (8.64, 1.86)],
                       color=MUTED, width=1.0, style="dotted", head="open")

    _flow_node(s, behavior, "行为日志", "点击·搜索·购买", store=True)
    _flow_node(s, scene_llm, "场景推断服务", "LLM + 规则校验", focal=True)
    _flow_node(s, scene_store, "用户场景卡", "证据·需求·置信度", store=True)
    _flow_node(s, trigger, "触发与更新", "事件驱动/定时刷新")

    _flow_node(s, recall, "语义召回", "扩充候选集")
    _flow_node(s, coarse, "粗排", "轻量过滤")
    _flow_node(s, fine, "精排", "场景匹配特征")
    _flow_node(s, semantic, "Top N语义判断", "输出语义特征", focal=True)
    _flow_node(s, rerank, "业务重排", "库存·价格·多样性")

    _flow_node(s, item_db, "商品资料", "标题·属性·详情", store=True)
    _flow_node(s, item_llm, "商品理解服务", "抽取语义标签")
    _flow_node(s, item_store, "商品语义卡", "用途·场景·限制", store=True)

    # Legend and key conclusion.
    _pill(s, 7.20, 4.42, 0.72, "实线", fill=PANEL, line=CYAN, color=CYAN_2)
    _pill(s, 7.98, 4.42, 0.72, "虚线", fill=PANEL, line=CORAL, color=CORAL)
    _pill(s, 8.76, 4.42, 0.52, "反馈", fill=PANEL, line=MUTED, color=MUTED)
    dk.text(s, 7.10, 4.77, 2.20, 0.22,
            [[("主流程 / 特征注入 / 行为回流", 7.5, MUTED, False, False, "Noto Sans CJK SC", "Noto Sans CJK SC")]],
            align=PP_ALIGN.RIGHT, space_after=0)

    dk.speaker_notes(s, "这一页是课程的核心架构图。先看用户语义层：行为日志经过大模型和规则校验生成场景卡。再看商品语义层：商品资料生成商品语义卡。两类语义特征都要注入召回、精排和Top N语义判断，最后仍由业务重排控制库存、价格和多样性。大模型不是替代推荐系统，而是提供新的语义信号。")
    dk.design_intent(s, envelope="full-bleed", reason="ProcessOn式三泳道系统图承载最复杂链路")


def slide_39_ablation(prs):
    """role=evidence | form=ablation switch matrix + performance tracks | build: configurations
    reveal left-to-right | takeaway='召回、精排与语义重排解决的是不同问题'"""
    s = dk.add_slide(prs)
    _grid(s)
    _header(s, "消融实验要回答：究竟是哪一个模块带来了提升？", "TEACHING SIMULATION", 39, treatment="tab")
    _footer(s, 39)

    configs = ["传统排序", "＋场景召回", "＋场景精排", "完整场景增强"]
    cols = [1.52, 3.42, 5.32, 7.22]
    col_w = 1.62

    # Header row.
    dk.text(s, 0.62, 1.45, 0.80, 0.38,
            [[("配置", 10, MUTED, True, False, "Menlo", "Noto Sans CJK SC")]],
            anchor=MSO_ANCHOR.MIDDLE, space_after=0)
    for i, (x, name) in enumerate(zip(cols, configs)):
        dk.box(s, x, 1.38, col_w, 0.58, fill=CORAL if i == 3 else PANEL, line=CORAL if i == 3 else LINE, line_w=0.8)
        dk.text(s, x + 0.06, 1.38, col_w - 0.12, 0.58,
                [[(name, 10, NAVY_TEXT if i == 3 else INK, True, False, "Noto Sans CJK SC", "Noto Sans CJK SC")]],
                align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, space_after=0)

    # Switch matrix clarifies what each variant actually turns on.
    modules = ["场景召回", "场景精排", "Top N语义重排"]
    enabled = [
        [0, 1, 1, 1],
        [0, 0, 1, 1],
        [0, 0, 0, 1],
    ]
    for r, module in enumerate(modules):
        yy = 2.02 + r * 0.48
        dk.text(s, 0.62, yy, 0.82, 0.36,
                [[(("Top N\n语义重排" if module.startswith("Top N") else module), 8.5, INK, True, False,
                   "Noto Sans CJK SC", "Noto Sans CJK SC")]],
                anchor=MSO_ANCHOR.MIDDLE, space_after=0)
        for c, x in enumerate(cols):
            mark = "●" if enabled[r][c] else "○"
            color = GREEN if enabled[r][c] else MUTED
            dk.text(s, x, yy, col_w, 0.36,
                    [[(mark, 16, color, True, False, "Arial")]],
                    align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, space_after=0)

    dk.connector(s, (0.62, 3.52), (8.90, 3.52), color=LINE, width=0.7, arrow=False)

    # Three aligned performance tracks; values from the lecture's simulated dataset.
    metrics = [
        ("候选召回率", [72, 84, 84, 84], "%", 60, 90),
        ("Recall@5", [43, 45, 54, 59], "%", 35, 65),
        ("NDCG@5", [39, 41, 49, 55], "", 30, 60),
    ]
    for r, (label, vals, unit, lo, hi) in enumerate(metrics):
        yy = 3.72 + r * 0.43
        dk.text(s, 0.62, yy, 0.82, 0.30,
                [[(label, 8.5, MUTED, True, False, "Noto Sans CJK SC", "Noto Sans CJK SC")]],
                anchor=MSO_ANCHOR.MIDDLE, space_after=0)
        for c, (x, val) in enumerate(zip(cols, vals)):
            frac = max(0.0, min(1.0, (val - lo) / (hi - lo)))
            dk.meter_bar(s, x + 0.08, yy + 0.09, col_w - 0.62, frac,
                         value=f"{val}{unit}", label=None,
                         accent=CORAL if c == 3 else CYAN,
                         track=LINE, ink=INK, h=0.13,
                         value_size=8.0, value_w=0.46, value_pad=0.05)

    dk.box(s, 0.62, 4.92, 8.28, 0.22, fill=PANEL, line=LINE, line_w=0.6)
    dk.text(s, 0.76, 4.84, 8.00, 0.38,
            [[("场景召回改善覆盖；场景精排改善位置；语义重排进一步减少重复与无关商品。", 10.5, INK, True, False, "Noto Sans CJK SC", "Noto Sans CJK SC")]],
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, space_after=0)
    dk.text(s, 8.15, 1.08, 0.76, 0.22,
            [[("教学模拟", 7.5, AMBER, True, False, "Noto Sans CJK SC", "Noto Sans CJK SC")]],
            align=PP_ALIGN.RIGHT, space_after=0)
    dk.speaker_notes(s, "提醒学生：这是教学模拟数据，不代表真实业务效果。先看开关矩阵，四组实验逐步打开场景召回、场景精排和Top N语义重排。再看指标：场景召回主要提升候选覆盖，场景精排和语义重排继续改善Recall@5与NDCG@5。消融实验的价值是把整体提升拆解到具体模块。数据来源：老师讲义中的教学模拟结果。")
    dk.design_intent(s, envelope="dashboard", reason="配置开关与三条指标轨道同页对应")


PROOF_SLIDES = [slide_02_signature, slide_27_architecture, slide_39_ablation]


def build(proof: bool = False):
    prs = dk.blank_deck()
    slides = PROOF_SLIDES if proof else PROOF_SLIDES
    for fn in slides:
        fn(prs)
    # Proof mode is still held to the strict geometry gate.
    dk.lint_layout(prs, strict=True)
    out = PROOF_OUT if proof else OUT
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(out)
    dk.declare_delivery(out, "presented")
    print(f"saved -> {out} | slides: {len(prs.slides._sldIdLst)}")
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--proof", action="store_true")
    args = ap.parse_args()
    build(proof=args.proof)


if __name__ == "__main__":
    main()
