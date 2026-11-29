#!/usr/bin/env python3
"""Build the approved 45-slide lecture deck.

Source: 项目四_大模型增强电商推荐重排_老师讲义_v0.3.md
Direction: Blueprint B, with ProcessOn-like editable diagrams.
"""
from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
SKILL = Path("/Users/keivn/.codex/skills/slide-maker")
sys.path.insert(0, str(SKILL / "scripts"))
sys.path.insert(0, str(ROOT))

import deckkit as dk  # noqa: E402
from anim import Build  # noqa: E402
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR  # noqa: E402

import build_recommender_llm as b  # noqa: E402


OUT = ROOT / "项目四_大模型增强电商推荐重排_正式授课PPT_v1.0.pptx"
ICON = ROOT / "assets" / "icons"


def _slide(prs, page, title, kicker, *, treatment="rail", dense=False):
    s = dk.add_slide(prs)
    b._grid(s, dense=dense)
    b._header(s, title, kicker, page, treatment=treatment)
    b._footer(s, page)
    return s


def _center_text(slide, rect, text, *, size=14, color=b.INK, bold=True, fill=None,
                 line=b.LINE, align=PP_ALIGN.CENTER):
    x, y, w, h = rect
    if fill is not None or line is not None:
        dk.box(slide, x, y, w, h, fill=fill, line=line, line_w=0.8)
    return dk.text(slide, x + 0.08, y + 0.04, w - 0.16, h - 0.08,
                   [[(text, size, color, bold, False, "Noto Sans CJK SC", "Noto Sans CJK SC")]],
                   align=align, anchor=MSO_ANCHOR.MIDDLE, space_after=0)


def _body(slide, x, y, w, h, text, *, size=13, color=b.INK, bold=False, align=PP_ALIGN.LEFT):
    return dk.text(slide, x, y, w, h,
                   [[(text, size, color, bold, False, "Noto Sans CJK SC", "Noto Sans CJK SC")]],
                   align=align, anchor=MSO_ANCHOR.MIDDLE, space_after=0)


def _label(slide, x, y, w, text, *, color=b.CYAN_2):
    return dk.text(slide, x, y, w, 0.25,
                   [[(text, 9, color, True, False, "Menlo", "Noto Sans CJK SC")]], space_after=0)


def _icon_tile(slide, name, x, y, *, size=0.46, fill=b.PANEL):
    return dk.icon_tile(slide, x, y, size, str(ICON / f"{name}.png"), shape="square",
                        fill=fill, ring=b.LINE, pad=0.10, alt=f"{name} icon")


def _takeaway(slide, text, *, y=4.62, accent=b.CORAL, label="课堂结论"):
    dk.box(slide, 0.72, y, 8.56, 0.42, fill=b.PANEL, line=b.LINE, line_w=0.7)
    dk.text(slide, 0.90, y, 1.00, 0.42,
            [[(label, 9, accent, True, False, "Noto Sans CJK SC", "Noto Sans CJK SC")]],
            anchor=MSO_ANCHOR.MIDDLE, space_after=0)
    dk.text(slide, 1.88, y, 7.15, 0.42,
            [[(text, 12, b.INK, True, False, "Noto Sans CJK SC", "Noto Sans CJK SC")]],
            anchor=MSO_ANCHOR.MIDDLE, space_after=0)


def _card(slide, x, y, w, h, title, body="", *, accent=b.CYAN, icon=None, focal=False):
    fill = b.CORAL if focal else b.PANEL
    line = b.CORAL if focal else b.LINE
    dk.box(slide, x, y, w, h, fill=fill, line=line, line_w=0.85)
    tx = x + 0.18
    if icon:
        _icon_tile(slide, icon, x + 0.16, y + 0.16, size=0.42,
                   fill=b.NAVY_TEXT if focal else b.PANEL_2)
        tx = x + 0.70
    dk.text(slide, tx, y + 0.14, x + w - tx - 0.14, 0.38,
            [[(title, 13, b.NAVY_TEXT if focal else b.INK, True, False,
               "Noto Sans CJK SC", "Noto Sans CJK SC")]], space_after=0)
    if body:
        dk.text(slide, x + 0.18, y + 0.60, w - 0.36, h - 0.72,
                [[(body, 11.5, b.NAVY_TEXT if focal else b.MUTED, False, False,
                   "Noto Sans CJK SC", "Noto Sans CJK SC")]], space_after=0)


def _divider(prs, page, number, title, subtitle, minutes, icon):
    s = dk.add_slide(prs)
    b._grid(s, dense=True)
    dk.text(s, 0.62, 0.55, 1.70, 0.54,
            [[(f"SECTION {number}", 11, b.CYAN_2, True, False, "Menlo")]], space_after=0)
    dk.text(s, 0.62, 1.24, 7.15, 1.15,
            [[(title, 30, b.INK, True, False, "Noto Sans CJK SC", "Noto Sans CJK SC")]],
            anchor=MSO_ANCHOR.MIDDLE, space_after=0)
    dk.box(s, 0.62, 2.72, 5.75, 0.06, fill=b.CORAL, line=b.CORAL)
    _body(s, 0.62, 3.05, 6.55, 0.74, subtitle, size=15, color=b.MUTED)
    _icon_tile(s, icon, 7.55, 1.30, size=1.25, fill=b.PANEL)
    _center_text(s, (7.35, 3.45, 1.65, 0.58), minutes, size=14, color=b.NAVY_TEXT,
                 fill=b.CYAN, line=b.CYAN)
    b._footer(s, page)
    dk.speaker_notes(s, f"进入第{number}节：{title}。本节建议用时{minutes}。先说明这一节的学习任务，再进入案例和练习。")
    dk.design_intent(s, envelope="upper", reason="章节标题页以大标题和单一图标建立节奏")
    return s


def slide_01_cover(prs):
    """role=cover | form=hero evidence trace | static: opening poster | takeaway='大模型为推荐系统补充用户场景与商品语义'"""
    s = dk.add_slide(prs)
    b._grid(s, dense=True)
    dk.text(s, 0.62, 0.48, 3.10, 0.30,
            [[("PROJECT 04 · AI PRODUCT", 10, b.CYAN_2, True, False, "Menlo")]], space_after=0)
    dk.text(s, 0.62, 1.02, 8.10, 1.38,
            [[("大模型增强的\n电商推荐排序系统", 31, b.INK, True, False,
               "Noto Sans CJK SC", "Noto Sans CJK SC")]], space_after=0)
    dk.text(s, 0.66, 2.64, 6.85, 0.50,
            [[("从行为信号，到用户场景，再到商品语义匹配", 15, b.MUTED, False, False,
               "Noto Sans CJK SC", "Noto Sans CJK SC")]], space_after=0)
    rects = [(0.72, 3.58, 2.00, 0.72), (3.34, 3.58, 2.00, 0.72), (5.96, 3.58, 2.00, 0.72)]
    for a, c in zip(rects, rects[1:]):
        b._orth(s, a, c, color=b.CORAL, width=2.2)
    _center_text(s, rects[0], "行为事实", size=15, fill=b.PANEL, line=b.CYAN)
    _center_text(s, rects[1], "场景理解", size=15, color=b.NAVY_TEXT, fill=b.CORAL, line=b.CORAL)
    _center_text(s, rects[2], "推荐决策", size=15, fill=b.PANEL, line=b.CYAN)
    dk.text(s, 8.50, 4.63, 0.90, 0.30,
            [[("185 MIN", 10, b.AMBER, True, False, "Menlo")]],
            align=PP_ALIGN.RIGHT, space_after=0)
    dk.text(s, 0.62, 5.17, 5.50, 0.24,
            [[("第二阶段 · 第四个项目", 8.5, b.MUTED, False, False, "Noto Sans CJK SC")]], space_after=0)
    dk.speaker_notes(s, "今天不把大模型当成一个新的客服入口，而是把它放进推荐链路里。课程从传统推荐排序讲起，再讨论大模型如何把零散行为组织成场景，并将场景用于召回、排序和商品理解。")
    dk.design_intent(s, envelope="upper", reason="证据轨迹从行为事实延伸到推荐决策")


def slide_03_learning_map(prs):
    """role=agenda | form=6-part route | build: six sections reveal in order | takeaway='课程先讲C端精准度，再抬升到B端商品理解'"""
    s = _slide(prs, 3, "这门课从排序基础走到完整语义闭环", "LEARNING MAP", treatment="tab")
    bld = Build(s)
    items = [
        ("01", "排序基础", "召回→粗排→精排→重排", "database", b.CYAN),
        ("02", "当前问题", "相关但不够准", "filter", b.CORAL),
        ("03", "用户场景", "让行为形成故事", "user-round-search", b.CORAL),
        ("04", "链路融合", "场景进入全链路", "route", b.CYAN),
        ("05", "效果评估", "从可信到A/B", "flask-conical", b.AMBER),
        ("06", "商品理解", "从C端抬升到B端", "tag", b.GREEN),
    ]
    positions = [(0.70, 1.55), (3.72, 1.55), (6.74, 1.55),
                 (0.70, 3.03), (3.72, 3.03), (6.74, 3.03)]
    for (no, title, sub, icon, acc), (x, y) in zip(items, positions):
        with bld.step():
            dk.box(s, x, y, 2.68, 1.10, fill=b.PANEL, line=acc, line_w=0.9)
            _icon_tile(s, icon, x + 0.16, y + 0.18, size=0.48, fill=b.PANEL_2)
            _label(s, x + 0.78, y + 0.16, 0.46, no, color=acc)
            _body(s, x + 0.78, y + 0.39, 1.70, 0.32, title, size=14, bold=True)
            _body(s, x + 0.18, y + 0.78, 2.30, 0.22, sub, size=10.5, color=b.MUTED)
    bld.apply(effect="appear")
    dk.speaker_notes(s, "课程结构故意先从C端体验出发：推荐为什么不准、怎样构建用户场景、怎样进入完整链路。等学生理解用户侧以后，再把视角抬高到商品侧，理解大模型对整个推荐基础设施的价值。")


def slide_04_divider(prs):
    """role=divider | form=section title | static: section break | takeaway='先理解传统推荐排序'"""
    _divider(prs, 4, 1, "推荐排序是怎么工作的", "先看清系统怎样从海量商品中，逐步留下首页的十个位置。", "25分钟", "list-ordered")


def slide_05_search_vs_rec(prs):
    """role=concept | form=split comparison | static: compare at once | takeaway='搜索接收明确需求，推荐必须先预测需求'"""
    s = _slide(prs, 5, "搜索接收明确需求，推荐必须先预测需求", "SEARCH vs RECOMMEND", treatment="rail")
    _card(s, 0.72, 1.55, 4.03, 2.58, "搜索", "用户输入搜索词\n系统判断商品与搜索词的相关性\n目标：找到用户明确要找的东西", accent=b.CYAN, icon="search")
    _card(s, 5.25, 1.55, 4.03, 2.58, "推荐", "用户通常没有输入需求\n系统综合行为、商品与上下文进行预测\n目标：判断此时最值得展示什么", accent=b.CORAL, icon="brain-circuit", focal=True)
    _takeaway(s, "推荐排序的第一道难题，不是计算分数，而是判断用户此刻可能需要什么。")
    dk.speaker_notes(s, "搜索的起点是用户已经表达的关键词。推荐没有这个起点，所以系统必须根据历史行为、商品信息和当前上下文进行预测。先让学生理解这个差异，后面才能理解为什么场景推断有价值。")


def slide_06_funnel_detail(prs):
    """role=mechanism | form=process funnel | build: stages reveal left-to-right | takeaway='全量排序被拆成四个不同复杂度的决策阶段'"""
    s = _slide(prs, 6, "为什么排序是一个步骤，而不是直接排全量商品？", "WHY A FUNNEL", treatment="ordinal")
    bld = Build(s)
    stages = [
        ("全量商品", "1,000,000", "只保存可售与基础信息", b.PANEL, b.CYAN),
        ("召回", "1,000", "速度优先，尽量别漏", b.PANEL, b.CYAN),
        ("粗排", "200", "轻量模型快速淘汰", b.PANEL, b.CYAN),
        ("精排", "50", "复杂模型逐件预测", b.PANEL, b.CYAN),
        ("重排", "10", "组合、规则与体验", b.CORAL, b.CORAL),
    ]
    rects = []
    xs = [0.62, 2.44, 4.26, 6.08, 7.90]
    for i, ((name, num, sub, fill, line), x) in enumerate(zip(stages, xs)):
        w = 1.48 if i < 4 else 1.20
        rects.append((x, 2.02, w, 1.42))
    for i, ((name, num, sub, fill, line), rect) in enumerate(zip(stages, rects)):
        with bld.step():
            if i > 0:
                b._orth(s, rects[i-1], rect, color=b.CORAL, width=1.8)
            _center_text(s, rect, f"{name}\n{num}", size=15, color=b.NAVY_TEXT if i == 4 else b.INK,
                         fill=fill, line=line)
            _body(s, rect[0], 3.62, rect[2], 0.54, sub, size=10.5, color=b.MUTED,
                  align=PP_ALIGN.CENTER)
    with bld.step():
        _takeaway(s, "分层不是为了把流程复杂化，而是在延迟、算力与准确率之间取得平衡。")
    bld.apply(effect="appear")
    dk.speaker_notes(s, "如果平台规模很小，当然可以直接对全部商品排序。但在百万商品和高并发场景下，复杂模型无法对全量商品实时计算。各阶段承担不同目标，因此排序只是完整推荐链路中的一个步骤。")


def slide_07_stage_roles(prs):
    """role=concept | form=4-stage responsibility map | build: four responsibilities reveal | takeaway='召回管覆盖，粗排管效率，精排管单品价值，重排管整张列表'"""
    s = _slide(prs, 7, "四个阶段解决四种不同问题", "STAGE RESPONSIBILITY", treatment="tab")
    bld = Build(s)
    data = [
        ("召回", "能不能进入候选池？", "覆盖优先", "database", b.CYAN),
        ("粗排", "哪些候选先淘汰？", "效率优先", "filter", b.CYAN),
        ("精排", "单件商品价值多大？", "准确优先", "chart-no-axes-combined", b.CORAL),
        ("重排", "整张列表是否合理？", "组合优先", "list-ordered", b.GREEN),
    ]
    xs = [0.68, 2.98, 5.28, 7.58]
    for i, ((name, q, goal, icon, acc), x) in enumerate(zip(data, xs)):
        with bld.step():
            _card(s, x, 1.65, 2.03, 2.55, name, f"{q}\n{goal}", accent=acc, icon=icon,
                  focal=(i == 2))
    bld.apply(effect="appear")
    _takeaway(s, "商品一旦没有被召回，后面的排序再准确也无法补救。")
    dk.speaker_notes(s, "用四个问题帮助学生区分各阶段。特别强调召回与排序的边界：排序只能调整已经进入候选池的商品，因此场景理解如果只在最后重排介入，会漏掉本来就没召回的商品。")


def slide_08_inputs(prs):
    """role=concept | form=3-input hub | build: three sources then score | takeaway='推荐分来自用户、商品与上下文的共同作用'"""
    s = _slide(prs, 8, "推荐分来自三类信号的共同作用", "MODEL INPUTS", treatment="rail")
    hub = (4.05, 2.15, 1.90, 1.05)
    sources = [
        ((0.72, 1.42, 2.35, 1.35), "用户信息", "浏览·点击·购买\n长期偏好与近期序列", "user-round-search", b.CORAL),
        ((0.72, 3.22, 2.35, 1.35), "商品信息", "类目·价格·质量\n库存、评价与关系", "shopping-bag", b.GREEN),
        ((6.93, 2.32, 2.35, 1.35), "上下文", "时间·地区·页面\n促销、库存与入口", "clock-3", b.CYAN),
    ]
    bld = Build(s)
    for rect, title, sub, icon, acc in sources:
        with bld.step():
            b._orth(s, rect, hub, color=acc, width=1.5)
            _card(s, *rect, title, sub, accent=acc, icon=icon)
    with bld.step():
        _center_text(s, hub, "基础推荐分", size=17, color=b.NAVY_TEXT, fill=b.CORAL, line=b.CORAL)
    bld.apply(effect="appear")
    _takeaway(s, "同一个用户，在不同时间、页面和商品状态下，推荐结果可以完全不同。")
    dk.speaker_notes(s, "不要把推荐简单理解成用户画像。用户、商品和上下文共同决定结果。即使用户长期喜欢咖啡，当前是否在促销页、商品是否有库存、最近是否出现新的任务，都可能改变排序。")


def slide_09_score_prediction(prs):
    """role=concept | form=weighted score + reality check | static: equation and warning | takeaway='推荐分是未来行为预测，不是用户真实想法'"""
    s = _slide(prs, 9, "推荐分是预测，不是用户真实想法", "SCORE ≠ ANSWER", treatment="ordinal")
    parts = [("点击概率", 30, b.CYAN), ("购买概率", 30, b.CORAL), ("兴趣匹配", 20, b.GREEN),
             ("商品质量", 10, b.AMBER), ("业务权重", 10, b.MUTED)]
    x = 0.72
    for name, pct, acc in parts:
        w = 7.85 * pct / 100
        dk.box(s, x, 1.78, w, 0.70, fill=acc, line=acc)
        _body(s, x + 0.03, 1.83, w - 0.06, 0.24, name, size=8.5,
              color=b.NAVY_TEXT, bold=True, align=PP_ALIGN.CENTER)
        _body(s, x + 0.03, 2.10, w - 0.06, 0.24, f"{pct}%", size=10.5,
              color=b.NAVY_TEXT, bold=True, align=PP_ALIGN.CENTER)
        x += w
    _center_text(s, (1.15, 3.05, 3.20, 0.86), "模型看到的\n是历史信号", size=16, fill=b.PANEL, line=b.LINE)
    _center_text(s, (5.65, 3.05, 3.20, 0.86), "用户真实需要的\n要由后续行为验证", size=16,
                 color=b.NAVY_TEXT, fill=b.CORAL, line=b.CORAL)
    b._orth(s, (4.35, 3.05, 0.01, 0.86), (5.65, 3.05, 0.01, 0.86), color=b.CORAL, width=2.0)
    _takeaway(s, "分数越高，只表示模型根据现有信号更看好，并不意味着用户一定想要。")
    dk.speaker_notes(s, "本页公式只是教学示意。真实系统的目标和特征会更复杂。关键是建立一个边界：推荐分是系统对未来点击或购买的预测，它不是对用户思想的直接读取。")


def slide_10_divider(prs):
    """role=divider | form=section title | static: section break | takeaway='从错误与遗漏反推排序问题'"""
    _divider(prs, 10, 2, "推荐结果为什么相关却不够准", "先看系统实际给了什么，再从错误与遗漏反推共同原因。", "30分钟", "filter")


def slide_11_user_timeline(prs):
    """role=case | form=two-horizon timeline | static: timeline scan | takeaway='长期偏好与短期任务同时存在，而且可能相互冲突'"""
    s = _slide(prs, 11, "U032的长期偏好与近期任务正在发生冲突", "CASE · USER U032", treatment="rail")
    dk.box(s, 0.68, 1.48, 2.05, 3.05, fill=b.PANEL, line=b.LINE)
    _label(s, 0.88, 1.70, 1.30, "过去90天", color=b.CYAN_2)
    _body(s, 0.88, 2.10, 1.62, 1.65, "多次浏览键盘、鼠标、显示器\n\n购买机械键盘与显示器支架\n\n经常点击数码产品", size=12, color=b.INK)
    events = [("7天前", "搜索日本自由行"), ("6天前", "浏览行李箱与步行鞋"),
              ("4天前", "购买24英寸行李箱"), ("2天前", "浏览颈枕与行李秤"), ("今天", "打开首页推荐")]
    _label(s, 3.20, 1.55, 2.0, "最近7天", color=b.CORAL)
    ys = [1.92, 2.44, 2.96, 3.48, 4.00]
    for i, ((when, what), y) in enumerate(zip(events, ys)):
        dk.box(s, 3.20, y, 5.85, 0.45, fill=b.CORAL if i == 4 else b.PANEL,
               line=b.CORAL if i == 4 else b.LINE, line_w=0.65)
        _body(s, 3.35, y, 0.92, 0.45, when, size=10.5,
              color=b.NAVY_TEXT if i == 4 else b.CYAN_2, bold=True)
        _body(s, 4.35, y, 4.42, 0.45, what, size=11.5,
              color=b.NAVY_TEXT if i == 4 else b.INK, bold=(i == 4))
    _takeaway(s, "问题不是长期信号没有用，而是系统必须判断：此刻应该由哪一种需求主导。")
    dk.speaker_notes(s, "先让学生自己判断，不要立即告诉他们用户在准备家庭旅行。过去90天的数码偏好仍然真实，但最近7天出现了新的任务信号，两类信号会同时参与排序。")


def slide_12_traditional_top8(prs):
    """role=case | form=ranked table | static: scan ranking | takeaway='传统排序给出了相关商品，却让长期偏好压过近期任务'"""
    s = _slide(prs, 12, "传统排序前八名：看起来相关，但方向已经偏了", "BASELINE RANKING", treatment="tab")
    rows = [
        (1, "机械键盘键帽", 91, "长期数码偏好"), (2, "游戏鼠标", 89, "高频点击类目"),
        (3, "显示器支架", 86, "历史购买相似"), (4, "USB扩展坞", 83, "数码共同购买"),
        (5, "24英寸行李箱", 82, "刚购买过"), (6, "旅行颈枕", 76, "近期浏览"),
        (7, "便携行李秤", 72, "近期商品浏览"), (8, "舒适步行鞋", 69, "弱跨类目关联"),
    ]
    # A true data table: one shared header and separator rules, rather than eight
    # independent cards. This keeps the ranking scannable and gives every label a
    # measured row pitch with generous vertical air.
    dk.box(s, 0.72, 1.24, 8.56, 0.24, fill=b.PANEL_2, line=b.LINE, line_w=0.5)
    _label(s, 0.84, 1.24, 0.45, "名次")
    _label(s, 1.30, 1.24, 2.75, "商品")
    _label(s, 4.25, 1.24, 2.00, "传统得分")
    _label(s, 6.65, 1.24, 2.20, "主要依据")
    ys = [1.50, 1.90, 2.30, 2.70, 3.10, 3.50, 3.90, 4.30]
    for (rank, item, score, reason), y in zip(rows, ys):
        dk.box(s, 0.72, y + 0.38, 8.56, 0.008, fill=b.LINE, line=b.LINE, line_w=0.1)
        dk.box(s, 0.74, y + 0.08, 0.035, 0.20,
               fill=b.CORAL if rank <= 4 else b.CYAN,
               line=b.CORAL if rank <= 4 else b.CYAN, line_w=0.1)
        _body(s, 0.84, y + 0.08, 0.38, 0.20, f"{rank}", size=11, color=b.CYAN_2, bold=True, align=PP_ALIGN.CENTER)
        _body(s, 1.30, y + 0.08, 2.75, 0.20, item, size=11.5, bold=(rank <= 4))
        dk.meter_bar(s, 4.25, y + 0.145, 2.00, score / 100, value=str(score), label=None,
                     accent=b.CORAL if rank <= 4 else b.CYAN, track=b.LINE, ink=b.INK,
                     h=0.11, value_size=8.5, value_w=0.42)
        _body(s, 6.65, y + 0.08, 2.20, 0.20, reason, size=10, color=b.MUTED)
    dk.speaker_notes(s, "这份结果并不是完全错误。数码商品与用户长期偏好高度相关，旅行商品也出现了。但首页头部仍被长期偏好占据，而且已经购买的行李箱再次出现。让学生先找出不合理之处。")


def slide_13_omissions(prs):
    """role=case | form=missing-items spotlight | build: omissions reveal | takeaway='真正的损失往往不是推荐错了，而是关键商品根本没有进入候选集'"""
    s = _slide(prs, 13, "明显遗漏：真正需要的商品甚至没进入Top 8", "WHAT IS MISSING", treatment="ordinal")
    bld = Build(s)
    miss = [("老人友好型步行鞋", "与“带父母出行”高度相关，但跨类目关系弱"),
            ("便携药盒", "旅行准备中的潜在必需品，历史行为没有直接点击"),
            ("日本插头转换器", "目的地与用途相关，传统相似度难以建立")]
    ys = [1.36, 2.43, 3.50]
    for i, ((name, why), y) in enumerate(zip(miss, ys)):
        with bld.step():
            _card(s, 0.82, y, 8.36, 1.00, name, why, accent=b.CORAL,
                  icon="shopping-bag", focal=(i == 2))
    with bld.step():
        _takeaway(s, "推荐错误会被用户看到；召回遗漏则连被比较的机会都没有。")
    bld.apply(effect="appear")
    dk.speaker_notes(s, "让学生区分两种失败：排序靠后和完全未召回。插头转换器与用户过去购买的商品并不相似，但与日本旅行这个场景高度相关，这正是后面场景语义召回要解决的问题。")


def slide_14_four_problems(prs):
    """role=synthesis | form=4-problem matrix | build: four problems reveal | takeaway='传统排序常见四类可感知错误'"""
    s = _slide(prs, 14, "传统排序常见四类可感知错误", "FOUR FAILURE MODES", treatment="rail")
    bld = Build(s)
    data = [
        ("长期偏好压过短期任务", "还在推键盘，旅行商品排不上来", "clock-3", b.CORAL),
        ("已购买商品继续出现", "购买被当成强兴趣，而不是任务完成", "shopping-bag", b.CORAL),
        ("跨类目关联被遗漏", "行李箱无法自然联想到转换插头", "route", b.CYAN),
        ("少行为用户判断不足", "没有历史序列时，只能靠热门与粗标签", "user-round-search", b.AMBER),
    ]
    positions = [(0.72, 1.52), (5.14, 1.52), (0.72, 3.00), (5.14, 3.00)]
    for i, ((title, sub, icon, acc), (x, y)) in enumerate(zip(data, positions)):
        with bld.step():
            _card(s, x, y, 4.05, 1.20, title, sub, accent=acc, icon=icon, focal=(i == 1))
    with bld.step():
        _takeaway(s, "这些问题表面不同，本质都与系统无法组织‘用户正在做什么’有关。")
    bld.apply(effect="appear")
    dk.speaker_notes(s, "四类问题就是后面引入大模型的C端价值清单。强调大模型不是简单把某个分数加高，而是帮助系统判断短期任务、任务完成状态、跨类目关联以及少行为下的场景。")


def slide_15_long_short(prs):
    """role=concept | form=signal competition | static: compare horizons | takeaway='长期偏好回答喜欢什么，短期行为回答现在在做什么'"""
    s = _slide(prs, 15, "长期偏好说“喜欢什么”，短期行为说“正在做什么”", "TWO TIME HORIZONS", treatment="tab")
    _card(s, 0.72, 1.58, 3.85, 2.55, "长期偏好", "稳定、重复、数据量大\n适合描述品类、品牌、价格带\n例：持续关注电脑外设", accent=b.CYAN, icon="database")
    _card(s, 5.43, 1.58, 3.85, 2.55, "短期任务", "信号少、变化快、上下文强\n适合描述一次性目标与阶段\n例：正在为父母准备日本旅行", accent=b.CORAL, icon="clock-3", focal=True)
    _center_text(s, (4.65, 2.26, 0.70, 0.80), "VS", size=16, color=b.CORAL, fill=b.PANEL_2, line=b.LINE)
    _takeaway(s, "推荐系统不是二选一，而是要根据证据判断当前由谁主导。")
    dk.speaker_notes(s, "长期与短期信号都是真实的。问题不是删掉长期画像，而是判断当前场景下哪一种信号应该拥有更高权重。大模型的价值在于组织和解释近期行为，而不是永久改写用户画像。")


def slide_16_purchase_meanings(prs):
    """role=concept | form=branching semantics | build: four meanings reveal | takeaway='一次购买可能代表兴趣、补充、替换或任务完成'"""
    s = _slide(prs, 16, "同一个“已购买”，可能对应四种完全不同的含义", "PURCHASE SEMANTICS", treatment="ordinal")
    source = (0.75, 2.15, 1.65, 1.02)
    meanings = [
        ((3.55, 1.35, 5.65, 0.65), "持续兴趣｜买咖啡豆后仍可能继续买"),
        ((3.55, 2.25, 5.65, 0.65), "配套补充｜买相机后需要存储卡"),
        ((3.55, 3.15, 5.65, 0.65), "替换升级｜旧设备换新后可看配件"),
        ((3.55, 4.05, 5.65, 0.65), "任务完成｜行李箱买完后不应重复推"),
    ]
    bld = Build(s)
    for i, (rect, text) in enumerate(meanings):
        with bld.step():
            b._orth(s, source, rect, color=b.CORAL if i == 3 else b.CYAN, width=1.4, via_x=3.05)
            _center_text(s, rect, text, size=12, color=b.NAVY_TEXT if i == 3 else b.INK,
                         fill=b.CORAL if i == 3 else b.PANEL,
                         line=b.CORAL if i == 3 else b.CYAN)
    bld.apply(effect="appear")
    _center_text(s, source, "购买行为", size=17, color=b.NAVY_TEXT, fill=b.CORAL, line=b.CORAL)
    dk.speaker_notes(s, "传统模型并非永远无法学习这些差异，但通常需要大量规则、特征和样本。大模型可以结合前后行为，把一次购买放回任务故事中判断：它究竟是持续偏好，还是意味着某个子任务已经完成。")


def slide_17_cross_category(prs):
    """role=concept | form=semantic bridge | build: bridge assembles | takeaway='跨类目商品可以因为同一场景而相关'"""
    s = _slide(prs, 17, "不同类目的商品，可以因为同一个场景而高度相关", "CROSS-CATEGORY", treatment="rail")
    left = [(0.75, 1.65, 1.62, 0.65), (0.75, 2.55, 1.62, 0.65), (0.75, 3.45, 1.62, 0.65)]
    center = (4.00, 2.18, 2.02, 1.25)
    right = [(7.55, 1.65, 1.62, 0.65), (7.55, 2.55, 1.62, 0.65), (7.55, 3.45, 1.62, 0.65)]
    bld = Build(s)
    names_l = ["行李箱", "步行鞋", "旅行颈枕"]
    names_r = ["转换插头", "便携药盒", "行李秤"]
    for i, rect in enumerate(left):
        with bld.step():
            b._orth(s, rect, center, color=b.CYAN, width=1.2)
            _center_text(s, rect, names_l[i], size=12, fill=b.PANEL, line=b.CYAN)
    with bld.step():
        _center_text(s, center, "带父母去日本\n自由行准备", size=17, color=b.NAVY_TEXT,
                     fill=b.CORAL, line=b.CORAL)
    for i, rect in enumerate(right):
        with bld.step():
            b._orth(s, center, rect, color=b.GREEN, width=1.2)
            _center_text(s, rect, names_r[i], size=12, fill=b.PANEL, line=b.GREEN)
    bld.apply(effect="appear")
    dk.speaker_notes(s, "传统相似度更容易学习同类商品或共同购买关系。场景把不同类目的商品放进同一任务中：它们在商品分类上不相似，但对完成日本旅行准备这件事具有共同价值。")


def slide_18_root_cause(prs):
    """role=synthesis | form=facts-to-story gap | static: causal bridge | takeaway='传统系统擅长记录事实，却不擅长把事实组织成场景故事'"""
    s = _slide(prs, 18, "共同原因：系统看见了行为事实，却没有形成用户故事", "ROOT CAUSE", treatment="tab")
    facts = (0.72, 1.55, 3.30, 2.70)
    story = (5.98, 1.55, 3.30, 2.70)
    _card(s, *facts, "系统已有的事实", "搜索日本旅行\n浏览行李箱与步行鞋\n购买24英寸行李箱\n浏览颈枕和行李秤", accent=b.CYAN, icon="database")
    _card(s, *story, "系统缺少的判断", "用户正在准备一次家庭旅行\n行李箱任务已经完成\n还需要舒适、安全与目的地配套", accent=b.CORAL,
          icon="brain-circuit", focal=True)
    b._orth(s, facts, story, color=b.CORAL, width=2.2, label="组织与推断")
    _takeaway(s, "大模型的核心价值不是知道更多点击，而是把零散事实组织成可计算的场景。")
    dk.speaker_notes(s, "这是第二节的结论，也是第三节的入口。传统推荐模型可以学习复杂模式，但通常以特征和统计相关性存在；它不天然输出一个可解释、可复用、可更新的用户场景结构。")


def slide_19_divider(prs):
    """role=divider | form=section title | static: section break | takeaway='从事实到场景卡'"""
    _divider(prs, 19, 3, "让大模型把零散行为组织成用户场景", "大模型不直接给最终推荐，而是先生成可验证、可更新的中间语义。", "35分钟", "brain-circuit")


def slide_20_facts_inference(prs):
    """role=concept | form=fact/inference split | build: facts then inference | takeaway='场景卡必须区分观察事实与模型推断'"""
    s = _slide(prs, 20, "场景理解的第一条规则：事实和推断必须分开", "FACTS vs INFERENCE", treatment="rail")
    bld = Build(s)
    with bld.step():
        _card(s, 0.72, 1.55, 4.05, 2.72, "行为事实", "✓ 搜索日本自由行\n✓ 浏览24英寸行李箱\n✓ 购买24英寸行李箱\n✓ 浏览旅行颈枕", accent=b.CYAN, icon="database")
    with bld.step():
        _card(s, 5.23, 1.55, 4.05, 2.72, "场景推断", "可能在准备一次日本家庭旅行\n行李箱购买任务可能已经完成\n后续需求可能转向舒适与配套", accent=b.CORAL, icon="brain-circuit", focal=True)
    with bld.step():
        _takeaway(s, "事实可直接引用；推断必须带证据、置信度与可撤销机制。")
    bld.apply(effect="appear")
    dk.speaker_notes(s, "不要让大模型把推断写成事实。场景卡的可信度来自可追溯：每一个结论都能回到具体行为证据，并明确这只是当前假设。")


def slide_21_scene_card(prs):
    """role=artifact | form=structured scene card | static: inspect schema | takeaway='结构化场景卡把自然语言推断变成推荐系统可消费的特征'"""
    s = _slide(prs, 21, "结构化场景卡：把自然语言推断变成推荐特征", "USER SCENE CARD", treatment="ordinal")
    dk.box(s, 0.85, 1.42, 8.30, 3.42, fill=b.PANEL, line=b.CORAL, line_w=1.1)
    _label(s, 1.10, 1.70, 2.40, "USER_SCENE_CARD / U032", color=b.CORAL)
    fields = [
        ("scene", "带父母去日本自由行准备", b.CORAL),
        ("stage", "出发前采购与补充", b.CYAN),
        ("completed", "24英寸行李箱", b.GREEN),
        ("needs", "舒适步行｜用药收纳｜目的地电源适配", b.CYAN_2),
        ("evidence", "搜索 + 浏览 + 购买 + 后续浏览", b.MUTED),
        ("confidence", "0.82 / 中高", b.AMBER),
        ("expires", "7天无新证据则衰减", b.MUTED),
    ]
    ys = [2.08, 2.44, 2.80, 3.16, 3.52, 3.88, 4.24]
    for (key, value, acc), yy in zip(fields, ys):
        _body(s, 1.10, yy, 1.20, 0.28, key, size=10.5, color=acc, bold=True)
        _body(s, 2.45, yy, 5.90, 0.28, value, size=11.5, color=b.INK)
    dk.speaker_notes(s, "场景卡不是一段营销文案，而是推荐系统可消费的中间结构。字段包括场景、阶段、已完成任务、潜在需求、证据、置信度和过期机制。生产系统可以根据业务再裁剪字段。")


def slide_22_interaction_chain(prs):
    """role=mechanism | form=system interaction sequence | build: request-response sequence | takeaway='推荐系统通过事件触发、数据组装、模型推断、校验和写回获得场景卡'"""
    s = _slide(prs, 22, "推荐系统与大模型之间，要有明确的请求—响应链路", "SYSTEM INTERACTION", treatment="tab")
    actors = ["行为事件", "特征服务", "大模型服务", "规则校验", "场景卡存储"]
    xs = [0.72, 2.48, 4.24, 6.00, 7.76]
    for x, name in zip(xs, actors):
        _center_text(s, (x, 1.42, 1.45, 0.52), name, size=11.5, fill=b.PANEL, line=b.LINE)
        dk.connector(s, (x + 0.72, 2.02), (x + 0.72, 4.55), color=b.LINE, width=0.7,
                     style="dashed", arrow=False)
    bld = Build(s)
    steps = [
        (0, 1, 2.26, "触发更新"), (1, 2, 2.72, "组装近期行为 + 已有画像"),
        (2, 3, 3.18, "返回结构化场景假设"), (3, 4, 3.64, "校验证据、字段和风险"),
        (4, 1, 4.10, "写回场景卡版本与置信度"),
    ]
    for a, c, yy, label in steps:
        with bld.step():
            dk.connector(s, (xs[a] + 0.72, yy), (xs[c] + 0.72, yy), color=b.CORAL if a == 2 else b.CYAN,
                         width=1.5, label=label, label_c=b.INK, arrow=True)
    bld.apply(effect="appear")
    dk.speaker_notes(s, "明确交互行为：当搜索、浏览、购买等事件达到触发条件，特征服务组装输入并调用大模型；大模型返回结构化结果；规则层校验证据、字段和风险；最后场景卡带版本号和置信度写回存储。")


def slide_23_evidence_confidence(prs):
    """role=governance | form=3-gate pipeline | build: evidence, confidence, update | takeaway='场景卡只有通过证据、置信度和更新机制才可进入推荐系统'"""
    s = _slide(prs, 23, "场景卡进入推荐前，必须通过三道质量门", "QUALITY GATES", treatment="rail")
    rects = [(0.80, 1.75, 2.35, 2.20), (3.82, 1.75, 2.35, 2.20), (6.84, 1.75, 2.35, 2.20)]
    data = [
        ("1 证据", "每个推断引用具体行为\n禁止无证据扩写", "shield-check", b.CYAN),
        ("2 置信度", "高置信度影响召回与排序\n低置信度只做轻量探索", "chart-no-axes-combined", b.AMBER),
        ("3 更新", "新行为触发刷新\n过期场景自动衰减", "clock-3", b.CORAL),
    ]
    bld = Build(s)
    for i, (title, sub, icon, acc) in enumerate(data):
        with bld.step():
            if i > 0:
                b._orth(s, rects[i-1], rects[i], color=acc, width=1.8)
            _card(s, *rects[i], title, sub, accent=acc, icon=icon, focal=(i == 1))
    with bld.step():
        _takeaway(s, "不是让大模型永远正确，而是让不确定性可以被系统识别和控制。")
    bld.apply(effect="appear")
    dk.speaker_notes(s, "生产系统不能把大模型输出直接当成事实。质量门的目标是限制影响范围：无证据不使用，低置信度弱使用，新证据出现后及时更新或撤销。")


def slide_24_scene_exercise(prs):
    """role=exercise | form=structured worksheet | static: classroom exercise | takeaway='先引用事实，再写一个最小场景假设'"""
    s = _slide(prs, 24, "课堂练习：用四分钟生成一张最小场景卡", "EXERCISE", treatment="ordinal")
    steps = [("1", "圈出事实", "只选择可观察的搜索、浏览、购买"),
             ("2", "提出假设", "用一句话描述用户正在做什么"),
             ("3", "标记完成", "判断购买是否意味着子任务完成"),
             ("4", "给出置信度", "说明为什么是高、中或低")]
    ys = [1.47, 2.28, 3.09, 3.90]
    for (no, title, sub), y in zip(steps, ys):
        _center_text(s, (0.82, y, 0.46, 0.46), no, size=11, color=b.NAVY_TEXT,
                     fill=b.CORAL, line=b.CORAL)
        _body(s, 1.48, y - 0.02, 1.25, 0.25, title, size=11.5, bold=True)
        _body(s, 1.48, y + 0.27, 3.15, 0.24, sub, size=9.5, color=b.MUTED)
    dk.box(s, 5.25, 1.45, 3.95, 3.30, fill=b.PANEL, line=b.LINE)
    _label(s, 5.52, 1.70, 2.10, "MINIMUM OUTPUT", color=b.CYAN_2)
    _body(s, 5.52, 2.10, 3.40, 2.15,
          "场景：________________\n\n证据：________________\n\n已完成：______________\n\n潜在需求：____________\n\n置信度：______________",
          size=12, color=b.INK)
    dk.speaker_notes(s, "练习重点不是写得丰富，而是遵守事实与推断分离。让学生用U032的行为生成最小场景卡，然后追问每个字段的证据来自哪里。")


def slide_25_divider(prs):
    """role=divider | form=section title | static: section break | takeaway='场景卡必须进入完整链路'"""
    _divider(prs, 25, 4, "用户场景如何贯穿召回、精排和重排", "场景理解不是最后一步的补丁，而是贯穿候选生成到最终列表的语义信号。", "35分钟", "route")


def slide_26_three_interventions(prs):
    """role=method | form=3-intervention ladder | build: interventions reveal | takeaway='场景语义分别解决覆盖、位置和列表合理性'"""
    s = _slide(prs, 26, "场景卡有三种不同介入方式", "THREE INTERVENTIONS", treatment="rail")
    rects = [(0.75, 1.72, 2.55, 2.40), (3.73, 1.72, 2.55, 2.40), (6.71, 1.72, 2.55, 2.40)]
    data = [
        ("场景召回", "扩充候选", "解决：商品没进候选池", "database", b.CYAN),
        ("场景精排", "调整单品位置", "解决：相关商品排不上来", "chart-no-axes-combined", b.CORAL),
        ("语义重排", "检查整张列表", "解决：重复、已购与无关项", "list-ordered", b.GREEN),
    ]
    bld = Build(s)
    for i, (title, hero, sub, icon, acc) in enumerate(data):
        with bld.step():
            _card(s, *rects[i], title, f"{hero}\n{sub}", accent=acc, icon=icon, focal=(i == 1))
    with bld.step():
        _takeaway(s, "把大模型只放在最后重排，会错过最重要的召回覆盖问题。")
    bld.apply(effect="appear")
    dk.speaker_notes(s, "三种介入解决的是不同问题。召回负责把可能相关的跨类目商品带进来；精排负责提高与当前场景匹配商品的位置；语义重排负责检查最终列表是否重复、是否出现已完成任务商品。")


def slide_28_semantic_recall(prs):
    """role=method | form=multi-route recall | build: recall routes reveal | takeaway='场景语义召回补充传统相似召回遗漏的跨类目商品'"""
    s = _slide(prs, 28, "场景语义召回：先把传统链路找不到的商品带进来", "SEMANTIC RECALL", treatment="tab")
    scene = (0.72, 2.05, 2.20, 1.20)
    _center_text(s, scene, "用户场景卡\n日本家庭旅行准备", size=16, color=b.NAVY_TEXT, fill=b.CORAL, line=b.CORAL)
    routes = [
        ((4.05, 1.16, 2.20, 1.00), "向量语义检索", "场景与商品语义"),
        ((4.05, 2.35, 2.20, 1.00), "场景标签倒排", "目的地·人群·任务"),
        ((4.05, 3.54, 2.20, 1.00), "规则补充", "安全与强必需品"),
    ]
    result = (7.26, 2.05, 2.02, 1.20)
    bld = Build(s)
    for i, (rect, title, sub) in enumerate(routes):
        with bld.step():
            b._orth(s, scene, rect, color=b.CYAN, width=1.4)
            b._orth(s, rect, result, color=b.GREEN, width=1.4)
            _card(s, *rect, title, sub, accent=b.CYAN)
    with bld.step():
        _center_text(s, result, "新增候选\n转换插头·药盒\n老人友好鞋", size=14, fill=b.PANEL, line=b.GREEN)
    bld.apply(effect="appear")
    _takeaway(s, "场景召回不是替换协同过滤，而是补充它不擅长表达的语义关系。")
    dk.speaker_notes(s, "传统召回继续存在。场景语义召回只是新增一路候选来源，通过语义向量、标签倒排和必要规则，把跨类目但场景相关的商品带进候选池。")


def slide_29_confidence_gate(prs):
    """role=governance | form=confidence routing | static: policy matrix | takeaway='置信度决定场景信号影响推荐链路的强弱'"""
    s = _slide(prs, 29, "置信度决定场景信号能走多远、影响多大", "CONFIDENCE POLICY", treatment="ordinal")
    data = [
        ("高置信度", "≥0.80", "进入语义召回\n加入精排强特征\n允许Top N语义重排", b.GREEN),
        ("中置信度", "0.50–0.79", "小比例探索召回\n精排弱特征\n不强制改写列表", b.AMBER),
        ("低置信度", "<0.50", "仅记录与观察\n等待更多行为证据\n不直接影响排序", b.MUTED),
    ]
    xs = [0.72, 3.70, 6.68]
    for i, ((title, rng, rules, acc), x) in enumerate(zip(data, xs)):
        dk.box(s, x, 1.55, 2.58, 2.78, fill=b.PANEL, line=acc, line_w=0.9)
        _body(s, x + 0.18, 1.78, 2.22, 0.34, title, size=14, color=acc, bold=True)
        _body(s, x + 0.18, 2.22, 2.22, 0.48, rng, size=20, color=b.INK, bold=True)
        _body(s, x + 0.18, 2.88, 2.22, 1.00, rules, size=11.5, color=b.MUTED)
    _takeaway(s, "把不确定性显式化，比要求大模型每次都给出确定答案更重要。")
    dk.speaker_notes(s, "阈值只是教学示意。生产中可通过离线标注和在线实验校准。核心原则是：大模型越不确定，它对召回和排序的影响就越弱。")


def slide_30_coarse(prs):
    """role=method | form=coarse-rank feature gate | static: fast feature view | takeaway='粗排只使用轻量、稳定的场景特征'"""
    s = _slide(prs, 30, "粗排只加入轻量、稳定的场景特征", "COARSE RANK", treatment="rail")
    _card(s, 0.72, 1.58, 3.28, 2.78, "输入特征", "场景标签是否匹配\n任务阶段是否匹配\n是否已完成同类购买\n场景置信度分桶", accent=b.CYAN, icon="filter")
    _center_text(s, (4.38, 2.32, 1.18, 1.00), "快速\n过滤", size=17, color=b.NAVY_TEXT, fill=b.CORAL, line=b.CORAL)
    _card(s, 5.92, 1.58, 3.36, 2.78, "输出", "保留更可能与当前任务相关的候选\n淘汰明显无关、重复购买风险高的商品", accent=b.GREEN, icon="list-ordered")
    b._orth(s, (4.00, 1.58, 0.01, 2.78), (4.38, 2.32, 1.18, 1.00), color=b.CYAN, width=1.7)
    b._orth(s, (5.56, 2.32, 0.01, 1.00), (5.92, 1.58, 0.01, 2.78), color=b.GREEN, width=1.7)
    dk.speaker_notes(s, "粗排的目标仍然是效率，因此不要在这一层直接调用大模型。场景卡已经离线或异步生成，在线粗排只读取少量结构化特征。")


def slide_31_fine(prs):
    """role=method | form=feature fusion score | static: weighted feature fusion | takeaway='精排把场景匹配变成新的预测特征，而不是替换原模型'"""
    s = _slide(prs, 31, "精排阶段：把场景匹配加入原有预测模型", "FINE RANK", treatment="tab")
    features = [("原有推荐分", 0.62, b.CYAN), ("场景匹配", 0.18, b.CORAL),
                ("任务完成惩罚", 0.10, b.AMBER), ("业务与质量", 0.10, b.GREEN)]
    ys = [1.55, 2.23, 2.91, 3.59]
    for (name, val, acc), y in zip(features, ys):
        _body(s, 0.82, y, 1.78, 0.34, name, size=11.5, color=b.INK, bold=True)
        dk.meter_bar(s, 2.62, y + 0.11, 4.55, val, value=f"{int(val*100)}%", label=None,
                     accent=acc, track=b.LINE, ink=b.INK, h=0.15, value_size=9, value_w=0.52)
    _card(s, 7.72, 1.55, 1.56, 2.50, "新分数", "相关性 + 场景匹配 − 重复风险", accent=b.CORAL, focal=True)
    _takeaway(s, "大模型提供语义特征，最终分数仍由可监控、可实验的排序模型计算。")
    dk.speaker_notes(s, "精排不是把整个候选列表交给大模型。更稳妥的做法是将场景匹配、任务完成和置信度等特征加入现有模型，让原有预测体系继续承担在线打分。")


def slide_32_top20(prs):
    """role=method | form=Top20 semantic audit | build: checks reveal | takeaway='大模型只审查少量Top N候选，输出特征与理由，不直接任意改序'"""
    s = _slide(prs, 32, "前20名候选：让大模型做小范围审查", "TOP N SEMANTIC AUDIT", treatment="ordinal")
    left = (0.72, 1.65, 2.15, 2.60)
    right = (7.12, 1.65, 2.15, 2.60)
    _card(s, *left, "精排Top 20", "每件商品带基础分、商品语义与库存状态", accent=b.CYAN, icon="list-ordered")
    _card(s, *right, "结构化输出", "场景匹配分\n已购重复风险\n需求阶段匹配\n简短依据", accent=b.GREEN, icon="shield-check")
    checks = [((3.50, 1.45, 2.05, 0.66), "是否服务当前场景"),
              ((3.50, 2.35, 2.05, 0.66), "是否属于已完成任务"),
              ((3.50, 3.25, 2.05, 0.66), "列表是否重复或偏科")]
    bld = Build(s)
    for i, (rect, label) in enumerate(checks):
        with bld.step():
            if i == 0:
                b._orth(s, left, rect, color=b.CORAL, width=1.5)
            b._orth(s, rect, right, color=b.GREEN, width=1.5)
            _center_text(s, rect, label, size=11.5, fill=b.PANEL, line=b.CORAL if i < 2 else b.CYAN)
    bld.apply(effect="appear")
    dk.speaker_notes(s, "只把精排后的少量候选交给大模型，既控制成本，也降低错误影响。大模型输出结构化特征与依据，最终是否调整顺序仍由规则和融合程序决定。")


def slide_33_score_rules(prs):
    """role=method | form=score/rules separation | static: two-layer decision | takeaway='语义分负责相关性，业务重排负责可售性、多样性与风险'"""
    s = _slide(prs, 33, "最终排序必须把“语义判断”和“业务规则”分开", "FINAL FUSION", treatment="rail")
    _card(s, 0.72, 1.58, 3.90, 2.78, "语义与预测层", "基础推荐分\n场景匹配分\n任务完成惩罚\n商品语义匹配\n场景置信度", accent=b.CORAL, icon="brain-circuit", focal=True)
    _card(s, 5.38, 1.58, 3.90, 2.78, "业务重排层", "库存与配送\n价格与活动\n类目多样性\n重复曝光控制\n合规与风险过滤", accent=b.GREEN, icon="shield-check")
    b._orth(s, (4.62, 1.58, 0.01, 2.78), (5.38, 1.58, 0.01, 2.78), color=b.CYAN, width=2.0,
            label="候选分 + 语义特征")
    _takeaway(s, "大模型增强相关性，但不能绕过库存、合规与业务约束。")
    dk.speaker_notes(s, "这是一条重要的系统边界。大模型负责补充语义理解，不负责决定所有业务结果。可售性、合规、多样性和运营规则仍由确定性系统控制。")


def slide_34_before_after(prs):
    """role=result | form=before/after ranking | build: baseline then enhanced | takeaway='增强后的差异既包括减少错误，也包括补回遗漏'"""
    s = _slide(prs, 34, "传统链路与场景增强链路，差异体现在头部商品", "BEFORE → AFTER", treatment="tab")
    bld = Build(s)
    with bld.step():
        _card(s, 0.72, 1.50, 4.00, 3.10, "传统Top 5", "1 机械键盘键帽\n2 游戏鼠标\n3 显示器支架\n4 USB扩展坞\n5 24英寸行李箱", accent=b.CYAN, icon="list-ordered")
    with bld.step():
        _card(s, 5.28, 1.50, 4.00, 3.10, "场景增强Top 5", "1 舒适步行鞋\n2 日本插头转换器\n3 便携药盒\n4 旅行颈枕\n5 便携行李秤", accent=b.CORAL, icon="route", focal=True)
    with bld.step():
        dk.text(s, 4.64, 2.64, 0.72, 0.50,
                [[("→", 28, b.CORAL, True, False, "Arial")]],
                align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, space_after=0)
    bld.apply(effect="appear")
    dk.speaker_notes(s, "可感知差异不只是把旅行商品向前排，还包括两类改变：删除已经购买或与当前任务无关的商品，以及补回传统召回遗漏的跨类目必需品。这里仍是教学模拟结果。")


def slide_35_divider(prs):
    """role=divider | form=section title | static: section break | takeaway='效果要用分层指标证明'"""
    _divider(prs, 35, 5, "怎样证明场景增强真的让推荐更准", "从场景卡可信度、候选覆盖、最终排序到线上A/B测试，逐层验证。", "30分钟", "flask-conical")


def slide_36_time_split(prs):
    """role=method | form=time-split dataset | static: temporal split | takeaway='评估必须用未来行为验证过去场景，避免数据泄漏'"""
    s = _slide(prs, 36, "离线评估：用过去生成场景，用未来验证结果", "TIME SPLIT", treatment="rail")
    dk.connector(s, (1.20, 2.30), (8.80, 2.30), color=b.LINE, width=1.1, arrow=True)
    timeline = [(1.20, "T−30～T−8", "历史画像"), (3.72, "T−7～T−1", "场景输入"),
                (6.18, "T", "生成候选与排序"), (8.62, "T+1～T+7", "真实点击/购买验证")]
    for x, when, what in timeline:
        dk.box(s, x - 0.08, 2.22, 0.16, 0.16, fill=b.CORAL if when == "T" else b.CYAN,
               line=b.CORAL if when == "T" else b.CYAN)
        _body(s, x - 0.70, 2.54, 1.40, 0.26, when, size=10.5,
              color=b.CORAL if when == "T" else b.CYAN_2, bold=True, align=PP_ALIGN.CENTER)
        _body(s, x - 0.90, 2.90, 1.80, 0.30, what, size=10.5, color=b.INK,
              bold=(when == "T"), align=PP_ALIGN.CENTER)
    _card(s, 0.82, 3.45, 2.55, 1.05, "禁止", "把验证期行为提前放入场景卡", accent=b.RED)
    _card(s, 3.72, 3.45, 2.55, 1.05, "要求", "同一用户按时间顺序切分", accent=b.CYAN)
    _card(s, 6.62, 3.45, 2.55, 1.05, "目标", "看推荐是否命中后续真实需求", accent=b.GREEN)
    dk.speaker_notes(s, "如果把未来点击或购买提前提供给模型，结果会虚高。离线评估必须按时间切分，让场景卡只使用过去证据，再用未来行为验证推荐结果。")


def slide_37_scene_eval(prs):
    """role=evidence | form=scene-card scorecard | static: metric dashboard | takeaway='先证明场景卡可信，再讨论推荐是否提升'"""
    s = _slide(prs, 37, "第一层：先评估场景卡本身是否可信", "SCENE CARD EVAL", treatment="ordinal")
    metrics = [("场景准确率", 0.81, "人工判断主要场景是否成立", b.CORAL),
               ("证据引用率", 0.94, "推断是否能回到行为证据", b.CYAN),
               ("完成状态准确率", 0.76, "购买后是否正确识别任务完成", b.GREEN),
               ("过度推断率", 0.08, "无证据扩写的比例，越低越好", b.AMBER)]
    ys = [1.48, 2.20, 2.92, 3.64]
    for (name, val, desc, acc), y in zip(metrics, ys):
        _body(s, 0.78, y, 1.62, 0.40, name, size=12, bold=True)
        dk.meter_bar(s, 2.48, y + 0.13, 4.10, val, value=f"{int(val*100)}%", label=None,
                     accent=acc, track=b.LINE, ink=b.INK, h=0.15, value_size=9, value_w=0.55)
        _body(s, 6.92, y, 2.15, 0.40, desc, size=10.5, color=b.MUTED)
    _takeaway(s, "如果场景卡本身不可信，后面的推荐提升可能只是偶然。")
    dk.speaker_notes(s, "这些数值是教学模拟。真实项目需要抽样人工标注，重点看场景准确、证据引用、完成状态和过度推断。先评估中间语义，才能定位问题来自场景推断还是排序融合。")


def slide_38_metrics(prs):
    """role=evidence | form=3-layer metrics | static: metric map | takeaway='召回、排序与业务效果要用不同指标评估'"""
    s = _slide(prs, 38, "第二、三层：覆盖、排序和业务效果分别看", "RECOMMENDER METRICS", treatment="tab")
    data = [
        ("召回层", "候选召回率\n有效新增候选比例\n场景商品覆盖率", "database", b.CYAN),
        ("排序层", "Recall@K\nNDCG@K\n已购重复率\n列表多样性", "chart-no-axes-combined", b.CORAL),
        ("业务层", "点击率\n加购率\n转化率\n长期负反馈", "shopping-bag", b.GREEN),
    ]
    xs = [0.72, 3.70, 6.68]
    for i, ((title, body, icon, acc), x) in enumerate(zip(data, xs)):
        _card(s, x, 1.55, 2.58, 2.90, title, body, accent=acc, icon=icon, focal=(i == 1))
    _takeaway(s, "一个指标上涨不能代表整体成功：覆盖更广，也可能带来更多噪声。")
    dk.speaker_notes(s, "分层指标对应分层模块。召回层看是否补回有效候选，排序层看正确商品的位置和列表质量，业务层再看用户是否真正点击、加购和购买，以及是否产生长期负反馈。")


def slide_40_ab_test(prs):
    """role=method | form=A/B decision flow | build: experiment stages reveal | takeaway='离线提升只是上线门槛，最终要用受控A/B验证'"""
    s = _slide(prs, 40, "第四层：上线前用A/B测试验证真实用户价值", "ONLINE A/B", treatment="rail")
    rects = [(0.72, 1.92, 1.70, 1.05), (2.78, 1.92, 1.70, 1.05),
             (4.84, 1.92, 1.70, 1.05), (6.90, 1.92, 2.30, 1.05)]
    data = [("分桶", "随机分配用户"), ("实验", "传统 vs 场景增强"),
            ("护栏", "延迟·成本·投诉"), ("决策", "核心指标 + 护栏通过")]
    bld = Build(s)
    for i, (name, sub) in enumerate(data):
        with bld.step():
            if i > 0:
                b._orth(s, rects[i-1], rects[i], color=b.CORAL if i == 3 else b.CYAN, width=1.7)
            _center_text(s, rects[i], f"{name}\n{sub}", size=12, color=b.NAVY_TEXT if i == 3 else b.INK,
                         fill=b.CORAL if i == 3 else b.PANEL, line=b.CORAL if i == 3 else b.LINE)
    with bld.step():
        _takeaway(s, "上线判断必须同时看效果、稳定性、延迟、成本与负反馈。")
    bld.apply(effect="appear")
    dk.speaker_notes(s, "离线指标只能说明方案值得进入实验。线上A/B需要随机分桶，并设置延迟、调用成本、投诉和负反馈等护栏。只有核心指标提升且护栏没有恶化，才考虑扩大流量。")


def slide_41_divider(prs):
    """role=divider | form=section title | static: section break | takeaway='从用户理解抬升到商品理解'"""
    _divider(prs, 41, 6, "系统不仅要懂用户，还要懂商品", "用户场景卡回答“想做什么”，商品语义卡回答“商品能做什么”", "30分钟", "tag")


def slide_42_product_semantic(prs):
    """role=method | form=product data to semantic card | build: transformation reveals | takeaway='大模型把分散商品资料整理成高覆盖、低成本的商品语义卡'"""
    s = _slide(prs, 42, "商品资料很多，但不等于系统真正理解商品", "PRODUCT SEMANTICS", treatment="tab")
    raw = (0.72, 1.48, 3.28, 3.05)
    card = (5.98, 1.48, 3.30, 3.05)
    bld = Build(s)
    with bld.step():
        _card(s, *raw, "原始商品资料", "标题：日本旅行转换插头……\n属性：2500瓦、双USB-C接口\n详情页：支持多国插座……\n评价：体积小、适合出国……\n问题：字段分散、表达不统一", accent=b.CYAN, icon="shopping-bag")
    with bld.step():
        b._orth(s, raw, card, color=b.CORAL, width=2.0, label="LLM抽取 + 规则校验")
        _card(s, *card, "商品语义卡", "用途：旅行电源适配\n场景：日本/出境旅行\n人群：家庭、商务旅客\n限制：不支持电压转换\n搭配：充电器、收纳包\n证据：标题+属性+详情", accent=b.GREEN, icon="tag", focal=True)
    bld.apply(effect="appear")
    dk.speaker_notes(s, "B端价值不只是自动打标签，而是把标题、属性、详情和评价中的语义整理成统一结构。标签覆盖更广、更新更快，也减少人工维护成本。限制条件必须由规则或可靠字段校验，不能由模型随意生成。")


def slide_43_product_cold(prs):
    """role=method | form=interaction and cold-start | build: offline pipeline then online match | takeaway='商品语义卡让新品在没有历史交互时也能被场景召回'"""
    s = _slide(prs, 43, "新品没有历史数据，也可以先靠语义被正确理解", "ITEM COLD START", treatment="ordinal")
    offline = [(0.72, 1.42, 1.55, 0.72), (2.68, 1.42, 1.55, 0.72), (4.64, 1.42, 1.55, 0.72)]
    online = [(0.72, 3.22, 1.90, 0.78), (3.22, 3.22, 1.90, 0.78), (5.72, 3.22, 1.90, 0.78), (8.22, 3.22, 1.05, 0.78)]
    bld = Build(s)
    off_names = ["商品上架", "大模型理解", "商品语义卡"]
    for i, rect in enumerate(offline):
        with bld.step():
            if i > 0:
                b._orth(s, offline[i-1], rect, color=b.GREEN, width=1.5)
            _center_text(s, rect, off_names[i], size=12, fill=b.PANEL, line=b.GREEN)
    with bld.step():
        dk.connector(s, (5.42, 2.14), (5.42, 3.00), color=b.GREEN, width=1.4, style="dashed", arrow=True)
    on_names = ["用户场景卡", "语义匹配", "场景召回", "获得曝光"]
    for i, rect in enumerate(online):
        with bld.step():
            if i > 0:
                b._orth(s, online[i-1], rect, color=b.CORAL if i == 3 else b.CYAN, width=1.5)
            _center_text(s, rect, on_names[i], size=12, color=b.NAVY_TEXT if i == 3 else b.INK,
                         fill=b.CORAL if i == 3 else b.PANEL, line=b.CORAL if i == 3 else b.CYAN)
    with bld.step():
        _takeaway(s, "新品冷启动不等于零信息：商品内容本身就是第一批可用信号。")
    bld.apply(effect="appear")
    dk.speaker_notes(s, "传统协同过滤依赖点击、购买和共同浏览。新品刚上架时这些数据不存在，因此容易被埋没。商品语义卡让系统在历史数据出现前，先根据用途、场景、人群和限制进入合适的召回通道。")


def slide_44_full_loop(prs):
    """role=synthesis | form=full semantic loop | build: loop assembles | takeaway='大模型分别增强用户理解和商品理解，并通过推荐链路连接成闭环'"""
    s = _slide(prs, 44, "完整闭环：懂用户、懂商品，再让推荐系统完成匹配", "FULL SEMANTIC LOOP", treatment="rail")
    user = (0.72, 1.55, 2.25, 1.00)
    scene = (3.68, 1.55, 2.25, 1.00)
    match = (6.64, 1.55, 2.62, 1.00)
    item = (3.68, 3.65, 2.25, 1.00)
    exposure = (6.64, 3.65, 2.62, 1.00)
    bld = Build(s)
    with bld.step():
        _center_text(s, user, "用户行为", size=16, fill=b.PANEL, line=b.CYAN)
    with bld.step():
        b._orth(s, user, scene, color=b.CORAL, width=2.0)
        _center_text(s, scene, "用户场景卡", size=16, color=b.NAVY_TEXT, fill=b.CORAL, line=b.CORAL)
    with bld.step():
        _center_text(s, item, "商品语义卡", size=16, fill=b.PANEL, line=b.GREEN)
    with bld.step():
        b._orth(s, scene, match, color=b.CORAL, width=2.0)
        b._orth(s, item, match, color=b.GREEN, width=2.0)
        _center_text(s, match, "召回→粗排→精排→重排", size=13, fill=b.PANEL, line=b.CYAN)
    with bld.step():
        b._orth(s, match, exposure, color=b.CYAN, width=2.0)
        _center_text(s, exposure, "曝光与真实反馈", size=16, fill=b.PANEL, line=b.GREEN)
    with bld.step():
        dk.elbow_connector(s, [(7.95, 4.65), (7.95, 4.92), (1.84, 4.92), (1.84, 2.55)],
                           color=b.MUTED, width=1.2, style="dotted", head="open")
        _body(s, 3.75, 4.72, 2.60, 0.24, "反馈更新场景、商品与模型", size=9.5, color=b.MUTED,
              align=PP_ALIGN.CENTER)
    bld.apply(effect="appear")
    dk.speaker_notes(s, "课程最后把两个方向合起来。用户侧大模型把行为组织成场景，商品侧大模型把资料组织成语义卡；推荐系统负责召回、排序和业务约束；真实反馈再更新场景、商品理解和模型。大模型增强的是语义层，不替代整个推荐系统。")
    dk.design_intent(s, envelope="full-bleed", reason="珊瑚色用户证据轨迹与绿色商品语义在推荐链路汇合")


def slide_45_homework(prs):
    """role=closing | form=assignment card | static: closing brief | takeaway='课后复习推荐系统基础，为下一次实现做准备'"""
    s = dk.add_slide(prs)
    b._grid(s, dense=True)
    dk.text(s, 0.62, 0.58, 2.40, 0.34,
            [[("HOMEWORK · NEXT CLASS", 10, b.CYAN_2, True, False, "Menlo")]], space_after=0)
    dk.text(s, 0.62, 1.18, 7.90, 0.82,
            [[("课后作业：复习推荐系统基础课程", 28, b.INK, True, False,
               "Noto Sans CJK SC", "Noto Sans CJK SC")]], space_after=0)
    _card(s, 0.72, 2.34, 2.62, 2.10, "复习内容", "召回、粗排、精排、重排\n用户/商品/上下文特征\n常见离线评估指标", accent=b.CYAN, icon="list-ordered")
    _card(s, 3.69, 2.34, 2.62, 2.10, "提交方式", "独立完成学习\n记录三个仍不理解的问题\n下节课开场交流", accent=b.CORAL, icon="brain-circuit", focal=True)
    _card(s, 6.66, 2.34, 2.62, 2.10, "学习目标", "能解释完整推荐链路\n能判断问题属于哪一阶段\n为后续实现做准备", accent=b.GREEN, icon="shield-check")
    b._footer(s, 45)
    dk.speaker_notes(s, "本次作业不要求实现新的系统。请学生复习之前的推荐系统课程，重点回顾召回、粗排、精排、重排以及离线指标，并记录三个仍然不理解的问题，下节课开场讨论。")
    dk.design_intent(s, envelope="upper", reason="用三块任务卡收束课程并留下下一步行动")


# The three approved anchors are kept unchanged in the final deck.
slide_02_signature = b.slide_02_signature
slide_27_architecture = b.slide_27_architecture
slide_39_ablation = b.slide_39_ablation


SLIDES = [
    slide_01_cover, slide_02_signature, slide_03_learning_map, slide_04_divider,
    slide_05_search_vs_rec, slide_06_funnel_detail, slide_07_stage_roles, slide_08_inputs,
    slide_09_score_prediction, slide_10_divider, slide_11_user_timeline,
    slide_12_traditional_top8, slide_13_omissions, slide_14_four_problems,
    slide_15_long_short, slide_16_purchase_meanings, slide_17_cross_category,
    slide_18_root_cause, slide_19_divider, slide_20_facts_inference, slide_21_scene_card,
    slide_22_interaction_chain, slide_23_evidence_confidence, slide_24_scene_exercise,
    slide_25_divider, slide_26_three_interventions, slide_27_architecture,
    slide_28_semantic_recall, slide_29_confidence_gate, slide_30_coarse, slide_31_fine,
    slide_32_top20, slide_33_score_rules, slide_34_before_after, slide_35_divider,
    slide_36_time_split, slide_37_scene_eval, slide_38_metrics, slide_39_ablation,
    slide_40_ab_test, slide_41_divider, slide_42_product_semantic,
    slide_43_product_cold, slide_44_full_loop, slide_45_homework,
]


def main():
    prs = dk.blank_deck()
    for fn in SLIDES:
        fn(prs)
    assert len(prs.slides) == 45, len(prs.slides)
    dk.retrofit_ea(prs, "Noto Sans CJK SC")
    dk.lint_layout(prs, strict=True)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    prs.save(OUT)
    dk.declare_delivery(OUT, "presented")
    print(f"saved -> {OUT} | slides: {len(prs.slides)}")


if __name__ == "__main__":
    main()
