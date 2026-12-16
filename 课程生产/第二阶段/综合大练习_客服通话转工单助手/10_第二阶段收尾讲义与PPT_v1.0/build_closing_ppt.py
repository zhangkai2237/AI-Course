#!/usr/bin/env python3
"""生成 5 页《第二阶段收尾_结营复盘.pptx》，克制口语化风格，沿用启动课 v1.1 视觉规范。"""
from pathlib import Path
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parent
OUT = ROOT / "第二阶段收尾_结营复盘.pptx"

C_BG = RGBColor(0xF6, 0xF3, 0xEB)
C_INK = RGBColor(0x17, 0x3E, 0x3C)
C_TEAL = RGBColor(0x1D, 0x69, 0x61)
C_ORANGE = RGBColor(0xA7, 0x40, 0x24)
C_ORANGE_BG = RGBColor(0xF6, 0xE7, 0xE1)
C_MUTE = RGBColor(0x53, 0x63, 0x5D)
C_MUTE_DARK = RGBColor(0xC7, 0xD9, 0xCE)
C_PALE = RGBColor(0xE3, 0xEB, 0xE3)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
C_LINE = RGBColor(0x79, 0x89, 0x7E)
C_LINE_DARK = RGBColor(0x5A, 0x7E, 0x76)

FONT_LATIN = "Arial"
FONT_CN = "Hiragino Sans GB"


def set_run_font(run, size_pt, color, bold=False):
    run.font.name = FONT_LATIN
    run.font.size = Pt(size_pt)
    run.font.color.rgb = color
    run.font.bold = bold
    rPr = run._r.get_or_add_rPr()
    rPr.set("lang", "zh-CN")
    rPr.set("altLang", "en-US")
    for tag in ("a:ea", "a:cs"):
        existing = rPr.find(qn(tag))
        if existing is not None:
            rPr.remove(existing)
        el = OxmlElement(tag)
        el.set("typeface", FONT_CN)
        rPr.append(el)


def strip_shadow(shape):
    shape.shadow.inherit = False
    spPr = shape._element.spPr
    for tag in ("a:effectLst", "a:effectDag"):
        el = spPr.find(qn(tag))
        if el is not None:
            spPr.remove(el)
    spPr.append(OxmlElement("a:effectLst"))


def set_bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(slide, x, y, w, h, fill_color=None, line_color=None, line_pt=0.9):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill_color is not None:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    if line_color is not None:
        shape.line.color.rgb = line_color
        shape.line.width = Pt(line_pt)
    else:
        shape.line.fill.background()
    strip_shadow(shape)
    return shape


def add_line(slide, x, y, w, color, width_pt=0.8):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(width_pt / 72.0))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    strip_shadow(shape)
    return shape


def add_text(slide, x, y, w, h, text, size_pt=16, color=C_INK, bold=False,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.26):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(0)
    tf.margin_right = Inches(0)
    tf.margin_top = Inches(0)
    tf.margin_bottom = Inches(0)
    lines = text.split("\n")
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        run = p.add_run()
        run.text = line
        set_run_font(run, size_pt, color, bold=bold)
    return tb


def add_header(slide, section, heading, sub=None, dark=False):
    sec_c = C_MUTE_DARK if dark else C_TEAL
    head_c = C_BG if dark else C_INK
    sub_c = C_MUTE_DARK if dark else C_MUTE
    add_text(slide, 0.5, 0.30, 8.8, 0.25, section, size_pt=10.5, color=sec_c, bold=True)
    add_text(slide, 0.5, 0.66, 9.0, 0.54, heading, size_pt=25, color=head_c, bold=True)
    if sub:
        add_text(slide, 0.5, 1.24, 9.0, 0.34, sub, size_pt=13, color=sub_c)


def add_footer(slide, page_no, dark=False):
    line_c = C_LINE_DARK if dark else C_LINE
    txt_c = C_MUTE_DARK if dark else C_MUTE
    num_c = C_MUTE_DARK if dark else C_TEAL
    add_line(slide, 0.5, 5.14, 9.0, line_c, width_pt=0.8)
    add_text(slide, 0.5, 5.23, 7.5, 0.24, "AI 产品经理实战  /  第二阶段收尾", size_pt=9, color=txt_c)
    add_text(slide, 8.8, 5.22, 0.7, 0.24, f"{page_no:02d}", size_pt=10, color=num_c, bold=True, align=PP_ALIGN.RIGHT)


def add_notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text.strip()


def build():
    prs = Presentation()
    prs.slide_width = Inches(10.0)
    prs.slide_height = Inches(5.625)
    blank = prs.slide_layouts[6]

    # ==========================================================
    # 第 1 页：封面（深墨绿）
    # ==========================================================
    s1 = prs.slides.add_slide(blank)
    set_bg(s1, C_INK)
    add_text(s1, 0.55, 0.55, 8.5, 0.30, "第二阶段 · 结课", size_pt=12, color=C_MUTE_DARK, bold=True)
    add_text(s1, 0.55, 1.50, 8.9, 1.48, "这几个项目做完，\n你手里到底留下了什么？", size_pt=34, color=C_BG, bold=True, line_spacing=1.22)
    add_text(s1, 0.55, 3.38, 8.9, 0.44, "回头看做过的事   →   怎么讲给面试官   →   接下来做什么", size_pt=15.5, color=C_MUTE_DARK)
    add_line(s1, 0.55, 4.46, 8.9, C_LINE_DARK, width_pt=0.8)
    add_text(s1, 0.55, 4.68, 8.9, 0.30, "AI 产品经理实战 · 第二阶段收尾", size_pt=12, color=C_BG)
    add_notes(s1, """【开场（1分钟）】
演示完，咱们第二阶段基本就告一段落了。
最后留十来分钟，不讲新东西，也不走形式念总结。就聊三件实在的事：
1. 回头看看这几周到底练了什么；
2. 这些经历怎么放进简历、讲给面试官听；
3. 接下来两周先做什么。""")

    # ==========================================================
    # 第 2 页：回头看（暖米白）
    # ==========================================================
    s2 = prs.slides.add_slide(blank)
    set_bg(s2, C_BG)
    add_header(s2, "回头看", "五个项目，其实都在练同一件事", "模型能干的交给模型；不能拍脑袋的地方，得有人立规矩、兜住底。")

    top_cards = [
        ("01", "智能客服与转工单", "把一段乱糟糟的对话和录音，\n整理成接手同事能接着办的记录"),
        ("02", "营销内容审核", "哪些靠模型先筛，\n哪些出错代价大、必须拦住"),
        ("03", "智能标书助手", "面对几十页长材料，\n怎么拆开生成，还能找回出处"),
    ]
    cw3 = 2.82
    gap3 = 0.27
    for i, (num, title, desc) in enumerate(top_cards):
        x = 0.5 + i * (cw3 + gap3)
        y = 1.72
        add_rect(s2, x, y, cw3, 1.24, fill_color=C_WHITE, line_color=C_TEAL, line_pt=0.9)
        add_text(s2, x + 0.16, y + 0.12, 0.5, 0.22, num, size_pt=10, color=C_TEAL, bold=True)
        add_text(s2, x + 0.16, y + 0.36, cw3 - 0.32, 0.28, title, size_pt=14, color=C_INK, bold=True)
        add_text(s2, x + 0.16, y + 0.70, cw3 - 0.32, 0.48, desc, size_pt=10.5, color=C_MUTE, line_spacing=1.34)

    bot_cards = [
        ("04", "电商推荐排序", "不只是做个对话框，得看懂指标、策略和真实业务效果"),
        ("05", "这两周的完整实战", "自己把录音、规则、扣子、本地网页和接口接起来，真的跑了一遍"),
    ]
    cw2 = 4.36
    gap2 = 0.28
    for i, (num, title, desc) in enumerate(bot_cards):
        x = 0.5 + i * (cw2 + gap2)
        y = 3.12
        is_hl = (i == 1)
        add_rect(s2, x, y, cw2, 1.06, fill_color=(C_INK if is_hl else C_WHITE), line_color=(C_INK if is_hl else C_TEAL), line_pt=0.9)
        add_text(s2, x + 0.18, y + 0.12, 0.5, 0.22, num, size_pt=10, color=(C_MUTE_DARK if is_hl else C_TEAL), bold=True)
        add_text(s2, x + 0.18, y + 0.36, cw2 - 0.36, 0.28, title, size_pt=14.5, color=(C_BG if is_hl else C_INK), bold=True)
        add_text(s2, x + 0.18, y + 0.68, cw2 - 0.36, 0.34, desc, size_pt=10.8, color=(C_MUTE_DARK if is_hl else C_MUTE))

    add_rect(s2, 0.5, 4.38, 9.0, 0.56, fill_color=C_PALE)
    add_text(
        s2, 0.68, 4.46, 8.64, 0.40,
        "工具和模型以后还会一直换；把业务边界画清楚、敢拿没见过的数据去测，这事不会过时。",
        size_pt=12.5, color=C_INK, bold=True, anchor=MSO_ANCHOR.MIDDLE
    )
    add_footer(s2, 2, dark=False)
    add_notes(s2, """【回头看（3分钟）】
很多同学上完容易觉得案例有点散，拉远看其实都在练同一件事：哪些交给模型，哪些必须立规矩、兜住底。
顺手点一下最后这两周的区别：不再停在画原型、写文档，而是亲手把录音、规则、扣子和本地网页接起来真的跑通了。
收一句实话：工具明年可能就换了，但画边界、做盲测这套判断不会过时。""")

    # ==========================================================
    # 第 3 页：放进简历和面试（暖米白）
    # ==========================================================
    s3 = prs.slides.add_slide(blank)
    set_bg(s3, C_BG)
    add_header(s3, "放进简历和面试", "同样做过工单助手，两种讲法差在哪？", "面试官听过太多“我搭了个工作流”，他真正想听的是你在哪踩过坑、怎么改的。")

    # 左栏：常见讲法
    add_rect(s3, 0.5, 1.72, 4.28, 2.38, fill_color=C_WHITE, line_color=C_LINE, line_pt=0.9)
    add_rect(s3, 0.5, 1.72, 4.28, 0.42, fill_color=C_ORANGE_BG)
    add_text(s3, 0.68, 1.78, 3.9, 0.30, "常见讲法", size_pt=12.5, color=C_ORANGE, bold=True, anchor=MSO_ANCHOR.MIDDLE)
    add_text(
        s3, 0.68, 2.28, 3.92, 1.66,
        "“我用扣子搭了个客服转工单工作流，\n用大模型自动提字段，\n帮客服提效 80%。”\n\n听不出业务难在哪，也不知道 80% 怎么算的，追问一句出错怎么办就接不住。",
        size_pt=12, color=C_MUTE, line_spacing=1.36
    )

    # 右栏：带着真实过程讲
    add_rect(s3, 5.02, 1.72, 4.48, 2.38, fill_color=C_INK, line_color=C_INK, line_pt=0.9)
    add_rect(s3, 5.02, 1.72, 4.48, 0.42, fill_color=C_TEAL)
    add_text(s3, 5.20, 1.78, 4.1, 0.30, "带着真实过程讲", size_pt=12.5, color=C_BG, bold=True, anchor=MSO_ANCHOR.MIDDLE)
    add_text(
        s3, 5.20, 2.26, 4.12, 1.74,
        "• 真问题：交接常漏最后改口，还容易把“申请”写成“批准”\n• 怎么拆：转写和提取分开，错了能分清是听错还是理解错\n• 怎么兜：红线不能只靠提示词，代码要拦、人工要确认\n• 怎么验：拿没见过的录音测，算耗时把人工改错也算进去",
        size_pt=12, color=C_BG, line_spacing=1.38
    )

    # 底部 3 条实在要求
    add_text(s3, 0.5, 4.26, 9.0, 0.24, "整理作品集时，盯紧这三条就够了：", size_pt=11, color=C_TEAL, bold=True)
    stds = ["如实标明是实战项目", "能现场打开跑一遍", "能讲清至少一次改错过程"]
    for i, st in enumerate(stds):
        x = 0.5 + i * 3.08
        add_rect(s3, x, 4.54, 2.84, 0.42, fill_color=C_PALE)
        add_text(s3, x, 4.54, 2.84, 0.42, st, size_pt=12, color=C_INK, bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    add_footer(s3, 3, dark=False)
    add_notes(s3, """【怎么讲给面试官（5分钟）】
念一遍左右两边，差别非常明显：右边不是背话术，而是这两周真实踩过坑、改过以后自然能说出来的话。
提醒大家：不用把课程项目吹成大厂上线经历，如实说清楚是实战项目。只要能现场跑起来，能讲清至少一次发现错误和修改的过程，就已经很扎实了。""")

    # ==========================================================
    # 第 4 页：群里写两句实在话（深墨绿）
    # ==========================================================
    s4 = prs.slides.add_slide(blank)
    set_bg(s4, C_INK)
    add_header(s4, "停一下，复盘自己", "花两分钟，在群里写两句实在话", "不用写总结套话，就写你这几周最真实的感觉。", dark=True)

    qs = [
        ("01", "这几周下来，有哪件事跟你来之前想的不一样？"),
        ("02", "前面做过的项目里，你打算挑哪一个继续磨，留着以后面试用？"),
    ]
    for i, (num, qtxt) in enumerate(qs):
        y = 2.00 + i * 1.16
        add_text(s4, 0.5, y + 0.14, 0.65, 0.44, num, size_pt=18, color=C_MUTE_DARK, bold=True)
        add_text(s4, 1.30, y + 0.12, 8.20, 0.66, qtxt, size_pt=17, color=C_BG, bold=True, line_spacing=1.35)
        if i == 0:
            add_line(s4, 1.30, y + 1.02, 8.20, C_LINE_DARK, width_pt=0.7)

    add_text(s4, 0.5, 4.46, 9.0, 0.40, "大家直接在群里发，待会儿随便挑几条一起聊聊。", size_pt=12.5, color=C_MUTE_DARK)
    add_footer(s4, 4, dark=True)
    add_notes(s4, """【互动（4分钟）】
安静等一两分钟，让大家把两句话发到群里。
挑 3-4 条写得具体的念一下、顺着聊两句。学员自己说出“原来不是把规则全塞进提示词就行”“原来接接口没那么可怕”，比老师总结管用得多。""")

    # ==========================================================
    # 第 5 页：接下来做什么（暖米白）
    # ==========================================================
    s5 = prs.slides.add_slide(blank)
    set_bg(s5, C_BG)
    add_header(s5, "接下来", "收个尾，顺手接上下一阶段", "不用一下子全做完，按顺序推进这三件事就行。")

    actions = [
        ("01", "把工单这一版补齐", "课后发本地网页代码包", "之前卡在文件上传、调接口的同学，拿去照着跑通一次，把测试和改错记录补上。"),
        ("02", "开始做个人 JD 工具", "先收 8–12 条目标岗位 JD", "别全找一样的，留几条名字像但活不一样、或信息不全的；顺手把想投的岗位摸透。"),
        ("03", "下一阶段：求职准备", "把做过的事讲清楚", "后面专门花时间改简历、整理作品集、模拟面试追问，把这阶段攒的材料用起来。"),
    ]
    for i, (num, title, lead, desc) in enumerate(actions):
        y = 1.72 + i * 1.10
        is_last = (i == 2)
        add_rect(s5, 0.5, y, 9.0, 0.94, fill_color=(C_INK if is_last else C_WHITE), line_color=(C_INK if is_last else C_TEAL), line_pt=0.9)
        add_text(s5, 0.70, y + 0.24, 0.55, 0.44, num, size_pt=17, color=(C_MUTE_DARK if is_last else C_TEAL), bold=True)
        add_text(s5, 1.32, y + 0.14, 2.55, 0.30, title, size_pt=14.5, color=(C_BG if is_last else C_INK), bold=True)
        add_text(s5, 1.32, y + 0.48, 2.55, 0.34, lead, size_pt=10.5, color=(C_MUTE_DARK if is_last else C_TEAL), bold=True)
        add_text(s5, 4.02, y + 0.18, 5.26, 0.62, desc, size_pt=11.5, color=(C_BG if is_last else C_MUTE), line_spacing=1.34)

    add_footer(s5, 5, dark=False)
    add_notes(s5, """【收尾（3分钟）】
1. 课后发纯净版《客服通话转工单_本地网页工作台_v1.0.zip》（别误发含 .env.local 的目录）。
2. 提醒大家开始收 8-12 条目标岗位真实 JD，推进个人小工具。
3. 预告下一阶段：专门用来改简历、理作品集、练面试追问。
道声辛苦，下课。""")

    prs.save(str(OUT))
    print(f"Saved: {OUT}")


if __name__ == "__main__":
    build()
