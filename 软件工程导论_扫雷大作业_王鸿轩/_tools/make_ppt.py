# -*- coding: utf-8 -*-
"""生成答辩 PPT：扫雷 · 一个经典游戏的网页重写与工程化实践。"""
import os

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Cm, Pt
from lxml import etree

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ASSETS = os.path.join(ROOT, "assets")
OUT = os.path.join(ROOT, "答辩PPT_王鸿轩_2026250361048.pptx")

SW, SH = 33.867, 19.05
M = 1.8
CW = 30.27

INK = RGBColor(0x10, 0x1B, 0x2D)
INK2 = RGBColor(0x0B, 0x1F, 0x3A)
BLUE = RGBColor(0x1F, 0x5E, 0xFF)
TEAL = RGBColor(0x0F, 0x9F, 0x9F)
ORANGE = RGBColor(0xFF, 0x7A, 0x59)
LIME = RGBColor(0xC8, 0xF1, 0x69)
MUTED = RGBColor(0x5D, 0x66, 0x75)
LINE = RGBColor(0xD9, 0xE2, 0xF0)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
SOFT = RGBColor(0xF2, 0xF6, 0xFD)
SOFT2 = RGBColor(0xE8, 0xEF, 0xFA)
DARK = RGBColor(0x0F, 0x17, 0x2A)
PALE = RGBColor(0xB8, 0xC6, 0xD6)

YAHEI = "Microsoft YaHei"
MONO = "Consolas"

prs = Presentation()
prs.slide_width = Cm(SW)
prs.slide_height = Cm(SH)
BLANK = prs.slide_layouts[6]


# ---------------------------------------------------------------- 基础工具
def set_run(run, size, color, bold=False, font=YAHEI, spc=None):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = font
    rPr = run._r.get_or_add_rPr()
    for tag, face in (("a:ea", "微软雅黑" if font == YAHEI else font), ("a:cs", font)):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", face)
    if spc is not None:
        rPr.set("spc", str(int(spc * 100)))


def textbox(slide, x, y, w, h, items, anchor=MSO_ANCHOR.TOP, margins=(0, 0, 0, 0), wrap=True):
    box = slide.shapes.add_textbox(Cm(x), Cm(y), Cm(w), Cm(h))
    tf = box.text_frame
    tf.word_wrap = wrap
    tf.vertical_anchor = anchor
    tf.margin_left, tf.margin_right, tf.margin_top, tf.margin_bottom = [Cm(v) for v in margins]
    tf.clear()
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = item.get("al", PP_ALIGN.LEFT)
        if item.get("sb") is not None:
            p.space_before = Pt(item["sb"])
        if item.get("sa") is not None:
            p.space_after = Pt(item["sa"])
        if item.get("ls"):
            p.line_spacing = item["ls"]
        runs = item.get("runs") or [(item.get("t", ""), item)]
        for text, spec in runs:
            r = p.add_run()
            r.text = text
            set_run(r, spec.get("sz", item.get("sz", 10)), spec.get("c", item.get("c", INK)),
                    spec.get("b", item.get("b", False)), spec.get("f", item.get("f", YAHEI)),
                    spec.get("spc"))
    return box


def rect(slide, x, y, w, h, fill, line=None, radius=None, line_w=0.75):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(shape_type, Cm(x), Cm(y), Cm(w), Cm(h))
    if radius:
        shp.adjustments[0] = radius
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line
        shp.line.width = Pt(line_w)
    shp.shadow.inherit = False
    shp.text_frame.word_wrap = True
    return shp


def shape_text(shp, text, size, color, bold=True, font=YAHEI, align=PP_ALIGN.CENTER):
    tf = shp.text_frame
    tf.margin_left = tf.margin_right = Cm(0.2)
    tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    set_run(r, size, color, bold, font)
    return shp


def card(slide, x, y, w, h, fill=WHITE, line=LINE, radius=0.06, shadow=True, dy=0.12):
    if shadow:
        rect(slide, x + 0.09, y + dy, w, h, SOFT2, None, radius)
    return rect(slide, x, y, w, h, fill, line, radius, 0.9)


def bg(slide, dark=False):
    pic = slide.shapes.add_picture(os.path.join(ASSETS, "bg-dark.png" if dark else "bg-light.png"),
                                   0, 0, Cm(SW), Cm(SH))
    slide.shapes._spTree.remove(pic._element)
    slide.shapes._spTree.insert(2, pic._element)
    return pic


def header(slide, label, title, sub=None):
    textbox(slide, M, 0.92, CW, 0.6,
            [{"t": label, "sz": 9.5, "b": True, "c": BLUE, "f": MONO, "spc": 1.2}])
    textbox(slide, M, 1.5, CW, 1.7, [{"t": title, "sz": 26, "b": True, "c": INK2}])
    rect(slide, M, 3.22, 1.6, 0.1, BLUE, None)
    if sub:
        textbox(slide, M, 3.42, CW, 0.9, [{"t": sub, "sz": 11, "c": MUTED}])


def footer(slide, num, total=14, dark=False):
    color = RGBColor(0x8B, 0x9A, 0xAC) if dark else RGBColor(0x8A, 0x97, 0xA8)
    if not dark:
        rect(slide, M, 18.02, CW, 0.03, LINE, None)
    textbox(slide, M, 18.14, 20, 0.5,
            [{"t": "扫雷 Minesweeper  ·  软件工程专业导论课程大作业  ·  王鸿轩", "sz": 8.3, "c": color}])
    textbox(slide, SW - 5.4, 18.14, 3.6, 0.5,
            [{"t": "%02d / %d" % (num, total), "sz": 8.3, "c": color, "f": MONO, "al": PP_ALIGN.RIGHT}])


def code_block(slide, x, y, w, h, code, title="", size=9.2):
    card(slide, x, y, w, h, fill=DARK, line=None, radius=0.03, shadow=True, dy=0.14)
    if title:
        rect(slide, x, y, w, 0.82, RGBColor(0x16, 0x21, 0x38), None)
        for i, c in enumerate((RGBColor(0xFF, 0x7A, 0x59), RGBColor(0xFF, 0xC5, 0x6B), RGBColor(0x52, 0xD2, 0x73))):
            dot = rect(slide, x + 0.5 + i * 0.42, y + 0.33, 0.17, 0.17, c, None, 0.5)
            dot.adjustments[0] = 0.5 if hasattr(dot, "adjustments") else None
        textbox(slide, x + 1.9, y + 0.22, w - 2.4, 0.4,
                [{"t": title, "sz": 7.6, "c": RGBColor(0x8B, 0x9A, 0xAC), "f": MONO}])
    box = textbox(slide, x + 0.55, y + (1.15 if title else 0.5), w - 1.1, h - (1.3 if title else 0.7),
                  [{"t": code, "sz": size, "c": RGBColor(0xD7, 0xE2, 0xEE), "f": MONO, "ls": 1.18}])
    return box


def picture(slide, name, x, y, w=None, h=None):
    path = os.path.join(ASSETS, name) if not os.path.isabs(name) else name
    kw = {}
    if w:
        kw["width"] = Cm(w)
    if h:
        kw["height"] = Cm(h)
    return slide.shapes.add_picture(path, Cm(x), Cm(y), **kw)


def bullets(slide, x, y, w, h, items, size=10.8, color=INK, gap=10, bullet_color=BLUE, ls=1.25):
    box = slide.shapes.add_textbox(Cm(x), Cm(y), Cm(w), Cm(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.clear()
    for i, (head, body) in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_before = Pt(0 if i == 0 else gap)
        p.line_spacing = ls
        r = p.add_run()
        r.text = "•  "
        set_run(r, size, bullet_color, True)
        if head:
            r2 = p.add_run()
            r2.text = head
            set_run(r2, size, color, True)
        if body:
            r3 = p.add_run()
            r3.text = body
            set_run(r3, size, color, False)
    return box


def notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


def new_slide(dark=False):
    slide = prs.slides.add_slide(BLANK)
    bg(slide, dark)
    return slide


# ================================================================ 01 封面
s = new_slide(dark=True)
textbox(s, 2.0, 1.55, 16, 0.7,
        [{"t": "北京联合大学  ·  软件工程专业导论", "sz": 10.5, "b": True, "c": LIME, "spc": 0.6}])
textbox(s, 2.0, 2.45, 16, 0.6,
        [{"t": "COURSE PROJECT / 2026", "sz": 8.5, "b": True, "c": RGBColor(0x8F, 0xB0, 0xFF), "f": MONO, "spc": 1.2}])
textbox(s, 2.0, 3.7, 15.4, 3.2, [{"t": "扫雷", "sz": 60, "b": True, "c": WHITE}])
textbox(s, 2.0, 7.05, 15.2, 2.6,
        [{"t": "一个经典游戏的网页重写", "sz": 22, "b": True, "c": RGBColor(0xD7, 0xE2, 0xEE)},
         {"t": "与工程化实践", "sz": 22, "b": True, "c": RGBColor(0xD7, 0xE2, 0xEE)}])
textbox(s, 2.0, 10.5, 15.4, 1.2,
        [{"t": "规则、状态、交互、验证 —— 用原生前端把 30 年前的玩法做完整。", "sz": 12.5, "c": LIME}])
textbox(s, 2.0, 12.7, 15.4, 0.6,
        [{"t": "HTML5 / CSS3 / JAVASCRIPT  ·  ZERO DEPENDENCY", "sz": 8.6, "b": True,
          "c": RGBColor(0x8B, 0x9A, 0xAC), "f": MONO, "spc": 1.0}])
textbox(s, 2.0, 15.6, 15.4, 1.4,
        [{"t": "答辩人：王鸿轩", "sz": 9.5, "c": PALE, "sa": 3},
         {"t": "班级：软件2601B2　　学号：2026250361048", "sz": 9.5, "c": PALE}])

# 浏览器卡片
rect(s, 18.3, 4.05, 13.8, 10.2, RGBColor(0x05, 0x0B, 0x16), None, 0.05)
card(s, 18.2, 3.9, 13.8, 10.2, fill=WHITE, line=None, radius=0.05, shadow=False)
rect(s, 18.2, 3.9, 13.8, 0.78, RGBColor(0xF1, 0xF5, 0xFB), None, 0.05)
for i, c in enumerate((RGBColor(0xFF, 0x7A, 0x59), RGBColor(0xFF, 0xC5, 0x6B), RGBColor(0x52, 0xD2, 0x73))):
    rect(s, 18.62 + i * 0.42, 4.13, 0.2, 0.2, c, None, 0.5).adjustments[0] = 0.5
textbox(s, 20.0, 4.12, 10.8, 0.4,
        [{"t": "MINESWEEPER / EASY", "sz": 7.2, "c": MUTED, "f": MONO}])
picture(s, "cover-card.png", 18.92, 4.78, h=9.3)
notes(s, "各位老师好，我是软件2601B2班的王鸿轩。我的大作业是把经典扫雷做成一个可以直接在浏览器里玩的网页，"
         "并且完成测试和部署。今天用 10 分钟讲清楚三件事：为什么这么设计、关键代码怎么实现、以及它现在能跑到什么程度。")

# ================================================================ 02 概览
s = new_slide()
header(s, "01 / OVERVIEW", "一个页面，四个工程问题",
       "把“能玩”拆成规则、反馈、适配、验证四件事，每一件都可以单独验证。")
cards = [
    ("01", "规则", "首击安全、泛洪展开、双击快开，全部由纯逻辑层实现。", BLUE),
    ("02", "反馈", "剩余雷数、计时、表情、结果条四处同步，不会只更新一半。", TEAL),
    ("03", "适配", "390 px 到 1440 px 重新排布，触屏用长按代替右键。", ORANGE),
    ("04", "验证", "9 个用例、30 项断言，用无头浏览器跑真实交互。", RGBColor(0x8A, 0x54, 0x12)),
]
for i, (num, name, desc, color) in enumerate(cards):
    x = M + i * 7.62
    card(s, x, 4.55, 7.2, 4.0)
    textbox(s, x + 0.55, 4.85, 2.4, 1.0, [{"t": num, "sz": 24, "b": True, "c": color, "f": MONO}])
    textbox(s, x + 0.55, 5.95, 6.1, 0.7, [{"t": name, "sz": 12.5, "b": True, "c": INK2}])
    textbox(s, x + 0.55, 6.75, 6.1, 1.5, [{"t": desc, "sz": 8.6, "c": MUTED, "ls": 1.25}])

textbox(s, M, 9.45, CW, 1.0, [{"t": "先有规则，再有界面；先有状态，再有动画。", "sz": 17, "b": True, "c": INK2}])
textbox(s, M, 10.75, 29.9, 2.0,
        [{"t": "扫雷看起来只是一个棋盘，但它同时考验三件事：随机是否公平、状态是否一致、交互是否跟手。"
               "我的做法是把这三件事拆开：规则层不碰 DOM，界面层只负责读状态和重绘，最后用自动化脚本把两层一起验证一遍。",
          "sz": 10.8, "c": MUTED, "ls": 1.45}])
textbox(s, M, 13.15, 12, 0.5, [{"t": "FEATURE SET", "sz": 8, "b": True, "c": MUTED, "f": MONO, "spc": 1.2}])
chips = ["首击安全", "泛洪展开", "双击快开", "长按插旗", "标记模式", "最佳成绩"]
for i, c in enumerate(chips):
    x = M + i * 5.0
    shp = rect(s, x, 13.75, 4.5, 1.2, SOFT, LINE, 0.3)
    shape_text(shp, c, 9.2, INK2, True)
notes(s, "这一页是总览：这个项目不是“写个页面”，而是四个可以分别验收的工程问题。"
         "规则、反馈、适配、验证，后面每一页都对应其中一件。")

# ================================================================ 03 需求
s = new_slide()
header(s, "02 / DEMAND", "先想清楚：谁在什么场景下玩",
       "三类用户、三种场景、三条设计目标——它们决定了后面的每一个取舍。")
cols = [
    ("用户", "目标用户", ["课间想玩两分钟的同学", "第一次接触扫雷的新手", "需要课堂演示的老师"], BLUE),
    ("场景", "使用场景", ["手机竖屏，单手操作", "桌面鼠标，快速来一局", "投影演示，边讲边玩"], TEAL),
    ("目标", "设计目标", ["规则公平：第一下绝不踩雷", "反馈及时：每次操作都有变化", "失败可解释：亮出全部地雷"], ORANGE),
]
for i, (tag, name, items, color) in enumerate(cols):
    x = M + i * 10.3
    card(s, x, 4.55, 9.7, 8.4)
    rect(s, x, 4.55, 0.14, 8.4, color, None, 0.2)
    textbox(s, x + 0.75, 5.0, 3.0, 0.5, [{"t": tag.upper(), "sz": 8, "b": True, "c": color, "f": MONO, "spc": 1.2}])
    textbox(s, x + 0.75, 5.45, 8.0, 0.9, [{"t": name, "sz": 15, "b": True, "c": INK2}])
    textbox(s, x + 0.75, 6.65, 8.3, 5.9,
            [{"t": t, "sz": 10.4, "c": MUTED, "ls": 1.35, "sb": 17} for t in items])

textbox(s, M, 13.55, CW, 0.6, [{"t": "由此确定的三个取舍", "sz": 10.5, "b": True, "c": INK2}])
cuts = [
    ("不做登录", "先把单机体验做完整，减少使用门槛。"),
    ("不做排行榜", "本地最佳成绩已经足够支撑重复游玩。"),
    ("不做皮肤", "把交互与可访问性打磨好，比换配色更有价值。"),
]
for i, (h, b) in enumerate(cuts):
    x = M + i * 10.3
    card(s, x, 14.25, 9.7, 2.55, fill=SOFT, line=None)
    textbox(s, x + 0.55, 14.5, 8.6, 0.6, [{"t": h, "sz": 10, "b": True, "c": BLUE}])
    textbox(s, x + 0.55, 15.15, 8.6, 1.3, [{"t": b, "sz": 8.6, "c": MUTED, "ls": 1.25}])
textbox(s, M, 17.25, CW, 0.6,
        [{"t": "一句话：不读说明也会玩，输了也知道为什么。", "sz": 11.5, "b": True, "c": INK2}])
notes(s, "需求分析我没有写成长篇文档，而是先锁定三类人和三种场景。"
         "结论很直接：公平、及时、可解释，这三条比“功能多”重要。")

# ================================================================ 04 界面
s = new_slide()
header(s, "03 / INTERFACE", "界面：像工具，不像玩具",
       "卡片 + 仪表盘的布局，全部用 CSS 画出来，页面里没有一张图片素材。")
bullets(s, M, 4.8, 12.4, 6.4, [
    ("卡片 + 仪表盘  ", "深色状态栏压住视觉重心，棋盘成为唯一焦点。"),
    ("零图片素材  ", "格子、按钮、图标全部由 CSS 渐变和阴影绘制。"),
    ("经典数字配色  ", "1 蓝、2 绿、3 红、4 紫，在浅色格子上依然清晰。"),
    ("情绪化反馈  ", "🙂 进行中、😮 按下、😎 胜利、😵 失败。"),
], size=10.6, gap=13)

palette = [("INK", "101B2D", RGBColor(0x10, 0x1B, 0x2D)), ("BLUE", "1F5EFF", BLUE),
           ("TEAL", "0F9F9F", TEAL), ("CORAL", "FF7A59", ORANGE),
           ("LIME", "C8F169", LIME), ("MIST", "EEF3F9", RGBColor(0xEE, 0xF3, 0xF9))]
textbox(s, M, 10.0, 8, 0.4, [{"t": "COLOR TOKENS", "sz": 7.6, "b": True, "c": MUTED, "f": MONO, "spc": 1.2}])
for i, (name, hexv, color) in enumerate(palette):
    x = M + i * 2.05
    rect(s, x, 10.45, 1.75, 1.1, color, RGBColor(0xD5, 0xDF, 0xEE))
    textbox(s, x, 11.65, 1.9, 0.4, [{"t": name, "sz": 7.2, "b": True, "c": INK2, "f": MONO}])
    textbox(s, x, 12.0, 1.9, 0.4, [{"t": "#" + hexv, "sz": 7.2, "c": MUTED, "f": MONO}])

card(s, M, 13.5, 12.4, 3.2, fill=RGBColor(0xEE, 0xF6, 0xF8), line=None)
rect(s, M, 13.5, 0.13, 3.2, RGBColor(0x21, 0xB6, 0xC7), None)
textbox(s, M + 0.6, 13.75, 2.4, 0.5, [{"t": "设计判断", "sz": 8.5, "b": True, "c": TEAL, "f": MONO}])
textbox(s, M + 0.6, 14.25, 11.3, 2.2,
        [{"t": "玩家第一眼看到的不是规则，而是“这块棋盘能不能点”。先把点击的手感做对，再谈功能。",
          "sz": 9.6, "c": INK, "ls": 1.35}])
card(s, 14.55, 4.42, 17.5, 11.1, fill=WHITE, line=LINE)
picture(s, os.path.join(ROOT, "截图", "desktop-01-home.png"), 14.85, 4.72, w=16.9)
notes(s, "视觉上我刻意避开了“卡通游戏”的方向：冷色卡片、深色仪表盘、细腻的渐变。"
         "所有元素都是 CSS 画的，所以部署时只有一个 HTML 文件。")

# ================================================================ 05 交互
s = new_slide()
header(s, "04 / INTERACTION", "五种交互，覆盖鼠标与手指",
       "同一条规则，用不同输入方式表达：左键、右键、双击、长按、开关。")
rows = [
    ("01", "首击安全", "第一次点击时才布雷，点击格与 8 邻域不埋雷", "任意第一下", "永远不会踩雷", BLUE),
    ("02", "泛洪展开", "翻开空白格时，用栈把相连的空白区域一次性展开", "点空白格", "成片翻开", TEAL),
    ("03", "双击快开", "数字周围旗数等于数字时，双击翻开其余邻格", "双击数字", "老玩家的提速操作", ORANGE),
    ("04", "长按插旗", "触屏按住 420 ms 插旗，移动超过 10 px 自动取消", "手指长按", "不误触、不冲突", RGBColor(0x8A, 0x54, 0x12)),
    ("05", "标记模式", "打开开关后单击即插旗，适合平板连续标雷", "点底部开关", "单击 = 插旗", RGBColor(0x6D, 0x28, 0xD9)),
]
for i, (num, name, desc, trigger, result, color) in enumerate(rows):
    y = 4.55 + i * 2.56
    card(s, M, y, CW, 2.28)
    rect(s, M + 14.9, y + 0.35, 0.02, 1.58, LINE, None)
    rect(s, M + 20.7, y + 0.35, 0.02, 1.58, LINE, None)
    oval = slide_oval = s.shapes.add_shape(MSO_SHAPE.OVAL, Cm(M + 0.55), Cm(y + 0.62), Cm(1.05), Cm(1.05))
    oval.fill.solid()
    oval.fill.fore_color.rgb = color
    oval.line.fill.background()
    oval.shadow.inherit = False
    shape_text(oval, num, 8.5, WHITE, True, MONO)
    textbox(s, M + 2.0, y + 0.5, 12.6, 0.7, [{"t": name, "sz": 13, "b": True, "c": INK2}])
    textbox(s, M + 2.0, y + 1.28, 12.9, 0.8, [{"t": desc, "sz": 8.8, "c": MUTED, "ls": 1.2}])
    textbox(s, M + 15.6, y + 0.5, 5.4, 0.7, [{"t": "触发", "sz": 8, "b": True, "c": MUTED, "f": MONO}])
    textbox(s, M + 15.6, y + 1.1, 5.6, 0.7, [{"t": trigger, "sz": 9.6, "b": True, "c": INK2}])
    textbox(s, M + 21.4, y + 0.5, 7.6, 0.7, [{"t": "结果", "sz": 8, "b": True, "c": MUTED, "f": MONO}])
    textbox(s, M + 21.4, y + 1.1, 7.8, 0.7, [{"t": result, "sz": 9.6, "b": True, "c": color}])
notes(s, "五个交互对应五种输入。这里最花时间的是“长按”：要处理 pointerType、移动取消，"
         "还要在长按触发后吞掉紧随其后的 click，否则会出现插旗又立刻翻开。")

# ================================================================ 06 状态模型
s = new_slide()
header(s, "05 / MODEL", "一个状态机，三个状态",
       "所有渲染都是“读状态 → 重绘”，因此界面和数据几乎不可能对不上。")
# 第一行：翻开
b1 = rect(s, 1.9, 5.0, 5.6, 2.2, WHITE, LINE, 0.12)
shape_text(b1, "HIDDEN", 11, INK2, True, MONO)
b2 = rect(s, 9.7, 5.0, 5.6, 2.2, RGBColor(0xE8, 0xF1, 0xFF), BLUE, 0.12)
shape_text(b2, "REVEALED", 11, BLUE, True, MONO)
b3 = rect(s, 17.5, 5.0, 5.6, 2.2, RGBColor(0xEA, 0xF7, 0xF2), TEAL, 0.12)
shape_text(b3, "WON / LOST", 11, TEAL, True, MONO)
for x, text in ((7.65, "翻开 reveal()"), (15.45, "全部安全格")):
    ar = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Cm(x), Cm(5.8), Cm(1.85), Cm(0.55))
    ar.fill.solid()
    ar.fill.fore_color.rgb = LINE
    ar.line.fill.background()
    ar.shadow.inherit = False
    textbox(s, x - 0.9, 4.42, 3.7, 0.45, [{"t": text, "sz": 7.4, "c": MUTED, "f": MONO, "al": PP_ALIGN.CENTER}])

# 第二行：插旗
b4 = rect(s, 1.9, 9.15, 5.6, 2.2, WHITE, LINE, 0.12)
shape_text(b4, "HIDDEN", 11, INK2, True, MONO)
b5 = rect(s, 9.7, 9.15, 5.6, 2.2, RGBColor(0xFF, 0xF4, 0xE8), ORANGE, 0.12)
shape_text(b5, "FLAGGED", 11, ORANGE, True, MONO)
b6 = rect(s, 17.5, 9.15, 5.6, 2.2, WHITE, LINE, 0.12)
shape_text(b6, "HIDDEN", 11, INK2, True, MONO)
for x, text in ((7.65, "右键 / 长按"), (15.45, "再点一次")):
    ar = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Cm(x), Cm(9.95), Cm(1.85), Cm(0.55))
    ar.fill.solid()
    ar.fill.fore_color.rgb = RGBColor(0xFF, 0xD9, 0xC9)
    ar.line.fill.background()
    ar.shadow.inherit = False
    textbox(s, x - 0.9, 8.57, 3.7, 0.45, [{"t": text, "sz": 7.4, "c": MUTED, "f": MONO, "al": PP_ALIGN.CENTER}])

card(s, 1.9, 12.25, 21.2, 3.7, fill=DARK, line=None, radius=0.06)
textbox(s, 2.5, 12.6, 20.0, 3.2,
        [{"t": "game = { rows, cols, mines, cells[], started, over,", "sz": 8.5, "c": RGBColor(0xC8, 0xF1, 0x69), "f": MONO, "ls": 1.3},
         {"t": "         won, flags, revealed, exploded }", "sz": 8.5, "c": RGBColor(0xD7, 0xE2, 0xEE), "f": MONO, "ls": 1.3},
         {"t": "cell = { mine, adj, state }   state ∈ { HIDDEN, REVEALED, FLAGGED }", "sz": 8.5, "c": RGBColor(0xD7, 0xE2, 0xEE), "f": MONO, "ls": 1.3}])

card(s, 23.6, 4.55, 8.5, 11.4)
textbox(s, 24.15, 4.9, 7.4, 0.5, [{"t": "WHY IT WORKS", "sz": 8, "b": True, "c": BLUE, "f": MONO, "spc": 1.0}])
textbox(s, 24.15, 5.45, 7.5, 10.0, [
    {"t": "规则层只回答“发生了什么”", "sz": 9.2, "b": True, "c": INK2},
    {"t": "返回 ignore / ok / lose / win，不碰界面。", "sz": 8.4, "c": MUTED, "ls": 1.3, "sb": 3},
    {"t": "界面层只做三件事", "sz": 9.2, "b": True, "c": INK2, "sb": 13},
    {"t": "读状态、重绘、把结果写进结果条。", "sz": 8.4, "c": MUTED, "ls": 1.3, "sb": 3},
    {"t": "同一套规则可以复用", "sz": 9.2, "b": True, "c": INK2, "sb": 13},
    {"t": "页面能调用，测试脚本也能直接调用。", "sz": 8.4, "c": MUTED, "ls": 1.3, "sb": 3},
])
notes(s, "这一页解释我为什么坚持“逻辑与界面分离”。状态只有三种，规则只返回四种结果，"
         "界面层每次都全量重绘，所以不会出现“数字变了旗子没变”这类问题。")

# ================================================================ 07 首击安全
s = new_slide()
header(s, "06 / ALGORITHM", "首击安全：先保护，再布雷",
       "第一次点击的 3×3 邻域不埋雷；密度过高时退化为只保护首格。")
code_block(s, M, 4.55, 17.4, 11.4, """function plantMines(game, safeIndex) {
  var safe = {}; safe[safeIndex] = true;
  eachNeighbor(game, safeIndex, function (n) {
    safe[n] = true;                 // 3×3 保护
  });
  var pool = [];
  for (var i = 0; i < game.cells.length; i++)
    if (!safe[i]) pool.push(i);

  if (pool.length < game.mines) {   // 密度退化
    pool = [];
    for (var j = 0; j < game.cells.length; j++)
      if (j !== safeIndex) pool.push(j);
  }
  for (var k = pool.length - 1; k > 0; k--) {
    var r = Math.floor(Math.random() * (k + 1));
    var tmp = pool[k]; pool[k] = pool[r];
    pool[r] = tmp;                  // Fisher-Yates
  }
  for (var m = 0; m < game.mines; m++)
    game.cells[pool[m]].mine = true;
}""", "CORE / MINE PLACEMENT", size=9.5)

pts = [
    ("保护集合", "点击格与 8 邻域先排除，洗牌只在不安全区里进行。"),
    ("密度退化", "剩余格子不够时只保护首格，保证任何配置都能开局。"),
    ("一次遍历", "布雷后统一计算邻雷数 adj，避免重复扫描整个棋盘。"),
]
for i, (h, b) in enumerate(pts):
    y = 4.75 + i * 3.7
    card(s, 19.7, y, 12.4, 3.2)
    textbox(s, 20.2, y + 0.45, 1.6, 0.6, [{"t": "0%d" % (i + 1), "sz": 8.6, "b": True, "c": BLUE, "f": MONO}])
    textbox(s, 20.2, y + 0.95, 11.3, 0.7, [{"t": h, "sz": 11.5, "b": True, "c": INK2}])
    textbox(s, 20.2, y + 1.7, 11.4, 1.2, [{"t": b, "sz": 8.6, "c": MUTED, "ls": 1.25}])
notes(s, "首击安全是扫雷体验的底线。这里有两个细节：保护集合必须在洗牌之前排除，"
         "以及雷数太密时要退化，否则会出现“保护完 3×3 就没有地方放雷”的死锁。")

# ================================================================ 08 泛洪
s = new_slide()
header(s, "07 / FLOOD", "泛洪展开：用栈代替递归",
       "16×30 的棋盘上，递归可能把调用栈压得很深；显式栈更稳。")
pts = [
    ("显式栈", "数组当栈：弹出即翻开，邻居压回，直到栈空。"),
    ("边界自然收敛", "只有空白格继续扩展，数字格成为展开的边界。"),
    ("结果可判定", "翻开数 = 总格数 − 雷数，即判定胜利。"),
]
for i, (h, b) in enumerate(pts):
    y = 4.75 + i * 3.7
    card(s, M, y, 11.9, 3.2)
    textbox(s, M + 0.5, y + 0.45, 1.6, 0.6, [{"t": "0%d" % (i + 1), "sz": 8.6, "b": True, "c": TEAL, "f": MONO}])
    textbox(s, M + 0.5, y + 0.95, 10.9, 0.7, [{"t": h, "sz": 11.5, "b": True, "c": INK2}])
    textbox(s, M + 0.5, y + 1.7, 11.0, 1.2, [{"t": b, "sz": 8.6, "c": MUTED, "ls": 1.25}])

code_block(s, 14.0, 4.55, 18.1, 11.4, """function floodReveal(game, start) {
  var stack = [start];
  while (stack.length) {
    var i = stack.pop(), cell = game.cells[i];
    if (cell.state !== HIDDEN || cell.mine) continue;
    cell.state = REVEALED;
    game.revealed++;
    if (cell.adj === 0) {
      eachNeighbor(game, i, function (n) {
        var nb = game.cells[n];
        if (nb.state === HIDDEN && !nb.mine)
          stack.push(n);
      });
    }
  }
}

// 胜利条件
game.revealed === game.rows * game.cols - game.mines""", "CORE / FLOOD REVEAL", size=9.6)
notes(s, "泛洪是扫雷最核心的手感来源：点开一个空格，整片区域自动展开。"
         "我用数组当栈而不是递归，既避免深调用栈，也方便在测试里单独验证。")

# ================================================================ 09 渲染
s = new_slide()
header(s, "08 / RENDER", "渲染：只改变化的部分，事件只绑一次",
       "高级棋盘 480 个格子，4 个事件监听器，1 个 render()。")
stats = [("480", "个格子", "高级 16×30 棋盘", BLUE), ("4", "个监听器", "全部委托在棋盘容器", TEAL), ("1", "个 render", "读状态后统一重绘", ORANGE)]
for i, (num, unit, desc, color) in enumerate(stats):
    x = M + i * 10.3
    card(s, x, 4.5, 9.7, 2.65)
    textbox(s, x + 0.6, 4.7, 3.4, 1.4, [{"t": num, "sz": 28, "b": True, "c": color, "f": MONO}])
    textbox(s, x + 3.9, 4.9, 5.4, 0.6, [{"t": unit, "sz": 10.5, "b": True, "c": INK2}])
    textbox(s, x + 3.9, 5.5, 5.5, 0.7, [{"t": desc, "sz": 8.2, "c": MUTED}])
code_block(s, M, 7.55, 21.4, 8.45, """boardEl.addEventListener('click', function (e) {
  var el = e.target.closest('.cell');
  if (!el || suppressClick) return;
  flagMode ? toggleFlagAt(+el.dataset.i) : revealAt(+el.dataset.i);
});
boardEl.addEventListener('contextmenu', onFlag);
boardEl.addEventListener('dblclick', onChord);
boardEl.addEventListener('pointerdown', onPress);

function render() {
  for (var i = 0; i < game.cells.length; i++) {
    if (el.className !== cls) el.className = cls;     // 只在变化时写
    if (el.textContent !== text) el.textContent = text;
    el.setAttribute('aria-label', label);
  }
}""", "UI / EVENTS + RENDER", size=8.8)
card(s, 23.6, 7.55, 8.6, 8.45)
textbox(s, 24.1, 7.85, 7.6, 0.5, [{"t": "PERFORMANCE", "sz": 8, "b": True, "c": BLUE, "f": MONO, "spc": 1.0}])
textbox(s, 24.1, 8.4, 7.6, 7.3, [
    {"t": "开局建一次按钮", "sz": 9.4, "b": True, "c": INK2},
    {"t": "之后不重建 DOM，只改 class 与文字。", "sz": 8.4, "c": MUTED, "ls": 1.25, "sb": 2},
    {"t": "高亮只在变化时写回", "sz": 9.4, "b": True, "c": INK2, "sb": 10},
    {"t": "避免无意义重排，高频点击也不掉帧。", "sz": 8.4, "c": MUTED, "ls": 1.25, "sb": 2},
    {"t": "事件委托", "sz": 9.4, "b": True, "c": INK2, "sb": 10},
    {"t": "动态格子不需要重复绑定监听器。", "sz": 8.4, "c": MUTED, "ls": 1.25, "sb": 2},
])
notes(s, "最早我每走一步都重建整个棋盘，81 个格子就会明显卡顿。改成“建一次、只改变化”之后，"
         "高级 480 个格子也很跟手。事件用委托，所以监听器数量不随格子数增长。")

# ================================================================ 10 移动端
s = new_slide()
header(s, "09 / MOBILE", "手机端：不是把桌面版缩小",
       "390 px 下重排信息、放大触控目标，并把右键换成 420 ms 长按。")
picture(s, "phone-home.png", 2.4, 4.35, h=12.3)
picture(s, "phone-play.png", 8.5, 4.35, h=12.3)
bullets(s, 14.7, 4.9, 17.2, 8.0, [
    ("重新排布  ", "难度按钮三等分铺满，状态栏与操作区换行。"),
    ("尺寸自适应  ", "格子按可用宽度计算 16–56 px，高级棋盘横向滚动并提示。"),
    ("两种插旗  ", "长按 420 ms，或打开标记模式单击插旗。"),
    ("文案跟随指针  ", "“左键/右键”自动变成“轻点/长按”。"),
], size=10.4, gap=14)
card(s, 14.7, 13.9, 16.9, 2.75, fill=RGBColor(0xEE, 0xF6, 0xF8), line=None)
rect(s, 14.7, 13.9, 0.13, 2.75, RGBColor(0x21, 0xB6, 0xC7), None)
textbox(s, 15.3, 14.15, 15.7, 2.3,
        [{"t": "触屏上最大的风险是误触：长按要能被手指移动取消，触发后还要吞掉那次 click。",
          "sz": 9.4, "c": INK, "ls": 1.35}])
notes(s, "手机端不是等比缩小：我重新排了信息顺序，把右键换成 420 毫秒长按，还处理了长按和点击的冲突。"
         "另外高级棋盘在手机上会横向滚动，所以加了一行滑动提示。")

# ================================================================ 11 测试
s = new_slide()
header(s, "10 / VERIFY", "测试：9 个用例，30 项断言",
       "用 Edge 无头模式 + --dump-dom 驱动真实接口，再把页面状态导出来断言。")
rows = [
    ("初始状态", "81 格、雷数 010、计时 000、结果条隐藏"),
    ("首击安全", "已开局、未踩雷、泛洪展开多于 1 格"),
    ("插旗", "雷数 009→010、🚩 渲染、aria 标签同步"),
    ("难度切换", "480 格、99 雷、按钮激活态同步"),
    ("踩雷判定", "结束且未胜利、爆炸格记录、10 颗雷亮出"),
    ("通关判定", "胜利、结果条提示、最佳成绩写入"),
    ("快速展开", "翻开格数增加且不失败"),
    ("标记模式", "单击即插旗、剩余雷数 009"),
    ("长按插旗", "触屏长按 420 ms 后插旗成功"),
]
card(s, M, 4.55, 20.6, 12.0)
rect(s, M, 4.55, 20.6, 0.95, SOFT, None, 0.06)
for i, (h, t) in enumerate((("用例", "断言要点"), ("", "结果"))):
    pass
textbox(s, M + 0.6, 4.72, 5.0, 0.6, [{"t": "用例", "sz": 8.2, "b": True, "c": MUTED, "f": MONO}])
textbox(s, M + 5.9, 4.72, 11.6, 0.6, [{"t": "断言要点", "sz": 8.2, "b": True, "c": MUTED, "f": MONO}])
textbox(s, M + 17.5, 4.72, 2.6, 0.6, [{"t": "结果", "sz": 8.2, "b": True, "c": MUTED, "f": MONO}])
for i, (name, check) in enumerate(rows):
    y = 5.65 + i * 1.19
    if i % 2 == 0:
        rect(s, M + 0.35, y - 0.12, 19.9, 1.12, RGBColor(0xF7, 0xFA, 0xFF), None, 0.18)
    textbox(s, M + 0.6, y, 5.1, 0.6, [{"t": name, "sz": 8.8, "b": True, "c": INK2}])
    textbox(s, M + 5.9, y, 11.5, 0.8, [{"t": check, "sz": 8.2, "c": MUTED}])
    textbox(s, M + 17.5, y, 2.2, 0.6, [{"t": "PASS", "sz": 7.8, "b": True, "c": TEAL, "f": MONO}])

card(s, 23.2, 4.55, 9.0, 5.6)
textbox(s, 23.8, 4.85, 7.8, 0.5, [{"t": "RESULT", "sz": 8, "b": True, "c": MUTED, "f": MONO, "spc": 1.0}])
textbox(s, 23.8, 5.25, 7.8, 1.8, [{"t": "30 / 30", "sz": 40, "b": True, "c": INK2, "f": MONO}])
textbox(s, 23.8, 7.4, 7.8, 0.8, [{"t": "断言全部通过", "sz": 11, "b": True, "c": TEAL}])

card(s, 23.2, 10.55, 9.0, 6.0, fill=RGBColor(0xFF, 0xF7, 0xF3), line=RGBColor(0xFF, 0xD9, 0xC9))
textbox(s, 23.8, 10.85, 7.9, 0.5, [{"t": "3 个踩过的坑", "sz": 8.2, "b": True, "c": ORANGE, "f": MONO}])
textbox(s, 23.8, 11.35, 8.0, 4.9, [
    {"t": "用例共享 localStorage，上轮难度污染下轮", "sz": 8.4, "c": INK2, "ls": 1.25},
    {"t": "→ 每个用例开始前先清空", "sz": 8.0, "c": MUTED, "sb": 2},
    {"t": "点到了已翻开的格子，插旗无效", "sz": 8.4, "c": INK2, "ls": 1.25, "sb": 6},
    {"t": "→ 先找一个未翻开的格子", "sz": 8.0, "c": MUTED, "sb": 2},
    {"t": "长按断言写在同步代码里，回调还没执行", "sz": 8.4, "c": INK2, "ls": 1.25, "sb": 6},
    {"t": "→ 改成异步收尾再导出状态", "sz": 8.0, "c": MUTED, "sb": 2},
])
notes(s, "测试是用无头 Edge 跑的，直接调页面暴露的调试接口，再把 DOM 和状态导出做断言。"
         "9 个用例 30 项断言全过。右边三个坑其实都在测试脚本里，不是产品 bug，但很值得记录。")

# ================================================================ 12 部署
s = new_slide()
header(s, "11 / SHIP", "部署：一个文件夹就是一个站点",
       "没有构建步骤，三种静态托管任选；配置文件已经随源码一起提交。")
cards = [
    ("A", "本地运行", "双击 index.html，或起一个静态服务器。", "python -m http.server 8770", BLUE),
    ("B", "公网演示", "静态服务器 + SSH 隧道，几分钟拿到 https 链接。", "https 隧道地址", TEAL),
    ("C", "永久托管", "GitHub Pages / Vercel / Netlify，三种配置已就绪。", "推荐 · 免费", ORANGE),
]
for i, (tag, name, desc, extra, color) in enumerate(cards):
    x = M + i * 10.3
    card(s, x, 4.55, 9.7, 5.9)
    chip = rect(s, x + 0.6, 4.95, 0.95, 0.8, color, None, 0.25)
    shape_text(chip, tag, 8.5, WHITE, True, MONO)
    textbox(s, x + 1.8, 4.95, 7.2, 0.8, [{"t": name, "sz": 13, "b": True, "c": INK2}])
    textbox(s, x + 0.6, 6.05, 8.5, 1.9, [{"t": desc, "sz": 8.8, "c": MUTED, "ls": 1.3}])
    textbox(s, x + 0.6, 8.2, 8.6, 0.9, [{"t": extra, "sz": 8.6, "b": True, "c": color, "f": MONO}])

_url_file = os.path.join(os.path.dirname(os.path.abspath(__file__)), "live_url.txt")
LIVE_URL = ""
if os.path.exists(_url_file):
    with open(_url_file, encoding="utf-8") as _f:
        LIVE_URL = _f.read().strip()
HAS_URL = LIVE_URL.startswith("http")

card(s, M, 11.55, 19.4, 5.0, fill=DARK, line=None)
if HAS_URL:
    textbox(s, M + 0.8, 11.85, 17.8, 0.5, [{"t": "LIVE URL", "sz": 8, "b": True, "c": RGBColor(0xC8, 0xF1, 0x69), "f": MONO, "spc": 1.0}])
    textbox(s, M + 0.8, 12.35, 18.0, 0.9,
            [{"t": LIVE_URL, "sz": 13, "b": True, "c": WHITE, "f": MONO}])
    textbox(s, M + 0.8, 13.55, 17.9, 2.4,
            [{"t": "扫码或输入地址即可试玩。页面是纯静态的，部署到 GitHub Pages 或 Vercel 后内容完全一致。",
              "sz": 8.8, "c": RGBColor(0xB8, 0xC6, 0xD6), "ls": 1.35}])
    card(s, 21.6, 11.55, 10.5, 5.0, fill=WHITE, line=LINE)
    picture(s, "qr.png", 22.2, 11.95, h=4.2)
    textbox(s, 27.0, 12.3, 4.9, 2.2, [
        {"t": "扫码试玩", "sz": 10, "b": True, "c": INK2},
        {"t": "手机与电脑", "sz": 8.4, "c": MUTED, "sb": 2},
        {"t": "均可直接打开", "sz": 8.4, "c": MUTED, "sb": 1},
    ])
else:
    textbox(s, M + 0.8, 11.85, 17.8, 0.5, [{"t": "PERMANENT URL", "sz": 8, "b": True, "c": RGBColor(0xC8, 0xF1, 0x69), "f": MONO, "spc": 1.0}])
    textbox(s, M + 0.8, 12.4, 18.0, 1.0,
            [{"t": "https://______________________", "sz": 15, "b": True, "c": WHITE, "f": MONO}])
    textbox(s, M + 0.8, 13.75, 17.9, 2.3,
            [{"t": "部署后填写。GitHub Pages / Vercel / Netlify 三种方式任选，",
              "sz": 8.8, "c": RGBColor(0xB8, 0xC6, 0xD6), "ls": 1.35},
             {"t": "大约 5 分钟就能拿到永久地址，具体步骤见《部署指南》。",
              "sz": 8.8, "c": RGBColor(0xB8, 0xC6, 0xD6), "ls": 1.35, "sb": 2}])
    card(s, 21.6, 11.55, 10.5, 5.0, fill=WHITE, line=LINE)
    textbox(s, 22.2, 11.85, 9.3, 0.5, [{"t": "现场演示", "sz": 8, "b": True, "c": MUTED, "f": MONO, "spc": 1.0}])
    textbox(s, 22.2, 12.3, 9.4, 4.0, [
        {"t": "双击 index.html", "sz": 10, "b": True, "c": INK2},
        {"t": "无需联网、无需安装，直接就能玩。", "sz": 8.6, "c": MUTED, "ls": 1.3, "sb": 2},
        {"t": "或运行 本地运行.bat", "sz": 10, "b": True, "c": INK2, "sb": 10},
        {"t": "起本地服务器，localStorage 记录更完整。", "sz": 8.6, "c": MUTED, "ls": 1.3, "sb": 2},
    ])
notes(s, "部署是纯静态的：一个文件夹就是整个站点，没有构建步骤。"
         "答辩现场直接双击 index.html 就能演示；如果按部署指南传到 GitHub Pages 或 Vercel，"
         "把地址填进报告和这一页，材料里就有永久链接了。"
         "地址确定后也可以运行 python _tools/set_url.py <地址>，报告表 1、本页地址和二维码会一起更新。")

# ================================================================ 13 反思
s = new_slide()
header(s, "12 / REFLECT", "收获、不足与下一步",
       "从“写一个能玩的小游戏”到“做一个能被别人打开和检查的作品”。")
cols = [
    ("GAIN", "学到了什么", ["状态与视图分离，界面几乎不会和数据对不上",
                            "事件委托让 480 个格子只绑 4 个监听器",
                            "用无头浏览器做回归，而不是“看起来没问题”"], INK2, "30/30", "自动化断言全部通过"),
    ("GAP", "还不够好", ["成绩只在本机，没有账号与排行榜",
                          "只在 Chromium 系浏览器上验证过",
                          "没有音效、自定义难度和对局回放"], ORANGE, "1", "个浏览器、1 台设备"),
    ("NEXT", "下一步", ["Playwright 跨浏览器测试与真机验证",
                         "后端与云端成绩同步、好友榜",
                         "音效、难度自定义与复盘分享"], TEAL, "3", "项优先改进"),
]
for i, (tag, name, items, color, metric, cap) in enumerate(cols):
    x = M + i * 10.3
    card(s, x, 4.55, 9.7, 9.9)
    textbox(s, x + 0.7, 4.95, 6.0, 0.5, [{"t": tag, "sz": 8.4, "b": True, "c": color, "f": MONO, "spc": 1.2}])
    textbox(s, x + 0.7, 5.45, 8.4, 0.8, [{"t": name, "sz": 14.5, "b": True, "c": INK2}])
    textbox(s, x + 0.7, 6.6, 8.4, 4.6,
            [{"t": "•  " + t, "sz": 9.2, "c": MUTED, "ls": 1.3, "sb": 10} for t in items])
    rect(s, x + 0.7, 11.55, 8.3, 0.03, LINE, None)
    textbox(s, x + 0.7, 11.75, 4.2, 1.2, [{"t": metric, "sz": 22, "b": True, "c": color, "f": MONO}])
    textbox(s, x + 0.7, 13.0, 8.3, 0.6, [{"t": cap, "sz": 8.4, "c": MUTED}])
textbox(s, M, 15.35, CW, 1.0,
        [{"t": "这个项目不是终点，而是把“软件工程”从课本概念变成一次真实实践的开始。", "sz": 12.5, "b": True, "c": INK2}])
notes(s, "收获主要在工程方法：状态分离、事件委托、自动化回归。不足也很清楚：没有后端、没做跨浏览器。"
         "下一步我会优先补测试，再加联网功能。")

# ================================================================ 14 结尾
s = new_slide(dark=True)
textbox(s, 2.0, 2.0, 20.3, 0.7, [{"t": "THANK YOU / Q&A", "sz": 9.5, "b": True, "c": LIME, "f": MONO, "spc": 1.2}])
textbox(s, 2.0, 3.1, 24.0, 4.2,
        [{"t": "把下一个项目", "sz": 42, "b": True, "c": WHITE},
         {"t": "做完整。", "sz": 42, "b": True, "c": WHITE}])
textbox(s, 2.0, 7.9, 19.0, 2.4,
        [{"t": "从需求到设计，从编码到测试，", "sz": 16, "c": RGBColor(0xD7, 0xE2, 0xEE)},
         {"t": "从本地到云端。", "sz": 16, "c": RGBColor(0xD7, 0xE2, 0xEE)}])
textbox(s, 2.0, 14.4, 20.3, 0.8, [{"t": "扫雷 Minesweeper · 软件工程专业导论课程大作业", "sz": 10, "b": True, "c": LIME}])
textbox(s, 2.0, 15.5, 20.3, 0.8,
        [{"t": "王鸿轩 · 软件2601B2 · 2026250361048　|　谢谢，欢迎老师和同学提问", "sz": 9.5, "c": RGBColor(0x8B, 0x9A, 0xAC)}])
card(s, 22.2, 3.6, 10.6, 9.2, fill=WHITE, line=None, radius=0.05, shadow=False)
rect(s, 22.2, 3.6, 10.6, 0.75, RGBColor(0xF1, 0xF5, 0xFB), None, 0.05)
textbox(s, 23.0, 3.78, 8.8, 0.4, [{"t": "WIN / 031 SECONDS", "sz": 7.2, "c": MUTED, "f": MONO}])
picture(s, "win-card.png", 22.45, 4.5, w=9.9)
footer(s, 14, dark=True)
notes(s, "我的答辩到这里，谢谢各位老师，欢迎提问。")

prs.save(OUT)
print("saved", OUT, os.path.getsize(OUT))
