# -*- coding: utf-8 -*-
"""生成《扫雷游戏的设计与实现》实验报告。

以学校封面模板（软件工程专业导论+姓名+学号.docx）为基底：
保留其封面页、页眉页脚、页面设置与自定义样式（Body CN / Caption CN / Code CN），
替换封面信息后重建正文。
"""
import copy
import os

import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_BREAK

BASE = r"C:\Users\wang'hong'xuan\Desktop"
ROOT = os.path.join(BASE, "软件工程导论_扫雷大作业_王鸿轩")
TOOLS = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(BASE, "软件工程专业导论+姓名+学号.docx")
SHOTS = os.path.join(ROOT, "截图")
OUT = os.path.join(ROOT, "实验报告_王鸿轩_2026250361048.docx")

_url_file = os.path.join(TOOLS, "live_url.txt")
LIVE_URL = ""
if os.path.exists(_url_file):
    with open(_url_file, encoding="utf-8") as _f:
        LIVE_URL = _f.read().strip()
LIVE_TEXT = LIVE_URL if LIVE_URL.startswith("http") else "部署后填写（GitHub Pages / Vercel，步骤见《部署指南》）"

INK = RGBColor(0x16, 0x22, 0x33)
BLUE = RGBColor(0x1E, 0x5A, 0xA8)
TEAL = RGBColor(0x16, 0x93, 0xA6)

doc = docx.Document(TEMPLATE)
body = doc.element.body


# ---------------------------------------------------------------- 封面
def fill_cover():
    paras = doc.paragraphs
    # 题目
    title_p = paras[3]
    for r in title_p.runs[1:]:
        r._element.getparent().remove(r._element)
    title_p.runs[0].text = "扫雷游戏的设计与实现"

    values = {
        "班    级：": "软件2601B2",
        "姓    名：": "王鸿轩",
        "学    号：": "2026250361048",
        "学    院：": "机器人学院",
        "专    业：": "软件工程",
    }
    for p in paras[4:10]:
        key = p.text.replace("\t", "")
        if key in values:
            # 右对齐的下划线制表位在最后：把值插到两个 tab 之间，值就落在横线上
            last_tab = p.runs[-1]._element
            new_r = copy.deepcopy(last_tab)
            last_tab.addprevious(new_r)
            from docx.text.run import Run
            run = Run(new_r, p)
            run.text = values[key]


fill_cover()

# 删除封面之后（保留第 12 个元素，它带分节符）的全部正文，再重建
children = list(body.iterchildren())
for child in children[12:]:
    if child.tag == qn("w:sectPr"):
        continue
    body.remove(child)

# ---------------------------------------------------------------- 页眉
for run in doc.sections[1].header.paragraphs[0].runs:
    if "SE Path" in run.text:
        run.text = "\t扫雷游戏的设计与实现"


# ---------------------------------------------------------------- 工具
def body_p(text, indent=True):
    p = doc.add_paragraph(text, style="Body CN")
    if not indent:
        p.paragraph_format.first_line_indent = Cm(0)
    return p


def h1(text):
    p = doc.add_paragraph(style="Heading 1")
    p.paragraph_format.keep_with_next = True
    p.add_run(text)
    return p


def h2(text):
    return doc.add_paragraph(text, style="Heading 2")


def h3(text):
    return doc.add_paragraph(text, style="Heading 3")


def caption(text, align=WD_ALIGN_PARAGRAPH.CENTER):
    p = doc.add_paragraph(text, style="Caption CN")
    p.alignment = align
    if align == WD_ALIGN_PARAGRAPH.LEFT:
        for r in p.runs:
            r.font.bold = True
            r.font.color.rgb = BLUE
            r.font.name = "Microsoft YaHei"
    return p


def figure(path, width_cm, cap):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(path, width=Cm(width_cm))
    c = caption(cap)
    c.paragraph_format.space_after = Pt(9)


def two_figures(path1, path2, width_cm, cap):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(path1, width=Cm(width_cm))
    p.add_run("    ")
    p.add_run().add_picture(path2, width=Cm(width_cm))
    c = caption(cap)
    c.paragraph_format.space_after = Pt(9)


def code(text, cap):
    c = caption(cap, align=WD_ALIGN_PARAGRAPH.LEFT)
    c.paragraph_format.keep_with_next = True
    p = doc.add_paragraph(style="Code CN")
    p.paragraph_format.keep_together = True
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.line_spacing = 1.0
    run = p.add_run(text)
    run.font.name = "Consolas"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Consolas")
    run.font.size = Pt(8)
    run.font.color.rgb = INK
    return p


def shade_cell(cell, hex_fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tcPr.append(shd)


def table_borders(table, color="D6E0EA", sz="4"):
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement("w:" + edge)
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), sz)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        borders.append(el)
    tblPr.append(borders)


def add_table(headers, rows, widths, first_col_bold=False):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    table_borders(table)

    hdr = table.rows[0]
    trPr = hdr._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader")
    th.set(qn("w:val"), "true")
    trPr.append(th)
    cs = OxmlElement("w:cantSplit")
    trPr.append(cs)
    for i, text in enumerate(headers):
        cell = hdr.cells[i]
        cell.width = Cm(widths[i])
        shade_cell(cell, "EAF1FB")
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(text)
        r.font.size = Pt(9)
        r.font.bold = True
        r.font.name = "Microsoft YaHei"
        r._element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
        r.font.color.rgb = BLUE

    for row in rows:
        tr = table.add_row()
        trPr2 = tr._tr.get_or_add_trPr()
        cs2 = OxmlElement("w:cantSplit")
        trPr2.append(cs2)
        for i, text in enumerate(row):
            cell = tr.cells[i]
            cell.width = Cm(widths[i])
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            if i == 0:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(text)
            r.font.size = Pt(9)
            r.font.name = "Times New Roman"
            r._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
            r.font.color.rgb = INK
            r.font.bold = bool(first_col_bold and i == 0)

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(2)
    spacer.paragraph_format.line_spacing = 1.0
    return table


def callout(label, text):
    p = doc.add_paragraph()
    pPr = p._p.get_or_add_pPr()
    pPr.append(OxmlElement("w:keepNext"))
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:before"), "160")
    spacing.set(qn("w:after"), "40")
    pPr.append(spacing)
    ind = OxmlElement("w:ind")
    ind.set(qn("w:left"), "113")
    pPr.append(ind)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), "EEF6F8")
    pPr.append(shd)
    pBdr = OxmlElement("w:pBdr")
    left = OxmlElement("w:left")
    left.set(qn("w:val"), "single")
    left.set(qn("w:sz"), "18")
    left.set(qn("w:space"), "8")
    left.set(qn("w:color"), "21B6C7")
    pBdr.append(left)
    pPr.append(pBdr)

    r1 = p.add_run(label)
    r1.font.name = "Microsoft YaHei"
    r1._element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
    r1.font.bold = True
    r1.font.size = Pt(9.5)
    r1.font.color.rgb = TEAL

    r2 = p.add_run(text)
    r2.font.size = Pt(9.5)
    r2.font.name = "Times New Roman"
    r2._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    r2.font.color.rgb = INK
    return p


def blank(space=2):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space)
    p.paragraph_format.line_spacing = 1.0
    return p


# ================================================================ 正文
h1("一、页面展示")

h2("1.1 项目概况")
body_p("本项目名为“扫雷”（Minesweeper），是把经典桌面小游戏重新实现为一个现代网页的作品。"
       "它保留了扫雷最核心的规则——在 9×9 到 16×30 的棋盘上，依靠数字提示避开全部地雷——"
       "同时补上了今天网页应有的体验：首击安全、双击快速展开、长按插旗、计时与最佳成绩、手机端适配，以及键盘和读屏软件可用的无障碍标签。")
body_p("页面使用 HTML5、CSS3 和原生 JavaScript 编写，只有一个 index.html 文件，不依赖任何框架、第三方库和构建工具："
       "双击就能玩，也可以直接放进任意静态服务器或对象存储。项目完成了 9 个用例、30 项断言的自动化交互检查，"
       "并通过公网隧道验证了站点可以正常对外访问；三种常见静态托管平台的部署配置（vercel.json、netlify.toml、.nojekyll）随源码一起提交。")

caption("表 1  项目基本信息")
add_table(
    ["项目项", "内容"],
    [
        ["项目名称", "扫雷 Minesweeper"],
        ["项目类型", "课程大作业 / 单页静态网页游戏"],
        ["技术栈", "HTML5 + CSS3 + 原生 JavaScript（零依赖、零构建）"],
        ["页面结构", "单页：品牌区 + 状态栏 + 棋盘 + 结果条 + 操作区"],
        ["核心交互", "首击安全布雷、泛洪展开、插旗、双击快开、标记模式、长按插旗"],
        ["代码规模", "单文件约 1200 行（样式约 470 行，逻辑与界面脚本约 700 行）"],
        ["在线地址", LIVE_TEXT],
        ["完成时间", "2026 年 12 月"],
    ],
    [3.4, 12.0],
    first_col_bold=True,
)

h2("1.2 桌面端页面")
body_p("页面采用“卡片 + 仪表盘”的布局：外层是一张圆角卡片，顶部左侧是品牌区（炸弹图标与 MINESWEEPER 小字），右侧是初级、中级、高级三个难度按钮；"
       "中间一条深色状态栏，左边显示剩余雷数，中间是表情按钮（🙂 进行中、😮 按下时、😎 胜利、😵 失败），右边显示用时；下方是棋盘区，底部是操作提示、最佳成绩和标记模式开关。")
body_p("棋盘不使用图片素材，全部由 CSS 渐变和阴影画出来：未翻开的格子是带内高光的浅色按钮，翻开后变成凹陷的浅灰面，"
       "数字沿用了经典扫雷的配色约定（1 蓝、2 绿、3 红、4 紫、5 棕），插旗是橙色底 + 🚩，踩中的那颗雷用红色高亮并做一次抖动。")

figure(os.path.join(SHOTS, "desktop-01-home.png"), 13.6, "图 1  桌面端首屏（1440 px）")

body_p("图 2 是进行中的一局：已经泛洪展开了一片区域，插了两面旗，剩余雷数从 010 变成 008，计时器在走。"
       "所有状态都由同一个 render 函数根据数据重绘，因此旗子、数字、表情和计数不会出现“只更新了一半”的情况。")

figure(os.path.join(SHOTS, "desktop-02-playing.png"), 13.6, "图 2  进行中的对局：泛洪展开、插旗与计时")

body_p("踩雷时，未翻开的雷会全部亮出，踩中的那一颗单独标记为爆炸样式，同时结果条给出“踩到雷了 · 用时 N 秒”和“再来一局”按钮（图 3）。"
       "失败之后棋盘进入锁定状态，继续点击不会改变任何格子，避免了误触导致的二次结算。")

figure(os.path.join(SHOTS, "desktop-03-lose.png"), 13.6, "图 3  踩雷后的失败状态：全部地雷亮出")

h2("1.3 移动端适配")
body_p("在 390 px 宽度下，难度按钮拉伸成三等分并铺满整行，状态栏收窄，格子尺寸按可用宽度重新计算（16–56 px），"
       "操作提示从“左键/右键”自动切换为“轻点/长按”，底部的最佳成绩和标记模式按钮换行排列。"
       "高级棋盘（30 列）在手机上会超出屏幕，此时棋盘容器改为横向滚动，并在下方给出“左右滑动查看完整棋盘”的提示。")
body_p("触屏上有两种插旗方式：长按 420 ms（按住不动会在原格插旗并轻震一下），或者打开“标记模式”后单击插旗。"
       "长按与单击的冲突用 suppressClick 标记解决——长按触发后会吞掉紧随其后的 click 事件，不会出现“插旗又立刻翻开”的问题。")

two_figures(os.path.join(SHOTS, "mobile-01-home.png"), os.path.join(SHOTS, "mobile-02-playing.png"),
            6.1, "图 4  手机端首屏与进行中的对局（390 px）")

body_p("图 5 是一局通关后的画面：所有雷被自动插旗，剩余雷数归零，表情变成 😎，结果条显示“通关！用时 31 秒 · 新纪录”，"
       "底部的最佳成绩同步更新为 031 秒。最佳成绩按难度分别保存在浏览器本地，刷新或下次打开仍然保留。")

figure(os.path.join(SHOTS, "desktop-05-win.png"), 13.6, "图 5  通关状态与最佳成绩记录")

h2("1.4 页面结构")
body_p("页面只有一个页面，但按职责划分成五个区块，每个区块只做一件事：品牌区说明“这是什么”，状态栏说明“现在怎么样”，"
       "棋盘承载全部玩法，结果条负责结束后的解释，底部操作区提供辅助功能和长期记录。")

caption("表 2  页面结构与功能说明")
add_table(
    ["区块", "主要内容", "交互方式", "反馈"],
    [
        ["品牌区", "炸弹图标、扫雷标题、三档难度", "点击难度按钮", "按钮高亮、棋盘与雷数整体切换"],
        ["状态栏", "剩余雷数、表情按钮、计时", "点击表情重开", "数字变化、表情随状态切换"],
        ["棋盘", "9×9 / 16×16 / 16×30 的格子", "左键翻开、右键插旗、双击快开", "格子翻开、数字、🚩、💥"],
        ["结果条", "胜利或失败文案、用时、重开", "点击“再来一局”", "出现/隐藏，配色区分胜负"],
        ["操作区", "操作提示、最佳成绩、标记模式", "点击标记模式", "aria-pressed 与“开/关”文字同步"],
    ],
    [2.3, 5.6, 4.3, 3.2],
)
body_p("这样拆分的好处是：新增一种难度不需要改界面，新增一种操作也不需要懂棋盘的数据结构。"
       "后面“设计思路”和“代码内容”两章会分别从设计和实现两个角度展开。")

# ---------------------------------------------------------------- 二
h1("二、报告内容")

h2("2.1 设计思路")
body_p("动手之前我先想了三个问题：谁会在什么场景下玩它、它凭什么比系统自带的扫雷更好、以及我要从中学到什么。"
       "目标用户有三类：课间想玩两分钟的同学、第一次接触扫雷的新手、以及需要在课堂上做演示的老师。"
       "对这三类人来说，最影响体验的不是画面，而是“规则是否公平”和“操作是否跟手”。")
body_p("于是我把设计目标定成三条。第一是规则公平：第一下点击绝不踩雷，也不允许一局刚开始就无处下手；"
       "第二是反馈及时：每一次点击都要有可见的变化，剩余雷数、计时、表情、结果条必须同步；"
       "第三是失败可解释：踩雷之后要能看到所有雷的位置，让玩家知道“我错在哪”，而不是只弹一个“游戏结束”。")
body_p("视觉上刻意避开了“玩具感”：整体是冷色卡片和浅蓝灰背景，棋盘用细腻的渐变和内阴影做出实体按键的质感，"
       "状态栏用深色横向仪表盘压住视觉重心，数字用高饱和的经典配色保证在浅色格子上的可读性。"
       "这样做的结果是，页面看起来更像一个“工具”，而不是一个网页小游戏。")
body_p("技术上坚持“零依赖、单文件、逻辑与界面分离”。整个游戏只有两个脚本块：一个只处理棋盘数据与规则，完全不碰 DOM；"
       "另一个负责渲染、计时、事件和本地存储。规则层可以脱离页面单独验证，界面层则可以随时替换，这为后面的自动化测试打下了基础。")

callout("设计原则  ",
        "第一下不能踩雷；每次操作都要有可见反馈；手机不是桌面版的缩小；失败要能复盘；能用原生实现就不用框架。")

h2("2.2 设计创新点")
body_p("第一个创新点是“首击安全 + 密度退化”。常见的实现是在第一次点击后才布雷，但如果不做保护，第一下仍可能踩雷。"
       "本项目的做法是：把第一次点击的格子及其 8 个邻格都放进保护集合，只在其余格子中随机布雷；"
       "当雷数多到保护 3×3 之后放不下时，自动退化为只保护点击格，保证任何配置都能开局。")
body_p("第二个创新点是“用显式栈做泛洪展开”。翻开一个空白格时，需要把它相连的空白区域一次性展开。"
       "递归写法在 16×30 的棋盘上有可能把调用栈压得很深，因此这里用一个数组当栈，弹出、翻开、把未翻开的邻居压回去，直到栈空。"
       "这个改动让高级难度的展开既快又稳。")
body_p("第三个创新点是“双击快速展开”。当玩家在一个已翻开的数字上双击，且它周围的旗数正好等于这个数字时，"
       "就自动翻开其余未插旗的邻格。这是老玩家最常用的提速操作，鼠标中键也绑定了同一逻辑，避免右键菜单的干扰。")
body_p("第四个创新点是“两种插旗方式”。桌面端用右键，触屏端用长按 420 ms，另外提供一个“标记模式”开关，"
       "打开后单击即插旗，适合在平板上连续标雷。三种方式共用同一个 toggleFlag 逻辑，状态完全一致。")
body_p("第五个创新点是“把状态收进一个模型”。每个格子只有 HIDDEN、REVEALED、FLAGGED 三种状态，"
       "整局的状态集中在 game 对象里（是否开始、是否结束、是否胜利、已翻开数、旗数、爆炸位置）。"
       "所有渲染都是“读状态 → 全量重绘”，虽然听起来不够“高效”，但换来了几乎不可能出现的不一致。")

h2("2.3 学习收获")
body_p("在 DOM 操作方面，我第一次认真比较了“重建节点”和“复用节点”的差别。"
       "最初每走一步都重新生成整个棋盘，81 个按钮的创建和销毁让点击有明显的迟滞；改成“开局建一次按钮，之后只改 class 和 textContent”后，"
       "即使高级难度的 480 个格子也能立刻响应。表面上是性能优化，本质上是理解了“状态”和“视图”应该分开。")
body_p("在事件模型方面，我练习了事件委托：480 个格子只在棋盘容器上绑定了 click、contextmenu、dblclick 和 pointerdown 四个监听器。"
       "这既减少了内存占用，也让“长按后吞掉 click”这种跨事件的协作变得容易实现。"
       "同时我也踩到了 pointer 事件的坑：pointerdown 拿不到按键时要靠 pointerType 区分鼠标和触屏，否则鼠标按下也会被当成潜在的长按。")
body_p("在可访问性方面，我给每个格子生成了“第 X 行第 Y 列，未翻开 / 已插旗 / 3 颗相邻雷”这样的 aria-label，"
       "结果条用 aria-live 播报胜负，标记模式按钮用 aria-pressed 暴露开关状态，并对 prefers-reduced-motion 做了动画降级。"
       "这些工作平时看不见，但决定了键盘用户和读屏用户能不能玩。")
body_p("在工程实践方面，我学会用无头浏览器做回归：用 Edge 的 --dump-dom 把页面执行后的 DOM 取回来，再用脚本断言格子数、雷数、结果文案和 aria 状态。"
       "第一次跑的时候 9 个用例里有 5 个失败，排查后发现是测试用例之间共享了 localStorage，上一轮的难度和最佳成绩污染了下一轮。"
       "在每次用例开始前清空存储后，30 项断言全部通过。这件事让我意识到：测试失败不一定代表程序有 bug，也可能是测试环境没有隔离。")
body_p("在部署方面，我第一次把“能不能在本地跑”推进到“别人能不能打开”。"
       "静态站点没有构建产物，真正要处理的是缓存策略、安全响应头和入口文件名（index.html），"
       "以及一个容易被忽略的细节：GitHub Pages 会默认跑 Jekyll，需要放一个 .nojekyll 才不会被处理。")

h2("2.4 改进思路")
body_p("当前版本仍然是一个纯前端的单机游戏：成绩只存在浏览器本地，没有账号、没有排行榜、没有服务端。"
       "这不是偷懒，而是刻意的取舍——先保证“打开就能玩、部署成本接近零”，再考虑联网能力。下一步可以从数据、体验、质量三个方向改进。")

caption("表 3  当前限制与改进方向")
add_table(
    ["当前限制", "改进方向", "优先级"],
    [
        ["最佳成绩只存在本地", "增加后端与账号体系，支持云端同步和好友排行榜", "中"],
        ["只有三档固定难度", "支持自定义行数、列数与雷数，并记住上次配置", "中"],
        ["没有音效", "用 Web Audio 合成翻格、插旗、爆炸音效，并提供静音开关", "低"],
        ["只在 Chromium 系浏览器上验证", "补 Playwright 跨浏览器测试与真机测试", "高"],
        ["没有对局回放", "记录操作序列，支持复盘与分享成绩截图", "低"],
        ["部署头信息较简单", "补充 CSP、SRI 和更严格的缓存与安全策略", "中"],
    ],
    [4.4, 8.2, 2.2],
)
body_p("如果只能再做一件事，我会优先补跨浏览器和真机测试。因为玩法本身已经稳定，真正影响成绩的是“在别人的手机和浏览器上是否一样可靠”。"
       "之后再做自定义难度和排行榜，那属于锦上添花。")

h2("2.5 语法知识点运用总结")
body_p("这个项目用到的知识点并不追求“多”，而是尽量让每个知识点都解决一个真实问题。表 4 按 HTML、CSS、JavaScript 三类做了整理。")

caption("表 4  语法知识点运用总结")
add_table(
    ["类别", "知识点", "使用位置", "实际效果"],
    [
        ["HTML", "语义化结构", "main / section / header / footer", "结构清晰，便于维护与读屏"],
        ["HTML", "ARIA 属性", "aria-label、aria-live、aria-pressed", "动态状态可被辅助技术感知"],
        ["HTML", "内联 SVG 图标", "favicon 与炸弹图标", "不额外请求图片资源"],
        ["CSS", "自定义属性", ":root 中的 --cell、--gap、--ink", "尺寸与配色统一，便于调整"],
        ["CSS", "Grid 布局", "棋盘、状态栏、卡片", "行列自动排布，无需计算定位"],
        ["CSS", "渐变与内阴影", "格子、状态栏、表情按钮", "做出实体按键的立体感"],
        ["CSS", "媒体查询", "600 px 断点与触屏判断", "手机端重排，不影响桌面端"],
        ["CSS", "prefers-reduced-motion", "抖动、爆炸、下落动画", "尊重系统的减少动画设置"],
        ["JavaScript", "闭包与 IIFE", "core 与 ui 两个脚本块", "规则与界面互不污染全局"],
        ["JavaScript", "事件委托", "棋盘的 click / contextmenu / dblclick", "480 个格子只需 4 个监听器"],
        ["JavaScript", "数组当栈", "floodReveal 泛洪展开", "大面积展开不爆栈"],
        ["JavaScript", "localStorage", "难度记忆、最佳成绩", "刷新后仍然保留，try/catch 兜底"],
        ["JavaScript", "Pointer Events", "长按插旗", "鼠标与触屏共用一套逻辑"],
    ],
    [2.0, 3.9, 5.5, 4.0],
)

# ---------------------------------------------------------------- 三
h1("三、代码内容")

h2("3.1 文件结构")
body_p("项目是纯静态站点，源码就是提交目录里的“扫雷游戏”文件夹。除页面本身外，还附带三种常见静态托管平台的配置文件，"
       "以及一份说明运行与部署方式的 README。")

code(
    """扫雷游戏/
├─ index.html          # 页面结构、样式、逻辑与界面脚本（单文件）
├─ vercel.json         # Vercel 静态部署与响应头配置
├─ netlify.toml        # Netlify 部署配置
├─ .nojekyll           # GitHub Pages 跳过 Jekyll 处理
└─ README.md           # 运行方式、功能说明、部署步骤""",
    "代码 3-1  项目文件结构",
)

h2("3.2 数据模型与首击安全布雷")
body_p("每局游戏是一个普通对象：记录行列数、雷数、格子数组，以及 started、over、won、flags、revealed、exploded 等整局状态；"
       "每个格子也只是一个对象，包含 mine、adj、state 三个字段。数据结构简单到可以直接打印出来看，调试成本很低。"
       "createGame 会校验参数，雷数必须小于格子总数，越界直接抛 RangeError，避免出现“整盘都是雷”的非法局面。")

code(
    """function createGame(rows, cols, mines) {
  if (!Number.isInteger(rows) || !Number.isInteger(cols) || rows < 1 || cols < 1)
    throw new RangeError('rows/cols must be positive integers');
  if (!Number.isInteger(mines) || mines < 0 || mines >= rows * cols)
    throw new RangeError('mines must be between 0 and rows*cols-1');
  var cells = [];
  for (var i = 0; i < rows * cols; i++) cells.push({ mine: false, adj: 0, state: HIDDEN });
  return { rows, cols, mines, cells, started: false, over: false, won: false,
           flags: 0, revealed: 0, exploded: -1 };
}""",
    "代码 3-2  棋盘数据模型",
)

body_p("布雷放在第一次翻开时执行，这样“第一下永远安全”才有意义。函数先把点击格及其 8 邻格标记为安全区，"
       "再把剩下的格子做一次 Fisher–Yates 洗牌，取前 N 个埋雷；如果安全区太大导致剩余格子不够，就退化为只保护点击格。"
       "最后统一遍历所有非雷格，数出邻居中的雷数写入 adj。")

code(
    """function plantMines(game, safeIndex) {
  var safe = {}; safe[safeIndex] = true;
  eachNeighbor(game, safeIndex, function (n) { safe[n] = true; });
  var pool = [];
  for (var i = 0; i < game.cells.length; i++) if (!safe[i]) pool.push(i);
  if (pool.length < game.mines) {          // 密度过高：只保护点击格
    pool = [];
    for (var j = 0; j < game.cells.length; j++) if (j !== safeIndex) pool.push(j);
  }
  for (var k = pool.length - 1; k > 0; k--) {          // Fisher-Yates 洗牌
    var r = Math.floor(Math.random() * (k + 1));
    var tmp = pool[k]; pool[k] = pool[r]; pool[r] = tmp;
  }
  for (var m = 0; m < game.mines; m++) game.cells[pool[m]].mine = true;
  for (var c = 0; c < game.cells.length; c++) {
    if (game.cells[c].mine) continue;
    var count = 0;
    eachNeighbor(game, c, function (n) { if (game.cells[n].mine) count++; });
    game.cells[c].adj = count;
  }
}""",
    "代码 3-3  首击安全布雷与邻雷计数",
)

h2("3.3 泛洪展开与胜负判定")
body_p("翻开逻辑很短，但把几件事串起来了：没开局就先布雷；踩到雷就进入失败；否则做一次泛洪展开；最后判断是否已经翻开全部安全格。"
       "泛洪使用显式栈，只有空白格（adj 为 0）才会继续把邻居压栈，因此数字格会成为展开的边界。")

code(
    """function floodReveal(game, start) {
  var stack = [start];
  while (stack.length) {
    var i = stack.pop(), cell = game.cells[i];
    if (cell.state !== HIDDEN || cell.mine) continue;
    cell.state = REVEALED; game.revealed++;
    if (cell.adj === 0) {
      eachNeighbor(game, i, function (n) {
        var nb = game.cells[n];
        if (nb.state === HIDDEN && !nb.mine) stack.push(n);
      });
    }
  }
}
function reveal(game, index) {
  if (!game || game.over) return 'ignore';
  var cell = game.cells[index];
  if (cell.state !== HIDDEN) return 'ignore';
  if (!game.started) { game.started = true; plantMines(game, index); }
  if (cell.mine) { game.over = true; game.exploded = index; return 'lose'; }
  floodReveal(game, index);
  if (game.revealed === game.rows * game.cols - game.mines) { game.over = true; game.won = true; return 'win'; }
  return 'ok';
}""",
    "代码 3-4  泛洪展开与胜负判定",
)

body_p("把逻辑写成“返回值”（ignore / ok / lose / win）而不是直接操作界面，是这次分工的关键：规则层只回答“发生了什么”，"
       "界面层再决定“要显示什么”。因此同一套规则可以被页面调用，也可以被自动化测试直接调用。")

h2("3.4 渲染与事件委托")
body_p("界面层在开局时一次性创建所有格子按钮，之后的每一步只更新变化的部分：class、文字和无障碍标签。"
       "判断“是否需要写 DOM”可以省掉大量无意义的重排，也让高频点击时的动画更顺。"
       "事件全部委托在棋盘容器上，通过 data-i 找到格子下标。")

code(
    """boardEl.addEventListener('click', function (e) {
  var el = e.target.closest('.cell');
  if (!el || suppressClick) { suppressClick = false; return; }
  var i = Number(el.dataset.i);
  if (flagMode) toggleFlagAt(i); else revealAt(i);
});
boardEl.addEventListener('contextmenu', function (e) {
  e.preventDefault();
  if (Date.now() - lastLongPressAt < 700) return;   // 长按已经插过旗
  toggleFlagAt(Number(e.target.closest('.cell').dataset.i));
});
function render() {
  for (var i = 0; i < game.cells.length; i++) {
    /* 根据状态拼出 class 与文字，只在变化时写回 */
    if (el.className !== cls) el.className = cls;
    if (el.textContent !== text) el.textContent = text;
    el.setAttribute('aria-label', '第' + row + '行第' + col + '列，' + cellLabel(c));
  }
}""",
    "代码 3-5  事件委托与增量渲染",
)

h2("3.5 移动端长按插旗")
body_p("长按用 pointerdown 起一个 420 ms 的计时器，期间如果手指移动超过 10 px 就取消，避免滑动棋盘时误触；"
       "计时器触发后写入 lastLongPressAt 并设置 suppressClick，让紧随其后的 click 被吞掉。")

code(
    """boardEl.addEventListener('pointerdown', function (e) {
  if (e.pointerType === 'mouse') return;
  var el = e.target.closest('.cell');
  clearPress();
  press = { x: e.clientX, y: e.clientY, timer: setTimeout(function () {
    press = null; lastLongPressAt = Date.now(); suppressClick = true;
    toggleFlagAt(Number(el.dataset.i));
  }, 420) };
});
boardEl.addEventListener('pointermove', function (e) {
  if (press && (Math.abs(e.clientX - press.x) > 10 || Math.abs(e.clientY - press.y) > 10)) clearPress();
});""",
    "代码 3-6  长按插旗与滑动取消",
)

h2("3.6 部署配置")
body_p("静态站点的部署几乎没有门槛，但要“看起来专业”，还需要处理缓存和安全响应头。"
       "vercel.json 里把 HTML 的缓存设为 must-revalidate，并补上 nosniff、Referrer-Policy 和 X-Frame-Options；"
       "Netlify 用 netlify.toml 表达同样的规则；GitHub Pages 只需要放一个空的 .nojekyll。")

code(
    """{
  "cleanUrls": true,
  "trailingSlash": false,
  "headers": [{
    "source": "/(.*)",
    "headers": [
      { "key": "X-Content-Type-Options", "value": "nosniff" },
      { "key": "Referrer-Policy", "value": "strict-origin-when-cross-origin" },
      { "key": "X-Frame-Options", "value": "SAMEORIGIN" },
      { "key": "Cache-Control", "value": "public, max-age=0, must-revalidate" }
    ]
  }]
}""",
    "代码 3-7  Vercel 部署与响应头配置",
)

body_p("本地运行时，在“扫雷游戏”目录执行命令启动静态服务器，浏览器打开 http://127.0.0.1:8770 即可；"
       "如果只是自己试玩，直接双击 index.html 也可以。提交前把实际部署地址填进表 1 的“在线地址”，"
       "并在答辩 PPT 的部署页放上同一个地址的二维码，方便老师和同学现场扫码。")

h2("3.7 测试与运行结果")
body_p("为了避免“看起来能用”，我用 Edge 的无头模式加 --dump-dom 写了一套交互自检：脚本在页面加载后调用真实接口，"
       "执行翻开、插旗、切换难度、踩雷、通关、快开、标记模式和长按，然后把页面状态导出来做断言。"
       "9 个用例覆盖 30 项检查，最终全部通过。")

caption("表 5  自动化交互检查结果")
add_table(
    ["用例", "操作", "断言要点", "结果"],
    [
        ["初始状态", "打开页面", "9×9/81 格、剩余雷数 010、计时 000、结果条隐藏", "通过"],
        ["首击安全", "翻开中心格", "已开局、未踩雷、泛洪展开多于 1 格", "通过"],
        ["插旗", "插旗两次", "雷数 009→010、🚩 渲染、aria 标签同步", "通过"],
        ["难度切换", "点到高级", "480 格、99 雷、按钮激活态同步", "通过"],
        ["踩雷判定", "翻开一颗雷", "结束且未胜利、爆炸格记录、10 颗雷全部亮出", "通过"],
        ["通关判定", "翻开全部安全格", "胜利、结果条提示、最佳成绩写入", "通过"],
        ["快速展开", "在数字上双击", "翻开格数增加且不失败", "通过"],
        ["标记模式", "开启后单击", "单击即插旗、剩余雷数 009", "通过"],
        ["长按插旗", "触屏长按 420 ms", "插旗成功、剩余雷数 009", "通过"],
    ],
    [2.4, 3.9, 7.5, 1.6],
)

body_p("测试过程中真正花时间的是三个“不是 bug 的问题”：第一，测试用例之间共享了 localStorage，"
       "上一轮的难度会带到下一轮，导致断言全部错位，解决方式是在每个用例开始前清空存储；"
       "第二，标记模式的用例点到了已经被泛洪翻开的格子，插旗自然无效，改成先找一个未翻开的格子再点；"
       "第三，长按的断言写在同步代码里，回调还没执行就取了结果，改成用异步收尾再导出状态。"
       "这三点都说明：测试脚本本身也需要被认真设计。")

# ---------------------------------------------------------------- 四
h1("四、项目总结")
body_p("这次大作业让我第一次把“写一个能玩的小游戏”推进到“做一个能被别人打开、检查、演示的作品”。"
       "刚开始我以为难点是把界面做漂亮，真正做下来才发现，最难的是三件事：规则要经得起推敲，状态要始终一致，以及每一步操作之后用户要知道发生了什么。")
body_p("最大的收获是建立了“状态—渲染—事件”的循环思维。以前写交互，习惯哪里变了就改哪里；"
       "这次把整局状态收进一个对象，每次操作后统一重绘，虽然代码看起来“笨”，但几乎没有出现过界面和数据对不上的情况。"
       "首击安全、双击快开、长按插旗这些细节，也都不是炫技，而是为了让不同设备的玩家都能顺畅地玩下去。")
body_p("项目仍有明显的不足：没有后端和账号，成绩只在本机；只在 Chromium 系浏览器上做过验证；音效和自定义难度还没有做。"
       "下一步我会先补跨浏览器与真机测试，再考虑联网排行榜。对我来说，这个项目不是终点，而是把“软件工程”从课本概念变成一次真实实践的开始。")

h2("参考资料")
refs = [
    ("[1] MDN Web Docs. HTML: HyperText Markup Language[EB/OL]. https://developer.mozilla.org/zh-CN/docs/Web/HTML."),
    ("[2] MDN Web Docs. CSS: Cascading Style Sheets[EB/OL]. https://developer.mozilla.org/zh-CN/docs/Web/CSS."),
    ("[3] MDN Web Docs. JavaScript[EB/OL]. https://developer.mozilla.org/zh-CN/docs/Web/JavaScript."),
    ("[4] MDN Web Docs. Pointer events[EB/OL]. https://developer.mozilla.org/zh-CN/docs/Web/API/Pointer_events."),
    ("[5] W3C. Web Content Accessibility Guidelines (WCAG) 2.2[EB/OL]. https://www.w3.org/TR/WCAG22/."),
    ("[6] Microsoft. Edge headless mode[EB/OL]. https://learn.microsoft.com/en-us/microsoft-edge/headless/."),
    ("[7] Vercel. Project configuration[EB/OL]. https://vercel.com/docs/project-configuration."),
    ("[8] Netlify. File-based configuration[EB/OL]. https://docs.netlify.com/configure-builds/file-based-configuration/."),
]
for ref in refs:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.3
    p.paragraph_format.first_line_indent = Cm(-0.8)
    p.paragraph_format.left_indent = Cm(0.8)
    idx = ref.index("]") + 1
    r1 = p.add_run(ref[:idx + 1])
    r1.font.size = Pt(8.5)
    r1.font.bold = True
    r1.font.name = "Times New Roman"
    r1.font.color.rgb = RGBColor(0x0B, 0x1F, 0x3A)
    r2 = p.add_run(ref[idx + 1:])
    r2.font.size = Pt(8.5)
    r2.font.name = "Times New Roman"
    r2._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    r2.font.color.rgb = INK

doc.save(OUT)
print("saved", OUT, os.path.getsize(OUT))


