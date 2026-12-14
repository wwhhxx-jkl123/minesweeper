# -*- coding: utf-8 -*-
"""交付前自检：文档结构、PPT 页数与备注、报告关键内容、在线地址。"""
import json
import os

import docx
import pptx

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DOCX = os.path.join(ROOT, "实验报告_王鸿轩_2026250361048.docx")
PPTX = os.path.join(ROOT, "答辩PPT_王鸿轩_2026250361048.pptx")

d = docx.Document(DOCX)
print("DOCX 段落:", len(d.paragraphs), "表格:", len(d.tables), "分节:", len(d.sections))
print("封面:", [p.text for p in d.paragraphs[:11] if p.text.strip()])
print("页眉:", [p.text for p in d.sections[1].header.paragraphs])
heads = [p.text for p in d.paragraphs if p.style.name in ("Heading 1", "Heading 2")]
print("标题数:", len(heads))
print("  ", " | ".join(heads[:8]))
print("  ", " | ".join(heads[8:]))
print("图片:", len(d.inline_shapes))
for t in d.tables:
    print("  表 %dx%d 首行: %s" % (len(t.rows), len(t.columns), " / ".join(c.text for c in t.rows[0].cells)))

p = pptx.Presentation(PPTX)
print("\nPPT 页数:", len(p.slides), "尺寸: %.2f x %.2f cm" % (p.slide_width.cm, p.slide_height.cm))
for i, s in enumerate(p.slides, 1):
    texts = []
    for sh in s.shapes:
        if sh.has_text_frame and sh.text_frame.text.strip():
            texts.append(sh.text_frame.text.strip().replace("\n", " "))
    note = s.notes_slide.notes_text_frame.text if s.has_notes_slide else ""
    print("%02d | %-38s | 形状%2d | 备注%d字" % (i, texts[1][:36] if len(texts) > 1 else texts[0][:36],
                                                len(s.shapes), len(note)))

with open(os.path.join(ROOT, "自检结果.json"), encoding="utf-8") as f:
    check = json.load(f)
print("\n自动化检查: %d/%d 项通过，%d 个用例" % (check["passed"], check["total"], len(check["cases"])))
