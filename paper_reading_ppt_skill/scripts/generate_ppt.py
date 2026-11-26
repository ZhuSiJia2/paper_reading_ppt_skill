#!/usr/bin/env python3
"""generate_ppt.py — 阶段四：按大纲生成蓝条白底风格汇报PPT。

设计系统（与 assets/文献阅读汇报模板_蓝条白底.pptx 一致）：
  深蓝 02406C 全宽横条 + 白底，辅蓝 4E86C3，浅蓝卡片 EAF2FB，
  强调红 C00000，中文微软雅黑，页面 16:9。

用法:
    python generate_ppt.py --outline paper_workspace/<简称>/outline.json --out 汇报PPT.pptx

图片路径相对 outline.json 所在目录解析；找不到图片时直接报错退出，不允许占位符。
"""
import argparse
import json
import sys
from pathlib import Path

try:
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.oxml.ns import qn
    from pptx.util import Inches, Pt
except ImportError:
    sys.exit("缺少依赖 python-pptx，请先执行: python -m pip install python-pptx")

try:
    from PIL import Image
except ImportError:
    sys.exit("缺少依赖 Pillow，请先执行: python -m pip install Pillow")

# ---------- 设计系统常量 ----------
NAVY = RGBColor(0x02, 0x40, 0x6C)
BLUE = RGBColor(0x4E, 0x86, 0xC3)
LIGHT = RGBColor(0xEA, 0xF2, 0xFB)
ACCENT = RGBColor(0xC0, 0x00, 0x00)
TXT = RGBColor(0x33, 0x33, 0x33)
GRAY = RGBColor(0x8A, 0x8A, 0x8A)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
PALE = RGBColor(0xD8, 0xE6, 0xF4)
REDBG = RGBColor(0xFB, 0xEB, 0xEB)
FIGBG = RGBColor(0xF7, 0xFA, 0xFD)
FONT = "微软雅黑"
SLIDE_W, SLIDE_H = 10.0, 5.625


# ---------- 基础工具 ----------
def set_font(run, size, bold=False, color=TXT, font=FONT, italic=False):
    f = run.font
    f.size, f.bold, f.italic = Pt(size), bold, italic
    f.color.rgb = color
    f.name = font
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = rPr.makeelement(qn("a:ea"), {})
        rPr.append(ea)
    ea.set("typeface", font)


def add_text(slide, x, y, w, h, paras, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
             line_spacing=None, wrap=True):
    """paras: [[(text,size,bold,color[,italic]),...], ...] 每个子列表一段。"""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.vertical_anchor = anchor
    for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, m, 0)
    for i, runs in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        if line_spacing:
            p.line_spacing = line_spacing
        for r in runs:
            run = p.add_run()
            run.text = r[0]
            set_font(run, r[1], bold=(r[2] if len(r) > 2 else False),
                     color=(r[3] if len(r) > 3 else TXT),
                     italic=(r[4] if len(r) > 4 else False))
    return tb


def add_rect(slide, x, y, w, h, fill, line_color=None, line_dash=None, line_w=1.0):
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill
    if line_color is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line_color
        shp.line.width = Pt(line_w)
        if line_dash:
            ln = shp.line._get_or_add_ln()
            d = ln.makeelement(qn("a:prstDash"), {"val": line_dash})
            ln.append(d)
    shp.shadow.inherit = False
    return shp


def add_image_fit(slide, img_path, x, y, w, h):
    """按比例缩放图片放入(x,y,w,h)框内居中。路径错误直接退出，不留占位符。"""
    p = Path(img_path)
    if not p.is_file():
        sys.exit(f"[generate_ppt] 图片不存在: {p}（大纲中的图片路径必须真实存在）")
    with Image.open(p) as im:
        iw, ih = im.size
    box_ratio, img_ratio = w / h, iw / ih
    if img_ratio > box_ratio:
        dw, dh = w, w / img_ratio
    else:
        dh, dw = h, h * img_ratio
    return slide.shapes.add_picture(str(p), Inches(x + (w - dw) / 2), Inches(y + (h - dh) / 2),
                                    Inches(dw), Inches(dh))


def bottom_bar(slide):
    add_rect(slide, 0, SLIDE_H - 0.105, SLIDE_W, 0.105, NAVY)
    add_rect(slide, 0, SLIDE_H - 0.185, 1.7, 0.08, BLUE)


def header(slide, title, page_no=None):
    add_rect(slide, 0, 0.16, SLIDE_W, 0.58, NAVY)
    add_rect(slide, 0, 0.16, 0.12, 0.58, BLUE)
    add_rect(slide, 0.12, 0.16, 0.06, 0.58, LIGHT)
    add_text(slide, 0.42, 0.16, 9.2, 0.58, [[(title, 17, True, WHITE)]], anchor=MSO_ANCHOR.MIDDLE)
    bottom_bar(slide)
    if page_no is not None:
        add_text(slide, 9.3, 5.06, 0.55, 0.3, [[(f"{page_no:02d}", 10, True, BLUE)]],
                 align=PP_ALIGN.RIGHT, wrap=False)


def compose_note(data):
    """note 与 guide 都是讲者提示，只写入PPT备注页，严禁渲染为页面可见元素。"""
    parts = []
    if data.get("note"):
        parts.append(str(data["note"]))
    if data.get("guide"):
        parts.append("填写指引：" + str(data["guide"]))
    return "\n".join(parts)


def num_block(slide, num, x, y, size=0.46, fs=15, fill=NAVY):
    add_rect(slide, x, y, size, size, fill)
    add_text(slide, x, y, size, size, [[(num, fs, True, WHITE)]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, wrap=False)


def light_card(slide, x, y, w, h):
    add_rect(slide, x, y, w, h, LIGHT)
    add_rect(slide, x, y, 0.07, h, NAVY)


def conclusion_bar(slide, text, y, prefix="结论："):
    add_rect(slide, 0.5, y, 9.0, 0.52, NAVY)
    add_text(slide, 0.75, y, 8.5, 0.52, [[(prefix, 12, True, WHITE), (text, 12, False, WHITE)]],
             anchor=MSO_ANCHOR.MIDDLE)


def figure_placeholder(slide, x, y, w, h, label="此页设计为图片页，但大纲未提供图片，请检查outline"):
    add_rect(slide, x, y, w, h, FIGBG, line_color=BLUE, line_dash="dash", line_w=1.2)
    add_text(slide, x, y, w, h,
             [[("未提供图片", 12, True, BLUE)], [(label, 10, False, GRAY)]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def set_note(slide, note):
    if note:
        slide.notes_slide.notes_text_frame.text = str(note)


# ---------- 页面类型 ----------
def slide_cover(prs, meta):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = WHITE
    add_text(s, 1, 0.3, 8, 0.45, [[(meta.get("header", "组会文献汇报"), 22, True, NAVY)]],
             align=PP_ALIGN.CENTER)
    add_text(s, 1, 0.82, 8, 0.32, [[(meta.get("journal_line", ""), 12.5, False, TXT)]],
             align=PP_ALIGN.CENTER)
    add_rect(s, 0, 1.32, SLIDE_W, 1.62, NAVY)
    add_rect(s, 0, 1.32, SLIDE_W, 0.06, BLUE)
    add_text(s, 0.5, 1.5, 9, 0.78, [[(meta.get("title_en", ""), 19, True, WHITE)]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.05)
    add_text(s, 0.5, 2.36, 9, 0.42, [[(meta.get("title_cn", ""), 14.5, True, PALE)]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, 0.8, 3.2, 8.4, 0.72,
             [[("研究概述：", 12, True, NAVY), (meta.get("overview", ""), 12, False, TXT)]],
             line_spacing=1.3)
    add_text(s, 0.8, 4.02, 8.4, 0.34,
             [[("通讯作者：", 11.5, True, NAVY), (meta.get("corresponding", ""), 11.5, False, TXT)]])
    add_text(s, 1, 4.72, 8, 0.36, [[(meta.get("presenter", ""), 13, True, NAVY)]],
             align=PP_ALIGN.CENTER)
    bottom_bar(s)
    set_note(s, meta.get("note"))


def slide_toc(prs, items, page_no):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    header(s, "目录　CONTENTS")
    items = items[:5]
    for i, it in enumerate(items):
        y = 1.16 + i * 0.84
        num_block(s, it.get("num", f"{i + 1:02d}"), 0.75, y + 0.1)
        add_text(s, 1.45, y + 0.02, 3.6, 0.36, [[(it.get("title", ""), 15, True, NAVY)]],
                 anchor=MSO_ANCHOR.MIDDLE)
        if it.get("desc"):
            add_text(s, 1.45, y + 0.38, 7.8, 0.3, [[(it["desc"], 11, False, GRAY)]])
        if i < len(items) - 1:
            add_rect(s, 1.45, y + 0.76, 7.8, 0.01, LIGHT)
    return s


def slide_section(prs, data):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_text(s, 1, 1.0, 8, 0.6, [[(data.get("kicker", ""), 24, True, TXT)]], align=PP_ALIGN.CENTER)
    add_rect(s, 0, 1.95, SLIDE_W, 1.55, NAVY)
    add_rect(s, 0, 1.95, SLIDE_W, 0.06, BLUE)
    add_text(s, 0.5, 2.16, 9, 0.62, [[(data.get("title", ""), 21, True, WHITE)]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    if data.get("note"):
        add_text(s, 0.5, 2.86, 9, 0.4, [[(data["note"], 12.5, False, PALE)]],
                 align=PP_ALIGN.CENTER)
    bottom_bar(s)
    set_note(s, data.get("speech") or data.get("note"))


def slide_text(prs, data, page_no):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    header(s, data.get("title", ""), page_no)
    items = data.get("items", [])
    n = len(items)
    big = n <= 3
    t_size, d_size = (15, 12.5) if big else (13.5, 11)
    start = {1: 1.9, 2: 1.7, 3: 1.55, 4: 1.34, 5: 1.28}.get(n, 1.28)
    step = {1: 1.8, 2: 1.65, 3: 1.22, 4: 0.98, 5: 0.8}.get(n, 0.84)
    for i, it in enumerate(items):
        y = start + i * step
        num_block(s, it.get("num", f"{i + 1:02d}"), 0.75, y + 0.08, fs=14 if big else 13)
        add_text(s, 1.42, y, 3.0, 0.62, [[(it.get("title", ""), t_size, True, NAVY)]],
                 anchor=MSO_ANCHOR.MIDDLE)
        if it.get("desc"):
            add_text(s, 4.5, y, 5.0, 0.62, [[(it["desc"], d_size, False, TXT)]],
                     anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.15)
        if it.get("desc2"):
            add_text(s, 1.42, y + 0.62, 8.0, 0.3, [[(it["desc2"], 10, False, GRAY)]])
    set_note(s, compose_note(data))


def slide_figure(prs, data, page_no, base):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    header(s, data.get("title", ""), page_no)
    # 左侧设计卡
    light_card(s, 0.5, 1.35, 2.95, 3.15)
    add_text(s, 0.8, 1.52, 2.4, 0.36, [[(data.get("design_title", "实验设计"), 14.5, True, NAVY)]])
    for i, d in enumerate(data.get("design", [])[:4]):
        y = 1.98 + i * 0.62
        add_text(s, 0.8, y, 2.45, 0.58,
                 [[(d.get("label", ""), 11, True, NAVY)], [(d.get("value", ""), 10, False, TXT)]],
                 line_spacing=1.1)
    # 右侧图片
    add_rect(s, 3.7, 1.35, 5.8, 3.15, FIGBG, line_color=BLUE, line_dash="dash", line_w=1.2)
    if data.get("image"):
        add_image_fit(s, base / data["image"], 3.78, 1.43, 5.64, 2.99)
    else:
        figure_placeholder(s, 3.7, 1.35, 5.8, 3.15)
    if data.get("image_caption"):
        add_text(s, 3.7, 4.52, 5.8, 0.14, [[(data["image_caption"], 8, False, GRAY)]])
    conclusion_bar(s, data.get("conclusion", ""), 4.68)
    set_note(s, compose_note(data))


def slide_two_figures(prs, data, page_no, base):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    header(s, data.get("title", ""), page_no)
    figs = data.get("figures", [])
    for i in range(2):
        x = 0.5 + i * 4.6
        f = figs[i] if i < len(figs) else {}
        add_rect(s, x, 1.22, 4.4, 3.0, FIGBG, line_color=BLUE, line_dash="dash", line_w=1.2)
        if f.get("image"):
            add_image_fit(s, base / f["image"], x + 0.08, 1.3, 4.24, 2.84)
        else:
            figure_placeholder(s, x, 1.22, 4.4, 3.0)
        add_text(s, x, 4.28, 4.4, 0.34,
                 [[("如何读图" + "AB"[i] + "　", 10.5, True, NAVY), (f.get("read", ""), 10.5, False, TXT)]],
                 anchor=MSO_ANCHOR.MIDDLE)
    f = REDBG
    add_rect(s, 0.5, 4.62, 9.0, 0.52, f)
    add_rect(s, 0.5, 4.62, 0.07, 0.52, ACCENT)
    add_text(s, 0.82, 4.62, 8.4, 0.52,
             [[("关键发现　", 12, True, ACCENT), (data.get("finding", ""), 12, False, TXT)]],
             anchor=MSO_ANCHOR.MIDDLE)
    set_note(s, compose_note(data))


def slide_flow(prs, data, page_no):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    header(s, data.get("title", ""), page_no)
    nodes = (data.get("nodes") or [])[:3]
    for i in range(3):
        x = 0.8 + i * 3.0
        nd = nodes[i] if i < len(nodes) else {}
        mid = i == 1
        add_rect(s, x, 1.62, 2.5, 1.35, NAVY if mid else LIGHT,
                 line_color=NAVY, line_w=1.0)
        add_text(s, x, 1.78, 2.5, 0.4, [[(nd.get("head", ""), 14, True, WHITE if mid else NAVY)]],
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        add_text(s, x + 0.12, 2.2, 2.26, 0.68,
                 [[(nd.get("desc", ""), 10, False, PALE if mid else TXT)]],
                 align=PP_ALIGN.CENTER, line_spacing=1.15)
        if i < 2:
            add_text(s, x + 2.5, 2.06, 0.5, 0.5, [[("→", 20, True, BLUE)]],
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, wrap=False)
    if data.get("evidence"):
        add_rect(s, 0.8, 3.3, 8.4, 0.62, WHITE, line_color=BLUE, line_dash="dash", line_w=1.0)
        add_text(s, 1.0, 3.3, 8.0, 0.62,
                 [[("证据标注　", 10.5, True, BLUE), (data["evidence"], 10.5, False, GRAY)]],
                 anchor=MSO_ANCHOR.MIDDLE)
    conclusion_bar(s, data.get("conclusion", ""), 4.3)
    set_note(s, compose_note(data))


def slide_columns(prs, data, page_no):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    header(s, data.get("title", ""), page_no)
    add_rect(s, 0.5, 1.32, 9.0, 0.72, NAVY)
    add_text(s, 0.8, 1.32, 8.4, 0.72, [[(data.get("summary", ""), 14, True, WHITE)]],
             anchor=MSO_ANCHOR.MIDDLE)
    for i, col in enumerate((data.get("cols") or [])[:3]):
        x = 0.5 + i * 3.1
        add_rect(s, x, 2.28, 2.9, 2.62, LIGHT)
        add_rect(s, x, 2.28, 2.9, 0.09, NAVY)
        add_text(s, x + 0.22, 2.48, 2.5, 0.38, [[(col.get("head", ""), 14, True, NAVY)]])
        for j, t in enumerate(col.get("items", [])[:3]):
            y = 2.96 + j * 0.62
            add_rect(s, x + 0.22, y + 0.07, 0.09, 0.42, BLUE)
            add_text(s, x + 0.42, y, 2.32, 0.58, [[(t, 10, False, TXT)]],
                     anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.1)
    set_note(s, compose_note(data))


def slide_cards(prs, data, page_no):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    header(s, data.get("title", ""), page_no)
    cards = (data.get("cards") or [])[:4]
    layout = data.get("layout", "2x2")
    positions = ([(0.5, 1.4), (5.1, 1.4), (0.5, 3.12), (5.1, 3.12)] if layout == "2x2"
                 else [(0.5, 1.5), (5.1, 1.5)])
    for i, c in enumerate(cards):
        if i >= len(positions):
            break
        x, y = positions[i]
        w, h = (4.4, 1.55 if layout == "2x2" else 2.9)
        red = c.get("accent") == "red"
        if red:
            add_rect(s, x, y, w, h, WHITE, line_color=BLUE, line_w=1.0)
            add_rect(s, x, y, 0.07, h, ACCENT)
        else:
            light_card(s, x, y, w, h)
        px = x + 0.3
        num_block(s, c.get("num", f"{i + 1:02d}"), px, y + 0.22, 0.5, 14,
                  fill=ACCENT if red else NAVY)
        add_text(s, px + 0.68, y + 0.24, w - 1.1, 0.44, [[(c.get("head", ""), 14, True, NAVY)]],
                 anchor=MSO_ANCHOR.MIDDLE)
        if c.get("desc"):
            add_text(s, px + 0.68, y + 0.76, w - 1.05, h - 0.9,
                     [[(c["desc"], 10.5, False, TXT)]], line_spacing=1.2)
    set_note(s, compose_note(data))


def slide_table(prs, data, page_no, base):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    header(s, data.get("title", ""), page_no)
    y0, h0 = 1.35, 3.2 if data.get("takeaway") else 3.7
    add_rect(s, 0.7, y0, 8.6, h0, WHITE, line_color=BLUE, line_w=1.0)
    if data.get("image"):
        add_image_fit(s, base / data["image"], 0.8, y0 + 0.1, 8.4, h0 - 0.2)
    else:
        figure_placeholder(s, 0.7, y0, 8.6, h0, "表格页需提供已提取/重绘的表格图片")
    if data.get("takeaway"):
        conclusion_bar(s, data["takeaway"], y0 + h0 + 0.13, prefix="要点：")
    set_note(s, compose_note(data))


def slide_formulas(prs, data, page_no):
    """关键公式页：2~3张公式卡（编号标签+公式+符号说明），方法类论文必备。"""
    s = prs.slides.add_slide(prs.slide_layouts[6])
    header(s, data.get("title", "关键公式"), page_no)
    forms = (data.get("formulas") or [])[:3]
    n = max(len(forms), 1)
    h = {1: 1.3, 2: 1.3, 3: 1.12}.get(n, 1.12)
    y0 = {1: 1.7, 2: 1.5, 3: 1.35}.get(n, 1.35)
    for i, f in enumerate(forms):
        y = y0 + i * (h + 0.18)
        add_rect(s, 0.5, y, 9.0, h, LIGHT)
        add_rect(s, 0.5, y, 0.07, h, NAVY)
        tag = f.get("tag", f"式({i + 1})")
        tw = max(0.9, 0.22 * len(tag) + 0.25)
        add_rect(s, 0.75, y + 0.18, tw, 0.36, NAVY)
        add_text(s, 0.75, y + 0.18, tw, 0.36, [[(tag, 11, True, WHITE)]],
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, wrap=False)
        fx = 0.75 + tw + 0.3
        add_text(s, fx, y + 0.1, 9.25 - fx, h * 0.52, [[(f.get("formula", ""), 17, False, NAVY)]],
                 anchor=MSO_ANCHOR.MIDDLE, wrap=True)
        if f.get("symbols"):
            add_text(s, fx, y + h * 0.6, 9.25 - fx, h * 0.36,
                     [[("符号　", 9.5, True, BLUE), (f["symbols"], 9.5, False, GRAY)]],
                     anchor=MSO_ANCHOR.TOP, line_spacing=1.1)
    set_note(s, compose_note(data))


def slide_ending(prs, data):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_rect(s, 0, 0, SLIDE_W, 0.16, NAVY)
    add_rect(s, 0, 0.16, SLIDE_W, 0.05, BLUE)
    add_text(s, 1, 1.85, 8, 0.9, [[(data.get("title", "汇报结束　敬请批评指正"), 34, True, NAVY)]],
             align=PP_ALIGN.CENTER)
    if data.get("subtitle"):
        add_text(s, 1, 2.85, 8, 0.4, [[(data["subtitle"], 14, False, GRAY)]], align=PP_ALIGN.CENTER)
    if data.get("presenter"):
        add_text(s, 1, 3.6, 8, 0.4, [[(data["presenter"], 12.5, True, TXT)]], align=PP_ALIGN.CENTER)
    bottom_bar(s)
    set_note(s, compose_note(data))


# ---------- 主流程 ----------
BUILDERS = {
    "section": lambda prs, d, n, base: slide_section(prs, d),
    "text": lambda prs, d, n, base: slide_text(prs, d, n),
    "figure": lambda prs, d, n, base: slide_figure(prs, d, n, base),
    "two_figures": lambda prs, d, n, base: slide_two_figures(prs, d, n, base),
    "flow": lambda prs, d, n, base: slide_flow(prs, d, n),
    "formulas": lambda prs, d, n, base: slide_formulas(prs, d, n),
    "columns": lambda prs, d, n, base: slide_columns(prs, d, n),
    "cards": lambda prs, d, n, base: slide_cards(prs, d, n),
    "table": lambda prs, d, n, base: slide_table(prs, d, n, base),
}


def main():
    ap = argparse.ArgumentParser(description="按大纲生成蓝条白底汇报PPT")
    ap.add_argument("--outline", required=True, help="outline.json 路径")
    ap.add_argument("--out", required=True, help="输出 pptx 路径")
    args = ap.parse_args()

    outline_path = Path(args.outline)
    if not outline_path.is_file():
        sys.exit(f"找不到大纲: {outline_path}")
    data = json.loads(outline_path.read_text(encoding="utf-8"))
    base = outline_path.parent

    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)

    slide_cover(prs, data.get("meta", {}))
    if data.get("toc"):
        slide_toc(prs, data["toc"], 2)
    page_no = 3
    for i, d in enumerate(data.get("slides", [])):
        t = d.get("type")
        if t not in BUILDERS:
            print(f"[警告] 跳过未知页类型: {t}（第{i + 1}页）")
            continue
        BUILDERS[t](prs, d, page_no, base)
        page_no += 1
    slide_ending(prs, data.get("ending", {}))

    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(out)
    print(f"已生成 {len(prs.slides._sldIdLst)} 页PPT -> {out}")


if __name__ == "__main__":
    main()
