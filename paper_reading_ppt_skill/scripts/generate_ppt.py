#!/usr/bin/env python3
"""generate_ppt.py — 阶段四：按大纲生成蓝条白底风格汇报PPT。

设计系统（与 assets/文献阅读汇报模板_蓝条白底.pptx 一致）：
  深蓝 02406C 全宽横条 + 白底，辅蓝 4E86C3，浅蓝卡片 EAF2FB，
  强调红 C00000，页面 16:9。

字体规范：
  中文用思源黑体类（自动检测安装的 Source Han Sans CN/SC、Noto Sans CJK SC、Noto Sans SC，
  全部缺失时回退微软雅黑）；西文与数字用 Arial（可通过 meta.fonts 或命令行改 Helvetica /
  Times New Roman）。OOXML 内 latin/ea/cs 字形分开写入，中英文混排自动各用各的字体。

用法:
    python generate_ppt.py --outline paper_workspace/<简称>/outline.json --out 汇报PPT.pptx

图片路径相对 outline.json 所在目录解析；找不到图片时列出全部缺失页后报错退出，不允许占位符。
formulas 页的公式建议先用 render_formula.py 把 LaTeX 预渲染成高分辨率 PNG，再以
formulas[].image 嵌入；未给 image 的公式按纯文本降级渲染并打印提醒。
生成后自动输出逐页讲者脚本（<out>_讲者脚本.md），可用 --no-script 关闭。

版面自检（生成时打印警告，不中断）：
  - 图片长宽比与版心不匹配导致的留白；
  - 文本估算溢出；
  - 中文字体可能缺字形的 Unicode 符号（组合变音符、上下标字母等）。
"""
import argparse
import json
import sys
import unicodedata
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
FONT = "微软雅黑"  # 兜底中文字体；实际字体由 detect_fonts() 按安装情况选择
CJK_CANDIDATES = ("思源黑体 CN", "思源黑体 SC", "Source Han Sans CN", "Source Han Sans SC",
                  "Noto Sans CJK SC", "Noto Sans SC", "PingFang SC", "Hiragino Sans GB",
                  "WenQuanYi Micro Hei", "WenQuanYi Zen Hei")
LATIN_CANDIDATES = ("Arial", "Helvetica")
CJK_FONT = FONT
LATIN_FONT = "Arial"
SLIDE_W, SLIDE_H = 10.0, 5.625


def detect_fonts(cjk=None, latin=None):
    """确定中/西文字体：显式指定 > 自动检测安装字体 > 兜底（微软雅黑/Arial）。"""
    global CJK_FONT, LATIN_FONT
    installed = set()
    try:
        from matplotlib import font_manager
        installed = {f.name for f in font_manager.fontManager.ttflist}
    except ImportError:
        pass
    CJK_FONT = cjk or next((n for n in CJK_CANDIDATES if n in installed), FONT)
    LATIN_FONT = latin or next((n for n in LATIN_CANDIDATES if n in installed), "Arial")

# ---------- 生成期诊断 ----------
_CTX = {"page": 0, "title": ""}
_ISSUES = {"overflow": 0, "image_ratio": 0, "glyph": 0}
_GLYPH_HITS = []

# 微软雅黑覆盖不足的字符区段（学术论文常见）
RISKY_RANGES = (
    (0x0300, 0x036F, "组合变音符", "改用预组合字母或 ASCII 写法，如 s̄ → s-bar"),
    (0x02B0, 0x02FF, "修饰字母", "改用普通字母，如上标 h → h"),
    (0x1D00, 0x1DBF, "音标扩展/下标字母", "改用 ASCII 下标写法，如 ᵢ → _i、ᵍ → _g"),
    (0x2070, 0x209F, "上下标字符", "改用 ASCII 写法，如 ⁱ → ^i、₂ → _2"),
    (0x2100, 0x214F, "字母式符号", "改用普通字母或公式图"),
    (0x1D400, 0x1D7FF, "数学字母数字", "改用普通字母，复杂公式请用 render_formula.py 预渲染后以图片插入"),
)


def _ctx_prefix():
    if _CTX["page"]:
        return f"[第{_CTX['page']:02d}页]《{_CTX['title']}》"
    return ""


def warn(kind, msg):
    _ISSUES[kind] = _ISSUES.get(kind, 0) + 1
    print(f"{_ctx_prefix()} [版面警告] {msg}")


def glyph_notes(ch):
    for lo, hi, label, advice in RISKY_RANGES:
        if lo <= ord(ch) <= hi:
            return f"{label}（{advice}）"
    return ""


# ---------- 基础工具 ----------
def set_font(run, size, bold=False, color=TXT, italic=False):
    """西文/数字走 latin 字形（Arial 等），中文走 ea 字形（思源黑体类）。"""
    f = run.font
    f.size, f.bold, f.italic = Pt(size), bold, italic
    f.color.rgb = color
    f.name = LATIN_FONT
    rPr = run._r.get_or_add_rPr()
    for tag, face in (("a:ea", CJK_FONT), ("a:cs", LATIN_FONT)):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {})
            rPr.append(el)
        el.set("typeface", face)


def _est_para_lines(text, size, width_in):
    """粗略估算一段文字在给定宽度内折成几行。"""
    if not text:
        return 1
    unit = size / 72.0
    used, lines = 0.0, 1
    for ch in text:
        w = unit * (1.0 if unicodedata.east_asian_width(ch) in ("W", "F") else 0.55)
        if used + w > width_in:
            lines += 1
            used = w
        else:
            used += w
    return lines


def add_text(slide, x, y, w, h, paras, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
             line_spacing=None, wrap=True):
    """paras: [[(text,size,bold,color[,italic]),...], ...] 每个子列表一段。"""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.vertical_anchor = anchor
    for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, m, 0)
    est_h = 0.0
    for i, runs in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        if line_spacing:
            p.line_spacing = line_spacing
        text_all, max_size = "", 0
        for r in runs:
            run = p.add_run()
            run.text = r[0]
            set_font(run, r[1], bold=(r[2] if len(r) > 2 else False),
                     color=(r[3] if len(r) > 3 else TXT),
                     italic=(r[4] if len(r) > 4 else False))
            text_all += str(r[0])
            max_size = max(max_size, r[1])
        if wrap and max_size:
            est_h += _est_para_lines(text_all, max_size, w) * max_size * (line_spacing or 1.3) / 72.0
    if wrap and est_h > h * 1.15:
        warn("overflow", f"文本估算高度 {est_h:.2f}in 超出文本框 {h:.2f}in，可能互相压叠")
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


def add_image_fit(slide, img_path, x, y, w, h, context="图片"):
    """按比例缩放图片放入(x,y,w,h)框内居中。路径错误直接退出；比例异常打印警告。"""
    p = Path(img_path)
    if not p.is_file():
        sys.exit(f"{_ctx_prefix()} [generate_ppt] {context}不存在: {p}"
                 f"（大纲中的图片路径必须真实存在，且相对于 outline.json 目录）")
    with Image.open(p) as im:
        iw, ih = im.size
    box_ratio, img_ratio = w / h, iw / ih
    if img_ratio > box_ratio:
        dw, dh = w, w / img_ratio
    else:
        dh, dw = h, h * img_ratio
    fill = (dw * dh) / (w * h)
    if fill < 0.55:
        warn("image_ratio",
             f"{context}长宽比 {img_ratio:.2f}:1 与版心 {box_ratio:.2f}:1 不匹配，"
             f"画面只占 {fill * 100:.0f}%，投影会明显留白")
    if img_ratio > 4.5:
        warn("image_ratio", f"{context}过于扁平（{img_ratio:.1f}:1），表格文字投影后可能过小，"
                            f"建议改用 table 页型的 rows 原生渲染或精简行列")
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
    """note / guide / speech 都是讲者提示，只写入PPT备注页，严禁渲染为页面可见元素。"""
    parts = []
    if data.get("speech"):
        parts.append("口播稿：" + str(data["speech"]))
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
    set_note(s, compose_note(meta))


def slide_toc(prs, items):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    header(s, "目录　CONTENTS", 2)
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
    """章节过渡页：note/speech/guide 一律只进备注页，画面上只保留 kicker 与 title。"""
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_text(s, 1, 1.0, 8, 0.6, [[(data.get("kicker", ""), 24, True, TXT)]], align=PP_ALIGN.CENTER)
    add_rect(s, 0, 1.95, SLIDE_W, 1.55, NAVY)
    add_rect(s, 0, 1.95, SLIDE_W, 0.06, BLUE)
    add_text(s, 0.5, 2.16, 9, 0.62, [[(data.get("title", ""), 21, True, WHITE)]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    bottom_bar(s)
    set_note(s, compose_note(data))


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
    light_card(s, 0.5, 1.35, 2.95, 3.15)
    add_text(s, 0.8, 1.52, 2.4, 0.36, [[(data.get("design_title", "实验设计"), 14.5, True, NAVY)]])
    for i, d in enumerate(data.get("design", [])[:4]):
        y = 1.98 + i * 0.62
        add_text(s, 0.8, y, 2.45, 0.58,
                 [[(d.get("label", ""), 11, True, NAVY)], [(d.get("value", ""), 10, False, TXT)]],
                 line_spacing=1.1)
    add_rect(s, 3.7, 1.35, 5.8, 3.15, FIGBG, line_color=BLUE, line_dash="dash", line_w=1.2)
    if data.get("image"):
        add_image_fit(s, base / data["image"], 3.78, 1.43, 5.64, 2.99, context="配图")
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
            add_image_fit(s, base / f["image"], x + 0.08, 1.3, 4.24, 2.84, context=f"图{'AB'[i]}")
        else:
            figure_placeholder(s, x, 1.22, 4.4, 3.0)
        add_text(s, x, 4.28, 4.4, 0.34,
                 [[("如何读图" + "AB"[i] + "　", 10.5, True, NAVY), (f.get("read", ""), 10.5, False, TXT)]],
                 anchor=MSO_ANCHOR.MIDDLE)
    add_rect(s, 0.5, 4.62, 9.0, 0.52, REDBG)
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


def _set_cell(cell, text, size, bold=False, color=TXT, fill=None, align=PP_ALIGN.CENTER):
    if fill is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill
    else:
        cell.fill.background()
    cell.margin_left = cell.margin_right = Inches(0.05)
    cell.margin_top = cell.margin_bottom = Inches(0.02)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf = cell.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = str(text)
    set_font(run, size, bold=bold, color=color)


def slide_table_native(prs, data, page_no):
    """原生 pptx 表格页：rows/header 直接在PPT里排版，字号随行列自适应。"""
    s = prs.slides.add_slide(prs.slide_layouts[6])
    header(s, data.get("title", ""), page_no)
    rows = [[str(c) for c in r] for r in (data.get("rows") or [])]
    head = data.get("header")
    if head is None:
        if not rows:
            sys.exit(f"{_ctx_prefix()} [generate_ppt] table 页既无 image 也无 rows，无法生成")
        head, rows = rows[0], rows[1:]
    head = [str(c) for c in head]
    n_cols = max([len(head)] + [len(r) for r in rows] + [1])
    head += [""] * (n_cols - len(head))
    rows = [r + [""] * (n_cols - len(r)) for r in rows]
    n_rows = len(rows) + 1

    y0 = 1.3
    y_bottom = 4.98 if data.get("takeaway") else 5.18
    h = y_bottom - y0
    calc = min(h / n_rows * 72 * 0.48, 9.0 / n_cols * 72 * 0.34)
    fs = float(data.get("font_size") or max(8.0, min(14.0, round(calc, 1))))
    if fs < 9.5:
        warn("image_ratio", f"原生表格自适应字号仅 {fs}pt，投影可能偏小：建议精简行列或拆页")

    shape = s.shapes.add_table(n_rows, n_cols, Inches(0.5), Inches(y0), Inches(9.0), Inches(h))
    table = shape.table
    for flag in ("first_row", "horz_banding"):
        if hasattr(table, flag):
            setattr(table, flag, False)
    widths = data.get("col_widths") or [1.0 / n_cols] * n_cols
    if len(widths) != n_cols:
        widths = [1.0 / n_cols] * n_cols
    for j, frac in enumerate(widths):
        table.columns[j].width = Inches(9.0 * frac)
    for i in range(n_rows):
        table.rows[i].height = Inches(h / n_rows)

    emphasize = {int(i) - 1 for i in data.get("emphasize", [])}
    first_col_bold = data.get("first_col_bold", True)
    for j, txt in enumerate(head):
        _set_cell(table.cell(0, j), txt, fs, True, WHITE, NAVY)
    for i, r in enumerate(rows, 1):
        fill = LIGHT if i % 2 == 0 else WHITE
        hot = (i - 1) in emphasize
        for j, txt in enumerate(r):
            _set_cell(table.cell(i, j), txt, fs,
                      bold=hot or (j == 0 and first_col_bold),
                      color=ACCENT if hot else (NAVY if j == 0 else TXT),
                      fill=fill)

    if data.get("takeaway"):
        conclusion_bar(s, data["takeaway"], y_bottom + 0.1, prefix="要点：")
    set_note(s, compose_note(data))


def slide_table(prs, data, page_no, base):
    if data.get("rows") is not None:
        return slide_table_native(prs, data, page_no)
    s = prs.slides.add_slide(prs.slide_layouts[6])
    header(s, data.get("title", ""), page_no)
    y0, h0 = 1.35, 3.2 if data.get("takeaway") else 3.7
    add_rect(s, 0.7, y0, 8.6, h0, WHITE, line_color=BLUE, line_w=1.0)
    if data.get("image"):
        add_image_fit(s, base / data["image"], 0.8, y0 + 0.1, 8.4, h0 - 0.2, context="表格图")
    else:
        figure_placeholder(s, 0.7, y0, 8.6, h0, "表格页需提供 image，或改用 rows 原生渲染")
    if data.get("takeaway"):
        conclusion_bar(s, data["takeaway"], y0 + h0 + 0.13, prefix="要点：")
    set_note(s, compose_note(data))


def slide_formulas(prs, data, page_no, base):
    """关键公式页：2~3张公式卡（编号标签+公式+符号说明），方法类论文必备。

    每条公式优先用 render_formula.py 预渲染的高分辨率PNG（formulas[].image），
    透明背景按高度适配居中；未提供 image 的公式按纯文本降级渲染并打印提醒。
    """
    s = prs.slides.add_slide(prs.slide_layouts[6])
    header(s, data.get("title", "关键公式"), page_no)
    forms = (data.get("formulas") or [])[:3]
    n = max(len(forms), 1)
    h = {1: 1.3, 2: 1.3, 3: 1.12}.get(n, 1.12)
    y0 = {1: 1.7, 2: 1.5, 3: 1.35}.get(n, 1.35)
    text_fallback = 0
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
        fw, fh = 9.25 - fx, h * 0.56
        img = base / f["image"] if f.get("image") else None
        if img is not None and img.is_file():
            with Image.open(img) as im:
                iw, ih = im.size
            dh, dw = fh, fh * iw / ih
            if dw > fw:
                dw, dh = fw, fw * ih / iw
            s.shapes.add_picture(str(img), Inches(fx + (fw - dw) / 2), Inches(y + 0.08 + (fh - dh) / 2),
                                 Inches(dw), Inches(dh))
        else:
            if img is not None:
                sys.exit(f"{_ctx_prefix()} [generate_ppt] 公式图片不存在: {img}")
            text_fallback += 1
            add_text(s, fx, y + 0.1, fw, fh, [[(f.get("formula", ""), 17, False, NAVY)]],
                     anchor=MSO_ANCHOR.MIDDLE, wrap=True)
        if f.get("symbols"):
            add_text(s, fx, y + h * 0.6, 9.25 - fx, h * 0.36,
                     [[("符号　", 9.5, True, BLUE), (f["symbols"], 9.5, False, GRAY)]],
                     anchor=MSO_ANCHOR.TOP, line_spacing=1.1)
    if text_fallback:
        print(f"[公式提示] 本页 {text_fallback} 条公式按纯文本渲染；含分式/积分/求和等结构时"
              f"请用 render_formula.py 预渲染为PNG，在 formulas[].image 中引用")
    if data.get("image"):
        warn("image_ratio", "formulas 页的页级 image 字段无效（公式图请写在 formulas[].image），已被忽略")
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


# ---------- 生成后检查 ----------
def scan_slide_glyphs(slide, page_no):
    """检查页面上中文字体（思源黑体类/微软雅黑兜底）可能缺字形的字符。"""
    texts = []
    for sh in slide.shapes:
        if sh.has_text_frame:
            texts.append(sh.text_frame.text)
        if getattr(sh, "has_table", False) and sh.has_table:
            for row in sh.table.rows:
                for cell in row.cells:
                    texts.append(cell.text)
    hits = {}
    for t in texts:
        for ch in t:
            if ch.strip() and glyph_notes(ch):
                hits.setdefault(ch, glyph_notes(ch))
    if hits:
        _ISSUES["glyph"] += 1
        detail = "；".join(f"「{ch}」{note}" for ch, note in list(hits.items())[:6])
        print(f"[第{page_no:02d}页] [字形警告] {detail}")
        for ch in hits:
            _GLYPH_HITS.append((page_no, ch, hits[ch]))


def validate_outline(data, base):
    """生成前整体校验：图片路径、页型、论文类型路由。返回(错误, 提示)。"""
    errs, warns = [], []
    toc = bool(data.get("toc"))
    start = 3 if toc else 2
    slides = data.get("slides", [])

    def chk(img, page, kind, where):
        if img and not (base / img).is_file():
            errs.append(f"第{page:02d}页（{kind}）{where}图片不存在：{img}")

    for i, d in enumerate(slides):
        page = start + i
        t = d.get("type", "?")
        title = d.get("title") or d.get("kicker") or ""
        if t not in BUILDERS:
            errs.append(f"第{page:02d}页（{title}）未知页型：{t}")
            continue
        if t == "figure":
            chk(d.get("image"), page, t, "配图")
        elif t == "table":
            chk(d.get("image"), page, t, "表格图")
            if not d.get("image") and d.get("rows") is None:
                warns.append(f"第{page:02d}页（table）既无 image 也无 rows，将渲染占位框")
        elif t == "two_figures":
            for j, f in enumerate(d.get("figures") or []):
                chk(f.get("image"), page, t, f"figures[{j}] ")
        elif t == "formulas":
            for j, f in enumerate(d.get("formulas") or []):
                chk(f.get("image"), page, t, f"formulas[{j}] ")

    ptype = str((data.get("meta") or {}).get("paper_type", "method")).lower()
    has_formula = any(d.get("type") == "formulas" for d in slides)
    if ptype in ("method", "方法", "方法类") and not has_formula:
        warns.append("论文类型为 method，但大纲缺少 formulas 关键公式页（方法类论文必备）")
    if ptype not in ("method", "方法", "方法类") and has_formula:
        warns.append(f"论文类型为 {ptype}，却包含 formulas 页；若非核心公式请删除，避免硬凑")
    return errs, warns


def export_script(entries, out_path):
    lines = ["# 讲者脚本（逐页口播稿）", "",
             "> 由 outline.json 的 speech / note / guide 自动汇总；未填写备注的页面单独标出，便于补齐。", ""]
    for page, title, note in entries:
        lines.append(f"## 第{page:02d}页　{title or '（无标题）'}")
        lines.append("")
        lines.append(note.strip() if note.strip() else "（未填写演讲备注）")
        lines.append("")
    out_path.write_text("\n".join(lines), encoding="utf-8")


# ---------- 主流程 ----------
BUILDERS = {
    "section": lambda prs, d, n, base: slide_section(prs, d),
    "text": lambda prs, d, n, base: slide_text(prs, d, n),
    "figure": lambda prs, d, n, base: slide_figure(prs, d, n, base),
    "two_figures": lambda prs, d, n, base: slide_two_figures(prs, d, n, base),
    "flow": lambda prs, d, n, base: slide_flow(prs, d, n),
    "formulas": lambda prs, d, n, base: slide_formulas(prs, d, n, base),
    "columns": lambda prs, d, n, base: slide_columns(prs, d, n),
    "cards": lambda prs, d, n, base: slide_cards(prs, d, n),
    "table": lambda prs, d, n, base: slide_table(prs, d, n, base),
}


def main():
    ap = argparse.ArgumentParser(description="按大纲生成蓝条白底汇报PPT")
    ap.add_argument("--outline", required=True, help="outline.json 路径")
    ap.add_argument("--out", required=True, help="输出 pptx 路径")
    ap.add_argument("--no-script", action="store_true", help="不输出讲者脚本文档")
    ap.add_argument("--strict-glyph", action="store_true", help="发现可疑字形时直接报错退出")
    ap.add_argument("--font-cjk", help="强制指定中文字体名，默认自动检测思源黑体类")
    ap.add_argument("--font-latin", help="强制指定西文字体名，默认Arial（可改Helvetica/Times New Roman）")
    args = ap.parse_args()

    outline_path = Path(args.outline)
    if not outline_path.is_file():
        sys.exit(f"找不到大纲: {outline_path}")
    data = json.loads(outline_path.read_text(encoding="utf-8"))
    base = outline_path.parent

    fonts = (data.get("meta") or {}).get("fonts") or {}
    detect_fonts(cjk=args.font_cjk or fonts.get("cjk"), latin=args.font_latin or fonts.get("latin"))
    print(f"字体：中文 {CJK_FONT} / 西文 {LATIN_FONT}")

    errs, warns = validate_outline(data, base)
    for w in warns:
        print(f"[大纲提示] {w}")
    if errs:
        print("[大纲错误] 以下问题会导致生成失败，请先修正 outline.json：")
        for e in errs:
            print(f"  - {e}")
        sys.exit(1)

    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)

    entries = []

    _CTX.update(page=1, title="封面")
    slide_cover(prs, data.get("meta", {}))
    meta_note = compose_note(data.get("meta", {}))
    entries.append((1, "封面", meta_note))

    page_no = 2
    if data.get("toc"):
        _CTX.update(page=2, title="目录")
        slide_toc(prs, data["toc"])
        entries.append((2, "目录", ""))
        page_no = 3

    for i, d in enumerate(data.get("slides", [])):
        t = d.get("type")
        _CTX.update(page=page_no, title=d.get("title") or d.get("kicker") or "")
        BUILDERS[t](prs, d, page_no, base)
        entries.append((page_no, _CTX["title"], compose_note(d)))
        page_no += 1

    _CTX.update(page=page_no, title="结束页")
    slide_ending(prs, data.get("ending", {}))
    entries.append((page_no, data.get("ending", {}).get("title", "结束页"),
                    compose_note(data.get("ending", {}))))

    for idx, slide in enumerate(prs.slides, 1):
        scan_slide_glyphs(slide, idx)

    if args.strict_glyph and _ISSUES["glyph"]:
        print(f"[字形错误] --strict-glyph 已开启，存在 {CJK_FONT} 可能缺字形的字符，已中止保存。")
        sys.exit(2)

    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(out)

    if not args.no_script:
        script_path = out.with_name(out.stem + "_讲者脚本.md")
        export_script(entries, script_path)
        missing = [str(p) for p, _, n in entries if not n.strip()]
        print(f"已生成讲者脚本: {script_path}")
        if missing:
            print(f"[讲者脚本] 以下页面未填写演讲备注: {'、'.join(missing)}")

    print(f"已生成 {len(prs.slides._sldIdLst)} 页PPT -> {out}")
    print(f"自检汇总：文本溢出 {_ISSUES['overflow']} 处、图片比例 {_ISSUES['image_ratio']} 处、"
          f"可疑字形 {_ISSUES['glyph']} 页")


if __name__ == "__main__":
    main()