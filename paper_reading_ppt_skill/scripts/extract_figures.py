#!/usr/bin/env python3
"""extract_figures.py — 阶段三图文提取。

按页渲染论文PDF，检测位图与矢量图区域并裁剪导出，
自动区分「图 / 疑似表格 / 疑似正文误报」并写入 figures_index.md 清单。

分类依据（按优先级）：
  1. 区域下方题注以 Fig/图/Scheme 开头 → figure
  2. 区域上方题注以 Table/表 开头     → table（表题注通常在表上方）
  3. 与 page.find_tables() 表格框重叠≥45% → table
  4. 区域内文本密集且无题注           → text（正文误报，默认丢弃）

用法:
    python extract_figures.py <paper.pdf> -o paper_workspace/<简称>/figures [--dpi 200] [--pages 1-6]
                              [--skip-tables] [--keep-text]
"""
import argparse
import re
import sys
from pathlib import Path

try:
    import fitz  # PyMuPDF
except ImportError:
    sys.exit("缺少依赖 PyMuPDF，请先执行: python -m pip install pymupdf")

try:
    from PIL import Image
except ImportError:
    Image = None  # 题注锚点定位的内容检测需要 Pillow，缺失时退化为整带裁剪

CAPTION_PAT = re.compile(r"^\s*((?:Fig(?:ure)?|图|Table|表|Scheme|方案)\s*\.?\s*\d+)", re.IGNORECASE)


def _tag_kind(caption):
    """从题注行判断 figure/table；非题注返回 None。"""
    m = CAPTION_PAT.match(caption or "")
    if not m:
        return None
    tag = m.group(1).strip().lower()
    return "table" if tag.startswith(("tab", "表")) else "figure"


def _caption_in_band(page, rect, y_lo, y_hi):
    """在纵向区间 [y_lo, y_hi] 内寻找 Fig/Table 题注行，返回归一化文本。"""
    band = fitz.Rect(rect.x0 - 5, y_lo, rect.x1 + 5, y_hi)
    band &= page.rect
    if band.is_empty:
        return ""
    text = page.get_text("text", clip=band)
    for ln in text.splitlines():
        if CAPTION_PAT.match(ln):
            return re.sub(r"\s+", " ", ln.strip())[:120]
    return ""


def caption_below(page, rect, max_dy=60):
    return _caption_in_band(page, rect, rect.y1 - 2, rect.y1 + max_dy)


def caption_above(page, rect, max_dy=60):
    return _caption_in_band(page, rect, rect.y0 - max_dy, rect.y0 + 4)


def table_bboxes(page):
    """用 PyMuPDF 自带表格检测返回该页表格bbox列表（旧版本或失败时返回空）。"""
    try:
        tf = page.find_tables()
        return [fitz.Rect(t.bbox) for t in tf.tables]
    except Exception:
        return []


def overlap_frac(rect, boxes):
    """rect 被boxes覆盖的面积比例。"""
    if not boxes:
        return 0.0
    area = rect.get_area()
    if area <= 0:
        return 0.0
    cov = sum((rect & b).get_area() for b in boxes if rect.intersects(b))
    return min(cov / area, 1.0)


def raster_regions(page, min_area=12000):
    """位图区域：get_image_info 返回页面上实际渲染的bbox。"""
    regions = []
    for info in page.get_image_info(xrefs=True):
        bbox = fitz.Rect(info["bbox"])
        if bbox.is_valid and bbox.get_area() >= min_area and bbox.width > 40 and bbox.height > 40:
            regions.append(bbox)
    return regions


def vector_regions(page, min_area=25000):
    """矢量图区域：聚类绘图对象（图表多为矢量线条）。"""
    try:
        clusters = page.cluster_drawings(x_tolerance=15, y_tolerance=15)
    except TypeError:
        clusters = page.cluster_drawings()
    regions = []
    for r in clusters:
        r = fitz.Rect(r)
        if r.is_valid and r.get_area() >= min_area and r.width > 80 and r.height > 60:
            # 排除几乎整页的文本框误报（宽高都接近页面的跳过，由整页兜底处理）
            if r.width > page.rect.width * 0.98 and r.height > page.rect.height * 0.9:
                continue
            regions.append(r)
    return regions


def merge_regions(regions):
    """合并相互重叠的区域。"""
    merged = []
    for r in sorted(regions, key=lambda x: (x.y0, x.x0)):
        hit = None
        for i, m in enumerate(merged):
            if r.intersects(m):
                hit = i
                break
        if hit is None:
            merged.append(fitz.Rect(r))
        else:
            merged[hit] = merged[hit] | r
    return merged


# ---------- 题注锚点定位（预案固化：修「切片 / 漏检 / 裁偏」三类失效） ----------
def caption_anchors(page):
    """按题注文字坐标定位页内全部 Fig/Table 题注行。返回 [(rect, kind, text)]。"""
    out = []
    for block in page.get_text("dict")["blocks"]:
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            text = "".join(sp["text"] for sp in line.get("spans", [])).strip()
            if not (4 <= len(text) <= 220):
                continue
            if CAPTION_PAT.match(text):
                out.append((fitz.Rect(line["bbox"]), _tag_kind(text),
                            re.sub(r"\s+", " ", text)[:120]))
    return sorted(out, key=lambda a: (a[0].y0, a[0].x0))


def band_for_anchor(page, cap_rect, kind, anchors):
    """题注 -> 搜索带：figure 题注在图下方（带在上方），table 题注在表上方（带在下方）；
    横向按题注宽度推断跨栏/左栏/右栏，纵向以上下相邻同栏题注为界。"""
    pw, ph = page.rect.width, page.rect.height
    mx = pw * 0.06
    cx = (cap_rect.x0 + cap_rect.x1) / 2
    cap_w = cap_rect.x1 - cap_rect.x0
    if cap_w > pw * 0.55:
        x0, x1 = mx, pw - mx
    elif cx < pw / 2:
        x0, x1 = mx, pw * 0.52
    else:
        x0, x1 = pw * 0.48, pw - mx
    if kind == "figure":
        y0, y1 = 0.055 * ph, cap_rect.y0 - 1
        for r, _, _ in anchors:
            if r is cap_rect or not (r.x0 < x1 and r.x1 > x0):
                continue
            if r.y1 <= cap_rect.y0 - 4 and r.y1 > y0:
                y0 = r.y1 + 2
    else:
        y0, y1 = cap_rect.y1 + 1, 0.965 * ph
        for r, _, _ in anchors:
            if r is cap_rect or not (r.x0 < x1 and r.x1 > x0):
                continue
            if r.y0 >= cap_rect.y1 + 4 and r.y0 < y1:
                y1 = r.y0 - 2
    return fitz.Rect(x0, y0, x1, y1)


def content_bbox(page, band, dpi=150):
    """渲染搜索带，返回非白像素内容bbox（PDF坐标）。无内容返回 None。"""
    clip = band & page.rect
    if clip.is_empty or clip.width < 30 or clip.height < 20:
        return None
    z = dpi / 72.0
    pix = page.get_pixmap(matrix=fitz.Matrix(z, z), clip=clip, alpha=False)
    if Image is None:
        return clip
    im = Image.frombytes("RGB", (pix.width, pix.height), pix.samples).convert("L")
    bb = im.point(lambda v: 255 if v < 243 else 0).getbbox()
    if not bb:
        return None
    sx, sy = clip.width / pix.width, clip.height / pix.height
    return fitz.Rect(clip.x0 + bb[0] * sx, clip.y0 + bb[1] * sy,
                     clip.x0 + bb[2] * sx, clip.y0 + bb[3] * sy) & clip


def dedup_regions(items):
    """[(rect, kind, cap)] 两两重叠比例高时合并（锚点区与残余聚类碎片）。"""
    out = []
    for rect, kind, cap in sorted(items, key=lambda t: (t[0].y0, t[0].x0)):
        hit = None
        for j, (r2, k2, c2) in enumerate(out):
            if (rect & r2).get_area() > 0.45 * min(rect.get_area(), r2.get_area()):
                hit = j
                break
        if hit is None:
            out.append((rect, kind, cap))
        else:
            r2, k2, c2 = out[hit]
            out[hit] = (r2 | rect, k2 if k2 != "unknown" else kind, cap or c2)
    return out


def classify(page, rect, tboxes):
    """区域分类。返回 (类型, 题注)。

    类型: figure / table / text(正文误报) / unknown
    """
    cap_b = caption_below(page, rect)
    cap_a = caption_above(page, rect)
    kind_b, kind_a = _tag_kind(cap_b), _tag_kind(cap_a)
    if kind_b == "figure":
        return "figure", cap_b
    if kind_a == "table":
        return "table", cap_a
    if kind_b == "table":
        return "table", cap_b
    if overlap_frac(rect, tboxes) >= 0.45:
        return "table", (cap_a or cap_b)
    # 无题注且文本密集 → 正文/表格碎片误报
    n_chars = len(re.sub(r"\s", "", page.get_text("text", clip=rect)))
    if n_chars >= 400:
        return "text", ""
    return "unknown", (cap_a or cap_b)


def main():
    ap = argparse.ArgumentParser(description="论文图件批量提取（自动区分图/表格）")
    ap.add_argument("pdf", help="论文PDF路径")
    ap.add_argument("-o", "--out", required=True, help="输出目录 figures/")
    ap.add_argument("--dpi", type=int, default=200, help="渲染DPI，默认200")
    ap.add_argument("--pages", default="", help="页范围如 1-6，默认全部")
    ap.add_argument("--skip-tables", action="store_true",
                    help="不导出疑似表格区域（默认导出并在清单中标记，供人工复核）")
    ap.add_argument("--keep-text", action="store_true",
                    help="保留疑似正文误报区域（默认直接丢弃）")
    ap.add_argument("--no-anchor", action="store_true",
                    help="关闭题注锚点定位（默认开启：按Fig/Table题注坐标圈定图区域，修复切片/漏检/裁偏）")
    args = ap.parse_args()

    pdf_path = Path(args.pdf)
    if not pdf_path.is_file():
        sys.exit(f"找不到PDF: {pdf_path}")
    out_dir = Path(args.out)
    out_dir.mkdir(parents=True, exist_ok=True)

    doc = fitz.open(pdf_path)
    pages = range(doc.page_count)
    if args.pages:
        pages = re_match_pages(args.pages, doc.page_count)

    zoom = args.dpi / 72.0
    mat = fitz.Matrix(zoom, zoom)
    index_rows, count = [], 0
    stats = {"figure": 0, "table": 0, "unknown": 0, "text": 0}

    for pno in pages:
        page = doc[pno]
        tboxes = table_bboxes(page)
        anchors = [] if args.no_anchor else caption_anchors(page)
        clusters = merge_regions(raster_regions(page) + vector_regions(page))
        used = [False] * len(clusters)
        final = []  # (rect, kind, cap)

        # 1) 题注锚点驱动：按题注坐标圈定区域（修切片/漏检/裁偏）
        for cap_rect, kind, text in anchors:
            band = band_for_anchor(page, cap_rect, kind, anchors)
            bbox = content_bbox(page, band)
            if bbox is None or bbox.get_area() < 8000 or bbox.width < 50 or bbox.height < 30:
                continue  # 锚点周围无实质内容（多为正文引用误抓）→ 丢弃
            for i, rg in enumerate(clusters):
                if used[i]:
                    continue
                inter = (bbox & rg).get_area()
                in_band = (rg & band).get_area()
                if inter > 0.35 * min(rg.get_area(), bbox.get_area()) or in_band > 0.6 * rg.get_area():
                    bbox = bbox | rg  # 吸收带内聚类碎片（含被切断的图块）
                    used[i] = True
            final.append((bbox, kind, text))

        # 2) 剩余聚类区域走原分类（无题注示意图、icon 群等）
        for i, rg in enumerate(clusters):
            if not used[i]:
                k, cap = classify(page, rg, tboxes)
                final.append((rg, k, cap))

        # 3) 去重合并后按版面顺序导出
        for i, (rect, kind, cap) in enumerate(dedup_regions(final), 1):
            if kind == "text" and not args.keep_text:
                stats["text"] += 1
                continue
            if kind == "table" and args.skip_tables:
                stats["table"] += 1
                continue
            count += 1
            stats[kind] += 1
            clip = rect & page.rect
            pix = page.get_pixmap(matrix=mat, clip=clip, alpha=False)
            suffix = "_table" if kind == "table" else ""
            fname = f"p{pno + 1:02d}_{i}{suffix}.png"
            pix.save(out_dir / fname)
            index_rows.append((fname, pno + 1, kind, pix.width, pix.height, cap))

    # 生成清单
    lines = [
        "# 图件清单（figures_index）",
        "",
        "> 使用说明：先看「类型」列——`疑似表格` 建议删除，正文真表格请用 redraw_table.py 重绘；",
        "> 为每张图补一句不超过30字的说明，记录论文图编号，",
        "> 然后把文件重命名为 `fig3_收敛曲线.png` 格式并同步更新本表。",
        "",
        "| 文件 | 页码 | 类型 | 尺寸px | 推测题注 | 论文图编号 | 说明(≤30字) |",
        "|---|---|---|---|---|---|---|",
    ]
    kind_label = {"figure": "图", "table": "疑似表格", "unknown": "待人工复核"}
    for fname, pno, kind, w, h, cap in index_rows:
        guess = cap[:40] if cap else ""
        lines.append(f"| {fname} | {pno} | {kind_label.get(kind, kind)} | {w}x{h} | {guess} |  |  |")
    if not index_rows:
        lines.append("| （未检测到图区域，可调低 --min 面积或改用整页截图） | | | | | | |")
    (out_dir / "figures_index.md").write_text("\n".join(lines) + "\n", encoding="utf-8")
    doc.close()

    tables_saved = [r[0] for r in index_rows if r[2] == "table"]
    print(f"提取 {count} 个区域 -> {out_dir}（图 {stats['figure']}、疑似表格 {stats['table']}、"
          f"待复核 {stats['unknown']}），丢弃正文误报 {stats['text']} 个")
    print(f"清单: figures_index.md")
    if tables_saved:
        print(f"[复核提示] 以下疑似表格，请人工确认删除或用 redraw_table.py 重绘: {', '.join(tables_saved)}")


def re_match_pages(spec, total):
    pages = set()
    for part in spec.split(","):
        if "-" in part:
            a, b = part.split("-")
            pages.update(range(max(0, int(a) - 1), min(total, int(b))))
        else:
            pages.add(int(part) - 1)
    return sorted(p for p in pages if 0 <= p < total)


if __name__ == "__main__":
    main()
