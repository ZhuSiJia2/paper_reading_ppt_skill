#!/usr/bin/env python3
"""extract_figures.py — 阶段三图文提取。

按页渲染论文PDF，检测位图与矢量图区域并裁剪导出，
生成 figures_index.md 清单（说明列留空，由Agent补写≤30字说明后重命名）。

用法:
    python extract_figures.py <paper.pdf> -o paper_workspace/<简称>/figures [--dpi 200] [--pages 1-6]
"""
import argparse
import re
import sys
from pathlib import Path

try:
    import fitz
except ImportError:
    sys.exit("缺少依赖 PyMuPDF，请先执行: python -m pip install pymupdf")

CAPTION_PAT = re.compile(r"^\s*((?:Fig(?:ure)?|图|Table|表|Scheme)\s*\.?\s*\d+)", re.IGNORECASE)


def page_caption_below(page, rect, max_dy=60):
    """在图区域下方 max_dy 磅内寻找 Fig/Table 题注文本行。"""
    words = page.get_text("text", clip=fitz.Rect(rect.x0, rect.y1 - 2, rect.x1, rect.y1 + max_dy))
    for ln in words.splitlines():
        m = CAPTION_PAT.match(ln)
        if m:
            return re.sub(r"\s+", " ", ln.strip())[:100]
    return ""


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


def main():
    ap = argparse.ArgumentParser(description="论文图件批量提取")
    ap.add_argument("pdf", help="论文PDF路径")
    ap.add_argument("-o", "--out", required=True, help="输出目录 figures/")
    ap.add_argument("--dpi", type=int, default=200, help="渲染DPI，默认200")
    ap.add_argument("--pages", default="", help="页范围如 1-6，默认全部")
    args = ap.parse_args()

    pdf_path = Path(args.pdf)
    if not pdf_path.is_file():
        sys.exit(f"找不到PDF: {pdf_path}")
    out_dir = Path(args.out)
    out_dir.mkdir(parents=True, exist_ok=True)

    doc = fitz.open(pdf_path)
    pages = range(doc.page_count)
    if args.pages:
        m = re_match_pages(args.pages, doc.page_count)
        pages = m

    zoom = args.dpi / 72.0
    mat = fitz.Matrix(zoom, zoom)
    index_rows, count = [], 0

    for pno in pages:
        page = doc[pno]
        regions = merge_regions(raster_regions(page) + vector_regions(page))
        for i, rect in enumerate(regions, 1):
            count += 1
            clip = rect & page.rect
            pix = page.get_pixmap(matrix=mat, clip=clip, alpha=False)
            fname = f"p{pno + 1:02d}_{i}.png"
            pix.save(out_dir / fname)
            cap = page_caption_below(page, rect)
            index_rows.append((fname, pno + 1, pix.width, pix.height, cap))

    # 生成清单
    lines = [
        "# 图件清单（figures_index）",
        "",
        "> 使用说明：为每张图补一句不超过30字的说明，记录论文图编号，",
        "> 然后把文件重命名为 `fig3_收敛曲线.png` 格式并同步更新本表。",
        "",
        "| 文件 | 页码 | 尺寸px | 推测题注 | 论文图编号 | 说明(≤30字) |",
        "|---|---|---|---|---|---|",
    ]
    for fname, pno, w, h, cap in index_rows:
        guess = cap[:40] if cap else ""
        lines.append(f"| {fname} | {pno} | {w}x{h} | {guess} |  |  |")
    if not index_rows:
        lines.append("| （未检测到图区域，可调低 --min 面积或改用整页截图） | | | | | |")
    (out_dir / "figures_index.md").write_text("\n".join(lines) + "\n", encoding="utf-8")
    doc.close()
    print(f"提取 {count} 个图区域 -> {out_dir}，清单: figures_index.md")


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
