#!/usr/bin/env python3
"""redraw_table.py — 长表精简重绘为主题配色示意图。

两种模式：
  1. PDF模式：pdfplumber 抽取指定页的表格，保留前N行M列重绘
       python redraw_table.py --pdf paper.pdf --page 5 --table-index 0 --max-rows 8 --out table2_对比精简.png
  2. CSV模式：PDF表格无边框抽取失败时，手动导出CSV后重绘
       python redraw_table.py --csv core.csv --out table2_对比精简.png

画布比例默认压到2.4以内（--max-ratio 可调），扁表自动加高，避免投影上下大留白；
字号按行高自适应，运行后会打印投影等效字号，小于10pt会提醒精简。

图注由Agent在PPT/报告中注明「已精简，原表见论文 Table X」。
"""
import argparse
import csv
import sys
from pathlib import Path

NAVY = "#02406C"
BLUE = "#4E86C3"
LIGHT = "#EAF2FB"
TEXT = "#333333"


def load_from_pdf(pdf, page_no, table_index):
    try:
        import pdfplumber
    except ImportError:
        sys.exit("缺少依赖 pdfplumber，请先执行: python -m pip install pdfplumber")
    with pdfplumber.open(pdf) as doc:
        if page_no < 1 or page_no > len(doc.pages):
            sys.exit(f"页码超出范围，共 {len(doc.pages)} 页")
        tables = doc.pages[page_no - 1].extract_tables()
    if not tables:
        sys.exit(f"第 {page_no} 页未检测到带框线表格；可改用 --csv 模式手动重绘")
    if table_index >= len(tables):
        sys.exit(f"该页只有 {len(tables)} 个表格，table-index 应为 0~{len(tables) - 1}")
    return tables[table_index]


def load_from_csv(csv_path):
    with open(csv_path, newline="", encoding="utf-8-sig") as f:
        rows = [r for r in csv.reader(f) if any(c.strip() for c in r)]
    if not rows:
        sys.exit(f"CSV为空: {csv_path}")
    return rows


def trim(rows, max_rows, max_cols):
    rows = [[("" if c is None else str(c)) for c in r[:max_cols]] for r in rows]
    n_cols = max(len(r) for r in rows)
    rows = [r + [""] * (n_cols - len(r)) for r in rows]
    if len(rows) > max_rows:
        rows = rows[: max_rows - 1] + [["…"] + [""] * (n_cols - 1)] + [rows[-1]]
    return rows


def draw(rows, out_path, title, max_ratio=2.4, font_size=None):
    """按16:9版心比例重绘表格，返回(画布宽in, 字号pt)供估算投影字号。"""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    plt.rcParams["font.sans-serif"] = ["Source Han Sans CN", "Source Han Sans SC", "思源黑体 CN",
                                       "思源黑体 SC", "Noto Sans CJK SC", "Noto Sans SC",
                                       "PingFang SC", "Hiragino Sans GB",
                                       "Microsoft YaHei", "SimHei", "WenQuanYi Micro Hei"]
    plt.rcParams["axes.unicode_minus"] = False

    n_rows, n_cols = len(rows), max(len(r) for r in rows)
    fig_w = min(2.2 + n_cols * 1.9, 16)
    fig_h = 0.9 + n_rows * 0.62
    # 扁表强制加高：把画布比例压到版心附近，避免投到16:9页面后上下大留白
    if fig_w / fig_h > max_ratio:
        fig_h = fig_w / max_ratio
    fs = font_size or max(9.0, min(18.0, (fig_h - 0.9) / n_rows * 72 * 0.42))

    fig, ax = plt.subplots(figsize=(fig_w, fig_h), dpi=150)
    ax.axis("off")

    table = ax.table(
        cellText=[[c if c is not None else "" for c in r] + [""] * (n_cols - len(r)) for r in rows[1:]],
        colLabels=rows[0],
        cellLoc="center",
        loc="center",
    )
    table.auto_set_font_size(False)
    table.set_fontsize(fs)
    table.scale(1, 1.55)

    for (r, c), cell in table.get_celld().items():
        cell.set_edgecolor(BLUE)
        cell.set_linewidth(0.8)
        if r == 0:
            cell.set_facecolor(NAVY)
            cell.set_text_props(color="white", fontweight="bold")
        elif r % 2 == 0:
            cell.set_facecolor(LIGHT)
            cell.set_text_props(color=TEXT)
        else:
            cell.set_facecolor("white")
            cell.set_text_props(color=TEXT)

    if title:
        ax.set_title(title, fontsize=13, fontweight="bold", color=NAVY, pad=12)
    fig.tight_layout()
    fig.savefig(out_path, dpi=150, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return fig_w, fs


def main():
    ap = argparse.ArgumentParser(description="表格精简重绘")
    ap.add_argument("--pdf", help="论文PDF路径（pdf模式）")
    ap.add_argument("--csv", help="CSV路径（csv模式）")
    ap.add_argument("--page", type=int, default=1, help="PDF页码，从1起")
    ap.add_argument("--table-index", type=int, default=0, help="该页第几个表格，从0起")
    ap.add_argument("--max-rows", type=int, default=8, help="最多保留行数（含表头）")
    ap.add_argument("--max-cols", type=int, default=6, help="最多保留列数")
    ap.add_argument("--title", default="", help="图标题，可注明『精简版』")
    ap.add_argument("--max-ratio", type=float, default=2.4,
                    help="画布最大宽高比，默认2.4；扁表会自动加高避免投影留白")
    ap.add_argument("--font-size", type=float, default=None,
                    help="单元格字号pt，默认按行高自适应（9~18）")
    ap.add_argument("--out", required=True, help="输出PNG路径")
    args = ap.parse_args()

    if bool(args.pdf) == bool(args.csv):
        sys.exit("请二选一：--pdf 或 --csv")
    if args.csv:
        rows = load_from_csv(args.csv)
    else:
        if not Path(args.pdf).is_file():
            sys.exit(f"找不到PDF: {args.pdf}")
        rows = load_from_pdf(args.pdf, args.page, args.table_index)

    rows = trim(rows, args.max_rows, args.max_cols)
    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    fig_w, fs = draw(rows, out_path, args.title, args.max_ratio, args.font_size)
    eff = fs * 8.4 / fig_w  # 放入16:9页面约8.4in宽的版心后的等效字号
    print(f"已重绘 {len(rows)} 行表格 -> {out_path}（画布宽 {fig_w:.1f}in，字号 {fs:.1f}pt，"
          f"投影等效约 {eff:.1f}pt）")
    if eff < 10:
        print("[提醒] 投影等效字号小于10pt，可能看不清：请减少列数、精简行数或拆成两页")


if __name__ == "__main__":
    main()
