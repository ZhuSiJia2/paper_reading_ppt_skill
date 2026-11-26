#!/usr/bin/env python3
"""screen_paper.py — 阶段一初筛素材抽取。

从论文PDF中抽取标题、摘要、章节标题、图表题注、代码/数据链接，
生成初筛草稿markdown，供Agent补全评分后写入 screening.md。

用法:
    python screen_paper.py <paper.pdf> -o paper_workspace/<简称>/screening_draft.md
"""
import argparse
import re
import sys
from pathlib import Path

try:
    import fitz  # PyMuPDF
except ImportError:
    sys.exit("缺少依赖 PyMuPDF，请先执行: python -m pip install pymupdf")

LINK_PAT = re.compile(
    r"(https?://[^\s\)\]>]+|www\.[^\s\)\]>]+|"
    r"(?:github\.com|gitlab\.com|zenodo\.org|dataverse\.[\w.]+|osf\.io)/[\w\-./]+)",
    re.IGNORECASE,
)
FIG_PAT = re.compile(r"^\s*((?:Fig(?:ure)?|图|Table|表|Scheme|方案)\s*\.?\s*\d+)[\.::]?\s*(.{0,120})", re.IGNORECASE)
HEAD_MAX_WORDS = 16


def extract(pdf_path: Path):
    doc = fitz.open(pdf_path)
    pages_text = [page.get_text("text") for page in doc]
    full = "\n".join(pages_text)

    # 标题：第一页中字号最大的文本行
    page0 = doc[0]
    title, best_size = "", 0.0
    for block in page0.get_text("dict")["blocks"]:
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            text = "".join(sp["text"] for sp in line.get("spans", [])).strip()
            size = max((sp["size"] for sp in line.get("spans", [])), default=0.0)
            if size > best_size and 10 < len(text) < 300 and not text.startswith("http"):
                title, best_size = re.sub(r"\s+", " ", text), size

    # 摘要：Abstract 到 Keywords/Introduction 之间
    m = re.search(r"(?is)abstract\b[\s:\.]*(.{100,5000}?)((?:keywords?|key words|index terms|1[\s\.]*introduction)|\Z)", full)
    abstract = re.sub(r"\s+", " ", m.group(1)).strip() if m else ""

    # 章节标题：编号行 或 全大写行
    headings = []
    for ln in full.splitlines():
        ln = ln.strip()
        if not (3 <= len(ln) <= 120):
            continue
        if re.match(r"^(?:\d+\.?\d*\.?\s+\S|[IVX]+\.\s+\S)", ln) and not re.match(r"^\d+\.\s*$", ln):
            if len(ln.split()) <= HEAD_MAX_WORDS:
                headings.append(ln)
        elif ln.isupper() and 8 <= len(ln) <= 60 and ln.isalpha() is False and sum(c.isalpha() for c in ln) > 4:
            headings.append(ln)

    # 图表题注
    figures, tables = [], []
    for ln in full.splitlines():
        m2 = FIG_PAT.match(ln)
        if m2:
            tag = m2.group(1).strip()
            item = f"{tag}: {re.sub(r'\s+', ' ', m2.group(2)).strip()}"
            (tables if tag.lower().startswith(("tab", "表")) else figures).append(item)

    # 代码/数据链接
    links = sorted(set(LINK_PAT.findall(full)))

    meta = {"pages": doc.page_count}
    doc.close()
    return title, abstract, headings, figures, tables, links, meta, pages_text


def build_md(title, abstract, headings, figures, tables, links, meta, pages_text) -> str:
    lines = [
        f"# 《{title or '未识别标题'}》初筛草稿",
        "",
        f"> 自动抽取自 {meta['pages']} 页PDF，由 paper-reading-ppt/skills 生成，评分与建议请人工补全。",
        "",
        "## 标题",
        title or "未知",
        "",
        "## 摘要",
        abstract or "未识别到 Abstract 段落，请手动摘录。",
        "",
        "## 章节结构（前30条）",
    ]
    lines += [f"- {h}" for h in headings[:30]] or ["- 未知"]
    lines += ["", "## 图题注（前20条）"]
    lines += [f"- {f}" for f in figures[:20]] or ["- 未识别"]
    lines += ["", "## 表题注（前10条）"]
    lines += [f"- {t}" for t in tables[:10]] or ["- 未识别"]
    lines += ["", "## 代码 / 数据链接"]
    if links:
        lines += [f"- {l}" for l in links[:15]]
    else:
        lines += ["- 论文全文未提供任何链接（可复现性评分参考：记1分）"]
    lines += [
        "",
        "## 待人工补全（按 references/scoring_rubric.md 评分）",
        "| 维度 | 分数(1-5) | 依据 |",
        "|---|---|---|",
        "| 文章类型 |  |  |",
        "| 可复现性 |  |  |",
        "| 新颖性 |  |  |",
        "| 学术影响力 |  |  |",
        "",
    ]
    return "\n".join(lines)


def main():
    ap = argparse.ArgumentParser(description="论文初筛素材抽取")
    ap.add_argument("pdf", help="论文PDF路径")
    ap.add_argument("-o", "--out", required=True, help="输出markdown路径")
    args = ap.parse_args()

    pdf_path = Path(args.pdf)
    if not pdf_path.is_file():
        sys.exit(f"找不到PDF: {pdf_path}")
    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    result = extract(pdf_path)
    out_path.write_text(build_md(*result), encoding="utf-8")
    print(f"已生成初筛草稿: {out_path}")


if __name__ == "__main__":
    main()
