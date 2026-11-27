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

# 页眉/水印/版权等垃圾行：不应参与标题竞选
JUNK_PAT = re.compile(
    r"(?i)^(arxiv[:\s.]|doi[:\s.]|https?://|www\.|proceedings\b|copyright|©|"
    r"licensed under|creative commons|open access|research article|review article|"
    r"original article|preprint|under review|manuscript|received|accepted|published|"
    r"submitted to|conference paper|journal of|vol\.|no\.)"
)
DATE_PAT = re.compile(
    r"^\d{1,2}\s*(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\s*\d{4}$|"
    r"^(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\s*\d{1,2},?\s*\d{4}$|"
    r"^\d+\s*$",
    re.IGNORECASE,
)
# 参考文献章节标题（整行匹配，命中后停止收集章节，防止文献条目混入）
REF_HEAD_PAT = re.compile(
    r"^(?:\d+\.?\s*)?(references?|bibliography|works cited|literature cited|参考文献)\s*[:\.]?\s*$",
    re.IGNORECASE,
)


def extract_title(page0, meta_title=""):
    """标题识别（对arXiv双栏版兼容）：

    1. 只取水平文字（跳过arXiv左侧竖排水印）；
    2. 过滤页眉/水印/日期等垃圾行；
    3. 取上部60%区域中字号最大的一组行，纵向合并跨行标题；
    4. PDF元数据标题作为候选一并输出，供人工核对。
    返回 (最可能标题, 候选列表)。
    """
    page_h = page0.rect.height
    lines = []
    for block in page0.get_text("dict")["blocks"]:
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            cos, _ = line.get("dir", (1.0, 0.0))
            if abs(cos) < 0.95:  # 旋转文字（arXiv竖排水印等）直接跳过
                continue
            spans = line.get("spans", [])
            text = "".join(sp["text"] for sp in spans).strip()
            if not text:
                continue
            size = max((sp["size"] for sp in spans), default=0.0)
            y0, y1 = line["bbox"][1], line["bbox"][3]
            if y0 > page_h * 0.6:  # 标题几乎总在页面上部
                continue
            lines.append({"text": re.sub(r"\s+", " ", text), "size": size,
                          "y0": y0, "y1": y1})

    cands = [
        l for l in lines
        if 10 < len(l["text"]) < 300
        and not JUNK_PAT.match(l["text"])
        and not DATE_PAT.match(l["text"])
        and not l["text"].lower().startswith(("http", "www."))
        and len(l["text"].split()) <= 60
        and sum(c.isalpha() for c in l["text"]) > 4
    ]
    if not cands:
        return (re.sub(r"\s+", " ", meta_title).strip() if meta_title else ""), []

    best_size = max(l["size"] for l in cands)
    top = sorted((l for l in cands if l["size"] >= best_size - 0.8), key=lambda l: l["y0"])

    # 合并纵向相邻、同字号的行（跨行标题）
    merged, cur = [], None
    for l in top:
        if cur and l["y0"] - cur["y1"] < max(l["size"], cur["size"]) * 1.2:
            cur["text"] += " " + l["text"]
            cur["y1"] = l["y1"]
        else:
            cur = dict(l)
            merged.append(cur)
    title = merged[0]["text"].strip() if merged else ""

    cands_out = [f"{m['text'][:180]}（第1页字号{m['size']:.1f}pt）" for m in merged[:3]]
    mt = re.sub(r"\s+", " ", (meta_title or "")).strip()
    if mt and len(mt) > 8 and mt.lower() not in ("untitled",) and mt not in title:
        cands_out.insert(0, f"{mt[:180]}（PDF元数据标题）")
    return title, cands_out


def extract(pdf_path: Path):
    doc = fitz.open(pdf_path)
    pages_text = [page.get_text("text") for page in doc]
    full = "\n".join(pages_text)

    title, title_cands = extract_title(doc[0], (doc.metadata or {}).get("title", ""))

    # 摘要：Abstract 到 Keywords/Introduction 之间
    m = re.search(r"(?is)abstract\b[\s:\.]*(.{100,5000}?)((?:keywords?|key words|index terms|1[\s\.]*introduction)|\Z)", full)
    abstract = re.sub(r"\s+", " ", m.group(1)).strip() if m else ""

    # 章节标题：编号行 或 全大写行；进入参考文献后停止收集（避免文献条目混入）
    headings = []
    in_refs = False
    for ln in full.splitlines():
        ln = ln.strip()
        if not (3 <= len(ln) <= 120):
            continue
        if REF_HEAD_PAT.match(ln):
            in_refs = True
            continue
        if in_refs:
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
    return title, title_cands, abstract, headings, figures, tables, links, meta, pages_text


def build_md(title, title_cands, abstract, headings, figures, tables, links, meta, pages_text) -> str:
    lines = [
        f"# 《{title or '未识别标题'}》初筛草稿",
        "",
        f"> 自动抽取自 {meta['pages']} 页PDF，由 paper-reading-ppt/skills 生成，评分与建议请人工补全。",
        "",
        "## 标题（自动识别，请与下方候选及PDF首页人工核对）",
        title or "未知",
    ]
    if title_cands:
        lines += ["", "### 标题候选（供核对，正式报告前须确认）"]
        lines += [f"- {c}" for c in title_cands]
    lines += [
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
