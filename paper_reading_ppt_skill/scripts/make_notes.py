#!/usr/bin/env python3
"""make_notes.py — 阶段四收尾：按笔记模板生成 文献阅读笔记.docx。

以 assets/文献阅读笔记模板_算法改进论文.docx 为底稿，用 notes_fields.json
的填写内容替换表格第三列的灰色提示（第三列分区=第一列、字段=第二列定位）。
填写内容自动套用宋体/Times New Roman 黑色正文；未提供的字段保留灰色提示
并打印提醒，便于按「查不到标未知」规范补齐。

用法:
    python make_notes.py --fields paper_workspace/<简称>/notes_fields.json \
                         --out paper_workspace/<简称>/文献阅读笔记.docx

notes_fields.json: {"题目": "...", "研究背景": "...", ...}
键与模板第二列字段名一致（匹配时忽略空格）；值支持 \n 换行分条。
模板路径可用 --template 覆盖。
"""
import argparse
import json
import sys
from pathlib import Path

try:
    import docx
    from docx.shared import Pt, RGBColor
    from docx.oxml.ns import qn
except ImportError:
    sys.exit("缺少依赖 python-docx，请先执行: python -m pip install python-docx")

TEMPLATE = Path(__file__).resolve().parent.parent / "assets" / "文献阅读笔记模板_算法改进论文.docx"


def norm(s):
    return "".join(str(s).split())


def fill_cell(cell, text):
    """把填写内容写入单元格：清空原有段落，逐行写入宋体/Times New Roman黑色正文。"""
    text = str(text).strip()
    lines = [ln.strip() for ln in text.splitlines()] or [""]
    # 清掉除第一段外的所有段落，再重置第一段
    for p in cell.paragraphs[1:]:
        p._element.getparent().remove(p._element)
    p = cell.paragraphs[0]
    for run in list(p.runs):
        run._element.getparent().remove(run._element)
    for i, ln in enumerate(lines):
        if i:
            p = cell.add_paragraph()
        run = p.add_run(ln)
        run.font.name = "Times New Roman"
        run.font.size = Pt(10.5)
        run.font.color.rgb = RGBColor(0x33, 0x33, 0x33)
        rPr = run._element.get_or_add_rPr()
        rFonts = rPr.get_or_add_rFonts()
        rFonts.set(qn("w:eastAsia"), "宋体")


def main():
    ap = argparse.ArgumentParser(description="按模板生成文献阅读笔记docx")
    ap.add_argument("--fields", required=True, help="notes_fields.json 路径")
    ap.add_argument("--out", required=True, help="输出 docx 路径")
    ap.add_argument("--template", default=str(TEMPLATE), help="笔记模板路径，默认assets内置模板")
    args = ap.parse_args()

    fields_path = Path(args.fields)
    if not fields_path.is_file():
        sys.exit(f"找不到字段文件: {fields_path}")
    fields = json.loads(fields_path.read_text(encoding="utf-8"))
    norm_fields = {norm(k): v for k, v in fields.items() if str(v).strip()}

    tpl = Path(args.template)
    if not tpl.is_file():
        sys.exit(f"找不到模板: {tpl}")
    d = docx.Document(str(tpl))
    if not d.tables:
        sys.exit("模板中没有表格，无法填写")

    filled, missing = [], []
    seen_keys = set()
    for row in d.tables[0].rows:
        label = norm(row.cells[1].text)
        if not label:
            continue
        if label in norm_fields:
            fill_cell(row.cells[2], norm_fields[label])
            filled.append(label)
            seen_keys.add(label)
        else:
            missing.append(row.cells[1].text.strip())
    unused = [k for k in fields if norm(k) not in seen_keys and str(fields[k]).strip()]

    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    d.save(str(out))
    print(f"已生成文献阅读笔记 -> {out}（填写 {len(filled)}/21 项）")
    if missing:
        print(f"[提醒] 以下字段未填写，已保留灰色填写提示，请按规范补「未知」或删除: "
              f"{'、'.join(missing)}")
    if unused:
        print(f"[提醒] 以下JSON键与模板字段不匹配（检查错别字或多余空格）: {'、'.join(unused)}")


if __name__ == "__main__":
    main()
