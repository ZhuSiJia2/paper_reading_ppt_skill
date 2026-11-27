#!/usr/bin/env python3
"""self_check.py — 阶段四生成后强制自检。

把 SKILL.md 的「生成后自检清单」做成脚本强制执行：
  1. 页数一致性：outline ↔ pptx
  2. 讲者提示泄漏：页面可见文本中不得出现「填写指引/口头讲/未提供图片」等字样
  3. 备注完整性：outline 的 note/guide 已写入PPT备注页
  4. 公式页存在性：方法类论文必须有关键公式页（outline 无 formulas 时告警）
  5. 图片真实嵌入：大纲图片文件存在，且对应页确有 Picture 形状
  6. 版面利用率：内容页形状覆盖率过低（疑似大留白）时告警
  7. markitdown 文本抽查：环境有 markitdown 时导出全文供人工核错别字
  8. 逐页PNG预览：环境有 LibreOffice/PowerPoint 时导出每页PNG供快速过目

用法:
    python self_check.py --pptx 汇报PPT.pptx --outline outline.json
产物: self_check.md 报告 + page_previews/ 逐页PNG（可选）
退出码: 0=通过(允许⚠️)  2=存在必须修复项(❌)
"""
import argparse
import json
import re
import shutil
import subprocess
import sys
import time
from pathlib import Path

try:
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    from pptx.util import Emu
except ImportError:
    sys.exit("缺少依赖 python-pptx，请先执行: python -m pip install python-pptx")

# 页面可见文本中的禁止字样（讲者提示/占位符泄漏）
FORBIDDEN = ["填写指引", "口头讲", "未提供图片", "此页设计为图片页", "请检查outline", "待补", "占位符"]

KNOWN_TYPES = {"section", "text", "figure", "two_figures", "flow", "formulas",
               "columns", "cards", "table", "table_native"}
CONTENT_TYPES = {"text", "figure", "two_figures", "flow", "formulas", "columns", "cards",
                 "table", "table_native"}
IMG_TYPES = {"figure", "two_figures", "table"}
# 方法/理论类论文必须有关键公式页；benchmark/系统/综述类不强制（按 meta.paper_type 路由）
METHOD_TYPES = {"method", "methods", "theory", "theoretical", "方法", "方法类", "理论"}


def slide_texts(slide):
    """收集一页所有可见文本。"""
    out = []
    for shp in slide.shapes:
        if shp.has_text_frame:
            t = shp.text_frame.text.strip()
            if t:
                out.append(t)
    return "\n".join(out)


def shape_coverage(slide, sw, sh):
    """形状面积粗略覆盖率（重叠会高估，仅用于找稀疏页）。"""
    total = 0.0
    for shp in slide.shapes:
        try:
            total += (Emu(shp.width).inches * Emu(shp.height).inches)
        except Exception:
            pass
    return total / (sw * sh)


def _norm(s):
    return re.sub(r"[\s\u3000]", "", str(s))


def check_forbidden(prs, data=None, toc_used=False):
    """两层检测：关键词黑名单 + 大纲note/guide与页面文本结构比对。"""
    issues = []
    for i, slide in enumerate(prs.slides, 1):
        text = slide_texts(slide)
        for w in FORBIDDEN:
            if w in text:
                issues.append(f"第{i}页出现讲者提示/占位字样「{w}」")
    if data is not None:
        slides = list(prs.slides)
        idx = 1
        if toc_used:
            idx += 1
        for i, d in enumerate(data.get("slides", [])):
            if d.get("type") not in KNOWN_TYPES:
                continue
            if idx >= len(slides):
                break
            page_text = _norm(slide_texts(slides[idx]))
            for field in ("note", "guide"):
                val = _norm(d.get(field, ""))
                # 取note前12字做探针，命中即判定泄漏
                if len(val) >= 8 and val[:12] in page_text:
                    issues.append(f"第{idx + 1}页页面渲染了大纲{field}内容「{val[:12]}…」（讲者提示泄漏）")
            idx += 1
    return issues


def check_notes(data, prs, toc_used):
    """outline 的 note/guide 应写入备注页。返回 (缺失列表, 检查数)。"""
    missing, checked = [], 0
    idx = 1  # 0是封面
    if toc_used:
        idx += 1
    for i, d in enumerate(data.get("slides", [])):
        if d.get("type") not in KNOWN_TYPES:
            continue
        expected = compose_note(d)
        slides = list(prs.slides)
        if idx < len(slides):
            note = slides[idx].notes_slide.notes_text_frame.text if slides[idx].has_notes_slide else ""
            if expected and not note.strip():
                missing.append(f"第{i + 1}页（{d.get('title', '')[:20]}）大纲有note但PPT备注为空")
            checked += 1
        idx += 1
    return missing, checked


def compose_note(d):
    parts = []
    if d.get("note"):
        parts.append(str(d["note"]))
    if d.get("guide"):
        parts.append("填写指引：" + str(d["guide"]))
    return "\n".join(parts)


def check_images(data, base):
    missing = []

    def walk(d):
        for key in ("image",):
            if d.get(key) and not (base / d[key]).is_file():
                missing.append(str(d[key]))
        for f in d.get("figures", []):
            walk(f)
        for f in d.get("formulas", []):
            walk(f)

    for d in data.get("slides", []):
        walk(d)
    return missing


def check_pictures(data, prs, toc_used):
    """需要图片的页在pptx里应真有Picture形状。"""
    problems = []
    slides = list(prs.slides)
    idx = 1
    if toc_used:
        idx += 1
    for i, d in enumerate(data.get("slides", [])):
        t = d.get("type")
        if t not in KNOWN_TYPES:
            continue
        if idx >= len(slides):
            problems.append(f"第{i + 1}页（{d.get('title', '')[:20]}）在PPT中不存在（页数不符）")
            break
        expect_pic = (t in IMG_TYPES and d.get("image")) or \
                     any(f.get("image") for f in d.get("figures", [])) or \
                     any(f.get("image") for f in d.get("formulas", []))
        if expect_pic:
            has = any(shp.shape_type == MSO_SHAPE_TYPE.PICTURE for shp in slides[idx].shapes)
            if not has:
                problems.append(f"第{i + 1}页（{d.get('title', '')[:20]}）应有图片但无嵌入图")
        idx += 1
    return problems


def check_coverage(prs, toc_used, data, threshold=0.38):
    warns = []
    slides = list(prs.slides)
    if not slides:
        return warns
    idx = 1
    if toc_used:
        idx += 1
    sw = Emu(prs.slide_width).inches
    sh = Emu(prs.slide_height).inches
    for d in data.get("slides", []):
        t = d.get("type")
        if t not in KNOWN_TYPES:
            continue
        if idx >= len(slides):
            break
        if t in CONTENT_TYPES:
            cov = shape_coverage(slides[idx], sw, sh)
            if cov < threshold:
                warns.append(f"第{idx + 1}页（{d.get('title', '')[:20]}）覆盖率约{cov:.0%}，疑似大留白")
        idx += 1
    return warns


def markitdown_dump(pptx_path, out_file):
    exe = shutil.which("markitdown")
    if exe:
        try:
            r = subprocess.run([exe, str(pptx_path)], capture_output=True, text=True,
                               timeout=120, encoding="utf-8", errors="replace")
            if r.returncode == 0 and r.stdout.strip():
                out_file.write_text(r.stdout, encoding="utf-8")
                return True, "已导出 markitdown_dump.txt 供人工核错别字"
        except Exception as e:
            return False, f"markitdown 调用失败: {e}"
    try:
        from markitdown import MarkItDown
        result = MarkItDown().convert(str(pptx_path))
        out_file.write_text(result.text_content, encoding="utf-8")
        return True, "已导出 markitdown_dump.txt 供人工核错别字"
    except ImportError:
        return False, "环境无 markitdown，未执行文本抽查（pip install markitdown 后可启用）"
    except Exception as e:
        return False, f"markitdown 失败: {e}"


def render_previews(pptx_path, out_dir):
    """逐页PNG预览：优先LibreOffice，Windows下回退PowerPoint COM。"""
    out_dir.mkdir(parents=True, exist_ok=True)
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        try:
            r = subprocess.run(
                [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(pptx_path)],
                capture_output=True, text=True, timeout=300)
            pdf = out_dir / (pptx_path.stem + ".pdf")
            if r.returncode == 0 and pdf.is_file():
                import fitz
                doc = fitz.open(pdf)
                n = 0
                for i, page in enumerate(doc, 1):
                    page.get_pixmap(dpi=110).save(out_dir / f"page_{i:02d}.png")
                    n += 1
                doc.close()
                pdf.unlink()
                return True, f"已导出逐页预览 page_previews/page_01..{n:02d}.png（请逐页过目）"
            return False, f"LibreOffice 转换失败: {r.stderr[:120]}"
        except Exception as e:
            return False, f"LibreOffice 调用失败: {e}"
    if sys.platform == "win32":
        try:
            import win32com.client
            ppt_app = win32com.client.Dispatch("PowerPoint.Application")
            pres = ppt_app.Presentations.Open(str(pptx_path.resolve()), ReadOnly=True, WithWindow=False)
            pres.Export(str(out_dir.resolve()), "PNG")
            pres.Close()
            ppt_app.Quit()
            n = len(list(out_dir.glob("*.png")))
            if n:
                return True, f"已导出逐页预览 page_previews/（{n}张，请逐页过目）"
        except Exception:
            pass
        return False, "未找到 LibreOffice/PowerPoint，无法导出逐页PNG（请手动打开PPT目检）"
    return False, "未找到 LibreOffice，无法导出逐页PNG（请手动打开PPT目检）"


def main():
    ap = argparse.ArgumentParser(description="PPT生成后强制自检")
    ap.add_argument("--pptx", required=True, help="生成的PPT路径")
    ap.add_argument("--outline", required=True, help="outline.json 路径")
    ap.add_argument("--coverage-threshold", type=float, default=0.38,
                    help="内容页版面覆盖率告警阈值，默认0.38")
    ap.add_argument("--skip-previews", action="store_true", help="跳过逐页PNG导出")
    args = ap.parse_args()

    pptx_path = Path(args.pptx)
    outline_path = Path(args.outline)
    if not pptx_path.is_file():
        sys.exit(f"找不到PPT: {pptx_path}")
    if not outline_path.is_file():
        sys.exit(f"找不到大纲: {outline_path}")
    base = outline_path.parent
    data = json.loads(outline_path.read_text(encoding="utf-8"))
    prs = Presentation(str(pptx_path))
    toc_used = bool(data.get("toc"))

    known_slides = [d for d in data.get("slides", []) if d.get("type") in KNOWN_TYPES]
    exp_slides = len(known_slides) + 2 + (1 if toc_used else 0)  # 封面+结束 +（目录）
    act_slides = len(prs.slides._sldIdLst)

    rows = []   # (状态✅⚠️❌, 检查项, 说明)
    critical = []

    n = exp_slides == act_slides
    rows.append(("✅" if n else "❌", "页数一致性",
                 f"outline应有{exp_slides}页（封面+目录+内容+结束），实际{act_slides}页"))
    if not n:
        critical.append("页数与大纲不一致，可能存在未知页类型被跳过")

    leaks = check_forbidden(prs, data, toc_used)
    rows.append(("✅" if not leaks else "❌", "讲者提示隔离",
                 "页面无讲者提示/占位字样" if not leaks else "；".join(leaks)))
    critical.extend(leaks)

    missing_notes, checked = check_notes(data, prs, toc_used)
    rows.append(("✅" if not missing_notes else "⚠️", "演讲备注写入",
                 f"{checked}页已检查" if not missing_notes else "；".join(missing_notes)))

    has_formulas = any(d.get("type") == "formulas" for d in data.get("slides", []))
    paper_type = str((data.get("meta") or {}).get("paper_type", "method")).strip().lower()
    is_method = paper_type in METHOD_TYPES
    if is_method:
        rows.append(("✅" if has_formulas else "❌", "关键公式页",
                     "存在formulas页" if has_formulas
                     else "大纲无formulas页——方法类论文必须补（SKILL.md硬性要求）"))
        if not has_formulas:
            critical.append("方法类论文缺少关键公式页（formulas）")
    else:
        rows.append(("✅", "关键公式页",
                     f"paper_type={paper_type}，非方法类不强制公式页（如需考核推导请改回 method 并补 formulas 页）"))

    missing_imgs = check_images(data, base)
    rows.append(("✅" if not missing_imgs else "❌", "图片文件存在",
                 "大纲引用的图片文件全部存在" if not missing_imgs
                 else "文件缺失: " + ", ".join(missing_imgs[:5])))
    critical.extend(f"图片文件缺失: {m}" for m in missing_imgs)

    pic_problems = check_pictures(data, prs, toc_used)
    rows.append(("✅" if not pic_problems else "❌", "图片真实嵌入",
                 "配图页均已嵌入Picture" if not pic_problems else "；".join(pic_problems)))
    critical.extend(pic_problems)

    cov_warns = check_coverage(prs, toc_used, data, args.coverage_threshold)
    rows.append(("✅" if not cov_warns else "⚠️", "版面利用率",
                 "内容页覆盖率正常" if not cov_warns else "；".join(cov_warns)))

    ok, msg = markitdown_dump(pptx_path, base / "markitdown_dump.txt")
    rows.append(("✅" if ok else "⚠️", "markitdown文本抽查", msg))

    if args.skip_previews:
        ok, msg = False, "已按参数跳过逐页PNG导出"
    else:
        ok, msg = render_previews(pptx_path, base / "page_previews")
    rows.append(("✅" if ok else "⚠️", "逐页PNG预览", msg))

    lines = [
        "# PPT 自检报告",
        "",
        f"> {time.strftime('%Y-%m-%d %H:%M:%S')} · {pptx_path.name} · self_check.py 自动生成",
        "",
        "| 状态 | 检查项 | 说明 |",
        "|---|---|---|",
    ]
    lines += [f"| {s} | {item} | {msg} |" for s, item, msg in rows]
    lines += ["", "## 结论", ""]
    if critical:
        lines.append(f"**未通过**——{len(critical)}项必须修复：")
        lines += [f"- ❌ {c}" for c in critical]
        lines += ["", "修复后重跑 self_check.py，直到通过再交付。"]
    else:
        lines.append("**通过**（⚠️项请随成品一并向用户说明）。")
    report = base / "self_check.md"
    report.write_text("\n".join(lines) + "\n", encoding="utf-8")

    for s, item, msg in rows:
        print(f"{s} {item}: {msg}")
    print(f"\n报告: {report}")
    sys.exit(2 if critical else 0)


if __name__ == "__main__":
    main()
