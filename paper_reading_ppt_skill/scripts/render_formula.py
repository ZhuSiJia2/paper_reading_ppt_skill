#!/usr/bin/env python3
"""render_formula.py — 把 LaTeX 公式渲染成高分辨率PNG（可选同时导出矢量PDF），供PPT公式页嵌入。

解决纯 Unicode 文本排复杂公式（多重指数、分式嵌套等）可读性差的问题。
默认用 matplotlib mathtext，无需安装 LaTeX，覆盖常见数学结构（分式、上下标、
求和、积分、根号、希腊字母等）。--usetex 时走真实 LaTeX 编译（需已装 TeX 发行版），
排版最完整；未检测到 latex 可执行文件时警告并回退 mathtext。

公式本身只写数学符号，不要夹中文（mathtext/LaTeX 均无中文字形）；
中文说明写在 outline 的 formulas[].symbols 字段。

用法:
  单条:
    python render_formula.py --formula "L = \\frac{1}{n}\\sum_{i=1}^{n}\\ell(f(x_i), y_i)" --out figures/eq1.png
  批量（out 相对 JSON 所在目录）:
    python render_formula.py --file formulas.json --dpi 600
    # formulas.json: [{"tag": "式(3)", "latex": "...", "out": "figures/eq3.png"}, ...]

可选:
  --dpi 600        输出分辨率，默认600（投影清晰度足够）
  --font-size 22   渲染字号pt；插入PPT时按高度缩放，字号影响的是相对清晰度
  --color 02406C   公式颜色，默认深蓝与PPT公式卡一致
  --usetex         用真实LaTeX编译（需已安装TeX发行版，缺失时回退mathtext）
  --pdf            同时输出同名矢量PDF（仅usetex实际生效时保证效果；pptx嵌入仍用PNG）
"""
import argparse
import json
import shutil
import sys
from pathlib import Path

try:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
except ImportError:
    sys.exit("缺少依赖 matplotlib，请先执行: python -m pip install matplotlib")

plt.rcParams["mathtext.fontset"] = "cm"  # Computer Modern，与论文公式观感一致

NAVY = "#02406C"

# mathtext 不支持的常见命令 → 提示改写
UNSUPPORTED_HINT = {
    r"\text": r"\text{} 不支持，请改用 \mathrm{}",
    r"\begin": r"\begin{...} 环境不支持，请拆成多个公式或加 --usetex",
    r"\substack": r"\substack 不支持，请用 ^{} 顶层写法或 --usetex",
    r"\operatorname": r"\operatorname{} 不支持，请改用 \mathrm{}",
}


def render_one(latex, out_path, dpi=600, font_size=22, color=NAVY, usetex=False, pdf=False):
    """渲染单条公式，返回(输出PNG路径, 图像宽高像素)。失败时抛异常由调用方统一处理。"""
    if usetex:
        plt.rcParams["text.usetex"] = True
    fig = plt.figure(figsize=(0.5, 0.5))
    fig.text(0.0, 0.0, f"${latex}$", fontsize=font_size, color=color)
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out_path, dpi=dpi, transparent=True, bbox_inches="tight", pad_inches=0.02)
    if pdf and usetex:
        fig.savefig(out_path.with_suffix(".pdf"), bbox_inches="tight", pad_inches=0.02)
    plt.close(fig)
    from PIL import Image
    with Image.open(out_path) as im:
        return out_path, im.size


def _fail(tag, latex, err):
    hints = [msg for cmd, msg in UNSUPPORTED_HINT.items() if cmd in latex]
    msg = f"[{tag}] 渲染失败: {err}\n  公式: {latex}"
    if hints:
        msg += "\n  提示: " + "; ".join(dict.fromkeys(hints))
    print(msg)
    return 1


def main():
    ap = argparse.ArgumentParser(description="LaTeX公式渲染为高分辨率PNG")
    group = ap.add_mutually_exclusive_group(required=True)
    group.add_argument("--formula", "--latex", dest="formula", help="单条模式的LaTeX公式（不含定界符$）")
    group.add_argument("--file", help="批量模式的JSON清单路径")
    ap.add_argument("--out", help="单条模式的输出PNG路径")
    ap.add_argument("--dpi", type=int, default=600, help="输出分辨率，默认600")
    ap.add_argument("--font-size", type=float, default=22, help="渲染字号pt，默认22")
    ap.add_argument("--color", default=NAVY, help="公式颜色，默认深蓝02406C")
    ap.add_argument("--usetex", action="store_true", help="用真实LaTeX编译（需已安装TeX发行版）")
    ap.add_argument("--pdf", action="store_true", help="同时输出同名矢量PDF（仅usetex下有效）")
    args = ap.parse_args()

    use_tex = False
    if args.usetex:
        if shutil.which("latex") and shutil.which("dvipng"):
            use_tex = True
        else:
            print("[render_formula] 未找到 latex/dvipng 可执行文件，回退到 matplotlib mathtext",
                  file=sys.stderr)

    jobs = []
    if args.file:
        fpath = Path(args.file)
        if not fpath.is_file():
            sys.exit(f"找不到清单: {fpath}")
        base = fpath.parent
        items = json.loads(fpath.read_text(encoding="utf-8"))
        for i, it in enumerate(items):
            if not it.get("latex") or not it.get("out"):
                sys.exit(f"清单第{i + 1}项缺少 latex 或 out 字段")
            jobs.append((it.get("tag", f"#{i + 1}"), it["latex"], base / it["out"]))
    else:
        if not args.out:
            sys.exit("单条模式必须提供 --out")
        jobs.append(("--formula", args.formula, Path(args.out)))

    ok = fail = 0
    for tag, latex, out in jobs:
        try:
            out_path, (w, h) = render_one(latex, out, args.dpi, args.font_size,
                                          args.color, use_tex, args.pdf)
            extra = " + 矢量PDF" if args.pdf and use_tex else ""
            print(f"[{tag}] -> {out_path}（{w}x{h}px @{args.dpi}dpi{extra}）")
            ok += 1
        except Exception as e:
            fail += _fail(tag, latex, e)
    if fail:
        print(f"[提醒] {fail} 条失败。常见原因：mathtext 不支持 \\begin{{...}} 等环境、"
              f"花括号不配对、夹了中文。可改写公式或加 --usetex")
        sys.exit(1)
    print(f"完成：{ok} 条公式已渲染。PPT大纲中用 formulas[].image 引用对应PNG。")


if __name__ == "__main__":
    main()
