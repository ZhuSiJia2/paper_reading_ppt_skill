---
name: paper-reading-ppt
description: 对用户上传的学术论文PDF执行四阶段研读工作流——初筛评分、细读与小白问答、图文提取、生成蓝条白底风格中文汇报PPT。Use when the user uploads a paper PDF and asks for 初筛、细读、文献研读、组会汇报PPT、paper reading or 精读问答. Do not use for ordinary PDF editing, form filling, or non-academic documents.
---

# Paper Reading PPT — 论文研读与汇报PPT生成

对一篇学术论文PDF依次执行四个阶段。全程输出中文。

## 总则

1. **阶段闸门**：四个阶段按顺序执行。每阶段产出后必须停下来交给用户确认或修改，得到明确同意才进入下一阶段。用户在任务开始时声明「全自动，不逐步确认」的除外。
2. **证据引用**：所有评分、判断必须给依据，引用论文中的位置（章节号、图/表编号、页码）。查不到的信息一律标注「未知」并跳过，**严禁编造任何数字或链接**。
3. **工作目录**：所有中间产物保存到工作目录下 `paper_workspace/<论文简称>/`：

```
paper_workspace/<论文简称>/
├── screening.md            # 阶段一 初筛报告
├── detailed_reading.md     # 阶段二 细读报告
├── figures/                # 阶段三 提取的图与表
│   └── figures_index.md    # 图件清单（脚本自动生成，需人工补说明）
├── outline.json            # 阶段四 PPT大纲
└── 汇报PPT.pptx            # 阶段四 成品
```

4. PPT视觉规范固定为「蓝条白底」：深蓝 `02406C` 全宽横条、辅蓝 `4E86C3`、浅蓝卡片 `EAF2FB`、强调红 `C00000`、正文 `333333`、白底，中文字体微软雅黑。视觉样张见 `assets/文献阅读汇报模板_蓝条白底.pptx`，`scripts/generate_ppt.py` 已内置该设计系统，不要另行发挥配色。

---

## 阶段一：初筛

目标：判断该论文是否值得细读。

1. 运行脚本产出素材草稿：

```bash
python "<skill>/scripts/screen_paper.py" <论文.pdf> -o paper_workspace/<论文简称>/screening_draft.md
```

脚本自动抽取标题、摘要、章节标题、图表题注、代码与数据链接。通读草稿并快速翻阅PDF前两页核对。

2. 按四维度评分（每项1–5分，必须写依据）。评分细则见 `references/scoring_rubric.md`：

| 维度 | 评分要点 |
|---|---|
| 文章类型 | 综述还是原创研究；对用户是扫盲价值还是可借鉴方法价值 |
| 可复现性 | 代码仓库是否存在且非空、是否仍在维护；数据是否公开。论文未给任何链接记1分 |
| 新颖性 | 与已有方法相比的核心差异——改进、组合还是全新思路 |
| 学术影响力 | SCI分区或CCF等级、影响因子、被引量。无法联网查证时标「未知」跳过，不得编造 |

3. 按以下模板写 `screening.md`：

```markdown
# 《论文标题》初筛报告
## 与我的研究方向（<用户方向>）的关系
- 摘要中与该方向直接相关的核心主张：<引用或转述，注明出处>
- 立场判断：与该方向主流观点<一致/相反/部分冲突>，体现在：
## 评分
| 维度 | 分数(1-5) | 依据 |
|---|---|---|
（四行，对应四个维度）
## 建议
<细读/略读/不读> + 2~3句理由
```

4. **停下**，等待用户决定是否进入细读。

---

## 阶段二：细读 + 小白问答

用户确认细读后执行。

1. 逐节精读，产出 `detailed_reading.md`，结构固定为六节，每节先通俗后专业：

```markdown
# 《论文标题》细读报告
## 1. 研究背景与要解决的问题
## 2. 核心方法（含关键公式/算法的逐步讲解）
## 3. 实验设置与主要结果
## 4. 创新点
## 5. 局限性
## 6. 与我研究的关系（可借鉴点/可反驳点）
```

2. 涉及公式与算法伪代码的小节，必须逐步讲解：符号含义、推导关键一步、与上下文的衔接，并标注公式编号。
3. 写作规范见 `references/dual_layer_style.md`。
4. **问答规则（核心能力）**：用户在本阶段任何时刻提问，回答必须双层：
   - **小白版**：生活化类比讲清楚，不超过150字，不得出现未解释的术语；
   - **专业版**：严谨表述，含术语准确定义、公式符号含义、推导关键一步，标注论文出处（章节/公式/图表编号）。
   - 涉及公式或伪代码的问题两层都要覆盖，不能只解释文字部分。
5. **停下**，等用户确认后进入图文提取。

---

## 阶段三：图文提取

1. 提取图件：

```bash
python "<skill>/scripts/extract_figures.py" <论文.pdf> -o paper_workspace/<论文简称>/figures
```

脚本按页渲染并裁剪图区域（含位图与矢量图），自动生成 `figures/figures_index.md` 清单。

2. 为清单中每张图补充一句不超过30字的说明「这张图在讲什么」，记录论文图编号，并把文件重命名为 `fig3_收敛曲线.png` 这类格式（编号_中文说明）。
3. 表格处理：短表直接截图保留；长表用脚本精简重绘为示意图，图注必须注明「已精简，原表见论文 Table X」：

```bash
python "<skill>/scripts/redraw_table.py" --pdf <论文.pdf> --page 5 --table-index 0 --max-rows 8 --out figures/table2_对比精简.png
# 若PDF表格无边框线抽取失败，导出核心行列到CSV后手动重绘
python "<skill>/scripts/redraw_table.py" --csv core.csv --out figures/table2_对比精简.png
```

4. 删除figures目录中最终未采用的文件，保持清单与文件一致。
5. **停下**，把图件清单交用户确认。

---

## 阶段四：生成汇报PPT

1. **先出大纲，不直接做PPT**。写 `outline.json`（schema见 `references/ppt_outline_template.md`），逐页包含：页标题、文字要点（每页不超过3条，每条一句话）、配图（用阶段三的文件名与摆放位置）、演讲备注（口头讲什么，2~3句）。
2. 默认页序，可按论文实际内容调整：标题页 → 研究背景 → 问题定义 → 方法框架 → 关键公式（方法类论文必备，`formulas` 页型）→ 关键结果（可多页）→ 局限与展望 → 总结。
3. **停下**，把大纲交给用户确认或修改。
4. 用户确认后生成成品：

```bash
python "<skill>/scripts/generate_ppt.py" --outline paper_workspace/<论文简称>/outline.json --out paper_workspace/<论文简称>/汇报PPT.pptx
```

**生成接口约定**：`generate_ppt.py` 已内置全部经过验证的页型与视觉体系（标题横条、结论条、编号卡片、双栏图文、机制流程、公式卡、表格页等），`outline.json` 是唯一输入接口。**必须优先用脚本生成**；仅当 outline 页型无法表达特殊需求时才允许手写 python-pptx 代码定制，且定制部分不得破坏设计系统配色。

5. 硬性要求：
   - 图片必须真实嵌入PPT，路径对不上时脚本报错退出，不得留占位符；
   - **讲者提示隔离**：大纲中的 `note` 与 `guide` 字段都是讲者提示，只写入PPT备注页，严禁渲染为页面可见元素（脚本已强制）；
   - **方法类论文必须有关键公式页**（`formulas` 页型，选2~3个核心公式，含编号标签与符号说明），供答辩时直接指认；
   - 生成方式默认 `.pptx`，保留本脚本便于微调；用户要求LaTeX时输出Beamer源码并编译为PDF；
   - 中文用微软雅黑；
   - 生成后自检清单：
     - [ ] `python -m markitdown 汇报PPT.pptx` 抽查文本完整性与错别字；
     - [ ] 页面上不得残留讲者提示类文字（「填写指引」「口头讲什么」等字样出现在页面即不合格）；
     - [ ] 方法类论文存在公式页；
     - [ ] 逐页与大纲一致，无稀疏大留白页（节标题页除外）；
     - [ ] 版面利用率：条目页文字不过小，图页主体图占版面过半。

---

## scripts 一览

| 脚本 | 用途 | 关键参数 |
|---|---|---|
| `screen_paper.py` | 抽取标题/摘要/章节/题注/链接，生成初筛草稿 | `<pdf> -o <md>` |
| `extract_figures.py` | 按页渲染裁剪位图与矢量图，生成图件清单 | `<pdf> -o <dir> [--dpi 200] [--pages 1-6]` |
| `redraw_table.py` | 长表精简重绘为主题配色示意图 | `--pdf --page --table-index` 或 `--csv` |
| `generate_ppt.py` | 按大纲生成蓝条白底汇报PPT | `--outline <json> --out <pptx>` |

依赖：PyMuPDF、pdfplumber、python-pptx、Pillow、matplotlib（缺失时先 `python -m pip install` 安装再重试）。

## references 一览

- `references/scoring_rubric.md` — 四维度评分锚点与证据要求
- `references/dual_layer_style.md` — 双层解释与细读报告写作规范
- `references/ppt_outline_template.md` — outline.json字段说明与逐页示例
