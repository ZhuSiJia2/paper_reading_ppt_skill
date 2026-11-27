---
name: paper-reading-ppt
description: 对用户上传的学术论文PDF执行四阶段研读工作流——初筛评分、细读与小白问答、图文提取、生成蓝条白底风格中文汇报PPT与21字段文献阅读笔记docx。Use when the user uploads a paper PDF and asks for 初筛、细读、文献研读、组会汇报PPT、文献阅读笔记、paper reading or 精读问答. Do not use for ordinary PDF editing, form filling, or non-academic documents.
---

# Paper Reading PPT — 论文研读与汇报PPT生成

对一篇学术论文PDF依次执行四个阶段，最终交付「蓝条白底汇报PPT + 21字段文献阅读笔记docx」两份成品。全程输出中文。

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
├── formulas.json           # 阶段四 公式渲染清单（render_formula.py 批量输入，可选）
├── notes_fields.json       # 阶段四 笔记字段填写内容（键=笔记模板第二列字段名）
├── 汇报PPT.pptx            # 阶段四 成品
└── 文献阅读笔记.docx        # 阶段四 成品（按 assets 笔记模板生成，最终交付物之一）
```

4. PPT视觉规范固定为「蓝条白底」：深蓝 `02406C` 全宽横条、辅蓝 `4E86C3`、浅蓝卡片 `EAF2FB`、强调红 `C00000`、正文 `333333`、白底。视觉样张见 `assets/文献阅读汇报模板_蓝条白底.pptx`，`scripts/generate_ppt.py` 已内置该设计系统，不要另行发挥配色。

5. **字体规范**：中文用**思源黑体类**（生成时自动检测已安装的 Source Han Sans CN/SC、Noto Sans CJK SC、Noto Sans SC，并按 PingFang SC、Hiragino Sans GB、文泉驿、微软雅黑顺序兜底）；**西文与数字用 Arial**（Helvetica 或 Times New Roman 可通过 outline `meta.fonts.latin` 或 `--font-latin` 指定）。脚本按 OOXML 的 latin/ea 字形分离写入，中英混排自动各用各的字体，无需手工分段。表格重绘图、公式渲染图与页面字体保持同一体系。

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

**按论文类型路由**（写入 `screening.md` 与 `outline.json` 的 `meta.paper_type`）：

| 类型 | 判断依据 | 细读侧重 | PPT 公式页 |
|---|---|---|---|
| `method` 方法类 | 提出新模型/损失/算法，含公式推导 | 方法推导逐符号讲清 | 必备 `formulas` 页 |
| `benchmark` 评测类 | 提出数据集/基准/评测协议 | 数据集构建、指标定义、对比协议 | 不设公式页，改设「评测体系」页 |
| `system` 系统类 | 提出框架/系统/工程方案 | 架构组成、模块职责、部署与开销 | 不设公式页，改设「系统架构」页 |

benchmark/system 类把六节中的第 2 节替换为「核心贡献：数据集/系统设计与关键设计决策」，不得为凑公式页生造公式。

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
python "<skill>/scripts/extract_figures.py" <论文.pdf> -o paper_workspace/<论文简称>/figures [--dpi 200] [--pages 1-6] [--min 12000]
```

脚本采用**题注锚定**：先识别 Fig./Table 题注，再按坐标把题注上下的位图/矢量区域归并裁剪，跨栏与合并子图可正确合并。无法匹配时依次回退：
1. 旋转排版表格（题注为竖向文本列），按列聚类裁剪数据块并保留表格边框线；
2. 含多个题注的整页大区域，按题注坐标切成图带（如一页三张训练曲线）；
3. 纯文字无框线表格，按文本行几何定位表头与数据行（booktabs 三线表，文本层缺空格的题注同样可识别）；
4. 侧栏排版题注（题注在左、图在右）按题注分段取整行。

自动生成 `figures/figures_index.md`，分为「已导出」「题注未匹配（疑似漏检）」「无题注区域」三部分。**必须逐条核对后两部分**：漏检项多为正文行首引用，也可能是真图未检出；确认是正文引用才可忽略。

2. 为清单中每张图补充一句不超过30字的说明「这张图在讲什么」，记录论文图编号，并把文件重命名为 `fig3_收敛曲线.png` 这类格式（编号_中文说明）。
3. 表格处理：短表直接截图保留；长表或扁表优先用**原生表格页**（`table` 页型 + `rows`），由 PPT 内排版、字号自适应；需要贴图时用脚本精简重绘，图注必须注明「已精简，原表见论文 Table X」：

```bash
python "<skill>/scripts/redraw_table.py" --pdf <论文.pdf> --page 5 --table-index 0 --max-rows 8 --out figures/table2_对比精简.png
# 若PDF表格无边框线抽取失败，导出核心行列到CSV后手动重绘
python "<skill>/scripts/redraw_table.py" --csv core.csv --out figures/table2_对比精简.png
```

`redraw_table.py` 默认把画布比例压到 2.4 以内（`--max-ratio` 可调），扁表自动加高；字号按行高自适应（`--font-size` 可指定），运行后打印投影等效字号，小于 10pt 会提示精简行列或拆页。

4. 删除figures目录中最终未采用的文件，保持清单与文件一致。
5. **停下**，把图件清单交用户确认。

---

## 阶段四：生成汇报PPT

1. **先出大纲，不直接做PPT**。写 `outline.json`（schema见 `references/ppt_outline_template.md`），逐页包含：页标题、文字要点（每页不超过3条，每条一句话）、配图（用阶段三的文件名与摆放位置）、演讲备注。`note` 为 2~3 句要点式备注，`speech` 为逐页口播稿（可选，生成后汇总为独立讲者脚本）。
2. 默认页序，可按论文实际内容调整：标题页 → 研究背景 → 问题定义 → 方法框架 → 关键公式（仅 `method` 类必备）→ 关键结果（可多页）→ 局限与展望 → 总结。`benchmark`/`system` 类把公式页替换为「评测体系」或「系统架构」页。
3. **停下**，把大纲交给用户确认或修改。
4. 用户确认后生成成品：

```bash
python "<skill>/scripts/generate_ppt.py" --outline paper_workspace/<论文简称>/outline.json --out paper_workspace/<论文简称>/汇报PPT.pptx
```

**生成接口约定**：`generate_ppt.py` 已内置全部经过验证的页型与视觉体系（标题横条、结论条、编号卡片、双栏图文、机制流程、公式卡、表格页等），`outline.json` 是唯一输入接口。**必须优先用脚本生成**；仅当 outline 页型无法表达特殊需求时才允许手写 python-pptx 代码定制，且定制部分不得破坏设计系统配色。

5. 生成**文献阅读笔记**（最终交付物，与PPT一并交付）：把细读与初筛内容按模板字段提炼成 `notes_fields.json`（键与模板第二列字段名完全一致，值支持 `\n` 分条），再运行：

```bash
python "<skill>/scripts/make_notes.py" --fields paper_workspace/<论文简称>/notes_fields.json --out paper_workspace/<论文简称>/文献阅读笔记.docx
```

模板为 `assets/文献阅读笔记模板_算法改进论文.docx`（21个字段：文献简介/引言/研究思路与框架/方法概述/实验设计/结论与评价/对我的启发）。字段内容从 `screening.md`、`detailed_reading.md` 提炼，查不到的信息写「未知」；「对我的启发」三行必须结合用户研究方向填写。脚本会把填写内容套用宋体/Times New Roman黑色正文，未填字段保留灰色提示并打印提醒。

6. 硬性要求：
   - 图片必须真实嵌入PPT。生成前脚本会**整体校验**所有图片路径，一次性列出「第几页、哪个字段、哪个文件」缺失后退出，不得留占位符；
   - **讲者提示隔离**：`note`、`guide`、`speech` 均为讲者提示，只写入PPT备注页，严禁渲染为页面可见元素（含 section 章节页，脚本已强制）；
   - **方法类论文必须有关键公式页**（`formulas` 页型，选2~3个核心公式，含编号标签与符号说明）；`meta.paper_type` 为非 method 时脚本会提示删除硬凑的公式页；
   - **关键公式必须预渲染**：用 `render_formula.py` 把 LaTeX 编译为 600dpi 高分辨率 PNG（透明背景），在 `formulas[].image` 引用插入；简单单行公式才允许纯文本降级。含分式、积分、求和、矩阵结构的公式严禁用 Unicode 文本直排；
   - 生成方式默认 `.pptx`，保留本脚本便于微调；用户要求LaTeX时输出Beamer源码并编译为PDF；
   - 中文用思源黑体类、西文用 Arial（默认，可经 `meta.fonts` 或 `--font-latin` 改 Helvetica/Times New Roman）；
   - 生成后自动输出 `<PPT名>_讲者脚本.md` 逐页口播稿，并打印版面自检汇总；
   - 生成后自检清单：
     - [ ] `python -m markitdown 汇报PPT.pptx` 抽查文本完整性与错别字；
     - [ ] 页面上不得残留讲者提示类文字（「填写指引」「口头讲什么」等字样出现在页面即不合格）；
     - [ ] 方法类论文存在公式页，benchmark/system 类不存在硬凑公式页；
     - [ ] 无「版面警告」：文本溢出、图片长宽比失配、可疑字形，逐条处理；
     - [ ] 逐页与大纲一致，无稀疏大留白页（节标题页除外）；
     - [ ] 版面利用率：条目页文字不过小，图页主体图占版面过半；
     - [ ] 讲者脚本中无「未填写演讲备注」的页面，或已确认可留空；
  - [ ] 运行 `python "<skill>/scripts/self_check.py" --pptx 汇报PPT.pptx --outline outline.json`，全部❌项修复后重新生成，⚠️项向用户说明。

**生成期自检说明**：脚本会打印三类警告——`[版面警告] 文本估算高度超出文本框`、`图片长宽比…画面只占x%`、`[字形警告] 中文字体可能缺字形`。字形警告给出替代写法（如 `s̄ → s-bar`、`ᵢ → _i`）；任何被警告的公式一律改用 `render_formula.py` 预渲染为PNG后插入。`--strict-glyph` 可将字形警告升级为错误。生成时还会打印所选字体（中文思源黑体类/微软雅黑兜底、西文Arial），可用 `--font-cjk`/`--font-latin` 强制覆盖。

公式预渲染命令（阶段四生成前执行）：

```bash
# 单条公式
python "<skill>/scripts/render_formula.py" --formula "L = \frac{1}{n}\sum_{i=1}^{n}\ell(f(x_i),y_i)" --out paper_workspace/<论文简称>/figures/eq1.png
# 批量（清单中 out 相对JSON目录）
python "<skill>/scripts/render_formula.py" --file paper_workspace/<论文简称>/formulas.json --dpi 600
# 已安装TeX发行版时可用真实LaTeX并附带矢量PDF
python "<skill>/scripts/render_formula.py" --formula "..." --out figures/eq1.png --usetex --pdf
```

---

## scripts 一览

| 脚本 | 用途 | 关键参数 |
|---|---|---|
| `screen_paper.py` | 抽取标题/摘要/章节/题注/链接，生成初筛草稿 | `<pdf> -o <md>` |
| `extract_figures.py` | 题注锚定提取图件，含整页切带与无框线表格回退，生成清单并列出漏检页 | `<pdf> -o <dir> [--dpi 200] [--pages 1-6] [--min 12000]` |
| `redraw_table.py` | 长表/扁表精简重绘为主题配色，自动控比例与字号并报告投影等效字号 | `--pdf --page --table-index` 或 `--csv`，另有 `--max-ratio` `--font-size` |
| `render_formula.py` | LaTeX公式渲染为600dpi透明背景PNG（可选`--usetex`真实LaTeX并附矢量PDF），供公式页嵌入 | `--formula --out` 或 `--file <json>`，另有 `--dpi` `--font-size` `--usetex` `--pdf` |
| `generate_ppt.py` | 按大纲生成蓝条白底汇报PPT，含版面自检、字形检查、讲者脚本导出 | `--outline <json> --out <pptx> [--no-script] [--strict-glyph] [--font-cjk] [--font-latin]` |
| `make_notes.py` | 按笔记模板生成文献阅读笔记docx，字段内容替换灰色提示，缺失字段打印提醒 | `--fields <json> --out <docx> [--template <docx>]` |
| `self_check.py` | 生成后强制自检：页数一致性、讲者提示泄漏扫描、图片真实嵌入、版面覆盖率、markitdown抽查、逐页PNG预览，产出 self_check.md | `--pptx <pptx> --outline <json> [--coverage-threshold] [--skip-previews]` |

依赖：PyMuPDF、pdfplumber、python-pptx、Pillow、matplotlib、python-docx（缺失时先 `python -m pip install` 安装再重试）。

## references 一览

- `references/scoring_rubric.md` — 四维度评分锚点与证据要求
- `references/dual_layer_style.md` — 双层解释与细读报告写作规范
- `references/ppt_outline_template.md` — outline.json字段说明与逐页示例
