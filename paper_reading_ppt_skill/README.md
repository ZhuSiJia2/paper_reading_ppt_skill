# paper_reading_ppt_skill

> 技能名 `paper-reading-ppt`，安装目录与本仓库同名。

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)

对上传的学术论文 PDF 执行四阶段研读工作流的 [Trae](https://www.trae.ai/) Agent Skill：
**初筛评分 → 细读与双层问答 → 图文提取 → 生成蓝条白底风格中文汇报 PPT 与文献阅读笔记 docx**。

从一个 PDF 到一份可直接用于组会的 17 页汇报 PPT 加一份 21 字段文献阅读笔记 docx，全程中文、逐阶段确认、所有数值可溯源。

## 效果预览

**汇报 PPT（蓝条白底）**

| 封面 | 关键公式页 |
|---|---|
| ![封面](docs/screenshot_cover.png) | ![公式页](docs/screenshot_formulas_page.png) |

| 方法图页 | 双图机理对比 |
|---|---|
| ![图页](docs/screenshot_figure_page.png) | ![双图](docs/screenshot_two_figures.png) |

**文献阅读笔记 docx（阶段四按模板生成，节选）**

| 笔记首页：文献简介 + 引言 | 笔记内页：关键公式 + 实验设计 |
|---|---|
| ![笔记首页](docs/screenshot_notes_intro.png) | ![笔记内页](docs/screenshot_notes_method.png) |

> 21 字段分区表（文献简介 / 引言 / 研究思路与框架 / 方法概述 / 实验设计 / 结论与评价 / 对我的启发），已填字段为黑色正文，未填字段保留灰色提示；样例为 RML++（IJCV 2025）实测产物。

## 工作流

```
阶段一 初筛        粗读标题/摘要/图表，四维度评分（文章类型/可复现性/新颖性/学术影响力）
                   → 产出 screening.md，给出 细读/略读/不读 建议，停下等确认
阶段二 细读+问答   六节固定结构细读报告；任何提问以「小白版≤150字 + 专业版含出处」双层回答
                   → 产出 detailed_reading.md，停下等确认
阶段三 图文提取    位图+矢量图区域检测裁剪，自动区分图/疑似表格/正文误报，长表格精简重绘
                   → 产出 figures/ 与 figures_index.md，停下等确认
阶段四 PPT生成     先出逐页大纲（含要点/配图/演讲备注），确认后生成成品并跑脚本化自检，
                   关键公式LaTeX预渲染嵌入，最后按模板产出文献阅读笔记docx
                   → 产出 outline.json、self_check.md、汇报PPT.pptx 与 文献阅读笔记.docx
```

每阶段产出后强制停下等用户确认；声明「全自动，不逐步确认」可连续执行。

## 安装

**第1步：下载本仓库**

方式任选其一：

```powershell
# 方式A：git克隆
git clone https://github.com/ZhuSiJia2/paper_reading_ppt_skill.git
cd paper_reading_ppt_skill
```

或方式B：网页点绿色 **Code** 按钮 → **Download ZIP**，解压后进入目录。

**第2步：复制到 Agent 的技能目录**

```powershell
# Trae：项目级（仅当前工作区可用）
Copy-Item . <你的项目>\.trae\skills\paper-reading-ppt -Recurse

# Trae：全局（所有项目可用）
Copy-Item . $HOME\.trae-cn\skills\paper-reading-ppt -Recurse

# Claude Code
Copy-Item . $HOME\.claude\skills\paper-reading-ppt -Recurse
```

claude.ai 网页版：下载 ZIP 后在 Settings → Capabilities → Skills 上传即可。

依赖（首次使用时自动提示安装亦可）：

```powershell
python -m pip install pymupdf pdfplumber python-pptx pillow matplotlib python-docx
# 可选增强：自检文本抽查与逐页PNG预览
python -m pip install markitdown   # 或安装 LibreOffice / 本机有PowerPoint即可
```

## 使用

在 Trae 中上传论文 PDF，说：

- 「帮我初筛这篇论文」
- 「进入细读」+ 随时提问（如「式(7)为什么要取中位数？」）
- 「提取关键图表」
- 「生成汇报PPT」（先给大纲，确认后出成品，同时按模板产出文献阅读笔记docx）

## 在其他 Agent 中使用

本技能不依赖任何 Trae 私有 API，本质是「SKILL.md 说明书 + Python 脚本 + 规范文档」，可移植。

**原生支持 Skills 规范的 Agent**（直接放进技能目录即可）：

| Agent | 安装位置 |
|---|---|
| Claude Code / claude.ai | `~/.claude/skills/paper-reading-ppt/`，claude.ai 网页版在设置中上传 |

**无 Skills 机制的 Agent**（Kimi、千问/Qwen Code、ChatGPT 等）：只要该 Agent 能读本地文件并能执行 Python，把整个文件夹交给它并说：

> 严格按 SKILL.md 执行四阶段工作流，每阶段停下等我确认，脚本用 scripts/ 目录下的。

效果基本等价，注意两点：

- 网页版聊天（文件系统受限）只能完成阶段一初筛、阶段二问答等读报告类任务，阶段三、四需要完整文件+shell 能力（Kimi CLI、Qwen Code 等命令行 Agent 可完整跑通）；
- 四阶段闸门依赖模型指令遵循能力，弱模型可能不停确认就一冲到底，可在指令里重复强调。

**最通用挂载方式**：把 `scripts/` 下四个脚本包装成 MCP server，所有支持 MCP 的客户端都能当工具调用。

## 目录结构

```
paper_reading_ppt_skill/
├── SKILL.md           # Agent入口：四阶段工作流与各阶段输出模板
├── scripts/
│   ├── screen_paper.py    # 初筛素材抽取（标题含候选列表/摘要/章节/题注/代码链接）
│   ├── extract_figures.py # 位图+矢量图检测裁剪，自动区分图/疑似表格/正文误报
│   ├── redraw_table.py    # 长表精简重绘（PDF带框/CSV双模式，字体与PPT同体系）
│   ├── render_formula.py  # LaTeX公式预渲染为600dpi透明底PNG（批量清单/可选usetex+矢量PDF）
│   ├── generate_ppt.py    # 按大纲JSON生成PPT，图片强制真实嵌入，中英文字形分离自动检测
│   ├── make_notes.py      # 按模板生成文献阅读笔记docx（21字段填写，缺失字段保留提示）
│   └── self_check.py      # 生成后强制自检：泄漏扫描/嵌入校验/覆盖率/逐页PNG预览
├── references/
│   ├── scoring_rubric.md       # 四维度评分锚点
│   ├── dual_layer_style.md     # 双层解释写作规范
│   └── ppt_outline_template.md # outline.json 字段说明与页型示例
└── assets/
    ├── 文献阅读汇报模板_蓝条白底.pptx   # PPT视觉基准样张
    └── 文献阅读笔记模板_算法改进论文.docx # 阶段四文献阅读笔记底稿（21字段分区表）
```

## PPT 设计系统

深蓝 `02406C` 全宽横条 + 白底，辅蓝 `4E86C3`，浅蓝卡片 `EAF2FB`，强调红 `C00000`，16:9。
字体规范：中文**思源黑体类**（自动检测 Source Han Sans CN/SC、Noto Sans CJK SC 等，按 PingFang、微软雅黑顺序兜底），西文与数字 **Arial**（可改 Helvetica/Times New Roman）；OOXML 的 latin/ea 字形分离写入，中英混排各用各的字体。
10 种页型：封面 / 目录 / 编号要点 / 单图页 / 双图对比页 / 机制流程页 / **关键公式页** / 表格页 / 四卡页 / 三列总结页 / 结束页。

两条硬约束：

- `outline.json` 是唯一生成接口，`generate_ppt.py` 内置全部经过验证的版式——结论条、编号卡片、双栏图文均由脚本产出，不依赖手写页代码；
- 讲者提示（`note`/`guide` 字段）只写入 PPT 备注页，严禁渲染为页面可见元素，`self_check.py` 在生成后强制校验。

换配色只需修改 `scripts/generate_ppt.py` 顶部的颜色常量。

## 环境兼容性设计

| 场景 | 兜底机制 |
|---|---|
| Linux/macOS 缺少首选字体 | `generate_ppt.py` 启动时检测已装字体，中文按 思源黑体→Noto CJK→PingFang→微软雅黑 兜底，西文 Arial→Helvetica；`--font-cjk`/`--font-latin` 可手动指定 |
| arXiv 投稿版标题误抓页眉 | 标题抽取跳过旋转水印与页眉垃圾行、合并跨行标题，另给候选列表强制人工核对 |
| 表格被误裁为矢量图 | 自动分类：表题注/PDF表格框重叠 → `_table` 后缀标记，清单列复核提示，`--skip-tables` 可跳过 |
| 双栏正文误报为图区域 | 无题注且文本密集的聚类区域默认丢弃 |
| 复杂公式纯文本不可读 | `render_formula.py` LaTeX→600dpi透明底PNG（支持批量清单、`--usetex` 真实LaTeX并附矢量PDF），formulas 页 `image` 字段直接嵌入 |
| 生成质量靠自觉 | `self_check.py` 脚本化自检：9 项检查 + 逐页 PNG 预览，未通过不得交付 |

## 已知局限

| 场景 | 表现 | 预案 |
|---|---|---|
| booktabs 三线表 | pdfplumber 只抽到框线 | 从全文导出核心行列 CSV，`redraw_table.py --csv` 重绘 |
| 多图纵向合并区域 | 被检测为一个图块 | 按题注坐标二次拆分（search_for 定位题注的思路） |
| 无题注的矢量图表 | 依赖 find_tables 重叠判定，旧版 PyMuPDF 可能漏检 | 清单「待人工复核」列兜底，人工剔除 |
| 期刊分区/被引量 | 无法联网核验时 | 按规范标「未知」，禁止编造 |
| 逐页PNG预览 | 无 LibreOffice 且无 PowerPoint 的环境无法导出 | self_check.md 会注明跳过，提示人工打开PPT目检 |

## 适用范围

任何学术论文 PDF。工作流与领域无关；PPT 页型面向实验型论文（方法+结果+消融结构），
综述与理论类论文可复用但大纲需自行组织。演示截图中的论文图件版权归原论文所有，仅作效果展示。

## License

[MIT](LICENSE)
