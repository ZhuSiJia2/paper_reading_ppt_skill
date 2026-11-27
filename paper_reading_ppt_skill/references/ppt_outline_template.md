# PPT大纲模板（outline.json）

`generate_ppt.py` 消费此文件。大纲先交用户确认，确认后才生成PPT。

## 字段语义强制规则

- **`note`、`guide`、`speech` 都是讲者提示，只写入PPT备注页，严禁渲染为页面可见元素**。脚本已强制执行：这三个字段的内容只会出现在演讲者备注里，不会出现在幻灯片画面上。`note` 是2~3句要点式备注，`speech` 是逐页口播稿（生成时汇总为独立讲者脚本），`guide` 是给填写者的提示。观众该看的写进 `title` / `desc` / `conclusion` 等页面字段。
- 页面上不得出现「填写指引」「口头讲什么」这类讲者视角文字；生成后自检时若在页面文本中发现即为不合格。
- `meta.paper_type` 声明论文类型：`method`（默认，必须有 formulas 页）、`benchmark`、`system`（后两者不设公式页，脚本会对硬凑的 formulas 页给出提示）。

## 顶层结构

```json
{
  "meta": {
    "header": "组会文献汇报",
    "journal_line": "期刊：Nature　IF：64.8　日期：2026年11月26日",
    "title_en": "Paper Title in English",
    "title_cn": "论文中文标题：一句话概括核心内容",
    "overview": "研究概述：两至三句话概括问题、发现与意义",
    "corresponding": "通讯作者：姓名 单位与职称 研究方向",
    "presenter": "汇报人：______ | 组会日期：______",
    "paper_type": "method",
    "fonts": {"cjk": null, "latin": "Arial"},
    "note": "封面口播：一句话交代论文来源与汇报动机"
  },
  "toc": [
    {"num": "01", "title": "研究背景", "desc": "领域重要性 → 现实问题 → 研究缺口"}
  ],
  "slides": [ {见下} ],
  "ending": {"title": "汇报结束 敬请批评指正", "subtitle": "欢迎讨论与提问", "presenter": "汇报人：______"}
}
```

- `meta`：封面页字段，全部必填（可留空字符串但键要在）。
- `meta.fonts` 可选：`cjk` 为 null 时自动检测思源黑体类（Source Han Sans CN/SC、Noto Sans CJK SC、Noto Sans SC，缺失回退微软雅黑）；`latin` 默认 Arial，可改 Helvetica 或 Times New Roman。命令行 `--font-cjk`/`--font-latin` 优先级更高。
- `toc`：2~5条；`num`、`title` 必填，`desc` 可空。
- 每页对象可带 `note`（2~3句演讲要点）与 `speech`（逐页口播稿）字段，均写入备注页，不渲染到画面；`speech` 会在生成后汇总为 `<PPT名>_讲者脚本.md`。

## slides 页类型

### section 章节过渡页

```json
{"type": "section", "kicker": "三、核心实验结果", "title": "科学问题一：方法为何有效", "note": "口头过渡语（只进备注页，画面上只显示 kicker 与 title）"}
```

### text 编号要点页（背景/目的/结论等）

```json
{
  "type": "text",
  "title": "二、研究背景：为什么值得研究",
  "guide": "可选。讲者提示，仅写入备注页，不上页面",
  "items": [
    {"num": "01", "title": "对象缺口", "desc": "既有研究对关键对象拆分不够细"}
  ]
}
```

- `items` 2~5条；`desc` 可空。不超过3条时自动放大字号并加大行距，避免大留白。

### formulas 关键公式页（方法类论文必备）

```json
{
  "type": "formulas",
  "title": "关键公式：阈值、损失与判定",
  "formulas": [
    {
      "tag": "式(7)",
      "image": "figures/eq7_median_loss.png",
      "formula": "ℓ_RML(f(x₀), ỹ₀) = Median( W ∪ {ℓ(f(x₀), ỹ₀)} )",
      "symbols": "W为同标签可信样本的n个分组均值集合；中位数把错误标签的损失当离群值丢弃"
    }
  ]
}
```

- 2~3个公式为宜，选汇报时最可能被追问的核心公式；仅 `meta.paper_type="method"` 时使用，benchmark/system 类不设此页；
- **`image` 字段优先**：先用 `scripts/render_formula.py` 把 LaTeX 渲染成 600dpi 透明背景PNG（中文说明不要写进公式，放 `symbols`），再在 `image` 中引用，脚本按卡片高度适配居中插入；路径相对 outline.json 所在目录，生成前会校验存在性；
- `formula` 为无图时的纯文本降级（仅限简单单行公式，τ、Σ、∈等常见Unicode），复杂结构（分式、积分、求和、矩阵）必须走 image，纯文本会触发脚本提醒；
- `tag` 显示为编号标签（式(7)/定理2/算法1），`symbols` 一行符号说明。

### figure 单图页（左侧实验/方法卡片 + 右侧图件 + 结论条）

```json
{
  "type": "figure",
  "title": "核心结果1：一句话结论作标题",
  "guide": "可选",
  "design": [
    {"label": "对象", "value": "实验材料/数据集"},
    {"label": "处理", "value": "干预与参数"},
    {"label": "检测", "value": "方法与指标"}
  ],
  "design_title": "实验设计（可选，默认：实验设计）",
  "image": "figures/fig3_收敛曲线.png",
  "image_caption": "图注一句话，可空",
  "conclusion": "本研究发现____，说明____。"
}
```

### two_figures 双图对比页

```json
{
  "type": "two_figures",
  "title": "核心结果2：双图对比",
  "figures": [
    {"image": "figures/fig4a_x.png", "caption": "图A说明", "read": "如何读图A：……"},
    {"image": "figures/fig4b_x.png", "caption": "图B说明", "read": "如何读图B：……"}
  ],
  "finding": "关键发现：把最重要的数值对比写在这里。"
}
```

### flow 机制/流程页（三节点逻辑链）

```json
{
  "type": "flow",
  "title": "核心结果3：机制与逻辑链总结",
  "nodes": [
    {"head": "上游事件", "desc": "刺激/条件触发"},
    {"head": "核心机制", "desc": "关键变量如何起作用"},
    {"head": "下游效应", "desc": "可观测结局"}
  ],
  "evidence": "证据标注：Figure X · 实验方法 · 关键数值",
  "conclusion": "完整机制一句话：____ 通过 ____ 实现 ____。"
}
```

### columns 总结页（顶部一句话 + 三列卡片）

```json
{
  "type": "columns",
  "title": "四、结论与意义",
  "summary": "本文证明：一句话核心结论。",
  "cols": [
    {"head": "主要发现", "items": ["发现一", "发现二", "发现三"]},
    {"head": "理论意义", "items": ["……", "……"]},
    {"head": "应用价值", "items": ["……", "……"]}
  ]
}
```

### cards 四卡页（创新局限/方法论）

```json
{
  "type": "cards",
  "title": "创新性与局限性",
  "layout": "2x2",
  "cards": [
    {"num": "01", "head": "视角创新", "desc": "突破了原有假设，首次____", "accent": "blue"},
    {"num": "01", "head": "证据缺口", "desc": "缺少直接对照，可补充____", "accent": "red"}
  ]
}
```

- `accent`：`blue`（默认）或 `red`；局限性建议用 `red`。
- `layout`：`2x2`（默认）或 `1x2`（两张大卡左右排）。

### table 表格页（原生表格 或 贴图表格）

原生表格：`rows` 直接在 PPT 内排版，字号按行列自适应，不会因图片比例产生上下留白，**长表/扁表优先用这种**。

```json
{
  "type": "table",
  "title": "方法对比（原表见论文 Table 2）",
  "header": ["方法", "CIFAR-10", "CIFAR-100", "平均"],
  "rows": [
    ["Baseline", "80.1", "79.4", "80.2"],
    ["Ours", "85.0", "84.6", "85.1"]
  ],
  "emphasize": [2],
  "first_col_bold": true,
  "font_size": 11,
  "takeaway": "可选。底部一句要点"
}
```

- `header` 可省略，此时 `rows` 第一行作表头；`emphasize` 为需要红色强调的数据行号（从1起）；`font_size` 可省略，默认自适应。
- 行数过多或字号被压到 9.5pt 以下时脚本会警告，建议精简行列或拆页。

贴图表格：已提取/重绘好的表图用 `image`，脚本会检查长宽比，扁表会告警。

```json
{
  "type": "table",
  "title": "方法对比（已精简，原表见论文 Table 2）",
  "image": "figures/table2_对比精简.png",
  "takeaway": "可选。底部一句要点"
}
```

## 默认页序

标题页（自动）→ 目录（自动，由 `toc` 生成）→ 背景(text) → 问题定义(text) → 方法框架(text/flow) → 关键结果(figure/two_figures，可多页) → 局限与展望(cards) → 总结(columns) → 结束页（自动，由 `ending` 生成）。

benchmark/system 类：背景 → 评测体系/系统架构(columns 或 flow) → 主要结果(table/figure) → 优势与局限(cards) → 总结(columns)，不设 formulas 页。

## 写作要求

- 每页文字要点不超过3条、每条一句话；结论直接写进页标题；
- 配图字段必须用阶段三实际产出的文件名，`generate_ppt.py` 找不到文件会一次性列出全部缺失页后报错退出；
- 关键公式一律用 `render_formula.py` 把 LaTeX 预渲染成PNG放入 `formulas[].image`；正文行内公式符号避免组合变音符与上下标字母（ŷ ŝ ᵢ ᵍ s̄ 等），改用 ASCII 写法，脚本会给出字形警告与替代写法；
- 演讲备注 `note` 每页2~3句，写口头讲什么，不重复页面文字；需要逐字口播时补 `speech`，生成后导出独立讲者脚本。
