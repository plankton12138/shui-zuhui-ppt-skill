# 版式规范与 deck.json 字段说明

`scripts/build_deck.py` 统一支持**单语（纯中文 / 纯英文）**与**中英双语**两种输入，并默认保持清爽留白与对齐约束。

## 画布与网格

| 项 | 值 |
|----|-----|
| 画布 | 16:9，13.333 × 7.5 in（EMU 12192000 × 6858000） |
| 左外边距 | 0.70 in（图版左边界 0.30 in） |
| 右外边距 | 0.50 in（纯文本正文最大宽度 12.13 in） |
| 标题基线区 | 单语：top 0.38 in；双语：中文 top 0.32 in + 英文副标题紧随其下 |
| 正文区 | top 1.48 in → bottom 6.92 in（可用高 5.44 in，**底边距 ≥ 0.58 in**） |
| 图版区（`figure`） | 默认图宽 7.30 in + 间距 0.28 in + 侧栏 5.00 in（可按图比例微调） |

## 字体、颜色与对齐策略

- **字体**：中英文统一 `等线`（`style_run()` 同时写入 `a:latin` 与 `a:ea`，保证中英混排字重与间距一致）。
- **颜色**：
  - `BLACK #000000`：标题、中文/单语正文主行
  - `DARK_GREY #4A4A4A`：双语模式英文附行、封面英文副标题
  - `GREY #595959`：双语标题下方英文副标题、图注、作者栏
  - `RED #FF0000`：默认强调色（`<r>`/`<rb>`，每页建议 ≤ 3 处）
  - `BLUE #0070C0`：可选第二强调色（`<b>`/`<bb>`，全篇强调色不超过两种）
- **抗拉伸垂直居中**：不再用 `160 pt` 巨额段距把两三条短句强行拉到底边。`points`、`figure`、`figure_stack` 正文采用自然段距（11–22 pt）+ `MSO_ANCHOR.MIDDLE` 垂直居中，上下留白均衡，同时严守 `BODY_BOTTOM = 6.92 in` 的底边距。
- **图注定位**：全部紧贴图片**实际渲染矩形**下沿 `rect[1] + rect[3] + 0.04 in`（包括 `figure_stack` 与 `figure_pair`），不漂移到槽位底或页底。
- **多栏对齐（`columns`）**：表头（`head`）、栏目正文（`lines`）、红色判词（`tail`）与底栏总结（`footer`）划分为 4 个固定水平带，保证三栏的红字 `缺陷 / Flaw:` 在同一水平线上对齐。

## 字号参考

| 元素 | 单语模式 | 中英双语模式（中文 / 英文附行） |
|---|---|---|
| 封面主标题 | 36–38 pt | 36 pt |
| 封面副题 | 24–26 pt | 中文 24 pt + 英文 15.5 pt（`#4A4A4A`） |
| 页标题 | 38 pt（超宽自动缩至 ≥26 pt 单行） | 中文 34→26 pt + 英文 16→13 pt（`#595959`） |
| `points` 正文 | 26–30 pt（`lead` 30–32 pt） | 24 pt / 16 pt（超长自动等比缩） |
| `figure` / `figure_stack` 侧栏 | 20–24 pt | 18.5–19.5 pt / 13–13.5 pt |
| `figure_pair` 下方要点 | 19–22 pt | 17.5 pt / 12.5 pt |
| `columns` 栏目正文 | 16–18 pt | 15.5 pt / 11.5 pt |
| `two_col` 双栏正文 | 19–22 pt | 18.5 pt / 13 pt |
| 图注 | 10.5–11 pt（`#595959`） | 10.5 pt（`#595959`） |

---

## deck.json 统一结构（单语与双语通用）

任一文本字段（`title`、`lead`、`bullets[]`、`columns[].head/lines/tail`、`footer`、`two_col.left/right.head/bullets`）均支持两种写法：
- **单语写法**（纯中文或纯英文）：直接写字符串 `"……"`
- **双语写法**：写对象 `{"zh": "……", "en": "……"}`（其中中文带 `•` 圆点，英文不带圆点且悬挂对齐到中文正文左边缘）

```json
{
  "title_en": "Paper Full English Title",
  "title_zh": "中文副题（纯英文模式可省略）",
  "subtitle_en": "Optional concise English subtitle for bilingual/EN cover",
  "venue": "WACV 2024 · arXiv:2303.14535v3 [cs.CV]",
  "authors": "First Author et al. · Affiliation",
  "slides": [
    { "type": "cover" },
    {
      "type": "points",
      "title": { "zh": "实验设置：三大工业基准与指标", "en": "Experimental Setup: 3 Benchmarks & Metrics" },
      "size": 23,
      "bullets": [
        { "zh": "**基准**：MAD(15)、VisA(12)、<r>LOCO(5)</r>", "en": "**3 Benchmarks**: MVTec AD (15), VisA (12), <r>MVTec LOCO</r> (5)" }
      ]
    },
    {
      "type": "columns",
      "title": "研究现状：三类现有路线对比",
      "columns": [
        {
          "head": { "zh": "路线 A", "en": "Route A" },
          "lines": [{ "zh": "代表：……", "en": "e.g., ……" }],
          "tail": { "zh": "缺陷：……", "en": "Flaw: ……" }
        }
      ],
      "footer": { "zh": "**共同局限**：……", "en": "**Common Limitation**: ……" }
    },
    {
      "type": "figure",
      "title": "研究方法（一）：整体双分支协同框架",
      "image": "custom_figs/diag_overall_pipeline.png",
      "side": "right",
      "img_w": 7.35,
      "text_w": 4.95,
      "caption": "图解：双分支架构 | Dual-branch architecture",
      "bullets": ["……"]
    },
    {
      "type": "figure_stack",
      "title": "研究方法（三）：难特征损失",
      "img_w": 7.35,
      "text_w": 4.90,
      "images": [
        { "path": "custom_figs/diag_hard_loss.png", "caption": "图解：公式与尾部分布 | Formula & tail mining" },
        { "path": "figs/fig4.png", "caption": "Fig. 4  训练掩码 | Training loss masks" }
      ],
      "bullets": ["……"]
    },
    {
      "type": "figure_pair",
      "title": "实验结果（一）：精度与毫秒级延迟双最优",
      "images": [
        { "path": "figs/fig1.png", "caption": "Fig. 1  AU-ROC vs. 延迟 | AU-ROC vs. latency" },
        { "path": "figs/table1.png", "caption": "Table 1  主结果对比 | Overall comparison" }
      ],
      "bullets": ["……"]
    },
    {
      "type": "two_col",
      "title": "结论与局限",
      "left": { "head": { "zh": "核心结论", "en": "Key Conclusions" }, "bullets": ["……"] },
      "right": { "head": { "zh": "局限与边界", "en": "Limitations & Scope" }, "bullets": ["……"] }
    }
  ]
}
```

## 行内标记与命令行

- 行内标记：`**加粗**`、`<r>红字</r>`、`<rb>红字加粗</rb>`、`<b>蓝字</b>`、`<bb>蓝字加粗</bb>`（同一句内不要过度染色，每页强调概念 ≤ 3 处）。
- 构建与嵌入备注：
  - `python scripts/build_deck.py deck.json --lint-only`
  - `python scripts/build_deck.py 讲稿.md --lint-only`
  - `python scripts/build_deck.py deck.json -o out.pptx --notes 讲稿.md --report`
