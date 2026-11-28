# 自制辅助示意图规范（Diagram Guide）

当原论文缺少**概念对比图**、**整体双分支数据流总览**或**核心算法公式与直觉图解**时，使用 Python `matplotlib` 绘制 400 dpi 白底极简示意图，与原论文裁图配合使用。

> **边界**：实验曲线图、数据对比表与定性结果可视化**必须**直接从 PDF 无损裁取，禁止重绘或伪造数据；自制图仅用于架构梳理、概念对比和核心公式可视化。

## 视觉规范

- **背景**：纯白 `#FFFFFF`（`facecolor="white"`, `edgecolor="none"`），与 PPT 画布无缝融合。
- **配色克制**：
  - 主线条/文字：`#000000`
  - 默认强调/主模块：`#FF0000`（浅底 `#FFF5F5`）
  - 可选第二对比色：`#0070C0`（浅底 `#F0F7FF`）
  - 辅助文字/边框：`#595959`、`#D0D0D0`（浅底 `#F7F7F7`）
- **400 dpi 导出**：`fig.savefig(out_path, dpi=400, bbox_inches="tight", pad_inches=0.06, facecolor="white")`。

## Windows 中文与 LaTeX 数学字体必配（防 `□□` 豆腐块）

在脚本开头**必须**显式配置系统无衬线中文字体与 STIX 数学字体：

```python
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "DengXian", "SimHei", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False
plt.rcParams["mathtext.fontset"] = "stix"
```

注意事项：
- 公式优先用 `mathtext`（`$...$`），避免依赖本机 TeXLive；不要在纯英文环境或缺失字体下硬塞生僻 Unicode 符号。
- 全英文模式下可用 `["Arial", "DejaVu Sans"]`。

## 画布宽高比（匹配 PPT 版式）

| 宿主版式 | 推荐图像宽高比（W : H） | 示例尺寸（figsize） |
|---|---|---|
| `figure`（单图 + 侧栏） | `1.45 – 1.55` | `(8.7, 6.0)` 或 `(9.0, 6.0)` |
| `figure_stack`（上下双图之一） | `2.30 – 2.50` | `(9.6, 4.0)` |
| `figure_pair`（左右双图之一） | `1.30 – 1.55` | `(7.5, 5.2)` |

## 必做验收

每生成一张示意图，**必须用 `Read` 查看 PNG 原图**，确认：
1. 无任何中文方框 `□□` 或乱码、无 math 解析报错；
2. 文字与方框边界留白充足，箭头不压字；
3. 核心公式与变量名、上下标和论文原文完全一致。
