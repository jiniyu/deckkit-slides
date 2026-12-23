---
name: deckkit-slides
description: 用参数化的学术汇报版式内核生成数据驱动型 PPTX。当用户需要制作论文精读、组会汇报、实验/答辩演示文稿，或要求「浅灰底白卡片、三线表、森林图、无渐变无阴影、12 栏栅格、中西文不溢出」这类统一克制的学术风格时使用。支持两种用法：写 JSON 页面规格直接生成，或 import Deck 类逐页编排。含中西文逐字量宽与文本溢出自检。触发词：DeckKit、学术PPT、组会PPT、论文汇报PPT、三线表PPT、森林图PPT、版式规范。
agent_created: true
---

# DeckKit Slides

## Overview

把「视觉规则」与「汇报内容」分成两层：

- `scripts/deckkit.py` 是版式内核：锁死 16:9 画布、12 栏栅格、三档字号、单主色配色、中西文字体、基础绘图原语，以及逐字量宽与溢出自检；不含任何具体页面内容。
- `scripts/build_deck.py` 是 JSON 驱动的生成器：读一份页面规格，输出 `.pptx`，并报告疑似文本溢出。

这套规范在 6 份以上论文/组会汇报中反复迭代验证，专门解决学术汇报里常见的三类问题：版式每份各写一套、中西文混排溢出、三线表/森林图/矩阵等学术图表靠手画。

## Workflow Decision Tree

| 用户需求 | 采用方式 |
| :--- | :--- |
| 已有大纲/论文要点，要一份统一风格的 PPT | 写 JSON 页面规格 → `build_deck.py --spec ... --strict` |
| 需要自定义页面编排、复用单个绘图原语 | `from deckkit import Deck, Theme, DeckConfig` 逐页调用 |
| 要换主色/字体但保留版式约束 | 传 `--theme theme.json` 或 `Theme.from_dict(...)` |
| 加论文原图 | 用 `figure` 块，只给宽度，按原图像素比例自动算高 |
| 生成后担心文字溢出 | 默认输出自检报告；加 `--strict` 让溢出直接报错 |
| 只想了解版式参数或块字段 | 直接读 `references/`，无需运行脚本 |

## Quick Start

```bash
# 1) 安装依赖
pip install python-pptx pillow

# 2) 用内置示例跑通（8 页，覆盖全部块类型）
python scripts/build_deck.py --spec examples/sample_spec.json --out demo.pptx --strict

# 3) 换主题
python scripts/build_deck.py --spec examples/sample_spec.json \
  --theme examples/theme_blue.json --out demo_blue.pptx --strict
```

用 Python 直接编排：

```python
from deckkit import Deck, Theme, DeckConfig

deck = Deck(Theme(pri="#1F5E8C"), DeckConfig(out="report.pptx", footer="组会汇报"))
s = deck.new_slide(kicker="研究背景", title="核心问题", page=2)
deck.tb(s, deck.col(1), 2.10, deck.span(6), 2.2, ["要点一", "要点二"])
deck.rule_table(s, deck.col(7), 2.10, [2.0, 3.0],
                [["指标", "数值"], ["样本量", "210"]])
deck.save(strict=True)
```

## Design Constraints

详见 `references/design_spec.md`。核心约束：

- **12 栏栅格**：16:9（13.333×7.5 in），页边距 0.6，栏间距 0.2；坐标用 `col(i)` / `span(n)`，不手估。
- **三档字号**：标题 40 / 正文 20 / 元信息 12（pt），不引入第四档。
- **单主色**：默认砖红 `#A5342A`，仅用于极少处强调；其余为浅灰底、白卡片、三级墨色。
- **无渐变 / 阴影 / 圆角**：所有图形手绘线条，统一 `shadow.inherit = False`。
- **字体直写 OOXML**：`a:latin` / `a:ea` / `a:cs` 分别指定，防止 PowerPoint 回退。
- **量宽自检**：`mwidth()` 用 PIL 逐字量宽（中文走 CJK 字体，英文走 Latin 字体），`check_overflow()` 在保存前估算每个文本框所需高度。

## Resources

### scripts/

- `deckkit.py` — 参数化版式内核（`Theme`、`DeckConfig`、`Deck` 类与全部原语）。
- `build_deck.py` — JSON 页面规格 → PPTX 的命令行生成器，支持 `--theme`、`--assets`、`--strict`、`--report`。

### references/

- `design_spec.md` — 栅格、配色、字号、字体与自检阈值的设计依据。
- `api_reference.md` — `Deck` 类方法签名、JSON 页面字段表、块类型参数表。

### examples/

- `sample_spec.json` — 8 页完整示例，覆盖封面、链条、要点、卡片、三线表、分组柱图、折线图、森林图、矩阵。
- `theme_blue.json` — 蓝色主色主题覆盖示例。
