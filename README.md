# DeckKit Slides

把学术汇报的版式规则固定下来，只填内容的 PPT 生成 Skill。输入一份 JSON 页面规格或几行 Python 调用，输出 16:9 的 PPTX：12 栏栅格、三档字号、单主色、三线表与森林图等学术图表原语，保存前逐字量宽检查中西文溢出。

它不替你写汇报内容，只保证每页排版一致、文字不溢出、表格与图形不用手动对齐。版式规则在 6 份以上论文精读和组会汇报里反复用过。

## 什么时候用它

| 你要做的事 | 用哪种方式 |
| :--- | :--- |
| 已有论文要点或大纲，要一份统一风格的 PPT | 写 JSON 规格，用 `build_deck.py --strict` 生成 |
| 要循环生成页面或复用单个绘图原语 | `from deckkit import Deck, Theme, DeckConfig` 逐页编排 |
| 换主色、加论文原图 | 传 `--theme theme.json`，用 `figure` 块按原图比例插图 |
| 只想查版式参数或块字段 | 直接看 `references/design_spec.md` 与 `references/api_reference.md` |

## 30 秒跑通

```bash
pip install python-pptx pillow lxml
python scripts/build_deck.py --spec examples/sample_spec.json --out demo.pptx --strict
```

终端打印 `[DeckKit] 已生成 demo.pptx（8 页，疑似溢出 0 处）`，当前目录出现 `demo.pptx`。示例规格覆盖封面、要点、三线表、分组柱图、折线图和森林图等全部块类型，照着改内容即可。

换主题：

```bash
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

作为 WorkBuddy Skill 安装后，直接把论文要点或汇报大纲交给它即可。也可以照上面的命令自己跑，完整字段表见 `SKILL.md`。

## 输入与输出

| 项目 | 说明 |
| :--- | :--- |
| 输入 | JSON 页面规格（`config`、`slides`，可选 `theme`），或 `Deck` 类调用 |
| 输出 | `.pptx` 文件；加 `--report check.json` 另出溢出自检报告 |
| 版式约束 | 16:9（13.333×7.5 in）、12 栏栅格、标题 40 / 正文 20 / 元信息 12 pt、单主色、无渐变无阴影无圆角 |

量宽依赖本机字体文件，macOS 用 `Hiragino Sans GB` 加 `Helvetica Neue`，Windows 回退到 `msyh.ttc` / `arial.ttf`。找不到时量宽退化为粗略估算，可在 `Theme.ea` / `Theme.latin` 里指定本机字体。溢出报告给出页码、文本、估算所需高度和框高，优先精简文案或加宽文本框，不建议调大 `tol` 掩盖问题。

## 文档

- [`SKILL.md`](SKILL.md) 触发条件、用法选择、版式约束与快速开始
- [`references/design_spec.md`](references/design_spec.md) 栅格、配色、字号、字体与量宽自检阈值
- [`references/api_reference.md`](references/api_reference.md) 命令行参数、JSON 字段表、块类型参数与 `Deck` 类方法
- [`examples/sample_spec.json`](examples/sample_spec.json) 8 页完整示例
- [`examples/theme_blue.json`](examples/theme_blue.json) 蓝色主题示例

## 目录结构

```
deckkit-slides/
├── SKILL.md
├── scripts/
│   ├── deckkit.py
│   └── build_deck.py
├── references/
│   ├── design_spec.md
│   └── api_reference.md
├── examples/
│   ├── sample_spec.json
│   └── theme_blue.json
├── requirements.txt
└── README.md
```

MIT License.
