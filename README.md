<div align="center">
  <h1>DeckKit Slides</h1>
  <p><strong>参数化学术汇报版式内核 —— 把视觉规则和内容彻底分开，生成不溢出的 PPTX。</strong></p>
  <p>12 栏栅格 · 三档字号 · 单主色 · 三线表 · 森林图 · 中西文逐字量宽 · 溢出自检</p>
  <p>
    <img src="https://img.shields.io/badge/python-3.9%2B-blue?style=flat-square&logo=python&logoColor=white" alt="Python 3.9+">
    <img src="https://img.shields.io/badge/output-PPTX-orange?style=flat-square" alt="PPTX">
    <img src="https://img.shields.io/badge/license-MIT-lightgrey?style=flat-square" alt="MIT">
  </p>
</div>

一套在 6 份以上论文精读、组会汇报里反复打磨过的 PPT 版式引擎。它不替你写内容，而是锁死「怎么排版」：16:9 画布、12 栏栅格、40/20/12 三档字号、单主色 + 中性灰、无渐变无阴影无圆角、三线表与森林图等学术图表原语，并在生成阶段用中西文逐字量宽提前发现文字溢出。

---

## 教程导航

| 步骤 | 你要做的事 | 做完的标志 |
| :--- | :--- | :--- |
| [第一步](#第一步准备环境) | 安装依赖并确认字体 | 能跑通示例命令 |
| [第二步](#第二步选一种用法) | 选 JSON 驱动或 Python 编排 | 确定好用法 |
| [第三步](#第三步写页面规格json) | 按字段表写 `spec.json` | 页面结构与内容齐全 |
| [第四步](#第四步生成与自检) | 生成 PPTX 并处理溢出 | `--strict` 通过、0 处溢出 |
| [第五步](#第五步换主题与插图) | 换主色、加论文原图 | 主题与图片正确显示 |
| [参考](#参考资料) | 查设计依据与完整字段表 | — |

---

## 第一步：准备环境

> **目标**：装好 `python-pptx`、`pillow`、`lxml`，并确认系统有中文字体。

```bash
python --version    # 需 3.9+
pip install python-pptx pillow lxml
```

**如何确认成功**：直接跑内置示例。

```bash
python scripts/build_deck.py --spec examples/sample_spec.json --out demo.pptx --strict
```

终端打印 `[DeckKit] 已生成 demo.pptx（8 页，疑似溢出 0 处）`，且当前目录出现 `demo.pptx`，即环境就绪。

> [!NOTE]
> 量宽依赖本机字体文件：macOS 用 `Hiragino Sans GB` + `Helvetica Neue`，Windows 会自动回退到候选列表中的 `msyh.ttc` / `arial.ttf`。若都找不到，量宽会退化为粗略估算，建议在 `Theme.ea` / `Theme.latin` 里指定本机存在的字体。

---

## 第二步：选一种用法

| 用法 | 适合谁 | 入口 |
| :--- | :--- | :--- |
| **JSON 驱动**（推荐） | 内容已整理成大纲，想快速出稿、可版本化管理 | `scripts/build_deck.py --spec spec.json` |
| **Python 编排** | 需要循环生成、条件分支或复用单个绘图原语 | `from deckkit import Deck, Theme, DeckConfig` |

两种用法共用同一个版式内核 `scripts/deckkit.py`，视觉约束完全一致。

---

## 第三步：写页面规格 JSON

> **目标**：把每页的 `kicker`、`title`、内容块写成结构化 JSON。

顶层由 `theme`、`config`、`slides` 三部分组成（均可按需省略，有默认值）：

```json
{
  "config": {"out": "group_meeting.pptx", "footer": "组会汇报", "source": "Huang et al. (2025)"},
  "slides": [
    {"type": "cover", "kicker": "组会汇报", "title": "论文标题", "subtitle": "副标题", "meta": "汇报人 / 日期"},
    {"type": "content", "kicker": "01 / 背景", "title": "核心问题", "blocks": [
      {"kind": "bullets", "x": {"col": 1}, "y": 2.20, "w": {"span": 6}, "h": 3.20,
       "items": ["要点一", "要点二"]},
      {"kind": "rule_table", "x": {"col": 7}, "y": 2.20,
       "widths": [2.0, 3.0], "rows": [["指标", "数值"], ["样本量", "210"]]}
    ]}
  ]
}
```

**横向坐标有两种写法**：绝对英寸 `2.4`，或栅格 `{"col": 1}`（第 1 栏左边界）/ `{"span": 6}`（跨 6 栏宽度）。纵向 `y` / `h` 一律绝对英寸。

### 块类型速查

| `kind` | 作用 | 核心字段 |
| :--- | :--- | :--- |
| `text` / `tb_run` / `bullets` | 文本 / 混排 / 项目符号 | `lines` 或 `text` / `parts` / `items` |
| `card_notes` | 白卡片 + 主色小标题 | `notes: [[标题, 正文], ...]` |
| `rule_table` | 三线表 | `widths`, `rows`（首行为表头） |
| `barchart` / `group_bars` | 单系列 / 分组柱图 | `groups` / `series` |
| `linechart` | 折线图 | `xs`, `series`, `ymin`, `ymax` |
| `forest` | 森林图（点估计 + 置信区间） | `rows: [[标签, 估计, 下界, 上界], ...]` |
| `matrix` | 2×2 或 N×M 方法矩阵 | `cols`, `rows`, `cells` |
| `chain` | 流程链 | `items: [[标题, 副标题], ...]` |
| `legend` | 图例 | `items: [[文本, 颜色], ...]` |
| `figure` | 按原图比例插图 + 图注 | `name`, `w`（只给宽，自动算高） |
| `line` / `box` | 直线 / 矩形 | `x1,y1,x2,y2` / `x,y,w,h` |

完整字段表见 [`references/api_reference.md`](references/api_reference.md)，可直接照抄 [`examples/sample_spec.json`](examples/sample_spec.json) 的 8 页示例（覆盖全部块类型）。

---

## 第四步：生成与自检

> **目标**：生成 `.pptx`，并把溢出自检清零。

```bash
# 先生成并输出自检报告
python scripts/build_deck.py --spec spec.json --out group_meeting.pptx --report check.json

# 确认 0 处溢出后，用严格模式定稿（有任何溢出即报错）
python scripts/build_deck.py --spec spec.json --out group_meeting.pptx --strict
```

`check.json` 形如：

```json
{"out": "group_meeting.pptx", "slides": 8, "overflow": []}
```

**溢出怎么办**：报告里的 `page`、`text`、`need`、`box_h` 分别指出页码、文本、估算所需高度与框高。优先精简文案或加宽/加高文本框；不要把 `tol` 调大掩盖问题。

---

## 第五步：换主题与插图

> **目标**：换主色，或把论文原图按正确比例放进页面。

**换主题**：新建 `theme.json`，只写要覆盖的字段：

```json
{"pri": "#1F5E8C", "pri_t": "#EBF1F6", "ea": "Microsoft YaHei", "latin": "Arial"}
```

```bash
python scripts/build_deck.py --spec spec.json --theme theme.json --out blue.pptx --strict
```

**加论文原图**：把图片放进 `assets` 目录，在页面里加 `figure` 块，只给宽度：

```json
{"kind": "figure", "name": "fig3.png", "x": {"col": 1}, "y": 2.10,
 "w": {"span": 8}, "cap": "图 3：主效应与置信区间"}
```

脚本按图片原始像素比例自动算高，不拉伸、不裁剪；需要指定宽高比时可传 `ratio`（宽/高）。

---

## 参考资料

- [`references/design_spec.md`](references/design_spec.md) — 栅格、配色、字号、字体与量宽自检的设计依据，以及"哪些参数能改、哪些别改"。
- [`references/api_reference.md`](references/api_reference.md) — 命令行参数、JSON 顶层字段、块类型参数表、`Deck` 类方法签名与自检报告格式。
- [`examples/sample_spec.json`](examples/sample_spec.json) — 8 页完整示例。
- [`examples/theme_blue.json`](examples/theme_blue.json) — 蓝色主题示例。

---

## 目录结构

```
deckkit-slides/
├── SKILL.md                     # Skill 定义与工作流
├── scripts/
│   ├── deckkit.py               # 参数化版式内核（Theme / DeckConfig / Deck）
│   └── build_deck.py            # JSON 规格 → PPTX 命令行生成器
├── references/
│   ├── design_spec.md           # 版式设计规范
│   └── api_reference.md         # API 与 JSON 字段参考
├── examples/
│   ├── sample_spec.json         # 8 页完整示例
│   └── theme_blue.json          # 蓝色主题示例
├── requirements.txt
└── README.md
```

## 许可

MIT License.
