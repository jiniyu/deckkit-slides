# DeckKit API 与 JSON 规格参考

## 1. 命令行

```bash
python scripts/build_deck.py \
  --spec spec.json \
  [--out demo.pptx] \
  [--theme theme.json] \
  [--assets 图片目录] \
  [--strict] \
  [--report report.json]
```

| 参数 | 含义 | 必填 | 默认 |
| :--- | :--- | :--- | :--- |
| `--spec` | 页面规格 JSON 路径 | 是 | — |
| `--out` | 覆盖输出 `.pptx` 路径 | 否 | `spec.config.out`（再默认 `deck.pptx`） |
| `--theme` | 主题覆盖 JSON，键名同 `Theme` 字段 | 否 | — |
| `--assets` | 图片目录，覆盖 `spec.config.assets` | 否 | `.` |
| `--strict` | 文本溢出时报错终止 | 否 | 关 |
| `--report` | 将自检报告写入 JSON | 否 | 仅打印到终端 |

## 2. 顶层 JSON 字段

| 字段 | 类型 | 含义 |
| :--- | :--- | :--- |
| `theme` | object | 主题覆盖，见 `Theme` 字段表 |
| `config` | object | 汇报元信息，见 `DeckConfig` 字段表 |
| `slides` | array | 页面数组，按顺序生成 |

### Theme 字段

| 字段 | 类型 | 默认值 | 说明 |
| :--- | :--- | :--- | :--- |
| `pri` / `pri_t` / `neutral` | str | `#A5342A` / `#F4EEEB` / `#C9D1D6` | 主色、浅调、中性灰 |
| `bg` / `card` | str | `#F5F6F7` / `#FFFFFF` | 底色、卡片色 |
| `ink` / `ink2` / `ink3` | str | `#1A1D1F` / `#555A5E` / `#8A8F94` | 三级墨色 |
| `line` / `line2` | str | `#DDE1E4` / `#ECEEEF` | 分隔线 |
| `ea` / `latin` | str | `Hiragino Sans GB` / `Helvetica Neue` | 中英文字体 |
| `t_title` / `t_body` / `t_meta` | int | `40` / `20` / `12` | 三档字号 |
| `w` / `h` / `mx` / `gut` / `cols` | float/int | `13.333` / `7.5` / `0.6` / `0.2` / `12` | 画布与栅格 |

### DeckConfig 字段

| 字段 | 类型 | 默认值 | 说明 |
| :--- | :--- | :--- | :--- |
| `out` | str | `deck.pptx` | 输出路径 |
| `assets` | str | `.` | 图片搜索目录 |
| `footer` | str | `""` | 页脚文字 |
| `total` | int / null | `null` | 总页数；省略时取 `len(slides)` |
| `source` | str | `""` | 默认来源脚注 |

## 3. 页面对象

| 字段 | 类型 | 说明 |
| :--- | :--- | :--- |
| `type` | `cover` / `content` | 封面页或内容页 |
| `kicker` | str | 栏目小标题 |
| `title` | str | 页标题 |
| `subtitle` | str | 仅封面：副标题 |
| `meta` | str | 仅封面：底部元信息（汇报人/日期） |
| `source` | str | 来源脚注；省略用 `config.source` |
| `page` | int | 页码；省略按序号 |
| `show_page` | bool | 封面是否显示页码，默认 `false` |
| `blocks` | array | 内容页的块列表，按绘制顺序 |

## 4. 坐标表示

`x` / `w` / `cw` / `total_w` 等横向字段支持两种写法：

- 绝对英寸：`2.4`
- 栅格表达式：`{"col": 1}`（第 i 栏左边界，1-based）、`{"span": 6}`（跨 6 栏宽度）

纵向 `y` / `y_base` / `h` 一律为绝对英寸浮点数。

## 5. 块类型参数表

所有块都有 `kind` 字段。

| `kind` | 必填字段 | 可选字段 | 说明 |
| :--- | :--- | :--- | :--- |
| `text` | `lines` 或 `text` | `x,y,w,h,size,color,bold,space` | 多段文本；换行用 `\n` |
| `tb_run` | `parts` | `x,y,w,h,size,color` | 单段混合样式，`parts` 为 `[[文本, 颜色, 是否加粗], ...]` |
| `bullets` | `items` | `x,y,w,h,size,space` | 自动加 `• ` 前缀 |
| `card_notes` | `notes` | `x,y0,w,h,top,gap,body_gap` | 白卡片 + 主色小标题 + 正文；`notes` 为 `[[标题, 正文], ...]` |
| `rule_table` | `widths`, `rows` | `x,y,head_h,row_h,bold_first` | 三线表；`widths` 为各列英寸宽度数组，`rows[0]` 为表头 |
| `barchart` | `groups` | `x,y_base,unit,bar_w,gap` | 单系列柱图，`groups` 为 `[[标签, 数值], ...]` |
| `group_bars` | `series` | `x,y_base,unit,bar_w,inner,group_gap` | 分组柱图，`series` 为 `[[系列名, [数值...]], ...]` |
| `linechart` | `xs`, `series`, `ymin`, `ymax` | `x,y,w,h,ticks,labels,ylab` | 折线图；`series` 为 `[[名称, [y...], 颜色, 虚线偏移?, 线宽?], ...]` |
| `forest` | `rows`, `xmin`, `xmax` | `x,y,w,label_w` | 森林图；`rows` 为 `[[标签, 点估计, 下界, 上界], ...]` |
| `matrix` | `cols`, `rows`, `cells` | `x,y,cw,ch,lw` | 矩阵；`cells` 为二维文本数组，`lw` 为行标签宽 |
| `chain` | `items` | `x,y,total_w,h,gap` | 流程链；`items` 为 `[[标题, 副标题], ...]` |
| `legend` | `items` | `x,y,size` | 图例；`items` 为 `[[文本, 颜色], ...]` |
| `figure` | `name` | `x,y,w,cap,cap_w,ratio,assets` | 插图；只给 `w`，按原图像素比例算高；`ratio` 可强制宽高比 |
| `line` | `x1,y1,x2,y2` | `color,width` | 直线 |
| `box` | — | `x,y,w,h,fill,outline,ow` | 矩形（填充/描边） |

## 6. Python 直接调用

```python
from deckkit import Deck, DeckConfig, Theme

deck = Deck(Theme(pri="#1F5E8C"), DeckConfig(out="report.pptx", footer="组会汇报"))
s = deck.new_slide(kicker="研究背景", title="核心问题", page=2, source="Huang et al. (2025)")
deck.tb(s, deck.col(1), 2.10, deck.span(6), 2.2, ["要点一", "要点二"])
deck.rule_table(s, deck.col(7), 2.10, [2.0, 3.0], [["指标", "数值"], ["样本量", "210"]])
report = deck.save(strict=True)
```

### Deck 主要方法

| 方法 | 用途 |
| :--- | :--- |
| `col(i)` / `span(n)` | 栅格坐标 |
| `mwidth(text, size, bold)` / `nlines(text, w, size, bold)` | 逐字量宽 / 估行数 |
| `new_slide(kicker, title, page, cover, source)` | 新建统一页眉页脚的页面 |
| `tb` / `tb_run` | 文本框 / 混合样式文本 |
| `rule_table` / `legend` / `card_notes` | 三线表 / 图例 / 卡片 |
| `barchart` / `group_bars` / `linechart` / `forest` / `matrix` / `chain` | 学术图表组件 |
| `figure` | 按像素比例插图并加图注 |
| `line` / `dashed` / `box` / `frame` / `arrow` | 基础绘图原语 |
| `check_overflow(tol=0.15)` | 返回疑似溢出清单 |
| `save(path=None, strict=False)` | 保存并返回 `{"out", "slides", "overflow"}` |

## 7. 自检报告格式

```json
{
  "out": "demo.pptx",
  "slides": 8,
  "overflow": [
    {"page": 7, "text": "矩阵行标签…", "need": 0.86, "box_h": 0.62}
  ]
}
```

`overflow` 为空即通过；`--strict` 下非空会抛 `RuntimeError`。
