#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""DeckKit 学术汇报版式内核。

把「视觉规则」与「汇报内容」解耦：本模块只提供画布、栅格、配色、字号、
绘图原语与文本溢出自检，不含任何具体页面内容。

设计约束（锁死，避免每份汇报各写一套）：
  - 16:9 画布，12 栏栅格，页边距 0.6 英寸，栏间距 0.2 英寸
  - 单主色 + 中性灰 + 浅灰底 + 白卡片 + 三级墨色；无渐变 / 阴影 / 圆角
  - 字号只允许三档：标题 40 / 正文 20 / 元信息 12
  - 中西文分别指定字体并直写 OOXML，防止 PowerPoint 回退字体
  - 逐字量宽（中文按 CJK 字体、英文按 Latin 字体），生成阶段即可发现溢出
"""
from __future__ import annotations

import math
import os
from dataclasses import dataclass, asdict
from typing import Any, Dict, List, Optional, Sequence, Tuple, Union

from PIL import Image, ImageFont
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt


def _rgb(value: Union[str, tuple, RGBColor]) -> RGBColor:
    if isinstance(value, RGBColor):
        return value
    if isinstance(value, str):
        s = value.lstrip("#")
        if len(s) != 6:
            raise ValueError(f"颜色须为 6 位十六进制，如 #A5342A，收到: {value}")
        return RGBColor(*(int(s[i:i + 2], 16) for i in (0, 2, 4)))
    return RGBColor(*value)


@dataclass
class Theme:
    """视觉规范。所有常量集中在此，可从 theme.json 覆盖。"""

    pri: str = "#A5342A"       # 单主色，只用于极少处强调
    pri_t: str = "#F4EEEB"     # 主色浅调
    neutral: str = "#C9D1D6"  # 中性灰（弱柱、占位）
    bg: str = "#F5F6F7"       # 页面底色
    card: str = "#FFFFFF"     # 卡片底色
    ink: str = "#1A1D1F"      # 一级文字
    ink2: str = "#555A5E"     # 二级文字
    ink3: str = "#8A8F94"     # 三级文字 / 轴线
    line: str = "#DDE1E4"     # 主分隔线
    line2: str = "#ECEEEF"    # 次分隔线
    ea: str = "Hiragino Sans GB"
    latin: str = "Helvetica Neue"
    t_title: int = 40
    t_body: int = 20
    t_meta: int = 12
    w: float = 13.333
    h: float = 7.5
    mx: float = 0.6
    gut: float = 0.2
    cols: int = 12
    kick_y: float = 0.50
    title_y: float = 0.86
    rule_y: float = 1.72
    foot_rule_y: float = 6.84
    src_y: float = 6.46

    @classmethod
    def from_dict(cls, data: Optional[Dict[str, Any]]) -> "Theme":
        return cls(**{k: v for k, v in (data or {}).items() if k in cls.__dataclass_fields__})

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


@dataclass
class DeckConfig:
    """单份汇报的元信息。"""

    out: str = "deck.pptx"
    assets: str = "."
    footer: str = ""
    total: Optional[int] = None
    source: str = ""

    @classmethod
    def from_dict(cls, data: Optional[Dict[str, Any]]) -> "DeckConfig":
        return cls(**{k: v for k, v in (data or {}).items() if k in cls.__dataclass_fields__})


_CJK_CANDIDATES = [
    "/System/Library/Fonts/Hiragino Sans GB.ttc",
    "/System/Library/Fonts/PingFang.ttc",
    "/System/Library/Fonts/STHeiti Light.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "C:/Windows/Fonts/msyh.ttc",
]
_LATIN_CANDIDATES = [
    "/System/Library/Fonts/HelveticaNeue.ttc",
    "/Library/Fonts/Arial.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    "C:/Windows/Fonts/arial.ttf",
]


def _pick_font(candidates: Sequence[str]) -> Optional[str]:
    for p in candidates:
        if os.path.exists(p):
            return p
    return None


class Deck:
    """参数化版式引擎。所有页面内容通过的方法挂在本类上。"""

    def __init__(self, theme: Optional[Theme] = None, config: Optional[DeckConfig] = None):
        self.t = theme or Theme()
        self.cfg = config or DeckConfig()
        self.prs = Presentation()
        self.prs.slide_width = Inches(self.t.w)
        self.prs.slide_height = Inches(self.t.h)
        self.BLANK = self.prs.slide_layouts[6]
        self.CW = self.t.w - 2 * self.t.mx
        self.COLW = (self.CW - (self.t.cols - 1) * self.t.gut) / self.t.cols

        for key in ("pri", "pri_t", "neutral", "bg", "card", "ink", "ink2",
                    "ink3", "line", "line2"):
            setattr(self, key.upper(), _rgb(getattr(self.t, key)))

        self._font_cache: Dict[Tuple[bool, bool], Any] = {}
        self._cjk_path = _pick_font(_CJK_CANDIDATES)
        self._latin_path = _pick_font(_LATIN_CANDIDATES)
        self._textboxes: List[Dict[str, Any]] = []

    # ── 栅格 ──────────────────────────────────────────────────────
    def col(self, i: int) -> float:
        """第 i 栏左边界（1-based）。"""
        return self.t.mx + (i - 1) * (self.COLW + self.t.gut)

    def span(self, n: int) -> float:
        """跨 n 栏的总宽度。"""
        return n * self.COLW + (n - 1) * self.t.gut

    # ── 字体与量宽 ───────────────────────────────────────────────
    def _font(self, run, size: float, bold: bool = False, color=None):
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = _rgb(color) if color is not None else self.INK
        rPr = run._r.get_or_add_rPr()
        for tag in ("a:latin", "a:ea", "a:cs"):
            for old in rPr.findall(qn(tag)):
                rPr.remove(old)
        for tag, face in (("a:latin", self.t.latin), ("a:ea", self.t.ea),
                          ("a:cs", self.t.latin)):
            el = etree.SubElement(rPr, qn(tag))
            el.set("typeface", face)

    def _pil_font(self, cjk: bool, bold: bool):
        key = (cjk, bold)
        if key not in self._font_cache:
            path = self._cjk_path if cjk else self._latin_path
            if path:
                # Hiragino Sans GB.ttc 的 index=2 为粗体，其余字库回退 0
                idx = 2 if (bold and cjk and path.endswith("Hiragino Sans GB.ttc")) else 0
                try:
                    self._font_cache[key] = ImageFont.truetype(path, 20, index=idx)
                except Exception:
                    self._font_cache[key] = ImageFont.truetype(path, 20)
            else:
                self._font_cache[key] = ImageFont.load_default()
        return self._font_cache[key]

    def mwidth(self, text: str, size: Optional[float] = None, bold: bool = False) -> float:
        """按中西文分别量宽，返回英寸。size 缺省为正文 20。"""
        size = self.t.t_body if size is None else size
        if self._cjk_path is None:
            # 无字库时的保守估算：中文 1.0em，英文 0.55em
            return sum((1.0 if ord(ch) > 127 else 0.55) for ch in str(text)) * size / 72.0
        tot = 0.0
        for ch in str(text):
            is_cjk = ord(ch) > 127
            f = self._pil_font(is_cjk, bold)
            tot += f.getlength(ch) if hasattr(f, "getlength") else f.getsize(ch)[0]
        return tot * size / self.t.t_body / 72.0

    def nlines(self, text: str, w: float, size: Optional[float] = None,
               bold: bool = False) -> int:
        """估算一段文本在宽 w（英寸）内占几行。"""
        return max(1, int(math.ceil(self.mwidth(text, size, bold) / max(w, 0.01) - 0.02)))

    # ── 基础绘图原语 ─────────────────────────────────────────────
    def tb(self, slide, x, y, w, h, lines, size=None, color=None, bold=False,
           align=PP_ALIGN.LEFT, space=1.3, anchor=MSO_ANCHOR.TOP):
        """文本框。lines 可为字符串、字符串列表，或 (文本, {size/bold/color}) 元组列表。"""
        size = self.t.t_body if size is None else size
        color = color or self.INK
        shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = shape.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = anchor
        tf.margin_left = tf.margin_right = 0
        tf.margin_top = tf.margin_bottom = 0
        items = [lines] if isinstance(lines, str) else list(lines)
        parsed = []
        for i, item in enumerate(items):
            text, kw = item if isinstance(item, tuple) else (item, {})
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = kw.get("align", align)
            p.line_spacing = kw.get("space", space)
            r = p.add_run()
            r.text = str(text)
            self._font(r, kw.get("size", size), kw.get("bold", bold),
                       kw.get("color", color))
            parsed.append((str(text), kw.get("size", size), kw.get("bold", bold),
                           kw.get("space", space)))
        self._textboxes.append({"slide": len(self.prs.slides), "x": x, "y": y,
                                "w": w, "h": h, "parsed": parsed})
        return shape

    def tb_run(self, slide, x, y, w, h, parts, size=None, color=None,
               space=1.3, anchor=MSO_ANCHOR.TOP):
        """同一段内混排多种字号/颜色。parts = [(text, {size/bold/color}), ...]。"""
        size = self.t.t_body if size is None else size
        color = color or self.INK
        shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = shape.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = anchor
        tf.margin_left = tf.margin_right = 0
        tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.line_spacing = space
        parsed = []
        text_all = ""
        for text, kw in parts:
            r = p.add_run()
            r.text = text
            self._font(r, kw.get("size", size), kw.get("bold", False),
                       kw.get("color", color))
            text_all += text
            parsed.append((text, kw.get("size", size), kw.get("bold", False), space))
        self._textboxes.append({"slide": len(self.prs.slides), "x": x, "y": y,
                                "w": w, "h": h, "parsed": parsed, "single_line": text_all})
        return shape

    def line(self, slide, x1, y1, x2, y2, color=None, width=0.75):
        c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1),
                                       Inches(x2), Inches(y2))
        c.line.color.rgb = _rgb(color) if color is not None else self.LINE
        c.line.width = Pt(width)
        return c

    def dashed(self, slide, x1, y1, x2, y2, color=None, width=1.0):
        c = self.line(slide, x1, y1, x2, y2, color or self.INK3, width)
        d = etree.SubElement(c.line._get_or_add_ln(), qn("a:prstDash"))
        d.set("val", "dash")
        return c

    def box(self, slide, x, y, w, h, fill=None, outline=None, ow=0.75):
        s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y),
                                   Inches(w), Inches(h))
        s.fill.solid()
        s.fill.fore_color.rgb = _rgb(fill) if fill is not None else self.CARD
        if outline is None:
            s.line.fill.background()
        else:
            s.line.color.rgb = _rgb(outline)
            s.line.width = Pt(ow)
        s.shadow.inherit = False
        return s

    def frame(self, slide, x, y, w, h, color=None, ow=0.75):
        """只描边的矩形：给原文图片或矩阵格加细线框。"""
        s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y),
                                   Inches(w), Inches(h))
        s.fill.background()
        s.line.color.rgb = _rgb(color) if color is not None else self.LINE
        s.line.width = Pt(ow)
        s.shadow.inherit = False
        return s

    def arrow(self, slide, x1, y1, x2, y2, color=None, width=1.0):
        c = self.line(slide, x1, y1, x2, y2, color or self.INK3, width)
        tail = etree.SubElement(c.line._get_or_add_ln(), qn("a:tailEnd"))
        tail.set("type", "triangle")
        tail.set("w", "med")
        tail.set("len", "med")
        return c

    # ── 页面骨架 ─────────────────────────────────────────────────
    def new_slide(self, kicker=None, title=None, page=None, cover=False,
                  source=None):
        s = self.prs.slides.add_slide(self.BLANK)
        s.background.fill.solid()
        s.background.fill.fore_color.rgb = self.BG
        if kicker:
            self.box(s, self.t.mx, self.t.kick_y + 0.04, 0.10, 0.10, self.INK)
            self.tb(s, self.t.mx + 0.22, self.t.kick_y, 9.0, 0.24,
                    kicker, self.t.t_meta, self.INK2, True, space=1.0)
        if title:
            self.tb(s, self.t.mx, self.t.title_y, self.CW, 0.78,
                    title, self.t.t_title, self.INK, True, space=1.15)
        if not cover:
            self.line(s, self.t.mx, self.t.rule_y,
                      self.t.mx + self.CW, self.t.rule_y, self.LINE, 0.75)
        if page is not None:
            self.line(s, self.t.mx, self.t.foot_rule_y,
                      self.t.mx + self.CW, self.t.foot_rule_y, self.LINE2, 0.75)
            if not cover and self.cfg.footer:
                self.tb(s, self.t.mx, self.t.foot_rule_y + 0.10, 9.0, 0.22,
                        self.cfg.footer, self.t.t_meta, self.INK2, space=1.0)
            pg = "%02d" % page
            if self.cfg.total:
                pg += " / %d" % self.cfg.total
            self.tb(s, self.t.mx + self.CW - 1.2, self.t.foot_rule_y + 0.10, 1.2, 0.22,
                    pg, self.t.t_meta, self.INK2, align=PP_ALIGN.RIGHT, space=1.0)
        src = source or self.cfg.source
        if src:
            self.tb(s, self.t.mx, self.t.src_y, self.CW, 0.24,
                    src, self.t.t_meta, self.INK2, space=1.0)
        return s

    # ── 表格与卡片 ───────────────────────────────────────────────
    def rule_table(self, slide, x, y, widths, rows, head_h=0.52, row_h=0.74,
                   bold_first=True):
        """三线表（表头下粗线 + 行间细线），返回结束 y。"""
        cx = x
        for i, cell in enumerate(rows[0]):
            self.tb(slide, cx, y + 0.14, widths[i] - 0.08, 0.30, cell,
                    self.t.t_body, self.INK2, True, space=1.0)
            cx += widths[i]
        self.line(slide, x, y + head_h, x + sum(widths), y + head_h, self.INK, 1.0)
        ry = y + head_h
        for row in rows[1:]:
            cx = x
            for i, cell in enumerate(row):
                self.tb(slide, cx, ry, widths[i] - 0.08, row_h, cell,
                        self.t.t_body, self.INK, bold_first and i == 0, space=1.0,
                        anchor=MSO_ANCHOR.MIDDLE)
                cx += widths[i]
            ry += row_h
            self.line(slide, x, ry, x + sum(widths), ry, self.LINE2, 0.75)
        return ry

    def legend(self, slide, x, y, items, size=None):
        """图例。items = [(label, color), ...]。"""
        size = self.t.t_body if size is None else size
        cx = x
        for label, color in items:
            self.box(slide, cx, y + 0.09, 0.16, 0.16, color)
            self.tb(slide, cx + 0.26, y, 2.0, 0.32, label, size, self.INK2, space=1.0)
            cx += 2.20

    def card_notes(self, slide, x, w, h, notes, top=0.28, gap=1.04, body_gap=0.38,
                   y0=2.06):
        """白卡 + 左侧竖线；条目按固定节奏堆叠。notes = [(标题, 正文), ...]。"""
        self.box(slide, x, y0, w, h, self.CARD, self.LINE, 0.75)
        self.box(slide, x, y0, 0.03, h, self.INK)
        y = y0 + top
        for head, body in notes:
            self.tb(slide, x + 0.42, y, w - 0.84, 0.32, head,
                    self.t.t_body, self.INK, True, space=1.0)
            self.tb(slide, x + 0.42, y + body_gap, w - 0.84, 0.40, body,
                    self.t.t_body, self.INK2, space=1.2)
            y += gap

    # ── 图表原语 ─────────────────────────────────────────────────
    def barchart(self, slide, x0, y_base, groups, unit=0.72, bar_w=1.0, gap=1.95):
        """单系列柱图。groups = [(标签, 数值, 是否高亮), ...]。"""
        for i, (label, val, hi) in enumerate(groups):
            bx = x0 + i * gap
            bh = val * unit
            self.box(slide, bx, y_base - bh, bar_w, bh,
                     self.INK if hi else self.NEUTRAL)
            self.tb(slide, bx, y_base - bh - 0.42, bar_w + 0.4, 0.32,
                    "%.2f" % val, self.t.t_body, self.PRI if hi else self.INK,
                    True, space=1.0)
            self.tb(slide, bx, y_base + 0.12, bar_w + 0.75, 0.32, label,
                    self.t.t_body, self.INK2, space=1.0)
        self.line(slide, x0 - 0.12, y_base,
                  x0 + (len(groups) - 1) * gap + bar_w + 0.35, y_base, self.LINE, 0.75)

    def group_bars(self, slide, x0, y_base, series, unit=0.62, bar_w=0.95,
                   inner=0.18, group_gap=3.0):
        """分组柱图。series = [(组标签, [数值...]), ...]，首柱中性灰、后续主色。"""
        for gi, (glabel, vals) in enumerate(series):
            gx = x0 + gi * group_gap
            for si, val in enumerate(vals):
                bx = gx + si * (bar_w + inner)
                bh = val * unit
                self.box(slide, bx, y_base - bh, bar_w, bh,
                         self.PRI if si else self.NEUTRAL)
                self.tb(slide, bx, y_base - bh - 0.40, bar_w + 0.35, 0.30,
                        "%.2f" % val, self.t.t_body, self.INK, True, space=1.0)
            self.tb(slide, gx, y_base + 0.12, 2.2, 0.32, glabel,
                    self.t.t_body, self.INK2, space=1.0)
        self.line(slide, x0 - 0.12, y_base,
                  x0 + (len(series) - 1) * group_gap + 2 * bar_w + inner + 0.35,
                  y_base, self.LINE, 0.75)

    def linechart(self, slide, x, y, w, h, xs, series, ymin, ymax, ticks=None,
                  labels=True, ylab=None):
        """极简折线：无网格无边框，仅在数据点标数值。
        series = [(名称, [值...], 颜色, y偏移[, x偏移]), ...]
        """
        self.line(slide, x, y, x, y + h, self.LINE, 0.75)
        self.line(slide, x, y + h, x + w, y + h, self.LINE, 0.75)

        def px(i):
            return x + (w * i / (len(xs) - 1) if len(xs) > 1 else w / 2.0)

        def py(v):
            return y + h - (v - ymin) / float(ymax - ymin) * h

        for t in (ticks or []):
            self.line(slide, x - 0.08, py(t), x, py(t), self.LINE, 0.75)
            self.tb(slide, x - 0.66, py(t) - 0.14, 0.55, 0.28, "%.1f" % t,
                    self.t.t_meta, self.INK3, align=PP_ALIGN.RIGHT, space=1.0)
        if ylab:
            self.tb(slide, x - 0.66, y - 0.40, 3.0, 0.28, ylab,
                    self.t.t_meta, self.INK3, space=1.0)
        for i, lab in enumerate(xs):
            self.tb(slide, px(i) - 0.60, y + h + 0.12, 1.2, 0.30, lab,
                    self.t.t_body, self.INK2, align=PP_ALIGN.CENTER, space=1.0)
        for item in series:
            name, vals, color, dy = item[:4]
            dx = item[4] if len(item) > 4 else 0.0
            color = _rgb(color)
            pts = [(px(i), py(v)) for i, v in enumerate(vals)]
            for a, b in zip(pts, pts[1:]):
                self.line(slide, a[0], a[1], b[0], b[1], color, 2.0)
            for i, (cx, cy) in enumerate(pts):
                self.box(slide, cx - 0.05, cy - 0.05, 0.10, 0.10, color)
                if labels:
                    self.tb(slide, cx - 0.40 + dx, cy + dy, 0.9, 0.30,
                            "%.2f" % vals[i], self.t.t_body,
                            color if color == self.PRI else self.INK, True,
                            align=PP_ALIGN.CENTER, space=1.0)

    def forest(self, slide, x, y, w, rows, xmin, xmax, label_w=2.30):
        """水平置信区间森林图，0 线为虚轴。rows = [(标签, 估计, 下限, 上限), ...]。"""
        def px(v):
            return x + (v - xmin) / float(xmax - xmin) * w
        self.dashed(slide, px(0), y - 0.28,
                    px(0), y + len(rows) * 0.95 + 0.06, self.INK3, 0.9)
        self.tb(slide, px(0) - 0.3, y + len(rows) * 0.95 + 0.14, 0.6, 0.26,
                "0", self.t.t_meta, self.INK3, align=PP_ALIGN.CENTER, space=1.0)
        for i, (lab, est, lo, hi) in enumerate(rows):
            cy = y + 0.30 + i * 0.95
            self.tb(slide, x - label_w, cy - 0.16, label_w - 0.30, 0.30,
                    lab, self.t.t_body, self.INK2, space=1.0)
            self.line(slide, px(lo), cy, px(hi), cy, self.INK, 2.0)
            self.line(slide, px(lo), cy - 0.09, px(lo), cy + 0.09, self.INK, 1.5)
            self.line(slide, px(hi), cy - 0.09, px(hi), cy + 0.09, self.INK, 1.5)
            self.box(slide, px(est) - 0.06, cy - 0.06, 0.12, 0.12, self.PRI)
            self.tb(slide, px(hi) + 0.14, cy - 0.15, 0.95, 0.28,
                    "%.3f" % est, self.t.t_body, self.PRI, True, space=1.0)

    def matrix(self, slide, x, y, cw, ch, cols, rows, cells, lw=0.92):
        """布局矩阵：列在上、行在左、细线格。"""
        for j, c in enumerate(cols):
            self.tb(slide, x + lw + j * cw + 0.18, y - 0.34, cw - 0.24, 0.30,
                    c, self.t.t_body, self.INK, True, space=1.0)
        for i in range(len(rows)):
            by = y + i * ch
            self.tb(slide, x, by + ch / 2 - 0.18, lw - 0.10, 0.32,
                    rows[i], self.t.t_body, self.INK, True, space=1.0)
            for j in range(len(cols)):
                bx = x + lw + j * cw
                self.box(slide, bx, by, cw, ch - 0.08, self.CARD, self.LINE, 0.75)
                self.tb(slide, bx + 0.20, by + 0.18, cw - 0.40, ch - 0.34,
                        cells[i][j], self.t.t_body, self.INK2, space=1.22)

    def chain(self, slide, x, y, total_w, items, h=0.95, gap=0.45):
        """横向链条：等宽卡片 + 细箭头。items 可为字符串或 (标题, 副标题)。"""
        n = len(items)
        bw = (total_w - (n - 1) * gap) / n
        for i, it in enumerate(items):
            bx = x + i * (bw + gap)
            self.box(slide, bx, y, bw, h, self.CARD, self.LINE, 0.75)
            head, sub = it if isinstance(it, (tuple, list)) else (it, None)
            self.tb(slide, bx + 0.16, y + (0.20 if sub else h / 2 - 0.18),
                    bw - 0.32, 0.32, head, self.t.t_body, self.INK, True, space=1.0)
            if sub:
                self.tb(slide, bx + 0.16, y + 0.56, bw - 0.32, 0.30,
                        sub, self.t.t_meta, self.INK3, space=1.0)
            if i < n - 1:
                self.arrow(slide, bx + bw + 0.07, y + h / 2,
                           bx + bw + gap - 0.07, y + h / 2, self.INK3, 1.0)

    def figure(self, slide, name, x, y, w, cap=None, cap_w=None, ratio=None,
               assets=None):
        """只给宽度，按图片原始像素比例算高；不裁剪、不拉伸，附细线框与图注。"""
        base = assets or self.cfg.assets
        path = name if os.path.isabs(name) else os.path.join(base, name)
        if not os.path.exists(path):
            raise FileNotFoundError(f"图片不存在: {path}")
        if ratio is None:
            with Image.open(path) as im:
                ratio = im.width / im.height
        h = w / ratio
        slide.shapes.add_picture(path, Inches(x), Inches(y), width=Inches(w))
        self.frame(slide, x, y, w, h, self.LINE, 0.75)
        if cap:
            self.tb(slide, x, y + h + 0.09, cap_w or w, 0.24, cap,
                    self.t.t_meta, self.INK2, space=1.0)
        return h

    # ── 自检与落盘 ───────────────────────────────────────────────
    def check_overflow(self, tol: float = 0.15) -> List[Dict[str, Any]]:
        """逐文本框估算所需高度，返回疑似溢出的清单。

        单行按 1.10em 估高；折行后的后续行才计入行距 space，避免对
        原本就紧凑的单行标签产生大量误报。
        """
        issues = []
        for rec in self._textboxes:
            def _para_h(text, size, bold, space):
                n = self.nlines(text, rec["w"], size, bold)
                return (size / 72.0 * 1.10
                        + max(0, n - 1) * size / 72.0 * space * 1.15)

            if "single_line" in rec:
                text, size, bold, space = rec["parsed"][0]
                need = _para_h(rec["single_line"], size, bold, space)
            else:
                need = 0.0
                for idx, (text, size, bold, space) in enumerate(rec["parsed"]):
                    need += _para_h(text, size, bold, space)
                    if idx < len(rec["parsed"]) - 1:
                        need += 0.04
            if need > rec["h"] * (1 + tol):
                issues.append({
                    "slide": rec["slide"],
                    "box": [round(rec[k], 2) for k in ("x", "y", "w", "h")],
                    "text": (rec.get("single_line") or " / ".join(
                        p[0] for p in rec["parsed"]))[:60],
                    "need_in": round(need, 2),
                })
        return issues

    def save(self, path: Optional[str] = None, strict: bool = False):
        """先跑溢出自检，再保存。strict=True 时发现问题直接报错。"""
        issues = self.check_overflow()
        if issues:
            msg = "\n".join(
                f"  P{i['slide']:02d} box={i['box']} 需≈{i['need_in']}in: {i['text']}"
                for i in issues
            )
            print(f"[DeckKit] 检测到 {len(issues)} 处疑似文本溢出:\n{msg}")
            if strict:
                raise ValueError(f"文本溢出自检未通过（{len(issues)} 处）")
        out = path or self.cfg.out
        os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
        self.prs.save(out)
        return {"out": out, "slides": len(self.prs.slides), "overflow": issues}
