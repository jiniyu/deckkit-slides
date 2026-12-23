#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""JSON 规格驱动的 DeckKit PPT 生成器。

用法：
    python scripts/build_deck.py --spec examples/sample_spec.json --out demo.pptx
    python scripts/build_deck.py --spec spec.json --theme theme.json --strict

坐标可写绝对英寸，也可用 {"col": 1} / {"span": 6} 走 12 栏栅格。
"""
from __future__ import annotations

import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from deckkit import Deck, DeckConfig, Theme  # noqa: E402


def _num(v, deck: Deck) -> float:
    if isinstance(v, dict):
        if "col" in v:
            return deck.col(int(v["col"]))
        if "span" in v:
            return deck.span(int(v["span"]))
    return float(v)


def _color(v):
    return v  # deckkit 内部统一用 _rgb 解析


def _xywh(b: dict, deck: Deck):
    x = _num(b.get("x", {"col": 1}), deck)
    y = float(b.get("y", 2.10))
    w = _num(b.get("w", {"span": 12}), deck)
    h = float(b.get("h", 1.20))
    return x, y, w, h


def render_block(deck: Deck, slide, b: dict):
    kind = b["kind"]
    if kind == "text":
        x, y, w, h = _xywh(b, deck)
        deck.tb(slide, x, y, w, h, b.get("lines", b.get("text", "")),
                size=b.get("size", deck.t.t_body),
                color=b.get("color"), bold=b.get("bold", False),
                space=b.get("space", 1.3))
    elif kind == "tb_run":
        x, y, w, h = _xywh(b, deck)
        deck.tb_run(slide, x, y, w, h, b["parts"],
                    size=b.get("size", deck.t.t_body))
    elif kind == "bullets":
        x, y, w, h = _xywh(b, deck)
        lines = ["• " + str(i) for i in b["items"]]
        deck.tb(slide, x, y, w, h, lines, size=b.get("size", deck.t.t_body),
                space=b.get("space", 1.45))
    elif kind == "card_notes":
        x, _, w, h = _xywh(b, deck)
        deck.card_notes(slide, x, w, h, b["notes"], y0=float(b.get("y0", 2.06)),
                        top=b.get("top", 0.28), gap=b.get("gap", 1.04),
                        body_gap=b.get("body_gap", 0.38))
    elif kind == "rule_table":
        x = _num(b.get("x", {"col": 1}), deck)
        y = float(b.get("y", 2.10))
        deck.rule_table(slide, x, y, b["widths"], b["rows"],
                        head_h=b.get("head_h", 0.52), row_h=b.get("row_h", 0.74),
                        bold_first=b.get("bold_first", True))
    elif kind == "barchart":
        x = _num(b.get("x", {"col": 1}), deck)
        y = float(b.get("y_base", 5.60))
        deck.barchart(slide, x, y, b["groups"], unit=b.get("unit", 0.72),
                      bar_w=b.get("bar_w", 1.0), gap=b.get("gap", 1.95))
    elif kind == "group_bars":
        x = _num(b.get("x", {"col": 1}), deck)
        y = float(b.get("y_base", 5.60))
        deck.group_bars(slide, x, y, b["series"], unit=b.get("unit", 0.62),
                        bar_w=b.get("bar_w", 0.95), inner=b.get("inner", 0.18),
                        group_gap=b.get("group_gap", 3.0))
    elif kind == "linechart":
        x = _num(b.get("x", {"col": 2}), deck)
        y = float(b.get("y", 2.30))
        w = _num(b.get("w", {"span": 9}), deck)
        h = float(b.get("h", 3.30))
        deck.linechart(slide, x, y, w, h, b["xs"], b["series"],
                       b["ymin"], b["ymax"], ticks=b.get("ticks"),
                       labels=b.get("labels", True), ylab=b.get("ylab"))
    elif kind == "forest":
        x = _num(b.get("x", 3.0), deck)
        y = float(b.get("y", 2.40))
        w = _num(b.get("w", 7.5), deck)
        deck.forest(slide, x, y, w, b["rows"], b["xmin"], b["xmax"],
                    label_w=b.get("label_w", 2.30))
    elif kind == "matrix":
        x = _num(b.get("x", {"col": 1}), deck)
        y = float(b.get("y", 2.40))
        cw = _num(b.get("cw", {"span": 5}), deck)
        deck.matrix(slide, x, y, cw, b.get("ch", 1.60), b["cols"], b["rows"],
                    b["cells"], lw=b.get("lw", 0.92))
    elif kind == "chain":
        x = _num(b.get("x", {"col": 1}), deck)
        y = float(b.get("y", 3.00))
        total_w = _num(b.get("total_w", {"span": 12}), deck)
        deck.chain(slide, x, y, total_w, b["items"], h=b.get("h", 0.95),
                   gap=b.get("gap", 0.45))
    elif kind == "legend":
        x = _num(b.get("x", {"col": 1}), deck)
        y = float(b.get("y", 6.20))
        deck.legend(slide, x, y, b["items"])
    elif kind == "figure":
        x = _num(b.get("x", {"col": 1}), deck)
        y = float(b.get("y", 2.10))
        w = _num(b.get("w", {"span": 8}), deck)
        deck.figure(slide, b["name"], x, y, w, cap=b.get("cap"),
                    cap_w=b.get("cap_w"), ratio=b.get("ratio"),
                    assets=b.get("assets"))
    elif kind == "line":
        deck.line(slide, float(b["x1"]), float(b["y1"]),
                  float(b["x2"]), float(b["y2"]),
                  color=b.get("color"), width=b.get("width", 0.75))
    elif kind == "box":
        x, y, w, h = _xywh(b, deck)
        deck.box(slide, x, y, w, h, fill=b.get("fill"),
                 outline=b.get("outline"), ow=b.get("ow", 0.75))
    else:
        raise ValueError(f"未知块类型: {kind}")


def build(spec: dict, out_override=None, theme_override=None,
          assets_override=None, strict=False):
    theme = Theme.from_dict(spec.get("theme"))
    if theme_override:
        theme = Theme.from_dict({**theme.to_dict(), **theme_override})
    cfg = DeckConfig.from_dict(spec.get("config"))
    if out_override:
        cfg.out = out_override
    if assets_override:
        cfg.assets = assets_override
    slides = spec.get("slides", [])
    if cfg.total is None:
        cfg.total = len(slides)
    deck = Deck(theme, cfg)

    for idx, s in enumerate(slides, start=1):
        page = s.get("page", idx)
        if s.get("type") == "cover":
            slide = deck.new_slide(kicker=s.get("kicker"), title=s.get("title"),
                                   page=page if s.get("show_page", False) else None,
                                   cover=True, source=s.get("source"))
            if s.get("subtitle"):
                deck.tb(slide, deck.col(1), 2.55, deck.span(10), 0.60,
                        s["subtitle"], deck.t.t_body, deck.INK2, space=1.3)
            if s.get("meta"):
                deck.line(slide, deck.col(1), 5.90,
                          deck.col(1) + deck.span(10), 5.90, deck.LINE, 0.75)
                deck.tb(slide, deck.col(1), 6.08, deck.span(10), 0.34,
                        s["meta"], deck.t.t_meta, deck.INK3, space=1.0)
        else:
            slide = deck.new_slide(kicker=s.get("kicker"), title=s.get("title"),
                                   page=page, cover=False, source=s.get("source"))
            for b in s.get("blocks", []):
                render_block(deck, slide, b)
    return deck.save(strict=strict)


def main():
    ap = argparse.ArgumentParser(description="DeckKit JSON → PPTX 生成器")
    ap.add_argument("--spec", required=True, help="页面描述 JSON 路径")
    ap.add_argument("--out", help="覆盖输出 .pptx 路径")
    ap.add_argument("--theme", help="额外覆盖主题的 JSON 路径")
    ap.add_argument("--assets", help="图片目录（覆盖 spec.config.assets）")
    ap.add_argument("--strict", action="store_true", help="文本溢出时报错终止")
    ap.add_argument("--report", help="把自检报告写入 JSON 路径")
    args = ap.parse_args()

    with open(args.spec, encoding="utf-8") as f:
        spec = json.load(f)
    theme_override = None
    if args.theme:
        with open(args.theme, encoding="utf-8") as f:
            theme_override = json.load(f)
    res = build(spec, args.out, theme_override, args.assets, args.strict)
    if args.report:
        os.makedirs(os.path.dirname(os.path.abspath(args.report)), exist_ok=True)
        with open(args.report, "w", encoding="utf-8") as f:
            json.dump(res, f, ensure_ascii=False, indent=2)
    print(f"[DeckKit] 已生成 {res['out']}（{res['slides']} 页，疑似溢出 {len(res['overflow'])} 处）")


if __name__ == "__main__":
    main()
