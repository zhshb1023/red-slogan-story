#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Render a red-slogan story-chain deck (16:9) from a story JSON.

Usage:
    python render_deck.py story.json out.pptx

The JSON contract is documented in the bundle README. This script only lays out
content; all wording and citations are decided upstream by the plugin.
"""

import json
import sys
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement

W, H = 13.333, 7.5

INK = RGBColor(0x23, 0x1C, 0x18)
RED_DEEP = RGBColor(0x6E, 0x14, 0x10)
RED = RGBColor(0x9C, 0x25, 0x1C)
RED_LIGHT = RGBColor(0xC5, 0x4B, 0x3A)
CREAM = RGBColor(0xF8, 0xF3, 0xE9)
CREAM_2 = RGBColor(0xF0, 0xE7, 0xD6)
GOLD = RGBColor(0xB2, 0x8B, 0x50)
GRAY = RGBColor(0x70, 0x67, 0x5D)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
WALL = RGBColor(0xF3, 0xEB, 0xDC)

TITLE_FONT = "Noto Serif SC"
BODY_FONT = "Microsoft YaHei"
LABEL_FONT = "Microsoft YaHei"


def set_font(run, size, color, font, bold=False, italic=False, spacing=None):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    run.font.name = font
    if spacing is not None:
        run.font._rPr.set("spc", str(int(spacing)))
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = OxmlElement("a:ea")
        rPr.append(ea)
    ea.set("typeface", font)


def add_text(slide, x, y, w, h, paragraphs, align=PP_ALIGN.LEFT,
             anchor=MSO_ANCHOR.TOP, margins=(0.0, 0.0, 0.0, 0.0), wrap=True):
    """paragraphs: list of dicts {text,size,color,font,bold,italic,align,space_before,space_after,line,spacing}"""
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = wrap
    tf.vertical_anchor = anchor
    tf.margin_left, tf.margin_right, tf.margin_top, tf.margin_bottom = [Inches(m) for m in margins]
    first = True
    for p in paragraphs:
        para = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        para.alignment = p.get("align", align)
        if p.get("space_before") is not None:
            para.space_before = Pt(p["space_before"])
        if p.get("space_after") is not None:
            para.space_after = Pt(p["space_after"])
        if p.get("line") is not None:
            para.line_spacing = p["line"]
        run = para.add_run()
        run.text = p["text"]
        set_font(run, p.get("size", 18), p.get("color", INK), p.get("font", BODY_FONT),
                 bold=p.get("bold", False), italic=p.get("italic", False), spacing=p.get("spacing"))
    return box


def add_rect(slide, x, y, w, h, fill=None, line=None, line_w=0.75, shape=MSO_SHAPE.RECTANGLE, radius=None):
    shp = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line
        shp.line.width = Pt(line_w)
    shp.shadow.inherit = False
    if radius is not None and shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        shp.adjustments[0] = radius
    if shp.has_text_frame:
        shp.text_frame.word_wrap = True
    return shp


def add_line(slide, x1, y1, x2, y2, color=GOLD, width=1.0):
    from pptx.enum.shapes import MSO_CONNECTOR
    ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    ln.line.color.rgb = color
    ln.line.width = Pt(width)
    return ln


def bg(slide, color):
    background = slide.background
    background.fill.solid()
    background.fill.fore_color.rgb = color


def page_no(slide, n, total, dark=False):
    color = RGBColor(0xE8, 0xD9, 0xC2) if dark else GRAY
    add_text(slide, W - 1.15, H - 0.52, 0.9, 0.3,
             [{"text": "%02d / %02d" % (n, total), "size": 9, "color": color, "font": LABEL_FONT}],
             align=PP_ALIGN.RIGHT)


def footer(slide, text, dark=False):
    color = RGBColor(0xD9, 0xC7, 0xAE) if dark else GRAY
    add_text(slide, 0.72, H - 0.52, 9.4, 0.3,
             [{"text": text, "size": 8.5, "color": color, "font": LABEL_FONT}])


def break_url(url, width=46):
    """Wrap a long URL at slashes so table cells do not overflow."""
    if not url or len(url) <= width:
        return url
    out, line = "", ""
    for ch in url:
        line += ch
        if len(line) >= width and ch in "/-_&?=":
            out += line + "\n"
            line = ""
    out += line
    return out


def notes(slide, text):
    if text:
        slide.notes_slide.notes_text_frame.text = text


def fmt_era(entry):
    era = entry.get("era", "")
    place = entry.get("place", "")
    return " · ".join([p for p in [era, place] if p])


def slide_cover(prs, d):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, RED_DEEP)
    add_rect(s, 0, 0, 7.55, H, fill=RED_DEEP)
    add_rect(s, 7.55, 0, W - 7.55, H, fill=WALL)
    add_rect(s, 0.42, 0.4, 0.035, H - 0.8, fill=GOLD)
    add_rect(s, 0.42, 1.05, 6.9, 0.012, fill=GOLD)
    add_rect(s, 7.75, 0.42, W - 7.55 - 0.42 - 0.2, 0.012, fill=RGBColor(0xD8, 0xC7, 0xA8))

    add_text(s, 0.75, 0.62, 5.2, 0.3, [{"text": "数智创想 · 红色铸魂", "size": 10.5,
             "color": RGBColor(0xE3, 0xC9, 0x9A), "font": LABEL_FONT, "spacing": 200}])
    add_text(s, 0.75, 1.3, 6.3, 0.32, [{"text": "红色标语故事链 · AI 生成", "size": 12,
             "color": RGBColor(0xE9, 0xD6, 0xB4), "font": LABEL_FONT}])

    slogan = d.get("slogan", "")
    size = 52 if len(slogan) <= 10 else (46 if len(slogan) <= 14 else 40)
    add_text(s, 0.72, 1.95, 6.5, 1.75, [{"text": slogan, "size": size, "color": WHITE,
             "font": TITLE_FONT, "bold": True, "line": 1.12}])
    add_text(s, 0.75, 3.9, 6.3, 0.4, [{"text": d.get("subtitle", ""), "size": 15,
             "color": RGBColor(0xEF, 0xDD, 0xBF), "font": BODY_FONT}])
    add_rect(s, 0.75, 4.42, 1.05, 0.035, fill=GOLD)
    add_text(s, 0.75, 4.62, 6.2, 0.95, [{"text": d.get("tagline", ""), "size": 12.5,
             "color": RGBColor(0xD9, 0xC3, 0xA2), "font": BODY_FONT, "line": 1.5}])

    add_text(s, 0.75, H - 1.05, 6.4, 0.55, [
        {"text": d.get("meta", {}).get("team", ""), "size": 10, "color": RGBColor(0xCF, 0xB8, 0x96),
         "font": LABEL_FONT},
        {"text": d.get("meta", {}).get("date", ""), "size": 9, "color": RGBColor(0xBE, 0xA4, 0x80),
         "font": LABEL_FONT, "space_before": 3},
    ])

    # Right wall: slogan written vertically, like a painted slogan on a wall.
    chars = [c for c in slogan if c not in "，。、！？《》“”\"' "]
    if not chars:
        chars = ["初", "心"]
    n_cols = 1 if len(chars) <= 6 else (2 if len(chars) <= 10 else 3)
    per = -(-len(chars) // n_cols)
    cols = [chars[i * per:(i + 1) * per] for i in range(n_cols)]
    cell_h = min(0.9, 4.75 / per)
    font_size = min(40, 40 * cell_h / 0.9)
    col_w = 0.86
    right_edge = W - 0.95
    top = max(1.05, (H - 1.1 - len(cols[0]) * cell_h) / 2)
    for ci, col in enumerate(cols):
        x = right_edge - (ci + 1) * col_w - 0.12 * ci
        for ri, ch in enumerate(col):
            add_text(s, x, top + ri * cell_h, col_w, cell_h * 0.95,
                     [{"text": ch, "size": font_size, "color": RED, "font": TITLE_FONT, "bold": True}],
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, right_edge - 2.9, H - 1.12, 2.9, 0.3,
             [{"text": d.get("wallNote", "墙上的字，今天还在"), "size": 9.5,
               "color": RGBColor(0x8A, 0x6E, 0x4E), "font": LABEL_FONT}], align=PP_ALIGN.RIGHT)
    add_text(s, right_edge - 2.9, H - 0.82, 2.9, 0.3,
             [{"text": "字里行间 · 见初心", "size": 9.5, "color": RGBColor(0x8A, 0x6E, 0x4E),
               "font": LABEL_FONT}], align=PP_ALIGN.RIGHT)
    notes(s, d.get("notes", {}).get("cover", ""))
    return s


def slide_chain(prs, d, n, total):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, CREAM)
    add_rect(s, 0, 0, W, 0.09, fill=RED_DEEP)
    add_text(s, 0.72, 0.5, 8.2, 0.4, [{"text": "一句话的四道关", "size": 26, "color": RED_DEEP,
             "font": TITLE_FONT, "bold": True}])
    add_text(s, 0.74, 1.02, 10.6, 0.35, [{"text": "从落笔、传开、被护住，到今天还在被讲述。故事链只讲有据可查的环节。",
             "size": 11.5, "color": GRAY, "font": BODY_FONT}])

    acts = d.get("acts", [])[:5]
    n_act = max(1, len(acts))
    margin = 0.72
    gap = 0.24
    card_w = (W - margin * 2 - gap * (n_act - 1)) / n_act
    y = 1.95
    card_h = 3.05
    for i, act in enumerate(acts):
        x = margin + i * (card_w + gap)
        add_rect(s, x, y, card_w, card_h, fill=WHITE, line=CREAM_2, line_w=1.0)
        add_rect(s, x, y, card_w, 0.06, fill=RED if i % 2 == 0 else GOLD)
        add_text(s, x + 0.22, y + 0.3, card_w - 0.4, 0.5,
                 [{"text": act.get("no", "%02d" % (i + 1)), "size": 26, "color": RED_LIGHT,
                   "font": TITLE_FONT, "bold": True}])
        add_text(s, x + 0.22, y + 0.88, card_w - 0.4, 0.75,
                 [{"text": act.get("title", ""), "size": 15, "color": INK, "font": TITLE_FONT,
                   "bold": True, "line": 1.25}])
        add_text(s, x + 0.22, y + 1.68, card_w - 0.4, 1.1,
                 [{"text": act.get("summary", ""), "size": 10, "color": GRAY, "font": BODY_FONT,
                   "line": 1.5}])
    add_rect(s, 0.72, 5.55, W - 1.44, 0.9, fill=CREAM_2)
    add_text(s, 0.98, 5.7, W - 1.9, 0.6, [{"text": d.get("chainQuote", ""), "size": 12,
             "color": RED_DEEP, "font": TITLE_FONT, "italic": True}], anchor=MSO_ANCHOR.MIDDLE)
    footer(s, d.get("meta", {}).get("footer", ""))
    page_no(s, n, total)
    notes(s, d.get("notes", {}).get("chain", ""))
    return s


def slide_act(prs, d, act, idx, n, total):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, CREAM)
    add_rect(s, 0, 0, 0.5, H, fill=RED_DEEP)
    add_text(s, 0.03, 0.42, 0.44, 0.55, [{"text": act.get("no", "%02d" % idx), "size": 21,
             "color": RGBColor(0xE8, 0xCF, 0xA8), "font": TITLE_FONT, "bold": True}],
             align=PP_ALIGN.CENTER)

    add_text(s, 1.02, 0.62, 7.0, 0.32, [{"text": act.get("kicker", "故事链"), "size": 10.5,
             "color": GOLD, "font": LABEL_FONT, "spacing": 120}])
    add_text(s, 1.02, 1.0, 7.1, 0.9, [{"text": act.get("title", ""), "size": 28, "color": RED_DEEP,
             "font": TITLE_FONT, "bold": True, "line": 1.15}])
    add_rect(s, 1.05, 2.0, 0.85, 0.03, fill=GOLD)

    body = act.get("body", [])
    if isinstance(body, str):
        body = [body]
    paras = [{"text": t, "size": 15, "color": INK, "font": BODY_FONT, "line": 1.62,
              "space_after": 10} for t in body]
    add_text(s, 1.03, 2.26, 7.05, 3.4, paras)

    src_ids = act.get("sourceIds") or []
    if src_ids:
        add_line(s, 1.05, 6.18, 7.65, 6.18, color=CREAM_2, width=1.0)
        add_text(s, 1.05, 6.28, 6.6, 0.35, [{"text": "本页依据：史料 " + " · ".join(str(x) for x in src_ids),
                 "size": 9, "color": GRAY, "font": LABEL_FONT}])

    # Evidence card
    x, y, w = 8.35, 1.0, 4.35
    card_h = 5.55
    add_rect(s, x, y, w, card_h, fill=WHITE, line=CREAM_2, line_w=1.0)
    add_rect(s, x, y, w, 0.52, fill=RED_DEEP)
    add_text(s, x + 0.22, y + 0.11, 2.4, 0.3, [{"text": "史 实 卡", "size": 10,
             "color": RGBColor(0xF1, 0xDF, 0xBE), "font": LABEL_FONT, "spacing": 300}])
    add_text(s, x + w - 1.55, y + 0.11, 1.3, 0.3, [{"text": "EVIDENCE", "size": 7.5,
             "color": RGBColor(0xC9, 0xAB, 0x7C), "font": LABEL_FONT}], align=PP_ALIGN.RIGHT)

    cy = y + 0.72
    for label, value in act.get("facts", [])[:5]:
        add_text(s, x + 0.24, cy, 1.05, 0.3, [{"text": label, "size": 9.5, "color": GRAY,
                 "font": LABEL_FONT}])
        add_text(s, x + 1.32, cy - 0.02, w - 1.58, 0.62, [{"text": value, "size": 11,
                 "color": INK, "font": BODY_FONT, "line": 1.3}])
        cy += 0.72
        add_line(s, x + 0.24, cy - 0.17, x + w - 0.24, cy - 0.17, color=CREAM_2, width=0.75)

    if act.get("quote"):
        add_rect(s, x + 0.22, y + card_h - 1.55, w - 0.44, 1.33, fill=CREAM_2)
        add_text(s, x + 0.4, y + card_h - 1.45, 0.3, 0.4, [{"text": "“", "size": 22,
                 "color": GOLD, "font": TITLE_FONT, "bold": True}])
        add_text(s, x + 0.62, y + card_h - 1.4, w - 1.0, 0.95, [{"text": act.get("quote", "") + "”",
                 "size": 10.5, "color": RED_DEEP, "font": TITLE_FONT, "line": 1.4}])
        add_text(s, x + 0.62, y + card_h - 0.52, w - 1.0, 0.3, [{"text": "— " + act.get("quoteSource", ""),
                 "size": 8.5, "color": GRAY, "font": LABEL_FONT}], align=PP_ALIGN.RIGHT)

    footer(s, d.get("meta", {}).get("footer", ""))
    page_no(s, n, total)
    notes(s, act.get("note", ""))
    return s


def slide_table(prs, d, n, total):
    rows = d.get("factsTable", [])
    if not rows:
        return None
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, CREAM)
    add_rect(s, 0, 0, W, 0.09, fill=RED_DEEP)
    add_text(s, 0.72, 0.48, 8.0, 0.4, [{"text": "史实对照", "size": 25, "color": RED_DEEP,
             "font": TITLE_FONT, "bold": True}])
    add_text(s, 0.74, 0.98, 11.2, 0.3, [{"text": "凡是写进 PPT 的年份、数字、地点，都能在这一页找到对应的史料编号。",
             "size": 11, "color": GRAY, "font": BODY_FONT}])
    cols = ["时间", "地点", "载体", "事件", "出处"]
    widths = [1.45, 2.05, 1.75, 5.65, 1.3]
    left, top = 0.72, 1.72
    tbl_w = sum(widths)
    row_h = 0.9 if len(rows) <= 4 else 0.76
    shape = s.shapes.add_table(len(rows) + 1, len(cols), Inches(left), Inches(top),
                               Inches(tbl_w), Inches(row_h * (len(rows) + 1)))
    table = shape.table
    for i, wd in enumerate(widths):
        table.columns[i].width = Inches(wd)
    for r in range(len(rows) + 1):
        table.rows[r].height = Inches(row_h)
    for ci, c in enumerate(cols):
        cell = table.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = RED_DEEP
        cell.text = ""
        p = cell.text_frame.paragraphs[0]
        run = p.add_run()
        run.text = c
        set_font(run, 10.5, WHITE, LABEL_FONT, bold=True)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.09)
    for ri, row in enumerate(rows):
        vals = [row.get("time", ""), row.get("place", ""), row.get("carrier", ""),
                row.get("event", ""), row.get("source", "")]
        for ci, v in enumerate(vals):
            cell = table.cell(ri + 1, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = WHITE if ri % 2 == 0 else CREAM_2
            cell.text = ""
            p = cell.text_frame.paragraphs[0]
            run = p.add_run()
            run.text = v
            set_font(run, 9.5 if ci != 3 else 9.5, INK, BODY_FONT)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.09)
            cell.margin_right = Inches(0.06)
    note = d.get("factsNote", "")
    if note:
        add_rect(s, 0.72, 6.28, W - 1.44, 0.52, fill=CREAM_2)
        add_text(s, 0.95, 6.33, W - 1.9, 0.42, [{"text": note, "size": 9.5, "color": RED_DEEP,
                 "font": BODY_FONT}], anchor=MSO_ANCHOR.MIDDLE)
    footer(s, d.get("meta", {}).get("footer", ""))
    page_no(s, n, total)
    notes(s, d.get("notes", {}).get("table", ""))
    return s


def slide_insight(prs, d, n, total):
    ins = d.get("insight", {})
    pts = ins.get("points", [])
    if not pts:
        return None
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, RED_DEEP)
    add_rect(s, 0, 0, W, 0.09, fill=GOLD)
    add_text(s, 0.75, 0.55, 6.2, 0.32, [{"text": "精 神 内 核", "size": 10.5,
             "color": RGBColor(0xE6, 0xC9, 0x9C), "font": LABEL_FONT, "spacing": 300}])
    add_text(s, 0.75, 0.95, 8.4, 0.7, [{"text": ins.get("title", "这句话为什么有力量"),
             "size": 28, "color": WHITE, "font": TITLE_FONT, "bold": True}])
    add_text(s, 0.75, 1.72, 11.4, 0.55, [{"text": ins.get("lead", ""), "size": 12,
             "color": RGBColor(0xE2, 0xCD, 0xB0), "font": BODY_FONT, "line": 1.5}])

    np_ = min(3, len(pts))
    margin, gap = 0.75, 0.32
    card_w = (W - margin * 2 - gap * (np_ - 1)) / np_
    y = 2.42
    for i, p in enumerate(pts[:3]):
        x = margin + i * (card_w + gap)
        add_rect(s, x, y, card_w, 3.0, fill=RGBColor(0x84, 0x1D, 0x16), line=RGBColor(0xA8, 0x50, 0x40), line_w=0.75)
        add_text(s, x + 0.3, y + 0.26, 0.8, 0.3, [{"text": "0%d" % (i + 1), "size": 10,
                 "color": RGBColor(0xD8, 0xB2, 0x7E), "font": LABEL_FONT}])
        add_text(s, x + 0.28, y + 0.62, card_w - 0.5, 0.85, [{"text": p.get("word", ""),
                 "size": 26, "color": WHITE, "font": TITLE_FONT, "bold": True, "line": 1.15}])
        add_rect(s, x + 0.3, y + 1.58, 0.55, 0.03, fill=GOLD)
        add_text(s, x + 0.28, y + 1.8, card_w - 0.52, 1.05, [{"text": p.get("text", ""),
                 "size": 11.5, "color": RGBColor(0xEC, 0xDA, 0xC2), "font": BODY_FONT, "line": 1.55}])
    if ins.get("tail"):
        add_text(s, 0.75, 5.72, W - 1.5, 0.5, [{"text": ins.get("tail", ""), "size": 11,
                 "color": RGBColor(0xE0, 0xC9, 0xAB), "font": TITLE_FONT, "italic": True}])
    footer(s, d.get("meta", {}).get("footer", ""), dark=True)
    page_no(s, n, total, dark=True)
    notes(s, d.get("notes", {}).get("insight", ""))
    return s


def slide_inherit(prs, d, n, total):
    inh = d.get("inheritance", {})
    if not inh:
        return None
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, CREAM)
    add_rect(s, 0, 0, W, 0.09, fill=RED_DEEP)
    add_text(s, 0.72, 0.5, 7.0, 0.35, [{"text": inh.get("kicker", "传 承"), "size": 10.5,
             "color": GOLD, "font": LABEL_FONT, "spacing": 300}])
    add_text(s, 0.72, 0.9, 8.6, 0.8, [{"text": inh.get("title", "今天，这句话还在"), "size": 28,
             "color": RED_DEEP, "font": TITLE_FONT, "bold": True}])
    body = inh.get("body", [])
    if isinstance(body, str):
        body = [body]
    add_text(s, 0.75, 1.95, 7.2, 2.7, [{"text": t, "size": 15.5, "color": INK, "font": BODY_FONT,
             "line": 1.7, "space_after": 12} for t in body])

    x, y, w = 8.55, 1.55, 4.05
    add_rect(s, x, y, w, 3.05, fill=WHITE, line=CREAM_2, line_w=1.0)
    add_rect(s, x, y, w, 0.06, fill=GOLD)
    add_text(s, x + 0.3, y + 0.3, w - 0.6, 0.35, [{"text": inh.get("label", "今 天"),
             "size": 10, "color": GOLD, "font": LABEL_FONT, "spacing": 250}])
    add_text(s, x + 0.3, y + 0.72, w - 0.6, 2.0, [{"text": inh.get("highlight", ""),
             "size": 13.5, "color": RED_DEEP, "font": TITLE_FONT, "line": 1.55}])
    if inh.get("quote"):
        add_text(s, x + 0.3, y + 2.62, w - 0.6, 0.3, [{"text": inh.get("quote", ""),
                 "size": 8.5, "color": GRAY, "font": LABEL_FONT}])

    timeline = inh.get("timeline") or []
    if timeline:
        top = 5.15
        add_rect(s, 0.72, top, W - 1.44, 1.25, fill=CREAM_2)
        add_line(s, 1.35, top + 0.52, W - 1.5, top + 0.52, color=RGBColor(0xD3, 0xC0, 0xA2), width=1.2)
        n_pts = len(timeline)
        span = (W - 2.8) / max(1, n_pts - 1) if n_pts > 1 else 0
        for i, pt in enumerate(timeline):
            cx = 1.35 + i * span
            add_rect(s, cx - 0.075, top + 0.45, 0.15, 0.15, fill=RED, shape=MSO_SHAPE.OVAL)
            add_text(s, cx - 0.9, top + 0.12, 1.8, 0.28, [{"text": pt.get("year", ""), "size": 11,
                     "color": RED_DEEP, "font": TITLE_FONT, "bold": True}], align=PP_ALIGN.CENTER)
            add_text(s, cx - 1.05, top + 0.78, 2.1, 0.38, [{"text": pt.get("label", ""), "size": 8.8,
                     "color": GRAY, "font": BODY_FONT}], align=PP_ALIGN.CENTER)
    footer(s, d.get("meta", {}).get("footer", ""))
    page_no(s, n, total)
    notes(s, d.get("notes", {}).get("inherit", ""))
    return s


def slide_sources(prs, d, chunk, part, total_parts, n, total):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, CREAM)
    add_rect(s, 0, 0, W, 0.09, fill=RED_DEEP)
    title = "史料出处" if total_parts == 1 else "史料出处（%d/%d）" % (part, total_parts)
    add_text(s, 0.72, 0.45, 8.0, 0.4, [{"text": title, "size": 24, "color": RED_DEEP,
             "font": TITLE_FONT, "bold": True}])
    add_text(s, 0.74, 0.94, 11.3, 0.3, [{"text": "逐条标注名称、编著者/提供方、出版信息或权威链接、引用定位；未核实到页码的只写篇目或段落，不编页码。",
             "size": 10, "color": GRAY, "font": BODY_FONT}])
    cols = ["#", "史料 / 文献名称", "编著者 / 提供方", "出版信息或权威链接", "引用定位"]
    widths = [0.42, 3.5, 1.9, 4.55, 1.8]
    left, top = 0.72, 1.62
    row_h = 0.85 if len(chunk) <= 4 else 0.8
    shape = s.shapes.add_table(len(chunk) + 1, len(cols), Inches(left), Inches(top),
                               Inches(sum(widths)), Inches(row_h * (len(chunk) + 1)))
    table = shape.table
    for i, wd in enumerate(widths):
        table.columns[i].width = Inches(wd)
    for r in range(len(chunk) + 1):
        table.rows[r].height = Inches(row_h)
    for ci, c in enumerate(cols):
        cell = table.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = RED_DEEP
        cell.text = ""
        run = cell.text_frame.paragraphs[0].add_run()
        run.text = c
        set_font(run, 9.5, WHITE, LABEL_FONT, bold=True)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.07)
    for ri, src in enumerate(chunk):
        info = src.get("info", "")
        url = src.get("url", "")
        if url:
            info = info + "\n" + break_url(url, 44) if info else break_url(url, 44)
        vals = [str(src.get("no", ri + 1)), src.get("name", ""), src.get("author", ""),
                info, src.get("locator", "")]
        for ci, v in enumerate(vals):
            cell = table.cell(ri + 1, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = WHITE if ri % 2 == 0 else CREAM_2
            cell.text = ""
            tf = cell.text_frame
            tf.word_wrap = True
            for pi, line in enumerate(str(v).split("\n")):
                p = tf.paragraphs[0] if pi == 0 else tf.add_paragraph()
                run = p.add_run()
                run.text = line
                set_font(run, 9.2 if ci in (3, 4) else 9.6, INK if ci != 0 else RED, LABEL_FONT if ci == 0 else BODY_FONT)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.07)
            cell.margin_right = Inches(0.05)
    add_text(s, 0.72, H - 0.92, 11.5, 0.35, [{"text": d.get("meta", {}).get("sourceNote", ""),
             "size": 8.5, "color": GRAY, "font": BODY_FONT}])
    footer(s, d.get("meta", {}).get("footer", ""))
    page_no(s, n, total)
    notes(s, d.get("notes", {}).get("sources", ""))
    return s


def slide_closing(prs, d, n, total):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, RED_DEEP)
    add_rect(s, 0.5, 0.5, W - 1.0, H - 1.0, fill=None, line=RGBColor(0x9A, 0x6B, 0x3C), line_w=0.9)
    add_text(s, 0, 1.65, W, 0.5, [{"text": d.get("closing", {}).get("kicker", "字 里 行 间"),
             "size": 11, "color": RGBColor(0xD9, 0xB6, 0x84), "font": LABEL_FONT, "spacing": 400}],
             align=PP_ALIGN.CENTER)
    add_text(s, 0.8, 2.2, W - 1.6, 1.5, [{"text": d.get("closing", {}).get("line", "字里行间，见初心"),
             "size": 44, "color": WHITE, "font": TITLE_FONT, "bold": True, "line": 1.2}],
             align=PP_ALIGN.CENTER)
    add_text(s, 1.2, 3.85, W - 2.4, 0.8, [{"text": d.get("closing", {}).get("sub", ""),
             "size": 13, "color": RGBColor(0xE3, 0xCE, 0xB0), "font": BODY_FONT, "line": 1.6}],
             align=PP_ALIGN.CENTER)
    add_line(s, W / 2 - 0.55, 4.95, W / 2 + 0.55, 4.95, color=GOLD, width=1.2)
    add_text(s, 1.0, 5.2, W - 2.0, 1.0, [
        {"text": d.get("meta", {}).get("team", ""), "size": 10.5, "color": RGBColor(0xD9, 0xC0, 0x9C),
         "font": LABEL_FONT, "align": PP_ALIGN.CENTER},
        {"text": d.get("closing", {}).get("aiNote", ""), "size": 8.8,
         "color": RGBColor(0xBB, 0x9F, 0x7C), "font": BODY_FONT, "align": PP_ALIGN.CENTER, "space_before": 6},
    ])
    notes(s, d.get("notes", {}).get("closing", ""))
    return s


def main():
    if len(sys.argv) < 3:
        print("usage: render_deck.py story.json out.pptx", file=sys.stderr)
        return 2
    with open(sys.argv[1], "r", encoding="utf-8") as f:
        d = json.load(f)

    prs = Presentation()
    prs.slide_width = Inches(W)
    prs.slide_height = Inches(H)

    acts = d.get("acts", [])
    sources = d.get("sources", [])
    per_page = 4
    src_chunks = [sources[i:i + per_page] for i in range(0, len(sources), per_page)] or [[]]

    total = (1 + 1 + len(acts) + (1 if d.get("factsTable") else 0)
             + (1 if d.get("insight", {}).get("points") else 0)
             + (1 if d.get("inheritance") else 0) + len(src_chunks) + 1)

    n = 1
    slide_cover(prs, d)
    n += 1
    slide_chain(prs, d, n, total)
    n += 1
    for i, act in enumerate(acts, start=1):
        slide_act(prs, d, act, i, n, total)
        n += 1
    if slide_table(prs, d, n, total) is not None:
        n += 1
    if slide_insight(prs, d, n, total) is not None:
        n += 1
    if slide_inherit(prs, d, n, total) is not None:
        n += 1
    for i, chunk in enumerate(src_chunks, start=1):
        slide_sources(prs, d, chunk, i, len(src_chunks), n, total)
        n += 1
    slide_closing(prs, d, n, total)

    prs.save(sys.argv[2])
    print(json.dumps({"ok": True, "slides": len(prs.slides._sldIdLst), "output": sys.argv[2]}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
