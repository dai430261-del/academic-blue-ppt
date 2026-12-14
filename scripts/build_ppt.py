# -*- coding: utf-8 -*-
"""
Academic Blue-White PPT Builder (`academic-blue-ppt`)
Generates editable 16:9 PowerPoint (.pptx) decks from a structured deck_spec.json.
"""

import json
import os
import re
import sys
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml import parse_xml
from pptx.util import Inches, Pt

# ---------------------------------------------------------------------------
# Design Tokens
# ---------------------------------------------------------------------------
SLIDE_W = 13.333
SLIDE_H = 7.500
FONT_NAME = "Microsoft YaHei"

COLORS = {
    "CANVAS_BG": RGBColor(245, 248, 252),     # #F5F8FC
    "WHITE": RGBColor(255, 255, 255),         # #FFFFFF
    "NAVY_PRIMARY": RGBColor(22, 59, 112),    # #163B70
    "NAVY_DARK": RGBColor(15, 39, 74),        # #0F274A
    "BLUE_ACCENT": RGBColor(30, 92, 198),     # #1E5CC6
    "BLUE_SOFT": RGBColor(184, 203, 232),     # #B8CBE8
    "NAV_STRIP_BG": RGBColor(235, 241, 250),  # #EBF1FA
    "NAV_TEXT_MUTED": RGBColor(59, 77, 107),  # #3B4D6B
    "CALLOUT_BG": RGBColor(227, 238, 252),    # #E3EEFC
    "TAG_BG": RGBColor(232, 239, 250),        # #E8EFFA
    "CARD_BORDER": RGBColor(220, 229, 242),   # #DCE5F2
    "DIVIDER": RGBColor(210, 220, 235),       # #D2DCEB
    "TEXT_BODY": RGBColor(43, 52, 69),        # #2B3445
    "TEXT_MUTED": RGBColor(94, 110, 133),     # #5E6E85
    "ROW_ALT": RGBColor(243, 247, 253),       # #F3F7FD
}

TOKEN_RE = re.compile(r"(==.+?==|\*\*.+?\*\*)")


# ---------------------------------------------------------------------------
# Low-level XML & Shape Helpers
# ---------------------------------------------------------------------------
def set_slide_bg(slide, color):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def set_shape_no_line(shape):
    shape.line.fill.background()


def add_rect(slide, x, y, w, h, fill_color, border_color=None, border_pt=0.75, rounded=False, radius=0.08):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded:
        try:
            shp.adjustments[0] = radius
        except Exception:
            pass
    if fill_color is not None:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill_color
    else:
        shp.fill.background()
    if border_color is not None:
        shp.line.color.rgb = border_color
        shp.line.width = Pt(border_pt)
    else:
        set_shape_no_line(shp)
    return shp


def add_textbox(slide, x, y, w, h, anchor=MSO_ANCHOR.TOP, margin_lr=0.04, margin_tb=0.02):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(margin_lr)
    tf.margin_right = Inches(margin_lr)
    tf.margin_top = Inches(margin_tb)
    tf.margin_bottom = Inches(margin_tb)
    return tb, tf


def _apply_run_font(run, font_size, color, bold=False):
    run.font.name = FONT_NAME
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = parse_xml(f'<{tag} xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" typeface="{FONT_NAME}"/>')
            rPr.append(el)
        else:
            el.set("typeface", FONT_NAME)


def add_rich_paragraph(
    tf,
    text,
    font_size=12.5,
    color=None,
    bold=False,
    space_after=4,
    line_spacing=1.22,
    align=PP_ALIGN.LEFT,
    first_para=False,
):
    if color is None:
        color = COLORS["TEXT_BODY"]
    p = tf.paragraphs[0] if (first_para and len(tf.paragraphs) == 1 and tf.paragraphs[0].text == "") else tf.add_paragraph()
    p.alignment = align
    p.space_after = Pt(space_after)
    p.line_spacing = line_spacing

    lines = text.split("\n")
    for li, line in enumerate(lines):
        if li > 0:
            p = tf.add_paragraph()
            p.alignment = align
            p.space_after = Pt(space_after)
            p.line_spacing = line_spacing
        parts = TOKEN_RE.split(line)
        if not parts or all(pt == "" for pt in parts):
            r = p.add_run()
            r.text = ""
            _apply_run_font(r, font_size, color, bold)
            continue
        for part in parts:
            if not part:
                continue
            r = p.add_run()
            if part.startswith("==") and part.endswith("==") and len(part) > 4:
                r.text = part[2:-2]
                _apply_run_font(r, font_size, COLORS["BLUE_ACCENT"], True)
            elif part.startswith("**") and part.endswith("**") and len(part) > 4:
                r.text = part[2:-2]
                _apply_run_font(r, font_size, COLORS["NAVY_DARK"], True)
            else:
                r.text = part
                _apply_run_font(r, font_size, color, bold)
    return p


def add_tag_pill(slide, x, y, text, h=0.28, font_size=10.5):
    est_w = max(0.72, 0.24 + sum(0.145 if ord(c) > 127 else 0.088 for c in text))
    shp = add_rect(slide, x, y, est_w, h, COLORS["TAG_BG"], border_color=None, rounded=True, radius=0.22)
    tf = shp.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.06)
    tf.margin_right = Inches(0.06)
    tf.margin_top = Inches(0.01)
    tf.margin_bottom = Inches(0.01)
    add_rich_paragraph(tf, text, font_size=font_size, color=COLORS["NAVY_PRIMARY"], bold=True, space_after=0, line_spacing=1.0, align=PP_ALIGN.CENTER, first_para=True)
    return est_w


def place_image_fit(slide, img_path, left, top, width, height, pad=0.08, frame=True):
    if frame:
        add_rect(slide, left, top, width, height, COLORS["WHITE"], border_color=COLORS["CARD_BORDER"], border_pt=0.75, rounded=True, radius=0.025)
    if not img_path or not os.path.exists(img_path):
        _, tf = add_textbox(slide, left + 0.1, top + 0.1, width - 0.2, height - 0.2, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(tf, f"[Missing image: {img_path}]", font_size=11, color=COLORS["TEXT_MUTED"], align=PP_ALIGN.CENTER, first_para=True)
        return
    with Image.open(img_path) as im:
        px_w, px_h = im.size
    box_w = max(0.1, width - 2 * pad)
    box_h = max(0.1, height - 2 * pad)
    img_aspect = px_w / float(px_h)
    box_aspect = box_w / float(box_h)
    if img_aspect >= box_aspect:
        draw_w = box_w
        draw_h = box_w / img_aspect
    else:
        draw_h = box_h
        draw_w = box_h * img_aspect
    draw_x = left + (width - draw_w) / 2.0
    draw_y = top + (height - draw_h) / 2.0
    slide.shapes.add_picture(str(img_path), Inches(draw_x), Inches(draw_y), Inches(draw_w), Inches(draw_h))


def draw_chrome(slide, sections, active_section, title, page_num, source=""):
    set_slide_bg(slide, COLORS["CANVAS_BG"])
    # Top navigation strip
    add_rect(slide, 0.0, 0.0, SLIDE_W, 0.58, COLORS["NAV_STRIP_BG"])
    add_rect(slide, 0.0, 0.57, SLIDE_W, 0.012, COLORS["DIVIDER"])

    if sections:
        n = len(sections)
        margin_x = 0.50
        span_w = SLIDE_W - 2 * margin_x
        tab_w = span_w / float(n)
        for idx, sec in enumerate(sections):
            cx = margin_x + idx * tab_w
            is_active = (sec == active_section)
            if is_active:
                est_text_w = 0.45 + sum(0.19 if ord(c) > 127 else 0.11 for c in sec)
                pill_w = min(tab_w - 0.12, max(2.15, est_text_w))
                pill_x = cx + (tab_w - pill_w) / 2.0
                pill = add_rect(slide, pill_x, 0.09, pill_w, 0.40, COLORS["NAVY_PRIMARY"], rounded=True, radius=0.45)
                tf = pill.text_frame
                tf.word_wrap = False
                tf.vertical_anchor = MSO_ANCHOR.MIDDLE
                tf.margin_left = tf.margin_right = Inches(0.06)
                tf.margin_top = tf.margin_bottom = Inches(0.01)
                add_rich_paragraph(tf, sec, font_size=13, color=COLORS["WHITE"], bold=True, space_after=0, line_spacing=1.0, align=PP_ALIGN.CENTER, first_para=True)
            else:
                _, tf = add_textbox(slide, cx, 0.08, tab_w, 0.42, anchor=MSO_ANCHOR.MIDDLE)
                add_rich_paragraph(tf, sec, font_size=13, color=COLORS["NAV_TEXT_MUTED"], bold=False, space_after=0, line_spacing=1.0, align=PP_ALIGN.CENTER, first_para=True)

    # Title target dot + single-line assertion title
    outer_d = 0.22
    inner_d = 0.085
    dot_x = 0.50
    dot_y = 0.85
    outer = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(dot_x), Inches(dot_y), Inches(outer_d), Inches(outer_d))
    outer.fill.solid()
    outer.fill.fore_color.rgb = COLORS["BLUE_ACCENT"]
    set_shape_no_line(outer)

    inner_offset = (outer_d - inner_d) / 2.0
    inner = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(dot_x + inner_offset), Inches(dot_y + inner_offset), Inches(inner_d), Inches(inner_d))
    inner.fill.solid()
    inner.fill.fore_color.rgb = COLORS["WHITE"]
    set_shape_no_line(inner)

    _, tf_title = add_textbox(slide, 0.82, 0.71, 12.01, 0.50, anchor=MSO_ANCHOR.MIDDLE, margin_lr=0.02, margin_tb=0.0)
    add_rich_paragraph(tf_title, title, font_size=21.5, color=COLORS["NAVY_DARK"], bold=True, space_after=0, line_spacing=1.08, first_para=True)

    # Bottom-left subtle source/DOI citation
    if source:
        _, tf_src = add_textbox(slide, 0.50, 7.05, 11.70, 0.28, anchor=MSO_ANCHOR.MIDDLE, margin_lr=0.0, margin_tb=0.0)
        add_rich_paragraph(tf_src, source, font_size=9.5, color=COLORS["TEXT_MUTED"], bold=False, space_after=0, line_spacing=1.0, first_para=True)

    # Bottom-right page badge
    badge = add_rect(slide, 12.46, 7.03, 0.42, 0.30, COLORS["NAVY_PRIMARY"], rounded=True, radius=0.22)
    tf_b = badge.text_frame
    tf_b.word_wrap = False
    tf_b.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf_b.margin_left = tf_b.margin_right = tf_b.margin_top = tf_b.margin_bottom = Inches(0.0)
    add_rich_paragraph(tf_b, str(page_num), font_size=11, color=COLORS["WHITE"], bold=True, space_after=0, line_spacing=1.0, align=PP_ALIGN.CENTER, first_para=True)


# ---------------------------------------------------------------------------
# Layout Renderers
# ---------------------------------------------------------------------------
def render_cover(slide, spec, deck, page_num, asset_dir):
    set_slide_bg(slide, COLORS["CANVAS_BG"])
    # Left architectural navy band
    add_rect(slide, 0.0, 0.0, 0.52, SLIDE_H, COLORS["NAVY_PRIMARY"])
    add_rect(slide, 0.52, 0.0, 0.08, SLIDE_H, COLORS["BLUE_ACCENT"])

    # Clean white main card
    add_rect(slide, 0.92, 0.72, 11.80, 6.06, COLORS["WHITE"], border_color=COLORS["CARD_BORDER"], border_pt=0.75, rounded=True, radius=0.025)

    if spec.get("logo"):
        logo_path = _resolve_asset(spec["logo"], asset_dir)
        place_image_fit(slide, logo_path, 10.75, 1.10, 1.45, 1.45, pad=0.0, frame=False)

    badge_text = spec.get("badge", "学术文献汇报 · JOURNAL CLUB")
    add_tag_pill(slide, 1.45, 1.25, badge_text, h=0.34, font_size=11.5)

    # Decorative accent rule
    add_rect(slide, 1.45, 1.82, 0.95, 0.055, COLORS["BLUE_ACCENT"])

    # Main title
    _, tf_t = add_textbox(slide, 1.45, 2.02, 10.75, 1.65, anchor=MSO_ANCHOR.TOP, margin_lr=0.0, margin_tb=0.0)
    add_rich_paragraph(tf_t, spec.get("title", ""), font_size=30, color=COLORS["NAVY_DARK"], bold=True, space_after=8, line_spacing=1.22, first_para=True)

    # Subtitle
    if spec.get("subtitle"):
        _, tf_s = add_textbox(slide, 1.45, 3.72, 10.65, 0.95, anchor=MSO_ANCHOR.TOP, margin_lr=0.0, margin_tb=0.0)
        add_rich_paragraph(tf_s, spec["subtitle"], font_size=14.5, color=COLORS["NAV_TEXT_MUTED"], bold=False, space_after=4, line_spacing=1.32, first_para=True)

    # Divider above metadata
    add_rect(slide, 1.45, 4.92, 10.75, 0.015, COLORS["DIVIDER"])

    # Metadata cards
    metas = spec.get("meta", [])
    if metas:
        col_w = 10.75 / float(len(metas))
        for i, m in enumerate(metas):
            mx = 1.45 + i * col_w
            _, tf_m = add_textbox(slide, mx, 5.18, col_w - 0.25, 1.15, anchor=MSO_ANCHOR.TOP, margin_lr=0.0, margin_tb=0.0)
            add_rich_paragraph(tf_m, m.get("label", ""), font_size=11, color=COLORS["TEXT_MUTED"], bold=False, space_after=3, line_spacing=1.1, first_para=True)
            add_rich_paragraph(tf_m, m.get("value", ""), font_size=14, color=COLORS["NAVY_PRIMARY"], bold=True, space_after=0, line_spacing=1.2)


def render_toc(slide, spec, deck, page_num):
    set_slide_bg(slide, COLORS["WHITE"])
    left_w = 3.45
    add_rect(slide, 0.0, 0.0, left_w, SLIDE_H, COLORS["NAVY_PRIMARY"])

    # Centered vertical "目录" + subtle rule + "CONTENTS"
    cn_title = spec.get("cn_title", "目录")
    vertical_cn = "\n".join(list(cn_title)) if "\n" not in cn_title else cn_title
    _, tf_cn = add_textbox(slide, 0.35, 2.05, left_w - 0.70, 2.15, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(tf_cn, vertical_cn, font_size=42, color=COLORS["WHITE"], bold=True, space_after=4, line_spacing=1.15, align=PP_ALIGN.CENTER, first_para=True)

    add_rect(slide, (left_w - 0.85) / 2.0, 4.35, 0.85, 0.035, COLORS["BLUE_SOFT"])

    _, tf_en = add_textbox(slide, 0.35, 4.55, left_w - 0.70, 0.45, anchor=MSO_ANCHOR.TOP)
    add_rich_paragraph(tf_en, spec.get("en_title", "CONTENTS"), font_size=13, color=COLORS["BLUE_SOFT"], bold=False, space_after=0, line_spacing=1.0, align=PP_ALIGN.CENTER, first_para=True)

    items = spec.get("items", [])
    n = max(1, len(items))
    start_y = 1.45
    end_y = 6.25
    row_step = (end_y - start_y) / float(max(1, n - 1)) if n > 1 else 0.0

    row_x = left_w + 0.95
    row_w = SLIDE_W - row_x - 1.10

    for idx, item in enumerate(items):
        cy = start_y + idx * row_step
        # Navy square badge
        badge = add_rect(slide, row_x, cy - 0.27, 0.56, 0.56, COLORS["NAVY_PRIMARY"], rounded=True, radius=0.18)
        tf_b = badge.text_frame
        tf_b.word_wrap = False
        tf_b.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf_b.margin_left = tf_b.margin_right = tf_b.margin_top = tf_b.margin_bottom = Inches(0.0)
        add_rich_paragraph(tf_b, item.get("num", f"{idx+1:02d}"), font_size=16, color=COLORS["WHITE"], bold=True, space_after=0, line_spacing=1.0, align=PP_ALIGN.CENTER, first_para=True)

        # Title
        _, tf_item = add_textbox(slide, row_x + 0.85, cy - 0.26, row_w - 1.65, 0.52, anchor=MSO_ANCHOR.MIDDLE, margin_lr=0.0)
        add_rich_paragraph(tf_item, item.get("title", ""), font_size=20, color=COLORS["NAVY_DARK"], bold=True, space_after=0, line_spacing=1.0, first_para=True)

        # Right-aligned page label
        if item.get("page"):
            _, tf_pg = add_textbox(slide, row_x + row_w - 0.75, cy - 0.24, 0.75, 0.48, anchor=MSO_ANCHOR.MIDDLE, margin_lr=0.0)
            add_rich_paragraph(tf_pg, item["page"], font_size=14, color=COLORS["TEXT_MUTED"], bold=False, space_after=0, line_spacing=1.0, align=PP_ALIGN.RIGHT, first_para=True)

        # Horizontal divider below row
        if idx < n - 1:
            div_y = cy + row_step * 0.50
            add_rect(slide, row_x + 0.02, div_y, row_w, 0.015, COLORS["DIVIDER"])


def render_top_summary_hero_figure(slide, spec, deck, page_num, asset_dir):
    draw_chrome(slide, deck.get("sections", []), spec.get("active_section", ""), spec.get("title", ""), page_num, source=spec.get("source", ""))

    cols = spec.get("columns", [])
    n = max(1, len(cols))
    margin_x = 0.50
    total_w = SLIDE_W - 2 * margin_x
    col_w = total_w / float(n)
    top_y = 1.38
    top_h = 0.88

    for idx, col in enumerate(cols):
        cx = margin_x + idx * col_w
        if idx > 0:
            add_rect(slide, cx, top_y + 0.08, 0.014, top_h - 0.16, COLORS["DIVIDER"])
        pad_l = 0.16 if idx > 0 else 0.02
        _, tf = add_textbox(slide, cx + pad_l, top_y, col_w - pad_l - 0.12, top_h, anchor=MSO_ANCHOR.TOP)
        add_rich_paragraph(tf, col.get("text", ""), font_size=12.5, color=COLORS["TEXT_BODY"], space_after=3, line_spacing=1.28, first_para=True)

    fig = spec.get("figure", {})
    fig_path = _resolve_asset(fig.get("path", ""), asset_dir)
    place_image_fit(slide, fig_path, 0.50, 2.34, total_w, 3.84, pad=0.08, frame=True)

    # Bottom caption bar
    cap_y = 6.32
    cur_x = 0.50
    if fig.get("tag"):
        w_tag = add_tag_pill(slide, cur_x, cap_y + 0.04, fig["tag"], h=0.29, font_size=10.5)
        cur_x += w_tag + 0.18

    if fig.get("caption_title"):
        _, tf_ct = add_textbox(slide, cur_x, cap_y, 3.60, 0.36, anchor=MSO_ANCHOR.MIDDLE, margin_lr=0.0)
        add_rich_paragraph(tf_ct, fig["caption_title"], font_size=14, color=COLORS["NAVY_DARK"], bold=True, space_after=0, line_spacing=1.0, first_para=True)
        est_ct = 0.25 + sum(0.20 if ord(c) > 127 else 0.11 for c in fig["caption_title"])
        cur_x += min(3.70, max(2.20, est_ct))

    if fig.get("caption_text"):
        _, tf_cx = add_textbox(slide, cur_x, cap_y, 12.60 - cur_x, 0.36, anchor=MSO_ANCHOR.MIDDLE, margin_lr=0.0)
        add_rich_paragraph(tf_cx, fig["caption_text"], font_size=13, color=COLORS["TEXT_BODY"], space_after=0, line_spacing=1.1, first_para=True)


def render_left_figure_right_cards(slide, spec, deck, page_num, asset_dir):
    draw_chrome(slide, deck.get("sections", []), spec.get("active_section", ""), spec.get("title", ""), page_num, source=spec.get("source", ""))

    fig = spec.get("figure", {})
    fig_path = _resolve_asset(fig.get("path", ""), asset_dir)
    place_image_fit(slide, fig_path, 0.50, 1.42, 7.22, 5.42, pad=0.10, frame=True)

    cards = spec.get("cards", [])
    n = max(1, len(cards))
    rx = 7.92
    rw = 4.91
    area_top = 1.42
    area_h = 5.42
    gap = 0.22

    # Compute weighted card heights based on number of items/lines
    weights = []
    for c in cards:
        lines = sum(len(it.get("text", "").split("\n")) for it in c.get("items", []))
        weights.append(max(2.0, 1.0 + lines * 0.85))
    total_wt = sum(weights)
    avail_h = area_h - gap * (n - 1)

    cur_y = area_top
    for idx, card in enumerate(cards):
        ch = avail_h * (weights[idx] / total_wt)
        add_rect(slide, rx, cur_y, rw, ch, COLORS["WHITE"], border_color=COLORS["CARD_BORDER"], border_pt=0.75, rounded=True, radius=0.03)

        inner_y = cur_y + 0.16
        if card.get("tag"):
            add_tag_pill(slide, rx + 0.20, inner_y, card["tag"], h=0.27, font_size=10.5)
            inner_y += 0.36

        _, tf = add_textbox(slide, rx + 0.20, inner_y, rw - 0.40, cur_y + ch - inner_y - 0.12, anchor=MSO_ANCHOR.TOP, margin_lr=0.0, margin_tb=0.0)
        first = True
        for it in card.get("items", []):
            is_stat = bool(it.get("is_stat", False))
            fs = 15.0 if is_stat else 12.2
            clr = COLORS["BLUE_ACCENT"] if is_stat else COLORS["TEXT_BODY"]
            add_rich_paragraph(tf, it.get("text", ""), font_size=fs, color=clr, bold=is_stat, space_after=7 if is_stat else 6, line_spacing=1.24, first_para=first)
            first = False

        cur_y += ch + gap


def render_left_figure_right_accent_list(slide, spec, deck, page_num, asset_dir):
    draw_chrome(slide, deck.get("sections", []), spec.get("active_section", ""), spec.get("title", ""), page_num, source=spec.get("source", ""))

    fig = spec.get("figure", {})
    fig_path = _resolve_asset(fig.get("path", ""), asset_dir)
    place_image_fit(slide, fig_path, 0.50, 1.42, 7.42, 5.42, pad=0.10, frame=True)

    panel = spec.get("panel", {})
    px = 8.14
    pw = 4.69
    py = 1.42
    ph = 5.42
    add_rect(slide, px, py, pw, ph, COLORS["WHITE"], border_color=COLORS["CARD_BORDER"], border_pt=0.75, rounded=True, radius=0.03)

    cur_y = py + 0.18
    if panel.get("top_figure"):
        tf_h_box = float(panel.get("top_figure_h", 1.95))
        top_fig_path = _resolve_asset(panel["top_figure"], asset_dir)
        place_image_fit(slide, top_fig_path, px + 0.18, cur_y, pw - 0.36, tf_h_box, pad=0.04, frame=False)
        cur_y += tf_h_box + 0.04
        if panel.get("top_figure_caption"):
            _, tf_cap = add_textbox(slide, px + 0.18, cur_y, pw - 0.36, 0.24, anchor=MSO_ANCHOR.MIDDLE, margin_lr=0.0, margin_tb=0.0)
            add_rich_paragraph(tf_cap, panel["top_figure_caption"], font_size=10, color=COLORS["TEXT_MUTED"], space_after=0, line_spacing=1.05, align=PP_ALIGN.CENTER, first_para=True)
            cur_y += 0.26

    if panel.get("tag"):
        add_tag_pill(slide, px + 0.22, cur_y, panel["tag"], h=0.27, font_size=10.5)
        cur_y += 0.34

    if panel.get("heading"):
        _, tf_h = add_textbox(slide, px + 0.22, cur_y, pw - 0.44, 0.34, anchor=MSO_ANCHOR.TOP, margin_lr=0.0, margin_tb=0.0)
        add_rich_paragraph(tf_h, panel["heading"], font_size=15, color=COLORS["NAVY_DARK"], bold=True, space_after=0, line_spacing=1.1, first_para=True)
        cur_y += 0.34

    if panel.get("subtitle"):
        _, tf_s = add_textbox(slide, px + 0.22, cur_y, pw - 0.44, 0.32, anchor=MSO_ANCHOR.TOP, margin_lr=0.0, margin_tb=0.0)
        add_rich_paragraph(tf_s, panel["subtitle"], font_size=12, color=COLORS["TEXT_BODY"], space_after=0, line_spacing=1.15, first_para=True)
        cur_y += 0.34

    if panel.get("tag") or panel.get("heading") or panel.get("subtitle") or panel.get("top_figure"):
        add_rect(slide, px + 0.22, cur_y + 0.02, pw - 0.44, 0.012, COLORS["DIVIDER"])
        cur_y += 0.14

    items = panel.get("items", [])
    n = max(1, len(items))
    rem_h = (py + ph - 0.18) - cur_y
    slot_h = rem_h / float(n)
    for item in items:
        bar_h = min(0.88, slot_h - 0.14)
        add_rect(slide, px + 0.24, cur_y + 0.04, 0.055, bar_h, COLORS["BLUE_ACCENT"], rounded=True, radius=0.5)
        _, tf_i = add_textbox(slide, px + 0.40, cur_y, pw - 0.62, slot_h - 0.06, anchor=MSO_ANCHOR.TOP, margin_lr=0.0, margin_tb=0.0)
        add_rich_paragraph(tf_i, item.get("title", ""), font_size=13.8, color=COLORS["NAVY_DARK"], bold=True, space_after=3, line_spacing=1.15, first_para=True)
        add_rich_paragraph(tf_i, item.get("body", ""), font_size=11.8, color=COLORS["TEXT_BODY"], space_after=0, line_spacing=1.22)
        cur_y += slot_h


def _render_compare_col(slide, col, cx, cw, asset_dir):
    fig_h = 3.56
    fig_path = _resolve_asset(col.get("figure", ""), asset_dir)
    place_image_fit(slide, fig_path, cx, 1.42, cw, fig_h, pad=0.08, frame=True)

    cur_y = 5.12
    tags = col.get("tags", [])
    if col.get("tag"):
        tags = [col["tag"]] + list(tags)
    tx = cx
    if tags:
        for t in tags:
            tw = add_tag_pill(slide, tx, cur_y, t, h=0.27, font_size=10.5)
            tx += tw + 0.10
        cur_y += 0.34

    if col.get("heading"):
        _, tf_h = add_textbox(slide, cx, cur_y, cw, 0.34, anchor=MSO_ANCHOR.TOP, margin_lr=0.02, margin_tb=0.0)
        add_rich_paragraph(tf_h, col["heading"], font_size=14.2, color=COLORS["NAVY_DARK"], bold=True, space_after=0, line_spacing=1.12, first_para=True)
        cur_y += 0.34

    if col.get("callout"):
        callout_lines = max(1, len(col["callout"].split("\n")))
        ch = 0.24 + callout_lines * 0.22
        if len(col["callout"]) > 36 and callout_lines == 1:
            ch = 0.60
        box = add_rect(slide, cx, cur_y, cw, ch, COLORS["CALLOUT_BG"], border_color=None, rounded=True, radius=0.08)
        tf_c = box.text_frame
        tf_c.word_wrap = True
        tf_c.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf_c.margin_left = Inches(0.14)
        tf_c.margin_right = Inches(0.14)
        tf_c.margin_top = Inches(0.04)
        tf_c.margin_bottom = Inches(0.04)
        add_rich_paragraph(tf_c, col["callout"], font_size=12.0, color=COLORS["BLUE_ACCENT"], bold=True, space_after=0, line_spacing=1.22, first_para=True)
        cur_y += ch + 0.08

    paras = col.get("paragraphs", [])
    if paras:
        _, tf_p = add_textbox(slide, cx, cur_y, cw, 6.95 - cur_y, anchor=MSO_ANCHOR.TOP, margin_lr=0.02, margin_tb=0.0)
        for pi, ptxt in enumerate(paras):
            add_rich_paragraph(tf_p, ptxt, font_size=12.0, color=COLORS["TEXT_BODY"], space_after=4, line_spacing=1.22, first_para=(pi == 0))


def render_dual_figure_compare(slide, spec, deck, page_num, asset_dir):
    draw_chrome(slide, deck.get("sections", []), spec.get("active_section", ""), spec.get("title", ""), page_num, source=spec.get("source", ""))
    ratio = spec.get("split_ratio", [0.48, 0.52])
    r0 = ratio[0] / float(ratio[0] + ratio[1])
    margin_x = 0.50
    gutter = 0.32
    usable_w = SLIDE_W - 2 * margin_x - gutter
    w_left = usable_w * r0
    w_right = usable_w - w_left
    _render_compare_col(slide, spec.get("left", {}), margin_x, w_left, asset_dir)
    _render_compare_col(slide, spec.get("right", {}), margin_x + w_left + gutter, w_right, asset_dir)


def render_three_col_takeaways(slide, spec, deck, page_num, asset_dir):
    draw_chrome(slide, deck.get("sections", []), spec.get("active_section", ""), spec.get("title", ""), page_num, source=spec.get("source", ""))
    cards = spec.get("cards", [])
    n = max(1, len(cards))
    margin_x = 0.50
    gutter = 0.28
    cw = (SLIDE_W - 2 * margin_x - gutter * (n - 1)) / float(n)
    card_y = 1.44
    card_h = 4.02

    for idx, card in enumerate(cards):
        cx = margin_x + idx * (cw + gutter)
        add_rect(slide, cx, card_y, cw, card_h, COLORS["WHITE"], border_color=COLORS["CARD_BORDER"], border_pt=0.75, rounded=True, radius=0.03)
        # Top navy accent stripe
        add_rect(slide, cx, card_y, cw, 0.08, COLORS["NAVY_PRIMARY"])

        # Number badge
        num_txt = card.get("num", f"{idx+1:02d}")
        b = add_rect(slide, cx + 0.22, card_y + 0.24, 0.44, 0.36, COLORS["NAVY_PRIMARY"], rounded=True, radius=0.20)
        tf_b = b.text_frame
        tf_b.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf_b.margin_left = tf_b.margin_right = tf_b.margin_top = tf_b.margin_bottom = Inches(0.0)
        add_rich_paragraph(tf_b, num_txt, font_size=12.5, color=COLORS["WHITE"], bold=True, space_after=0, line_spacing=1.0, align=PP_ALIGN.CENTER, first_para=True)

        _, tf_h = add_textbox(slide, cx + 0.78, card_y + 0.22, cw - 0.98, 0.44, anchor=MSO_ANCHOR.MIDDLE, margin_lr=0.0)
        add_rich_paragraph(tf_h, card.get("title", ""), font_size=15, color=COLORS["NAVY_DARK"], bold=True, space_after=0, line_spacing=1.1, first_para=True)

        add_rect(slide, cx + 0.22, card_y + 0.74, cw - 0.44, 0.012, COLORS["DIVIDER"])

        _, tf_body = add_textbox(slide, cx + 0.22, card_y + 0.88, cw - 0.44, card_h - 1.04, anchor=MSO_ANCHOR.TOP, margin_lr=0.0)
        bullets = card.get("bullets", [])
        for bi, btxt in enumerate(bullets):
            add_rich_paragraph(tf_body, f"▪  {btxt}", font_size=12.3, color=COLORS["TEXT_BODY"], space_after=10, line_spacing=1.28, first_para=(bi == 0))

    banner = spec.get("banner", {})
    if banner:
        by = 5.68
        bh = 1.14
        add_rect(slide, margin_x, by, SLIDE_W - 2 * margin_x, bh, COLORS["CALLOUT_BG"], border_color=COLORS["CARD_BORDER"], border_pt=0.75, rounded=True, radius=0.04)
        cur_x = margin_x + 0.24
        if banner.get("tag"):
            tw = add_tag_pill(slide, cur_x, by + (bh - 0.30) / 2.0, banner["tag"], h=0.30, font_size=11)
            cur_x += tw + 0.20
        _, tf_bn = add_textbox(slide, cur_x, by + 0.12, SLIDE_W - margin_x - 0.24 - cur_x, bh - 0.24, anchor=MSO_ANCHOR.MIDDLE, margin_lr=0.0)
        add_rich_paragraph(tf_bn, banner.get("text", ""), font_size=13.5, color=COLORS["NAVY_DARK"], bold=False, space_after=0, line_spacing=1.30, first_para=True)


def render_data_table_and_figure(slide, spec, deck, page_num, asset_dir):
    draw_chrome(slide, deck.get("sections", []), spec.get("active_section", ""), spec.get("title", ""), page_num, source=spec.get("source", ""))
    tbl_spec = spec.get("table", {})
    headers = tbl_spec.get("headers", [])
    rows = tbl_spec.get("rows", [])
    hi_row = tbl_spec.get("highlight_row", -1)

    tx = 0.50
    ty = 1.42
    tw = 6.30
    if tbl_spec.get("tag"):
        add_tag_pill(slide, tx, ty, tbl_spec["tag"], h=0.28, font_size=10.5)
        ty += 0.36

    n_rows = 1 + len(rows)
    n_cols = max(1, len(headers))
    tbl_h = min(5.0, max(1.6, n_rows * 0.48))
    table_shape = slide.shapes.add_table(n_rows, n_cols, Inches(tx), Inches(ty), Inches(tw), Inches(tbl_h))
    table = table_shape.table

    for ci, htxt in enumerate(headers):
        cell = table.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = COLORS["NAVY_PRIMARY"]
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        add_rich_paragraph(cell.text_frame, str(htxt), font_size=12, color=COLORS["WHITE"], bold=True, space_after=0, line_spacing=1.05, align=PP_ALIGN.CENTER, first_para=True)

    for ri, row in enumerate(rows):
        is_hi = (ri == hi_row)
        bg = COLORS["CALLOUT_BG"] if is_hi else (COLORS["ROW_ALT"] if ri % 2 == 1 else COLORS["WHITE"])
        for ci, val in enumerate(row):
            cell = table.cell(ri + 1, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            add_rich_paragraph(
                cell.text_frame,
                str(val),
                font_size=11.5,
                color=COLORS["BLUE_ACCENT"] if is_hi else COLORS["TEXT_BODY"],
                bold=is_hi,
                space_after=0,
                line_spacing=1.08,
                align=PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER,
                first_para=True,
            )

    right = spec.get("right", {})
    rx = 7.05
    rw = 5.78
    if right.get("figure"):
        fig_path = _resolve_asset(right["figure"], asset_dir)
        place_image_fit(slide, fig_path, rx, 1.42, rw, 3.80, pad=0.08, frame=True)
    cur_y = 5.36
    if right.get("tag"):
        add_tag_pill(slide, rx, cur_y, right["tag"], h=0.27, font_size=10.5)
        cur_y += 0.34
    if right.get("heading"):
        _, tf_rh = add_textbox(slide, rx, cur_y, rw, 0.34, anchor=MSO_ANCHOR.TOP, margin_lr=0.02)
        add_rich_paragraph(tf_rh, right["heading"], font_size=14, color=COLORS["NAVY_DARK"], bold=True, space_after=0, line_spacing=1.1, first_para=True)
        cur_y += 0.34
    if right.get("paragraphs"):
        _, tf_rp = add_textbox(slide, rx, cur_y, rw, 6.95 - cur_y, anchor=MSO_ANCHOR.TOP, margin_lr=0.02)
        for pi, ptxt in enumerate(right["paragraphs"]):
            add_rich_paragraph(tf_rp, ptxt, font_size=12, color=COLORS["TEXT_BODY"], space_after=4, line_spacing=1.22, first_para=(pi == 0))


def _resolve_asset(rel_or_abs, asset_dir):
    if not rel_or_abs:
        return ""
    p = Path(rel_or_abs)
    if p.is_absolute():
        return str(p)
    return str(Path(asset_dir) / p)


RENDERERS = {
    "cover": render_cover,
    "toc": lambda s, sp, dk, pg, ad: render_toc(s, sp, dk, pg),
    "top_summary_hero_figure": render_top_summary_hero_figure,
    "left_figure_right_cards": render_left_figure_right_cards,
    "left_figure_right_accent_list": render_left_figure_right_accent_list,
    "dual_figure_compare": render_dual_figure_compare,
    "three_col_takeaways": render_three_col_takeaways,
    "data_table_and_figure": render_data_table_and_figure,
}


def build_deck(spec_path, out_pptx):
    spec_path = Path(spec_path).resolve()
    with open(spec_path, "r", encoding="utf-8") as f:
        deck = json.load(f)

    asset_base = deck.get("asset_base", "")
    asset_dir = (spec_path.parent / asset_base).resolve() if asset_base else spec_path.parent

    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    blank_layout = prs.slide_layouts[6]

    for idx, sp in enumerate(deck.get("slides", []), start=1):
        layout_name = sp.get("layout")
        if layout_name not in RENDERERS:
            raise ValueError(f"Unknown slide layout '{layout_name}' at slide {idx}")
        slide = prs.slides.add_slide(blank_layout)
        page_num = sp.get("page_num", idx)
        RENDERERS[layout_name](slide, sp, deck, page_num, asset_dir)

        notes = sp.get("notes", "")
        if notes:
            slide.notes_slide.notes_text_frame.text = notes

    out_path = Path(out_pptx).resolve()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    print(f"Built {len(prs.slides)} slides -> {out_path}")


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Usage: python build_ppt.py <deck_spec.json> <output.pptx>")
        sys.exit(1)
    build_deck(sys.argv[1], sys.argv[2])
