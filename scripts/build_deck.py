#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build a minimal, decoration-free paper-reading deck from JSON.

Supports monolingual (Chinese or English) and Chinese-English bilingual specs
in a single unified schema, with balanced vertical centering, clean bottom
margins (>= 0.58 in), aligned columns/captions, FLUFF_RULES lint (ZH & EN),
and optional PowerPoint speaker notes embedding (--notes 讲稿.md).

Usage:
  python build_deck.py deck.json -o out.pptx
  python build_deck.py deck.json -o out.pptx --notes 讲稿.md --report
  python build_deck.py deck.json --lint-only
  python build_deck.py 讲稿.md --lint-only
"""
import argparse
import json
import math
import re
import sys
from pathlib import Path

try:
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE
    from pptx.oxml.ns import qn
except ImportError:
    print("ERROR: python-pptx is required. Install with: pip install python-pptx")
    sys.exit(1)

# ---------------------------------------------------------------- constants
SLIDE_W, SLIDE_H = 13.333, 7.5
MARGIN_L = 0.70
MARGIN_R = 0.50
BODY_TOP = 1.48
BODY_BOTTOM = 6.92          # >= 0.58 in clean bottom margin on every slide

FONT_ZH = "等线"
FONT_EN = "等线"
DEFAULT_LINE_SPACING = 1.18

BLACK = RGBColor(0x00, 0x00, 0x00)
RED = RGBColor(0xFF, 0x00, 0x00)
BLUE = RGBColor(0x00, 0x70, 0xC0)
DARK_GREY = RGBColor(0x4A, 0x4A, 0x4A)
GREY = RGBColor(0x59, 0x59, 0x59)

TOKEN_RE = re.compile(r"(<rb>.*?</rb>|<bb>.*?</bb>|<r>.*?</r>|<b>.*?</b>|\*\*.*?\*\*)", re.S)
EA_SUCCESSORS = ("a:cs", "a:sym", "a:hlinkClick", "a:hlinkMouseOver", "a:rtl", "a:extLst")


# ---------------------------------------------------------------- inline markup & metrics
def parse_segments(text):
    """Split inline markup into (text, bold, color) runs."""
    segs = []
    for tok in TOKEN_RE.split(str(text)):
        if not tok:
            continue
        if tok.startswith("<rb>"):
            segs.append((tok[4:-5], True, RED))
        elif tok.startswith("<bb>"):
            segs.append((tok[4:-5], True, BLUE))
        elif tok.startswith("<r>"):
            inner = tok[3:-4]
            bold = inner.startswith("**") and inner.endswith("**") and len(inner) > 4
            segs.append((inner[2:-2] if bold else inner, bold, RED))
        elif tok.startswith("<b>"):
            inner = tok[3:-4]
            bold = inner.startswith("**") and inner.endswith("**") and len(inner) > 4
            segs.append((inner[2:-2] if bold else inner, bold, BLUE))
        elif tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            segs.append((tok[2:-2], True, None))
        else:
            segs.append((tok, False, None))
    return segs or [("", False, None)]


def plain(text):
    return "".join(s[0] for s in parse_segments(text))


def text_units(text):
    """Approximate width of a string in em units (CJK = 1.0, latin = 0.56)."""
    u = 0.0
    for ch in text:
        if ch == "\t":
            u += 1.0
        elif ord(ch) > 0x2E7F:
            u += 1.0
        elif ch in "iljtfrI.,:;'|!()[] ":
            u += 0.34
        elif ch in "mwMW@":
            u += 0.85
        else:
            u += 0.56
    return u


def wrap_lines(text, width_pt, size_pt):
    per_line = max(1.0, width_pt / size_pt)
    total = 0
    for para in str(text).split("\n"):
        total += max(1, math.ceil(text_units(para) / per_line))
    return total


def as_bilingual(item):
    """Normalize a string or {'zh': ..., 'en': ...} dict into (primary, secondary).

    Supports:
      - string -> (str, "")
      - {'zh': '...', 'en': '...'} -> (zh, en)
      - {'en': '...'} (EN-only dict) -> (en, "")
    """
    if isinstance(item, dict):
        zh = item.get("zh") or ""
        en = item.get("en") or ""
        if not zh and en:
            return en, ""
        return zh, en
    return str(item), ""


# ---------------------------------------------------------------- pptx primitives
def _set_ea(run, name):
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = rPr.makeelement(qn("a:ea"), {})
        rPr.insert_element_before(ea, *EA_SUCCESSORS)
    ea.set("typeface", name)


def style_run(run, size, bold=False, color=BLACK, font=None):
    f = run.font
    f.name = font or FONT_EN
    f.size = Pt(size)
    f.bold = bold
    f.color.rgb = color
    _set_ea(run, FONT_ZH)


def add_textbox(slide, left, top, width, height, anchor=MSO_ANCHOR.TOP):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = anchor
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    return box


def _clear_bullet_children(pPr):
    for tag in ("a:buNone", "a:buFont", "a:buChar", "a:buAutoNum"):
        el = pPr.find(qn(tag))
        if el is not None:
            pPr.remove(el)


def set_bullet(para, char="•", indent_pt=22):
    pPr = para._p.get_or_add_pPr()
    _clear_bullet_children(pPr)
    pPr.set("marL", str(int(Pt(indent_pt))))
    pPr.set("indent", str(int(-Pt(indent_pt))))
    pPr.append(pPr.makeelement(qn("a:buFont"), {"typeface": "Arial"}))
    pPr.append(pPr.makeelement(qn("a:buChar"), {"char": char}))


def set_indented_plain(para, mar_l_pt=0):
    """Set hanging-aligned left margin with explicit buNone (no second dot)."""
    pPr = para._p.get_or_add_pPr()
    _clear_bullet_children(pPr)
    pPr.set("marL", str(int(Pt(mar_l_pt))))
    pPr.set("indent", "0")
    pPr.append(pPr.makeelement(qn("a:buNone"), {}))


def add_para(tf, text, size, bullet=False, indent_pt=22, mar_l_pt=0,
             space_before=0, space_after=4, bold=False, color=BLACK,
             align=PP_ALIGN.LEFT, first=False, line_spacing=None):
    para = tf.paragraphs[0] if first else tf.add_paragraph()
    para.alignment = align
    para.line_spacing = DEFAULT_LINE_SPACING if line_spacing is None else line_spacing
    para.space_before = Pt(space_before)
    para.space_after = Pt(space_after)
    if bullet:
        set_bullet(para, indent_pt=indent_pt)
    else:
        set_indented_plain(para, mar_l_pt=mar_l_pt)
    for txt, b, c in parse_segments(text):
        run = para.add_run()
        run.text = txt
        style_run(run, size, bold or b, c if c else color)
    return para


def add_bilingual_paras(tf, items, zh_size, en_size, bullet=True, indent_pt=22,
                        zh_color=BLACK, en_color=DARK_GREY, pair_gap=14,
                        zh_en_gap=2, zh_bold=False, en_bold=False,
                        line_spacing=DEFAULT_LINE_SPACING, align=PP_ALIGN.LEFT):
    """Render monolingual strings or bilingual (primary + secondary) items."""
    first = True
    for idx, item in enumerate(items):
        zh, en = as_bilingual(item)
        is_last = idx == len(items) - 1
        after_zh = zh_en_gap if en else (0 if is_last else pair_gap)
        add_para(
            tf, zh, zh_size, bullet=bullet, indent_pt=indent_pt,
            mar_l_pt=0, space_after=after_zh,
            bold=zh_bold, color=zh_color, align=align,
            first=first, line_spacing=line_spacing,
        )
        first = False
        if en:
            add_para(
                tf, en, en_size, bullet=False,
                mar_l_pt=indent_pt if bullet else 0,
                space_after=0 if is_last else pair_gap,
                bold=en_bold, color=en_color, align=align,
                first=False, line_spacing=line_spacing,
            )


def fit_single_line_size(text, width_in, max_size, min_size):
    """Pick the largest integer size that keeps text on a single line."""
    width_pt = width_in * 72.0 * 0.96
    units = text_units(plain(text))
    size = max_size
    while size > min_size and units * size > width_pt:
        size -= 1
    return size


def add_title_header(slide, title_spec):
    """Render single-line monolingual header or two-line bilingual header."""
    primary, secondary = as_bilingual(title_spec)
    width_in = SLIDE_W - MARGIN_L - MARGIN_R
    if secondary:
        zh_size = fit_single_line_size(primary, width_in, 34, 26)
        zh_h = (zh_size * 1.28) / 72.0
        box_zh = add_textbox(slide, MARGIN_L, 0.32, width_in, zh_h + 0.04)
        add_para(box_zh.text_frame, primary, zh_size, bullet=False, space_after=0,
                 color=BLACK, first=True, line_spacing=1.08)

        en_size = fit_single_line_size(secondary, width_in, 16, 13)
        en_top = 0.32 + zh_h + 0.04
        en_h = max(0.32, (en_size * 1.35) / 72.0)
        box_en = add_textbox(slide, MARGIN_L, en_top, width_in, en_h)
        add_para(box_en.text_frame, secondary, en_size, bullet=False, space_after=0,
                 color=GREY, first=True, line_spacing=1.10)
    else:
        title_size = fit_single_line_size(primary, width_in, 38, 26)
        title_h = (title_size * 1.32) / 72.0
        box = add_textbox(slide, MARGIN_L, 0.38, width_in, max(0.80, title_h))
        add_para(box.text_frame, primary, title_size, bullet=False, space_after=0,
                 color=BLACK, first=True, line_spacing=1.10)


def fit_picture(slide, path, left, top, width, height, align_x="center", align_y="center"):
    """Place an image inside the box preserving aspect ratio, returning (shape, rect)."""
    from PIL import Image

    with Image.open(path) as im:
        iw, ih = im.size
    ratio = iw / ih
    box_ratio = width / height
    if ratio >= box_ratio:
        w = width
        h = width / ratio
    else:
        h = height
        w = height * ratio
    if align_x == "center":
        l = left + (width - w) / 2
    elif align_x == "right":
        l = left + (width - w)
    else:
        l = left
    if align_y == "top":
        t = top
    elif align_y == "bottom":
        t = top + (height - h)
    else:
        t = top + (height - h) / 2
    pic = slide.shapes.add_picture(str(path), Inches(l), Inches(t), Inches(w), Inches(h))
    return pic, (l, t, w, h)


def add_caption(slide, text, left, top, width, size=10.5):
    box = add_textbox(slide, left, top, width, 0.30)
    add_para(box.text_frame, text, size, bullet=False, space_after=0,
             color=GREY, align=PP_ALIGN.CENTER, first=True, line_spacing=1.12)


def new_slide(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])


def estimate_bilingual_height_in(items, width_in, zh_size, en_size, bullet=True,
                                 indent_pt=22, pair_gap=14, zh_en_gap=2,
                                 line_spacing=DEFAULT_LINE_SPACING):
    """Conservative height estimate (in inches) accounting for DengXian CJK metrics."""
    w_pt = width_in * 72.0 - (indent_pt if bullet else 0)
    factor = 1.26 * line_spacing
    total_pt = 0.0
    for idx, item in enumerate(items):
        zh, en = as_bilingual(item)
        is_last = idx == len(items) - 1
        zh_lines = wrap_lines(plain(zh), w_pt, zh_size)
        total_pt += zh_lines * zh_size * factor
        if en:
            total_pt += zh_en_gap
            en_lines = wrap_lines(plain(en), w_pt, en_size)
            total_pt += en_lines * en_size * factor
        if not is_last:
            total_pt += pair_gap
    return total_pt / 72.0


def pick_bilingual_sizes(items, width_in, max_h_in, zh_pref, en_ratio=0.70,
                         bullet=True, indent_pt=22, pair_gap=14, zh_en_gap=2,
                         min_zh=14):
    """Shrink primary and secondary sizes proportionally if needed to fit max_h_in."""
    zh = zh_pref
    while zh >= min_zh:
        en = round(zh * en_ratio * 2) / 2
        if estimate_bilingual_height_in(items, width_in, zh, en, bullet,
                                        indent_pt, pair_gap, zh_en_gap) <= max_h_in:
            return zh, en
        zh -= 1
    return min_zh, round(min_zh * en_ratio * 2) / 2


# ---------------------------------------------------------------- slide builders
def build_cover(prs, spec):
    slide = new_slide(prs)
    venue = spec.get("venue", "")
    if venue:
        box = add_textbox(slide, 5.2, 0.36, SLIDE_W - 5.2 - 0.50, 0.45)
        add_para(box.text_frame, venue, 15.5, bullet=False, space_after=0,
                 align=PP_ALIGN.RIGHT, color=BLACK, first=True, line_spacing=1.15)

    raw_title = spec.get("title_en") or spec.get("title", "")
    has_zh = bool(spec.get("title_zh"))
    has_sub_en = bool(spec.get("subtitle_en"))
    # Wrap English/paper title in 《》 when Chinese subtitle is present, or keep clean quotes/text in EN-only mode
    title_main = f"《{raw_title}》" if (has_zh and not raw_title.startswith("《")) else raw_title
    en_size = spec.get("title_en_size", 36)

    if has_zh and has_sub_en:
        box = add_textbox(slide, 0.75, 1.35, SLIDE_W - 1.50, 2.30, MSO_ANCHOR.MIDDLE)
        add_para(box.text_frame, title_main, en_size, bullet=False, space_after=0,
                 align=PP_ALIGN.CENTER, color=BLACK, first=True, line_spacing=1.20)
        box_zh = add_textbox(slide, 0.90, 3.85, SLIDE_W - 1.80, 0.90, MSO_ANCHOR.MIDDLE)
        add_para(box_zh.text_frame, spec["title_zh"], 24, bullet=False, space_after=0,
                 align=PP_ALIGN.CENTER, color=BLACK, first=True, line_spacing=1.20)
        box_sub = add_textbox(slide, 0.90, 4.82, SLIDE_W - 1.80, 0.80, MSO_ANCHOR.MIDDLE)
        add_para(box_sub.text_frame, spec["subtitle_en"], 15.5, bullet=False, space_after=0,
                 align=PP_ALIGN.CENTER, color=DARK_GREY, first=True, line_spacing=1.22)
    elif has_zh:
        box = add_textbox(slide, 0.75, 1.45, SLIDE_W - 1.50, 2.50, MSO_ANCHOR.MIDDLE)
        add_para(box.text_frame, title_main, en_size, bullet=False, space_after=0,
                 align=PP_ALIGN.CENTER, color=BLACK, first=True, line_spacing=1.20)
        box_zh = add_textbox(slide, 0.90, 4.20, SLIDE_W - 1.80, 1.30, MSO_ANCHOR.MIDDLE)
        add_para(box_zh.text_frame, spec["title_zh"], 25, bullet=False, space_after=0,
                 align=PP_ALIGN.CENTER, color=BLACK, first=True, line_spacing=1.25)
    elif has_sub_en:
        box = add_textbox(slide, 0.75, 1.45, SLIDE_W - 1.50, 2.45, MSO_ANCHOR.MIDDLE)
        add_para(box.text_frame, title_main, en_size, bullet=False, space_after=0,
                 align=PP_ALIGN.CENTER, color=BLACK, first=True, line_spacing=1.20)
        box_sub = add_textbox(slide, 0.90, 4.10, SLIDE_W - 1.80, 1.25, MSO_ANCHOR.MIDDLE)
        add_para(box_sub.text_frame, spec["subtitle_en"], 20, bullet=False, space_after=0,
                 align=PP_ALIGN.CENTER, color=DARK_GREY, first=True, line_spacing=1.25)
    else:
        box = add_textbox(slide, 0.75, 1.80, SLIDE_W - 1.50, 3.20, MSO_ANCHOR.MIDDLE)
        add_para(box.text_frame, title_main, en_size, bullet=False, space_after=0,
                 align=PP_ALIGN.CENTER, color=BLACK, first=True, line_spacing=1.22)

    if spec.get("authors"):
        box = add_textbox(slide, 1.00, 6.50, SLIDE_W - 2.00, 0.45)
        add_para(box.text_frame, spec["authors"], 15, bullet=False, space_after=0,
                 align=PP_ALIGN.CENTER, color=GREY, first=True)
    return "cover"


def build_points(prs, slide_spec, root=None):
    slide = new_slide(prs)
    add_title_header(slide, slide_spec["title"])
    width = SLIDE_W - MARGIN_L - MARGIN_R
    height = BODY_BOTTOM - BODY_TOP
    items = []
    if slide_spec.get("lead"):
        items.append(slide_spec["lead"])
    items.extend(slide_spec.get("bullets", []))

    has_bi = any(as_bilingual(it)[1] for it in items)
    zh_pref = slide_spec.get("size", 24 if has_bi else 28)
    en_pref = slide_spec.get("en_size", round(zh_pref * 0.67))
    gap = slide_spec.get("gap", 22 if has_bi else 24)
    zh_sz, en_sz = pick_bilingual_sizes(
        items, width, height, zh_pref, en_ratio=en_pref / zh_pref,
        bullet=True, indent_pt=24, pair_gap=gap, zh_en_gap=3,
    )
    box = add_textbox(slide, MARGIN_L, BODY_TOP, width, height, MSO_ANCHOR.MIDDLE)
    add_bilingual_paras(
        box.text_frame, items, zh_sz, en_sz, bullet=True, indent_pt=24,
        zh_color=BLACK, en_color=DARK_GREY, pair_gap=gap, zh_en_gap=3,
    )
    return f"points(size={zh_sz})"


def build_columns(prs, slide_spec, root=None):
    slide = new_slide(prs)
    add_title_header(slide, slide_spec["title"])
    cols = slide_spec["columns"]
    n = len(cols)
    col_gap = 0.36
    width = (SLIDE_W - MARGIN_L - MARGIN_R - col_gap * (n - 1)) / n

    head_top = BODY_TOP
    has_bi_head = any(as_bilingual(c.get("head", ""))[1] for c in cols if c.get("head"))
    body_top = BODY_TOP + (0.72 if has_bi_head else 0.52)
    verdict_top = 4.92
    verdict_h = 1.00
    footer_top = 6.18
    footer_h = BODY_BOTTOM - footer_top
    body_max_h = verdict_top - body_top - 0.14

    sizes = []
    for i, col in enumerate(cols):
        left = MARGIN_L + i * (width + col_gap)
        if col.get("head"):
            h_zh, h_en = as_bilingual(col["head"])
            hbox = add_textbox(slide, left, head_top, width, 0.66 if h_en else 0.45)
            add_para(hbox.text_frame, h_zh, 19 if h_en else 22, bullet=False, space_after=1,
                     bold=True, color=BLACK, first=True, line_spacing=1.10)
            if h_en:
                add_para(hbox.text_frame, h_en, 12, bullet=False, space_after=0,
                         color=GREY, first=False, line_spacing=1.10)

        lines = col.get("lines", [])
        zh_pref = col.get("size", 15.5 if any(as_bilingual(x)[1] for x in lines) else 18)
        zh_sz, en_sz = pick_bilingual_sizes(
            lines, width, body_max_h, zh_pref, en_ratio=0.75,
            bullet=True, indent_pt=18, pair_gap=12, zh_en_gap=2, min_zh=13,
        )
        sizes.append(zh_sz)
        bbox = add_textbox(slide, left, body_top, width, body_max_h, MSO_ANCHOR.TOP)
        add_bilingual_paras(
            bbox.text_frame, lines, zh_sz, en_sz, bullet=True, indent_pt=18,
            zh_color=BLACK, en_color=DARK_GREY, pair_gap=12, zh_en_gap=2,
        )

        tail = col.get("tail")
        if tail:
            t_zh, t_en = as_bilingual(tail)
            t_sz, t_en_sz = pick_bilingual_sizes(
                [tail], width, verdict_h, col.get("tail_size", 15 if t_en else 17),
                en_ratio=0.77, bullet=False, indent_pt=0, pair_gap=0, zh_en_gap=2, min_zh=12,
            )
            tbox = add_textbox(slide, left, verdict_top, width, verdict_h, MSO_ANCHOR.TOP)
            has_zh_tags = any(c is not None or b for _, b, c in parse_segments(t_zh))
            add_para(tbox.text_frame, t_zh, t_sz, bullet=False, space_after=2 if t_en else 0,
                     color=BLACK if has_zh_tags else RED, first=True, line_spacing=1.15)
            if t_en:
                has_en_tags = any(c is not None or b for _, b, c in parse_segments(t_en))
                add_para(tbox.text_frame, t_en, t_en_sz, bullet=False, space_after=0,
                         color=DARK_GREY if has_en_tags else RED, first=False, line_spacing=1.15)

    footer = slide_spec.get("footer")
    if footer:
        fw = SLIDE_W - MARGIN_L - MARGIN_R
        f_zh, f_en = as_bilingual(footer)
        f_sz, f_en_sz = pick_bilingual_sizes(
            [footer], fw, footer_h, slide_spec.get("footer_size", 19 if f_en else 21),
            en_ratio=0.68, bullet=False, indent_pt=0, pair_gap=0, zh_en_gap=2, min_zh=15,
        )
        fbox = add_textbox(slide, MARGIN_L, footer_top, fw, footer_h, MSO_ANCHOR.MIDDLE)
        add_para(fbox.text_frame, f_zh, f_sz, bullet=False, space_after=2 if f_en else 0,
                 color=BLACK, first=True, line_spacing=1.15)
        if f_en:
            add_para(fbox.text_frame, f_en, f_en_sz, bullet=False, space_after=0,
                     color=DARK_GREY, first=False, line_spacing=1.15)
    return f"columns(cols={n}, sizes={sizes})"


def build_figure(prs, slide_spec, root):
    slide = new_slide(prs)
    add_title_header(slide, slide_spec["title"])
    side = slide_spec.get("side", "right")
    img_w = slide_spec.get("img_w", 7.30)
    text_w = slide_spec.get("text_w", 5.00)
    gutter = 0.28
    if side == "right":
        img_left, text_left = 0.30, 0.30 + img_w + gutter
    else:
        text_left, img_left = 0.30, SLIDE_W - 0.50 - img_w

    cap_h = 0.34 if slide_spec.get("caption") else 0.0
    img_top = BODY_TOP
    area_h = BODY_BOTTOM - img_top
    _, rect = fit_picture(
        slide, root / slide_spec["image"], img_left, img_top, img_w, area_h - cap_h,
        align_x="center", align_y="center",
    )
    if slide_spec.get("caption"):
        add_caption(slide, slide_spec["caption"], img_left, rect[1] + rect[3] + 0.04, img_w, 10.5)

    bullets = slide_spec.get("bullets", [])
    has_bi = any(as_bilingual(b)[1] for b in bullets)
    zh_pref = slide_spec.get("size", 19 if has_bi else 22)
    en_pref = slide_spec.get("en_size", 13.5)
    gap = slide_spec.get("gap", 18)
    zh_sz, en_sz = pick_bilingual_sizes(
        bullets, text_w, area_h, zh_pref, en_ratio=en_pref / zh_pref,
        bullet=True, indent_pt=22, pair_gap=gap, zh_en_gap=2,
    )
    box = add_textbox(slide, text_left, BODY_TOP, text_w, area_h, MSO_ANCHOR.MIDDLE)
    add_bilingual_paras(
        box.text_frame, bullets, zh_sz, en_sz, bullet=True, indent_pt=22,
        zh_color=BLACK, en_color=DARK_GREY, pair_gap=gap, zh_en_gap=2,
    )
    return f"figure(size={zh_sz})"


def build_figure_stack(prs, slide_spec, root):
    from PIL import Image

    slide = new_slide(prs)
    add_title_header(slide, slide_spec["title"])
    images = slide_spec["images"]
    img_w = slide_spec.get("img_w", 7.35)
    text_w = slide_spec.get("text_w", 4.90)
    img_left = 0.30
    text_left = img_left + img_w + 0.28
    area_h = BODY_BOTTOM - BODY_TOP
    stack_gap = 0.20
    cap_pad = 0.04
    cap_h = 0.28

    slot_h = (area_h - stack_gap * (len(images) - 1)) / len(images)
    placed = []
    for im in images:
        p = root / im["path"]
        with Image.open(p) as pil_im:
            iw, ih = pil_im.size
        ratio = iw / ih
        max_ih = slot_h - (cap_pad + cap_h if im.get("caption") else 0.0)
        if img_w / ratio <= max_ih:
            w, h = img_w, img_w / ratio
        else:
            h, w = max_ih, max_ih * ratio
        total_item_h = h + (cap_pad + cap_h if im.get("caption") else 0.0)
        placed.append((p, w, h, total_item_h, im.get("caption", "")))

    total_stack_h = sum(x[3] for x in placed) + stack_gap * (len(placed) - 1)
    cur_y = BODY_TOP + max(0.0, (area_h - total_stack_h) / 2)
    for p, w, h, _, cap in placed:
        x = img_left + (img_w - w) / 2
        slide.shapes.add_picture(str(p), Inches(x), Inches(cur_y), Inches(w), Inches(h))
        if cap:
            add_caption(slide, cap, img_left, cur_y + h + cap_pad, img_w, 10.5)
            cur_y += h + cap_pad + cap_h + stack_gap
        else:
            cur_y += h + stack_gap

    bullets = slide_spec.get("bullets", [])
    has_bi = any(as_bilingual(b)[1] for b in bullets)
    zh_pref = slide_spec.get("size", 19 if has_bi else 21)
    en_pref = slide_spec.get("en_size", 13.5)
    gap = slide_spec.get("gap", 18)
    zh_sz, en_sz = pick_bilingual_sizes(
        bullets, text_w, area_h, zh_pref, en_ratio=en_pref / zh_pref,
        bullet=True, indent_pt=22, pair_gap=gap, zh_en_gap=2,
    )
    box = add_textbox(slide, text_left, BODY_TOP, text_w, area_h, MSO_ANCHOR.MIDDLE)
    add_bilingual_paras(
        box.text_frame, bullets, zh_sz, en_sz, bullet=True, indent_pt=22,
        zh_color=BLACK, en_color=DARK_GREY, pair_gap=gap, zh_en_gap=2,
    )
    return f"figure_stack(size={zh_sz})"


def build_figure_pair(prs, slide_spec, root):
    slide = new_slide(prs)
    add_title_header(slide, slide_spec["title"])
    images = slide_spec["images"]
    n = len(images)
    total_w = SLIDE_W - 0.80
    img_gap = 0.36
    cell = (total_w - img_gap * (n - 1)) / n

    bullets = slide_spec.get("bullets", [])
    has_bi = any(as_bilingual(b)[1] for b in bullets)
    text_w = SLIDE_W - MARGIN_L - MARGIN_R
    zh_pref = slide_spec.get("size", 17.5 if has_bi else 20)
    en_pref = slide_spec.get("en_size", 12.5)
    gap = slide_spec.get("gap", 11)

    est_text_h = estimate_bilingual_height_in(
        bullets, text_w, zh_pref, en_pref, bullet=True,
        indent_pt=22, pair_gap=gap, zh_en_gap=2,
    )
    text_reserve = max(1.55 if has_bi else 1.15, est_text_h + 0.12) if bullets else 0.0
    cap_h = 0.30 if any(im.get("caption") for im in images) else 0.0
    text_gap = 0.14
    max_img_h = BODY_BOTTOM - BODY_TOP - text_reserve - cap_h - text_gap
    img_h = slide_spec.get("img_h", max(2.40, max_img_h))

    max_actual_bottom = BODY_TOP
    for i, im in enumerate(images):
        img_left = 0.40 + i * (cell + img_gap)
        _, rect = fit_picture(
            slide, root / im["path"], img_left, BODY_TOP, cell, img_h,
            align_x="center", align_y="bottom",
        )
        max_actual_bottom = max(max_actual_bottom, rect[1] + rect[3])
        if im.get("caption"):
            add_caption(slide, im["caption"], img_left, rect[1] + rect[3] + 0.04, cell, 10.5)

    zh_sz = zh_pref
    if bullets:
        text_top = max_actual_bottom + (0.04 + cap_h if cap_h else 0.0) + text_gap
        text_h = max(0.60, BODY_BOTTOM - text_top)
        zh_sz, en_sz = pick_bilingual_sizes(
            bullets, text_w, text_h, zh_pref, en_ratio=en_pref / zh_pref,
            bullet=True, indent_pt=22, pair_gap=gap, zh_en_gap=2,
        )
        box = add_textbox(slide, MARGIN_L, text_top, text_w, text_h, MSO_ANCHOR.TOP)
        add_bilingual_paras(
            box.text_frame, bullets, zh_sz, en_sz, bullet=True, indent_pt=22,
            zh_color=BLACK, en_color=DARK_GREY, pair_gap=gap, zh_en_gap=2,
        )
    return f"figure_pair(size={zh_sz})"


def build_two_col(prs, slide_spec, root=None):
    slide = new_slide(prs)
    add_title_header(slide, slide_spec["title"])
    col_gap = 0.48
    width = (SLIDE_W - MARGIN_L - MARGIN_R - col_gap) / 2
    sizes = []
    for i, key in enumerate(("left", "right")):
        col = slide_spec.get(key)
        if not col:
            continue
        left = MARGIN_L + i * (width + col_gap)
        y = BODY_TOP
        if col.get("head"):
            h_zh, h_en = as_bilingual(col["head"])
            hbox = add_textbox(slide, left, y, width, 0.72 if h_en else 0.48)
            add_para(hbox.text_frame, h_zh, 20 if h_en else 24, bullet=False, space_after=1,
                     bold=True, color=BLACK, first=True, line_spacing=1.10)
            if h_en:
                add_para(hbox.text_frame, h_en, 13, bullet=False, space_after=0,
                         color=GREY, first=False, line_spacing=1.10)
            y += 0.78 if h_en else 0.54
        bullets = col.get("bullets", [])
        avail_h = BODY_BOTTOM - y
        default_gap = 18 if key == "left" else 11
        gap = col.get("gap", default_gap)
        has_bi = any(as_bilingual(b)[1] for b in bullets)
        zh_pref = col.get("size", slide_spec.get("size", 18.5 if has_bi else 21))
        en_pref = col.get("en_size", slide_spec.get("en_size", 13))
        zh_sz, en_sz = pick_bilingual_sizes(
            bullets, width, avail_h, zh_pref, en_ratio=en_pref / zh_pref,
            bullet=True, indent_pt=20, pair_gap=gap, zh_en_gap=2,
        )
        sizes.append(zh_sz)
        box = add_textbox(slide, left, y, width, avail_h, MSO_ANCHOR.TOP)
        add_bilingual_paras(
            box.text_frame, bullets, zh_sz, en_sz, bullet=True, indent_pt=20,
            zh_color=BLACK, en_color=DARK_GREY, pair_gap=gap, zh_en_gap=2,
        )
    return f"two_col(sizes={sizes})"


BUILDERS = {
    "points": build_points,
    "columns": build_columns,
    "figure": build_figure,
    "figure_stack": build_figure_stack,
    "figure_pair": build_figure_pair,
    "two_col": build_two_col,
}


# ---------------------------------------------------------------- copy lint
FLUFF_RULES = [
    (re.compile(r"不是[^。；\n]{0,30}而是"), "对照式定义「不是…而是…」"),
    (re.compile(r"并非[^。；\n]{0,30}而是"), "对照式定义「并非…而是…」"),
    (re.compile(r"问题不在[^。；\n]{0,24}而在"), "对照式定义「问题不在…而在…」"),
    (re.compile(r"不缺[^。；\n]{0,12}缺的是"), "对仗口号「不缺…缺的是…」"),
    (re.compile(r"缺的不是"), "对照式定义「缺的不是…」"),
    (re.compile(r"(?:^|[：:，,。；;\s])一句话[：:，,]"), "元话语起手「一句话：」"),
    (re.compile(r"其实就一句话"), "元话语起手「其实就一句话」"),
    (re.compile(r"说到底|归根结底|说白了|本质上|简单来说|值得注意的是|众所周知"), "空泛起手/总结词"),
    (re.compile(r"关键在于|真正的(?:挑战|问题|难点|价值|瓶颈)|这才是"), "无依据的空评价"),
    (re.compile(r"显著提升|效果显著|大幅提升|明显改善|有提升空间|仍有改进空间|值得关注"), "无量化的评价"),
    (re.compile(r"——(?:这才是|说白了|本质上|归根结底)"), "破折号升华"),
    (re.compile(r"\bnot\s+(?!only\b)[^.;\n]{0,50}\bbut\b", re.I), "contrast slogan 'not ... but ...'"),
    (re.compile(r"\b(?:in one sentence|the point is|at the end of the day|the bottom line is|in essence|the key is|the real challenge is|what matters is)\b", re.I),
     "meta-commentary opener"),
    (re.compile(r"\bsignificant(?:ly)?\s+(?:improv|better|faster|reduc)", re.I), "unquantified praise"),
]

SKIP_KEYS = {"image", "path", "images", "type", "side", "size", "en_size",
             "caption", "venue", "authors", "title_en", "title_en_size",
             "lead_size", "footer_size", "img_w", "text_w", "img_h", "gap"}
TOP_LEVEL_SKIP = {"title"}


def collect_copy(spec):
    """Return (field, text) for every authored copy string (ZH & EN) in deck.json."""
    pairs = []

    def walk(node, key=None, top=False):
        if isinstance(node, str):
            if key in SKIP_KEYS or (top and key in TOP_LEVEL_SKIP):
                return
            pairs.append((key or "text", node))
        elif isinstance(node, dict):
            for k, v in node.items():
                walk(v, k, top=False)
        elif isinstance(node, list):
            for v in node:
                walk(v, key, top=False)

    for k, v in spec.items():
        walk(v, k, top=True)
    return pairs


def lint_copy(text):
    """Return (line_no, line, reason, matched) for every banned phrase."""
    hits = []
    for lineno, line in enumerate(text.splitlines(), 1):
        for pattern, reason in FLUFF_RULES:
            for m in pattern.finditer(line):
                hits.append((lineno, line.strip()[:110], reason, m.group(0)))
    return hits


def report_hits(hits, source):
    print(f"FLUFF DETECTED in {source}: {len(hits)} hit(s)", file=sys.stderr)
    for lineno, snippet, reason, matched in hits:
        print(f"  L{lineno} [{reason}] {matched!r}\n      {snippet}", file=sys.stderr)
    print("Rewrite each hit as a checkable fact: concrete noun + number / condition / baseline.",
          file=sys.stderr)
    print("Rules: references/story-guide.md -> 文案契约. Escape hatch: --allow-fluff",
          file=sys.stderr)


# ---------------------------------------------------------------- speaker notes
def parse_narration_notes(md_path):
    """Parse 讲稿.md into clean PowerPoint speaker notes keyed by 1-based slide index."""
    raw = Path(md_path).read_text(encoding="utf-8")
    sections = {}
    cur_key = None
    buf = []

    def flush():
        if cur_key is not None:
            sections[cur_key] = "\n".join(buf).strip()

    for line in raw.splitlines():
        m_slide = re.match(r"^##\s+P(\d+)\b", line)
        if m_slide:
            flush()
            cur_key = int(m_slide.group(1))
            buf = []
        elif line.startswith("## "):
            flush()
            cur_key = line[3:].strip()
            buf = []
        elif cur_key is not None:
            if line.strip() == "---":
                continue
            buf.append(line)
    flush()

    def clean_md(text):
        for src, dst in (
            ("**定位**：", "【定位】"), ("**定位**:", "【定位】"),
            ("**口播**：", "【口播】"), ("**口播**:", "【口播】"),
            ("**如果被追问**", "【如果被追问】"),
            ("**Positioning**:", "[Positioning]"), ("**Positioning**：", "[Positioning]"),
            ("**Script**:", "[Script]"), ("**Script**：", "[Script]"),
            ("**Follow-up Q&A**", "[Follow-up Q&A]"),
        ):
            text = text.replace(src, dst)
        text = re.sub(r"\*\*(.+?)\*\*", r"\1", text)
        text = text.replace("**", "")
        text = re.sub(r"\n{3,}", "\n\n", text)
        return text.strip()

    notes = {}
    for k, v in sections.items():
        if isinstance(k, int):
            notes[k] = clean_md(v)

    # Append concise time allocation overview to P1
    time_key = next(
        (k for k in sections if isinstance(k, str) and ("时间分配" in k or "time allocation" in k.lower())),
        None,
    )
    if time_key and 1 in notes:
        rows = []
        for ln in sections[time_key].splitlines():
            s = ln.strip()
            if not s.startswith("|") or re.match(r"^\|\s*[-:]+", s):
                continue
            cells = [c.strip() for c in s.strip("|").split("|")]
            if len(cells) >= 4 and cells[0] not in ("环节", "Section", "Stage"):
                rows.append(f"- {cells[0]}（{cells[1]}，{cells[3]}）：{cells[2]}")
        if rows:
            m_dur = re.search(r"(\d+(?:\s*[–-]\s*\d+)?\s*(?:分钟|min(?:utes?)?))", raw[:600], re.I)
            header = f"【时间分配（{m_dur.group(1)}）】" if m_dur else "【时间分配】"
            notes[1] = f"{notes[1]}\n\n{header}\n" + "\n".join(rows)

    # Append consolidated Q&As to the last slide
    qa_key = next(
        (k for k in sections if isinstance(k, str) and ("备用问答" in k or "backup q&a" in k.lower())),
        None,
    )
    if qa_key and notes:
        last_idx = max(notes.keys())
        qa_clean = clean_md(sections[qa_key])
        header = "【备用问答（Q&A）】" if "备用问答" in qa_key else "[Backup Q&A]"
        notes[last_idx] = f"{notes[last_idx]}\n\n{header}\n{qa_clean}"

    return notes


def main():
    ap = argparse.ArgumentParser(description="Build a minimal paper-reading deck from JSON.")
    ap.add_argument("spec")
    ap.add_argument("-o", "--out")
    ap.add_argument("--report", action="store_true", help="print per-slide layout summary")
    ap.add_argument("--lint-only", action="store_true",
                    help="check copy only (ZH and EN); accepts deck.json or .md/.txt")
    ap.add_argument("--notes", help="optional markdown speaker script (讲稿.md) to embed into slide notes")
    ap.add_argument("--allow-fluff", action="store_true",
                    help="skip the copy check (only when phrasing is quoted from the paper)")
    args = ap.parse_args()
    if not args.lint_only and not args.out:
        ap.error("-o/--out is required unless --lint-only is used")

    spec_path = Path(args.spec).resolve()
    raw = spec_path.read_text(encoding="utf-8")
    plain_text = args.lint_only and spec_path.suffix.lower() in (".md", ".txt")
    if plain_text:
        lint_text = raw
        spec = None
    else:
        try:
            spec = json.loads(raw)
        except json.JSONDecodeError as exc:
            raise SystemExit(f"invalid JSON in {spec_path}: {exc}")
        lint_text = "\n".join(f"[{key}] {text}" for key, text in collect_copy(spec))

    if not args.allow_fluff:
        hits = lint_copy(lint_text)
        if hits:
            report_hits(hits, spec_path.name)
            raise SystemExit(2)
    if args.lint_only:
        print(f"OK {spec_path.name}: no fluff detected")
        return

    root = spec_path.parent
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)

    notes_map = parse_narration_notes(args.notes) if args.notes else {}
    reports = []

    for i, s in enumerate(spec["slides"], 1):
        kind = s.get("type", "points")
        if kind == "cover":
            info = build_cover(prs, {**spec, **s})
        elif kind in BUILDERS:
            info = BUILDERS[kind](prs, s, root)
        else:
            raise SystemExit(f"slide {i}: unknown type {kind!r}")
        if i in notes_map:
            slide_obj = prs.slides[-1]
            slide_obj.notes_slide.notes_text_frame.text = notes_map[i]
        reports.append(f"  P{i:02d} {info}" + (f" [notes={len(notes_map[i])}c]" if i in notes_map else ""))

    out = Path(args.out).resolve()
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    print(f"SAVED {out}  slides={len(prs.slides)}")
    if args.report:
        print("\n".join(reports))


if __name__ == "__main__":
    main()
