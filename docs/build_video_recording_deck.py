#!/usr/bin/env python3
"""Generate the "Recording Video in the Browser" slide deck.

Usage:
    pip install python-pptx
    python3 docs/build_video_recording_deck.py [output.pptx]
"""

from __future__ import annotations

import math
import re
import sys
from dataclasses import dataclass

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Inches, Pt

# --------------------------------------------------------------------------- #
# Theme
# --------------------------------------------------------------------------- #

BG = RGBColor(0x0B, 0x12, 0x20)
CARD = RGBColor(0x16, 0x21, 0x34)
CARD_EDGE = RGBColor(0x25, 0x34, 0x4C)
CODE_BG = RGBColor(0x0A, 0x0F, 0x1B)

ACCENT = RGBColor(0x22, 0xD3, 0xEE)      # cyan
ACCENT_2 = RGBColor(0xFB, 0xBF, 0x24)    # amber
ACCENT_3 = RGBColor(0x34, 0xD3, 0x99)    # emerald
DANGER = RGBColor(0xF8, 0x71, 0x71)      # red
VIOLET = RGBColor(0xA7, 0x8B, 0xFA)

TEXT = RGBColor(0xE8, 0xEE, 0xF7)
MUTED = RGBColor(0x93, 0xA3, 0xB8)
FAINT = RGBColor(0x5C, 0x6B, 0x82)

BODY_FONT = "Calibri"
MONO_FONT = "Consolas"

# code token colours
C_KEYWORD = RGBColor(0xF4, 0x72, 0xB6)
C_API = RGBColor(0x7D, 0xD3, 0xFC)
C_NUM = RGBColor(0x34, 0xD3, 0x99)
C_STR = RGBColor(0xFB, 0xBF, 0x24)
C_COMMENT = RGBColor(0x60, 0x70, 0x88)
C_PLAIN = RGBColor(0xCB, 0xD5, 0xE1)

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

MARGIN = Inches(0.72)
CONTENT_TOP = Inches(1.62)
CONTENT_W = SLIDE_W - 2 * MARGIN
CONTENT_BOTTOM = Inches(6.92)

FOOTER = "Recording video in the browser"

# --------------------------------------------------------------------------- #
# Low-level helpers
# --------------------------------------------------------------------------- #


def new_deck() -> Presentation:
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    return prs


def blank_slide(prs: Presentation):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = BG
    return slide


def textbox(slide, left, top, width, height):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    return box, tf


def write(tf, lines, *, first_para=None):
    """lines: iterable of (text, size, colour, bold, space_before, align)."""
    para = first_para if first_para is not None else tf.paragraphs[0]
    used_first = False
    for text, size, colour, bold, space_before, align in lines:
        p = para if not used_first else tf.add_paragraph()
        used_first = True
        p.alignment = align
        p.space_before = Pt(space_before)
        p.space_after = Pt(0)
        run = p.add_run()
        run.text = text
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = colour
        run.font.name = BODY_FONT
    return tf


def card(slide, left, top, width, height, *, fill=CARD, edge=CARD_EDGE, radius=0.06):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.shadow.inherit = False
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    if edge is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = edge
        shape.line.width = Pt(1.0)
    try:
        shape.adjustments[0] = radius
    except (IndexError, KeyError):
        pass
    shape.text_frame.text = ""
    return shape


def bar(slide, left, top, width, height, colour):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.shadow.inherit = False
    shape.fill.solid()
    shape.fill.fore_color.rgb = colour
    shape.line.fill.background()
    return shape


def chrome(slide, eyebrow: str, title: str, number: int | None, accent=ACCENT):
    """Eyebrow + title + rule + footer + slide number."""
    if eyebrow:
        _, tf = textbox(slide, MARGIN, Inches(0.42), CONTENT_W, Inches(0.26))
        write(tf, [(eyebrow.upper(), 11, accent, True, 0, PP_ALIGN.LEFT)])

    _, tf = textbox(slide, MARGIN, Inches(0.72), CONTENT_W, Inches(0.62))
    write(tf, [(title, 27, TEXT, True, 0, PP_ALIGN.LEFT)])

    bar(slide, MARGIN, Inches(1.42), Inches(0.62), Pt(3.2), accent)

    _, tf = textbox(slide, MARGIN, Inches(7.03), Inches(6.0), Inches(0.24))
    write(tf, [(FOOTER, 9.5, FAINT, False, 0, PP_ALIGN.LEFT)])

    if number is not None:
        _, tf = textbox(slide, SLIDE_W - MARGIN - Inches(1.0), Inches(7.03), Inches(1.0), Inches(0.24))
        write(tf, [(f"{number:02d}", 9.5, FAINT, True, 0, PP_ALIGN.RIGHT)])


def notes(slide, text: str):
    slide.notes_slide.notes_text_frame.text = text.strip()


def hanging_indent(paragraph, left: Emu, first_line: Emu):
    """Wrapped lines align under the text, not back at the bullet glyph."""
    pPr = paragraph._p.get_or_add_pPr()
    pPr.set("marL", str(int(left)))
    pPr.set("indent", str(int(first_line)))


# --------------------------------------------------------------------------- #
# Code highlighting
# --------------------------------------------------------------------------- #

KEYWORDS = {
    "const", "let", "var", "async", "await", "new", "return", "if", "else", "for",
    "of", "in", "function", "class", "extends", "private", "public", "readonly",
    "import", "from", "export", "interface", "type", "this", "true", "false",
    "null", "undefined", "void", "try", "catch", "throw", "not", "and", "or",
    "def", "case", "break", "default", "as", "implements", "static", "get", "set",
}

APIS = {
    "navigator", "mediaDevices", "getUserMedia", "getDisplayMedia", "MediaRecorder",
    "MediaStream", "MediaStreamTrack", "Blob", "File", "FormData", "ImageCapture",
    "HttpClient", "Injectable", "signal", "computed", "inject", "Subject",
    "concatMap", "retry", "timer", "firstValueFrom", "isTypeSupported",
    "getSettings", "applyConstraints", "captureStream", "takePhoto", "start",
    "stop", "getTracks", "getVideoTracks", "getAudioTracks", "Math", "Number",
    "Array", "JSON", "URL", "console", "Promise", "IndexedDB", "canvas", "res",
    "req", "app", "s3", "db", "http", "recorder", "stream", "track", "queue",
}

TOKEN_RE = re.compile(
    r"""(?P<comment>//[^\n]*|\#[^\n]*)
      | (?P<string>'(?:[^'\\]|\\.)*'|"(?:[^"\\]|\\.)*"|`(?:[^`\\]|\\.)*`)
      | (?P<number>\b\d[\d_]*(?:\.\d+)?\b)
      | (?P<word>[A-Za-z_$][A-Za-z0-9_$]*)
      | (?P<other>.)""",
    re.VERBOSE,
)


def code_runs(line: str):
    """Yield (text, colour) pairs for one line of code."""
    out: list[tuple[str, RGBColor]] = []
    for m in TOKEN_RE.finditer(line):
        kind = m.lastgroup
        text = m.group()
        if kind == "comment":
            colour = C_COMMENT
        elif kind == "string":
            colour = C_STR
        elif kind == "number":
            colour = C_NUM
        elif kind == "word":
            if text in KEYWORDS:
                colour = C_KEYWORD
            elif text in APIS or (text[:1].isupper() and len(text) > 1):
                colour = C_API
            else:
                colour = C_PLAIN
        else:
            colour = C_PLAIN
        if out and out[-1][1] == colour:
            out[-1] = (out[-1][0] + text, colour)
        else:
            out.append((text, colour))
    return out or [(" ", C_PLAIN)]


# --------------------------------------------------------------------------- #
# Slide builders
# --------------------------------------------------------------------------- #


@dataclass
class Bullet:
    text: str
    level: int = 0
    style: str = ""  # "", "good", "bad", "warn", "head"


def B(text, level=0, style=""):
    return Bullet(text, level, style)


MARKERS = {
    "": ("\u2022", ACCENT),
    "good": ("\u2713", ACCENT_3),
    "bad": ("\u2715", DANGER),
    "warn": ("!", ACCENT_2),
    "num": ("", ACCENT),
    "head": ("", ACCENT_2),
}

BULLET_HANG = Inches(0.26)
LEVEL_STEP = Inches(0.34)


def est_bullets_height(items, width, *, size=15.5, gap=9.0) -> Emu:
    """Rough text-height estimate so panels can hug their content."""
    inches_per_char = size * 0.0071
    total = 0.0
    for item in items:
        if item.style == "head":
            total += 0.36
            continue
        eff_size = size if item.level == 0 else size - 2
        usable = width / 914400 - 0.3 - (item.level * 0.34)
        per_line = max(int(usable / (eff_size * 0.0071)), 16)
        n_lines = max(1, math.ceil((len(item.text) + 3) / per_line))
        total += n_lines * (eff_size * 1.22 / 72) + gap / 72
    del inches_per_char
    return Inches(total)


def bullets_body(slide, items, left, top, width, height=None, *, size=15.5, gap=9.0):
    box_h = height if height is not None else CONTENT_BOTTOM - top
    _, tf = textbox(slide, left, top, width, box_h)
    first = True
    for item in items:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.space_before = Pt(0 if len(tf.paragraphs) == 1 else gap)
        p.space_after = Pt(0)
        p.line_spacing = 1.05

        if item.style == "head":
            run = p.add_run()
            run.text = item.text.upper()
            run.font.size = Pt(11.5)
            run.font.bold = True
            run.font.name = BODY_FONT
            run.font.color.rgb = ACCENT_2
            p.space_before = Pt(gap + 7 if len(tf.paragraphs) > 1 else 0)
            continue

        glyph, glyph_colour = MARKERS[item.style]
        eff_size = size if item.level == 0 else size - 2
        hang = Inches(0.42) if item.style == "num" else BULLET_HANG
        hanging_indent(p, hang + item.level * LEVEL_STEP, -hang)

        if glyph:
            run = p.add_run()
            run.text = f"{glyph}  "
            run.font.size = Pt(eff_size)
            run.font.bold = True
            run.font.name = BODY_FONT
            run.font.color.rgb = glyph_colour if item.level == 0 else FAINT

        # bold everything before " — " so labelled bullets read well
        head, sep, tail = item.text.partition(" \u2014 ")
        parts = [(head, True), (sep + tail, False)] if sep else [(item.text, False)]
        for chunk, bold in parts:
            if not chunk:
                continue
            run = p.add_run()
            run.text = chunk
            run.font.size = Pt(eff_size)
            run.font.bold = bold
            run.font.name = BODY_FONT
            run.font.color.rgb = TEXT if item.level == 0 else MUTED
    return tf


def slide_bullets(prs, *, eyebrow, title, items, number, lead=None, accent=ACCENT, note=""):
    slide = blank_slide(prs)
    chrome(slide, eyebrow, title, number, accent)
    top = CONTENT_TOP
    if lead:
        _, tf = textbox(slide, MARGIN, top, CONTENT_W, Inches(0.5))
        write(tf, [(lead, 15, MUTED, False, 0, PP_ALIGN.LEFT)])
        top = top + Inches(0.62)
    bullets_body(slide, items, MARGIN, top, CONTENT_W)
    if note:
        notes(slide, note)
    return slide


def slide_two_col(prs, *, eyebrow, title, left_head, left_items, right_head,
                  right_items, number, accent=ACCENT, colours=(ACCENT_3, DANGER),
                  note=""):
    slide = blank_slide(prs)
    chrome(slide, eyebrow, title, number, accent)
    gutter = Inches(0.42)
    col_w = (CONTENT_W - gutter) // 2
    body_w = col_w - Inches(0.56)
    avail = CONTENT_BOTTOM - CONTENT_TOP

    head_block = Inches(0.78)
    needed = max(
        est_bullets_height(left_items, body_w, size=14, gap=8),
        est_bullets_height(right_items, body_w, size=14, gap=8),
    )
    panel_h = min(avail, needed + head_block + Inches(0.3))

    for idx, (head, items, colour) in enumerate(
        ((left_head, left_items, colours[0]), (right_head, right_items, colours[1]))
    ):
        left = MARGIN + idx * (col_w + gutter)
        card(slide, left, CONTENT_TOP, col_w, panel_h)
        bar(slide, left, CONTENT_TOP, col_w, Pt(3.2), colour)
        _, tf = textbox(slide, left + Inches(0.28), CONTENT_TOP + Inches(0.3),
                        body_w, Inches(0.3))
        write(tf, [(head.upper(), 12.5, colour, True, 0, PP_ALIGN.LEFT)])
        bullets_body(slide, items, left + Inches(0.28), CONTENT_TOP + head_block,
                     body_w, panel_h - head_block - Inches(0.16), size=14, gap=8)
    if note:
        notes(slide, note)
    return slide


# Exact point spacing per code line keeps layout identical across renderers
# (PowerPoint with Consolas, LibreOffice with a substituted mono font).
CODE_LINE_FACTOR = 1.34
CODE_PAD_TOP = Inches(0.26)
CODE_PAD_BOTTOM = Inches(0.28)


def slide_code(prs, *, eyebrow, title, code, number, lead=None, caption=None,
               size=12.5, accent=ACCENT, note=""):
    slide = blank_slide(prs)
    chrome(slide, eyebrow, title, number, accent)
    top = CONTENT_TOP
    if lead:
        _, tf = textbox(slide, MARGIN, top, CONTENT_W, Inches(0.44))
        write(tf, [(lead, 14.5, MUTED, False, 0, PP_ALIGN.LEFT)])
        top = top + Inches(0.54)

    bottom = CONTENT_BOTTOM - (Inches(0.52) if caption else Inches(0))
    lines = code.strip("\n").split("\n")

    def block_height(pt: float) -> Emu:
        line_h = Inches(len(lines) * pt * CODE_LINE_FACTOR / 72)
        return line_h + CODE_PAD_TOP + CODE_PAD_BOTTOM

    while size > 9.0 and block_height(size) > bottom - top:
        size -= 0.5
    panel_h = min(block_height(size), bottom - top)

    panel = card(slide, MARGIN, top, CONTENT_W, panel_h, fill=CODE_BG, radius=0.04)
    bar(slide, MARGIN, top, Pt(3.2), panel_h, accent)

    _, tf = textbox(slide, MARGIN + Inches(0.34), top + CODE_PAD_TOP,
                    CONTENT_W - Inches(0.6), panel_h - CODE_PAD_TOP - CODE_PAD_BOTTOM)
    first = True
    for line in lines:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.space_before = Pt(0)
        p.space_after = Pt(0)
        p.line_spacing = Pt(size * CODE_LINE_FACTOR)
        for text, colour in code_runs(line.replace("\t", "    ")):
            run = p.add_run()
            run.text = text
            run.font.size = Pt(size)
            run.font.name = MONO_FONT
            run.font.color.rgb = colour

    if caption:
        _, tf = textbox(slide, MARGIN, top + panel_h + Inches(0.18), CONTENT_W, Inches(0.42))
        write(tf, [(caption, 13, ACCENT_2, False, 0, PP_ALIGN.LEFT)])
    del panel
    if note:
        notes(slide, note)
    return slide


def slide_title(prs, *, kicker, title, subtitle, meta):
    slide = blank_slide(prs)
    bar(slide, Emu(0), Emu(0), SLIDE_W, Pt(5), ACCENT)
    card(slide, SLIDE_W - Inches(4.6), Inches(1.1), Inches(3.9), Inches(5.3),
         fill=CARD, edge=CARD_EDGE, radius=0.05)

    _, tf = textbox(slide, MARGIN, Inches(1.95), Inches(7.6), Inches(0.3))
    write(tf, [(kicker.upper(), 12.5, ACCENT, True, 0, PP_ALIGN.LEFT)])

    _, tf = textbox(slide, MARGIN, Inches(2.4), Inches(7.8), Inches(1.9))
    write(tf, [(title, 46, TEXT, True, 0, PP_ALIGN.LEFT)])

    bar(slide, MARGIN, Inches(4.32), Inches(1.5), Pt(3.5), ACCENT_2)

    _, tf = textbox(slide, MARGIN, Inches(4.62), Inches(7.4), Inches(1.0))
    write(tf, [(subtitle, 17, MUTED, False, 0, PP_ALIGN.LEFT)])

    _, tf = textbox(slide, MARGIN, Inches(6.5), Inches(7.4), Inches(0.3))
    write(tf, [(meta, 12, FAINT, False, 0, PP_ALIGN.LEFT)])

    # pipeline sketch in the side card
    stages = [
        ("CAPTURE", "getUserMedia", ACCENT),
        ("ENCODE", "MediaRecorder", ACCENT_2),
        ("PACKAGE", "WebM / MP4", ACCENT_3),
        ("DELIVER", "Blob chunks", VIOLET),
    ]
    y = Inches(1.55)
    for label, api, colour in stages:
        card(slide, SLIDE_W - Inches(4.25), y, Inches(3.2), Inches(0.82),
             fill=CODE_BG, edge=CARD_EDGE, radius=0.12)
        bar(slide, SLIDE_W - Inches(4.25), y, Pt(3), Inches(0.82), colour)
        _, tf = textbox(slide, SLIDE_W - Inches(4.0), y + Inches(0.13), Inches(2.9), Inches(0.58))
        write(tf, [
            (label, 10.5, colour, True, 0, PP_ALIGN.LEFT),
            (api, 13.5, TEXT, False, 1, PP_ALIGN.LEFT),
        ])
        y = y + Inches(1.22)
        if label != "DELIVER":
            _, tf = textbox(slide, SLIDE_W - Inches(4.25), y - Inches(0.36), Inches(3.2), Inches(0.3))
            write(tf, [("\u2193", 14, FAINT, True, 0, PP_ALIGN.CENTER)])

    notes(slide, """
Framing for the deck: almost every problem people hit when recording video in a browser comes
from mixing up the four stages on the right. Capture decides what pixels exist, encode decides
how many bits they cost, package decides what file you end up with, deliver decides whether it
survives the network. Each stage has its own knobs.
""")
    return slide


def slide_section(prs, *, index, title, blurb, accent=ACCENT):
    slide = blank_slide(prs)
    bar(slide, Emu(0), Inches(3.05), SLIDE_W, Pt(2), CARD_EDGE)
    _, tf = textbox(slide, MARGIN, Inches(2.28), Inches(3.0), Inches(0.7))
    write(tf, [(f"{index:02d}", 60, accent, True, 0, PP_ALIGN.LEFT)])
    _, tf = textbox(slide, MARGIN, Inches(3.35), Inches(9.6), Inches(0.8))
    write(tf, [(title, 34, TEXT, True, 0, PP_ALIGN.LEFT)])
    _, tf = textbox(slide, MARGIN, Inches(4.25), Inches(8.6), Inches(0.8))
    write(tf, [(blurb, 15.5, MUTED, False, 0, PP_ALIGN.LEFT)])
    return slide


def slide_table(prs, *, eyebrow, title, headers, rows, number, lead=None,
                caption=None, col_widths=None, accent=ACCENT, size=12.5,
                highlight_rows=(), note=""):
    slide = blank_slide(prs)
    chrome(slide, eyebrow, title, number, accent)
    top = CONTENT_TOP
    if lead:
        _, tf = textbox(slide, MARGIN, top, CONTENT_W, Inches(0.44))
        write(tf, [(lead, 14.5, MUTED, False, 0, PP_ALIGN.LEFT)])
        top = top + Inches(0.56)

    n_rows = len(rows) + 1
    n_cols = len(headers)

    weights = col_widths or [1.0] * n_cols
    total_w = sum(weights)
    col_in = [(CONTENT_W * w / total_w) / 914400 for w in weights]

    def line_count(text: str, width_in: float, bold: bool) -> int:
        char_w = size * (0.0078 if bold else 0.0072)
        per_line = max(int((width_in - 0.26) / char_w), 8)
        return max(1, math.ceil(len(text) / per_line))

    # Rows grow to fit their tallest cell, so a wrapping cell cannot spill
    # into the row below (PowerPoint auto-grows; LibreOffice does not).
    row_heights = [
        Inches(max(0.42, 0.17 + max(
            line_count(cell, col_in[c], bold=(c == 0 or is_head))
            for c, cell in enumerate(cells)
        ) * 0.235))
        for cells, is_head in [(headers, True)] + [(r, False) for r in rows]
    ]
    height = Emu(sum(int(h) for h in row_heights))

    shape = slide.shapes.add_table(n_rows, n_cols, MARGIN, top, CONTENT_W, height)
    table = shape.table
    table.first_row = False
    table.horz_banding = False

    for i, w in enumerate(weights):
        table.columns[i].width = Emu(int(CONTENT_W * w / total_w))
    for r in range(n_rows):
        table.rows[r].height = row_heights[r]

    def style_cell(cell, text, *, bold, colour, fill, align):
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill
        cell.margin_left = Inches(0.14)
        cell.margin_right = Inches(0.1)
        cell.margin_top = Inches(0.03)
        cell.margin_bottom = Inches(0.03)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf = cell.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.alignment = align
        run = p.add_run()
        run.text = text
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.name = BODY_FONT
        run.font.color.rgb = colour

    for c, head in enumerate(headers):
        style_cell(table.cell(0, c), head, bold=True, colour=BG, fill=accent,
                   align=PP_ALIGN.LEFT if c == 0 else PP_ALIGN.CENTER)

    for r, row in enumerate(rows, start=1):
        hot = (r - 1) in highlight_rows
        fill = CARD if hot else (CODE_BG if r % 2 else RGBColor(0x11, 0x1A, 0x2B))
        for c, value in enumerate(row):
            colour = TEXT if c == 0 else MUTED
            if hot:
                colour = ACCENT_2 if c == 0 else TEXT
            style_cell(table.cell(r, c), value, bold=(c == 0 or hot), colour=colour,
                       fill=fill, align=PP_ALIGN.LEFT if c == 0 else PP_ALIGN.CENTER)

    if caption:
        _, tf = textbox(slide, MARGIN, top + height + Inches(0.2), CONTENT_W, Inches(0.5))
        write(tf, [(caption, 13, ACCENT_2, False, 0, PP_ALIGN.LEFT)])
    if note:
        notes(slide, note)
    return slide


def slide_flow(prs, *, eyebrow, title, steps, number, lead=None, caption=None,
               accent=ACCENT, note=""):
    """steps: list of (label, headline, detail, colour)."""
    slide = blank_slide(prs)
    chrome(slide, eyebrow, title, number, accent)
    top = CONTENT_TOP
    if lead:
        _, tf = textbox(slide, MARGIN, top, CONTENT_W, Inches(0.44))
        write(tf, [(lead, 14.5, MUTED, False, 0, PP_ALIGN.LEFT)])
        top = top + Inches(0.58)

    n = len(steps)
    arrow_w = Inches(0.42)
    box_w = (CONTENT_W - arrow_w * (n - 1)) // n
    text_w = box_w / 914400 - 0.44
    longest = max(len(detail) for _, _, detail, _ in steps)
    detail_lines = max(2, math.ceil(longest / max(int(text_w / 0.0895), 14)))
    box_h = Inches(0.95 + detail_lines * 0.21)
    box_top = top + Inches(0.35)

    for i, (label, headline, detail, colour) in enumerate(steps):
        left = MARGIN + i * (box_w + arrow_w)
        card(slide, left, box_top, box_w, box_h, fill=CARD, radius=0.07)
        bar(slide, left, box_top, box_w, Pt(3.2), colour)
        _, tf = textbox(slide, left + Inches(0.22), box_top + Inches(0.26),
                        box_w - Inches(0.44), box_h - Inches(0.42))
        write(tf, [
            (label.upper(), 10.5, colour, True, 0, PP_ALIGN.LEFT),
            (headline, 15, TEXT, True, 7, PP_ALIGN.LEFT),
            (detail, 12.5, MUTED, False, 7, PP_ALIGN.LEFT),
        ])
        if i < n - 1:
            _, tf = textbox(slide, left + box_w, box_top + box_h / 2 - Inches(0.18),
                            arrow_w, Inches(0.36))
            write(tf, [("\u2192", 17, FAINT, True, 0, PP_ALIGN.CENTER)])

    if caption:
        _, tf = textbox(slide, MARGIN, box_top + box_h + Inches(0.3), CONTENT_W, Inches(0.9))
        write(tf, [(caption, 13.5, ACCENT_2, False, 0, PP_ALIGN.LEFT)])
    if note:
        notes(slide, note)
    return slide


def slide_formula(prs, *, eyebrow, title, formula, sublines, number, footnote=None,
                  accent=ACCENT, note=""):
    slide = blank_slide(prs)
    chrome(slide, eyebrow, title, number, accent)
    formula_lines = formula.split("\n")
    height = Inches(0.62 + 0.46 * len(formula_lines))
    card(slide, MARGIN, CONTENT_TOP + Inches(0.15), CONTENT_W, height,
         fill=CODE_BG, radius=0.05)
    _, tf = textbox(slide, MARGIN + Inches(0.3), CONTENT_TOP + Inches(0.46),
                    CONTENT_W - Inches(0.6), height - Inches(0.5))
    for i, line in enumerate(formula_lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.CENTER
        p.line_spacing = Pt(31)
        run = p.add_run()
        run.text = line
        run.font.size = Pt(23)
        run.font.bold = True
        run.font.name = MONO_FONT
        run.font.color.rgb = ACCENT

    top = CONTENT_TOP + height + Inches(0.52)
    n = len(sublines)
    gutter = Inches(0.3)
    col_w = (CONTENT_W - gutter * (n - 1)) // n
    for i, (head, body, colour) in enumerate(sublines):
        left = MARGIN + i * (col_w + gutter)
        card(slide, left, top, col_w, Inches(1.62), fill=CARD, radius=0.08)
        _, tf = textbox(slide, left + Inches(0.22), top + Inches(0.26),
                        col_w - Inches(0.44), Inches(1.2))
        write(tf, [
            (head, 18, colour, True, 0, PP_ALIGN.LEFT),
            (body, 12.5, MUTED, False, 6, PP_ALIGN.LEFT),
        ])

    if footnote:
        _, tf = textbox(slide, MARGIN, top + Inches(1.9), CONTENT_W, Inches(0.6))
        write(tf, [(footnote, 13.5, ACCENT_2, False, 0, PP_ALIGN.LEFT)])
    if note:
        notes(slide, note)
    return slide


def slide_calc(prs, *, eyebrow, title, steps, result, number, lead=None, accent=ACCENT, note=""):
    """steps: list of (expression, running_value, annotation)."""
    slide = blank_slide(prs)
    chrome(slide, eyebrow, title, number, accent)
    top = CONTENT_TOP
    if lead:
        _, tf = textbox(slide, MARGIN, top, CONTENT_W, Inches(0.42))
        write(tf, [(lead, 14.5, MUTED, False, 0, PP_ALIGN.LEFT)])
        top = top + Inches(0.5)

    row_h = Inches(0.56)
    for i, (expr, value, annot) in enumerate(steps):
        y = top + i * (row_h + Inches(0.1))
        card(slide, MARGIN, y, CONTENT_W, row_h, fill=CODE_BG, radius=0.14)
        _, tf = textbox(slide, MARGIN + Inches(0.26), y + Inches(0.15), Inches(4.0), Inches(0.3))
        p = tf.paragraphs[0]
        run = p.add_run()
        run.text = expr
        run.font.size = Pt(13.5)
        run.font.name = MONO_FONT
        run.font.color.rgb = C_PLAIN

        _, tf = textbox(slide, MARGIN + Inches(4.5), y + Inches(0.14), Inches(2.7), Inches(0.3))
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.RIGHT
        run = p.add_run()
        run.text = value
        run.font.size = Pt(14)
        run.font.bold = True
        run.font.name = MONO_FONT
        run.font.color.rgb = ACCENT

        _, tf = textbox(slide, MARGIN + Inches(7.6), y + Inches(0.17), Inches(4.2), Inches(0.3))
        write(tf, [(annot, 12, MUTED, False, 0, PP_ALIGN.LEFT)])

    y = top + len(steps) * (row_h + Inches(0.1)) + Inches(0.12)
    card(slide, MARGIN, y, CONTENT_W, Inches(0.72), fill=CARD, edge=ACCENT_2, radius=0.12)
    _, tf = textbox(slide, MARGIN + Inches(0.26), y + Inches(0.19), CONTENT_W - Inches(0.5), Inches(0.36))
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = result
    run.font.size = Pt(16)
    run.font.bold = True
    run.font.name = MONO_FONT
    run.font.color.rgb = ACCENT_2
    if note:
        notes(slide, note)
    return slide


def slide_closing(prs, *, title, items, footer):
    slide = blank_slide(prs)
    bar(slide, Emu(0), Emu(0), SLIDE_W, Pt(5), ACCENT)
    _, tf = textbox(slide, MARGIN, Inches(0.72), CONTENT_W, Inches(0.7))
    write(tf, [(title, 30, TEXT, True, 0, PP_ALIGN.LEFT)])
    bar(slide, MARGIN, Inches(1.5), Inches(0.62), Pt(3.2), ACCENT_2)

    cols = 2
    per = (len(items) + 1) // 2
    gutter = Inches(0.5)
    col_w = (CONTENT_W - gutter) // cols
    for c in range(cols):
        chunk = items[c * per:(c + 1) * per]
        left = MARGIN + c * (col_w + gutter)
        y = Inches(1.95)
        for n, text in chunk:
            card(slide, left, y, col_w, Inches(0.92), fill=CARD, radius=0.08)
            _, tf = textbox(slide, left + Inches(0.2), y + Inches(0.24), Inches(0.4), Inches(0.4))
            write(tf, [(n, 17, ACCENT, True, 0, PP_ALIGN.LEFT)])
            _, tf = textbox(slide, left + Inches(0.66), y + Inches(0.15), col_w - Inches(0.9), Inches(0.7))
            write(tf, [(text, 13.5, TEXT, False, 0, PP_ALIGN.LEFT)])
            y = y + Inches(1.04)

    _, tf = textbox(slide, MARGIN, Inches(6.9), CONTENT_W, Inches(0.4))
    write(tf, [(footer, 13, MUTED, False, 0, PP_ALIGN.CENTER)])
    return slide


# --------------------------------------------------------------------------- #
# Deck content
# --------------------------------------------------------------------------- #


def build(path: str) -> int:
    prs = new_deck()
    n = 0

    def num():
        nonlocal n
        n += 1
        return n

    # ---------------------------------------------------------------- title
    slide_title(
        prs,
        kicker="Angular field guide",
        title="Recording Video\nin the Browser",
        subtitle="getUserMedia and MediaRecorder, how to size the file,\nand how to get the bytes to your backend.",
        meta="Concepts \u00b7 configuration \u00b7 bitrate math \u00b7 chunked upload",
    )

    slide_bullets(
        prs,
        eyebrow="Agenda",
        title="What we're covering",
        lead="Eight steps from \u201copen the camera\u201d to \u201cthe file is safely on the server.\u201d",
        items=[
            B("The pipeline \u2014 four stages, four sets of knobs"),
            B("Capture \u2014 getUserMedia, constraints, resolution, frame rate"),
            B("Encode & package \u2014 codecs, containers, MIME types"),
            B("MediaRecorder \u2014 lifecycle and configuration"),
            B("Sizing \u2014 bitrate, bpp, and the file-size formula"),
            B("Recommended configs \u2014 standard, performance, detail-critical"),
            B("Delivery \u2014 chunks, ordering, and chunked upload"),
            B("Gotchas \u2014 the Angular checklist"),
        ],
        number=num(),
        note="""
Set expectations: the middle third of this deck is arithmetic. That's deliberate. The single most
common failure in browser video is shipping whatever the browser defaults to and discovering later
that files are either enormous or too compressed to be useful.
""",
    )

    # ---------------------------------------------------------------- 01 pipeline
    slide_section(prs, index=1, title="The pipeline",
                  blurb="Four stages. Most bugs come from confusing one stage's knobs with another's.")

    slide_flow(
        prs,
        eyebrow="Mental model",
        title="Capture \u2192 encode \u2192 package \u2192 deliver",
        steps=[
            ("Capture", "getUserMedia", "Decides which pixels exist at all: resolution, frame rate, camera.", ACCENT),
            ("Encode", "MediaRecorder", "Decides what those pixels cost in bits: codec and bitrate.", ACCENT_2),
            ("Package", "WebM / MP4", "Wraps encoded tracks in a container with timestamps and metadata.", ACCENT_3),
            ("Deliver", "Blob chunks", "Gets bytes off the device: assemble, upload, remux.", VIOLET),
        ],
        caption="Resolution is a capture setting. Bitrate is an encode setting. Container is a packaging "
                "setting. Changing one does not change the others.",
        number=num(),
        note="""
Worth labouring this. "I set the resolution to 720p but the file is still huge" is a stage confusion:
resolution never controls file size directly, bitrate does. Likewise "I need MP4 so I have to use
H.264" conflates package and encode.
""",
    )

    slide_bullets(
        prs,
        eyebrow="Capture sources",
        title="One MediaStream, several sources",
        lead="MediaRecorder does not care where the stream came from. Swap the source, keep the pipeline.",
        items=[
            B("navigator.mediaDevices.getUserMedia() \u2014 camera and microphone"),
            B("navigator.mediaDevices.getDisplayMedia() \u2014 screen, window, or browser tab"),
            B("canvas.captureStream(fps) \u2014 anything you draw: overlays, watermarks, filters, WebGL"),
            B("videoElement.captureStream() \u2014 an existing video, e.g. playback with annotations"),
            B("Streams can be combined: mix mic audio with tab audio via Web Audio", 1),
            B("Not in the browser at all:", style="head"),
            B("<input type=\"file\" accept=\"video/*\" capture=\"environment\"> \u2014 hands off to the "
              "native camera app. One line, best image quality on mobile, no control."),
            B("Capacitor / Cordova for native encoding; WebRTC to a media server for server-side recording."),
        ],
        number=num(),
        note="""
The input-with-capture option is genuinely underrated. If the requirement is only "let the user attach
a video", it beats MediaRecorder on quality (native ISP pipeline, stabilisation, HDR) and takes no code.
You lose in-app guidance and any control over bitrate.
""",
    )

    # ---------------------------------------------------------------- 02 capture
    slide_section(prs, index=2, title="Capture",
                  blurb="Requesting the stream, and the constraints that shape it.", accent=ACCENT)

    slide_bullets(
        prs,
        eyebrow="Flow",
        title="Requesting user media, step by step",
        items=[
            B("1.  Secure context \u2014 HTTPS or localhost. Otherwise navigator.mediaDevices is undefined.", style="num"),
            B("2.  Call getUserMedia(constraints) \u2014 returns a Promise<MediaStream>.", style="num"),
            B("3.  Browser prompts the user \u2014 per origin, remembered; you cannot pre-empt or style it.", style="num"),
            B("4.  Handle rejection \u2014 NotAllowedError (denied), NotFoundError (no camera), "
              "OverconstrainedError (impossible constraints), NotReadableError (hardware in use).", style="num"),
            B("5.  Attach for preview \u2014 videoEl.srcObject = stream, plus muted + autoplay + playsinline.", style="num"),
            B("6.  Read back the real settings \u2014 track.getSettings(). What you asked for is not what you got.", style="num"),
            B("7.  Build the MediaRecorder \u2014 using those real settings to pick a bitrate.", style="num"),
            B("8.  Tear down \u2014 stream.getTracks().forEach(t => t.stop()) or the camera light stays on.", style="num"),
        ],
        number=num(),
        note="""
Step 5 detail: srcObject cannot be set from an Angular template, so you need a ViewChild or a directive.
muted is mandatory for autoplay to work; playsinline stops iOS from going fullscreen.
Step 8 is the one people forget, and the leaked camera indicator is a support ticket every time.
""",
    )

    slide_code(
        prs,
        eyebrow="Flow",
        title="The request, in code",
        code="""
async function openCamera(): Promise<MediaStream> {
  if (!navigator.mediaDevices?.getUserMedia) {
    throw new Error('Camera unavailable: needs HTTPS and a supporting browser');
  }

  return navigator.mediaDevices.getUserMedia({
    video: {
      facingMode: { ideal: 'environment' },   // rear camera on phones
      width:      { ideal: 1920 },            // ask high, accept less
      height:     { ideal: 1080 },
      frameRate:  { ideal: 30, max: 30 },     // max is a real ceiling
    },
    audio: {
      channelCount: 1,                        // mono halves audio bitrate
      echoCancellation: true,
      noiseSuppression: true,
    },
  });
}
""",
        caption="In an iframe you also need allow=\"camera; microphone\" on the frame element.",
        number=num(),
        note="""
Note facingMode: { ideal: 'environment' }. With `exact` this throws on a laptop with only a front
camera; with `ideal` it silently falls back. For a mobile-first capture flow that's what you want.
""",
    )

    slide_table(
        prs,
        eyebrow="Constraints",
        title="ideal vs exact vs min/max",
        lead="Constraints are a negotiation, not a command. The keyword decides what happens when the device can't comply.",
        headers=["Keyword", "Meaning", "If impossible", "Use for"],
        rows=[
            ["ideal", "Try to get as close as possible", "Silently gives you something else", "Almost everything"],
            ["exact", "This value or nothing", "Rejects with OverconstrainedError", "Hard requirements only"],
            ["max", "Hard upper bound", "Rejects", "Capping frame rate / cost"],
            ["min", "Hard lower bound", "Rejects", "Enforcing a quality floor"],
            ["1280 (bare)", "Shorthand for ideal", "Silently gives you something else", "Terse code"],
        ],
        col_widths=[1.3, 3.0, 2.6, 2.1],
        caption="Default to ideal, and add max only where an upper bound genuinely matters (frame rate is the usual one).",
        number=num(),
        highlight_rows=(0,),
        note="""
The trap: developers reach for `exact` to "make sure" they get 1080p, then get OverconstrainedError
on a third of devices. Use ideal and verify afterwards with getSettings() instead.
""",
    )

    slide_two_col(
        prs,
        eyebrow="Concepts",
        title="Resolution vs frame rate",
        left_head="Resolution \u2014 detail",
        left_items=[
            B("Pixels per frame. 1280\u00d7720 = 921,600 px."),
            B("Controls how much detail is visible: text, scratches, fine texture."),
            B("Ask high with ideal; hardware decides."),
            B("More pixels need more bits for the same sharpness."),
            B("Common: 480p, 720p, 1080p, 1440p, 2160p."),
            B("Prefer standard sizes \u2014 encoders and hardware paths are tuned for them.", style="good"),
        ],
        right_head="Frame rate \u2014 smoothness",
        right_items=[
            B("Frames per second. 24 / 30 / 60."),
            B("Controls motion smoothness only. Adds no detail."),
            B("Doubling fps roughly doubles the bits needed."),
            B("30 fps is the default answer for almost everything."),
            B("Below 24: longer exposure per frame, so more motion blur."),
            B("60 fps costs double for smoothness you rarely need.", style="bad"),
        ],
        number=num(),
        note="""
The key trade: a fixed bit budget can buy detail or smoothness, not both. For anything
documentary - inspecting damage, reading a serial number, capturing a whiteboard - spend on pixels
and hold frame rate at 30.
""",
    )

    slide_code(
        prs,
        eyebrow="Constraints",
        title="Always read back what you actually got",
        lead="This is the highest-value five lines in the whole pipeline.",
        code="""
const [track] = stream.getVideoTracks();
const { width = 640, height = 480, frameRate = 30, facingMode } = track.getSettings();

console.log(`capturing ${width}x${height} @ ${frameRate}fps (${facingMode})`);

// You can also change constraints mid-recording, e.g. to shed load:
await track.applyConstraints({ frameRate: 20 });
""",
        caption="Ask for 1080p, get 480p, encode 480p at a 1080p bitrate \u2014 double the file, none of the detail. "
                "Derive the bitrate from getSettings(), never from what you requested.",
        number=num(),
        note="""
applyConstraints is the graceful-degradation hook: if your upload queue is backing up, drop frame rate
instead of failing. It returns a promise and may reject if the new constraints are impossible.
""",
    )

    # ---------------------------------------------------------------- 03 encode
    slide_section(prs, index=3, title="Encode & package",
                  blurb="Codecs, containers, and the MIME string that ties them together.", accent=ACCENT_2)

    slide_bullets(
        prs,
        eyebrow="MIME",
        title="A codec is not a container",
        lead="'video/webm;codecs=vp9,opus'   \u2192   container = webm, video codec = vp9, audio codec = opus",
        items=[
            B("Container \u2014 the box. Holds tracks, timestamps, metadata. Says nothing about compression. "
              "WebM, MP4, Matroska."),
            B("Video codec \u2014 the compression algorithm for pixels. VP8, VP9, H.264, H.265, AV1."),
            B("Audio codec \u2014 the same for sound. Opus, Vorbis, AAC."),
            B("MIME type string \u2014 how you request a specific combination from MediaRecorder."),
            B("Conventional pairings:", style="head"),
            B("WebM carries VP8 or VP9 with Opus or Vorbis."),
            B("MP4 carries H.264 or H.265 with AAC."),
            B("\u201cWebM vs VP9\u201d is a category error \u2014 WebM is the box, VP9 is what's inside it.", style="warn"),
        ],
        number=num(),
        accent=ACCENT_2,
        note="""
Once this distinction lands, the MIME strings stop looking arbitrary. It also explains why "I need an
MP4" and "I need H.264" are different requirements, though in practice they travel together.
""",
    )

    slide_table(
        prs,
        eyebrow="Codecs",
        title="The codecs you'll actually meet",
        headers=["Codec", "Origin", "Efficiency", "Encode cost", "Notes"],
        rows=[
            ["VP8", "Google / On2, 2010", "baseline", "low", "Royalty-free. Safe on weak hardware."],
            ["H.264 / AVC", "MPEG, 2003", "+20\u201330% vs VP8", "low (HW)", "Universal playback. Safari's output."],
            ["VP9", "Google, 2013", "+30\u201350% vs VP8", "medium\u2013high", "Royalty-free. YouTube's workhorse."],
            ["H.265 / HEVC", "MPEG, 2013", "\u2248 VP9", "high", "Licensing mess. Not in MediaRecorder."],
            ["AV1", "AOMedia, 2018", "+30% vs VP9", "very high", "Royalty-free. Encoder support thin."],
        ],
        col_widths=[1.5, 1.9, 1.8, 1.3, 3.9],
        caption="Efficiency order:   VP8 \u2248 H.264 Baseline  <  H.264 High  <  VP9 \u2248 H.265  <  AV1",
        number=num(),
        accent=ACCENT_2,
        highlight_rows=(2,),
        note="""
Better compression always costs CPU. VP9 at 1080p30 on a mid-range Android will throttle and start
dropping frames. If the recording device is unknown or weak, VP8 finishing cleanly beats VP9
stuttering. Efficiency figures are rough consensus, not guarantees - they vary by content and encoder.
""",
    )

    slide_code(
        prs,
        eyebrow="MIME",
        title="Probe, don't assume",
        lead="You are not expressing a preference so much as discovering what this browser will give you.",
        code="""
function pickMimeType(): string {
  const candidates = [
    'video/webm;codecs=vp9,opus',   // best size, Chrome / Edge / Firefox
    'video/webm;codecs=vp8,opus',   // cheaper to encode, wide support
    'video/mp4',                    // Safari: H.264 + AAC
  ];
  return candidates.find((t) => MediaRecorder.isTypeSupported(t)) ?? '';
}

const recorder = new MediaRecorder(stream, { mimeType: pickMimeType() });

// The browser may substitute something else. Trust the recorder, not your request:
const actual = recorder.mimeType;
const ext = actual.includes('mp4') ? 'mp4' : 'webm';
""",
        caption="Safari produces H.264 in MP4 and will not encode WebM. Plan for two output formats, always.",
        number=num(),
        accent=ACCENT_2,
        note="""
Passing '' lets the browser choose, which is fine as a last resort. Note isTypeSupported is about
*encoding* here - decoding support is much broader, so a WebM you cannot record in Safari will still
usually play there.
""",
    )

    # ---------------------------------------------------------------- 04 recorder
    slide_section(prs, index=4, title="MediaRecorder",
                  blurb="The lifecycle, the events, and every option worth setting.", accent=ACCENT_3)

    slide_bullets(
        prs,
        eyebrow="Lifecycle",
        title="States and events",
        lead="inactive  \u2192  start()  \u2192  recording  \u21c4  pause() / resume()  \u2192  stop()  \u2192  inactive",
        items=[
            B("start(timeslice) \u2014 emits a dataavailable event every timeslice milliseconds."),
            B("start() with no argument \u2014 emits exactly one Blob when you stop. Simple, but nothing is "
              "recoverable until the very end."),
            B("dataavailable \u2014 event.data is a Blob. Always check .size > 0 before keeping it."),
            B("stop \u2014 fires after the final dataavailable, so assembling here never loses the tail.", style="good"),
            B("error \u2014 rare, but surfaces encoder failures. Always subscribe."),
            B("pause() / resume() \u2014 no chunks emitted while paused; timestamps stay continuous."),
            B("requestData() \u2014 forces a dataavailable immediately without stopping."),
            B("Stopping the recorder does not stop the camera. Stop the tracks separately.", style="warn"),
        ],
        number=num(),
        accent=ACCENT_3,
        note="""
Emphasise the ordering guarantee: final dataavailable then stop. It means the onstop handler is the
correct and safe place to assemble the Blob, and you do not need any extra coordination.
""",
    )

    slide_code(
        prs,
        eyebrow="Configuration",
        title="Every option that matters",
        code="""
const recorder = new MediaRecorder(stream, {
  mimeType: 'video/webm;codecs=vp9,opus',
  videoBitsPerSecond: 2_500_000,   // the knob that sets file size
  audioBitsPerSecond: 64_000,      // 64k mono Opus is plenty for speech
  // bitsPerSecond: 2_564_000,     // combined alternative; browser splits it
});

// These are HINTS. The spec lets the browser deviate. Read back what it chose:
console.log(recorder.videoBitsPerSecond, recorder.audioBitsPerSecond, recorder.mimeType);

recorder.ondataavailable = (e) => e.data.size && chunks.push(e.data);
recorder.onerror = (e) => console.error('recorder failed', e);
recorder.start(3000);   // a chunk every 3 seconds
""",
        caption="Leave the bitrate unset and Chrome picks roughly 2.5 Mbps for video \u2014 about 20 MB per minute, "
                "whatever the resolution.",
        number=num(),
        accent=ACCENT_3,
        note="""
That default is the reason so many recordings come out at ~20 MB/min regardless of settings: nobody
configured the bitrate. It is also why 480p unconfigured looks great and 1080p unconfigured looks soft.
""",
    )

    # ---------------------------------------------------------------- 05 sizing
    slide_section(prs, index=5, title="Sizing the file",
                  blurb="Bitrate, bits per pixel, and arithmetic you can do in your head.", accent=VIOLET)

    slide_bullets(
        prs,
        eyebrow="Bitrate",
        title="The only direct control over file size",
        lead="Bits per second the encoder aims to produce. Everything else influences size only indirectly.",
        items=[
            B("Set via videoBitsPerSecond and audioBitsPerSecond."),
            B("Resolution, frame rate and codec do NOT change size once bitrate is pinned. They change "
              "how good that bitrate looks."),
            B("Halve the resolution at a fixed bitrate and you get the same file size, a sharper picture.", style="good"),
            B("Want a smaller file? Lower the bitrate. Then check it still looks acceptable."),
            B("Caveats worth knowing:", style="head"),
            B("It's a target, not a guarantee \u2014 a static scene may come in well under it, so treat your "
              "estimate as an upper bound."),
            B("No CRF / quality mode and no two-pass in MediaRecorder. Exact sizes need re-encoding."),
            B("Unset \u2192 Chrome defaults to about 2.5 Mbps video."),
        ],
        number=num(),
        accent=VIOLET,
        note="""
The "halve the resolution, same size, sharper picture" line is the one that makes people rethink their
settings. Fewer pixels sharing the same bits means more bits per pixel.
""",
    )

    slide_formula(
        prs,
        eyebrow="Formula",
        title="File size is bitrate \u00d7 duration",
        formula="bytes  \u2248  (videoBitsPerSecond + audioBitsPerSecond)\n\u00f7 8  \u00d7  durationSeconds",
        sublines=[
            ("\u00f7 8", "Bits to bytes. Bitrates are quoted in bits, file sizes in bytes.", ACCENT),
            ("+1\u20132%", "Container overhead: WebM cluster headers, MP4 moov atom.", ACCENT_3),
            ("1 Mbps \u2248 7.5 MB/min", "The shortcut worth memorising: total Mbps \u00d7 7.5.", ACCENT_2),
        ],
        footnote="Derivation:  1,000,000 / 8 = 125,000 bytes/s  \u00d7  60 = 7,500,000 bytes = 7.5 MB per minute.",
        number=num(),
        accent=VIOLET,
        note="""
Decimal MB (10^6) throughout, which is what upload limits and file managers mean. In binary MiB the
numbers are about 4.6% smaller.
""",
    )

    slide_bullets(
        prs,
        eyebrow="bpp",
        title="Bits per pixel per frame",
        lead="bpp is the bridge from \u201cresolution and frame rate\u201d to \u201ca bitrate that actually looks right.\u201d",
        items=[
            B("bitrate  \u2248  width \u00d7 height \u00d7 fps \u00d7 bpp"),
            B("Typical ranges:", style="head"),
            B("0.07 \u2013 0.15 for VP8 and H.264"),
            B("0.05 \u2013 0.10 for VP9 (same quality, fewer bits)"),
            B("0.10 \u2013 0.15 when fine detail is the point of the recording"),
            B("Reading the number:", style="head"),
            B("Too low \u2014 blockiness, and fine low-contrast detail gets smoothed away entirely."),
            B("Too high \u2014 a bigger file with no visible improvement."),
            B("It is an empirical rule of thumb, not a property of the codec. Calibrate on real footage.", style="warn"),
        ],
        number=num(),
        accent=VIOLET,
        note="""
The failure mode to stress: scratches, paint swirl, small text and film grain are low-contrast
high-frequency detail, which is exactly what a codec discards first. At a low bpp the video looks
"fine" while the thing you were documenting has been erased. That is invisible until someone zooms in.
""",
    )

    slide_calc(
        prs,
        eyebrow="Worked example",
        title="720p30 at 0.09 bpp, end to end",
        steps=[
            ("1280 \u00d7 720", "921,600", "pixels per frame"),
            ("\u00d7 30 fps", "27,648,000", "pixels per second"),
            ("\u00d7 0.09 bpp", "2,488,320", "\u2248 2.5 Mbps video"),
            ("+ 128,000", "2,628,000", "add stereo Opus audio \u2192 total bits/s"),
            ("\u00f7 8", "328,500", "bytes per second"),
            ("\u00d7 60", "19,710,000", "bytes per minute"),
        ],
        result="\u2248 19.7 MB per minute        shortcut:  2.628 Mbps \u00d7 7.5 = 19.7",
        number=num(),
        accent=VIOLET,
        note="""
Do this once on the board and the ladder on the next slide becomes obvious rather than magic.
Note 0.09 bpp is chosen here so the answer lands on 2.5 Mbps, which is both the conventional 720p
figure and Chrome's default. At 0.08 you would get 2.2 Mbps and about 17 MB/min.
""",
    )

    slide_table(
        prs,
        eyebrow="Reference",
        title="Bitrate and size ladder",
        lead="Every row is width \u00d7 height \u00d7 fps \u00d7 bpp, plus 64 kbps audio, \u00d7 7.5 for MB per minute.",
        headers=["Capture", "bpp", "Video bitrate", "MB / min", "MB for 90 s"],
        rows=[
            ["480p30  (854\u00d7480)", "0.08", "1.0 Mbps", "7.8", "12"],
            ["720p24", "0.08", "1.8 Mbps", "13.8", "21"],
            ["720p30", "0.09", "2.5 Mbps", "19.2", "29"],
            ["1080p30", "0.10", "6.2 Mbps", "47", "70"],
            ["1080p30  detail-critical", "0.13", "8.1 Mbps", "61", "92"],
            ["1080p60", "0.10", "12.4 Mbps", "94", "141"],
            ["1080p30  VP9", "0.09", "5.6 Mbps", "42", "64"],
        ],
        col_widths=[3.4, 1.1, 2.0, 1.6, 1.8],
        caption="1080p60 vs 1080p30: double the file for smoothness, zero extra detail. That trade is almost never worth it.",
        number=num(),
        accent=VIOLET,
        highlight_rows=(2, 4),
        note="""
Point at the 1080p60 row: 94 MB/min is where naive settings land people. Then point at 720p30 at
19 MB/min, which is fine for most purposes. A 5x difference from two settings.
""",
    )

    # ---------------------------------------------------------------- 06 configs
    slide_section(prs, index=6, title="Recommended configuration",
                  blurb="A sane default, a performance-first variant, and one for detail-critical capture.")

    slide_code(
        prs,
        eyebrow="Standard",
        title="The sane default: 720p30",
        lead="Good for talking heads, general-purpose recording, and anywhere upload bandwidth matters.",
        code="""
const stream = await navigator.mediaDevices.getUserMedia({
  video: { width: { ideal: 1280 }, height: { ideal: 720 }, frameRate: { ideal: 30, max: 30 } },
  audio: { echoCancellation: true, noiseSuppression: true },
});

const recorder = new MediaRecorder(stream, {
  mimeType: pickMimeType(),        // VP9 > VP8 > MP4
  videoBitsPerSecond: 2_500_000,   // 0.09 bpp at 720p30
  audioBitsPerSecond: 128_000,     // stereo
});
recorder.start(3000);
""",
        caption="\u2248 19 MB per minute. Widely supported, encodes cheaply, streams comfortably over 4G.",
        number=num(),
        note="""
If someone only remembers one configuration from this deck, this is the one. It is close to Chrome's
default, so it also explains what you get when you configure nothing.
""",
    )

    slide_two_col(
        prs,
        eyebrow="Performance",
        title="Configuring for performance",
        left_head="Do",
        left_items=[
            B("720p30 with VP8 on unknown or low-end devices \u2014 cheapest encode path.", style="good"),
            B("Cap frame rate with max, not just ideal.", style="good"),
            B("Stick to standard resolutions so hardware paths engage.", style="good"),
            B("Mono audio at 64 kbps Opus.", style="good"),
            B("timeslice of 2\u20135 s: small enough to stream, large enough to be efficient.", style="good"),
            B("Watch recorded-minus-uploaded bytes and shed frame rate under pressure.", style="good"),
            B("Persist chunks to IndexedDB as they arrive.", style="good"),
        ],
        right_head="Avoid",
        right_items=[
            B("1080p60 \u2014 double the bits for smoothness nobody is grading.", style="bad"),
            B("VP9 or AV1 for live capture on mid-range phones \u2014 throttling and dropped frames.", style="bad"),
            B("ffmpeg.wasm on the capture device \u2014 multi-MB download, slow, needs COOP/COEP.", style="bad"),
            B("A canvas re-compositing pass at 1080p30 unless you truly need overlays: that is 62M pixels/s through JS.", style="bad"),
            B("Buffering the whole recording in memory \u2014 8 Mbps \u00d7 2 min \u2248 120 MB.", style="bad"),
            B("exact constraints \u2014 they turn a graceful downgrade into a hard failure.", style="bad"),
        ],
        number=num(),
        note="""
"Performance" here means two things at once: not dropping frames while encoding, and not cooking the
battery or thermals. Both push toward lower resolution, capped frame rate, and the cheaper codec -
the opposite direction from "quality", which is why you have to decide which one the use case needs.
""",
    )

    slide_code(
        prs,
        eyebrow="Detail-critical",
        title="When detail is the whole point",
        lead="Inspection, damage documentation, serial numbers, whiteboards \u2014 derive the bitrate from real settings.",
        code="""
const [track] = stream.getVideoTracks();
const { width = 1920, height = 1080, frameRate = 30 } = track.getSettings();

const mimeType = pickMimeType();
const bpp = mimeType.includes('vp9') ? 0.09 : 0.13;   // VP9 needs ~30% fewer bits

const recorder = new MediaRecorder(stream, {
  mimeType,
  videoBitsPerSecond: Math.round(width * height * frameRate * bpp),
  audioBitsPerSecond: 64_000,
});

// High-resolution stills beat any video frame for documentation (Chromium only):
const photo = await new ImageCapture(track).takePhoto();
""",
        caption="\u2248 61 MB per minute at 1080p30. Upload in chunks \u2014 do not hold two minutes of this in memory.",
        number=num(),
        accent=ACCENT_2,
        note="""
Two points. First, deriving bitrate from getSettings() means the config self-adjusts to whatever camera
you got. Second, if the goal is documentation, guided photo capture usually beats video: a phone still
is 12+ MP straight off the sensor with HDR, versus a 2 MP frame that has been through a motion-
compensated encoder. Video is then supporting context rather than the primary evidence.
""",
    )

    slide_bullets(
        prs,
        eyebrow="Performance",
        title="What actually degrades a recording",
        lead="Bitrate is the easiest knob, and rarely the real problem.",
        items=[
            B("Motion blur \u2014 moving the camera too fast. A slow pan with pauses beats a brisk walkaround."),
            B("Low light \u2014 sensor gain adds noise, noise is expensive to encode. Worse image AND a bigger "
              "file. Offer the torch where supported."),
            B("Autofocus hunting \u2014 little browser control; focusMode is Chromium-on-Android only."),
            B("Wrong camera \u2014 always request facingMode: { ideal: 'environment' } on mobile."),
            B("Thermal throttling \u2014 silently drops the delivered frame rate mid-recording."),
            B("Browser vs native \u2014 getUserMedia often gets a plainer pipeline than the native camera app "
              "(no multi-frame noise reduction, weaker HDR). iOS Safari caps what you can ask for."),
            B("Memory pressure \u2014 a large in-memory Blob on a phone invites a tab kill."),
        ],
        number=num(),
        note="""
Worth saying plainly: if capture quality is critical on mobile, `<input capture>` or a Capacitor
wrapper can beat a carefully tuned MediaRecorder, because you inherit the native ISP pipeline. The
trade is that you lose in-frame guidance and bitrate control.
""",
    )

    # ---------------------------------------------------------------- 07 delivery
    slide_section(prs, index=7, title="Getting the bytes out",
                  blurb="Chunks, assembly, and why order is non-negotiable.", accent=VIOLET)

    slide_code(
        prs,
        eyebrow="Chunks",
        title="From dataavailable to a File",
        code="""
private chunks: Blob[] = [];

private attach(recorder: MediaRecorder) {
  this.chunks = [];

  recorder.ondataavailable = (e: BlobEvent) => {
    if (e.data.size > 0) this.chunks.push(e.data);
  };

  recorder.onstop = () => {
    const blob = new Blob(this.chunks, { type: recorder.mimeType });   // concatenation
    const ext = recorder.mimeType.includes('mp4') ? 'mp4' : 'webm';
    const file = new File([blob], `capture-${Date.now()}.${ext}`, { type: recorder.mimeType });
    this.chunks = [];
    void this.upload(file);
  };

  recorder.start(3000);
}
""",
        caption="new Blob([...chunks]) concatenates in array order. That is the whole assembly step.",
        number=num(),
        accent=VIOLET,
        note="""
Use recorder.mimeType rather than the string you passed in, so the Blob type matches what the browser
actually produced. The final dataavailable fires before onstop, so nothing is lost.
""",
    )

    slide_bullets(
        prs,
        eyebrow="Critical",
        title="Chunks are not standalone video files",
        lead="They are slices of one continuous bitstream. This constrains how you are allowed to upload them.",
        items=[
            B("The first chunk carries the header \u2014 EBML and segment info for WebM, ftyp and moov for "
              "fragmented MP4."),
            B("Every later chunk is bare clusters or fragments with no header of its own."),
            B("Concatenating in order gives a valid file.", style="good"),
            B("A single chunk on its own is undecodable \u2014 you cannot play, thumbnail or validate it.", style="bad"),
            B("Order is mandatory and completeness is mandatory. One lost or reordered chunk corrupts "
              "everything after it.", style="warn"),
            B("Consequences for upload:", style="head"),
            B("No Promise.all over chunk requests. Send sequentially (RxJS concatMap) or reassemble by "
              "index server-side."),
            B("Make each request idempotent \u2014 put the index in the URL so a retry overwrites rather than "
              "duplicates."),
            B("S3 multipart needs parts \u2265 5 MiB, so coalesce small chunks before sending."),
        ],
        number=num(),
        accent=VIOLET,
        note="""
This is the slide people most need. "Chunked upload" here means streaming one file's bytes in order,
not uploading a series of little videos. Every design mistake downstream traces back to assuming
the latter.
""",
    )

    slide_flow(
        prs,
        eyebrow="Upload",
        title="A chunk-by-chunk protocol",
        steps=[
            ("Open", "POST /recordings", "Create a session before recording starts. Returns a sessionId.", ACCENT),
            ("Stream", "PUT .../chunks/:n", "One request per chunk, in order, index in the URL so retries are idempotent.", ACCENT_2),
            ("Verify", "POST .../complete", "Server checks no index is missing, then concatenates in index order.", ACCENT_3),
            ("Finish", "remux + store", "ffmpeg -c copy to fix duration, transcode to H.264 MP4, hash for the audit trail.", VIOLET),
        ],
        caption="GET /recordings/:id returns the indexes already received \u2014 that is your resume-after-crash hook. "
                "Stage chunks by index rather than appending, so an out-of-order retry cannot corrupt the file.",
        number=num(),
        accent=VIOLET,
        note="""
Staging-by-index versus append-as-you-go: append uses less storage but demands strict ordering and
fails silently if chunk 3 dies while 4 succeeds. Staging costs one extra pass and buys idempotency,
gap detection and resumability. For anything that matters, stage.
""",
    )

    slide_code(
        prs,
        eyebrow="Upload",
        title="Ordered, retrying upload in Angular",
        code="""
private readonly queue = new Subject<{ index: number; blob: Blob }>();

start(recorder: MediaRecorder) {
  // concatMap => one request in flight, strict submission order. Non-negotiable for a bitstream.
  this.queue.pipe(concatMap((chunk) => this.send(chunk))).subscribe();

  recorder.ondataavailable = (e) => {
    if (e.data.size) this.queue.next({ index: ++this.index, blob: e.data });
  };
  recorder.onstop = () => { this.queue.complete(); void this.finalize(); };
  recorder.start(3000);
}

private send({ index, blob }: { index: number; blob: Blob }) {
  return this.http.put(`/api/recordings/${this.sessionId}/chunks/${index}`, blob).pipe(
    retry({ count: 5, delay: (_, n) => timer(Math.min(1000 * 2 ** n, 30_000)) }),
    tap(() => this.bytesAcked.update((v) => v + blob.size)),
  );
}
""",
        caption="bytesRecorded \u2212 bytesAcked is your backpressure signal: if it climbs, warn the user or drop frame rate.",
        number=num(),
        accent=VIOLET,
        note="""
concatMap does double duty: ordering, and natural backpressure because it will not start request n+1
until n resolves. Exponential backoff matters more than usual - the places people record video are
exactly the places with one bar of signal.
""",
    )

    slide_bullets(
        prs,
        eyebrow="Upload",
        title="Why bother chunking at all",
        items=[
            B("At 8 Mbps you generate about 1 MB per second. Two minutes is 120 MB held in memory."),
            B("A tab kill after the user has walked away means no second take. That is the real argument."),
            B("Upload overlaps recording, so the whole job finishes sooner."),
            B("You get a live progress signal and a backpressure signal for free."),
            B("Pair it with IndexedDB \u2014 Blobs persist natively, so a reload can resume from the gap."),
            B("When not to chunk:", style="head"),
            B("Under about 20 MB, just buffer and POST a FormData once. A tenth of the code."),
            B("Don't want to own the code? tus is a mature resumable-upload protocol with clients and "
              "servers in most languages."),
        ],
        number=num(),
        accent=VIOLET,
        note="""
Rule of thumb: if losing the recording means asking a human to redo something physical, chunk it.
If the worst case is "record another ten seconds of yourself", don't bother.
""",
    )

    # ---------------------------------------------------------------- 08 gotchas
    slide_section(prs, index=8, title="Gotchas & checklist",
                  blurb="The failures that survive code review and show up in production.", accent=DANGER)

    slide_two_col(
        prs,
        eyebrow="Gotchas",
        title="Things that will bite you",
        left_head="Capture & encode",
        left_items=[
            B("Secure context: HTTPS or localhost, and allow=\"camera; microphone\" in iframes.", style="warn"),
            B("SSR: navigator.mediaDevices is undefined on the server. Guard with isPlatformBrowser.", style="warn"),
            B("srcObject cannot be bound from an Angular template \u2014 use a ViewChild.", style="warn"),
            B("Preview needs muted + autoplay + playsinline or it will not start.", style="warn"),
            B("Stop every track in ngOnDestroy or the camera light stays on.", style="warn"),
            B("Constraints are requests \u2014 verify with getSettings().", style="warn"),
        ],
        right_head="Package & deliver",
        right_items=[
            B("MediaRecorder WebM has no duration or seek cues: the scrubber breaks and duration reads "
              "Infinity. Fix by remuxing server-side (ffmpeg -c copy).", style="warn"),
            B("Never set Content-Type manually on a FormData post \u2014 you strip the multipart boundary.", style="warn"),
            B("reportProgress: true requires observe: 'events'.", style="warn"),
            B("URL.revokeObjectURL after previewing a recorded Blob.", style="warn"),
            B("Authorise every chunk request, not just session creation.", style="warn"),
            B("Clean up abandoned upload sessions on a schedule.", style="warn"),
        ],
        number=num(),
        accent=DANGER,
        colours=(ACCENT_2, ACCENT_2),
        note="""
The WebM duration bug is the sneakiest: the file plays fine, so it passes testing, and gets reported
later as "the seek bar doesn't work". You are likely remuxing to MP4 anyway, which fixes it for free.
""",
    )

    slide_bullets(
        prs,
        eyebrow="Angular",
        title="Structuring it in an Angular app",
        items=[
            B("A service owns the stream, the recorder and the upload queue. The component owns only the "
              "preview element and the buttons."),
            B("Expose state as signals \u2014 isRecording, bytesRecorded, bytesAcked, progress \u2014 so the "
              "template works with or without Zone.js."),
            B("Wrap teardown in ngOnDestroy: stop the recorder, stop the tracks, revoke object URLs, "
              "complete the queue."),
            B("Use concatMap for ordered uploads and retry({ count, delay }) for backoff. Never Promise.all."),
            B("Touch media APIs only in the browser: isPlatformBrowser or afterNextRender."),
            B("Add a beforeunload guard while recording or uploading is in flight."),
            B("Record the capture settings alongside the file \u2014 getSettings() plus the recorder's actual "
              "mimeType and bitrate. When someone says \u201cI can't see the detail\u201d, you'll know why."),
        ],
        number=num(),
        accent=DANGER,
        note="""
The last point is cheap and pays off constantly. Storing the real resolution, frame rate, codec and
bitrate next to each recording turns "the video is bad" from a guessing game into a lookup.
""",
    )

    slide_table(
        prs,
        eyebrow="Cheat sheet",
        title="Pick a configuration",
        headers=["Goal", "Capture", "Bitrate", "Result"],
        rows=[
            ["General / talking head", "720p30", "2.5 Mbps + 128k", "\u2248 19 MB/min"],
            ["Low-end device, battery", "720p30 VP8", "1.8 Mbps + 64k mono", "\u2248 14 MB/min"],
            ["Screen recording", "1080p, 15\u201330 fps", "3\u20135 Mbps + 64k", "\u2248 23\u201338 MB/min"],
            ["Detail / documentation", "1080p+ at 30 fps", "0.13 bpp \u2248 8 Mbps", "\u2248 61 MB/min, chunk it"],
            ["Archive / evidence", "highest available", "0.13 bpp, keep original", "remux to H.264 MP4"],
            ["Just attach a video", "<input capture>", "n/a \u2014 native app decides", "best quality, no code"],
        ],
        col_widths=[3.1, 2.6, 2.7, 2.6],
        caption="Screen recording tolerates low frame rates well: text is static, so spend the bits on pixels.",
        number=num(),
        accent=ACCENT_3,
        note="""
Close on the calibration method rather than the table: record ten seconds of the real subject, compute
blob.size * 8 / 10 for the effective bitrate, and have whoever consumes the footage tell you where
quality stops being acceptable. That threshold beats any generic recommendation, including this one.
""",
    )

    slide_closing(
        prs,
        title="Eight things to remember",
        items=[
            ("1", "Constraints are requests. Always read back track.getSettings()."),
            ("2", "A codec is not a container. Probe the MIME type; expect MP4 on Safari."),
            ("3", "File size = bitrate \u00d7 duration. Everything else is indirect."),
            ("4", "bpp bridges the gap: width \u00d7 height \u00d7 fps \u00d7 bpp."),
            ("5", "1 Mbps \u2248 7.5 MB per minute."),
            ("6", "Detail wants pixels, smoothness wants frames. Choose."),
            ("7", "Chunks are one bitstream: ordered and complete, or corrupt."),
            ("8", "Calibrate on real footage: blob.size \u00d7 8 \u00f7 seconds."),
        ],
        footer="Record cheap, verify with real subjects, and normalise to H.264 MP4 on the server.",
    )

    prs.save(path)
    return len(prs.slides._sldIdLst)


if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else "docs/recording-video-in-the-browser.pptx"
    count = build(out)
    print(f"wrote {out} ({count} slides)")
