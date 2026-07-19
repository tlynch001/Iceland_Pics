"""Shared visual language for the presentation: palette, type scale, slide
geometry, and small drawing helpers used by every slide builder in
deck_helpers.py.
"""
from __future__ import annotations

from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Emu, Inches, Pt
from pptx.oxml.ns import qn

FONT = "Aptos"

# ---- Palette --------------------------------------------------------------
CHARCOAL = RGBColor(0x2B, 0x2E, 0x33)
CHARCOAL_DARK = RGBColor(0x1E, 0x21, 0x25)
SLATE_BLUE = RGBColor(0x3E, 0x5C, 0x76)
GLACIER_BLUE = RGBColor(0x8F, 0xB4, 0xC9)
SOFT_GRAY = RGBColor(0xE4, 0xE6, 0xE8)
OFF_WHITE = RGBColor(0xFA, 0xF9, 0xF6)
MOSS = RGBColor(0x6E, 0x7B, 0x58)
VOLCANIC = RGBColor(0x4A, 0x45, 0x41)
WARN_RED = RGBColor(0x8B, 0x2E, 0x28)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

# ---- Slide geometry (16:9 widescreen) -------------------------------------
SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
MARGIN = Inches(0.55)
TITLE_TOP = Inches(0.35)
TITLE_HEIGHT = Inches(0.5)
CONTENT_TOP = Inches(1.5)
FOOTER_TOP = SLIDE_H - Inches(0.42)


def set_background(slide, color):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = color


def _set_font(run, size=18, color=CHARCOAL, bold=False, italic=False, name=FONT):
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run.font.bold = bold
    run.font.italic = italic
    run.font.name = name
    rPr = run.font._rPr
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = rPr.makeelement(qn("a:ea"), {})
        rPr.append(ea)
    ea.set("typeface", name)


def add_textbox(slide, left, top, width, height, word_wrap=True):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = word_wrap
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    return box


def set_paragraph(
    paragraph,
    text,
    size=18,
    color=CHARCOAL,
    bold=False,
    italic=False,
    align=PP_ALIGN.LEFT,
    space_after=6,
    space_before=0,
    line_spacing=None,
    font=FONT,
):
    paragraph.text = text
    paragraph.alignment = align
    paragraph.space_after = Pt(space_after)
    paragraph.space_before = Pt(space_before)
    if line_spacing:
        paragraph.line_spacing = line_spacing
    for run in paragraph.runs:
        _set_font(run, size=size, color=color, bold=bold, italic=italic, name=font)
    return paragraph


def add_title(slide, text, color=CHARCOAL, subtitle=None):
    box = add_textbox(slide, MARGIN, TITLE_TOP, SLIDE_W - Inches(2.3), TITLE_HEIGHT)
    tf = box.text_frame
    p = tf.paragraphs[0]
    set_paragraph(p, text, size=28, color=color, bold=True, space_after=0)
    rule_top = TITLE_TOP + Inches(0.56)
    rule = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, MARGIN, rule_top, Inches(1.05), Pt(3))
    rule.fill.solid()
    rule.fill.fore_color.rgb = MOSS
    rule.line.fill.background()
    rule.shadow.inherit = False
    if subtitle:
        sub_box = add_textbox(slide, MARGIN, rule_top + Inches(0.14), SLIDE_W - 2 * MARGIN, Inches(0.32))
        sp = sub_box.text_frame.paragraphs[0]
        set_paragraph(sp, subtitle, size=13.5, color=SLATE_BLUE, italic=True, space_after=0)
    return box


def add_footer(slide, page_number, total_pages=None, label="Tom & Pam's Iceland Adventure"):
    box = add_textbox(slide, MARGIN, FOOTER_TOP, SLIDE_W - 2 * MARGIN, Inches(0.3))
    p = box.text_frame.paragraphs[0]
    right = f"{page_number}" if not total_pages else f"{page_number} / {total_pages}"
    set_paragraph(p, f"{label}          {right}", size=9, color=RGBColor(0x9A, 0x9E, 0xA2), space_after=0)
    p.alignment = PP_ALIGN.LEFT
    # Right-align the page number by splitting into two text boxes instead.
    box.text_frame.paragraphs[0].text = label
    _set_font(box.text_frame.paragraphs[0].runs[0], size=9, color=RGBColor(0x9A, 0x9E, 0xA2))
    num_box = add_textbox(slide, SLIDE_W - MARGIN - Inches(1.0), FOOTER_TOP, Inches(1.0), Inches(0.3))
    np = num_box.text_frame.paragraphs[0]
    set_paragraph(np, right, size=9, color=RGBColor(0x9A, 0x9E, 0xA2), align=PP_ALIGN.RIGHT, space_after=0)
    return box


def add_status_pill(slide, left, top, text, optional=False):
    width = Inches(1.55) if optional else Inches(1.25)
    height = Inches(0.32)
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.adjustments[0] = 0.5
    shape.fill.solid()
    shape.fill.fore_color.rgb = MOSS if optional else SLATE_BLUE
    shape.line.fill.background()
    shape.shadow.inherit = False
    tf = shape.text_frame
    tf.margin_left = Emu(0)
    tf.margin_right = Emu(0)
    tf.margin_top = Emu(0)
    tf.margin_bottom = Emu(0)
    tf.word_wrap = False
    p = tf.paragraphs[0]
    set_paragraph(p, text.upper(), size=11, color=WHITE, bold=True, align=PP_ALIGN.CENTER, space_after=0)
    shape.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    return shape


def add_rect(slide, left, top, width, height, color, line=False):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    if not line:
        shape.line.fill.background()
    shape.shadow.inherit = False
    return shape


def add_rounded_rect(slide, left, top, width, height, color, radius=0.06):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.adjustments[0] = radius
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    shape.shadow.inherit = False
    return shape


def add_bullets(box, items, size=15, color=CHARCOAL, space_after=6, bullet_char="\u2013", bold_lead=False):
    tf = box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        lead = None
        text = item
        if isinstance(item, tuple):
            lead, text = item
        full_text = f"{bullet_char}  {text}" if bullet_char else f"{text}"
        set_paragraph(p, full_text, size=size, color=color, space_after=space_after)
        if lead:
            # Bold the lead-in label if provided as (lead, rest)
            p.text = ""
            r1 = p.add_run()
            r1.text = f"{bullet_char}  {lead} "
            _set_font(r1, size=size, color=color, bold=True)
            r2 = p.add_run()
            r2.text = text
            _set_font(r2, size=size, color=color, bold=False)
    return box


_FONT_CACHE = {}
_MEASURE_DPI = 300


def _measure_font(size_pt):
    from PIL import ImageFont

    key = round(size_pt, 1)
    if key not in _FONT_CACHE:
        candidates = [
            "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        ]
        font = None
        pixel_size = max(int(round(size_pt * _MEASURE_DPI / 72)), 8)
        for path in candidates:
            try:
                # Liberation Sans is metrically compatible with Arial and a
                # close stand-in for Aptos/Calibri-style fonts for the
                # purpose of estimating wrapped line counts.
                font = ImageFont.truetype(path, pixel_size)
                break
            except Exception:
                continue
        if font is None:
            font = ImageFont.load_default()
        _FONT_CACHE[key] = font
    return _FONT_CACHE[key]


def wrapped_line_count(text: str, size_pt: float, max_width_in: float) -> int:
    """Estimate how many lines ``text`` will wrap to at ``size_pt`` inside a
    box ``max_width_in`` inches wide, using Liberation Sans metrics as a
    close stand-in for the deck's Aptos/Calibri-style body font. Used only
    to size layout boxes generously enough to avoid overlap - not meant to
    be pixel-perfect.
    """
    if not text:
        return 1
    font = _measure_font(size_pt)
    # Measure against a slightly narrower budget than the real box so the
    # estimate errs toward "one extra line" rather than risking overlap.
    max_width_px = max_width_in * _MEASURE_DPI * 0.88
    words = text.split()
    lines = 1
    line = ""
    for word in words:
        trial = f"{line} {word}".strip()
        w = font.getlength(trial)
        if w > max_width_px and line:
            lines += 1
            line = word
        else:
            line = trial
    return max(lines, 1)


def estimate_block_height_in(text: str, size_pt: float, max_width_in: float, line_spacing: float = 1.22) -> float:
    lines = wrapped_line_count(text, size_pt, max_width_in)
    line_height_in = (size_pt / 72.0) * line_spacing
    return lines * line_height_in


def picture_frame(slide, left, top, width, height, line_color=WHITE, line_width=Pt(2.25)):
    """A thin frame rectangle to sit visually behind/around a photo."""
    frame = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    frame.fill.background()
    frame.line.color.rgb = line_color
    frame.line.width = line_width
    frame.shadow.inherit = False
    return frame
