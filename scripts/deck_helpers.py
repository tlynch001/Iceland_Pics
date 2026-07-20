"""Composite slide builders. Each function appends one fully-formed slide
to a python-pptx Presentation, using the low-level helpers in deck_theme.py
and the image-cropping helper in image_utils.py.

Keeping these as small, focused functions (rather than one large script)
is what lets build_presentation.py stay a short, readable orchestration
script.
"""
from __future__ import annotations

import os

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Inches, Pt

import deck_theme as theme
from image_utils import crop_to_ratio, get_image_size

PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PHOTOS_DIR = os.path.join(PROJECT_ROOT, "assets", "sourced_photos")
MAPS_DIR = os.path.join(PROJECT_ROOT, "assets", "maps")
CROPPED_DIR = os.path.join(PROJECT_ROOT, "assets", "sourced_photos", "cropped")

_credit_lookup_cache = None


def _load_credits():
    global _credit_lookup_cache
    if _credit_lookup_cache is None:
        import json

        with open(os.path.join(PROJECT_ROOT, "data", "image_credits.json")) as f:
            data = json.load(f)
        _credit_lookup_cache = {c["slug"]: c for c in data["images"]}
    return _credit_lookup_cache


def credit_line_for(slug: str) -> str:
    credits = _load_credits()
    c = credits.get(slug)
    if not c:
        return ""
    artist = c["artist"] or "Unknown"
    return f"Photo: {artist}, Wikimedia Commons ({c['license']})"


def _cropped_photo_path(slug: str, width_in: float, height_in: float, focus=(0.5, 0.5)) -> str:
    src_path = os.path.join(PHOTOS_DIR, f"{slug}.jpg")
    if not os.path.exists(src_path):
        alt = os.path.join(PHOTOS_DIR, f"{slug}.png")
        src_path = alt if os.path.exists(alt) else src_path
    ratio_tag = f"{width_in:.2f}x{height_in:.2f}".replace(".", "_")
    dest_path = os.path.join(CROPPED_DIR, f"{slug}_{ratio_tag}.jpg")
    if not os.path.exists(dest_path):
        target_ratio = width_in / height_in
        crop_to_ratio(src_path, dest_path, target_ratio, focus=focus)
    return dest_path


def add_photo(slide, slug, left, top, width, height, focus=(0.5, 0.5), frame=True, credit=True):
    path = _cropped_photo_path(slug, width / Inches(1), height / Inches(1), focus=focus)
    slide.shapes.add_picture(path, left, top, width=width, height=height)
    if frame:
        theme.picture_frame(slide, left, top, width, height)
    if credit:
        cbox = theme.add_textbox(slide, left, top + height + Inches(0.03), width, Inches(0.22))
        cp = cbox.text_frame.paragraphs[0]
        theme.set_paragraph(cp, credit_line_for(slug), size=9, color=theme.SLATE_BLUE, italic=True, space_after=0)
    return path


def add_map_image(slide, map_slug, left, top, max_width, max_height):
    path = os.path.join(MAPS_DIR, f"{map_slug}.png")
    w_px, h_px = get_image_size(path)
    ratio = w_px / h_px
    width = max_width
    height = width / ratio
    if height > max_height:
        height = max_height
        width = height * ratio
    slide.shapes.add_picture(path, left, top, width=width, height=height)
    theme.picture_frame(slide, left, top, width, height, line_color=theme.SOFT_GRAY, line_width=Pt(1))
    return width, height


def new_slide(prs, bg=theme.OFF_WHITE):
    blank = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank)
    theme.set_background(slide, bg)
    return slide


# ---------------------------------------------------------------------------
# Cover / structural slides
# ---------------------------------------------------------------------------

def cover_slide(prs, title_lines, subtitle, photo_slug="cover"):
    slide = new_slide(prs, bg=theme.CHARCOAL_DARK)
    path = _cropped_photo_path(photo_slug, 13.333, 7.5, focus=(0.5, 0.42))
    slide.shapes.add_picture(path, 0, 0, width=theme.SLIDE_W, height=theme.SLIDE_H)

    overlay = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(4.55), theme.SLIDE_W, theme.SLIDE_H - Inches(4.55))
    overlay.fill.solid()
    overlay.fill.fore_color.rgb = theme.CHARCOAL_DARK
    overlay.line.fill.background()
    overlay.shadow.inherit = False

    # Set semi-transparent overlay via raw XML alpha (python-pptx has no
    # first-class transparency API on shape fills).
    from pptx.oxml.ns import qn as _qn

    solidFill = overlay.fill.fore_color._xFill
    srgb = solidFill.find(_qn("a:srgbClr"))
    alpha_el = srgb.makeelement(_qn("a:alpha"), {"val": "72000"})
    srgb.append(alpha_el)

    box = theme.add_textbox(slide, Inches(0.75), Inches(4.85), Inches(11.8), Inches(1.7))
    tf = box.text_frame
    for i, line in enumerate(title_lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        theme.set_paragraph(p, line, size=40, color=theme.WHITE, bold=True, space_after=2)

    sub_box = theme.add_textbox(slide, Inches(0.75), Inches(6.55), Inches(11.8), Inches(0.5))
    sp2 = sub_box.text_frame.paragraphs[0]
    theme.set_paragraph(sp2, subtitle, size=18, color=theme.SOFT_GRAY, space_after=0)
    return slide


def section_divider_slide(prs, title, subtitle, note=None, photo_slug=None, focus=(0.5, 0.5)):
    slide = new_slide(prs, bg=theme.SLATE_BLUE)
    if photo_slug:
        path = _cropped_photo_path(photo_slug, 5.6, 7.5, focus=focus)
        slide.shapes.add_picture(path, theme.SLIDE_W - Inches(5.6), 0, width=Inches(5.6), height=theme.SLIDE_H)
        band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, theme.SLIDE_W - Inches(5.6), theme.SLIDE_H)
        band.fill.solid()
        band.fill.fore_color.rgb = theme.SLATE_BLUE
        band.line.fill.background()
        band.shadow.inherit = False
        text_width = theme.SLIDE_W - Inches(5.6) - Inches(1.1)
    else:
        text_width = Inches(9.5)

    title_top_in = 2.9
    text_width_in = text_width / Inches(1)
    title_h_in = theme.estimate_block_height_in(title, 38, text_width_in, line_spacing=1.08)
    box = theme.add_textbox(slide, Inches(0.75), Inches(title_top_in), text_width, Inches(title_h_in + 0.15))
    p = box.text_frame.paragraphs[0]
    theme.set_paragraph(p, title, size=38, color=theme.WHITE, bold=True, space_after=0)

    sub_top_in = title_top_in + title_h_in + 0.22
    sub_h_in = theme.estimate_block_height_in(subtitle, 17, text_width_in)
    sub_box = theme.add_textbox(slide, Inches(0.75), Inches(sub_top_in), text_width, Inches(sub_h_in + 0.1))
    sp = sub_box.text_frame.paragraphs[0]
    theme.set_paragraph(sp, subtitle, size=17, color=theme.SOFT_GRAY, space_after=0)

    if note:
        note_top_in = sub_top_in + sub_h_in + 0.28
        note_box = theme.add_textbox(slide, Inches(0.75), Inches(note_top_in), text_width, Inches(0.8))
        npar = note_box.text_frame.paragraphs[0]
        theme.set_paragraph(npar, note, size=13, color=theme.GLACIER_BLUE, italic=True, space_after=0)
    return slide


# ---------------------------------------------------------------------------
# Text / table content slides
# ---------------------------------------------------------------------------

def bullet_slide(prs, title, bullets, subtitle=None, size=17, two_column=False, footer_note=None):
    slide = new_slide(prs)
    theme.add_title(slide, title, subtitle=subtitle)
    top = theme.CONTENT_TOP
    if two_column:
        half = (len(bullets) + 1) // 2
        col_w = (theme.SLIDE_W - 2 * theme.MARGIN - Inches(0.4)) / 2
        box1 = theme.add_textbox(slide, theme.MARGIN, top, col_w, Inches(5.3))
        theme.add_bullets(box1, bullets[:half], size=size)
        box2 = theme.add_textbox(slide, theme.MARGIN + col_w + Inches(0.4), top, col_w, Inches(5.3))
        theme.add_bullets(box2, bullets[half:], size=size)
    else:
        box = theme.add_textbox(slide, theme.MARGIN, top, theme.SLIDE_W - 2 * theme.MARGIN, Inches(5.3))
        theme.add_bullets(box, bullets, size=size)
    if footer_note:
        note_box = theme.add_textbox(slide, theme.MARGIN, Inches(6.55), theme.SLIDE_W - 2 * theme.MARGIN, Inches(0.4))
        npar = note_box.text_frame.paragraphs[0]
        theme.set_paragraph(npar, footer_note, size=12, color=theme.SLATE_BLUE, italic=True, space_after=0)
    return slide


def _style_table(table, header=True, font_size=13):
    tbl = table._tbl
    for row in table.rows:
        for cell in row.cells:
            cell.margin_left = Inches(0.08)
            cell.margin_right = Inches(0.08)
            cell.margin_top = Inches(0.04)
            cell.margin_bottom = Inches(0.04)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE


def itinerary_table_slide(prs, days):
    slide = new_slide(prs)
    theme.add_title(slide, "Trip-at-a-Glance Itinerary", subtitle="September 8-18, 2026  \u2022  11 days, one Anchor Experience per day, Reykjavik to the glacier lagoon and back")
    top = theme.CONTENT_TOP
    rows = len(days) + 1
    cols = 3
    table_w = theme.SLIDE_W - 2 * theme.MARGIN
    table_h = Inches(5.55)
    gtable = slide.shapes.add_table(rows, cols, theme.MARGIN, top, table_w, table_h).table
    gtable.columns[0].width = Inches(1.55)
    gtable.columns[1].width = Inches(1.65)
    gtable.columns[2].width = table_w - Inches(1.55) - Inches(1.65)

    headers = ["Day / Date", "Overnight", "Anchor Experience"]
    for c, h in enumerate(headers):
        cell = gtable.cell(0, c)
        cell.text = h
        p = cell.text_frame.paragraphs[0]
        theme.set_paragraph(p, h, size=13, color=theme.WHITE, bold=True, space_after=0)
        cell.fill.solid()
        cell.fill.fore_color.rgb = theme.CHARCOAL

    for r, day in enumerate(days, start=1):
        # Compact "Day N - Sep D" form, deliberately short so this column
        # never wraps to more than one line - a wrapped date column was
        # previously pushing the 12-row table taller than the slide,
        # silently cutting off the last several days when rendered.
        date_part = day["date"].split(",")[1].strip() if "," in day["date"] else day["date"]
        month_day = date_part.replace("September", "Sep")
        cell0 = gtable.cell(r, 0)
        theme.set_paragraph(cell0.text_frame.paragraphs[0], f"Day {day['day_number']} \u2013 {month_day}", size=11, color=theme.CHARCOAL, bold=True, space_after=0)

        cell1 = gtable.cell(r, 1)
        theme.set_paragraph(cell1.text_frame.paragraphs[0], day["overnight"], size=11, color=theme.SLATE_BLUE, space_after=0)

        cell2 = gtable.cell(r, 2)
        plan_text = day.get("anchor_experience") or day["title"]
        if day.get("flexible_choice"):
            plan_text += "  (flexible choice)"
        theme.set_paragraph(cell2.text_frame.paragraphs[0], plan_text, size=11, color=theme.CHARCOAL, space_after=0)

        bg = theme.OFF_WHITE if r % 2 == 0 else theme.SOFT_GRAY
        for c in range(3):
            gtable.cell(r, c).fill.solid()
            gtable.cell(r, c).fill.fore_color.rgb = bg

    _style_table(gtable)
    return slide


# ---------------------------------------------------------------------------
# Route map slides
# ---------------------------------------------------------------------------

def route_map_slide(prs, title, subtitle, map_slug, stops, note=None, optional_day=False):
    slide = new_slide(prs)
    theme.add_title(slide, title, subtitle=subtitle)
    if optional_day:
        theme.add_status_pill(slide, theme.SLIDE_W - theme.MARGIN - Inches(2.0), theme.TITLE_TOP + Inches(0.02), "Optional Day Plan", optional=True)

    map_left = theme.MARGIN
    map_top = theme.CONTENT_TOP
    max_w = Inches(8.6)
    max_h = Inches(5.15)
    add_map_image(slide, map_slug, map_left, map_top, max_w, max_h)

    legend_left = theme.MARGIN + max_w + Inches(0.35)
    legend_width = theme.SLIDE_W - theme.MARGIN - legend_left
    legend_box = theme.add_textbox(slide, legend_left, map_top, legend_width, Inches(0.35))
    lp = legend_box.text_frame.paragraphs[0]
    theme.set_paragraph(lp, "Stops in order", size=14, color=theme.CHARCOAL, bold=True, space_after=0)

    y = map_top + Inches(0.45)
    for stop in stops:
        row = theme.add_textbox(slide, legend_left, y, legend_width, Inches(0.42))
        tf = row.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        num_color = theme.MOSS if stop.get("optional") else theme.SLATE_BLUE
        r1 = p.add_run()
        r1.text = f"{stop['number']}.  "
        theme._set_font(r1, size=14, color=num_color, bold=True)
        r2 = p.add_run()
        label = stop["name"] + ("  (optional)" if stop.get("optional") else "")
        r2.text = label
        theme._set_font(r2, size=13.5, color=theme.CHARCOAL, bold=False)
        y += Inches(0.4)

    if note:
        note_box = theme.add_textbox(slide, legend_left, y + Inches(0.1), legend_width, Inches(1.4))
        ntf = note_box.text_frame
        ntf.word_wrap = True
        npar = ntf.paragraphs[0]
        theme.set_paragraph(npar, note, size=12.5, color=theme.SLATE_BLUE, italic=True, space_after=0)

    map_note = theme.add_textbox(slide, map_left, map_top + max_h + Inches(0.08), max_w, Inches(0.3))
    mp = map_note.text_frame.paragraphs[0]
    theme.set_paragraph(mp, "Route line follows the actual road network (OpenStreetMap data); a straight fallback line is used only if live routing is unavailable.", size=10, color=theme.SLATE_BLUE, italic=True, space_after=0)
    return slide


# ---------------------------------------------------------------------------
# Location detail slides
# ---------------------------------------------------------------------------

def location_slide(prs, loc, photo_slug=None, map_slug=None, focus=(0.5, 0.5), extra_bullets=None):
    slide = new_slide(prs)
    optional = loc.get("planned_status") == "optional"
    theme.add_title(slide, loc["name"], subtitle=f"{loc['itinerary_day']}")
    theme.add_status_pill(
        slide,
        theme.SLIDE_W - theme.MARGIN - (Inches(1.7) if optional else Inches(1.35)),
        theme.TITLE_TOP + Inches(0.02),
        "Optional" if optional else "Planned",
        optional=optional,
    )

    photo_w = Inches(6.3)
    photo_h = Inches(4.67)
    photo_left = theme.MARGIN
    photo_top = theme.CONTENT_TOP
    photo_key = photo_slug or loc["slug"]
    if os.path.exists(os.path.join(PHOTOS_DIR, f"{photo_key}.jpg")) or os.path.exists(os.path.join(PHOTOS_DIR, f"{photo_key}.png")):
        add_photo(slide, photo_key, photo_left, photo_top, photo_w, photo_h, focus=focus)
    else:
        placeholder = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, photo_left, photo_top, photo_w, photo_h)
        placeholder.fill.solid()
        placeholder.fill.fore_color.rgb = theme.SOFT_GRAY
        placeholder.line.color.rgb = theme.WHITE
        placeholder.line.width = Pt(2.25)
        placeholder.shadow.inherit = False

    # Small locator map inset in the photo's bottom-right corner, a common
    # roadbook convention that keeps the full text panel free for facts.
    inset_w, inset_h, inset_margin = Inches(2.35), Inches(1.6), Inches(0.16)
    backing_pad = Inches(0.07)
    inset_left = photo_left + photo_w - inset_w - inset_margin
    inset_top = photo_top + photo_h - inset_h - inset_margin
    theme.add_rect(slide, inset_left - backing_pad, inset_top - backing_pad, inset_w + 2 * backing_pad, inset_h + 2 * backing_pad, theme.WHITE)
    if map_slug or loc.get("latitude"):
        add_map_image(slide, map_slug or loc["slug"], inset_left, inset_top, inset_w, inset_h)

    panel_left = photo_left + photo_w + Inches(0.35)
    panel_width = theme.SLIDE_W - theme.MARGIN - panel_left
    panel_top = theme.CONTENT_TOP + Inches(0.02)
    panel_height = Inches(4.9)

    theme.add_rounded_rect(slide, panel_left, panel_top, panel_width, panel_height, theme.OFF_WHITE, radius=0.035)
    pad = Inches(0.22)
    inner_left = panel_left + pad
    inner_width_in = (panel_width - 2 * pad) / Inches(1)
    inner_width = Inches(inner_width_in)
    y = panel_top + Inches(0.15)

    def add_line(text_or_runs, size, color, italic=False, bold=False, gap=0.09, width_in=None):
        nonlocal y
        w_in = width_in or inner_width_in
        if isinstance(text_or_runs, str):
            plain = text_or_runs
        else:
            plain = "".join(t for _, t in text_or_runs)
        h_in = theme.estimate_block_height_in(plain, size, w_in) + gap
        box = theme.add_textbox(slide, inner_left, y, Inches(w_in), Inches(h_in))
        tf = box.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        if isinstance(text_or_runs, str):
            theme.set_paragraph(p, text_or_runs, size=size, color=color, italic=italic, bold=bold, space_after=0, line_spacing=1.15)
        else:
            for run_color_bold_italic, run_text in text_or_runs:
                r = p.add_run()
                r.text = run_text
                rc, rb, ri = run_color_bold_italic
                theme._set_font(r, size=size, color=rc, bold=rb, italic=ri)
            p.line_spacing = 1.15
        y += Inches(h_in)
        return box

    add_line(loc["description"], 14, theme.CHARCOAL, gap=0.1)
    add_line(
        [((theme.MOSS, True, False), "Why go:  "), ((theme.VOLCANIC, False, True), loc["why_visit"])],
        12.5,
        theme.CHARCOAL,
        gap=0.12,
    )

    rule = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, inner_left, y, inner_width, Pt(1))
    rule.fill.solid()
    rule.fill.fore_color.rgb = theme.SOFT_GRAY
    rule.line.fill.background()
    rule.shadow.inherit = False
    y += Inches(0.1)

    fact_pairs = [
        ("Typical visit", loc["visit_time"].replace("Typical visit: ", "")),
        ("Difficulty", loc["difficulty"]),
        ("Walking", loc["walking_distance"]),
        ("Parking", loc["parking"]),
        ("Restrooms", loc["restrooms"]),
        ("GPS", f"{loc['latitude']:.4f}, {loc['longitude']:.4f}"),
    ]
    fact_size = 11.5
    for label, value in fact_pairs:
        add_line(
            [((theme.SLATE_BLUE, True, False), f"{label}:  "), ((theme.CHARCOAL, False, False), value)],
            fact_size,
            theme.CHARCOAL,
            gap=0.07,
        )

    add_line(
        [((theme.SLATE_BLUE, True, False), "Photo tip:  "), ((theme.CHARCOAL, False, False), loc["photography"])],
        fact_size,
        theme.CHARCOAL,
        gap=0.05,
    )

    safety_text = loc.get("safety")
    if safety_text:
        is_strong = "SAFETY WARNING" in safety_text
        clean_text = safety_text.replace("SAFETY WARNING: ", "")
        full_text = f"Safety:  {clean_text}"
        bar_bottom = Inches(7.03)
        bar_width_in = (theme.SLIDE_W - 2 * theme.MARGIN) / Inches(1) - 0.3
        bar_h_in = theme.estimate_block_height_in(full_text, 11, bar_width_in, line_spacing=1.2) + 0.12
        bar_h = Inches(max(bar_h_in, 0.36))
        bar_top = bar_bottom - bar_h
        bar = theme.add_rect(slide, theme.MARGIN, bar_top, theme.SLIDE_W - 2 * theme.MARGIN, bar_h, theme.WARN_RED if is_strong else theme.VOLCANIC)
        stf = bar.text_frame
        stf.word_wrap = True
        stf.margin_left = Inches(0.15)
        stf.margin_right = Inches(0.15)
        stf.margin_top = Inches(0.03)
        stf.margin_bottom = Inches(0.03)
        stf.vertical_anchor = MSO_ANCHOR.MIDDLE
        sp = stf.paragraphs[0]
        theme.set_paragraph(sp, full_text, size=11, color=theme.WHITE, bold=is_strong, space_after=0, line_spacing=1.2)

    if extra_bullets:
        pass
    return slide


def flexible_day_slide(prs, title, subtitle, options, map_slug=None):
    """options: list of dicts with keys name, driving, hiking, weather, best_for."""
    slide = new_slide(prs)
    theme.add_title(slide, title, subtitle=subtitle)
    theme.add_status_pill(slide, theme.SLIDE_W - theme.MARGIN - Inches(1.9), theme.TITLE_TOP + Inches(0.02), "Flexible Day", optional=True)

    top = theme.CONTENT_TOP + Inches(0.08)
    table_w = Inches(9.1)
    rows = len(options) + 1
    cols = 4
    gtable = prs.slides[-1].shapes if False else None
    tbl_shape = slide.shapes.add_table(rows, cols, theme.MARGIN, top, table_w, Inches(4.55))
    table = tbl_shape.table
    table.columns[0].width = Inches(2.15)
    table.columns[1].width = Inches(2.35)
    table.columns[2].width = Inches(2.35)
    table.columns[3].width = table_w - Inches(2.15) - Inches(2.35) - Inches(2.35)

    headers = ["Choice", "Driving / Hiking", "Best For", "Weather Note"]
    for c, h in enumerate(headers):
        cell = table.cell(0, c)
        theme.set_paragraph(cell.text_frame.paragraphs[0], h, size=12.5, color=theme.WHITE, bold=True, space_after=0)
        cell.fill.solid()
        cell.fill.fore_color.rgb = theme.CHARCOAL

    for r, opt in enumerate(options, start=1):
        vals = [opt["name"], opt["driving"], opt["best_for"], opt["weather"]]
        for c, v in enumerate(vals):
            cell = table.cell(r, c)
            color = theme.MOSS if (c == 0 and opt.get("optional")) else theme.CHARCOAL
            theme.set_paragraph(cell.text_frame.paragraphs[0], v, size=11.5, color=color, bold=(c == 0), space_after=0)
            bg = theme.OFF_WHITE if r % 2 == 0 else theme.SOFT_GRAY
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
    _style_table(table)

    if map_slug:
        map_left = theme.MARGIN + table_w + Inches(0.3)
        map_width = theme.SLIDE_W - theme.MARGIN - map_left
        add_map_image(slide, map_slug, map_left, top, map_width, Inches(4.55))

    note_box = theme.add_textbox(slide, theme.MARGIN, top + Inches(4.72), theme.SLIDE_W - 2 * theme.MARGIN, Inches(0.55))
    npar = note_box.text_frame.paragraphs[0]
    theme.set_paragraph(
        npar,
        "Tom and Pam don't need to fill every hour \u2013 pick one option, or simply rest. All choices can flex around the weather that morning.",
        size=13,
        color=theme.SLATE_BLUE,
        italic=True,
        space_after=0,
    )
    return slide


def closing_slide(prs, title, lines, photo_slug=None):
    slide = new_slide(prs, bg=theme.CHARCOAL_DARK)
    if photo_slug:
        path = _cropped_photo_path(photo_slug, 13.333, 7.5, focus=(0.5, 0.5))
        slide.shapes.add_picture(path, 0, 0, width=theme.SLIDE_W, height=theme.SLIDE_H)
        overlay = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, theme.SLIDE_W, theme.SLIDE_H)
        overlay.fill.solid()
        overlay.fill.fore_color.rgb = theme.CHARCOAL_DARK
        overlay.line.fill.background()
        overlay.shadow.inherit = False
        from pptx.oxml.ns import qn as _qn
        solidFill = overlay.fill.fore_color._xFill
        srgb = solidFill.find(_qn("a:srgbClr"))
        alpha_el = srgb.makeelement(_qn("a:alpha"), {"val": "58000"})
        srgb.append(alpha_el)

    box = theme.add_textbox(slide, Inches(0.9), Inches(2.15), Inches(11.5), Inches(0.9))
    p = box.text_frame.paragraphs[0]
    theme.set_paragraph(p, title, size=34, color=theme.WHITE, bold=True, space_after=0)

    body = theme.add_textbox(slide, Inches(0.9), Inches(3.15), Inches(11.0), Inches(3.6))
    theme.add_bullets(body, lines, size=17, color=theme.SOFT_GRAY, space_after=10, bullet_char="")
    return slide


def credits_slide(prs, image_credits, map_note):
    slide = new_slide(prs)
    theme.add_title(slide, "Photo & Map Credits", subtitle="Full source list also provided in image_credits.txt")
    top = theme.CONTENT_TOP
    col_w = (theme.SLIDE_W - 2 * theme.MARGIN - Inches(0.4)) / 2
    half = (len(image_credits) + 1) // 2
    for col, chunk in enumerate([image_credits[:half], image_credits[half:]]):
        box = theme.add_textbox(slide, theme.MARGIN + col * (col_w + Inches(0.4)), top, col_w, Inches(5.2))
        tf = box.text_frame
        tf.word_wrap = True
        for i, c in enumerate(chunk):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            text = f"{c['location_name']} \u2014 {c['artist']}, Wikimedia Commons ({c['license']})"
            theme.set_paragraph(p, text, size=10.5, color=theme.CHARCOAL, space_after=5)
    note_box = theme.add_textbox(slide, theme.MARGIN, Inches(6.55), theme.SLIDE_W - 2 * theme.MARGIN, Inches(0.6))
    npar = note_box.text_frame.paragraphs[0]
    theme.set_paragraph(npar, map_note, size=11, color=theme.SLATE_BLUE, italic=True, space_after=0)
    return slide


def how_to_use_slide(prs, bullets):
    return bullet_slide(prs, "How to Use This Guide", bullets, size=17)
