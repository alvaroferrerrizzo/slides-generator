"""Reusable slide layout builders.

Each function creates one slide. Content comes from a dict (parsed from YAML).
Brand styling comes from a BrandConfig object.

Design principle: Professional, serious, enterprise-grade. No decorative emojis
or playful icons. Visual hierarchy through typography, color blocks, and whitespace.
"""

from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

from .helpers import (
    add_textbox, add_multiline_textbox, add_rounded_rect,
    set_slide_bg, add_logo_placeholder, add_slide_number, add_proof_point,
)


def _resolve_color(brand, color_spec):
    """Resolve a color from a role string or return as-is if already RGBColor."""
    if isinstance(color_spec, str):
        return brand.color(color_spec)
    return color_spec


def _resolve_font_size(size):
    """Convert int (points) to Pt, or return as-is if already Emu."""
    if isinstance(size, (int, float)):
        return Pt(size)
    return size


def _build_line_dicts(lines, brand, default_font=None, default_size=Pt(12),
                      default_color_role="text"):
    """Convert YAML line specs into dicts with resolved pptx values."""
    result = []
    for line in lines:
        if isinstance(line, str):
            line = {"text": line}
        d = {"text": line.get("text", "")}
        d["font_name"] = line.get("font_name", default_font or brand.font("body"))
        d["font_size"] = _resolve_font_size(line.get("font_size", default_size))
        d["bold"] = line.get("bold", False)
        d["color"] = _resolve_color(brand, line.get("color_role", default_color_role))
        d["space_after"] = line.get("space_after", 4)
        if "alignment" in line:
            d["alignment"] = line["alignment"]
        result.append(d)
    return result


def _maybe_proof(slide, content, brand, y=Inches(4.65)):
    """Add proof point if present in content."""
    pp = content.get("proof_point")
    if pp:
        add_proof_point(slide, pp["client"], pp["text"], brand, y=y)


def _add_red_accent_bar(slide, brand, x, y, height=Inches(0.04)):
    """Add a thin red horizontal accent bar."""
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, Inches(1.2), height)
    bar.fill.solid()
    bar.fill.fore_color.rgb = brand.color("primary")
    bar.line.fill.background()
    return bar


# ── Layout: Title ─────────────────────────────────────────────────────────────

def title_slide(prs, brand, content, slide_num, total):
    """Light background title slide — clean typography."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Red accent bar at top
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                  Inches(0), Inches(0), Inches(10), Inches(0.06))
    bar.fill.solid()
    bar.fill.fore_color.rgb = brand.color("primary")
    bar.line.fill.background()

    # Title
    add_textbox(slide, Inches(1), Inches(1.4), Inches(8), Inches(1),
                content.get("title", ""), font_size=Pt(42), bold=True,
                color=brand.color("text"), alignment=PP_ALIGN.CENTER)

    # Subtitle
    add_textbox(slide, Inches(1), Inches(2.4), Inches(8), Inches(0.8),
                content.get("subtitle", ""),
                font_name=brand.font("body_light"), font_size=Pt(20),
                color=brand.color("subtitle"), alignment=PP_ALIGN.CENTER)

    # Red accent line under subtitle
    _add_red_accent_bar(slide, brand, Inches(4.4), Inches(3.2))

    tagline = content.get("tagline", "")
    if tagline:
        add_textbox(slide, Inches(1), Inches(3.5), Inches(8), Inches(0.5),
                    tagline, font_name=brand.font("body_light"), font_size=Pt(13),
                    color=brand.color("subtitle"), alignment=PP_ALIGN.CENTER)

    bottom = content.get("bottom_bar", "")
    if bottom:
        add_textbox(slide, Inches(1), Inches(4.8), Inches(8), Inches(0.4),
                    bottom, font_name=brand.font("body"), font_size=Pt(10),
                    bold=True, color=brand.color("subtitle"),
                    alignment=PP_ALIGN.CENTER)


# ── Layout: Section Divider ──────────────────────────────────────────────────

def section_divider(prs, brand, content, slide_num, total):
    """Light background section break."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    add_textbox(slide, Inches(1), Inches(1.6), Inches(8), Inches(1.2),
                content.get("title", ""), font_size=Pt(36), bold=True,
                color=brand.color("text"), alignment=PP_ALIGN.LEFT)

    add_textbox(slide, Inches(1), Inches(2.8), Inches(8), Inches(0.8),
                content.get("subtitle", ""),
                font_name=brand.font("body_light"), font_size=Pt(18),
                color=brand.color("subtitle"), alignment=PP_ALIGN.LEFT)

    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                   Inches(1), Inches(2.6), Inches(1.5), Pt(3))
    line.fill.solid()
    line.fill.fore_color.rgb = brand.color("primary")
    line.line.fill.background()

    add_slide_number(slide, slide_num, total, color=brand.color("subtitle"))


# ── Layout: Three Column ─────────────────────────────────────────────────────

def three_column(prs, brand, content, slide_num, total):
    """Title + subtitle + three columns with colored top bar + optional proof."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_logo_placeholder(slide, brand)

    add_textbox(slide, Inches(0.6), Inches(0.3), Inches(8), Inches(0.6),
                content.get("title", ""), font_size=Pt(28), bold=True,
                color=brand.color("text"))

    hw = content.get("handwriting_subtitle", "")
    if hw:
        add_textbox(slide, Inches(0.6), Inches(0.85), Inches(6), Inches(0.4),
                    hw, font_name=brand.font("body_light"),
                    font_size=Pt(14), color=brand.color("primary"))

    columns = content.get("columns", [])
    for i, col in enumerate(columns):
        x = Inches(0.6 + i * 3.1)
        col_color = _resolve_color(brand, col.get("color_role", "text"))

        # Colored top accent bar per column
        accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                         x, Inches(1.5), Inches(2.8), Inches(0.05))
        accent.fill.solid()
        accent.fill.fore_color.rgb = col_color
        accent.line.fill.background()

        # Column number
        add_textbox(slide, x, Inches(1.65), Inches(2.8), Inches(0.4),
                    f"0{i+1}", font_size=Pt(11), bold=True,
                    color=brand.color("subtitle"), alignment=PP_ALIGN.LEFT)

        # Column title
        add_textbox(slide, x, Inches(2.0), Inches(2.8), Inches(0.5),
                    col.get("title", ""), font_size=Pt(16), bold=True,
                    color=col_color, alignment=PP_ALIGN.LEFT)

        # Body text
        add_textbox(slide, x, Inches(2.55), Inches(2.8), Inches(1.8),
                    col.get("body", ""), font_size=Pt(12),
                    color=brand.color("text"), alignment=PP_ALIGN.LEFT)

    _maybe_proof(slide, content, brand)
    add_slide_number(slide, slide_num, total)


# ── Layout: Content with Metrics ─────────────────────────────────────────────

def content_with_metrics(prs, brand, content, slide_num, total):
    """Left body text + right metric cards (no icons) + optional proof."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_logo_placeholder(slide, brand)

    add_textbox(slide, Inches(0.6), Inches(0.3), Inches(8), Inches(0.6),
                content.get("title", ""), font_size=Pt(28), bold=True,
                color=brand.color("text"))

    hw = content.get("handwriting_subtitle", "")
    if hw:
        add_textbox(slide, Inches(0.6), Inches(0.85), Inches(6), Inches(0.4),
                    hw, font_name=brand.font("body_light"),
                    font_size=Pt(14), color=brand.color("primary"))

    # Left body lines
    body_lines = content.get("body_lines", [])
    lines = _build_line_dicts(body_lines, brand)
    if lines:
        add_multiline_textbox(slide, Inches(0.6), Inches(1.6), Inches(4.5), Inches(2.8),
                              lines, default_font=brand.font("body"))

    # Right metric cards — clean design with red left accent
    metrics = content.get("metrics", [])
    for i, m in enumerate(metrics):
        y = Inches(1.7 + i * 1.0)

        # Card background
        add_rounded_rect(slide, Inches(5.8), y, Inches(3.6), Inches(0.8),
                         brand.color("secondary"), "")

        # Red left accent pip
        pip = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                      Inches(5.8), y, Inches(0.06), Inches(0.8))
        pip.fill.solid()
        pip.fill.fore_color.rgb = brand.color("primary")
        pip.line.fill.background()

        # Label
        add_textbox(slide, Inches(6.1), y + Inches(0.1), Inches(3.0), Inches(0.3),
                    m.get("label", ""), font_size=Pt(12),
                    color=brand.color("white"), bold=True)
        # Value
        add_textbox(slide, Inches(6.1), y + Inches(0.4), Inches(3.0), Inches(0.3),
                    m.get("value", ""), font_size=Pt(11),
                    color=brand.color("subtitle"), bold=False)

    _maybe_proof(slide, content, brand)
    add_slide_number(slide, slide_num, total)


# ── Layout: Two Column Compare ───────────────────────────────────────────────

def two_column_compare(prs, brand, content, slide_num, total):
    """Side-by-side comparison (faded left vs highlighted right) + optional proof."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_logo_placeholder(slide, brand)

    add_textbox(slide, Inches(0.6), Inches(0.3), Inches(8), Inches(0.6),
                content.get("title", ""), font_size=Pt(28), bold=True,
                color=brand.color("text"))

    hw = content.get("handwriting_subtitle", "")
    if hw:
        add_textbox(slide, Inches(0.6), Inches(0.85), Inches(6), Inches(0.4),
                    hw, font_name=brand.font("body_light"),
                    font_size=Pt(14), color=brand.color("primary"))

    # Left column (faded)
    left = content.get("left", {})
    add_rounded_rect(slide, Inches(0.6), Inches(1.6), Inches(4.2), Inches(2.7),
                     brand.color("accent_bg"), "")
    add_textbox(slide, Inches(0.9), Inches(1.8), Inches(3.6), Inches(0.4),
                left.get("title", ""), font_size=Pt(16), bold=True,
                color=brand.color("subtitle"))
    left_items = left.get("items", [])
    left_lines = []
    for item in left_items:
        if isinstance(item, str):
            left_lines.append({"text": item, "font_size": Pt(12),
                              "color": brand.color("subtitle"), "space_after": 8})
        else:
            left_lines.append({"text": item.get("text", ""), "font_size": Pt(12),
                              "color": brand.color("subtitle"), "space_after": 8})
    if left_lines:
        add_multiline_textbox(slide, Inches(0.9), Inches(2.3), Inches(3.6), Inches(1.8),
                              left_lines)

    # Right column (highlighted)
    right = content.get("right", {})
    add_rounded_rect(slide, Inches(5.2), Inches(1.6), Inches(4.2), Inches(2.7),
                     brand.color("secondary"), "")
    add_textbox(slide, Inches(5.5), Inches(1.8), Inches(3.6), Inches(0.4),
                right.get("title", ""), font_size=Pt(16), bold=True,
                color=brand.color("white"))
    right_items = right.get("items", [])
    right_lines = []
    for item in right_items:
        if isinstance(item, str):
            right_lines.append({"text": item, "font_size": Pt(12),
                               "color": brand.color("white"), "space_after": 8})
        else:
            color = brand.color(item.get("color_role", "white"))
            right_lines.append({"text": item.get("text", ""), "font_size": Pt(12),
                               "color": color, "bold": item.get("bold", False),
                               "space_after": 8})
    if right_lines:
        add_multiline_textbox(slide, Inches(5.5), Inches(2.3), Inches(3.6), Inches(1.8),
                              right_lines)

    _maybe_proof(slide, content, brand, y=Inches(4.55))
    add_slide_number(slide, slide_num, total)


# ── Layout: Stat Cards ────────────────────────────────────────────────────────

def stat_cards(prs, brand, content, slide_num, total):
    """Title + row of stat cards (typography-driven, no icons) + optional proof."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_logo_placeholder(slide, brand)

    add_textbox(slide, Inches(0.6), Inches(0.3), Inches(8), Inches(0.6),
                content.get("title", ""), font_size=Pt(28), bold=True,
                color=brand.color("text"))

    hw = content.get("handwriting_subtitle", "")
    if hw:
        add_textbox(slide, Inches(0.6), Inches(0.85), Inches(6), Inches(0.4),
                    hw, font_name=brand.font("body_light"),
                    font_size=Pt(14), color=brand.color("primary"))

    stats = content.get("stats", [])
    n = len(stats) or 1
    card_width = min(2.8, (9.0 - 0.2 * (n - 1)) / n)
    spacing = card_width + 0.15

    for i, stat in enumerate(stats):
        x = Inches(0.6 + i * spacing)

        # Card background
        add_rounded_rect(slide, x, Inches(1.6), Inches(card_width), Inches(2.6),
                         brand.color("secondary"))

        # Red top accent bar on card
        accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                         x, Inches(1.6), Inches(card_width), Inches(0.05))
        accent.fill.solid()
        accent.fill.fore_color.rgb = brand.color("primary")
        accent.line.fill.background()

        # Headline — large, bold, white
        add_textbox(slide, x + Inches(0.25), Inches(1.9), Inches(card_width - 0.5), Inches(0.7),
                    stat.get("headline", ""), font_size=Pt(18), bold=True,
                    color=brand.color("white"), alignment=PP_ALIGN.LEFT)

        # Description
        add_textbox(slide, x + Inches(0.25), Inches(2.65), Inches(card_width - 0.5), Inches(1.3),
                    stat.get("description", ""), font_size=Pt(11),
                    color=brand.color("subtitle"), alignment=PP_ALIGN.LEFT)

    _maybe_proof(slide, content, brand, y=Inches(4.55))
    add_slide_number(slide, slide_num, total)


# ── Layout: Framework Columns ─────────────────────────────────────────────────

def framework_columns(prs, brand, content, slide_num, total):
    """Framework with letter/step → phase mapping. Clean typographic design."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_logo_placeholder(slide, brand)

    add_textbox(slide, Inches(0.6), Inches(0.3), Inches(8), Inches(0.6),
                content.get("title", ""), font_size=Pt(28), bold=True,
                color=brand.color("text"))

    hw = content.get("handwriting_subtitle", "")
    if hw:
        add_textbox(slide, Inches(0.6), Inches(0.85), Inches(6), Inches(0.4),
                    hw, font_name=brand.font("body_light"),
                    font_size=Pt(14), color=brand.color("primary"))

    steps = content.get("steps", [])
    col_width = 2.1
    spacing = 2.4

    for i, step in enumerate(steps):
        x = Inches(0.4 + i * spacing)

        # Large letter
        add_textbox(slide, x, Inches(1.45), Inches(col_width), Inches(0.7),
                    step.get("letter", ""), font_size=Pt(44), bold=True,
                    color=brand.color("primary"), alignment=PP_ALIGN.CENTER)

        # Title under letter
        add_textbox(slide, x, Inches(2.1), Inches(col_width), Inches(0.6),
                    step.get("title", ""), font_size=Pt(12), bold=True,
                    color=brand.color("text"), alignment=PP_ALIGN.CENTER)

        # Red underline
        line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                       x + Inches(0.4), Inches(2.75),
                                       Inches(1.3), Pt(2))
        line.fill.solid()
        line.fill.fore_color.rgb = brand.color("primary")
        line.line.fill.background()

        # Phase badge
        phase_label = step.get("phase_label", "")
        if phase_label:
            add_rounded_rect(slide, x + Inches(0.45), Inches(2.9),
                             Inches(1.2), Inches(0.3),
                             brand.color("primary"), phase_label,
                             font_size=Pt(9), bold=True,
                             font_color=brand.color("white"))

        # Phase title
        add_textbox(slide, x, Inches(3.3), Inches(col_width), Inches(0.6),
                    step.get("phase_title", ""), font_size=Pt(11), bold=True,
                    color=brand.color("text"), alignment=PP_ALIGN.CENTER)

        # Description
        add_textbox(slide, x, Inches(3.95), Inches(col_width), Inches(1.5),
                    step.get("description", ""), font_size=Pt(10),
                    color=brand.color("subtitle"), alignment=PP_ALIGN.CENTER)

        # Arrow between columns
        if i < len(steps) - 1:
            add_textbox(slide, x + Inches(spacing), Inches(1.6),
                        Inches(0.3), Inches(0.5),
                        "→", font_size=Pt(22), color=brand.color("subtitle"),
                        alignment=PP_ALIGN.CENTER)

    add_slide_number(slide, slide_num, total)


# ── Layout: Phase Slide ──────────────────────────────────────────────────────

def phase_slide(prs, brand, content, slide_num, total):
    """Phase slide with numbered items, framework badge, and proof point."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_logo_placeholder(slide, brand)

    phase_num = content.get("phase_num", 1)

    # Phase badge
    add_rounded_rect(slide, Inches(0.6), Inches(0.3), Inches(1.2), Inches(0.45),
                     brand.color("primary"), f"Phase {phase_num}",
                     font_size=Pt(11), bold=True, font_color=brand.color("white"))

    # Framework letter badge
    data_letter = content.get("data_letter", "")
    data_label = content.get("data_label", "")
    if data_letter:
        add_rounded_rect(slide, Inches(7.8), Inches(0.55), Inches(0.35), Inches(0.35),
                         brand.color("primary"), data_letter,
                         font_size=Pt(14), bold=True, font_color=brand.color("white"))
        add_textbox(slide, Inches(8.2), Inches(0.55), Inches(1.6), Inches(0.35),
                    data_label, font_size=Pt(8), bold=False,
                    color=brand.color("subtitle"), alignment=PP_ALIGN.LEFT)

    add_textbox(slide, Inches(2.0), Inches(0.3), Inches(5.5), Inches(0.5),
                content.get("title", ""), font_size=Pt(24), bold=True,
                color=brand.color("text"))

    hw = content.get("handwriting_subtitle", "")
    if hw:
        add_textbox(slide, Inches(2.0), Inches(0.8), Inches(7), Inches(0.4),
                    hw, font_name=brand.font("body_light"),
                    font_size=Pt(13), color=brand.color("primary"))

    # Items
    items = content.get("items", [])
    has_proof = bool(content.get("proof_point"))
    item_spacing = 0.85 if has_proof else 0.95

    for i, item in enumerate(items):
        y = Inches(1.45 + i * item_spacing)

        add_rounded_rect(slide, Inches(0.6), y, Inches(0.45), Inches(0.45),
                         brand.color("primary") if i == 0 else brand.color("secondary"),
                         str(i + 1), font_size=Pt(14), bold=True,
                         font_color=brand.color("white"))

        add_textbox(slide, Inches(1.3), y, Inches(8.0), Inches(0.4),
                    item.get("title", ""), font_size=Pt(14), bold=True,
                    color=brand.color("text"))

        add_textbox(slide, Inches(1.3), y + Inches(0.35), Inches(8.0), Inches(0.45),
                    item.get("description", ""), font_size=Pt(11),
                    color=brand.color("subtitle"))

    _maybe_proof(slide, content, brand)
    add_slide_number(slide, slide_num, total)


# ── Layout: Card Grid ─────────────────────────────────────────────────────────

def card_grid(prs, brand, content, slide_num, total):
    """2x2 (or Nx2) card grid — clean numbered cards, no icons."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_logo_placeholder(slide, brand)

    add_textbox(slide, Inches(0.6), Inches(0.3), Inches(8), Inches(0.6),
                content.get("title", ""), font_size=Pt(28), bold=True,
                color=brand.color("text"))

    hw = content.get("handwriting_subtitle", "")
    if hw:
        add_textbox(slide, Inches(0.6), Inches(0.85), Inches(6), Inches(0.4),
                    hw, font_name=brand.font("body_light"),
                    font_size=Pt(14), color=brand.color("primary"))

    cards = content.get("cards", [])
    cols = content.get("columns", 2)

    for i, card in enumerate(cards):
        row = i // cols
        col = i % cols
        x = Inches(0.6 + col * 4.7)
        y = Inches(1.5 + row * 1.5)

        # Card background
        add_rounded_rect(slide, x, y, Inches(4.3), Inches(1.3),
                         brand.color("secondary"))

        # Red accent pip on left edge
        pip = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                      x, y, Inches(0.06), Inches(1.3))
        pip.fill.solid()
        pip.fill.fore_color.rgb = brand.color("primary")
        pip.line.fill.background()

        # Card number
        add_textbox(slide, x + Inches(0.2), y + Inches(0.1), Inches(0.5), Inches(0.5),
                    f"0{i+1}", font_size=Pt(20), bold=True,
                    color=brand.color("primary"))

        # Title
        add_textbox(slide, x + Inches(0.7), y + Inches(0.1), Inches(3.3), Inches(0.6),
                    card.get("title", ""), font_size=Pt(13), bold=True,
                    color=brand.color("white"))

        # Description
        add_textbox(slide, x + Inches(0.7), y + Inches(0.7), Inches(3.3), Inches(0.55),
                    card.get("description", ""), font_size=Pt(10),
                    color=brand.color("subtitle"))

    _maybe_proof(slide, content, brand)
    add_slide_number(slide, slide_num, total)


# ── Layout: Closing ──────────────────────────────────────────────────────────

def closing_slide(prs, brand, content, slide_num, total):
    """Light CTA closing slide — typographic."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Red accent bar at top
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                  Inches(0), Inches(0), Inches(10), Inches(0.06))
    bar.fill.solid()
    bar.fill.fore_color.rgb = brand.color("primary")
    bar.line.fill.background()

    add_textbox(slide, Inches(1), Inches(1.6), Inches(8), Inches(0.8),
                content.get("title", ""), font_size=Pt(36), bold=True,
                color=brand.color("text"), alignment=PP_ALIGN.CENTER)

    add_textbox(slide, Inches(1), Inches(2.5), Inches(8), Inches(0.6),
                content.get("subtitle", ""),
                font_name=brand.font("body_light"), font_size=Pt(18),
                color=brand.color("subtitle"), alignment=PP_ALIGN.CENTER)

    # Red accent line
    _add_red_accent_bar(slide, brand, Inches(4.4), Inches(3.2))

    # Contact lines
    contact = content.get("contact_lines", [])
    if contact:
        lines = _build_line_dicts(contact, brand, default_color_role="text")
        for l in lines:
            l["alignment"] = PP_ALIGN.CENTER
        add_multiline_textbox(slide, Inches(2.5), Inches(3.6), Inches(5), Inches(1.2),
                              lines)

    add_slide_number(slide, slide_num, total, color=brand.color("subtitle"))


# ── Layout: Diagram Slide ────────────────────────────────────────────────────

def diagram_slide(prs, brand, content, slide_num, total):
    """Slide with an embedded diagram image — title + optional subtitle + image."""
    import os
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_logo_placeholder(slide, brand)

    add_textbox(slide, Inches(0.6), Inches(0.3), Inches(8), Inches(0.6),
                content.get("title", ""), font_size=Pt(24), bold=True,
                color=brand.color("text"))

    hw = content.get("subtitle", "")
    has_subtitle = bool(hw)
    if has_subtitle:
        add_textbox(slide, Inches(0.6), Inches(0.8), Inches(7), Inches(0.4),
                    hw, font_name=brand.font("body_light"),
                    font_size=Pt(13), color=brand.color("subtitle"))

    # Image placement — fill available space
    img_top = Inches(1.3) if has_subtitle else Inches(1.1)
    img_bottom = Inches(4.6) if content.get("proof_point") else Inches(5.1)
    img_height = img_bottom - img_top
    img_width = Inches(8.8)

    diagram_path = content.get("diagram_path", "")
    if diagram_path and os.path.exists(diagram_path):
        # Add image centered, maintaining aspect ratio
        from PIL import Image as PILImage
        with PILImage.open(diagram_path) as img:
            orig_w, orig_h = img.size

        aspect = orig_w / orig_h
        available_aspect = img_width / img_height

        if aspect > available_aspect:
            # Image is wider — constrain by width
            final_w = img_width
            final_h = int(img_width / aspect)
        else:
            # Image is taller — constrain by height
            final_h = img_height
            final_w = int(img_height * aspect)

        # Center horizontally
        img_left = Inches(0.6) + (img_width - final_w) // 2

        slide.shapes.add_picture(diagram_path, img_left, img_top, final_w, final_h)
    else:
        # Placeholder if image not found
        add_textbox(slide, Inches(0.6), img_top, img_width, img_height,
                    f"[Diagram: {diagram_path}]",
                    font_size=Pt(14), color=brand.color("subtitle"),
                    alignment=PP_ALIGN.CENTER)

    _maybe_proof(slide, content, brand)
    add_slide_number(slide, slide_num, total)


# ── Layout: Timeline ─────────────────────────────────────────────────────────

def timeline_slide(prs, brand, content, slide_num, total):
    """Weekly timeline/roadmap with activities mapped to weeks."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_logo_placeholder(slide, brand)

    add_textbox(slide, Inches(0.6), Inches(0.3), Inches(8), Inches(0.6),
                content.get("title", ""), font_size=Pt(28), bold=True,
                color=brand.color("text"))

    hw = content.get("handwriting_subtitle", "")
    if hw:
        add_textbox(slide, Inches(0.6), Inches(0.85), Inches(6), Inches(0.4),
                    hw, font_name=brand.font("body_light"),
                    font_size=Pt(14), color=brand.color("primary"))

    weeks = content.get("weeks", [])
    n = len(weeks) or 1

    # Calculate column widths — fit all weeks with spacing
    total_width = 8.8
    gap = 0.1
    col_width = (total_width - gap * (n - 1)) / n
    header_y = Inches(1.4)
    bar_y = Inches(1.8)
    content_y = Inches(2.0)

    for i, week in enumerate(weeks):
        x = Inches(0.6 + i * (col_width + gap))

        # Week header badge
        add_rounded_rect(slide, x, header_y, Inches(col_width), Inches(0.35),
                         brand.color("primary") if week.get("highlight") else brand.color("secondary"),
                         week.get("label", f"Week {i+1}"),
                         font_size=Pt(9), bold=True, font_color=brand.color("white"))

        # Activities as stacked text
        activities = week.get("activities", [])
        activity_lines = []
        for act in activities:
            if isinstance(act, str):
                activity_lines.append({
                    "text": act, "font_size": Pt(9),
                    "color": brand.color("text"), "space_after": 6,
                    "font_name": brand.font("body"),
                })
            else:
                activity_lines.append({
                    "text": act.get("text", ""), "font_size": Pt(9),
                    "color": brand.color("primary") if act.get("bold") else brand.color("text"),
                    "bold": act.get("bold", False), "space_after": 6,
                    "font_name": brand.font("body"),
                })

        if activity_lines:
            add_multiline_textbox(slide, x + Inches(0.05), content_y,
                                  Inches(col_width - 0.1), Inches(2.2),
                                  activity_lines)

    # Optional milestone marker at the end
    milestone = content.get("milestone", "")
    if milestone:
        # Final deliverable callout — right-aligned at end of timeline
        last_x = Inches(0.6 + (n - 1) * (col_width + gap))
        add_rounded_rect(slide, last_x, Inches(4.0), Inches(col_width), Inches(0.4),
                         brand.color("primary"), milestone,
                         font_size=Pt(10), bold=True, font_color=brand.color("white"))

    _maybe_proof(slide, content, brand)
    add_slide_number(slide, slide_num, total)


# ── Layout Registry ──────────────────────────────────────────────────────────

LAYOUT_REGISTRY = {
    "title": title_slide,
    "section_divider": section_divider,
    "three_column": three_column,
    "content_with_metrics": content_with_metrics,
    "two_column_compare": two_column_compare,
    "stat_cards": stat_cards,
    "framework_columns": framework_columns,
    "phase_with_data": phase_slide,
    "card_grid": card_grid,
    "diagram_slide": diagram_slide,
    "timeline": timeline_slide,
    "closing": closing_slide,
}
