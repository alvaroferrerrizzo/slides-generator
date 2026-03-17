"""Low-level python-pptx shape primitives."""

from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE


def add_textbox(slide, left, top, width, height, text, font_name="Open Sans",
                font_size=Pt(14), bold=False, color=None, alignment=PP_ALIGN.LEFT,
                word_wrap=True):
    """Add a textbox with styled text."""
    if color is None:
        color = RGBColor(0x24, 0x24, 0x26)
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = word_wrap
    p = tf.paragraphs[0]
    p.text = text
    p.font.name = font_name
    p.font.size = font_size
    p.font.bold = bold
    p.font.color.rgb = color
    p.alignment = alignment
    return txBox


def add_multiline_textbox(slide, left, top, width, height, lines,
                          default_font="Open Sans", default_size=Pt(14),
                          default_color=None, alignment=PP_ALIGN.LEFT,
                          line_spacing=1.4):
    """Add a textbox with multiple styled paragraphs."""
    if default_color is None:
        default_color = RGBColor(0x24, 0x24, 0x26)
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True

    for i, line in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = line.get("text", "")
        p.font.name = line.get("font_name", default_font)
        p.font.size = line.get("font_size", default_size)
        p.font.bold = line.get("bold", False)
        p.font.color.rgb = line.get("color", default_color)
        p.alignment = line.get("alignment", alignment)
        p.space_after = Pt(line.get("space_after", 4))
        if line_spacing:
            p.line_spacing = line_spacing
    return txBox


def add_rounded_rect(slide, left, top, width, height, fill_color, text="",
                     font_name="Open Sans", font_size=Pt(12), font_color=None,
                     bold=False, alignment=PP_ALIGN.CENTER):
    """Add a rounded rectangle shape with optional text."""
    if font_color is None:
        font_color = RGBColor(0xFF, 0xFF, 0xFF)
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.fill.background()
    if text:
        tf = shape.text_frame
        tf.word_wrap = True
        tf.paragraphs[0].alignment = alignment
        p = tf.paragraphs[0]
        p.text = text
        p.font.name = font_name
        p.font.size = font_size
        p.font.color.rgb = font_color
        p.font.bold = bold
    shape.text_frame.margin_left = Inches(0.15)
    shape.text_frame.margin_right = Inches(0.15)
    shape.text_frame.margin_top = Inches(0.1)
    shape.text_frame.margin_bottom = Inches(0.1)
    shape.text_frame.word_wrap = True
    return shape


def set_slide_bg(slide, color):
    """Set solid background color for a slide."""
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_logo_placeholder(slide, brand):
    """Add a small company name placeholder where logo would go (top-right)."""
    add_textbox(slide, Inches(7.8), Inches(0.2), Inches(2), Inches(0.4),
                brand.company.upper(), font_name=brand.font("body"),
                font_size=Pt(9), bold=True, color=brand.color("subtitle"),
                alignment=PP_ALIGN.RIGHT)


def add_slide_number(slide, num, total, color=None):
    """Add slide number bottom-right."""
    if color is None:
        color = RGBColor(0x66, 0x66, 0x66)
    add_textbox(slide, Inches(9.0), Inches(5.15), Inches(0.8), Inches(0.3),
                f"{num}/{total}", font_name="Open Sans", font_size=Pt(8),
                color=color, alignment=PP_ALIGN.RIGHT)


def add_proof_point(slide, client, text, brand, y=Inches(4.65)):
    """Add a proof point callout bar at the bottom of a slide."""
    # Background bar
    bar = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                  Inches(0.6), y, Inches(8.8), Inches(0.55))
    bar.fill.solid()
    bar.fill.fore_color.rgb = brand.color("proof_bg")
    bar.line.fill.background()

    # Red accent pip
    pip = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                  Inches(0.6), y, Inches(0.06), Inches(0.55))
    pip.fill.solid()
    pip.fill.fore_color.rgb = brand.color("primary")
    pip.line.fill.background()

    # Client name
    add_textbox(slide, Inches(0.9), y + Inches(0.05), Inches(2.0), Inches(0.2),
                client, font_name=brand.font("body"), font_size=Pt(9),
                bold=True, color=brand.color("accent"))
    # Proof text
    add_textbox(slide, Inches(0.9), y + Inches(0.25), Inches(8.2), Inches(0.25),
                text, font_name=brand.font("body"), font_size=Pt(9),
                bold=False, color=brand.color("white"))
