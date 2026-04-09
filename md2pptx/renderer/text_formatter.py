"""Rich text formatting for PPTX text frames."""

import re
from pptx.util import Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from md2pptx.renderer.color_manager import ColorManager
from md2pptx.config import FONT_BODY, FONT_BULLET, FONT_CAPTION


def set_text_frame_properties(tf, word_wrap=True, auto_size=False, margin_left=None, margin_top=None):
    """Configure text frame properties."""
    tf.word_wrap = word_wrap
    if margin_left is not None:
        tf.margin_left = margin_left
    if margin_top is not None:
        tf.margin_top = margin_top
    tf.margin_bottom = Emu(45720)  # 0.05"
    if not auto_size:
        from pptx.enum.text import MSO_AUTO_SIZE
        tf.auto_size = MSO_AUTO_SIZE.NONE


def add_rich_text(tf, text: str, font_size=None, bold=False, italic=False, color=None, alignment=None):
    """Add text with markdown bold/italic parsing to a text frame."""
    if font_size is None:
        font_size = FONT_BODY

    p = tf.paragraphs[0] if tf.paragraphs and not tf.paragraphs[0].text else tf.add_paragraph()
    if alignment:
        p.alignment = alignment

    # Parse bold segments
    segments = re.split(r'(\*\*.*?\*\*)', text)
    for seg in segments:
        if seg.startswith('**') and seg.endswith('**'):
            run = p.add_run()
            run.text = seg[2:-2]
            run.font.size = font_size
            run.font.bold = True
            if color:
                run.font.color.rgb = color
        elif seg:
            # Parse italic within non-bold
            italic_parts = re.split(r'(\*[^*]+\*)', seg)
            for part in italic_parts:
                if part.startswith('*') and part.endswith('*') and not part.startswith('**'):
                    run = p.add_run()
                    run.text = part[1:-1]
                    run.font.size = font_size
                    run.font.italic = True
                    if color:
                        run.font.color.rgb = color
                elif part:
                    run = p.add_run()
                    run.text = part
                    run.font.size = font_size
                    run.font.bold = bold
                    run.font.italic = italic
                    if color:
                        run.font.color.rgb = color

    return p


def add_title_text(tf, text: str, font_size=Pt(28), color=None):
    """Add title-styled text."""
    p = tf.paragraphs[0] if tf.paragraphs else tf.add_paragraph()
    p.alignment = PP_ALIGN.LEFT
    run = p.add_run()
    run.text = text
    run.font.size = font_size
    run.font.bold = True
    if color:
        run.font.color.rgb = color
    else:
        run.font.color.rgb = ColorManager.dark()
    return p


def add_subtitle_text(tf, text: str, font_size=Pt(16), color=None):
    """Add subtitle-styled text."""
    p = tf.paragraphs[0] if not tf.paragraphs[0].text else tf.add_paragraph()
    p.alignment = PP_ALIGN.LEFT
    run = p.add_run()
    run.text = text
    run.font.size = font_size
    if color:
        run.font.color.rgb = color
    else:
        run.font.color.rgb = ColorManager.gray()
    return p


def add_bullets(tf, bullets: list[str], font_size=None, color=None, max_items: int = 8):
    """Add bullet points to a text frame."""
    if font_size is None:
        font_size = FONT_BULLET
    for i, bullet in enumerate(bullets[:max_items]):
        if i == 0 and not tf.paragraphs[0].text:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.level = 0
        p.space_after = Pt(4)
        p.space_before = Pt(2)

        # Strip markdown formatting
        clean = re.sub(r'\*\*(.+?)\*\*', r'\1', bullet)
        clean = re.sub(r'\*(.+?)\*', r'\1', clean)
        clean = re.sub(r'\[([^\]]+)\]\([^)]+\)', r'\1', clean)
        clean = re.sub(r'\[\d+\]', '', clean)

        run = p.add_run()
        run.text = clean.strip()
        run.font.size = font_size
        if color:
            run.font.color.rgb = color
        else:
            run.font.color.rgb = ColorManager.dark()


def add_stat_text(tf, number: str, label: str, number_color=None):
    """Add a big number + label stat display."""
    p = tf.paragraphs[0] if tf.paragraphs else tf.add_paragraph()
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = number
    run.font.size = Pt(36)
    run.font.bold = True
    if number_color:
        run.font.color.rgb = number_color

    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    p2.space_before = Pt(4)
    run2 = p2.add_run()
    run2.text = label
    run2.font.size = Pt(11)
    run2.font.color.rgb = ColorManager.gray()
