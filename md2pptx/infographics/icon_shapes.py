"""Simple icon shapes and badges for infographics."""

from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from md2pptx.renderer.color_manager import ColorManager


def add_circle_icon(slide, left, top, size, text, color_mgr, accent_idx=0):
    """Add a circle with centered text (for icons/badges)."""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, left, top, size, size
    )
    color_mgr.apply_accent_fill(shape, accent_idx)
    shape.line.fill.background()

    tf = shape.text_frame
    tf.word_wrap = False
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = text
    run.font.size = Pt(12)
    run.font.bold = True
    run.font.color.rgb = ColorManager.white()
    return shape


def add_diamond_icon(slide, left, top, size, text, color_mgr, accent_idx=0):
    """Add a diamond shape with text."""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.DIAMOND, left, top, size, size
    )
    color_mgr.apply_accent_fill(shape, accent_idx)
    shape.line.fill.background()

    tf = shape.text_frame
    tf.word_wrap = False
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = text
    run.font.size = Pt(10)
    run.font.bold = True
    run.font.color.rgb = ColorManager.white()
    return shape
