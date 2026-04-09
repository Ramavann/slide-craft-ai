"""Reusable shape creation helpers for PPTX slides."""

from pptx.util import Inches, Pt, Emu
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from md2pptx.models import Placement
from md2pptx.renderer.color_manager import ColorManager
from md2pptx.renderer.text_formatter import (
    set_text_frame_properties, add_rich_text, add_title_text,
    add_subtitle_text, add_bullets, add_stat_text,
)


class ShapeFactory:
    """Factory for creating common shape types on slides."""

    def __init__(self, color_mgr: ColorManager = None):
        self.color_mgr = color_mgr or ColorManager()

    def add_text_box(self, slide, p: Placement, text: str = "",
                     font_size=Pt(12), bold=False, color=None,
                     alignment=PP_ALIGN.LEFT, word_wrap=True) -> object:
        """Add a simple text box."""
        txBox = slide.shapes.add_textbox(p.left, p.top, p.width, p.height)
        tf = txBox.text_frame
        set_text_frame_properties(tf, word_wrap=word_wrap)
        if text:
            add_rich_text(tf, text, font_size=font_size, bold=bold,
                         color=color, alignment=alignment)
        return txBox

    def add_title_box(self, slide, p: Placement, title: str, subtitle: str = "") -> object:
        """Add a title + optional subtitle text box."""
        txBox = slide.shapes.add_textbox(p.left, p.top, p.width, p.height)
        tf = txBox.text_frame
        set_text_frame_properties(tf, margin_left=Emu(0))
        add_title_text(tf, title)
        if subtitle:
            add_subtitle_text(tf, subtitle)
        return txBox

    def add_bullet_box(self, slide, p: Placement, bullets: list[str],
                       title: str = "", font_size=None) -> object:
        """Add a text box with bullet points."""
        txBox = slide.shapes.add_textbox(p.left, p.top, p.width, p.height)
        tf = txBox.text_frame
        set_text_frame_properties(tf)
        if title:
            add_rich_text(tf, title, font_size=Pt(14), bold=True,
                         color=ColorManager.dark())
            # Add spacing after title
            p_spacer = tf.add_paragraph()
            p_spacer.space_before = Pt(6)
        add_bullets(tf, bullets, font_size=font_size)
        return txBox

    def add_rounded_rect(self, slide, p: Placement, text: str = "",
                         fill_color_idx: int = 0, text_color: RGBColor = None,
                         font_size=Pt(11), bold=False) -> object:
        """Add a rounded rectangle card."""
        shape = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            p.left, p.top, p.width, p.height
        )
        # Style
        shape.shadow.inherit = False
        self.color_mgr.apply_light_fill(shape, fill_color_idx)
        shape.line.fill.background()

        # Text
        tf = shape.text_frame
        tf.word_wrap = True
        tf.margin_left = Emu(91440)  # 0.1"
        tf.margin_top = Emu(45720)
        tf.margin_right = Emu(91440)
        tf.margin_bottom = Emu(45720)
        if text:
            add_rich_text(tf, text, font_size=font_size, bold=bold,
                         color=text_color or ColorManager.dark())
        return shape

    def add_stat_card(self, slide, p: Placement, number: str, label: str,
                      accent_idx: int = 0) -> object:
        """Add a stat/KPI card with big number."""
        shape = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            p.left, p.top, p.width, p.height
        )
        shape.shadow.inherit = False
        self.color_mgr.apply_light_fill(shape, accent_idx)
        shape.line.fill.background()

        tf = shape.text_frame
        tf.word_wrap = True
        tf.margin_left = Emu(91440)
        tf.margin_top = Emu(91440)
        tf.margin_right = Emu(91440)
        add_stat_text(tf, number, label,
                     number_color=self.color_mgr.get_fallback_rgb(accent_idx))
        return shape

    def add_numbered_badge(self, slide, left: int, top: int,
                           number: int, size: int = None,
                           accent_idx: int = 0) -> object:
        """Add a numbered circle badge."""
        if size is None:
            size = Inches(0.5)
        shape = slide.shapes.add_shape(
            MSO_SHAPE.OVAL, left, top, size, size
        )
        self.color_mgr.apply_accent_fill(shape, accent_idx)
        shape.line.fill.background()

        tf = shape.text_frame
        tf.word_wrap = False
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run = p.add_run()
        run.text = str(number)
        run.font.size = Pt(14)
        run.font.bold = True
        run.font.color.rgb = ColorManager.white()
        tf.paragraphs[0].space_before = Pt(0)
        tf.paragraphs[0].space_after = Pt(0)
        # Vertical centering
        from pptx.enum.text import MSO_ANCHOR
        tf.paragraphs[0].alignment = PP_ALIGN.CENTER
        return shape

    def add_separator_line(self, slide, left: int, top: int,
                           width: int, color: RGBColor = None) -> object:
        """Add a thin horizontal separator line."""
        from pptx.enum.shapes import MSO_SHAPE
        line_shape = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, left, top, width, Emu(18288)  # ~1.5pt height
        )
        line_shape.fill.solid()
        line_shape.fill.fore_color.rgb = color or ColorManager.light_gray()
        line_shape.line.fill.background()
        return line_shape

    def add_content_card(self, slide, p: Placement, title: str,
                         bullets: list[str], accent_idx: int = 0) -> object:
        """Add a card with title header bar and bullet content."""
        # Header bar
        header_height = Inches(0.45)
        header = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            p.left, p.top, p.width, header_height
        )
        self.color_mgr.apply_accent_fill(header, accent_idx)
        header.line.fill.background()

        tf = header.text_frame
        tf.margin_left = Emu(91440)
        tf.margin_top = Emu(27432)
        hp = tf.paragraphs[0]
        hp.alignment = PP_ALIGN.LEFT
        run = hp.add_run()
        run.text = title
        run.font.size = Pt(13)
        run.font.bold = True
        run.font.color.rgb = ColorManager.white()

        # Content area below header
        body_top = p.top + header_height
        body_height = p.height - header_height
        body = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            p.left, body_top, p.width, body_height
        )
        body.fill.solid()
        body.fill.fore_color.rgb = RGBColor(0xF8, 0xF8, 0xF8)
        body.line.fill.background()

        tf = body.text_frame
        tf.word_wrap = True
        tf.margin_left = Emu(91440)
        tf.margin_top = Emu(45720)
        tf.margin_right = Emu(91440)
        add_bullets(tf, bullets, font_size=Pt(10))

        return header, body
