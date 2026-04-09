"""Timeline infographic - chronological events on a horizontal line."""

from pptx.util import Inches, Pt, Emu
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN

from md2pptx.models import InfographicSpec, Placement
from md2pptx.renderer.color_manager import ColorManager
from md2pptx.config import CONTENT_LEFT, CONTENT_TOP, CONTENT_WIDTH, CONTENT_BOTTOM


def render_timeline(slide, spec: InfographicSpec, grid, shape_factory, color_mgr):
    """Render a horizontal timeline with alternating above/below labels."""
    items = spec.items[:8]  # Max 8 items
    n = len(items)
    if n == 0:
        return

    # Timeline backbone
    line_y = int(CONTENT_TOP + Inches(2.2))
    line_height = Inches(0.04)

    backbone = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        CONTENT_LEFT, line_y,
        CONTENT_WIDTH, line_height,
    )
    backbone.fill.solid()
    backbone.fill.fore_color.rgb = ColorManager.light_gray()
    backbone.line.fill.background()

    # Distribute items
    spacing = int(CONTENT_WIDTH / (n + 1))

    for i, item in enumerate(items):
        x = int(CONTENT_LEFT + spacing * (i + 1))
        above = (i % 2 == 0)

        # Dot on timeline
        dot_size = Inches(0.2)
        dot = slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            x - dot_size // 2, line_y - dot_size // 2 + line_height // 2,
            dot_size, dot_size,
        )
        color_mgr.apply_accent_fill(dot, i)
        dot.line.fill.background()

        # Vertical tick
        tick_height = Inches(0.6)
        if above:
            tick_top = line_y - tick_height
        else:
            tick_top = line_y + line_height

        tick = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            x - Emu(9144), tick_top,
            Emu(18288), tick_height,
        )
        tick.fill.solid()
        tick.fill.fore_color.rgb = color_mgr.get_fallback_rgb(i)
        tick.line.fill.background()

        # Label
        label_width = Inches(1.8)
        if above:
            label_top = tick_top - Inches(0.9)
        else:
            label_top = tick_top + tick_height + Inches(0.05)

        # Title/date
        title_p = Placement(
            left=x - label_width // 2,
            top=label_top,
            width=label_width,
            height=Inches(0.35),
        )
        shape_factory.add_text_box(
            slide, title_p,
            item.value or item.title,
            font_size=Pt(10), bold=True,
            color=color_mgr.get_fallback_rgb(i),
            alignment=PP_ALIGN.CENTER,
        )

        # Description
        if item.description:
            desc_p = Placement(
                left=x - label_width // 2,
                top=label_top + Inches(0.3),
                width=label_width,
                height=Inches(0.6),
            )
            shape_factory.add_text_box(
                slide, desc_p,
                item.description,
                font_size=Pt(8), color=ColorManager.gray(),
                alignment=PP_ALIGN.CENTER,
            )
