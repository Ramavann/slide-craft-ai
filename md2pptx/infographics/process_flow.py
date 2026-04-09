"""Process flow infographic - step-by-step with numbered badges and connectors."""

from pptx.util import Inches, Pt, Emu
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

from md2pptx.models import InfographicSpec, Placement
from md2pptx.renderer.color_manager import ColorManager
from md2pptx.config import CONTENT_LEFT, CONTENT_TOP, CONTENT_WIDTH, CONTENT_BOTTOM


def render_process_flow(slide, spec: InfographicSpec, grid, shape_factory, color_mgr):
    """Render a horizontal process flow with numbered badges."""
    items = spec.items[:6]  # Max 6 items
    n = len(items)
    if n == 0:
        return

    # Calculate layout
    badge_size = Inches(0.55)
    gap = Inches(0.2)
    available_width = CONTENT_WIDTH
    item_width = int((available_width - gap * (n - 1)) / n)

    badge_top = int(CONTENT_TOP + Inches(0.3))
    text_top = badge_top + badge_size + Inches(0.2)
    desc_top = text_top + Inches(0.45)

    for i, item in enumerate(items):
        left = int(CONTENT_LEFT + i * (item_width + gap))
        center = left + item_width // 2

        # Numbered badge
        shape_factory.add_numbered_badge(
            slide,
            left=center - badge_size // 2,
            top=badge_top,
            number=i + 1,
            size=badge_size,
            accent_idx=i,
        )

        # Connector arrow between badges (except last)
        if i < n - 1:
            arrow_left = center + badge_size // 2 + Inches(0.08)
            next_center = int(CONTENT_LEFT + (i + 1) * (item_width + gap)) + item_width // 2
            arrow_right = next_center - badge_size // 2 - Inches(0.08)
            arrow_width = arrow_right - arrow_left
            if arrow_width > 0:
                connector = slide.shapes.add_shape(
                    MSO_SHAPE.RIGHT_ARROW,
                    arrow_left,
                    badge_top + badge_size // 2 - Inches(0.08),
                    arrow_width,
                    Inches(0.16),
                )
                connector.fill.solid()
                connector.fill.fore_color.rgb = ColorManager.light_gray()
                connector.line.fill.background()

        # Title text
        title_p = Placement(
            left=left, top=text_top,
            width=item_width, height=Inches(0.4)
        )
        shape_factory.add_text_box(
            slide, title_p, item.title,
            font_size=Pt(11), bold=True, color=ColorManager.dark(),
            alignment=PP_ALIGN.CENTER,
        )

        # Description text
        if item.description:
            desc_p = Placement(
                left=left, top=desc_top,
                width=item_width, height=Inches(2.5)
            )
            shape_factory.add_text_box(
                slide, desc_p, item.description,
                font_size=Pt(9), color=ColorManager.gray(),
                alignment=PP_ALIGN.CENTER,
            )
