"""Comparison infographic - side-by-side cards."""

from pptx.util import Inches, Pt
from md2pptx.models import InfographicSpec, Placement
from md2pptx.renderer.color_manager import ColorManager


def render_comparison(slide, spec: InfographicSpec, grid, shape_factory):
    """Render side-by-side comparison cards."""
    items = spec.items[:4]  # Max 4 items
    n = len(items)
    if n == 0:
        return

    cols = grid.columns(n)

    for i, item in enumerate(items):
        bullets = [line.strip() for line in item.description.split('.') if line.strip()][:6]
        shape_factory.add_content_card(
            slide, cols[i],
            title=item.title,
            bullets=bullets if bullets else [item.description],
            accent_idx=i,
        )
