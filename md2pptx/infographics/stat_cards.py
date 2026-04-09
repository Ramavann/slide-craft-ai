"""Stat cards infographic - big number KPI highlights."""

from pptx.util import Inches
from md2pptx.models import InfographicSpec
from md2pptx.config import CONTENT_TOP, CONTENT_BOTTOM


def render_stat_cards(slide, spec: InfographicSpec, grid, shape_factory):
    """Render stat cards with big numbers."""
    items = spec.items[:5]  # Max 5 cards
    n = len(items)
    if n == 0:
        return

    placements = grid.stat_card_row(n)

    for i, item in enumerate(items):
        number = item.value or item.title
        label = item.description or item.title
        if item.value:
            label = item.title + (f" - {item.description}" if item.description else "")

        shape_factory.add_stat_card(
            slide, placements[i],
            number=number,
            label=label,
            accent_idx=i,
        )
