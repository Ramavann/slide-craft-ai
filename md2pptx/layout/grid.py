"""Grid system for consistent slide layouts."""

from md2pptx.models import Placement
from md2pptx.config import (
    SLIDE_WIDTH, SLIDE_HEIGHT, MARGIN_LEFT, MARGIN_RIGHT, MARGIN_TOP, MARGIN_BOTTOM,
    CONTENT_LEFT, CONTENT_TOP, CONTENT_WIDTH, CONTENT_HEIGHT, CONTENT_BOTTOM,
    TITLE_LEFT, TITLE_TOP, TITLE_WIDTH, TITLE_HEIGHT,
    SUBTITLE_LEFT, SUBTITLE_TOP, SUBTITLE_WIDTH, SUBTITLE_HEIGHT,
    ELEMENT_GAP,
)
from pptx.util import Inches


class GridSystem:
    """Fixed grid system for snapping elements to consistent positions."""

    def title_placement(self) -> Placement:
        return Placement(
            left=TITLE_LEFT, top=TITLE_TOP,
            width=TITLE_WIDTH, height=TITLE_HEIGHT
        )

    def subtitle_placement(self) -> Placement:
        return Placement(
            left=SUBTITLE_LEFT, top=SUBTITLE_TOP,
            width=SUBTITLE_WIDTH, height=SUBTITLE_HEIGHT
        )

    def full_content_placement(self) -> Placement:
        return Placement(
            left=CONTENT_LEFT, top=CONTENT_TOP,
            width=CONTENT_WIDTH, height=int(CONTENT_BOTTOM - CONTENT_TOP)
        )

    def columns(self, n: int, gap: int = None) -> list[Placement]:
        """Get n equal-width column placements in the content area."""
        if gap is None:
            gap = ELEMENT_GAP
        total_gap = gap * (n - 1)
        col_width = int((CONTENT_WIDTH - total_gap) / n)
        col_height = int(CONTENT_BOTTOM - CONTENT_TOP)
        placements = []
        for i in range(n):
            left = int(CONTENT_LEFT + i * (col_width + gap))
            placements.append(Placement(
                left=left, top=CONTENT_TOP,
                width=col_width, height=col_height
            ))
        return placements

    def rows(self, n: int, gap: int = None) -> list[Placement]:
        """Get n equal-height row placements in the content area."""
        if gap is None:
            gap = ELEMENT_GAP
        total_gap = gap * (n - 1)
        available_height = int(CONTENT_BOTTOM - CONTENT_TOP)
        row_height = int((available_height - total_gap) / n)
        placements = []
        for i in range(n):
            top = int(CONTENT_TOP + i * (row_height + gap))
            placements.append(Placement(
                left=CONTENT_LEFT, top=top,
                width=CONTENT_WIDTH, height=row_height
            ))
        return placements

    def grid(self, cols: int, rows: int, gap: int = None) -> list[list[Placement]]:
        """Get a cols x rows grid of placements. Returns [row][col]."""
        if gap is None:
            gap = ELEMENT_GAP
        total_h_gap = gap * (cols - 1)
        total_v_gap = gap * (rows - 1)
        col_width = int((CONTENT_WIDTH - total_h_gap) / cols)
        available_height = int(CONTENT_BOTTOM - CONTENT_TOP)
        row_height = int((available_height - total_v_gap) / rows)
        result = []
        for r in range(rows):
            row = []
            for c in range(cols):
                left = int(CONTENT_LEFT + c * (col_width + gap))
                top = int(CONTENT_TOP + r * (row_height + gap))
                row.append(Placement(
                    left=left, top=top,
                    width=col_width, height=row_height
                ))
            result.append(row)
        return result

    def chart_area(self) -> Placement:
        """Placement for a chart (centered, slightly padded)."""
        padding = Inches(0.3)
        return Placement(
            left=int(CONTENT_LEFT + padding),
            top=int(CONTENT_TOP + Inches(0.2)),
            width=int(CONTENT_WIDTH - 2 * padding),
            height=int(CONTENT_BOTTOM - CONTENT_TOP - Inches(0.5))
        )

    def stat_card_row(self, n: int) -> list[Placement]:
        """Placements for n stat cards in a horizontal row."""
        gap = Inches(0.25)
        total_gap = gap * (n - 1)
        card_width = int((CONTENT_WIDTH - total_gap) / n)
        card_height = Inches(1.8)
        top = int(CONTENT_TOP + Inches(0.3))
        placements = []
        for i in range(n):
            left = int(CONTENT_LEFT + i * (card_width + gap))
            placements.append(Placement(
                left=left, top=top,
                width=card_width, height=card_height
            ))
        return placements

    def bottom_half(self) -> Placement:
        """Lower half of content area."""
        mid = int(CONTENT_TOP + (CONTENT_BOTTOM - CONTENT_TOP) / 2)
        return Placement(
            left=CONTENT_LEFT, top=mid,
            width=CONTENT_WIDTH, height=int(CONTENT_BOTTOM - mid)
        )

    def top_half(self) -> Placement:
        """Upper half of content area."""
        mid = int(CONTENT_TOP + (CONTENT_BOTTOM - CONTENT_TOP) / 2)
        return Placement(
            left=CONTENT_LEFT, top=CONTENT_TOP,
            width=CONTENT_WIDTH, height=int(mid - CONTENT_TOP)
        )
