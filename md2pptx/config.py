"""Global configuration constants for MD2PPTX."""

from pptx.util import Inches, Pt, Emu

# Slide dimensions (16:9 widescreen)
SLIDE_WIDTH = Inches(13.333)
SLIDE_HEIGHT = Inches(7.5)

# Margins
MARGIN_LEFT = Inches(0.45)
MARGIN_RIGHT = Inches(0.45)
MARGIN_TOP = Inches(0.45)
MARGIN_BOTTOM = Inches(0.35)

# Content area (after margins)
CONTENT_LEFT = MARGIN_LEFT
CONTENT_TOP = Inches(1.4)  # Below title area
CONTENT_WIDTH = SLIDE_WIDTH - MARGIN_LEFT - MARGIN_RIGHT
CONTENT_HEIGHT = SLIDE_HEIGHT - CONTENT_TOP - MARGIN_BOTTOM
CONTENT_BOTTOM = SLIDE_HEIGHT - MARGIN_BOTTOM

# Title area
TITLE_LEFT = MARGIN_LEFT
TITLE_TOP = Inches(0.5)
TITLE_WIDTH = Inches(11.5)
TITLE_HEIGHT = Inches(0.65)

# Subtitle area
SUBTITLE_LEFT = MARGIN_LEFT
SUBTITLE_TOP = Inches(1.05)
SUBTITLE_WIDTH = Inches(11.5)
SUBTITLE_HEIGHT = Inches(0.3)

# Footer area
FOOTER_TOP = Inches(7.1)
FOOTER_HEIGHT = Inches(0.25)

# Typography
FONT_TITLE = Pt(28)
FONT_SUBTITLE = Pt(16)
FONT_BODY = Pt(12)
FONT_CAPTION = Pt(10)
FONT_STAT_NUMBER = Pt(36)
FONT_STAT_LABEL = Pt(11)
FONT_BULLET = Pt(11)

# Grid columns
def grid_columns(n, gap=Inches(0.3)):
    """Calculate column widths and left positions for n-column layout."""
    total_gap = gap * (n - 1)
    col_width = int((CONTENT_WIDTH - total_gap) / n)
    cols = []
    for i in range(n):
        left = int(CONTENT_LEFT + i * (col_width + gap))
        cols.append((left, col_width))
    return cols

# Spacing
ELEMENT_GAP = Inches(0.2)
CARD_PADDING = Inches(0.15)
CARD_CORNER_RADIUS = Inches(0.1)

# Slide count constraints
MIN_SLIDES = 10
MAX_SLIDES = 15

# Max input size
MAX_INPUT_SIZE = 5 * 1024 * 1024  # 5 MB

# Claude API
CLAUDE_MODEL = "claude-sonnet-4-20250514"
CLAUDE_MAX_TOKENS = 8192
