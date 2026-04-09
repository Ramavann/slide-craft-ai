"""Theme-aware color management."""

from pptx.util import Pt
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR


# Accent color rotation for chart series, cards, badges etc.
ACCENT_CYCLE = [
    MSO_THEME_COLOR.ACCENT_1,
    MSO_THEME_COLOR.ACCENT_2,
    MSO_THEME_COLOR.ACCENT_3,
    MSO_THEME_COLOR.ACCENT_4,
    MSO_THEME_COLOR.ACCENT_5,
    MSO_THEME_COLOR.ACCENT_6,
]

# Fallback RGB colors if theme colors aren't available
FALLBACK_COLORS = [
    RGBColor(0xEF, 0x44, 0x44),  # Red
    RGBColor(0xDC, 0xDE, 0xF3),  # Light blue
    RGBColor(0x19, 0x6B, 0x24),  # Green
    RGBColor(0x0F, 0x9E, 0xD5),  # Cyan
    RGBColor(0xE9, 0x71, 0x32),  # Orange
    RGBColor(0x7C, 0x3A, 0xED),  # Purple
]


class ColorManager:
    """Manages theme-aware colors for consistent styling."""

    def __init__(self, prs=None):
        self.prs = prs

    def get_accent(self, index: int) -> MSO_THEME_COLOR:
        return ACCENT_CYCLE[index % len(ACCENT_CYCLE)]

    def get_fallback_rgb(self, index: int) -> RGBColor:
        return FALLBACK_COLORS[index % len(FALLBACK_COLORS)]

    def apply_accent_fill(self, shape, index: int):
        """Apply accent color fill to a shape."""
        fill = shape.fill
        fill.solid()
        fill.fore_color.theme_color = self.get_accent(index)

    def apply_light_fill(self, shape, index: int):
        """Apply a lighter tint of accent color."""
        fill = shape.fill
        fill.solid()
        fill.fore_color.theme_color = self.get_accent(index)
        # Apply 80% lighter tint
        fill.fore_color.brightness = 0.8

    def apply_dark_text(self, run):
        """Apply dark text color."""
        run.font.color.theme_color = MSO_THEME_COLOR.DARK_1

    def apply_light_text(self, run):
        """Apply light/white text color."""
        run.font.color.theme_color = MSO_THEME_COLOR.LIGHT_1

    def apply_accent_text(self, run, index: int = 0):
        """Apply accent colored text."""
        run.font.color.theme_color = self.get_accent(index)

    @staticmethod
    def white() -> RGBColor:
        return RGBColor(0xFF, 0xFF, 0xFF)

    @staticmethod
    def dark() -> RGBColor:
        return RGBColor(0x2C, 0x2C, 0x2C)

    @staticmethod
    def gray() -> RGBColor:
        return RGBColor(0x66, 0x66, 0x66)

    @staticmethod
    def light_gray() -> RGBColor:
        return RGBColor(0xE8, 0xE8, 0xE8)
