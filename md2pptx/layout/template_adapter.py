"""Adapter to abstract across multiple Slide Master templates."""

from pptx import Presentation
from pptx.slide import SlideLayout
from md2pptx.models import SlideType


# Layout role mapping for each template type
LAYOUT_ROLES = {
    'ai_bubble': {
        SlideType.COVER: 'Cover',
        SlideType.DIVIDER: 'Divider',
        SlideType.CONTENT: 'Blank',
        SlideType.EXEC_SUMMARY: 'Blank',
        SlideType.CHART: 'Blank',
        SlideType.TABLE: 'Blank',
        SlideType.INFOGRAPHIC: 'Blank',
        SlideType.AGENDA: 'Blank',
        SlideType.CONCLUSION: 'Blank',
        SlideType.THANK_YOU: '1_Thank you',
    },
    'accenture': {
        SlideType.COVER: '1_Cover',
        SlideType.DIVIDER: 'Divider',
        SlideType.CONTENT: 'Blank',
        SlideType.EXEC_SUMMARY: 'Blank',
        SlideType.CHART: 'Blank',
        SlideType.TABLE: 'Blank',
        SlideType.INFOGRAPHIC: 'Blank',
        SlideType.AGENDA: 'Blank',
        SlideType.CONCLUSION: 'Blank',
        SlideType.THANK_YOU: 'Thank You',
    },
    'uae_solar': {
        SlideType.COVER: '0_Title Company',
        SlideType.DIVIDER: 'C_Section blue',
        SlideType.CONTENT: '1_E_Title, Subtitle and Body',
        SlideType.EXEC_SUMMARY: '1_E_Title, Subtitle and Body',
        SlideType.CHART: '1_E_Title, Subtitle and Body',
        SlideType.TABLE: '1_E_Title, Subtitle and Body',
        SlideType.INFOGRAPHIC: '1_E_Title, Subtitle and Body',
        SlideType.AGENDA: '1_E_Title, Subtitle and Body',
        SlideType.CONCLUSION: '1_E_Title, Subtitle and Body',
        SlideType.THANK_YOU: '1_E_Title, Subtitle and Body',
    },
}


class TemplateAdapter:
    """Abstraction layer over different Slide Master templates."""

    def __init__(self, prs: Presentation):
        self.prs = prs
        self.template_type = self._detect_template_type()
        self._layout_cache = {}
        self._build_layout_cache()

    def _detect_template_type(self) -> str:
        layout_names = [l.name for l in self.prs.slide_layouts]
        if any('0_Title Company' in n or 'C_Section blue' in n for n in layout_names):
            return 'uae_solar'
        if any('2_Cover' in n for n in layout_names):
            return 'accenture'
        if any('Cover' in n for n in layout_names):
            return 'ai_bubble'
        return 'ai_bubble'  # default fallback

    def _build_layout_cache(self):
        for layout in self.prs.slide_layouts:
            self._layout_cache[layout.name] = layout

    def get_layout(self, slide_type: SlideType) -> SlideLayout:
        """Get the appropriate SlideLayout for a given slide type."""
        roles = LAYOUT_ROLES.get(self.template_type, LAYOUT_ROLES['ai_bubble'])
        target_name = roles.get(slide_type, 'Blank')

        # Direct match
        if target_name in self._layout_cache:
            return self._layout_cache[target_name]

        # Partial match
        for name, layout in self._layout_cache.items():
            if target_name.lower() in name.lower():
                return layout

        # Fallback: use Blank or first available
        for fallback in ['Blank', 'Title only']:
            if fallback in self._layout_cache:
                return self._layout_cache[fallback]

        # Last resort: first layout with fewest placeholders
        return min(self.prs.slide_layouts, key=lambda l: len(l.placeholders))

    def get_layout_by_name(self, name: str) -> SlideLayout:
        if name in self._layout_cache:
            return self._layout_cache[name]
        # Partial match
        for layout_name, layout in self._layout_cache.items():
            if name.lower() in layout_name.lower():
                return layout
        return list(self._layout_cache.values())[0]

    @property
    def template_name(self) -> str:
        return self.template_type

    def get_original_slide_count(self) -> int:
        """Number of slides in the template that need to be removed after rendering."""
        return len(self.prs.slides)

    def list_layouts(self) -> list[str]:
        return list(self._layout_cache.keys())
