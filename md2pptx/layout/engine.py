"""Layout engine - maps storyline plans to positioned blueprints."""

from md2pptx.models import (
    StorylinePlan, SlidePlan, SlideBlueprint, ElementBlueprint,
    SlideType, Placement, ContentBlock,
)
from md2pptx.layout.grid import GridSystem
from md2pptx.config import (
    CONTENT_LEFT, CONTENT_TOP, CONTENT_WIDTH, CONTENT_BOTTOM,
    TITLE_LEFT, TITLE_TOP, TITLE_WIDTH, TITLE_HEIGHT,
)
from pptx.util import Inches


class LayoutEngine:
    """Maps storyline plans into slide blueprints with exact positions."""

    def __init__(self):
        self.grid = GridSystem()

    def create_blueprints(self, storyline: StorylinePlan) -> list[SlideBlueprint]:
        """Convert a StorylinePlan into positioned SlideBlueprints."""
        blueprints = []
        for i, slide in enumerate(storyline.slides):
            bp = SlideBlueprint(
                slide_type=slide.slide_type,
                layout_name=slide.layout_name or self._default_layout(slide.slide_type),
                title=slide.title,
                subtitle=slide.subtitle,
                slide_index=i,
                elements=[],
            )
            self._layout_elements(bp, slide)
            blueprints.append(bp)
        return blueprints

    def _default_layout(self, slide_type: SlideType) -> str:
        """Default layout name for a slide type."""
        return {
            SlideType.COVER: 'Cover',
            SlideType.DIVIDER: 'Divider',
            SlideType.THANK_YOU: 'Thank You',
        }.get(slide_type, 'Blank')

    def _layout_elements(self, bp: SlideBlueprint, plan: SlidePlan):
        """Add element blueprints with positions to a slide blueprint."""
        # Title element
        if plan.title and plan.slide_type not in (SlideType.COVER, SlideType.DIVIDER, SlideType.THANK_YOU):
            bp.elements.append(ElementBlueprint(
                element_type='title',
                placement=self.grid.title_placement(),
                content=ContentBlock(text=plan.title),
            ))

        # Chart element
        if plan.chart_spec:
            bp.elements.append(ElementBlueprint(
                element_type='chart',
                placement=self.grid.chart_area(),
                chart_spec=plan.chart_spec,
            ))
            return  # Charts take the full content area

        # Infographic element
        if plan.infographic_spec:
            bp.elements.append(ElementBlueprint(
                element_type='infographic',
                placement=self.grid.full_content_placement(),
                infographic_spec=plan.infographic_spec,
            ))
            return

        # Table element
        if plan.table_spec:
            bp.elements.append(ElementBlueprint(
                element_type='table',
                placement=self.grid.chart_area(),
                table_spec=plan.table_spec,
            ))
            return

        # Content blocks
        n = len(plan.content_blocks)
        if n == 0:
            return
        elif n == 1:
            bp.elements.append(ElementBlueprint(
                element_type='text',
                placement=self.grid.full_content_placement(),
                content=plan.content_blocks[0],
            ))
        elif n <= 4:
            cols = self.grid.columns(n)
            for i, block in enumerate(plan.content_blocks[:4]):
                bp.elements.append(ElementBlueprint(
                    element_type='text',
                    placement=cols[i],
                    content=block,
                ))
        else:
            # Split into 2 columns
            cols = self.grid.columns(2)
            left_content = ContentBlock(
                text='',
                bullets=[b.text for block in plan.content_blocks[:n//2] for b in [block] if b.text] +
                        [bullet for block in plan.content_blocks[:n//2] for bullet in block.bullets],
            )
            right_content = ContentBlock(
                text='',
                bullets=[b.text for block in plan.content_blocks[n//2:] for b in [block] if b.text] +
                        [bullet for block in plan.content_blocks[n//2:] for bullet in block.bullets],
            )
            bp.elements.append(ElementBlueprint(element_type='text', placement=cols[0], content=left_content))
            bp.elements.append(ElementBlueprint(element_type='text', placement=cols[1], content=right_content))
