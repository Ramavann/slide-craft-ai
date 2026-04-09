"""Final PPTX assembly - renders SlideBlueprints into a PowerPoint presentation."""

import copy
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor

from md2pptx.models import (
    SlideBlueprint, SlideType, ElementBlueprint, Placement,
    ContentBlock, ChartSpec, InfographicSpec, TableSpec,
    InfographicType, SlidePlan, StorylinePlan,
)
from md2pptx.layout.template_adapter import TemplateAdapter
from md2pptx.layout.grid import GridSystem
from md2pptx.renderer.shape_factory import ShapeFactory
from md2pptx.renderer.text_formatter import (
    add_rich_text, add_title_text, add_subtitle_text, add_bullets,
    set_text_frame_properties,
)
from md2pptx.renderer.color_manager import ColorManager
from md2pptx.charts.chart_builder import ChartBuilder
from md2pptx.infographics.process_flow import render_process_flow
from md2pptx.infographics.timeline import render_timeline
from md2pptx.infographics.comparison import render_comparison
from md2pptx.infographics.stat_cards import render_stat_cards
from md2pptx.config import (
    TITLE_LEFT, TITLE_TOP, TITLE_WIDTH, TITLE_HEIGHT,
    SUBTITLE_LEFT, SUBTITLE_TOP, SUBTITLE_WIDTH, SUBTITLE_HEIGHT,
    CONTENT_LEFT, CONTENT_TOP, CONTENT_WIDTH, CONTENT_BOTTOM,
    MARGIN_LEFT, FONT_TITLE, FONT_SUBTITLE, FONT_BODY,
)


class PPTXRenderer:
    """Renders a StorylinePlan into a PPTX presentation using a template."""

    def __init__(self, template_path: str):
        self.template_path = template_path
        self.prs = Presentation(template_path)
        self.adapter = TemplateAdapter(self.prs)
        self.color_mgr = ColorManager(self.prs)
        self.shape_factory = ShapeFactory(self.color_mgr)
        self.grid = GridSystem()
        self.chart_builder = ChartBuilder(self.color_mgr)
        self._original_slide_count = len(self.prs.slides)

    def render(self, storyline: StorylinePlan) -> Presentation:
        """Render the full presentation from a storyline plan."""
        for i, slide_plan in enumerate(storyline.slides):
            self._render_slide(slide_plan, i)

        # Remove original template slides
        self._remove_template_slides()

        return self.prs

    def _render_slide(self, plan: SlidePlan, index: int):
        """Render a single slide from its plan."""
        layout = self.adapter.get_layout(plan.slide_type)
        slide = self.prs.slides.add_slide(layout)

        # Clear any inherited placeholder text
        for ph in slide.placeholders:
            if ph.has_text_frame:
                ph.text_frame.clear()

        # Render based on slide type
        renderers = {
            SlideType.COVER: self._render_cover,
            SlideType.EXEC_SUMMARY: self._render_exec_summary,
            SlideType.DIVIDER: self._render_divider,
            SlideType.CONTENT: self._render_content,
            SlideType.CHART: self._render_chart,
            SlideType.TABLE: self._render_table,
            SlideType.INFOGRAPHIC: self._render_infographic,
            SlideType.CONCLUSION: self._render_conclusion,
            SlideType.THANK_YOU: self._render_thank_you,
            SlideType.AGENDA: self._render_content,
        }

        renderer = renderers.get(plan.slide_type, self._render_content)
        renderer(slide, plan)

        # Add slide number
        self._add_slide_number(slide, index + 1)

    def _render_cover(self, slide, plan: SlidePlan):
        """Render title/cover slide."""
        # Try to use placeholders first
        filled = False
        for ph in slide.placeholders:
            if ph.placeholder_format.type is not None:
                tf = ph.text_frame
                tf.clear()
                if not filled:
                    add_title_text(tf, plan.title, font_size=Pt(36),
                                  color=ColorManager.white())
                    if plan.subtitle:
                        add_subtitle_text(tf, plan.subtitle, font_size=Pt(16),
                                         color=RGBColor(0xCC, 0xCC, 0xCC))
                    filled = True

        if not filled:
            # Manual placement
            p = Placement(
                left=MARGIN_LEFT, top=Inches(2.5),
                width=Inches(10), height=Inches(2.5)
            )
            txBox = self.shape_factory.add_text_box(
                slide, p, plan.title,
                font_size=Pt(36), bold=True, color=ColorManager.white()
            )
            if plan.subtitle:
                tf = txBox.text_frame
                add_subtitle_text(tf, plan.subtitle, font_size=Pt(16),
                                 color=RGBColor(0xCC, 0xCC, 0xCC))

    def _render_exec_summary(self, slide, plan: SlidePlan):
        """Render executive summary slide."""
        # Title
        self._add_slide_title(slide, plan.title or "Executive Summary", plan.subtitle)

        # If infographic spec (stat cards), render those
        if plan.infographic_spec and plan.infographic_spec.items:
            self._render_infographic_content(slide, plan.infographic_spec)
            return

        # Otherwise use content blocks as cards
        blocks = plan.content_blocks
        if blocks:
            n = min(len(blocks), 4)
            cols = self.grid.columns(n)
            for i, block in enumerate(blocks[:n]):
                if block.bullets:
                    self.shape_factory.add_content_card(
                        slide, cols[i],
                        title=block.text or f"Key Point {i+1}",
                        bullets=block.bullets[:5],
                        accent_idx=i,
                    )
                else:
                    # Single text card
                    self.shape_factory.add_rounded_rect(
                        slide, cols[i],
                        text=block.text,
                        fill_color_idx=i,
                        font_size=Pt(11),
                    )

    def _render_divider(self, slide, plan: SlidePlan):
        """Render section divider slide."""
        # Try placeholders
        for ph in slide.placeholders:
            tf = ph.text_frame
            tf.clear()
            add_title_text(tf, plan.title, font_size=Pt(32),
                          color=ColorManager.white())
            return

        # Manual
        p = Placement(
            left=MARGIN_LEFT, top=Inches(2.8),
            width=Inches(11), height=Inches(1.5)
        )
        self.shape_factory.add_text_box(
            slide, p, plan.title,
            font_size=Pt(32), bold=True, color=ColorManager.white(),
            alignment=PP_ALIGN.LEFT
        )

    def _render_content(self, slide, plan: SlidePlan):
        """Render content slide with text and bullets."""
        self._add_slide_title(slide, plan.title, plan.subtitle)

        blocks = plan.content_blocks
        if not blocks:
            return

        # Decide layout based on number of content blocks
        if len(blocks) == 1:
            # Single block - full width
            placement = self.grid.full_content_placement()
            block = blocks[0]
            if block.bullets:
                self.shape_factory.add_bullet_box(
                    slide, placement, block.bullets,
                    title=block.text if block.text else "",
                )
            else:
                self.shape_factory.add_text_box(
                    slide, placement, block.text,
                    font_size=FONT_BODY,
                )
        elif len(blocks) <= 4:
            # Multi-column cards
            n = min(len(blocks), 4)
            cols = self.grid.columns(n)
            for i, block in enumerate(blocks[:n]):
                if block.bullets:
                    self.shape_factory.add_content_card(
                        slide, cols[i],
                        title=block.text or "",
                        bullets=block.bullets[:6],
                        accent_idx=i,
                    )
                else:
                    self.shape_factory.add_rounded_rect(
                        slide, cols[i],
                        text=block.text,
                        fill_color_idx=i,
                    )
        else:
            # Too many blocks - use 2-column layout
            left_blocks = blocks[:len(blocks)//2]
            right_blocks = blocks[len(blocks)//2:]
            cols = self.grid.columns(2)
            # Left column
            all_bullets_left = []
            for b in left_blocks:
                if b.text:
                    all_bullets_left.append(b.text)
                all_bullets_left.extend(b.bullets[:3])
            self.shape_factory.add_bullet_box(slide, cols[0], all_bullets_left)

            # Right column
            all_bullets_right = []
            for b in right_blocks:
                if b.text:
                    all_bullets_right.append(b.text)
                all_bullets_right.extend(b.bullets[:3])
            self.shape_factory.add_bullet_box(slide, cols[1], all_bullets_right)

    def _render_chart(self, slide, plan: SlidePlan):
        """Render chart slide."""
        self._add_slide_title(slide, plan.title, plan.subtitle)

        if plan.chart_spec:
            chart_placement = self.grid.chart_area()
            self.chart_builder.add_chart(slide, plan.chart_spec, chart_placement)

            # Add source attribution
            if plan.chart_spec.source:
                source_p = Placement(
                    left=CONTENT_LEFT, top=int(CONTENT_BOTTOM - Inches(0.3)),
                    width=CONTENT_WIDTH, height=Inches(0.25)
                )
                self.shape_factory.add_text_box(
                    slide, source_p,
                    f"Source: {plan.chart_spec.source}",
                    font_size=Pt(8), color=ColorManager.gray(),
                )

    def _render_table(self, slide, plan: SlidePlan):
        """Render table slide."""
        self._add_slide_title(slide, plan.title, plan.subtitle)

        if not plan.table_spec:
            return

        ts = plan.table_spec
        rows = len(ts.rows) + 1  # +1 for header
        cols = len(ts.headers)
        if rows < 2 or cols < 1:
            return

        table_placement = self.grid.chart_area()
        table = slide.shapes.add_table(
            rows, cols,
            table_placement.left, table_placement.top,
            table_placement.width, table_placement.height,
        ).table

        # Style header row
        for j, header in enumerate(ts.headers):
            cell = table.cell(0, j)
            cell.text = header
            for paragraph in cell.text_frame.paragraphs:
                for run in paragraph.runs:
                    run.font.size = Pt(10)
                    run.font.bold = True
                    run.font.color.rgb = ColorManager.white()
                paragraph.alignment = PP_ALIGN.CENTER
            cell.fill.solid()
            cell.fill.fore_color.rgb = self.color_mgr.get_fallback_rgb(0)

        # Data rows with alternating colors
        for i, row_data in enumerate(ts.rows):
            for j, val in enumerate(row_data):
                if j >= cols:
                    break
                cell = table.cell(i + 1, j)
                cell.text = str(val)
                for paragraph in cell.text_frame.paragraphs:
                    for run in paragraph.runs:
                        run.font.size = Pt(9)
                        run.font.color.rgb = ColorManager.dark()
                    paragraph.alignment = PP_ALIGN.CENTER
                # Alternating row colors
                if i % 2 == 0:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = RGBColor(0xF5, 0xF5, 0xF5)
                else:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = ColorManager.white()

    def _render_infographic(self, slide, plan: SlidePlan):
        """Render infographic slide."""
        self._add_slide_title(slide, plan.title, plan.subtitle)

        if plan.infographic_spec:
            self._render_infographic_content(slide, plan.infographic_spec)
        elif plan.content_blocks:
            # Fallback to content rendering
            self._render_content(slide, plan)

    def _render_infographic_content(self, slide, spec: InfographicSpec):
        """Render infographic based on its type."""
        if spec.infographic_type == InfographicType.STAT_CARDS:
            render_stat_cards(slide, spec, self.grid, self.shape_factory)
        elif spec.infographic_type == InfographicType.PROCESS_FLOW:
            render_process_flow(slide, spec, self.grid, self.shape_factory, self.color_mgr)
        elif spec.infographic_type == InfographicType.TIMELINE:
            render_timeline(slide, spec, self.grid, self.shape_factory, self.color_mgr)
        elif spec.infographic_type == InfographicType.COMPARISON:
            render_comparison(slide, spec, self.grid, self.shape_factory)
        elif spec.infographic_type == InfographicType.ICON_LIST:
            render_process_flow(slide, spec, self.grid, self.shape_factory, self.color_mgr)

    def _render_conclusion(self, slide, plan: SlidePlan):
        """Render conclusion/key takeaways slide."""
        self._add_slide_title(slide, plan.title or "Key Takeaways", plan.subtitle)

        # If infographic spec present, use it
        if plan.infographic_spec:
            self._render_infographic_content(slide, plan.infographic_spec)
            return

        # Use content blocks as takeaway cards
        blocks = plan.content_blocks
        if blocks:
            all_bullets = []
            for b in blocks:
                if b.text:
                    all_bullets.append(b.text)
                all_bullets.extend(b.bullets)

            if len(all_bullets) <= 6:
                # Icon list style
                n = len(all_bullets)
                gap = Inches(0.15)
                item_height = int((CONTENT_BOTTOM - CONTENT_TOP - gap * (n - 1)) / n)
                for i, bullet in enumerate(all_bullets):
                    top = int(CONTENT_TOP + i * (item_height + gap))
                    # Badge
                    self.shape_factory.add_numbered_badge(
                        slide, CONTENT_LEFT, top + Inches(0.05),
                        i + 1, accent_idx=i
                    )
                    # Text
                    p = Placement(
                        left=int(CONTENT_LEFT + Inches(0.7)),
                        top=top,
                        width=int(CONTENT_WIDTH - Inches(0.7)),
                        height=item_height,
                    )
                    self.shape_factory.add_text_box(
                        slide, p, bullet,
                        font_size=Pt(12), color=ColorManager.dark()
                    )
            else:
                # Too many - use two columns of bullets
                cols = self.grid.columns(2)
                mid = len(all_bullets) // 2
                self.shape_factory.add_bullet_box(slide, cols[0], all_bullets[:mid])
                self.shape_factory.add_bullet_box(slide, cols[1], all_bullets[mid:])

    def _render_thank_you(self, slide, plan: SlidePlan):
        """Render thank you slide."""
        # Try placeholders
        for ph in slide.placeholders:
            if ph.has_text_frame:
                tf = ph.text_frame
                tf.clear()
                add_title_text(tf, plan.title or "Thank You",
                              font_size=Pt(36), color=ColorManager.white())
                return

        # Manual
        p = Placement(
            left=Inches(3), top=Inches(2.8),
            width=Inches(7), height=Inches(2)
        )
        self.shape_factory.add_text_box(
            slide, p, plan.title or "Thank You",
            font_size=Pt(40), bold=True, color=ColorManager.white(),
            alignment=PP_ALIGN.CENTER
        )

    def _add_slide_title(self, slide, title: str, subtitle: str = ""):
        """Add title and subtitle to a content slide."""
        if title:
            tp = self.grid.title_placement()
            self.shape_factory.add_text_box(
                slide, tp, title,
                font_size=FONT_TITLE, bold=True, color=ColorManager.dark(),
            )
        if subtitle:
            sp = self.grid.subtitle_placement()
            self.shape_factory.add_text_box(
                slide, sp, subtitle,
                font_size=FONT_SUBTITLE, color=ColorManager.gray(),
            )
        # Separator line under title
        if title:
            self.shape_factory.add_separator_line(
                slide,
                left=TITLE_LEFT,
                top=int(TITLE_TOP + TITLE_HEIGHT + Inches(0.08)),
                width=TITLE_WIDTH,
            )

    def _add_slide_number(self, slide, number: int):
        """Add slide number to bottom right."""
        p = Placement(
            left=int(Inches(12.5)), top=int(Inches(7.1)),
            width=Inches(0.7), height=Inches(0.25)
        )
        self.shape_factory.add_text_box(
            slide, p, str(number),
            font_size=Pt(9), color=ColorManager.gray(),
            alignment=PP_ALIGN.RIGHT,
        )

    def _remove_template_slides(self):
        """Remove the original template demo slides."""
        # python-pptx doesn't have a direct delete method,
        # so we manipulate the XML
        if self._original_slide_count == 0:
            return

        slide_list = self.prs.slides._sldIdLst
        slide_ids = list(slide_list)

        for i in range(self._original_slide_count):
            if i < len(slide_ids):
                rId = slide_ids[i].get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
                slide_list.remove(slide_ids[i])
                # Also remove the relationship
                try:
                    part = self.prs.part.related_parts.get(rId)
                    if part:
                        del self.prs.part.related_parts[rId]
                except (KeyError, AttributeError):
                    pass
