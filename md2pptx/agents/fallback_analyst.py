"""Rule-based fallback content analyst - works without Claude API."""

import re
from md2pptx.models import (
    StructuredDocument, StorylinePlan, SlidePlan, SlideType,
    ContentBlock, ChartSpec, ChartSeries, ChartType,
    InfographicSpec, InfographicItem, InfographicType,
    TableSpec, Section,
)
from md2pptx.parser.data_detector import parse_numeric_value
from md2pptx.charts.data_transformer import table_to_chart_spec
from md2pptx.config import MIN_SLIDES, MAX_SLIDES


class FallbackAnalyst:
    """Rule-based storyline generator that works without an API key."""

    def analyze(self, doc: StructuredDocument) -> StorylinePlan:
        slides: list[SlidePlan] = []

        # 1. Cover slide
        slides.append(SlidePlan(
            slide_type=SlideType.COVER,
            title=doc.title,
            subtitle=doc.subtitle,
            key_message=doc.title,
        ))

        # 2. Executive summary
        exec_slide = self._build_exec_summary(doc)
        if exec_slide:
            slides.append(exec_slide)

        # 3. Section content slides
        section_slides = self._build_section_slides(doc)
        slides.extend(section_slides)

        # 4. Chart slides from tables
        chart_slides = self._build_chart_slides(doc)
        slides.extend(chart_slides)

        # 5. Conclusion
        slides.append(self._build_conclusion(doc))

        # 6. Thank you
        slides.append(SlidePlan(
            slide_type=SlideType.THANK_YOU,
            title="Thank You",
            key_message="Thank you for your attention",
        ))

        # Trim or pad to 10-15 range
        slides = self._adjust_slide_count(slides, doc)

        return StorylinePlan(
            total_slides=len(slides),
            slides=slides,
            theme_summary=f"Analysis of {doc.title}",
        )

    def _build_exec_summary(self, doc: StructuredDocument) -> SlidePlan:
        """Build executive summary slide."""
        # Extract key stats from the document
        stats = self._extract_key_stats(doc)

        if len(stats) >= 3:
            items = [InfographicItem(
                title=s['label'],
                value=s['value'],
                description=s['context'],
            ) for s in stats[:5]]
            return SlidePlan(
                slide_type=SlideType.EXEC_SUMMARY,
                title="Executive Summary",
                key_message="Key highlights and metrics",
                infographic_spec=InfographicSpec(
                    infographic_type=InfographicType.STAT_CARDS,
                    title="Key Metrics",
                    items=items,
                ),
            )

        # Fallback: bullet-based summary
        summary_bullets = []
        if doc.executive_summary:
            sentences = re.split(r'(?<=[.!?])\s+', doc.executive_summary)
            summary_bullets = [s.strip() for s in sentences[:6] if len(s.strip()) > 20]
        if not summary_bullets:
            for section in doc.sections[:5]:
                if section.body:
                    summary_bullets.append(section.body[:150])
                elif section.bullets:
                    summary_bullets.append(section.bullets[0].text[:150])

        return SlidePlan(
            slide_type=SlideType.EXEC_SUMMARY,
            title="Executive Summary",
            key_message="Overview of key findings",
            content_blocks=[ContentBlock(
                text="Key Findings",
                bullets=summary_bullets[:6],
            )],
        )

    def _build_section_slides(self, doc: StructuredDocument) -> list[SlidePlan]:
        """Build content slides from document sections."""
        slides = []
        # Skip exec summary section if present
        sections = [s for s in doc.sections
                    if not re.match(r'(?i)executive\s+summary', s.heading)
                    and not re.match(r'(?i)references|citations|bibliography|appendix', s.heading)]

        # Group sections to fit into ~6-8 content slides
        target_content_slides = min(8, max(4, len(sections)))
        groups = self._group_sections(sections, target_content_slides)

        for i, group in enumerate(groups):
            if len(group) == 1:
                section = group[0]
                slide = self._section_to_slide(section, i)
            else:
                # Merge multiple sections into one slide
                slide = self._merge_sections_to_slide(group, i)
            slides.append(slide)

            # Add divider before major topic changes (every 3-4 slides)
            if i > 0 and i % 3 == 0 and len(groups) > 5:
                divider = SlidePlan(
                    slide_type=SlideType.DIVIDER,
                    title=group[0].heading,
                    key_message=f"Section: {group[0].heading}",
                )
                slides.insert(-1, divider)  # Insert before current

        return slides

    def _section_to_slide(self, section: Section, idx: int) -> SlidePlan:
        """Convert a single section to a slide plan."""
        # If section has subsections with short content, use comparison cards
        if len(section.subsections) >= 2 and len(section.subsections) <= 4:
            items = []
            for sub in section.subsections[:4]:
                desc_parts = []
                if sub.body:
                    desc_parts.append(sub.body[:100])
                for b in sub.bullets[:3]:
                    desc_parts.append(b.text[:80])
                items.append(InfographicItem(
                    title=sub.heading,
                    description='. '.join(desc_parts)[:200],
                ))
            return SlidePlan(
                slide_type=SlideType.INFOGRAPHIC,
                title=section.heading,
                key_message=section.heading,
                infographic_spec=InfographicSpec(
                    infographic_type=InfographicType.COMPARISON,
                    title=section.heading,
                    items=items,
                ),
            )

        # If section has many numbered/sequential items, use process flow
        if section.bullets and len(section.bullets) >= 3:
            has_sequence = any(re.match(r'^\d+[\.\)]', b.text) for b in section.bullets[:3])
            if has_sequence or (idx % 3 == 0 and len(section.bullets) <= 6):
                items = [InfographicItem(
                    title=b.text[:50],
                    description=b.text[50:150] if len(b.text) > 50 else "",
                ) for b in section.bullets[:6]]
                return SlidePlan(
                    slide_type=SlideType.INFOGRAPHIC,
                    title=section.heading,
                    key_message=section.heading,
                    infographic_spec=InfographicSpec(
                        infographic_type=InfographicType.PROCESS_FLOW,
                        title=section.heading,
                        items=items,
                    ),
                )

        # Default: content with bullets
        bullets = []
        if section.body:
            sentences = re.split(r'(?<=[.!?])\s+', section.body)
            bullets.extend([s.strip()[:120] for s in sentences[:3] if len(s.strip()) > 15])
        for b in section.bullets[:5]:
            bullets.append(b.text[:120])
        for sub in section.subsections[:3]:
            if sub.bullets:
                bullets.append(f"{sub.heading}: {sub.bullets[0].text[:80]}")
            elif sub.body:
                bullets.append(f"{sub.heading}: {sub.body[:80]}")

        # If we have enough for multi-column, split into content blocks
        if len(section.subsections) >= 2:
            n_subs = min(len(section.subsections), 4)
            max_per = max(2, 6 // n_subs)
            blocks = []
            for sub in section.subsections[:n_subs]:
                sub_bullets = [b.text[:100] for b in sub.bullets[:max_per]]
                if not sub_bullets and sub.body:
                    sub_bullets = [s.strip()[:100] for s in re.split(r'(?<=[.!?])\s+', sub.body)[:max_per]]
                blocks.append(ContentBlock(
                    text=sub.heading,
                    bullets=sub_bullets[:max_per],
                ))
            return SlidePlan(
                slide_type=SlideType.CONTENT,
                title=section.heading,
                key_message=section.heading,
                content_blocks=blocks,
            )

        return SlidePlan(
            slide_type=SlideType.CONTENT,
            title=section.heading,
            key_message=section.heading,
            content_blocks=[ContentBlock(
                text="",
                bullets=bullets[:8],
            )],
        )

    def _merge_sections_to_slide(self, sections: list[Section], idx: int) -> SlidePlan:
        """Merge multiple sections into one slide."""
        title = sections[0].heading
        if len(sections) == 2:
            title = f"{sections[0].heading} & {sections[1].heading}"

        blocks = []
        max_bullets_per_block = max(2, 6 // len(sections[:4]))
        for section in sections[:4]:
            bullets = [b.text[:100] for b in section.bullets[:max_bullets_per_block]]
            if not bullets and section.body:
                bullets = [s.strip()[:100] for s in re.split(r'(?<=[.!?])\s+', section.body)[:max_bullets_per_block]]
            if not bullets:
                for sub in section.subsections[:2]:
                    if sub.bullets:
                        bullets.append(sub.bullets[0].text[:100])
                    elif sub.body:
                        bullets.append(sub.body[:100])
            blocks.append(ContentBlock(
                text=section.heading,
                bullets=bullets[:max_bullets_per_block],
            ))

        return SlidePlan(
            slide_type=SlideType.CONTENT,
            title=title,
            key_message=title,
            content_blocks=blocks,
        )

    def _build_chart_slides(self, doc: StructuredDocument) -> list[SlidePlan]:
        """Build chart slides from document tables."""
        slides = []
        charts_added = 0

        for table in doc.all_tables:
            if charts_added >= 3:  # Max 3 chart slides
                break
            if not table.has_numeric_data:
                continue
            if len(table.rows) < 2:
                continue

            chart_spec = table_to_chart_spec(table)
            if chart_spec and chart_spec.series:
                slides.append(SlidePlan(
                    slide_type=SlideType.CHART,
                    title=table.caption or chart_spec.title or f"Data Analysis",
                    key_message="Data visualization",
                    chart_spec=chart_spec,
                ))
                charts_added += 1

            # Also create a table slide for the first good table
            if charts_added == 1 and len(table.rows) <= 8:
                slides.append(SlidePlan(
                    slide_type=SlideType.TABLE,
                    title=table.caption or "Data Overview",
                    key_message="Detailed data breakdown",
                    table_spec=TableSpec(
                        title=table.caption or "Data Table",
                        headers=table.headers,
                        rows=[row for row in table.rows[:8]],
                    ),
                ))

        return slides

    def _build_conclusion(self, doc: StructuredDocument) -> SlidePlan:
        """Build conclusion/key takeaways slide."""
        # Look for conclusion/recommendation sections
        conclusion_bullets = []
        for section in doc.sections:
            heading_lower = section.heading.lower()
            if any(kw in heading_lower for kw in ['conclusion', 'takeaway', 'recommendation', 'summary', 'key finding']):
                for b in section.bullets[:6]:
                    conclusion_bullets.append(b.text[:120])
                if not conclusion_bullets and section.body:
                    sentences = re.split(r'(?<=[.!?])\s+', section.body)
                    conclusion_bullets = [s.strip()[:120] for s in sentences[:6] if len(s.strip()) > 15]
                break

        if not conclusion_bullets:
            # Generate from section headings
            for section in doc.sections[-4:]:
                conclusion_bullets.append(section.heading)

        return SlidePlan(
            slide_type=SlideType.CONCLUSION,
            title="Key Takeaways",
            key_message="Summary of key findings",
            content_blocks=[ContentBlock(
                text="",
                bullets=conclusion_bullets[:6],
            )],
        )

    def _extract_key_stats(self, doc: StructuredDocument) -> list[dict]:
        """Extract key statistical values from the document."""
        stats = []
        seen_values = set()

        # Look in executive summary first
        text = doc.executive_summary + '\n'
        for section in doc.sections[:5]:
            text += section.body + '\n'
            for b in section.bullets[:5]:
                text += b.text + '\n'

        # Find $X.XB, X%, and other prominent numbers
        patterns = [
            (r'(\$[\d,.]+[BMT])\s+(.{5,60})', 'currency'),
            (r'([\d,.]+%)\s+(.{5,40})', 'percentage'),
            (r'([\d,.]+\s?(?:GW|MW|TWh|Mt))\s+(.{5,40})', 'unit'),
        ]

        for pattern, ptype in patterns:
            for match in re.finditer(pattern, text):
                value = match.group(1).strip()
                context = match.group(2).strip()
                context = re.sub(r'[,;.\s]+$', '', context)
                if value not in seen_values and len(stats) < 5:
                    seen_values.add(value)
                    # Extract a short label
                    label = context[:40]
                    stats.append({
                        'value': value,
                        'label': label,
                        'context': context[:60],
                    })

        # Also look in tables for big numbers
        for table in doc.all_tables[:3]:
            if table.has_numeric_data and table.rows:
                for row in table.rows[:2]:
                    for idx in table.numeric_columns[:2]:
                        if idx < len(row):
                            val = row[idx].strip()
                            if val and val not in seen_values and len(stats) < 5:
                                seen_values.add(val)
                                label = table.headers[0] + ': ' + row[0] if row else table.headers[idx]
                                stats.append({
                                    'value': val,
                                    'label': label[:40],
                                    'context': table.headers[idx],
                                })

        return stats

    def _group_sections(self, sections: list[Section], target: int) -> list[list[Section]]:
        """Group sections into target number of groups."""
        if len(sections) <= target:
            return [[s] for s in sections]

        # Distribute evenly
        groups = []
        group_size = max(1, len(sections) // target)
        for i in range(0, len(sections), group_size):
            group = sections[i:i + group_size]
            if groups and len(groups) >= target:
                groups[-1].extend(group)
            else:
                groups.append(group)
        return groups[:target]

    def _adjust_slide_count(self, slides: list[SlidePlan], doc: StructuredDocument) -> list[SlidePlan]:
        """Ensure slide count is within 10-15 range."""
        # If too few, add more content slides
        while len(slides) < MIN_SLIDES:
            # Find sections not yet covered
            covered = set()
            for s in slides:
                covered.update(s.source_sections)

            added = False
            for section in doc.sections:
                if section.heading not in covered and not re.match(
                    r'(?i)executive\s+summary|references|citations|bibliography|appendix', section.heading
                ):
                    slide = self._section_to_slide(section, len(slides))
                    # Insert before conclusion
                    insert_idx = len(slides) - 2  # Before conclusion and thank you
                    if insert_idx < 1:
                        insert_idx = len(slides)
                    slides.insert(insert_idx, slide)
                    covered.add(section.heading)
                    added = True
                    if len(slides) >= MIN_SLIDES:
                        break

            if not added:
                break

        # If too many, merge content slides
        while len(slides) > MAX_SLIDES:
            # Find adjacent content slides to merge
            merged = False
            for i in range(len(slides) - 2, 0, -1):
                if (slides[i].slide_type == SlideType.CONTENT and
                    i > 0 and slides[i-1].slide_type == SlideType.CONTENT):
                    # Merge i into i-1
                    prev = slides[i-1]
                    curr = slides[i]
                    prev.content_blocks.extend(curr.content_blocks)
                    if curr.title and prev.title:
                        prev.title = f"{prev.title} & {curr.title}"
                    slides.pop(i)
                    merged = True
                    break
                elif slides[i].slide_type == SlideType.DIVIDER:
                    slides.pop(i)
                    merged = True
                    break

            if not merged:
                # Remove last content slide before conclusion
                for i in range(len(slides) - 3, 0, -1):
                    if slides[i].slide_type in (SlideType.CONTENT, SlideType.INFOGRAPHIC):
                        slides.pop(i)
                        break
                else:
                    break

        return slides
