"""Claude-powered content analysis agent for storyline planning."""

import json
import os
from anthropic import Anthropic
from md2pptx.models import (
    StructuredDocument, StorylinePlan, SlidePlan, SlideType,
    ContentBlock, ChartSpec, ChartSeries, ChartType,
    InfographicSpec, InfographicItem, InfographicType,
    TableSpec,
)
from md2pptx.config import CLAUDE_MODEL, CLAUDE_MAX_TOKENS, MIN_SLIDES, MAX_SLIDES


SYSTEM_PROMPT = """You are a presentation strategist. Your job is to analyze a structured document and create a compelling 10-15 slide presentation storyline.

GUIDELINES:
1. Every major insight from the document must appear. No important section should be lost.
2. Create a coherent storyline, not just a direct transformation.
3. Follow this flow: Title Slide → Executive Summary → Section-wise content → Charts & data slides → Conclusion/Key Takeaways → Thank You
4. Limit to 1 key message per slide.
5. Avoid walls of text - use bullet points (max 5-6 per slide), infographics, and charts.
6. If content CAN be visualized, it SHOULD be: process flows, timelines, comparison cards, stat cards, charts.
7. Whenever numerical or tabular data exists, create a chart (bar, column, line, pie, doughnut, or area).
8. Group related subsections into single slides when appropriate.
9. Use divider slides to separate major topic transitions.
10. For stat/KPI data, use stat_cards infographic type with big numbers.
11. Max 6-8 bullet text lines per slide if visualization isn't possible.

SLIDE TYPES:
- cover: Title slide with document title and subtitle
- exec_summary: Executive summary with key highlights as stat cards or bullet points
- divider: Section divider with just a section title (use sparingly, 1-2 max)
- content: Text-based content with bullets or key points
- chart: Slide featuring a data chart (bar/line/pie/column/doughnut/area)
- table: Slide featuring a formatted data table
- infographic: Visual slide with process flows, timelines, comparisons, or stat cards
- conclusion: Key takeaways and recommendations
- thank_you: Closing slide

INFOGRAPHIC TYPES:
- process_flow: Sequential steps (3-6 items)
- timeline: Chronological events (3-6 items)
- comparison: Side-by-side comparison of 2-4 items
- stat_cards: Big number KPI highlights (3-5 items)
- icon_list: Icon + title + description list (3-6 items)

CHART TYPES: bar, column, line, pie, doughnut, area

For charts, you MUST provide actual numerical data extracted from the document:
- categories: list of category labels
- series: list of {name, values} where values are floats

For tables, provide:
- headers: column names
- rows: 2D array of cell values (keep to max 6-8 rows)

For infographics, provide:
- items: list of {title, description, value} objects

Return a valid JSON object matching the StorylinePlan schema."""


TOOL_SCHEMA = {
    "name": "create_storyline",
    "description": "Create a presentation storyline plan from a document.",
    "input_schema": {
        "type": "object",
        "properties": {
            "total_slides": {
                "type": "integer",
                "description": "Total number of slides (10-15)",
                "minimum": 10,
                "maximum": 15,
            },
            "theme_summary": {
                "type": "string",
                "description": "One-line summary of the presentation theme",
            },
            "slides": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "slide_type": {
                            "type": "string",
                            "enum": ["cover", "exec_summary", "divider", "content", "chart", "table", "infographic", "conclusion", "thank_you"],
                        },
                        "title": {"type": "string"},
                        "subtitle": {"type": "string"},
                        "key_message": {"type": "string"},
                        "content_blocks": {
                            "type": "array",
                            "items": {
                                "type": "object",
                                "properties": {
                                    "text": {"type": "string"},
                                    "bullets": {
                                        "type": "array",
                                        "items": {"type": "string"},
                                    },
                                    "is_key_message": {"type": "boolean"},
                                },
                            },
                        },
                        "chart_spec": {
                            "type": "object",
                            "properties": {
                                "chart_type": {"type": "string", "enum": ["bar", "column", "line", "pie", "doughnut", "area"]},
                                "title": {"type": "string"},
                                "categories": {"type": "array", "items": {"type": "string"}},
                                "series": {
                                    "type": "array",
                                    "items": {
                                        "type": "object",
                                        "properties": {
                                            "name": {"type": "string"},
                                            "values": {"type": "array", "items": {"type": "number"}},
                                        },
                                        "required": ["name", "values"],
                                    },
                                },
                                "source": {"type": "string"},
                            },
                        },
                        "infographic_spec": {
                            "type": "object",
                            "properties": {
                                "infographic_type": {"type": "string", "enum": ["process_flow", "timeline", "comparison", "stat_cards", "icon_list"]},
                                "title": {"type": "string"},
                                "items": {
                                    "type": "array",
                                    "items": {
                                        "type": "object",
                                        "properties": {
                                            "title": {"type": "string"},
                                            "description": {"type": "string"},
                                            "value": {"type": "string"},
                                        },
                                    },
                                },
                            },
                        },
                        "table_spec": {
                            "type": "object",
                            "properties": {
                                "title": {"type": "string"},
                                "headers": {"type": "array", "items": {"type": "string"}},
                                "rows": {
                                    "type": "array",
                                    "items": {"type": "array", "items": {"type": "string"}},
                                },
                            },
                        },
                        "source_sections": {
                            "type": "array",
                            "items": {"type": "string"},
                        },
                    },
                    "required": ["slide_type", "title", "key_message"],
                },
            },
        },
        "required": ["total_slides", "theme_summary", "slides"],
    },
}


def _prepare_document_summary(doc: StructuredDocument) -> str:
    """Prepare a condensed document summary for Claude (to fit token limits)."""
    parts = [
        f"# {doc.title}",
        f"Subtitle: {doc.subtitle}" if doc.subtitle else "",
        f"\nLine count: {doc.line_count}, Sections: {doc.section_count}",
    ]

    if doc.executive_summary:
        parts.append(f"\n## Executive Summary\n{doc.executive_summary[:1500]}")

    for i, section in enumerate(doc.sections):
        parts.append(f"\n## Section {i+1}: {section.heading}")
        if section.body:
            parts.append(section.body[:500])
        if section.bullets:
            for b in section.bullets[:8]:
                parts.append(f"  - {b.text[:150]}")
        if section.numerical_mentions:
            parts.append(f"  Numbers found: {', '.join(section.numerical_mentions[:10])}")

        for sub in section.subsections[:5]:
            parts.append(f"\n### {sub.heading}")
            if sub.body:
                parts.append(sub.body[:300])
            if sub.bullets:
                for b in sub.bullets[:5]:
                    parts.append(f"    - {b.text[:120]}")
            if sub.numerical_mentions:
                parts.append(f"    Numbers: {', '.join(sub.numerical_mentions[:8])}")

    if doc.all_tables:
        parts.append(f"\n## Tables Found: {len(doc.all_tables)}")
        for j, table in enumerate(doc.all_tables[:6]):
            parts.append(f"\nTable {j+1}: Headers: {table.headers}")
            parts.append(f"  Rows: {len(table.rows)}, Numeric columns: {table.numeric_columns}")
            for row in table.rows[:4]:
                parts.append(f"  | {' | '.join(row)} |")

    return '\n'.join(p for p in parts if p)


class ContentAnalystAgent:
    def __init__(self, api_key: str = None):
        self.client = Anthropic(api_key=api_key or os.getenv('ANTHROPIC_API_KEY'))

    def analyze(self, doc: StructuredDocument) -> StorylinePlan:
        """Analyze document and produce a storyline plan."""
        summary = _prepare_document_summary(doc)

        response = self.client.messages.create(
            model=CLAUDE_MODEL,
            max_tokens=CLAUDE_MAX_TOKENS,
            system=SYSTEM_PROMPT,
            messages=[{
                "role": "user",
                "content": f"Analyze this document and create a {MIN_SLIDES}-{MAX_SLIDES} slide presentation storyline.\n\n{summary}",
            }],
            tools=[TOOL_SCHEMA],
            tool_choice={"type": "tool", "name": "create_storyline"},
        )

        # Extract tool use response
        for block in response.content:
            if block.type == "tool_use":
                return self._parse_storyline(block.input)

        raise RuntimeError("Claude did not return a storyline plan")

    def _parse_storyline(self, data: dict) -> StorylinePlan:
        """Parse Claude's tool response into StorylinePlan model."""
        slides = []
        for s in data.get('slides', []):
            slide = SlidePlan(
                slide_type=SlideType(s['slide_type']),
                title=s.get('title', ''),
                subtitle=s.get('subtitle', ''),
                key_message=s.get('key_message', ''),
                source_sections=s.get('source_sections', []),
            )

            # Content blocks
            for cb in s.get('content_blocks', []):
                slide.content_blocks.append(ContentBlock(
                    text=cb.get('text', ''),
                    bullets=cb.get('bullets', []),
                    is_key_message=cb.get('is_key_message', False),
                ))

            # Chart spec
            cs = s.get('chart_spec')
            if cs and cs.get('categories'):
                series_list = []
                for sr in cs.get('series', []):
                    series_list.append(ChartSeries(
                        name=sr.get('name', ''),
                        values=[float(v) for v in sr.get('values', [])],
                    ))
                slide.chart_spec = ChartSpec(
                    chart_type=ChartType(cs.get('chart_type', 'column')),
                    title=cs.get('title', ''),
                    categories=cs['categories'],
                    series=series_list,
                    source=cs.get('source', ''),
                )

            # Infographic spec
            ig = s.get('infographic_spec')
            if ig and ig.get('items'):
                items = [InfographicItem(
                    title=it.get('title', ''),
                    description=it.get('description', ''),
                    value=it.get('value', ''),
                ) for it in ig['items']]
                slide.infographic_spec = InfographicSpec(
                    infographic_type=InfographicType(ig.get('infographic_type', 'stat_cards')),
                    title=ig.get('title', ''),
                    items=items,
                )

            # Table spec
            ts = s.get('table_spec')
            if ts and ts.get('headers'):
                slide.table_spec = TableSpec(
                    title=ts.get('title', ''),
                    headers=ts['headers'],
                    rows=ts.get('rows', []),
                )

            slides.append(slide)

        return StorylinePlan(
            total_slides=data.get('total_slides', len(slides)),
            slides=slides,
            theme_summary=data.get('theme_summary', ''),
        )
