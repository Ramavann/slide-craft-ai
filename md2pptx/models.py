"""Pydantic data models for the MD2PPTX pipeline."""

from __future__ import annotations
from enum import Enum
from typing import Optional
from pydantic import BaseModel, Field


# --- Parser Output Models ---

class MarkdownTable(BaseModel):
    headers: list[str] = Field(default_factory=list)
    rows: list[list[str]] = Field(default_factory=list)
    numeric_columns: list[int] = Field(default_factory=list)  # indices of numeric columns
    caption: str = ""

    @property
    def has_numeric_data(self) -> bool:
        return len(self.numeric_columns) > 0


class BulletItem(BaseModel):
    text: str
    level: int = 0  # nesting depth
    children: list[BulletItem] = Field(default_factory=list)


class Section(BaseModel):
    heading: str
    level: int  # 1=H1, 2=H2, 3=H3, 4=H4
    body: str = ""  # prose text
    bullets: list[BulletItem] = Field(default_factory=list)
    tables: list[MarkdownTable] = Field(default_factory=list)
    subsections: list[Section] = Field(default_factory=list)
    numerical_mentions: list[str] = Field(default_factory=list)  # extracted numbers/stats


class StructuredDocument(BaseModel):
    title: str = ""
    subtitle: str = ""
    executive_summary: str = ""
    sections: list[Section] = Field(default_factory=list)
    all_tables: list[MarkdownTable] = Field(default_factory=list)
    raw_text: str = ""
    line_count: int = 0
    section_count: int = 0


# --- Storyline / Slide Plan Models ---

class SlideType(str, Enum):
    COVER = "cover"
    AGENDA = "agenda"
    EXEC_SUMMARY = "exec_summary"
    DIVIDER = "divider"
    CONTENT = "content"
    CHART = "chart"
    TABLE = "table"
    INFOGRAPHIC = "infographic"
    CONCLUSION = "conclusion"
    THANK_YOU = "thank_you"


class ChartType(str, Enum):
    BAR = "bar"
    COLUMN = "column"
    LINE = "line"
    PIE = "pie"
    DOUGHNUT = "doughnut"
    AREA = "area"


class InfographicType(str, Enum):
    PROCESS_FLOW = "process_flow"
    TIMELINE = "timeline"
    COMPARISON = "comparison"
    STAT_CARDS = "stat_cards"
    ICON_LIST = "icon_list"


class ChartSpec(BaseModel):
    chart_type: ChartType = ChartType.COLUMN
    title: str = ""
    categories: list[str] = Field(default_factory=list)
    series: list[ChartSeries] = Field(default_factory=list)
    source: str = ""


class ChartSeries(BaseModel):
    name: str = ""
    values: list[float] = Field(default_factory=list)


class InfographicItem(BaseModel):
    title: str = ""
    description: str = ""
    value: str = ""  # for stat cards


class InfographicSpec(BaseModel):
    infographic_type: InfographicType = InfographicType.STAT_CARDS
    title: str = ""
    items: list[InfographicItem] = Field(default_factory=list)


class TableSpec(BaseModel):
    title: str = ""
    headers: list[str] = Field(default_factory=list)
    rows: list[list[str]] = Field(default_factory=list)
    highlight_column: Optional[int] = None


class ContentBlock(BaseModel):
    text: str = ""
    bullets: list[str] = Field(default_factory=list)
    is_key_message: bool = False


class SlidePlan(BaseModel):
    slide_type: SlideType = SlideType.CONTENT
    layout_name: str = ""  # mapped to template layout
    title: str = ""
    subtitle: str = ""
    key_message: str = ""
    content_blocks: list[ContentBlock] = Field(default_factory=list)
    chart_spec: Optional[ChartSpec] = None
    infographic_spec: Optional[InfographicSpec] = None
    table_spec: Optional[TableSpec] = None
    source_sections: list[str] = Field(default_factory=list)  # section headings that feed this slide


class StorylinePlan(BaseModel):
    total_slides: int = 12
    slides: list[SlidePlan] = Field(default_factory=list)
    theme_summary: str = ""


# --- Layout / Blueprint Models ---

class Placement(BaseModel):
    left: int = 0  # EMU
    top: int = 0
    width: int = 0
    height: int = 0


class ElementBlueprint(BaseModel):
    element_type: str = "text"  # text, chart, infographic, table, shape
    placement: Placement = Field(default_factory=Placement)
    content: Optional[ContentBlock] = None
    chart_spec: Optional[ChartSpec] = None
    infographic_spec: Optional[InfographicSpec] = None
    table_spec: Optional[TableSpec] = None
    style: dict = Field(default_factory=dict)


class SlideBlueprint(BaseModel):
    slide_type: SlideType = SlideType.CONTENT
    layout_name: str = ""
    title: str = ""
    subtitle: str = ""
    elements: list[ElementBlueprint] = Field(default_factory=list)
    slide_index: int = 0


# Update forward refs
ChartSpec.model_rebuild()
