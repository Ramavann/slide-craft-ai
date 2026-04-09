"""Claude-powered quality validation agent."""

import os
from anthropic import Anthropic
from md2pptx.models import StorylinePlan, SlideType
from md2pptx.config import CLAUDE_MODEL, MIN_SLIDES, MAX_SLIDES


SYSTEM_PROMPT = """You are a presentation quality checker. Validate a storyline plan against these rules:

1. Slide count must be between 10 and 15.
2. Every slide must have a clear title and key message.
3. No slide should have more than 8 bullet points or excessive text.
4. Charts should be used when numerical data is present.
5. Visual variety: not all slides should be the same type.
6. Flow should follow: Cover → Executive Summary → Content → Charts → Conclusion → Thank You.
7. Each slide should have 1 key message.
8. Infographics should be used where possible instead of text.

Return a JSON object with:
- is_valid: boolean
- issues: list of strings describing problems
- suggestions: list of strings with improvement ideas"""

TOOL_SCHEMA = {
    "name": "quality_report",
    "description": "Report quality validation results.",
    "input_schema": {
        "type": "object",
        "properties": {
            "is_valid": {"type": "boolean"},
            "issues": {"type": "array", "items": {"type": "string"}},
            "suggestions": {"type": "array", "items": {"type": "string"}},
        },
        "required": ["is_valid", "issues", "suggestions"],
    },
}


class QualityReport:
    def __init__(self, is_valid: bool, issues: list[str], suggestions: list[str]):
        self.is_valid = is_valid
        self.issues = issues
        self.suggestions = suggestions

    @property
    def needs_revision(self) -> bool:
        return not self.is_valid


class QualityCheckerAgent:
    def __init__(self, api_key: str = None):
        self.client = Anthropic(api_key=api_key or os.getenv('ANTHROPIC_API_KEY'))

    def validate(self, storyline: StorylinePlan) -> QualityReport:
        """Validate a storyline plan against quality guidelines."""
        # Quick local checks first
        issues = []
        suggestions = []

        n = len(storyline.slides)
        if n < MIN_SLIDES:
            issues.append(f"Only {n} slides, minimum is {MIN_SLIDES}")
        if n > MAX_SLIDES:
            issues.append(f"{n} slides exceeds maximum of {MAX_SLIDES}")

        # Check slide type variety
        types = [s.slide_type for s in storyline.slides]
        if types.count(SlideType.CONTENT) > n * 0.7:
            suggestions.append("Too many plain content slides. Convert some to infographics or charts.")

        # Check flow
        if types and types[0] != SlideType.COVER:
            issues.append("First slide should be a cover slide")
        if types and types[-1] != SlideType.THANK_YOU:
            suggestions.append("Consider adding a Thank You slide at the end")

        # Check for charts when data is present
        has_chart = SlideType.CHART in types
        has_table = SlideType.TABLE in types
        if not has_chart and not has_table:
            suggestions.append("No chart or table slides. Consider adding data visualization if data is available.")

        # Check for excessive text
        for i, s in enumerate(storyline.slides):
            total_bullets = sum(len(b.bullets) for b in s.content_blocks)
            if total_bullets > 10:
                issues.append(f"Slide {i+1} has {total_bullets} bullet points - too many (max ~6-8)")

        is_valid = len(issues) == 0
        return QualityReport(is_valid, issues, suggestions)
