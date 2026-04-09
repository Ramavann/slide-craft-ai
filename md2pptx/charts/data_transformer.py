"""Transform extracted data into chart-ready format."""

from md2pptx.models import ChartSpec, ChartSeries, ChartType, MarkdownTable
from md2pptx.parser.data_detector import parse_numeric_value


def table_to_chart_spec(table: MarkdownTable, chart_type: ChartType = None) -> ChartSpec:
    """Convert a MarkdownTable to a ChartSpec."""
    if not table.headers or not table.rows or not table.numeric_columns:
        return None

    # First non-numeric column is categories
    cat_col = None
    for i in range(len(table.headers)):
        if i not in table.numeric_columns:
            cat_col = i
            break

    if cat_col is None:
        cat_col = 0  # fallback

    categories = [row[cat_col] for row in table.rows if cat_col < len(row)]

    # Each numeric column becomes a series
    series = []
    for col_idx in table.numeric_columns:
        if col_idx == cat_col:
            continue
        values = []
        for row in table.rows:
            if col_idx < len(row):
                values.append(parse_numeric_value(row[col_idx]))
            else:
                values.append(0)
        series.append(ChartSeries(
            name=table.headers[col_idx] if col_idx < len(table.headers) else f"Series {col_idx}",
            values=values,
        ))

    if not series:
        return None

    # Auto-detect chart type if not specified
    if chart_type is None:
        if len(categories) <= 5 and len(series) == 1:
            chart_type = ChartType.PIE
        elif _looks_like_time_series(categories):
            chart_type = ChartType.LINE
        else:
            chart_type = ChartType.COLUMN

    return ChartSpec(
        chart_type=chart_type,
        title=table.caption or "",
        categories=categories,
        series=series,
    )


def _looks_like_time_series(categories: list[str]) -> bool:
    """Check if categories look like a time series (years, dates)."""
    import re
    year_count = sum(1 for c in categories if re.match(r'^(?:FY\s?)?(?:19|20)\d{2}', c.strip()))
    return year_count >= len(categories) * 0.5
