"""Native OOXML chart generation via python-pptx."""

from pptx.chart.data import CategoryChartData, ChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
from pptx.util import Pt, Inches, Emu
from pptx.dml.color import RGBColor

from md2pptx.models import ChartSpec, ChartType, Placement
from md2pptx.renderer.color_manager import ColorManager


# Map our ChartType to python-pptx chart types
CHART_TYPE_MAP = {
    ChartType.BAR: XL_CHART_TYPE.BAR_CLUSTERED,
    ChartType.COLUMN: XL_CHART_TYPE.COLUMN_CLUSTERED,
    ChartType.LINE: XL_CHART_TYPE.LINE_MARKERS,
    ChartType.PIE: XL_CHART_TYPE.PIE,
    ChartType.DOUGHNUT: XL_CHART_TYPE.DOUGHNUT,
    ChartType.AREA: XL_CHART_TYPE.AREA,
}


class ChartBuilder:
    """Builds native OOXML charts using python-pptx."""

    def __init__(self, color_mgr: ColorManager = None):
        self.color_mgr = color_mgr or ColorManager()

    def add_chart(self, slide, spec: ChartSpec, placement: Placement):
        """Add a chart to a slide based on the chart specification."""
        if not spec.categories or not spec.series:
            return None

        xl_type = CHART_TYPE_MAP.get(spec.chart_type, XL_CHART_TYPE.COLUMN_CLUSTERED)

        chart_data = CategoryChartData()
        chart_data.categories = spec.categories

        for series in spec.series:
            # Ensure values match categories length
            values = series.values[:]
            while len(values) < len(spec.categories):
                values.append(0)
            values = values[:len(spec.categories)]
            chart_data.add_series(series.name, values)

        chart_frame = slide.shapes.add_chart(
            xl_type,
            placement.left, placement.top,
            placement.width, placement.height,
            chart_data,
        )

        chart = chart_frame.chart
        self._style_chart(chart, spec)

        return chart_frame

    def _style_chart(self, chart, spec: ChartSpec):
        """Apply styling to the chart."""
        # Title
        if spec.title:
            chart.has_title = True
            chart.chart_title.text_frame.paragraphs[0].text = spec.title
            for run in chart.chart_title.text_frame.paragraphs[0].runs:
                run.font.size = Pt(12)
                run.font.bold = True
                run.font.color.rgb = ColorManager.dark()
        else:
            chart.has_title = False

        # Legend
        if len(spec.series) > 1:
            chart.has_legend = True
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
            chart.legend.include_in_layout = False
            chart.legend.font.size = Pt(9)
        else:
            chart.has_legend = False

        # Style series colors
        for i, series in enumerate(chart.series):
            try:
                fill = series.format.fill
                fill.solid()
                fill.fore_color.rgb = self.color_mgr.get_fallback_rgb(i)
            except (AttributeError, TypeError):
                pass

        # Axis styling for non-pie charts
        if spec.chart_type not in (ChartType.PIE, ChartType.DOUGHNUT):
            try:
                # Category axis
                cat_axis = chart.category_axis
                cat_axis.has_minor_gridlines = False
                cat_axis.tick_labels.font.size = Pt(8)
                cat_axis.tick_labels.font.color.rgb = ColorManager.gray()

                # Value axis
                val_axis = chart.value_axis
                val_axis.has_minor_gridlines = False
                val_axis.major_gridlines.format.line.color.rgb = ColorManager.light_gray()
                val_axis.tick_labels.font.size = Pt(8)
                val_axis.tick_labels.font.color.rgb = ColorManager.gray()
            except (AttributeError, TypeError):
                pass

        # Data labels for pie/doughnut
        if spec.chart_type in (ChartType.PIE, ChartType.DOUGHNUT):
            try:
                plot = chart.plots[0]
                plot.has_data_labels = True
                data_labels = plot.data_labels
                data_labels.font.size = Pt(9)
                data_labels.show_percentage = True
                data_labels.show_category_name = True
                data_labels.show_value = False
            except (AttributeError, TypeError):
                pass
