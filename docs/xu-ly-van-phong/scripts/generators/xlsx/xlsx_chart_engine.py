"""Động cơ trực quan hóa biểu đồ: Gantt WBS Stacked Bar vô hình, Combo Chart catAx."""
from openpyxl.chart import BarChart, Reference

def create_gantt_chart(ws, min_col, min_row, max_col, max_row, title="TIẾN ĐỘ WBS"):
    chart = BarChart()
    chart.type = "bar"
    chart.grouping = "stacked"
    chart.overlap = 100
    chart.title = title
    data = Reference(ws, min_col=min_col, min_row=min_row, max_col=max_col, max_row=max_row)
    chart.add_data(data, titles_from_data=True)
    # Hide base bar series
    if len(chart.series) > 0:
        chart.series[0].graphicalProperties.noFill = True
    chart.y_axis.orientation = "maxMin"
    chart.x_axis.delete = False
    return chart
