from openpyxl import load_workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

NAVY = "1B3A5C"
LIGHT_BLUE = "D6E4F0"
FONT_NAME = "Arial"


def _detect_table(ws):
    """Return (header_row, first_data_row, last_data_row, n_cols) for the main table on a sheet."""
    # Skip the title/subtitle rows the styler inserts: header typically 3rd populated row.
    max_scan = min(ws.max_row, 20)
    header_row = None
    for r in range(1, max_scan + 1):
        vals = [ws.cell(row=r, column=c).value for c in range(1, ws.max_column + 1)]
        strs = [v for v in vals if isinstance(v, str) and v.strip()]
        if len(strs) >= 2 and len(strs) == len([v for v in vals if v is not None]):
            # check next row has numeric
            next_vals = [ws.cell(row=r + 1, column=c).value for c in range(1, ws.max_column + 1)]
            if any(isinstance(v, (int, float)) and not isinstance(v, bool) for v in next_vals):
                header_row = r
                break
    if header_row is None:
        return None
    first_data = header_row + 1
    last_data = first_data
    for r in range(first_data, ws.max_row + 1):
        if any(ws.cell(row=r, column=c).value is not None for c in range(1, ws.max_column + 1)):
            last_data = r
        else:
            break
    return header_row, first_data, last_data, ws.max_column


def _numeric_columns(ws, header_row, first_data, last_data):
    cols = []
    for c in range(1, ws.max_column + 1):
        vals = [ws.cell(row=r, column=c).value for r in range(first_data, last_data + 1)]
        numeric = [v for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool)]
        if len(numeric) >= max(2, (last_data - first_data + 1) // 2):
            cols.append(c)
    return cols


def add_dashboard(wb, chart_types=("bar", "line", "pie"), source_sheet=None):
    """Create a Dashboard sheet with charts drawn from the first data sheet."""
    src = wb[source_sheet] if source_sheet else wb[wb.sheetnames[0]]
    info = _detect_table(src)
    if info is None:
        return None
    header_row, first_data, last_data, n_cols = info

    # label column = first non-numeric col, else col 1
    num_cols = _numeric_columns(src, header_row, first_data, last_data)
    label_col = 1
    for c in range(1, n_cols + 1):
        if c not in num_cols:
            label_col = c
            break

    if "Dashboard" in wb.sheetnames:
        del wb["Dashboard"]
    dash = wb.create_sheet("Dashboard", 0)
    dash.sheet_view.showGridLines = False

    dash.cell(row=1, column=1, value="DASHBOARD").font = Font(name=FONT_NAME, size=18, bold=True, color=NAVY)
    dash.merge_cells(start_row=1, start_column=1, end_row=1, end_column=16)
    dash.row_dimensions[1].height = 32
    dash.cell(row=2, column=1, value=f"Auto-generated from sheet: {src.title}").font = Font(
        name=FONT_NAME, size=10, italic=True, color="666666"
    )
    dash.merge_cells(start_row=2, start_column=1, end_row=2, end_column=16)

    # KPI cards: top 4 numeric columns — sum or average
    kpi_row = 4
    for i, c in enumerate(num_cols[:4]):
        header = src.cell(row=header_row, column=c).value or f"Col {c}"
        values = [
            src.cell(row=r, column=c).value
            for r in range(first_data, last_data + 1)
            if isinstance(src.cell(row=r, column=c).value, (int, float))
        ]
        if not values:
            continue
        avg = sum(values) / len(values)
        col_start = 1 + i * 4
        # label
        lbl = dash.cell(row=kpi_row, column=col_start, value=str(header).upper())
        lbl.font = Font(name=FONT_NAME, size=9, bold=True, color="FFFFFF")
        lbl.fill = PatternFill("solid", fgColor=NAVY)
        lbl.alignment = Alignment(horizontal="center", vertical="center")
        dash.merge_cells(start_row=kpi_row, start_column=col_start, end_row=kpi_row, end_column=col_start + 2)
        dash.row_dimensions[kpi_row].height = 22
        # value
        val = dash.cell(row=kpi_row + 1, column=col_start, value=round(avg, 2))
        val.font = Font(name=FONT_NAME, size=18, bold=True, color=NAVY)
        val.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
        val.alignment = Alignment(horizontal="center", vertical="center")
        val.number_format = "#,##0.00"
        dash.merge_cells(
            start_row=kpi_row + 1, start_column=col_start, end_row=kpi_row + 2, end_column=col_start + 2
        )
        dash.row_dimensions[kpi_row + 1].height = 26
        dash.row_dimensions[kpi_row + 2].height = 14
        # "avg" caption
        cap = dash.cell(row=kpi_row + 3, column=col_start, value="average")
        cap.font = Font(name=FONT_NAME, size=9, italic=True, color="666666")
        cap.alignment = Alignment(horizontal="center")
        dash.merge_cells(start_row=kpi_row + 3, start_column=col_start, end_row=kpi_row + 3, end_column=col_start + 2)

    for c in range(1, 17):
        dash.column_dimensions[get_column_letter(c)].width = 12

    # Charts
    anchor_row = kpi_row + 6

    def _labels_ref():
        return Reference(src, min_col=label_col, min_row=first_data, max_row=last_data)

    def _add_chart(chart, title, anchor):
        chart.title = title
        chart.style = 2
        chart.height = 9
        chart.width = 18
        if hasattr(chart, "y_axis") and chart.y_axis is not None:
            chart.y_axis.majorGridlines = None
            chart.y_axis.delete = False
        if hasattr(chart, "x_axis") and chart.x_axis is not None:
            chart.x_axis.delete = False
        dash.add_chart(chart, anchor)

    # Bar chart: first numeric column across labels
    if "bar" in chart_types and num_cols:
        c = num_cols[0]
        bc = BarChart()
        bc.type = "col"
        data = Reference(src, min_col=c, min_row=header_row, max_row=last_data)
        bc.add_data(data, titles_from_data=True)
        bc.set_categories(_labels_ref())
        _add_chart(bc, str(src.cell(row=header_row, column=c).value), f"A{anchor_row}")

    # Line chart: second numeric column
    if "line" in chart_types and len(num_cols) >= 2:
        c = num_cols[1]
        lc = LineChart()
        data = Reference(src, min_col=c, min_row=header_row, max_row=last_data)
        lc.add_data(data, titles_from_data=True)
        lc.set_categories(_labels_ref())
        _add_chart(lc, str(src.cell(row=header_row, column=c).value), f"J{anchor_row}")

    # Pie chart: third numeric column (or first if nothing else)
    if "pie" in chart_types and num_cols:
        c = num_cols[2] if len(num_cols) >= 3 else num_cols[0]
        pc = PieChart()
        data = Reference(src, min_col=c, min_row=first_data, max_row=last_data)
        labels = _labels_ref()
        pc.add_data(data, titles_from_data=False)
        pc.set_categories(labels)
        pc.dataLabels = DataLabelList(showPercent=True)
        _add_chart(pc, f"{src.cell(row=header_row, column=c).value} — distribution", f"A{anchor_row + 18}")

    return dash.title


def add_dashboard_to_file(path, chart_types=("bar", "line", "pie")):
    wb = load_workbook(path)
    add_dashboard(wb, chart_types=chart_types)
    wb.save(path)
