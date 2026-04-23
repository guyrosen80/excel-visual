from copy import copy
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Design standard (matches "visuals example.xlsx")
NAVY = "1B3A5C"
LIGHT_BLUE = "D6E4F0"
ROW_ALT = "F5F8FB"
GRAY_TEXT = "666666"
BORDER_GRAY = "BFCCD9"
FONT_NAME = "Arial"

TITLE_FONT = Font(name=FONT_NAME, size=16, bold=True, color=NAVY)
SUBTITLE_FONT = Font(name=FONT_NAME, size=10, italic=True, color=GRAY_TEXT)
SECTION_FONT = Font(name=FONT_NAME, size=12, bold=True, color="FFFFFF")
HEADER_FONT = Font(name=FONT_NAME, size=11, bold=True, color="1B3A5C")
BODY_FONT = Font(name=FONT_NAME, size=10, color="222222")
BODY_FONT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color=NAVY)

SECTION_FILL = PatternFill("solid", fgColor=NAVY)
HEADER_FILL = PatternFill("solid", fgColor=LIGHT_BLUE)
ALT_FILL = PatternFill("solid", fgColor=ROW_ALT)

THIN = Side(style="thin", color=BORDER_GRAY)
CELL_BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=False, indent=1)
RIGHT = Alignment(horizontal="right", vertical="center")


def _find_header_row(ws):
    """Find the first row that looks like a header: mostly strings, followed by at least one row of data."""
    max_scan = min(ws.max_row, 15)
    for r in range(1, max_scan + 1):
        row = [ws.cell(row=r, column=c).value for c in range(1, ws.max_column + 1)]
        non_empty = [v for v in row if v is not None and str(v).strip() != ""]
        if len(non_empty) < 2:
            continue
        if all(isinstance(v, str) for v in non_empty):
            # check next row has at least one numeric or non-empty
            next_row = [ws.cell(row=r + 1, column=c).value for c in range(1, ws.max_column + 1)]
            if any(v is not None for v in next_row):
                return r
    return 1


def _auto_column_widths(ws):
    for col_idx in range(1, ws.max_column + 1):
        letter = get_column_letter(col_idx)
        max_len = 10
        for r in range(1, ws.max_row + 1):
            v = ws.cell(row=r, column=col_idx).value
            if v is None:
                continue
            s = str(v)
            if len(s) > max_len:
                max_len = len(s)
        ws.column_dimensions[letter].width = min(max(max_len + 3, 12), 42)


def _is_numeric(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def style_worksheet(ws, title=None):
    """Apply the design standard to a worksheet in place, preserving values & number formats."""
    if ws.max_row == 0 or ws.max_column == 0:
        return

    header_row = _find_header_row(ws)

    # Insert title + subtitle rows above
    title_text = title or ws.title
    ws.insert_rows(1, amount=2)
    header_row += 2

    ws.cell(row=1, column=1, value=title_text.upper()).font = TITLE_FONT
    ws.cell(row=1, column=1).alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 28
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(ws.max_column, 1))

    ws.cell(row=2, column=1, value=f"Generated report  •  sheet: {ws.title}").font = SUBTITLE_FONT
    ws.cell(row=2, column=1).alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max(ws.max_column, 1))
    ws.row_dimensions[2].height = 16

    # Style header row
    ws.row_dimensions[header_row].height = 26
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(row=header_row, column=c)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = CELL_BORDER

    # Style body rows (preserve number formats)
    for r in range(header_row + 1, ws.max_row + 1):
        alt = ((r - header_row) % 2 == 0)
        row_has_content = False
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=r, column=c)
            if cell.value is not None and str(cell.value).strip() != "":
                row_has_content = True
            # keep existing number_format; only override if General & numeric
            nf = cell.number_format
            if _is_numeric(cell.value) and (nf == "General" or nf is None):
                v = cell.value
                if isinstance(v, float) and abs(v) < 10 and v != int(v):
                    cell.number_format = "0.00"
                elif isinstance(v, float):
                    cell.number_format = "#,##0.00"
                else:
                    cell.number_format = "#,##0"
            cell.font = BODY_FONT_BOLD if (c == 1 and isinstance(cell.value, str)) else BODY_FONT
            cell.border = CELL_BORDER
            if alt and row_has_content:
                cell.fill = ALT_FILL
            if _is_numeric(cell.value):
                cell.alignment = RIGHT
            else:
                cell.alignment = LEFT
        if row_has_content:
            ws.row_dimensions[r].height = 20

    _auto_column_widths(ws)
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = ws.cell(row=header_row + 1, column=1)


def restyle_workbook(input_path, output_path, report_title=None):
    wb = load_workbook(input_path)
    for sn in wb.sheetnames:
        ws = wb[sn]
        style_worksheet(ws, title=report_title or sn)
    wb.save(output_path)
    return output_path
