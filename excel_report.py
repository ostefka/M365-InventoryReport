"""
Excel report writer – creates a multi-sheet .xlsx workbook from collected M365 data.

Each service gets its own sheet with:
  - A summary section (key-value metrics) at the top
  - One or more data tables below

Styled with a professional colour scheme matching the existing Word report.
"""

import datetime
import logging
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side, numbers
from openpyxl.utils import get_column_letter

logger = logging.getLogger(__name__)

# ── Colour palette ──────────────────────────────────────────────────
FILL_HEADER = PatternFill("solid", fgColor="2F5496")
FILL_SUMMARY_HEADER = PatternFill("solid", fgColor="41729B")
FILL_ALT_ROW = PatternFill("solid", fgColor="F2F2F2")
FILL_LIGHT_BLUE = PatternFill("solid", fgColor="D6E4F0")
FILL_TABLE_HEADER = PatternFill("solid", fgColor="2F5496")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

FONT_HEADER = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
FONT_SUMMARY_HEADER = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
FONT_SUMMARY_KEY = Font(name="Calibri", size=10, bold=True, color="333333")
FONT_SUMMARY_VAL = Font(name="Calibri", size=10, color="333333")
FONT_TABLE_HEADER = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FONT_TABLE_DATA = Font(name="Calibri", size=10, color="333333")
FONT_TABLE_TITLE = Font(name="Calibri", size=12, bold=True, color="2F5496")
FONT_NOTE = Font(name="Calibri", size=9, italic=True, color="666666")

THIN_BORDER = Border(
    left=Side(style="thin", color="D0D0D0"),
    right=Side(style="thin", color="D0D0D0"),
    top=Side(style="thin", color="D0D0D0"),
    bottom=Side(style="thin", color="D0D0D0"),
)

ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")
ALIGN_CENTER = Alignment(horizontal="center", vertical="center")


def _safe_sheet_name(name: str) -> str:
    """Ensure sheet name is valid for Excel (max 31 chars, no special chars)."""
    forbidden = ['\\', '/', '*', '?', ':', '[', ']']
    for c in forbidden:
        name = name.replace(c, '_')
    return name[:31]


def _auto_width(ws, col: int, values: list, min_w: int = 8, max_w: int = 55):
    """Set column width based on content."""
    width = min_w
    for v in values:
        s = str(v) if v is not None else ""
        width = max(width, min(len(s) + 2, max_w))
    ws.column_dimensions[get_column_letter(col)].width = width


def write_excel_report(data: dict, output_path: str) -> str:
    """
    Write the collected data to an Excel workbook.

    Args:
        data: dict of {sheet_name: {"summary": [...], "tables": {...}}}
        output_path: path to write the .xlsx file
    Returns:
        The output_path written.
    """
    wb = Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    for sheet_name, sheet_data in data.items():
        ws = wb.create_sheet(title=_safe_sheet_name(sheet_name))
        row_cursor = 1

        # ── Sheet title ────────────────────────────────────────────
        ws.merge_cells(start_row=row_cursor, start_column=1, end_row=row_cursor, end_column=6)
        title_cell = ws.cell(row=row_cursor, column=1, value=sheet_name)
        title_cell.font = FONT_HEADER
        title_cell.fill = FILL_HEADER
        title_cell.alignment = ALIGN_LEFT
        for c in range(2, 7):
            ws.cell(row=row_cursor, column=c).fill = FILL_HEADER
        row_cursor += 1

        # Report date
        ws.merge_cells(start_row=row_cursor, start_column=1, end_row=row_cursor, end_column=6)
        date_cell = ws.cell(row=row_cursor, column=1,
                            value=f"Generated: {datetime.date.today().strftime('%B %d, %Y')}")
        date_cell.font = FONT_NOTE
        row_cursor += 2

        # ── Summary section ────────────────────────────────────────
        summary = sheet_data.get("summary", [])
        if summary:
            ws.cell(row=row_cursor, column=1, value="Key Metrics").font = FONT_TABLE_TITLE
            row_cursor += 1

            # Summary header row
            for ci, hdr in enumerate(["Metric", "Value"], 1):
                cell = ws.cell(row=row_cursor, column=ci, value=hdr)
                cell.font = FONT_SUMMARY_HEADER
                cell.fill = FILL_SUMMARY_HEADER
                cell.alignment = ALIGN_LEFT
                cell.border = THIN_BORDER
            row_cursor += 1

            summary_values_col1 = []
            summary_values_col2 = []
            for metric, value in summary:
                c1 = ws.cell(row=row_cursor, column=1, value=str(metric))
                c1.font = FONT_SUMMARY_KEY
                c1.border = THIN_BORDER
                c1.alignment = ALIGN_LEFT
                summary_values_col1.append(metric)

                c2 = ws.cell(row=row_cursor, column=2, value=value if isinstance(value, (int, float)) else str(value))
                c2.font = FONT_SUMMARY_VAL
                c2.border = THIN_BORDER
                c2.alignment = ALIGN_RIGHT if isinstance(value, (int, float)) else ALIGN_LEFT
                summary_values_col2.append(value)
                row_cursor += 1

            # Auto-width for summary columns
            _auto_width(ws, 1, summary_values_col1, min_w=25, max_w=50)
            _auto_width(ws, 2, summary_values_col2, min_w=20, max_w=50)
            row_cursor += 1

        # ── Data tables ────────────────────────────────────────────
        tables = sheet_data.get("tables", {})
        first_table_header_row = None
        first_table_col_count = 0
        first_table_row_count = 0

        for table_name, table_data in tables.items():
            headers = table_data.get("headers", [])
            rows = table_data.get("rows", [])

            if not headers:
                continue

            # Table title
            ws.cell(row=row_cursor, column=1, value=table_name).font = FONT_TABLE_TITLE
            row_cursor += 1

            # Row count note
            ws.cell(row=row_cursor, column=1, value=f"({len(rows)} rows)").font = FONT_NOTE
            row_cursor += 1

            # Header row — track position for auto-filter
            header_row = row_cursor
            if first_table_header_row is None:
                first_table_header_row = header_row
                first_table_col_count = len(headers)
                first_table_row_count = len(rows)

            for ci, hdr in enumerate(headers, 1):
                cell = ws.cell(row=row_cursor, column=ci, value=hdr)
                cell.font = FONT_TABLE_HEADER
                cell.fill = FILL_TABLE_HEADER
                cell.alignment = ALIGN_CENTER
                cell.border = THIN_BORDER
            row_cursor += 1

            # Column value collectors for auto-width
            col_values = {ci: [headers[ci-1]] for ci in range(1, len(headers) + 1)}

            # Data rows
            for ri, row_data in enumerate(rows):
                bg = FILL_ALT_ROW if ri % 2 == 1 else FILL_WHITE
                for ci, val in enumerate(row_data, 1):
                    cell = ws.cell(row=row_cursor, column=ci, value=val if val is not None else "")
                    cell.font = FONT_TABLE_DATA
                    cell.fill = bg
                    cell.border = THIN_BORDER
                    cell.alignment = ALIGN_RIGHT if isinstance(val, (int, float)) else ALIGN_LEFT
                    if ci <= len(headers):
                        col_values.setdefault(ci, []).append(val)
                row_cursor += 1

            # Auto-width for table columns
            for ci in range(1, len(headers) + 1):
                _auto_width(ws, ci, col_values.get(ci, []))

            row_cursor += 1  # spacer between tables

        # Freeze top rows (title + date)
        ws.freeze_panes = "A4"

        # Set auto-filter on the first data table header row
        if first_table_header_row and first_table_row_count > 0:
            last_col = get_column_letter(first_table_col_count)
            filter_end = first_table_header_row + first_table_row_count
            ws.auto_filter.ref = f"A{first_table_header_row}:{last_col}{filter_end}"

    # ── Save ────────────────────────────────────────────────────────
    wb.save(output_path)
    logger.info("Excel report saved: %s", output_path)
    return output_path
