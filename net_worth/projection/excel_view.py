"""Shared Excel view settings: 120% zoom and column widths fitted to the text."""

from __future__ import annotations

from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet


ZOOM = 200
MIN_WIDTH = 10
MAX_WIDTH = 72


def _display_text(value, number_format: str) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "FALSE" if not value else "TRUE"
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        fmt = number_format or ""
        if "%" in fmt:
            return f"{value:.1%}"
        if fmt.startswith("#,##0.00") or fmt == "0.00":
            return f"{value:,.2f}"
        if "#,##0" in fmt:
            return f"{value:,.0f}"
        if isinstance(value, float) and not value.is_integer():
            return f"{value:,.2f}"
        return f"{value:,.0f}" if isinstance(value, int) else str(value)
    return str(value)


def fit_columns(sheet: Worksheet, max_width: int = MAX_WIDTH, skip_rows: set[int] | None = None) -> None:
    skip_rows = skip_rows or set()
    for column in sheet.columns:
        letter = get_column_letter(column[0].column)
        longest = 0
        for cell in column:
            if cell.row in skip_rows:
                continue
            text = _display_text(cell.value, cell.number_format)
            # Wrapped notes can be long; size to the longest line, capped.
            for line in text.splitlines() or [""]:
                longest = max(longest, len(line))
        sheet.column_dimensions[letter].width = min(max(longest + 2, MIN_WIDTH), max_width)


def apply_view(sheet: Worksheet, max_width: int = MAX_WIDTH, skip_rows: set[int] | None = None) -> None:
    sheet.sheet_view.zoomScale = ZOOM
    sheet.sheet_view.zoomScaleNormal = ZOOM
    sheet.sheet_view.view = "normal"
    fit_columns(sheet, max_width=max_width, skip_rows=skip_rows)


def apply_workbook_view(workbook, max_width: int = MAX_WIDTH) -> None:
    for sheet in workbook.worksheets:
        apply_view(sheet, max_width=max_width)
    if workbook.worksheets:
        workbook.active = workbook.worksheets[0]
