"""Write the projection workbook: summary, ledger, assumptions, calibration, charts."""

from __future__ import annotations

from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import AreaChart, LineChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill

from projection.excel_view import apply_view, apply_workbook_view
from projection.load_facts import Facts
from projection.load_scenarios import ScenarioBook
from projection.simulate import annual_spending_today


HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(color="FFFFFF", bold=True)
WARN_FILL = PatternFill("solid", fgColor="FFF2CC")


LEDGER_COLUMNS = [
    "scenario",
    "year",
    "kind",
    "age",
    "fx",
    "cpi_index",
    "nvda_price_usd",
    "raise_rate",
    "base_salary_ils",
    "gross_salary_ils",
    "il_salary_tax_ils",
    "bl_health_ils",
    "employee_pension_ils",
    "employee_kh_ils",
    "employer_pension_ils",
    "employer_kh_ils",
    "espp_contrib_ils",
    "net_pay_ils",
    "spending_ils",
    "monthly_spending_ils",
    "savings_to_ib_ils",
    "rsu_vest_shares",
    "rsu_vest_usd",
    "shares_sold",
    "sale_proceeds_usd",
    "espp_shares",
    "espp_bargain_usd",
    "il_equity_tax_ils",
    "us_tax_usd",
    "ftc_used_usd",
    "us_tax_owed_usd",
    "ftc_refund_usd",
    "ftc_carry_usd",
    "ib_usd",
    "ib_ils",
    "nvda_shares",
    "nvda_usd",
    "nvda_ils",
    "kh_ils",
    "kh_eligible_ils",
    "pension_ils",
    "cash_ils",
    "debt_ils",
    "liquid_usd",
    "liquid_ils",
    "real_liquid_ils",
    "total_nw_ils",
    "spending_need_ils",
    "monthly_spending_need_ils",
    "pension_income_ils",
    "years_of_spending",
    "nvda_pct_of_liquid",
    "withdrawal_rate",
    "fire",
    "shock_ils",
]


def _is_percent_header(header: str) -> bool:
    """Percent format only for rate columns. Names like liquid_ils_at_4pct_fire are money."""
    if "ils" in header or "usd" in header:
        return False
    return (
        header.endswith("_pct")
        or "_pct_" in header
        or header.startswith("nvda_pct")
        or header in {"withdrawal_rate", "raise_rate"}
    )


def _format_sheet(sheet) -> None:
    for cell in sheet[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.row_dimensions[1].height = 30
    for column in sheet.columns:
        header = str(column[0].value or "")
        for cell in column[1:]:
            if isinstance(cell.value, bool) or cell.value is None:
                continue
            if isinstance(cell.value, (int, float)):
                if _is_percent_header(header):
                    cell.number_format = "0.0%"
                elif "usd" in header:
                    cell.number_format = "#,##0.00"
                elif "ils" in header or header.endswith("_ils"):
                    cell.number_format = "#,##0"
                elif header in {"year", "age", "fire_year", "fire_age"}:
                    cell.number_format = "0"
                else:
                    cell.number_format = "#,##0.00"


def write_output(
    path: Path,
    facts: Facts,
    book: ScenarioBook,
    ledger: list[dict],
    summaries: list[dict],
    calibrations: list[dict],
) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    ledger_frame = pd.DataFrame(ledger)
    for column in LEDGER_COLUMNS:
        if column not in ledger_frame.columns:
            ledger_frame[column] = None
    ledger_frame = ledger_frame[LEDGER_COLUMNS]
    summary_frame = pd.DataFrame(summaries)
    calibration_frame = pd.DataFrame(calibrations)

    warnings = list(facts.warnings)
    if all(scenario.num("kh_balance_ils") == 0 and scenario.num("pension_balance_ils") == 0 for scenario in book.scenarios):
        warnings.append(
            "Keren hishtalmut and pension balances are 0. Type the statement balances on the Scenarios sheet."
        )
    spending = annual_spending_today(book.scenarios[0]) if book.scenarios else 0
    monthly = spending / 12.0
    warnings.append(
        f"FIRE uses monthly spending of {monthly:,.0f} ILS ({spending:,.0f} ILS a year) in today's shekels. "
        "Change monthly_spending_ils on the Scenarios sheet to test another budget."
    )

    readme_rows = []
    for summary in summaries:
        readme_rows.append(
            {
                "scenario": summary["scenario"],
                "withdrawal_rate": summary["withdrawal_rate"],
                "fire_year": summary["fire_year"] if summary["fire_year"] else "not within horizon",
                "fire_age": summary["fire_age"],
                "liquid_ils_at_fire": summary["fire_liquid_ils"],
                "real_liquid_ils_at_fire": summary["fire_real_liquid_ils"],
                "monthly_spending_ils_at_fire": summary["fire_monthly_spending_ils"],
                "spending_ils_at_fire": summary["fire_spending_ils"],
                "nvda_pct_at_fire": summary["fire_nvda_pct"],
                "snapshot_liquid_ils": summary["snapshot_liquid_ils"],
            }
        )
    readme = pd.DataFrame(readme_rows)

    assumptions = book.raw_levers.copy() if book.raw_levers is not None else pd.DataFrame()

    chart = _chart_frame(ledger_frame)

    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        readme.to_excel(writer, sheet_name="Readme", index=False)
        ledger_frame.to_excel(writer, sheet_name="Ledger", index=False)
        assumptions.to_excel(writer, sheet_name="Assumptions", index=False)
        calibration_frame.to_excel(writer, sheet_name="Calibration", index=False)
        pd.DataFrame({"warning": warnings}).to_excel(writer, sheet_name="Warnings", index=False)
        chart.to_excel(writer, sheet_name="ChartData", index=False)

    workbook = load_workbook(path)
    _write_readme_explanations(workbook["Readme"])
    for name in workbook.sheetnames:
        _format_sheet(workbook[name])
    workbook["Readme"].freeze_panes = "A3"
    workbook["Readme"].auto_filter.ref = None
    _add_charts(workbook, chart)
    warn = workbook["Warnings"]
    for row in warn.iter_rows(min_row=2, max_col=1):
        row[0].alignment = Alignment(wrap_text=True)
        row[0].fill = WARN_FILL
        warn.row_dimensions[row[0].row].height = 32
    apply_workbook_view(workbook)
    # Size Readme columns to the headers and values. Explanations wrap inside that width.
    apply_view(workbook["Readme"], max_width=42, skip_rows={2})
    for column in range(1, workbook["Readme"].max_column + 1):
        workbook["Readme"].cell(2, column).alignment = Alignment(wrap_text=True, vertical="top")
    workbook["Charts"].column_dimensions["A"].width = 28
    workbook["Charts"]["A38"].alignment = Alignment(wrap_text=True)
    workbook.save(path)


README_EXPLANATIONS = {
    "scenario": "Conservative, base, or optimistic lever set from the inputs workbook.",
    "withdrawal_rate": "Share of liquid wealth treated as yearly spending at FIRE. Default 4%.",
    "fire_year": "First year liquid wealth covers that year's spending divided by the withdrawal rate.",
    "fire_age": "Age at the end of the FIRE year.",
    "liquid_ils_at_fire": "Liquid net worth in that year's shekels: IB, NVDA shares, unlocked hishtalmut, and cash, minus debt.",
    "real_liquid_ils_at_fire": "Liquid net worth at FIRE, restated in today's shekels.",
    "monthly_spending_ils_at_fire": "Monthly living expenses in the FIRE year, after inflation.",
    "spending_ils_at_fire": "Yearly living expenses in the FIRE year, after inflation.",
    "nvda_pct_at_fire": "NVDA shares as a percent of liquid wealth in the FIRE year.",
    "snapshot_liquid_ils": "Liquid net worth on the latest IB snapshot date, in today's shekels.",
}


def _write_readme_explanations(sheet) -> None:
    sheet.insert_rows(2)
    for column in range(1, sheet.max_column + 1):
        header = str(sheet.cell(1, column).value or "")
        cell = sheet.cell(2, column, README_EXPLANATIONS.get(header, ""))
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        cell.font = Font(italic=True, color="666666")
    sheet.row_dimensions[2].height = 48


def _chart_frame(ledger: pd.DataFrame) -> pd.DataFrame:
    base = ledger[ledger["scenario"] == "base"].copy()
    if base.empty:
        base = ledger[ledger["scenario"] == ledger["scenario"].iloc[0]].copy()
    frame = pd.DataFrame(
        {
            "year": base["year"].tolist(),
            "ib_ils": base["ib_ils"].tolist(),
            "nvda_ils": base["nvda_ils"].tolist(),
            "kh_eligible_ils": base["kh_eligible_ils"].tolist(),
            "cash_ils": base["cash_ils"].tolist(),
        }
    )
    # Years of spending for every scenario, aligned on year.
    years = sorted(ledger["year"].unique())
    wide = pd.DataFrame({"year_cover": years})
    for scenario, group in ledger.groupby("scenario"):
        mapped = dict(zip(group["year"], group["years_of_spending"]))
        wide[f"years_{scenario}"] = [mapped.get(year) for year in years]
    # Place the coverage block to the right, starting at column H, by concatenating with a blank column.
    frame[" "] = None
    for column in wide.columns:
        frame[column] = wide[column].reindex(frame.index)
    return frame


def _add_charts(workbook, chart: pd.DataFrame) -> None:
    sheet = workbook["ChartData"]
    charts = workbook.create_sheet("Charts")
    rows = len(chart) + 1

    area = AreaChart()
    area.grouping = "stacked"
    area.title = "Base scenario: liquid wealth (ILS)"
    area.y_axis.title = "ILS"
    area.x_axis.title = "Year"
    data = Reference(sheet, min_col=2, max_col=5, min_row=1, max_row=rows)
    cats = Reference(sheet, min_col=1, min_row=2, max_row=rows)
    area.add_data(data, titles_from_data=True)
    area.set_categories(cats)
    area.shape = 4
    area.width = 18
    area.height = 9
    charts.add_chart(area, "A1")

    # Coverage columns start after the blank spacer. Find the first years_ column.
    headers = [cell.value for cell in sheet[1]]
    cover_cols = [index + 1 for index, name in enumerate(headers) if isinstance(name, str) and name.startswith("years_")]
    year_col = headers.index("year_cover") + 1 if "year_cover" in headers else None
    if cover_cols and year_col:
        line = LineChart()
        line.title = "Years of spending covered by liquid wealth"
        line.y_axis.title = "Years"
        line.x_axis.title = "Year"
        data = Reference(sheet, min_col=min(cover_cols), max_col=max(cover_cols), min_row=1, max_row=rows)
        cats = Reference(sheet, min_col=year_col, min_row=2, max_row=rows)
        line.add_data(data, titles_from_data=True)
        line.set_categories(cats)
        line.width = 18
        line.height = 9
        charts.add_chart(line, "A20")
    charts["A38"] = "Charts use the base scenario for the stacked balances. The line chart compares every scenario."
    charts["A38"].font = Font(italic=True, color="666666")
