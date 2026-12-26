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
    "monthly_gross_salary_ils",
    "taxable_gross_ils",
    "monthly_taxable_gross_ils",
    "il_marginal_rate",
    "il_salary_tax_ils",
    "bl_health_ils",
    "employee_pension_ils",
    "employee_kh_ils",
    "employer_pension_ils",
    "employer_kh_ils",
    "espp_contrib_ils",
    "net_pay_ils",
    "monthly_net_pay_ils",
    "spending_ils",
    "monthly_spending_ils",
    "fire_budget_ils",
    "savings_to_ib_ils",
    "rsu_grant_usd",
    "rsu_grant_shares",
    "rsu_vest_shares",
    "rsu_vest_usd",
    "shares_sold",
    "sale_proceeds_usd",
    "sale_income_ils",
    "espp_shares",
    "espp_bargain_usd",
    "il_equity_tax_ils",
    "nvda_sale_income_tax_ils",
    "ib_sale_capital_tax_ils",
    "nvda_sale_capital_tax_ils",
    "ib_nvda_sale_capital_tax_ils",
    "ib_nvda_sale_tax_ils",
    "us_tax_usd",
    "us_marginal_rate",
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
    "liquid_usd",
    "liquid_ils",
    "real_liquid_ils",
    "after_tax_liquid_ils",
    "real_after_tax_liquid_ils",
    "withdrawal_tax_ils",
    "total_nw_ils",
    "spending_need_ils",
    "monthly_spending_need_ils",
    "gross_withdrawal_ils",
    "monthly_gross_withdrawal_ils",
    "withdrawal_cash_ils",
    "withdrawal_kh_ils",
    "withdrawal_ib_ils",
    "withdrawal_nvda_ils",
    "unfunded_spending_ils",
    "pension_income_ils",
    "side_job_gross_ils",
    "side_job_net_ils",
    "years_of_spending",
    "nvda_pct_of_liquid",
    "withdrawal_rate",
    "fire",
    "shock_ils",
]

LEDGER_EXPLANATIONS = {
    "year": "Calendar year of this row. The first row is the latest IB snapshot year.",
    "kind": "snapshot, projection while working, or retired after the FIRE year.",
    "age": "Age at the end of the year.",
    "fx": "ILS per USD used for this scenario.",
    "cpi_index": "Israeli price index versus the snapshot year. Spending and later tax brackets grow with this.",
    "nvda_price_usd": "NVDA price used at year end for holdings and sales.",
    "raise_rate": "Salary raise applied in this year. Zero after FIRE.",
    "base_salary_ils": "Annual base salary. Zero after FIRE.",
    "gross_salary_ils": "Annual cash gross, matching סך כל התשלומים. Zero after FIRE.",
    "monthly_gross_salary_ils": "Monthly cash gross. Zero after FIRE.",
    "taxable_gross_ils": "Annual ברוטו למס הכנסה, cash gross plus זקיפות. Zero after FIRE.",
    "monthly_taxable_gross_ils": "Monthly ברוטו למס הכנסה. Zero after FIRE.",
    "il_marginal_rate": "While working: Israeli salary marginal rate, 35% then 47%. After FIRE: marginal rate on the employment portion of NVDA sales, including RSU vest value and the ESPP discount. 0 if no NVDA shares were sold. Appreciation and IB gains stay at 25% and do not use this rate.",
    "il_salary_tax_ils": "Israeli income tax plus surtax on salary. After FIRE this is the same tax on side-job wages, and 0 if there is no side job.",
    "bl_health_ils": "Employee Bituach Leumi plus health tax. Health tax is not creditable FTC. After FIRE this is BL and health on side-job wages, and 0 if there is no side job.",
    "employee_pension_ils": "Employee pension contribution. Zero after FIRE.",
    "employee_kh_ils": "Employee hishtalmut contribution. Zero after FIRE.",
    "employer_pension_ils": "Employer pension plus pitzuim deposits. Zero after FIRE.",
    "employer_kh_ils": "Employer hishtalmut deposit up to the ceiling. Zero after FIRE.",
    "espp_contrib_ils": "ESPP payroll contribution. Zero after FIRE.",
    "net_pay_ils": "Annual net salary after tax, BL, health, pension, hishtalmut, and ESPP. Zero after FIRE.",
    "monthly_net_pay_ils": "Monthly net salary. Zero after FIRE.",
    "spending_ils": "Yearly living expenses. Until FIRE this is the parents budget. After FIRE this is the after-move-out FIRE budget.",
    "monthly_spending_ils": "Monthly living expenses for this year.",
    "fire_budget_ils": "After-tax FIRE budget used for the FIRE test, even in working years.",
    "savings_to_ib_ils": "Cash left after spending, Israeli equity tax paid in cash, US tax still owed, and shocks. Deposited to IB. Zero after FIRE.",
    "rsu_grant_usd": "New RSU grant value in this year. Zero after FIRE.",
    "rsu_grant_shares": "New RSU shares granted in this year: grant value divided by the expected NVDA price on the grant date. Zero after FIRE.",
    "rsu_vest_shares": "RSU shares that vest in this year. Zero after FIRE.",
    "rsu_vest_usd": "USD value of RSUs vesting this year. US tax is charged at vest. Zero after FIRE.",
    "shares_sold": "Until FIRE: oldest RSU shares sold to bring US tax after FTC to 0. After FIRE: NVDA shares sold to cover the NVDA share of spending, after cash.",
    "sale_proceeds_usd": "Until FIRE: USD proceeds from RSU sales. After FIRE: NVDA sale proceeds plus IB dollars sold.",
    "sale_income_ils": "Gross shekel proceeds from selling shares or IB holdings this year, before tax. After FIRE this is IB withdrawals plus NVDA sale proceeds. Hishtalmut withdrawals are not included.",
    "espp_shares": "ESPP shares bought this year. Zero after FIRE.",
    "espp_bargain_usd": "ESPP discount versus purchase-date FMV. Zero after FIRE.",
    "il_equity_tax_ils": "Israeli tax on this year's equity events: RSU sales, ESPP sales after FIRE, IB gains after FIRE, and NVDA sales after FIRE. ESPP discount tax is charged at sale, not at purchase. On the income track this also includes Israeli tax at vest.",
    "nvda_sale_income_tax_ils": "Israeli income tax plus surtax on this year's NVDA sales, from RSU vest value and the ESPP discount. Until FIRE this uses the salary marginal rate. After FIRE this uses progressive brackets and credit points. 0 if no NVDA shares were sold.",
    "ib_sale_capital_tax_ils": "Israeli capital-gains tax on this year's IB sales. 25% of the gain. 0 until FIRE, because IB is not sold while working.",
    "nvda_sale_capital_tax_ils": "Israeli capital-gains tax on this year's NVDA sales, RSU or ESPP. 25% of appreciation above vest or purchase-date FMV.",
    "ib_nvda_sale_capital_tax_ils": "Israeli capital-gains tax on this year's IB sales plus NVDA sales.",
    "ib_nvda_sale_tax_ils": "Israeli income tax and capital-gains tax on this year's IB and NVDA sales. After FIRE this matches il_equity_tax_ils.",
    "us_tax_usd": "US federal tax before foreign tax credit.",
    "us_marginal_rate": "US rate on the next dollar of realized income. After FIRE this is usually the long-term capital-gains rate on IB and NVDA gains, or 0 if the standard deduction covers the gain.",
    "ftc_used_usd": "Foreign tax credit used this year. Creditable Israeli tax is income tax, surtax, and Bituach Leumi, plus Israeli equity tax.",
    "us_tax_owed_usd": "US tax still owed after FTC. Until FIRE the sale rule tries to keep this at 0.",
    "ftc_refund_usd": "US tax recovered by carrying unused FTC back one year.",
    "ftc_carry_usd": "Unused FTC carried forward.",
    "ib_usd": "Interactive Brokers balance at year end, in USD.",
    "ib_ils": "Interactive Brokers balance at year end, in ILS.",
    "nvda_shares": "NVDA shares held at year end: vested RSUs plus ESPP. Unvested RSUs are not included.",
    "nvda_usd": "Year-end NVDA holdings times nvda_price_usd.",
    "nvda_ils": "Year-end NVDA holdings in shekels.",
    "kh_ils": "Keren hishtalmut balance at year end.",
    "kh_eligible_ils": "Hishtalmut that can be withdrawn. After the 2031 liquidity year the whole account is eligible. It still counts as liquid even if it is not withdrawn.",
    "pension_ils": "Pension plus pitzuim balance. Not used for FIRE before pension access age.",
    "cash_ils": "Bank cash outside IB.",
    "liquid_usd": "IB plus NVDA plus unlocked hishtalmut plus cash, in USD.",
    "liquid_ils": "Same liquid wealth in shekels, before sale tax.",
    "real_liquid_ils": "liquid_ils restated in snapshot-year shekels.",
    "after_tax_liquid_ils": "Liquid wealth after Israeli tax on selling IB and NVDA. This is the FIRE test.",
    "real_after_tax_liquid_ils": "after_tax_liquid_ils restated in snapshot-year shekels.",
    "withdrawal_tax_ils": "Israeli tax that would be due if IB and NVDA were sold at year end.",
    "total_nw_ils": "Liquid wealth plus locked hishtalmut plus pension.",
    "spending_need_ils": "Spending still to fund after pension income. Pension income is 0 before access age.",
    "monthly_spending_need_ils": "Monthly spending_need_ils.",
    "gross_withdrawal_ils": "Gross amount that must be withdrawn so after-tax cash still covers spending.",
    "monthly_gross_withdrawal_ils": "Monthly gross_withdrawal_ils.",
    "withdrawal_cash_ils": "Cash used for spending after FIRE.",
    "withdrawal_kh_ils": "Hishtalmut withdrawn after FIRE. Used only after cash, IB, and NVDA.",
    "withdrawal_ib_ils": "IB sold after FIRE, in shekels, before tax. After cash, IB and NVDA are sold together using post_fire_nvda_withdraw_share.",
    "withdrawal_nvda_ils": "NVDA sold after FIRE, in shekels, before tax. After cash, IB and NVDA are sold together using post_fire_nvda_withdraw_share.",
    "unfunded_spending_ils": "Spending or US tax that cash, IB, NVDA, and hishtalmut could not cover.",
    "pension_income_ils": "Pension withdrawal used for spending after pension_access_age.",
    "side_job_gross_ils": "Gross pre-tax side-job income after FIRE, in that year's shekels. Zero while working and in the FIRE year. The input post_fire_side_job_gross_ils is today's annual amount and grows with CPI.",
    "side_job_net_ils": "Side-job income after Israeli income tax, surtax, Bituach Leumi, and health tax. This net amount reduces the portfolio withdrawal.",
    "years_of_spending": "after_tax_liquid_ils divided by the FIRE budget.",
    "nvda_pct_of_liquid": "NVDA as a share of pre-tax liquid wealth.",
    "withdrawal_rate": "FIRE withdrawal rate. Default 4%.",
    "fire": "TRUE when after-tax liquid wealth covers the FIRE budget, after pension and after-tax side-job income, divided by the withdrawal rate.",
    "shock_ils": "One-time cash shock from the Shocks sheet.",
}


def _is_percent_header(header: str) -> bool:
    """Percent format only for rate columns. Names like liquid_ils_at_4pct_fire are money."""
    if "ils" in header or "usd" in header:
        return False
    return (
        header.endswith("_pct")
        or "_pct_" in header
        or header.startswith("nvda_pct")
        or header in {"withdrawal_rate", "raise_rate", "il_marginal_rate", "us_marginal_rate"}
    )


def _link_ledger_headers(workbook) -> None:
    """Make each ledger column name jump to its explanation."""
    explain = workbook["Ledger_columns"]
    rows = {explain.cell(row, 1).value: row for row in range(2, explain.max_row + 1)}
    link_font = Font(color="FFFFFF", bold=True, underline="single")
    for name in workbook.sheetnames:
        if not name.startswith("Ledger_"):
            continue
        sheet = workbook[name]
        for cell in sheet[1]:
            header = str(cell.value or "")
            target = rows.get(header)
            if not target:
                continue
            cell.hyperlink = f"#'Ledger_columns'!A{target}"
            cell.font = link_font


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
                elif header in {"year", "age", "fire_year", "fire_age", "input_retirement_age"}:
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
    if facts.kh_balance_ils <= 0 and all(scenario.num("kh_balance_ils") == 0 for scenario in book.scenarios):
        warnings.append(
            "Keren hishtalmut balance is 0. Add a PDF to net_worth/data/kh or type the statement balance on the Hishtalmut sheet."
        )
    if all(scenario.num("pension_balance_ils") == 0 for scenario in book.scenarios):
        warnings.append(
            "Pension balance is 0. Type the statement balance on the Pension sheet."
        )
    spending = annual_spending_today(book.scenarios[0]) if book.scenarios else 0
    monthly = spending / 12.0
    pre_fire = book.scenarios[0].num("pre_fire_monthly_spending_ils", 2500) if book.scenarios else 2500
    creep = book.scenarios[0].num("lifestyle_creep", 0.0) if book.scenarios else 0.0
    warnings.append(
        f"Until FIRE, monthly spending is {pre_fire:,.0f} ILS in the first projection year while living with parents, "
        f"then grows with CPI and lifestyle creep of {creep:.1%}. "
        f"FIRE uses after-tax monthly spending of {monthly:,.0f} ILS ({spending:,.0f} ILS a year) in today's shekels. "
        "Withdrawals are grossed up for Israeli tax on IB gains and NVDA sales. "
        "Change pre_fire_monthly_spending_ils, lifestyle_creep, or monthly_spending_ils on the FIRE sheet and rerun."
    )

    readme_rows = []
    for summary in summaries:
        readme_rows.append(
            {
                "scenario": summary["scenario"],
                "withdrawal_rate": summary["withdrawal_rate"],
                "input_retirement_age": summary["input_retirement_age"],
                "fire_year": summary["fire_year"] if summary["fire_year"] else "not within horizon",
                "fire_age": summary["fire_age"],
                "liquid_ils_at_fire": summary["fire_liquid_ils"],
                "after_tax_liquid_ils_at_fire": summary["fire_after_tax_liquid_ils"],
                "real_liquid_ils_at_fire": summary["fire_real_liquid_ils"],
                "monthly_spending_ils_at_fire": summary["fire_monthly_spending_ils"],
                "monthly_gross_withdrawal_ils_at_fire": summary["fire_monthly_gross_withdrawal_ils"],
                "spending_ils_at_fire": summary["fire_spending_ils"],
                "nvda_pct_at_fire": summary["fire_nvda_pct"],
                "snapshot_liquid_ils": summary["snapshot_liquid_ils"],
                "snapshot_after_tax_liquid_ils": summary["snapshot_after_tax_liquid_ils"],
                "max_pre_fire_monthly_ils_same_fire_year": summary.get("max_pre_fire_monthly_ils_same_fire_year"),
                "max_pre_fire_monthly_ils_delay_one_year": summary.get("max_pre_fire_monthly_ils_delay_one_year"),
                "side_job_gross_ils_to_fire_one_year_earlier": summary.get("side_job_gross_ils_to_fire_one_year_earlier"),
            }
        )
    readme = pd.DataFrame(readme_rows)

    assumptions = book.raw_levers.copy() if book.raw_levers is not None else pd.DataFrame()
    if not assumptions.empty and "lever" in assumptions.columns:
        assumptions = assumptions[~assumptions["lever"].isin({"debt_ils", "early_pension_age", "rsu_share_decline"})]

    chart = _chart_frame(ledger_frame)

    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        readme.to_excel(writer, sheet_name="Readme", index=False)
        pd.DataFrame(
            [{"column": name, "explanation": LEDGER_EXPLANATIONS[name]} for name in LEDGER_COLUMNS if name != "scenario"]
        ).to_excel(writer, sheet_name="Ledger_columns", index=False)
        for scenario in book.scenarios:
            scenario_frame = ledger_frame[ledger_frame["scenario"] == scenario.name].drop(columns=["scenario"])
            scenario_frame.to_excel(writer, sheet_name=f"Ledger_{scenario.name}"[:31], index=False)
        assumptions.to_excel(writer, sheet_name="Assumptions", index=False)
        calibration_frame.to_excel(writer, sheet_name="Calibration", index=False)
        pd.DataFrame({"warning": warnings}).to_excel(writer, sheet_name="Warnings", index=False)
        chart.to_excel(writer, sheet_name="ChartData", index=False)

    workbook = load_workbook(path)
    _write_readme_explanations(workbook["Readme"])
    for name in workbook.sheetnames:
        _format_sheet(workbook[name])
    _link_ledger_headers(workbook)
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
    apply_view(workbook["Ledger_columns"], max_width=110)
    workbook["Ledger_columns"].column_dimensions["A"].width = 34
    workbook["Ledger_columns"].column_dimensions["B"].width = 110
    for row in workbook["Ledger_columns"].iter_rows(min_row=2, min_col=2, max_col=2):
        row[0].alignment = Alignment(wrap_text=True, vertical="top")
        workbook["Ledger_columns"].row_dimensions[row[0].row].height = 36
    for column in range(1, workbook["Readme"].max_column + 1):
        workbook["Readme"].cell(2, column).alignment = Alignment(wrap_text=True, vertical="top")
    workbook["Charts"].column_dimensions["A"].width = 28
    workbook["Charts"]["A38"].alignment = Alignment(wrap_text=True)
    workbook.save(path)


README_EXPLANATIONS = {
    "scenario": "Conservative, base, or optimistic lever set from the inputs workbook.",
    "withdrawal_rate": "Share of after-tax liquid wealth treated as yearly spending at FIRE. Default 4%.",
    "input_retirement_age": "pension_access_age from the inputs workbook. Default 65. Set 60 to start the pension early.",
    "fire_year": "First year after-tax liquid wealth covers that year's after-tax spending divided by the withdrawal rate.",
    "fire_age": "Age at the end of the FIRE year.",
    "liquid_ils_at_fire": "Pre-tax liquid net worth in that year's shekels: IB, NVDA shares, unlocked hishtalmut, and cash.",
    "after_tax_liquid_ils_at_fire": "Liquid net worth after Israeli tax on selling IB and NVDA. This is the FIRE test.",
    "real_liquid_ils_at_fire": "Pre-tax liquid net worth at FIRE, restated in today's shekels.",
    "monthly_spending_ils_at_fire": "After-tax monthly living expenses in the FIRE year, after inflation.",
    "monthly_gross_withdrawal_ils_at_fire": "Monthly amount that must be withdrawn so the after-tax budget is still covered.",
    "spending_ils_at_fire": "After-tax yearly living expenses in the FIRE year, after inflation.",
    "nvda_pct_at_fire": "NVDA shares as a percent of pre-tax liquid wealth in the FIRE year.",
    "snapshot_liquid_ils": "Pre-tax liquid net worth on the latest IB snapshot date, in today's shekels.",
    "snapshot_after_tax_liquid_ils": "Snapshot liquid net worth after Israeli tax on selling IB and NVDA.",
    "max_pre_fire_monthly_ils_same_fire_year": "Highest first-year monthly pre-FIRE spending that still reaches this scenario's FIRE year. Later working years still grow with CPI and lifestyle creep. FIRE is still tested on the after-move-out budget.",
    "max_pre_fire_monthly_ils_delay_one_year": "Highest first-year monthly pre-FIRE spending that delays FIRE by at most one year. Later working years still grow with CPI and lifestyle creep. FIRE is still tested on the after-move-out budget.",
    "side_job_gross_ils_to_fire_one_year_earlier": "Lowest annual gross pre-tax side-job income, in today's shekels, that makes FIRE one year earlier. The income starts after FIRE, grows with CPI, and is taxed as employee wages. Blank if no amount within the search cap does that.",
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
    charts["A38"] = "Charts use the base scenario for the stacked balances, including retirement years after FIRE. The line chart compares every scenario."
    charts["A38"].font = Font(italic=True, color="666666")
