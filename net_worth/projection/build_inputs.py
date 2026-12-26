"""Write projection_inputs.xlsx: topic sheets with one lever column per scenario."""

from __future__ import annotations

from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from projection.excel_view import apply_workbook_view
from projection.load_facts import Facts
from projection.load_scenarios import LEVER_SHEETS, as_float, as_int


HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(color="FFFFFF", bold=True)
NOTE_FONT = Font(italic=True, color="666666")
SCENARIO_COLUMNS = ("conservative", "base", "optimistic")


# lever, unit, note, conservative, base, optimistic
def _lever_groups(facts: Facts) -> list[tuple[str, list[tuple]]]:
    monthly_spending = 12000
    kh_employee = 0.025
    pension_employee = 0.07
    start_year = facts.ib_as_of.year + 1
    return [
        (
            "FIRE",
            [
                ("start_year", "year", "First full projection year. Balances are the latest IB snapshot.", start_year, start_year, start_year),
                ("horizon_end_year", "year", "Last year in the ledger. 2067 is after the default full pension age of 65.", 2067, 2067, 2067),
                ("age_at_end_of_2026", "years", "Used to show age and pension access.", 26, 26, 26),
                ("monthly_spending_ils", "ILS/month", "After-tax monthly living expenses in today's shekels, including rent, after moving out. Used after FIRE. 12,000 is the starting budget. FIRE grosses this up for Israeli tax on IB gains at 25% and on NVDA sales.", monthly_spending, monthly_spending, monthly_spending),
                ("pre_fire_monthly_spending_ils", "ILS/month", "Monthly living expenses while working and living with parents. Default 2,500 is the 2027 amount. Later working years grow it with CPI and lifestyle_creep.", 2500, 2500, 2500),
                ("lifestyle_creep", "fraction", "Yearly spending increase besides inflation. Default 0 means no lifestyle creep. Applies before and after FIRE.", 0, 0, 0),
                ("withdrawal_rate", "fraction", "FIRE rule. After-tax liquid wealth is enough when it covers yearly after-tax spending divided by this rate. Default 4%.", 0.04, 0.04, 0.04),
                ("cash_ils", "ILS", "Bank cash outside IB. Held around 2,000 ILS. Does not earn the ETF return.", 2000, 2000, 2000),
                ("post_fire_nvda_withdraw_share", "fraction", "After FIRE, share of each year's after-tax spending, after cash, that comes from NVDA. The rest comes from IB. Default 0.60 sells both so IB is not drained first. Raise it to sell NVDA faster and lower NVDA concentration. 0 sells IB first, then NVDA. 1 sells NVDA first, then IB. Hishtalmut is still last.", 0.60, 0.60, 0.60),
                ("post_fire_side_job_gross_ils", "ILS/year", "Gross pre-tax income from a side job after FIRE, such as tutoring. Today's annual shekels. Default 0. Later years grow with CPI. Taxed as employee wages: Israeli brackets, credit points, Bituach Leumi, and health tax. After-tax net reduces the portfolio withdrawal. The FIRE test also counts this income.", 0, 0, 0),
            ],
        ),
        (
            "Inflation_FX",
            [
                ("cpi", "fraction", "Israeli CPI. Grows spending and, after the freeze year, tax brackets.", 0.03, 0.025, 0.02),
                ("us_cpi", "fraction", "Inflates US brackets and the standard deduction after 2026.", 0.025, 0.025, 0.025),
                ("fx_ils_per_usd", "ILS per USD", "Constant rate for the whole scenario. Higher means a stronger dollar, which raises the shekel value of IB and NVDA. Snapshot rate is on the Facts sheet.", 3.20, 3.50, 3.70),
            ],
        ),
        (
            "IB",
            [
                ("ib_nominal_return", "fraction", "Blended ETF total return, dividends reinvested.", 0.05, 0.07, 0.09),
                ("ib_tax_drag", "fraction", "Annual tax haircut on the IB return. ETF tax lots are not modeled one by one. 0.004 means a 7% return is counted as 6.6%.", 0.005, 0.004, 0.003),
            ],
        ),
        (
            "NVDA",
            [
                ("nvda_price_usd", "USD", "NVDA price on the snapshot date. Later prices follow nvda_cagr unless NVDA_prices has a year-end override.", facts.nvda_price_usd, facts.nvda_price_usd, facts.nvda_price_usd),
                ("nvda_cagr", "fraction", "Default annual NVDA price change. A filled year on NVDA_prices replaces that year's ending price.", 0.00, 0.08, 0.15),
                ("rsu_grant_price_usd", "USD", "Optional. If set, new RSU share counts use this grant price instead of the CAGR path price on the grant date. Blank uses the path.", "", "", ""),
            ],
        ),
        (
            "Salary",
            [
                ("monthly_base_ils", "ILS", "Latest focal monthly base. Prefill is the current FY base. FY27 runs Dec 2026 through Feb 2028.", facts.focal_base_ils, facts.focal_base_ils, facts.focal_base_ils),
                ("meals_allowance_ils", "ILS/month", "Cash meal line on the payslip, ארוחות גלובליים. Latest payslip is 850.", 850, 850, 850),
                ("transport_ils", "ILS/month", "Cash travel line. Latest November payslip is 46. Other months vary with office days.", 46, 46, 46),
                ("meal_shovi_ils", "ILS/month", "Imputed net meal value, שווי כסף נטו / גילום הסעדה. Default is the 2026 average excluding gifts. This amount is grossed up.", 399, 399, 399),
                ("insurance_shovi_ils", "ILS/month", "Collective insurance imputation, ש.ביטוח קולקטיב. Latest payslip is about 117.", 117.36, 117.36, 117.36),
                ("annual_raise", "fraction", "Most recent focal raise. The next FY applies this rate after one decay step. 10% with a 10% decay becomes 9% in March 2028.", 0.10, 0.10, 0.10),
                ("raise_decay", "fraction", "Each later FY the raise rate falls by this fraction, then stops at raise_floor.", 0.15, 0.10, 0.05),
                ("raise_floor", "fraction", "Minimum FY salary increase.", 0.05, 0.05, 0.05),
            ],
        ),
        (
            "ESPP",
            [
                ("espp_pct_of_base", "fraction", "ESPP contribution as a share of base salary. Same in every scenario. Starts at 10% and is not increased.", 0.10, 0.10, 0.10),
                ("espp_pct_future", "fraction", "Optional lower ESPP rate. Blank means the rate stays at espp_pct_of_base. A higher value is ignored.", "", "", ""),
                ("espp_change_year", "year", "Year espp_pct_future starts. Blank means no change.", "", "", ""),
                ("espp_discount", "fraction", "NVIDIA ESPP discount.", 0.15, 0.15, 0.15),
                ("espp_lookback", "yes/no", "Purchase price uses the lower of the lookback price and the purchase-date price.", "yes", "yes", "yes"),
            ],
        ),
        (
            "RSU",
            [
                ("annual_new_rsu_grant_usd", "USD", "Grant value for awards not already in the equity workbook. FY27 is now in the Schwab export. Later years grow from this value.", 60000, 91000, 130000),
                ("rsu_grant_value_growth", "fraction", "Grant value from rsu_grant_growth_start_fy onward is the previous year times 1 plus this rate. 10% means 1.1 times.", 0.10, 0.10, 0.10),
                ("rsu_grant_growth_start_fy", "year", "First fiscal year whose grant value grows. Default 2028.", 2028, 2028, 2028),
                ("new_grant_month", "month", "Month a later FY grant is awarded. Default 3. FY27 is the December 2026 exception.", 3, 3, 3),
                ("first_new_grant_year", "year", "First later FY grant year. Default 2028. FY27 awards already in the Schwab export are not modeled again.", 2028, 2028, 2028),
                ("new_grant_vest_count", "count", "Quarterly tranches. Existing NVIDIA grants in the export use 16.", 16, 16, 16),
                ("rsu_sale_rule", "text", "ftc_zero: until FIRE, sell the fewest oldest RSU shares that bring US tax after FTC to 0. fraction: sell rsu_annual_sale_fraction each working year.", "ftc_zero", "ftc_zero", "ftc_zero"),
                ("rsu_annual_sale_fraction", "fraction", "Used only when rsu_sale_rule is fraction. Share of RSU lots sold at each year end, oldest first. ESPP stays held until FIRE.", 0.20, 0.10, 0.05),
                ("section_102_track", "text", "NVIDIA Israel uses Section 102. capital: Israeli tax at sale, employment portion at the marginal rate and later gain at 25%. income: Israeli tax at vest, then 25% on later gain. Default is capital track.", "capital", "capital", "capital"),
            ],
        ),
        (
            "IL_tax",
            [
                ("il_marginal_rate_before_switch", "fraction", "Israeli marginal income-tax rate through 2027. Also used for the employment portion of an RSU sale on the capital track.", 0.35, 0.35, 0.35),
                ("il_marginal_switch_year", "year", "First year the later marginal rate applies. Default 2028.", 2028, 2028, 2028),
                ("il_marginal_rate_from_switch", "fraction", "Israeli marginal income-tax rate from the switch year until FIRE. Also used for the employment portion of an RSU sale on the capital track.", 0.47, 0.47, 0.47),
                ("il_cgt_rate", "fraction", "Israeli capital-gains rate on appreciation after vest or ESPP purchase.", 0.25, 0.25, 0.25),
                ("il_espp_discount_rate", "fraction", "Unused while ESPP is held on the Section 102 trustee track. The discount is employment income at sale, taxed at the salary rate while working and on progressive brackets after FIRE.", 0.35, 0.35, 0.35),
                ("il_credit_points", "points", "Resident credit points. Default 2.75 for a woman. Edit to match Form 101.", 2.75, 2.75, 2.75),
                ("il_credit_point_ils", "ILS/year", "2026 value is 2,904. Frozen through 2027.", 2904, 2904, 2904),
                ("il_pension_credit_rate", "fraction", "Credit on employee pension contributions.", 0.35, 0.35, 0.35),
                ("il_surtax_rate", "fraction", "Mas yesef on income above the threshold.", 0.03, 0.03, 0.03),
                ("il_surtax_threshold_ils", "ILS", "2026 surtax threshold.", 721560, 721560, 721560),
                ("il_brackets_frozen_through", "year", "Israeli brackets stay at the 2026 table through this year.", 2027, 2027, 2027),
                ("bl_reduced_threshold_monthly_ils", "ILS/month", "2026 reduced-rate ceiling: 60% of the average wage. Employee BL and health tax use the reduced rates up to this monthly wage.", 7703, 7703, 7703),
                ("bl_ceiling_monthly_ils", "ILS/month", "2026 maximum monthly income subject to BL and health tax. Wage above this is exempt.", 51910, 51910, 51910),
                ("bl_reduced_rate", "fraction", "Employee Bituach Leumi rate on wage up to the reduced threshold.", 0.0104, 0.0104, 0.0104),
                ("bl_full_rate", "fraction", "Employee Bituach Leumi rate on wage above the reduced threshold, up to the ceiling.", 0.07, 0.07, 0.07),
                ("health_reduced_rate", "fraction", "Employee health-tax rate on wage up to the reduced threshold.", 0.0323, 0.0323, 0.0323),
                ("health_full_rate", "fraction", "Employee health-tax rate on wage above the reduced threshold, up to the ceiling.", 0.0517, 0.0517, 0.0517),
            ],
        ),
        (
            "US_tax",
            [
                ("us_standard_deduction", "USD", "2026 single standard deduction. Filing status is single.", 16100, 16100, 16100),
                ("us_niit_rate", "fraction", "Net investment income tax on long-term gains.", 0.038, 0.038, 0.038),
                ("us_niit_threshold_usd", "USD", "Single NIIT threshold.", 200000, 200000, 200000),
                ("ftc_enabled", "yes/no", "Credit Israeli income tax, surtax, and Bituach Leumi against US tax. Health tax is not creditable. Carryforward 10 years and carryback 1 year.", "yes", "yes", "yes"),
                ("ftc_carry_years", "years", "US foreign-tax-credit carryforward.", 10, 10, 10),
                ("opening_ftc_carry_usd", "USD", "Unused FTC already generated before the projection. Leave 0 unless a prior US return shows a carryover.", 0, 0, 0),
            ],
        ),
        (
            "Hishtalmut",
            [
                ("kh_balance_ils", "ILS", "Fallback keren hishtalmut balance if no PDF is in net_worth/data/kh. When a PDF is present, the projection uses the newest report.", facts.kh_balance_ils, facts.kh_balance_ils, facts.kh_balance_ils),
                ("kh_employee_rate", "fraction", "Employee hishtalmut, share of salary up to kh_salary_ceiling_ils. Payslip rate is 2.5%.", kh_employee, kh_employee, kh_employee),
                ("kh_employer_rate", "fraction", "Employer hishtalmut. Deposited up to the ceiling; salary above the ceiling is paid as cash.", 0.075, 0.075, 0.075),
                ("kh_salary_ceiling_ils", "ILS/month", "2026 keren hishtalmut salary ceiling. Frozen with the tax brackets, then inflated.", 15712, 15712, 15712),
                ("kh_return", "fraction", "Annual return inside the fund.", 0.05, 0.06, 0.07),
                ("kh_lock_years", "years", "Years before a deposit vintage can be withdrawn.", 6, 6, 6),
                ("kh_existing_unlock_year", "year", "Year the hishtalmut account becomes withdrawable. After this year the whole account is liquid, including later deposits.", facts.kh_liquidity_date.year if facts.kh_liquidity_date else start_year + 6, facts.kh_liquidity_date.year if facts.kh_liquidity_date else start_year + 6, facts.kh_liquidity_date.year if facts.kh_liquidity_date else start_year + 6),
                ("kh_withdraw_when_eligible", "yes/no", "If yes, eligible hishtalmut moves into IB. If no, it stays in the fund but counts as liquid once unlocked. After FIRE, spending uses cash, then IB and NVDA together, before hishtalmut.", "no", "no", "no"),
            ],
        ),
        (
            "Pension",
            [
                ("pension_balance_ils", "ILS", "Current pension + pitzuim balance. Not in the repo; type the statement balance.", 0, 0, 0),
                ("pension_employee_rate", "fraction", "Employee pension. Payslip rate is 7% of base, split across the main and complementary funds.", pension_employee, pension_employee, pension_employee),
                ("pension_employer_rate", "fraction", "Employer pension tagmulim. Payslip rate is 6.5% of base.", 0.065, 0.065, 0.065),
                ("pension_severance_rate", "fraction", "Employer pitzuim. Payslip rate is 8.33% of base.", 0.0833, 0.0833, 0.0833),
                ("pension_salary_ceiling_ils", "ILS/month", "2026 ceiling for tax-exempt employer pension deposits. 2.5 times the average wage.", 34423, 34423, 34423),
                ("pension_exempt_rate", "fraction", "Maximum employer pension rate that stays tax-exempt, including disability.", 0.075, 0.075, 0.075),
                ("severance_salary_ceiling_ils", "ILS/month", "2026 salary ceiling for tax-exempt severance deposits.", 45600, 45600, 45600),
                ("pension_return", "fraction", "Annual return inside the pension.", 0.04, 0.05, 0.06),
                ("pension_access_age", "years", "Age you plan to start the pension. Default 65. Earliest legal start is 60; the pension is then reduced.", 65, 65, 65),
                ("full_pension_age", "years", "Age with no early-retirement reduction. Default 65 for a woman born in 1970 or later.", 65, 65, 65),
                ("pension_early_reduction_per_year", "fraction", "Pension haircut for each year pension_access_age is before full_pension_age. 6% a year means starting at 60 cuts the pension by 30%.", 0.06, 0.06, 0.06),
            ],
        ),
    ]


IL_BRACKETS = [
    (84120, 0.10),
    (120720, 0.14),
    (228000, 0.20),
    (301200, 0.31),
    (560280, 0.35),
    (None, 0.47),
]

US_BRACKETS = [
    (12400, 0.10),
    (50400, 0.12),
    (105700, 0.22),
    (201775, 0.24),
    (256225, 0.32),
    (640600, 0.35),
    (None, 0.37),
]


def _style_header(sheet, columns: int) -> None:
    for col in range(1, columns + 1):
        cell = sheet.cell(1, col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.row_dimensions[1].height = 22


def _widths(sheet, widths: list[int]) -> None:
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width


def _blank(value) -> bool:
    return value is None or (isinstance(value, float) and pd.isna(value)) or str(value).strip() == ""


def _cell_value(value):
    return None if _blank(value) else value


def _existing_tables(path: Path) -> dict:
    if not path.exists():
        return {}
    excel = pd.ExcelFile(path)
    tables = {"sheets": set(excel.sheet_names), "levers": {}}
    lever_sheets = [name for name in ("Scenarios", *LEVER_SHEETS) if name in excel.sheet_names]
    for sheet in lever_sheets:
        frame = pd.read_excel(path, sheet_name=sheet)
        if "lever" not in frame.columns:
            continue
        for _, row in frame.iterrows():
            key = str(row["lever"]).strip()
            if not key or key == "nan":
                continue
            tables["levers"][key] = {
                name: _cell_value(row[name]) for name in SCENARIO_COLUMNS if name in frame.columns
            }
    for sheet in ("IL_brackets", "US_brackets", "US_ltcg", "Shocks", "NVDA_prices"):
        if sheet in excel.sheet_names:
            tables[sheet] = pd.read_excel(path, sheet_name=sheet)
    return tables


def _overlay_row(row: tuple, existing: dict) -> list:
    values = list(row)
    saved = existing.get(row[0])
    if not saved:
        return values
    for index, name in enumerate(SCENARIO_COLUMNS, start=3):
        if name in saved:
            values[index] = "" if saved[name] is None else saved[name]
    return values


def _write_lever_sheet(book: Workbook, title: str, rows: list[tuple], existing: dict) -> None:
    sheet = book.create_sheet(title)
    sheet.append(["lever", "unit", "notes", *SCENARIO_COLUMNS])
    for row in rows:
        sheet.append(_overlay_row(row, existing))
    _style_header(sheet, 6)
    _widths(sheet, [34, 16, 88, 16, 16, 16])
    for row in sheet.iter_rows(min_row=2, min_col=3, max_col=3):
        row[0].font = NOTE_FONT
        row[0].alignment = Alignment(wrap_text=True)
    sheet.auto_filter.ref = None
    for excel_row in range(2, sheet.max_row + 1):
        lever = sheet.cell(excel_row, 1).value
        unit = sheet.cell(excel_row, 2).value
        if unit == "fraction":
            for col in range(4, 7):
                sheet.cell(excel_row, col).number_format = "0.00%"
        if lever == "section_102_track":
            track = DataValidation(type="list", formula1='"capital,income"', allow_blank=False)
            sheet.add_data_validation(track)
            track.add(f"D{excel_row}:F{excel_row}")
        if lever == "rsu_sale_rule":
            rule = DataValidation(type="list", formula1='"ftc_zero,fraction"', allow_blank=False)
            sheet.add_data_validation(rule)
            rule.add(f"D{excel_row}:F{excel_row}")
        if unit == "yes/no":
            flag = DataValidation(type="list", formula1='"yes,no"', allow_blank=False)
            sheet.add_data_validation(flag)
            flag.add(f"D{excel_row}:F{excel_row}")


def write_inputs(path: Path, facts: Facts, preserve_existing: bool = False) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    existing = _existing_tables(path) if preserve_existing else {}
    lever_values = existing.get("levers", {})
    book = Workbook()
    book.remove(book.active)

    groups = _lever_groups(facts)
    if [name for name, _ in groups] != list(LEVER_SHEETS):
        raise ValueError("Lever sheet order does not match LEVER_SHEETS")
    for title, rows in groups:
        _write_lever_sheet(book, title, rows, lever_values)

    il = book.create_sheet("IL_brackets")
    il.append(["upper_ils", "rate", "notes"])
    saved_il = existing.get("IL_brackets")
    if saved_il is not None and not saved_il.empty:
        for _, row in saved_il.iterrows():
            il.append([_cell_value(row.get("upper_ils")), _cell_value(row.get("rate")), _cell_value(row.get("notes")) or ""])
    else:
        il.append([84120, 0.10, "2026 annual brackets for employment income. Last row has a blank upper bound."])
        for upper, rate in IL_BRACKETS[1:]:
            il.append([upper, rate, ""])
    _style_header(il, 3)
    _widths(il, [16, 12, 78])

    us = book.create_sheet("US_brackets")
    us.append(["upper_usd", "rate", "notes"])
    saved_us = existing.get("US_brackets")
    if saved_us is not None and not saved_us.empty:
        for _, row in saved_us.iterrows():
            us.append([_cell_value(row.get("upper_usd")), _cell_value(row.get("rate")), _cell_value(row.get("notes")) or ""])
    else:
        us.append([12400, 0.10, "2026 single ordinary brackets. Last row has a blank upper bound."])
        for upper, rate in US_BRACKETS[1:]:
            us.append([upper, rate, ""])
    _style_header(us, 3)
    _widths(us, [16, 12, 78])

    ltcg = book.create_sheet("US_ltcg")
    ltcg.append(["name", "value", "notes"])
    saved_ltcg = existing.get("US_ltcg")
    if saved_ltcg is not None and not saved_ltcg.empty:
        for _, row in saved_ltcg.iterrows():
            ltcg.append([_cell_value(row.get("name")), _cell_value(row.get("value")), _cell_value(row.get("notes")) or ""])
    else:
        ltcg.append(["zero_rate_cap_usd", 49450, "2026 single: taxable income at or below this keeps long-term gains at 0%."])
        ltcg.append(["fifteen_rate_cap_usd", 545500, "2026 single: 15% long-term rate applies up to this taxable-income cap. Above it, 20%."])
    _style_header(ltcg, 3)
    _widths(ltcg, [28, 14, 88])

    shocks = book.create_sheet("Shocks")
    shocks.append(["year", "amount_ils", "note"])
    saved_shocks = existing.get("Shocks")
    wrote_shock = False
    if saved_shocks is not None:
        for _, row in saved_shocks.iterrows():
            year = as_int(row.get("year"))
            amount = as_float(row.get("amount_ils"))
            note = "" if _blank(row.get("note")) else str(row.get("note"))
            if year is None and amount is None and not note:
                continue
            shocks.append([year, amount, note])
            wrote_shock = True
    if not wrote_shock:
        shocks.append([None, None, "Positive amount is cash leaving IB that year, for example a down payment. One row per shock. Leave empty if none."])
    _style_header(shocks, 3)
    _widths(shocks, [12, 16, 88])

    start_year = facts.ib_as_of.year + 1
    prices = book.create_sheet("NVDA_prices")
    prices.append(["year", "conservative", "base", "optimistic", "notes"])
    saved_prices = existing.get("NVDA_prices")
    saved_by_year = {}
    if saved_prices is not None:
        for _, row in saved_prices.iterrows():
            year = as_int(row.get("year"))
            if year is None:
                continue
            saved_by_year[year] = row
    years = list(range(start_year, start_year + 15))
    for year in saved_by_year:
        if year not in years:
            years.append(year)
    years.sort()
    default_note = (
        "Optional year-end NVDA price. Blank means that year follows nvda_cagr from the previous price. "
        "Grants, ESPP purchases, vests, and sales use the price on their own date, interpolated through the year."
    )
    for index, year in enumerate(years):
        saved = saved_by_year.get(year)
        if saved is None:
            prices.append([year, None, None, None, default_note if index == 0 else ""])
            continue
        note = default_note if index == 0 and _blank(saved.get("notes")) else ("" if _blank(saved.get("notes")) else str(saved.get("notes")))
        prices.append([
            year,
            _cell_value(saved.get("conservative")),
            _cell_value(saved.get("base")),
            _cell_value(saved.get("optimistic")),
            note,
        ])
    _style_header(prices, 5)
    _widths(prices, [12, 16, 16, 16, 88])

    facts_sheet = book.create_sheet("Facts")
    facts_sheet.append(["fact", "value", "notes"])
    fact_rows = [
        ("ib_as_of", facts.ib_as_of.isoformat(), "Latest Sum of Accounts row. The engine reloads this; editing the cell does nothing."),
        ("ib_usd", round(facts.ib_usd, 2), "Net liquidation, USD."),
        ("ib_ils", round(facts.ib_ils, 2), "Net liquidation, ILS, at the snapshot FX."),
        ("ib_fx", facts.ib_fx, "ILS per USD on the snapshot."),
        ("equity_as_of", facts.equity_as_of.isoformat(), "Schwab export date from the equity notes sheet."),
        ("nvda_price_usd", facts.nvda_price_usd, "Implied price on the equity summary."),
        ("held_rsu_and_espp_shares", facts.held_shares, "Includes catch-up vests after the equity export."),
        ("future_vest_shares", sum(v.shares for v in facts.future_vests), "Unvested shares with a vest date after the IB snapshot."),
        ("salary_month", f"{facts.salary_year}-{facts.salary_month:02d}", "Latest salary row. The engine reads the sheet, not this label."),
        ("monthly_base_ils", facts.monthly_base_ils, "Latest salary-sheet base."),
        ("monthly_gross_ils", round(facts.monthly_gross_ils, 2), "Latest salary-sheet gross."),
        ("monthly_net_ils", round(facts.monthly_net_ils, 2), "Latest net salary."),
        ("monthly_to_ib_ils", facts.monthly_to_ib_ils, "Latest transfer to IB. The projection derives savings; this is the check."),
        ("observed_annual_spending_ils", round(facts.observed_annual_spending_ils, 2), "12 * (net - To IB) while living with parents. Used only for the payslip savings check, not for FIRE."),
        ("focal_base_ils", facts.focal_base_ils, "Latest focal base. FY27 pay starts Dec 2026 and runs through Feb 2028."),
        ("focal_fy", facts.focal_fy, "Fiscal year of the latest focal row."),
        ("focal_window", "" if facts.focal_start is None else f"{facts.focal_start.isoformat()} to {facts.focal_end.isoformat()}", "Pay start and end of the latest focal. Later FYs default to March through February."),
        ("employee_benefits_rate", round(facts.employee_benefits_rate, 5), "Payslip residual / base. Latest residual is 7% pension plus 2.5% hishtalmut on the KH ceiling."),
    ]
    for row in fact_rows:
        facts_sheet.append(list(row))
    _style_header(facts_sheet, 3)
    _widths(facts_sheet, [36, 22, 88])

    notes = book.create_sheet("Notes")
    notes.append(["topic", "detail"])
    for topic, detail in [
        ("how_to_run", "python net_worth/project_net_worth.py. Edit net_worth/data/projection_inputs.xlsx. Put Schwab downloads in net_worth/data/schwab and hishtalmut PDFs in net_worth/data/kh. Each run uses the newest file in each folder, then saves timestamped input and output workbooks, plus a copy of that Schwab export, under net_worth/data/YYYY/MM/DD/."),
        ("rebuild_inputs", "python net_worth/project_net_worth.py --init-inputs   overwrites this workbook from the latest facts. Copy lever edits first."),
        ("what_the_engine_reads", "Balances come from shared_data/account_info.xlsx. The newest Schwab export in net_worth/data/schwab is converted to equity_awards.xlsx. The newest hishtalmut PDF in net_worth/data/kh supplies the KH balance and liquidity date. Salary comes from net_worth/data/Salary.xlsx. This file supplies levers, brackets, and shocks. Each lever sheet is one topic; edit the conservative, base, and optimistic columns."),
        ("fire_definition", "FIRE is tested on after-tax liquid wealth: IB after 25% tax on gains, NVDA after sale tax, unlocked hishtalmut, and cash. Unvested RSUs are not wealth. Pension is not liquid before pension_access_age. The withdrawal_rate lever defaults to 4%. fire_age is the FIRE age. input_retirement_age is pension_access_age. Pension withdrawals cannot start before 60. The FIRE year is still a working year. After it, the ledger continues in retirement. Each scenario has its own Ledger sheet."),
        ("spending", "Until FIRE, spending is pre_fire_monthly_spending_ils, default 2,500 ILS a month in the first projection year while living with parents. Later working years grow that amount with CPI and lifestyle_creep. lifestyle_creep defaults to 0. FIRE is still tested on monthly_spending_ils, the after-tax budget after moving out, starting at 12,000. After FIRE, salary stops and each year withdraws only the minimum needed to cover that FIRE budget after tax. Cash is used first. Then IB and NVDA are sold together: post_fire_nvda_withdraw_share of the remaining after-tax need comes from NVDA and the rest from IB. Default 0.60. Hishtalmut is last."),
        ("salary_fy", "Salary follows the focal sheet start and end months. FY27 is Dec 2026 through Feb 2028. From FY28, pay starts in March and ends the next February. A calendar year that crosses February and March uses both bases. The next raise is March 2028, not January 2027."),
        ("salary_gross", "Monthly cash gross is סך כל התשלומים: raised base + meals 850 + travel + keren hishtalmut paid above the ceiling + גילום of the meal שווי. ברוטו למס הכנסה adds זקיפות: meal שווי, collective insurance, and employer pension or severance deposits above the exempt cap. Net pay subtracts income tax, BL, health tax, employee pension, employee hishtalmut, and ESPP."),
        ("rsu_grants", "Awards already in the Schwab export, including FY27, use those vest schedules. Later grants start from annual_new_rsu_grant_usd. From 2028, grant value is 1.1 times the previous year. Granted shares equal that year's grant value divided by the expected NVDA price on the grant date, from nvda_cagr or an NVDA_prices override."),
        ("after_fire", "Retirement years use kind=retired. NVIDIA salary, ESPP, new grants, and unvested RSUs stop. RSU vest value and the ESPP discount are employment income at sale and use progressive Israeli brackets, not the 47% working rate. Appreciation above vest or purchase-date FMV stays at 25%. IB gains stay at 25%. post_fire_side_job_gross_ils is optional gross income from other work after FIRE, default 0. After Israeli tax and BL it reduces withdrawals, and the FIRE test counts that net income."),
        ("retirement_age", "pension_access_age defaults to 65. Set it to 60 to start the pension early, with pension_early_reduction_per_year applied for each year before full_pension_age. fire_age is when liquid wealth can fund spending."),
        ("missing_balances", "Hishtalmut balance and liquidity date are read from the newest PDF in net_worth/data/kh. Pension still starts at 0 until a pension statement is added. Contributions still accrue."),
        ("bl_health", "Employee Bituach Leumi and health tax use the 2026 two-tier rates, not the latest payslip effective rate. Reduced rates apply up to 7,703 ILS a month; full rates apply above that up to 51,910. Thresholds inflate with CPI after the freeze year."),
        ("tax", "US filing status is single. US tax is charged when RSUs vest. Creditable FTC is Israeli income tax, surtax, and Bituach Leumi. Health tax is not creditable. Until FIRE, RSU sales are the minimum needed to use FTC and bring US tax to 0. Israeli RSU tax follows section_102_track. ESPP is on the Section 102 trustee track: no Israeli tax at purchase, and at sale after 24 months the discount is employment income while later appreciation is 25% capital gain. Foreign tax credit can carry forward 10 years and back 1 year. This is a planning approximation, not a filing."),
        ("not_advice", "Rates and credit points are inputs. NVIDIA Israel uses Section 102; the default is the capital track. Confirm the trustee report and a tax advisor before filing."),
    ]:
        notes.append([topic, detail])
    _style_header(notes, 2)
    _widths(notes, [24, 120])

    apply_workbook_view(book)
    book.save(path)
