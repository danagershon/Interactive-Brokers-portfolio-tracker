"""Write projection_inputs.xlsx: one lever column per scenario, plus tax tables."""

from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from projection.excel_view import apply_workbook_view
from projection.load_facts import Facts


HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(color="FFFFFF", bold=True)
NOTE_FONT = Font(italic=True, color="666666")


# lever, unit, note, conservative, base, optimistic
def _lever_rows(facts: Facts) -> list[tuple]:
    monthly_spending = 12000
    kh_employee = 0.025
    pension_employee = max(0.0, facts.employee_benefits_rate - kh_employee)
    bl_rate = (
        facts.monthly_bl_health_ils / facts.monthly_gross_ils if facts.monthly_gross_ils else 0.0
    )
    start_year = facts.ib_as_of.year + 1
    return [
        ("start_year", "year", "First full projection year. Balances are the latest IB snapshot.", start_year, start_year, start_year),
        ("horizon_end_year", "year", "Last year in the ledger. 2067 is the year age reaches the default pension access age.", 2067, 2067, 2067),
        ("age_at_end_of_2026", "years", "Used to show age and pension access.", 26, 26, 26),
        ("monthly_spending_ils", "ILS/month", "Monthly living expenses in today's shekels, including rent, after moving out. 12,000 is the starting budget. The engine multiplies by 12 and grows it with CPI.", monthly_spending, monthly_spending, monthly_spending),
        ("withdrawal_rate", "fraction", "FIRE rule. Liquid wealth is enough when it covers yearly spending divided by this rate. Default 4%.", 0.04, 0.04, 0.04),
        ("cpi", "fraction", "Israeli CPI. Grows spending and, after the freeze year, tax brackets.", 0.03, 0.025, 0.02),
        ("us_cpi", "fraction", "Inflates US brackets and the standard deduction after 2026.", 0.025, 0.025, 0.025),
        ("fx_ils_per_usd", "ILS per USD", "Constant rate for the whole scenario. Snapshot rate is on the Facts sheet.", 3.70, round(facts.ib_fx, 3), 3.00),
        ("ib_nominal_return", "fraction", "Blended ETF total return, dividends reinvested.", 0.05, 0.07, 0.09),
        ("ib_tax_drag", "fraction", "Annual tax haircut on the IB return. ETF tax lots are not modeled one by one. 0.004 means a 7% return is counted as 6.6%.", 0.005, 0.004, 0.003),
        ("nvda_price_usd", "USD", "NVDA price on the snapshot date. Later prices follow nvda_cagr unless NVDA_prices has a year-end override.", facts.nvda_price_usd, facts.nvda_price_usd, facts.nvda_price_usd),
        ("nvda_cagr", "fraction", "Default annual NVDA price change. A filled year on NVDA_prices replaces that year's ending price.", 0.00, 0.08, 0.15),
        ("rsu_grant_price_usd", "USD", "Optional. If set, new RSU share counts use this grant price instead of the path price on the grant date. Blank uses the path.", "", "", ""),
        ("monthly_base_ils", "ILS", "Monthly base at the start of start_year. Prefill is the latest focal base.", facts.focal_base_ils, facts.focal_base_ils, facts.focal_base_ils),
        ("gross_to_base_ratio", "ratio", "Gross pay / base pay, from the latest salary month.", round(facts.gross_to_base_ratio, 4), round(facts.gross_to_base_ratio, 4), round(facts.gross_to_base_ratio, 4)),
        ("annual_raise", "fraction", "Most recent raise. The first projection year applies this rate after one decay step. 10% with a 10% decay becomes 9%.", 0.10, 0.10, 0.10),
        ("raise_decay", "fraction", "Each year the raise rate falls by this fraction, then stops at raise_floor.", 0.15, 0.10, 0.05),
        ("raise_floor", "fraction", "Minimum yearly salary increase.", 0.05, 0.05, 0.05),
        ("espp_pct_of_base", "fraction", "ESPP contribution as a share of base salary. Same in every scenario. Starts at 10% and is not increased.", 0.10, 0.10, 0.10),
        ("espp_pct_future", "fraction", "Optional lower ESPP rate. Blank means the rate stays at espp_pct_of_base. A higher value is ignored.", "", "", ""),
        ("espp_change_year", "year", "Year espp_pct_future starts. Blank means no change.", "", "", ""),
        ("espp_discount", "fraction", "NVIDIA ESPP discount.", 0.15, 0.15, 0.15),
        ("espp_lookback", "yes/no", "Purchase price uses the lower of the lookback price and the purchase-date price.", "yes", "yes", "yes"),
        ("annual_new_rsu_grant_usd", "USD", "Grant value for awards not already in the equity workbook. The Dec 2026 focal row is not in the Schwab export.", 60000, 91000, 130000),
        ("new_grant_month", "month", "Month a new grant is awarded.", 12, 12, 12),
        ("first_new_grant_year", "year", "Set to 2026 to also schedule a December 2026 grant that is missing from the export.", 2027, 2027, 2027),
        ("new_grant_vest_count", "count", "Quarterly tranches. Existing NVIDIA grants in the export use 16.", 16, 16, 16),
        ("rsu_annual_sale_fraction", "fraction", "Share of RSU lots sold at each year end, oldest first. ESPP is never sold in this projection. Sale proceeds go to IB. Israeli tax on the sale can credit US vest tax.", 0.20, 0.10, 0.05),
        ("section_102_track", "text", "capital: Israeli tax at sale. income: Israeli tax at vest, then 25% on later gain. Confirm with the trustee.", "capital", "capital", "capital"),
        ("il_rsu_ordinary_rate", "fraction", "Israeli rate on the employment portion of an RSU sale under the capital track. Edit to the trustee withholding rate.", 0.47, 0.47, 0.47),
        ("il_cgt_rate", "fraction", "Israeli capital-gains rate on appreciation after vest or ESPP purchase.", 0.25, 0.25, 0.25),
        ("il_espp_discount_rate", "fraction", "Israeli rate on the ESPP discount, charged at purchase.", 0.35, 0.35, 0.35),
        ("il_credit_points", "points", "Resident credit points. 2.25 is the usual figure for a man; 2.75 for a woman. Edit to match Form 101.", 2.25, 2.25, 2.25),
        ("il_credit_point_ils", "ILS/year", "2026 value is 2,904. Frozen through 2027.", 2904, 2904, 2904),
        ("il_pension_credit_rate", "fraction", "Credit on employee pension contributions.", 0.35, 0.35, 0.35),
        ("il_surtax_rate", "fraction", "Mas yesef on income above the threshold.", 0.03, 0.03, 0.03),
        ("il_surtax_threshold_ils", "ILS", "2026 surtax threshold.", 721560, 721560, 721560),
        ("il_brackets_frozen_through", "year", "Israeli brackets stay at the 2026 table through this year.", 2027, 2027, 2027),
        ("bl_health_rate", "fraction", "Bituach Leumi + health tax / gross, from the latest salary month.", round(bl_rate, 5), round(bl_rate, 5), round(bl_rate, 5)),
        ("bl_health_annual_ceiling_ils", "ILS", "Annual gross above this does not increase BL + health tax. Edit if the ceiling changes.", 588360, 588360, 588360),
        ("us_standard_deduction", "USD", "2026 single standard deduction.", 16100, 16100, 16100),
        ("us_niit_rate", "fraction", "Net investment income tax on long-term gains.", 0.038, 0.038, 0.038),
        ("us_niit_threshold_usd", "USD", "Single NIIT threshold.", 200000, 200000, 200000),
        ("ftc_enabled", "yes/no", "Credit Israeli tax against US tax, with a 10-year carryforward and a 1-year carryback.", "yes", "yes", "yes"),
        ("ftc_carry_years", "years", "US foreign-tax-credit carryforward.", 10, 10, 10),
        ("opening_ftc_carry_usd", "USD", "Unused FTC already generated before the projection. Leave 0 unless you have a carryover figure.", 0, 0, 0),
        ("kh_balance_ils", "ILS", "Current keren hishtalmut balance. Not in the repo; type the statement balance.", 0, 0, 0),
        ("kh_employee_rate", "fraction", "Employee hishtalmut, share of base. 2.5% plus the pension rate below matches the latest payslip residual.", kh_employee, kh_employee, kh_employee),
        ("kh_employer_rate", "fraction", "Employer hishtalmut, share of base. Confirm on the payslip.", 0.075, 0.075, 0.075),
        ("kh_return", "fraction", "Annual return inside the fund.", 0.05, 0.06, 0.07),
        ("kh_lock_years", "years", "Years before a deposit vintage can be withdrawn.", 6, 6, 6),
        ("kh_existing_unlock_year", "year", "Year the current balance becomes withdrawable. A past year means it is already liquid.", start_year + 6, start_year + 6, start_year + 6),
        ("kh_withdraw_when_eligible", "yes/no", "If yes, eligible hishtalmut moves into IB. If no, it stays in the fund but counts as liquid once unlocked.", "no", "no", "no"),
        ("pension_balance_ils", "ILS", "Current pension + pitzuim balance. Not in the repo; type the statement balance.", 0, 0, 0),
        ("pension_employee_rate", "fraction", "Set so employee pension + hishtalmut equals the latest payslip residual.", round(pension_employee, 5), round(pension_employee, 5), round(pension_employee, 5)),
        ("pension_employer_rate", "fraction", "Employer pension tagmulim. Confirm on the payslip.", 0.065, 0.065, 0.065),
        ("pension_severance_rate", "fraction", "Employer pitzuim. Confirm on the payslip.", 0.0833, 0.0833, 0.0833),
        ("pension_return", "fraction", "Annual return inside the pension.", 0.04, 0.05, 0.06),
        ("pension_access_age", "years", "Pension is not spendable before this age. After it, pension * withdrawal rate reduces the spending the liquid portfolio must cover.", 67, 67, 67),
        ("cash_ils", "ILS", "Bank cash outside IB. Does not earn the ETF return.", 0, 0, 0),
        ("debt_ils", "ILS", "Subtracted from net worth.", 0, 0, 0),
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


def write_inputs(path: Path, facts: Facts) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    book = Workbook()

    scenarios = book.active
    scenarios.title = "Scenarios"
    scenarios.append(["lever", "unit", "notes", "conservative", "base", "optimistic"])
    for row in _lever_rows(facts):
        scenarios.append(list(row))
    _style_header(scenarios, 6)
    _widths(scenarios, [34, 16, 88, 16, 16, 16])
    for row in scenarios.iter_rows(min_row=2, min_col=3, max_col=3):
        row[0].font = NOTE_FONT
        row[0].alignment = Alignment(wrap_text=True)
    scenarios.auto_filter.ref = None
    for excel_row in range(2, scenarios.max_row + 1):
        if scenarios.cell(excel_row, 1).value == "section_102_track":
            track = DataValidation(type="list", formula1='"capital,income"', allow_blank=False)
            scenarios.add_data_validation(track)
            track.add(f"D{excel_row}:F{excel_row}")

    il = book.create_sheet("IL_brackets")
    il.append(["upper_ils", "rate", "notes"])
    il.append([84120, 0.10, "2026 annual brackets for employment income. Last row has a blank upper bound."])
    for upper, rate in IL_BRACKETS[1:]:
        il.append([upper, rate, ""])
    _style_header(il, 3)
    _widths(il, [16, 12, 78])

    us = book.create_sheet("US_brackets")
    us.append(["upper_usd", "rate", "notes"])
    us.append([12400, 0.10, "2026 single ordinary brackets. Last row has a blank upper bound."])
    for upper, rate in US_BRACKETS[1:]:
        us.append([upper, rate, ""])
    _style_header(us, 3)
    _widths(us, [16, 12, 78])

    ltcg = book.create_sheet("US_ltcg")
    ltcg.append(["name", "value", "notes"])
    ltcg.append(["zero_rate_cap_usd", 49450, "2026 single: taxable income at or below this keeps long-term gains at 0%."])
    ltcg.append(["fifteen_rate_cap_usd", 545500, "2026 single: 15% long-term rate applies up to this taxable-income cap. Above it, 20%."])
    _style_header(ltcg, 3)
    _widths(ltcg, [28, 14, 88])

    shocks = book.create_sheet("Shocks")
    shocks.append(["year", "amount_ils", "note"])
    shocks.append([None, None, "Positive amount is cash leaving IB that year, for example a down payment. One row per shock. Leave empty if none."])
    _style_header(shocks, 3)
    _widths(shocks, [12, 16, 88])

    start_year = facts.ib_as_of.year + 1
    prices = book.create_sheet("NVDA_prices")
    prices.append(["year", "conservative", "base", "optimistic", "notes"])
    prices.append([
        start_year,
        None,
        None,
        None,
        "Optional year-end NVDA price. Blank means that year follows nvda_cagr from the previous price. Grants, ESPP purchases, vests, and sales use the price on their own date, interpolated through the year.",
    ])
    for year in range(start_year + 1, start_year + 15):
        prices.append([year, None, None, None, ""])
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
        ("focal_base_ils", facts.focal_base_ils, "Latest focal base, used as the projection starting base."),
        ("employee_benefits_rate", round(facts.employee_benefits_rate, 5), "Payslip residual / base. Treated as employee pension + hishtalmut."),
    ]
    for row in fact_rows:
        facts_sheet.append(list(row))
    _style_header(facts_sheet, 3)
    _widths(facts_sheet, [36, 22, 88])

    notes = book.create_sheet("Notes")
    notes.append(["topic", "detail"])
    for topic, detail in [
        ("how_to_run", "python net_worth/project_net_worth.py"),
        ("rebuild_inputs", "python net_worth/project_net_worth.py --init-inputs   overwrites this workbook from the latest facts. Copy lever edits first."),
        ("what_the_engine_reads", "Balances come from shared_data/account_info.xlsx. Vest dates, ESPP lots, and the latest salary month come from net_worth/data. This file supplies levers, brackets, and shocks."),
        ("fire_definition", "FIRE is tested on liquid wealth only: IB + NVDA shares + hishtalmut that is past its lock + cash - debt. Unvested RSUs are not wealth. Pension is not liquid before pension_access_age. The withdrawal_rate lever defaults to 4%. The ledger stops at the FIRE year."),
        ("spending", "FIRE uses monthly_spending_ils, starting at 12,000 ILS a month after moving out. Current spending is lower while living with parents and is not the FIRE budget. Change the monthly figure on the Scenarios sheet and rerun."),
        ("missing_balances", "Keren hishtalmut and pension balances start at 0 because those statements are not in the repo. Contributions still accrue. Type the current balances before using the locked-pile columns."),
        ("tax", "US tax is charged when RSUs vest. Israeli RSU tax follows section_102_track. Foreign tax credit can carry forward 10 years and back 1 year. This is a planning approximation, not a filing."),
        ("not_advice", "Rates, the 102 track, and credit points are inputs. Confirm them against the payslip, the trustee, and a tax advisor."),
    ]:
        notes.append([topic, detail])
    _style_header(notes, 2)
    _widths(notes, [24, 120])

    apply_workbook_view(book)
    book.save(path)
