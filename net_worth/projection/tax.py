"""Israeli and US tax, including foreign-tax-credit carryover.

This is a planning model, not a tax return. Brackets and rates come from the
inputs workbook so they can be edited without changing code.
"""

from __future__ import annotations

from dataclasses import dataclass


INF = 10**18


def progressive_tax(income: float, brackets: list[tuple[float, float]]) -> float:
    """Tax on `income` using (upper_bound, rate) brackets. Last bound may be inf."""
    if income <= 0:
        return 0.0
    tax = 0.0
    lower = 0.0
    for upper, rate in brackets:
        if income <= lower:
            break
        slice_top = min(income, upper)
        tax += max(0.0, slice_top - lower) * rate
        lower = upper
        if income <= upper:
            break
    return tax


def inflate_brackets(
    brackets: list[tuple[float, float]], factor: float
) -> list[tuple[float, float]]:
    inflated = []
    for upper, rate in brackets:
        if upper >= INF / 2:
            inflated.append((INF, rate))
        else:
            inflated.append((upper * factor, rate))
    return inflated


def marginal_rate(income: float, brackets: list[tuple[float, float]]) -> float:
    if income <= 0:
        return brackets[0][1]
    for upper, rate in brackets:
        if income <= upper:
            return rate
    return brackets[-1][1]


@dataclass
class IsraeliSalaryTax:
    income_tax: float
    surtax: float
    bituach_and_health: float

    @property
    def total(self) -> float:
        return self.income_tax + self.surtax + self.bituach_and_health


def israeli_salary_tax(
    gross_ils: float,
    brackets: list[tuple[float, float]],
    credit_points: float,
    credit_point_value_ils: float,
    pension_employee_ils: float,
    pension_credit_rate: float,
    calibration_credit_ils: float,
    surtax_rate: float,
    surtax_threshold_ils: float,
    bl_rate: float,
    bl_ceiling_ils: float,
) -> IsraeliSalaryTax:
    """Income tax on salary after credit points and the pension credit.

    `calibration_credit_ils` closes the gap between this bracket model and the
    latest payslip. It may be negative, which adds tax.
    """
    raw = progressive_tax(gross_ils, brackets)
    credits = credit_points * credit_point_value_ils
    credits += max(0.0, pension_employee_ils) * pension_credit_rate
    credits += calibration_credit_ils
    income_tax = max(0.0, raw - credits)
    surtax = max(0.0, gross_ils - surtax_threshold_ils) * surtax_rate
    bl_base = min(gross_ils, bl_ceiling_ils) if bl_ceiling_ils > 0 else gross_ils
    bituach = bl_base * bl_rate
    return IsraeliSalaryTax(income_tax, surtax, bituach)


def us_income_tax(
    ordinary_income_usd: float,
    long_term_gain_usd: float,
    standard_deduction_usd: float,
    ordinary_brackets: list[tuple[float, float]],
    ltcg_zero_cap_usd: float,
    ltcg_fifteen_cap_usd: float,
    niit_rate: float,
    niit_threshold_usd: float,
) -> float:
    """Single-filer federal tax. Long-term gains stack on ordinary taxable income."""
    ordinary_income_usd = max(0.0, ordinary_income_usd)
    long_term_gain_usd = max(0.0, long_term_gain_usd)
    taxable_ordinary = max(0.0, ordinary_income_usd - standard_deduction_usd)
    # Deduction left over after ordinary income can shelter gains.
    unused_deduction = max(0.0, standard_deduction_usd - ordinary_income_usd)
    taxable_gain = max(0.0, long_term_gain_usd - unused_deduction)

    tax = progressive_tax(taxable_ordinary, ordinary_brackets)

    # Stack the gain on top of ordinary taxable income.
    zero_room = max(0.0, ltcg_zero_cap_usd - taxable_ordinary)
    gain_at_zero = min(taxable_gain, zero_room)
    remaining = taxable_gain - gain_at_zero
    fifteen_room = max(0.0, ltcg_fifteen_cap_usd - max(taxable_ordinary, ltcg_zero_cap_usd))
    # The 15% band runs from the zero-rate cap up to the 15% cap, measured on
    # taxable income (ordinary + gain).
    income_before_gain = taxable_ordinary
    fifteen_start = max(income_before_gain, ltcg_zero_cap_usd)
    fifteen_room = max(0.0, ltcg_fifteen_cap_usd - fifteen_start)
    gain_at_fifteen = min(remaining, fifteen_room)
    gain_at_twenty = remaining - gain_at_fifteen
    tax += gain_at_fifteen * 0.15 + gain_at_twenty * 0.20

    magi = ordinary_income_usd + long_term_gain_usd
    investment_income = long_term_gain_usd
    niit_base = min(investment_income, max(0.0, magi - niit_threshold_usd))
    tax += niit_base * niit_rate
    return tax


@dataclass
class FtcResult:
    used_usd: float
    owed_usd: float
    carry_usd: float
    refund_usd: float
    pool: list[tuple[int, float]]


def apply_foreign_tax_credit(
    year: int,
    us_tax_usd: float,
    creditable_ils: float,
    fx_ils_per_usd: float,
    pool: list[tuple[int, float]],
    carry_years: int,
    prior_owed_usd: float,
    enabled: bool,
) -> FtcResult:
    """Apply this year's Israeli tax, then unused carryover, then a one-year carryback.

    Pool entries are (origin_year, unused_usd). A credit expires after `carry_years`.
    """
    if not enabled or fx_ils_per_usd <= 0:
        return FtcResult(0.0, max(0.0, us_tax_usd), sum(a for _, a in pool), 0.0, list(pool))

    creditable_usd = max(0.0, creditable_ils) / fx_ils_per_usd
    live = [(origin, amount) for origin, amount in pool if year - origin <= carry_years and amount > 0]
    available_prior = sum(amount for _, amount in live)

    # Current-year credit first, then oldest carryover.
    use_current = min(us_tax_usd, creditable_usd)
    remaining_tax = us_tax_usd - use_current
    leftover_current = creditable_usd - use_current

    used_prior = 0.0
    new_pool: list[tuple[int, float]] = []
    for origin, amount in sorted(live):
        if remaining_tax <= 0:
            new_pool.append((origin, amount))
            continue
        take = min(amount, remaining_tax)
        used_prior += take
        remaining_tax -= take
        if amount - take > 1e-9:
            new_pool.append((origin, amount - take))

    used = use_current + used_prior
    owed = max(0.0, us_tax_usd - used)

    # One-year carryback: leftover credit can recover tax paid last year.
    refund = 0.0
    if leftover_current > 0 and prior_owed_usd > 0:
        refund = min(leftover_current, prior_owed_usd)
        leftover_current -= refund

    if leftover_current > 1e-9:
        new_pool.append((year, leftover_current))

    carry = sum(amount for _, amount in new_pool)
    return FtcResult(used, owed, carry, refund, new_pool)
