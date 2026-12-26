"""Year-by-year net-worth projection."""

from __future__ import annotations

from copy import deepcopy
from dataclasses import dataclass, field
from datetime import date

from projection.load_facts import Facts, FocalPeriod, LotFact, default_fy_window
from projection.load_scenarios import Scenario, ScenarioBook
from projection.payslip import MonthlyPayslip, monthly_payslip
from projection.tax import (
    apply_foreign_tax_credit,
    cap_brackets,
    inflate_brackets,
    employee_bl_health,
    employee_bl_health_parts,
    israeli_salary_tax,
    marginal_rate,
    progressive_tax,
    us_income_tax,
    us_marginal_rate,
)


@dataclass
class Lot:
    kind: str
    shares: float
    acquired: date
    basis_usd: float
    vest_fmv_usd: float
    offering_fmv_usd: float
    qualified_on: date | None = None


@dataclass
class Vintage:
    year: int
    amount_ils: float


@dataclass
class YearResult:
    row: dict


class PricePath:
    """NVDA price path. A filled year-end price overrides the CAGR for that year."""

    def __init__(
        self,
        as_of: date,
        price0: float,
        cagr: float,
        year_end_overrides: dict[int, float],
        horizon: int,
    ):
        self.as_of = as_of
        self.price0 = price0
        self.year_end: dict[int, float] = {as_of.year: price0}
        price = price0
        for year in range(as_of.year + 1, horizon + 1):
            override = year_end_overrides.get(year)
            price = override if override and override > 0 else price * (1.0 + cagr)
            self.year_end[year] = price

    def year_end_price(self, year: int) -> float:
        if year <= self.as_of.year:
            return self.price0
        if year in self.year_end:
            return self.year_end[year]
        # Horizon can end before a vest that belongs to a grant inside the horizon.
        price = self.year_end[max(self.year_end)]
        last = max(self.year_end)
        # Keep extending with the last implied yearly change if a date runs past the built path.
        if last <= self.as_of.year:
            return price
        prev = self.year_end.get(last - 1, self.price0)
        growth = price / prev if prev else 1.0
        return price * (growth ** (year - last))

    def on(self, when: date) -> float:
        if when <= self.as_of:
            return self.price0
        year = when.year
        previous = self.year_end_price(year - 1)
        ending = self.year_end_price(year)
        anchor = self.as_of if year == self.as_of.year else date(year - 1, 12, 31)
        span = max(1, (date(year, 12, 31) - anchor).days)
        fraction = min(1.0, max(0.0, (when - anchor).days / span))
        return previous + (ending - previous) * fraction


def _inflation_factor(year: int, cpi: float, base_year: int = 2026) -> float:
    return (1.0 + cpi) ** max(0, year - base_year)


def _bracket_factor(year: int, cpi: float, frozen_through: int) -> float:
    if year <= frozen_through:
        return 1.0
    return (1.0 + cpi) ** (year - frozen_through)


def _us_factor(year: int, us_cpi: float) -> float:
    return (1.0 + us_cpi) ** max(0, year - 2026)


def annual_spending_today(scenario: Scenario) -> float:
    """FIRE budget in today's shekels. Monthly input wins over the old annual lever."""
    monthly = scenario.get("monthly_spending_ils")
    if monthly is not None and str(monthly).strip() != "":
        return scenario.num("monthly_spending_ils") * 12.0
    return scenario.num("annual_spending_ils_today")


def _lifestyle_factor(year: int, creep: float, base_year: int) -> float:
    return (1.0 + creep) ** max(0, year - base_year)


def fire_spending_for_year(scenario: Scenario, year: int, cpi: float) -> float:
    """After-FIRE budget. monthly_spending_ils is in today's shekels and grows with CPI and lifestyle creep."""
    creep = scenario.num("lifestyle_creep", 0.0)
    return annual_spending_today(scenario) * _inflation_factor(year, cpi) * _lifestyle_factor(year, creep, 2026)


def side_job_gross_for_year(scenario: Scenario, year: int, cpi: float) -> float:
    """Post-FIRE side-job gross in that year's shekels. The lever is today's annual amount."""
    return scenario.num("post_fire_side_job_gross_ils", 0.0) * _inflation_factor(year, cpi)


def _side_job_tax(
    gross_ils: float,
    scenario: Scenario,
    brackets: list[tuple[float, float]],
    credit_point: float,
    surtax_threshold: float,
    il_factor: float,
) -> dict:
    """Israeli tax on post-FIRE side-job wages, treated as employee income."""
    if gross_ils <= 1e-6:
        return {
            "gross_ils": 0.0,
            "income_tax_ils": 0.0,
            "surtax_ils": 0.0,
            "bl_ils": 0.0,
            "health_ils": 0.0,
            "net_ils": 0.0,
            "credit_points_left": scenario.num("il_credit_points", 2.75),
        }
    bl, health = _monthly_social_parts(gross_ils / 12.0, scenario, il_factor)
    bl *= 12.0
    health *= 12.0
    tax = israeli_salary_tax(
        gross_ils=gross_ils,
        brackets=brackets,
        credit_points=scenario.num("il_credit_points", 2.75),
        credit_point_value_ils=credit_point,
        pension_employee_ils=0.0,
        pension_credit_rate=0.0,
        calibration_credit_ils=0.0,
        surtax_rate=scenario.num("il_surtax_rate", 0.03),
        surtax_threshold_ils=surtax_threshold,
        bituach_leumi_ils=bl,
        health_tax_ils=health,
    )
    raw = progressive_tax(gross_ils, brackets)
    credits = scenario.num("il_credit_points", 2.75) * credit_point
    used = min(credits, raw)
    left = 0.0 if credit_point <= 0 else max(0.0, (credits - used) / credit_point)
    net = gross_ils - tax.income_tax - tax.surtax - bl - health
    return {
        "gross_ils": gross_ils,
        "income_tax_ils": tax.income_tax,
        "surtax_ils": tax.surtax,
        "bl_ils": bl,
        "health_ils": health,
        "net_ils": max(0.0, net),
        "credit_points_left": left,
    }


def pre_fire_spending_for_year(scenario: Scenario, year: int, cpi: float, start_year: int) -> float:
    """Working-year budget while living with parents. The lever is the start-year amount, default 2,500 in 2027."""
    monthly = scenario.num("pre_fire_monthly_spending_ils", 2500)
    creep = scenario.num("lifestyle_creep", 0.0)
    years = max(0, year - start_year)
    return monthly * 12.0 * ((1.0 + cpi) ** years) * _lifestyle_factor(year, creep, start_year)


def salary_calibration_credit(facts: Facts, scenario: Scenario, book: ScenarioBook) -> float:
    """Annual ILS credit that makes the bracket model match the latest payslip."""
    gross = facts.monthly_gross_ils * 12.0
    pension = facts.monthly_base_ils * 12.0 * scenario.num("pension_employee_rate", 0.07)
    modeled = israeli_salary_tax(
        gross_ils=gross,
        brackets=book.il_brackets,
        credit_points=scenario.num("il_credit_points", 2.75),
        credit_point_value_ils=scenario.num("il_credit_point_ils", 2904),
        pension_employee_ils=pension,
        pension_credit_rate=scenario.num("il_pension_credit_rate", 0.35),
        calibration_credit_ils=0.0,
        surtax_rate=scenario.num("il_surtax_rate", 0.03),
            surtax_threshold_ils=scenario.num("il_surtax_threshold_ils", 721560),
    )
    actual = facts.monthly_mas_hachnasa_ils * 12.0
    # Positive credit means the bracket model overstated the payslip.
    return modeled.income_tax + modeled.surtax - actual


def _lots_from_facts(facts: Facts) -> list[Lot]:
    lots = [
        Lot(
            kind=item.kind,
            shares=item.shares,
            acquired=item.acquired,
            basis_usd=item.basis_usd,
            vest_fmv_usd=item.vest_fmv_usd,
            offering_fmv_usd=item.offering_fmv_usd,
            qualified_on=item.qualified_on,
        )
        for item in facts.held_lots
    ]
    if facts.catchup_shares:
        lots.append(
            Lot(
                kind="rsu",
                shares=facts.catchup_shares,
                acquired=facts.ib_as_of,
                basis_usd=facts.nvda_price_usd,
                vest_fmv_usd=facts.nvda_price_usd,
                offering_fmv_usd=0.0,
            )
        )
    return lots


def _grant_vests_from(grant_date: date, shares: float, vest_count: int, as_of: date) -> list[tuple[date, float]]:
    if shares <= 0 or vest_count <= 0:
        return []
    base = shares / vest_count
    vest_month = grant_date.month + 3
    vest_year = grant_date.year
    if vest_month > 12:
        vest_month -= 12
        vest_year += 1
    scheduled: list[tuple[date, float]] = []
    for index in range(vest_count):
        current_month = vest_month + 3 * index
        current_year = vest_year + (current_month - 1) // 12
        current_month = (current_month - 1) % 12 + 1
        vest_date = date(current_year, current_month, 15)
        if vest_date > as_of:
            scheduled.append((vest_date, base))
    return scheduled


def _fy_for_award(award_date: date) -> int:
    """December awards are the next fiscal year's pull-in. March awards belong to that FY."""
    if award_date.month == 12:
        return award_date.year + 1
    return award_date.year


def _new_grant_schedule(
    scenario: Scenario,
    facts: Facts,
    start_year: int,
    horizon: int,
    path: PricePath,
) -> list[tuple[int, date, float, float]]:
    """FY, grant date, grant value, and granted shares for awards missing from the equity export."""
    grant_usd = scenario.num("annual_new_rsu_grant_usd")
    if grant_usd <= 0:
        return []
    grant_price_override = scenario.num("rsu_grant_price_usd", 0.0)
    value_growth = scenario.num("rsu_grant_value_growth", 0.10)
    growth_start_fy = scenario.integer("rsu_grant_growth_start_fy", 2028)
    known_starts = {period.start for period in facts.focal_periods}
    known_fys = {_fy_for_award(award.award_date) for award in facts.rsu_awards}
    grants: list[tuple[int, date]] = []
    # Focal grants already awarded after the Schwab export, including the FY27 December pull-in.
    for period in facts.focal_periods:
        if period.fy in known_fys or period.start <= facts.equity_as_of:
            continue
        grants.append((period.fy, date(period.start.year, period.start.month, 15)))
    last_fy = facts.focal_fy or start_year
    month = scenario.integer("new_grant_month", 3)
    first_year = scenario.integer("first_new_grant_year", last_fy + 1)
    for fy in range(max(first_year, last_fy + 1), horizon + 1):
        start, _ = default_fy_window(fy)
        grant_date = date(start.year, month if month else start.month, 15)
        if fy in known_fys or date(grant_date.year, grant_date.month, 1) in known_starts:
            continue
        grants.append((fy, grant_date))
    if not grants:
        return []
    grants.sort(key=lambda item: (item[1], item[0]))

    latest_known_fy = max(known_fys) if known_fys else 0
    previous_fy = latest_known_fy
    usd = grant_usd
    schedule: list[tuple[int, date, float, float]] = []
    for fy, grant_date in grants:
        if previous_fy:
            for step_fy in range(previous_fy + 1, fy + 1):
                if step_fy >= growth_start_fy:
                    usd *= 1.0 + value_growth
        previous_fy = fy
        price = grant_price_override if grant_price_override > 0 else path.on(grant_date)
        if price <= 0:
            return []
        schedule.append((fy, grant_date, usd, usd / price))
    return schedule


def _future_grant_vests(
    scenario: Scenario,
    facts: Facts,
    start_year: int,
    horizon: int,
    path: PricePath,
) -> list[tuple[date, float]]:
    vest_count = scenario.integer("new_grant_vest_count", 16)
    scheduled: list[tuple[date, float]] = []
    for _, grant_date, _, shares in _new_grant_schedule(scenario, facts, start_year, horizon, path):
        scheduled.extend(_grant_vests_from(grant_date, shares, vest_count, facts.ib_as_of))
    return scheduled


def _espp_purchase_price(lookback: float, purchase_fmv: float, discount: float, use_lookback: bool) -> float:
    reference = min(lookback, purchase_fmv) if use_lookback else purchase_fmv
    return reference * (1.0 - discount)


def _espp_102_unlock(lot: Lot) -> date:
    """Section 102 trustee holding ends 24 months after the ESPP purchase date."""
    try:
        return lot.acquired.replace(year=lot.acquired.year + 2)
    except ValueError:
        return lot.acquired.replace(year=lot.acquired.year + 2, day=28)


def _espp_employment_ils(lot: Lot, shares: float, sale_price: float, sale_date: date, fx: float) -> float:
    """Israeli employment income on an ESPP sale. Discount is deferred until sale on the trustee track."""
    actual_gain_usd = shares * max(0.0, sale_price - lot.basis_usd)
    if sale_date < _espp_102_unlock(lot):
        return actual_gain_usd * fx
    discount_usd = shares * max(0.0, lot.vest_fmv_usd - lot.basis_usd)
    return min(discount_usd, actual_gain_usd) * fx


def _sale_tax_and_income(
    lot: Lot,
    shares: float,
    sale_price: float,
    sale_date: date,
    fx: float,
    scenario: Scenario,
    cpi_factor_from_acquire: float,
    ordinary_rate: float | None = None,
) -> dict:
    """Return sale proceeds, Israeli tax, US ordinary income, and US capital gain for one sale."""
    proceeds = shares * sale_price
    track = scenario.text("section_102_track", "capital").lower()
    cgt = scenario.num("il_cgt_rate", 0.25)
    ordinary_rate = ordinary_rate if ordinary_rate is not None else _il_marginal_rate(scenario, sale_date.year)
    il_income_tax_ils = 0.0
    il_capital_tax_ils = 0.0
    us_ordinary = 0.0
    us_short = 0.0
    us_long = 0.0

    sale_ils = proceeds * fx
    if lot.kind == "rsu":
        vest_ils = shares * lot.vest_fmv_usd * fx
        # Inflation adjustment on the shekel basis, using CPI from vest to sale.
        inflated_basis_ils = vest_ils * cpi_factor_from_acquire
        appreciation_ils = max(0.0, sale_ils - inflated_basis_ils)
        if track == "income":
            # Employment income was taxed at vest. Sale is capital gain only.
            il_capital_tax_ils = appreciation_ils * cgt
        else:
            il_income_tax_ils = vest_ils * ordinary_rate
            il_capital_tax_ils = appreciation_ils * cgt
        gain_usd = shares * (sale_price - lot.basis_usd)
        held_days = (sale_date - lot.acquired).days
        if held_days >= 365:
            us_long = max(0.0, gain_usd)
            us_short = min(0.0, gain_usd)  # losses reduce ordinary via the gain buckets below
        else:
            us_short = gain_usd
    else:
        employment_ils = _espp_employment_ils(lot, shares, sale_price, sale_date, fx)
        if sale_date < _espp_102_unlock(lot):
            # Before 24 months the whole benefit above the purchase price is employment income.
            il_income_tax_ils = employment_ils * ordinary_rate
        else:
            purchase_fmv_ils = shares * lot.vest_fmv_usd * fx
            inflated_basis_ils = purchase_fmv_ils * cpi_factor_from_acquire
            appreciation_ils = max(0.0, sale_ils - inflated_basis_ils)
            il_income_tax_ils = employment_ils * ordinary_rate
            il_capital_tax_ils = appreciation_ils * cgt
        qualified = lot.qualified_on is not None and sale_date >= lot.qualified_on
        actual_gain = shares * (sale_price - lot.basis_usd)
        if qualified:
            grant_discount = shares * max(0.0, lot.offering_fmv_usd - lot.basis_usd)
            us_ordinary = min(max(0.0, actual_gain), grant_discount)
        else:
            bargain = shares * max(0.0, lot.vest_fmv_usd - lot.basis_usd)
            us_ordinary = min(max(0.0, actual_gain), bargain) if actual_gain > 0 else 0.0
        capital = actual_gain - us_ordinary
        held_days = (sale_date - lot.acquired).days
        if held_days >= 365:
            us_long = capital
        else:
            us_short = capital

    # A capital loss is allowed to offset gains in the caller by staying signed.
    return {
        "proceeds_usd": proceeds,
        "il_tax_ils": il_income_tax_ils + il_capital_tax_ils,
        "il_income_tax_ils": il_income_tax_ils,
        "il_capital_tax_ils": il_capital_tax_ils,
        "us_ordinary": us_ordinary,
        "us_short": us_short,
        "us_long": us_long,
        "shares": shares,
    }


def _raise_rate(fy: int, latest_fy: int, latest_raise: float, decay: float, floor: float) -> float:
    """Raise applied at the start of `fy`. The next FY after the latest focal uses one decay step."""
    steps = fy - latest_fy
    if steps <= 0:
        return 0.0
    rate = latest_raise * ((1.0 - decay) ** steps)
    return max(floor, rate)


def _pay_periods(facts: Facts, scenario: Scenario, horizon: int) -> list[FocalPeriod]:
    """Known focal windows, then March-February years from FY28 onward."""
    latest_base = scenario.num("monthly_base_ils", facts.focal_base_ils) or facts.focal_base_ils
    scale = (latest_base / facts.focal_base_ils) if facts.focal_base_ils else 1.0
    periods = [
        FocalPeriod(period.fy, period.start, period.end, period.base_ils * scale, period.raise_rate)
        for period in facts.focal_periods
    ]
    if not periods:
        start, end = default_fy_window(facts.ib_as_of.year)
        periods = [FocalPeriod(facts.ib_as_of.year, start, end, latest_base, 0.0)]
    latest = periods[-1]
    latest_raise = scenario.num("annual_raise", facts.focal_raise or 0.10)
    decay = scenario.num("raise_decay", 0.10)
    floor = scenario.num("raise_floor", 0.05)
    base = latest.base_ils
    fy = latest.fy
    while periods[-1].end.year < horizon + 1:
        fy += 1
        start, end = default_fy_window(fy)
        raise_rate = _raise_rate(fy, latest.fy, latest_raise, decay, floor)
        base *= 1.0 + raise_rate
        periods.append(FocalPeriod(fy, start, end, base, raise_rate))
    return periods


def _period_on(periods: list[FocalPeriod], when: date) -> FocalPeriod:
    for period in periods:
        if period.start <= when <= period.end:
            return period
    if when < periods[0].start:
        return periods[0]
    return periods[-1]


def _social_rates(scenario: Scenario, il_factor: float) -> dict:
    return {
        "reduced_threshold_ils": scenario.num("bl_reduced_threshold_monthly_ils", 7703) * il_factor,
        "ceiling_ils": scenario.num("bl_ceiling_monthly_ils", 51910) * il_factor,
        "bl_reduced_rate": scenario.num("bl_reduced_rate", 0.0104),
        "bl_full_rate": scenario.num("bl_full_rate", 0.07),
        "health_reduced_rate": scenario.num("health_reduced_rate", 0.0323),
        "health_full_rate": scenario.num("health_full_rate", 0.0517),
    }


def _monthly_social_tax(monthly_gross_ils: float, scenario: Scenario, il_factor: float) -> float:
    return employee_bl_health(monthly_gross_ils, **_social_rates(scenario, il_factor))


def _monthly_social_parts(monthly_gross_ils: float, scenario: Scenario, il_factor: float) -> tuple[float, float]:
    return employee_bl_health_parts(monthly_gross_ils, **_social_rates(scenario, il_factor))


def _bl_marginal_rate(monthly_wage_ils: float, scenario: Scenario, il_factor: float) -> float:
    rates = _social_rates(scenario, il_factor)
    if monthly_wage_ils >= rates["ceiling_ils"] > 0:
        return 0.0
    if monthly_wage_ils < rates["reduced_threshold_ils"]:
        return rates["bl_reduced_rate"] + rates["health_reduced_rate"]
    return rates["bl_full_rate"] + rates["health_full_rate"]


def _month_payslip(
    base_ils: float,
    scenario: Scenario,
    il_factor: float,
    income_marginal: float,
    espp_pct: float,
) -> MonthlyPayslip:
    meals = scenario.num("meals_allowance_ils", 850) * il_factor
    transport = scenario.num("transport_ils", 46) * il_factor
    meal_shovi = scenario.num("meal_shovi_ils", 399) * il_factor
    insurance = scenario.num("insurance_shovi_ils", 117.36) * il_factor
    # BL on the gross-up uses the wage before that gross-up. The meal שווי and
    # the other imputed lines are already inside taxable pay.
    preview = monthly_payslip(
        base_ils,
        meals_ils=meals,
        transport_ils=transport,
        meal_shovi_ils=meal_shovi,
        insurance_shovi_ils=insurance,
        kh_employee_rate=scenario.num("kh_employee_rate", 0.025),
        kh_employer_rate=scenario.num("kh_employer_rate", 0.075),
        kh_ceiling_ils=scenario.num("kh_salary_ceiling_ils", 15712) * il_factor,
        pension_employee_rate=scenario.num("pension_employee_rate", 0.07),
        pension_employer_rate=scenario.num("pension_employer_rate", 0.065),
        pension_severance_rate=scenario.num("pension_severance_rate", 0.0833),
        pension_ceiling_ils=scenario.num("pension_salary_ceiling_ils", 34423) * il_factor,
        pension_exempt_rate=scenario.num("pension_exempt_rate", 0.075),
        severance_ceiling_ils=scenario.num("severance_salary_ceiling_ils", 45600) * il_factor,
        espp_pct=espp_pct,
        income_marginal=income_marginal,
        bl_marginal=0.0,
    )
    return monthly_payslip(
        base_ils,
        meals_ils=meals,
        transport_ils=transport,
        meal_shovi_ils=meal_shovi,
        insurance_shovi_ils=insurance,
        kh_employee_rate=scenario.num("kh_employee_rate", 0.025),
        kh_employer_rate=scenario.num("kh_employer_rate", 0.075),
        kh_ceiling_ils=scenario.num("kh_salary_ceiling_ils", 15712) * il_factor,
        pension_employee_rate=scenario.num("pension_employee_rate", 0.07),
        pension_employer_rate=scenario.num("pension_employer_rate", 0.065),
        pension_severance_rate=scenario.num("pension_severance_rate", 0.0833),
        pension_ceiling_ils=scenario.num("pension_salary_ceiling_ils", 34423) * il_factor,
        pension_exempt_rate=scenario.num("pension_exempt_rate", 0.075),
        severance_ceiling_ils=scenario.num("severance_salary_ceiling_ils", 45600) * il_factor,
        espp_pct=espp_pct,
        income_marginal=income_marginal,
        bl_marginal=_bl_marginal_rate(preview.taxable_gross_ils, scenario, il_factor),
    )


def _annual_payslip(
    periods: list[FocalPeriod],
    year: int,
    scenario: Scenario,
    il_factor: float,
    income_marginal: float,
) -> dict:
    """Sum monthly payslips for one calendar year."""
    totals = {
        "base": 0.0,
        "cash": 0.0,
        "taxable": 0.0,
        "social": 0.0,
        "bl": 0.0,
        "health": 0.0,
        "employee_pension": 0.0,
        "employee_kh": 0.0,
        "employer_pension": 0.0,
        "employer_kh": 0.0,
        "espp": 0.0,
        "raise_rate": 0.0,
    }
    espp_pct = _espp_pct(scenario, year)
    for month in range(1, 13):
        period = _period_on(periods, date(year, month, 15))
        slip = _month_payslip(period.base_ils, scenario, il_factor, income_marginal, espp_pct)
        totals["base"] += slip.base_ils
        totals["cash"] += slip.cash_gross_ils
        totals["taxable"] += slip.taxable_gross_ils
        bl, health = _monthly_social_parts(slip.taxable_gross_ils, scenario, il_factor)
        totals["bl"] += bl
        totals["health"] += health
        totals["social"] += bl + health
        totals["employee_pension"] += slip.employee_pension_ils
        totals["employee_kh"] += slip.employee_kh_ils
        totals["employer_pension"] += slip.employer_pension_ils
        totals["employer_kh"] += slip.employer_kh_ils
        totals["espp"] += slip.espp_ils
        if period.start.year == year and period.start.month == month:
            totals["raise_rate"] = period.raise_rate
    totals["monthly_cash"] = totals["cash"] / 12.0
    totals["monthly_taxable"] = totals["taxable"] / 12.0
    return totals


def _annual_base(periods: list[FocalPeriod], year: int) -> tuple[float, float]:
    """Calendar-year base pay and the raise that starts in that year, if any."""
    total = 0.0
    raise_rate = 0.0
    for month in range(1, 13):
        period = _period_on(periods, date(year, month, 15))
        total += period.base_ils
        if period.start.year == year and period.start.month == month:
            raise_rate = period.raise_rate
    return total, raise_rate


def _il_marginal_rate(scenario: Scenario, year: int) -> float:
    """Israeli marginal income-tax rate. 35% through 2027, then 47% until FIRE."""
    switch_year = scenario.integer("il_marginal_switch_year", 2028)
    if year < switch_year:
        return scenario.num("il_marginal_rate_before_switch", 0.35)
    return scenario.num("il_marginal_rate_from_switch", 0.47)


def _espp_pct(scenario: Scenario, year: int) -> float:
    pct = scenario.num("espp_pct_of_base", 0.10)
    future = scenario.get("espp_pct_future")
    change_year = scenario.integer("espp_change_year", 0)
    if future is not None and str(future).strip() != "" and change_year and year >= change_year:
        pct = min(pct, float(future))
    return pct


LEGAL_PENSION_AGE = 60


def _liquid(ib_usd: float, nvda_usd: float, kh_eligible: float, cash: float, fx: float) -> tuple[float, float]:
    liquid_usd = ib_usd + nvda_usd + (kh_eligible + cash) / fx
    return liquid_usd, liquid_usd * fx


def _pension_ages(scenario: Scenario) -> tuple[int, int]:
    full_age = scenario.integer("full_pension_age", 65)
    access = scenario.integer("pension_access_age", full_age)
    access = min(full_age, max(LEGAL_PENSION_AGE, access))
    return access, full_age


def _pension_income(pension: float, withdrawal_rate: float, age: int, scenario: Scenario) -> float:
    access, full_age = _pension_ages(scenario)
    if age < access or pension <= 0:
        return 0.0
    years_early = max(0, full_age - access)
    reduction = min(0.9, years_early * scenario.num("pension_early_reduction_per_year", 0.06))
    return pension * withdrawal_rate * (1.0 - reduction)


def _nvda_after_tax_ils(
    lots: list[Lot],
    sale_price: float,
    sale_date: date,
    fx: float,
    scenario: Scenario,
    cpi: float,
    retired: bool = False,
    brackets: list[tuple[float, float]] | None = None,
    credit_point: float = 2904,
    surtax_threshold: float = 721560,
) -> tuple[float, float]:
    proceeds_ils = 0.0
    tax_ils = 0.0
    employment_ils = 0.0
    for lot in lots:
        if lot.shares <= 1e-9:
            continue
        acquire_factor = _inflation_factor(lot.acquired.year, cpi)
        sale_factor = _inflation_factor(sale_date.year, cpi)
        cpi_from_acquire = sale_factor / acquire_factor if acquire_factor else 1.0
        ordinary = 0.0 if retired else _il_marginal_rate(scenario, sale_date.year)
        sold = _sale_tax_and_income(
            lot,
            lot.shares,
            sale_price,
            sale_date,
            fx,
            scenario,
            cpi_from_acquire,
            ordinary,
        )
        proceeds_ils += sold["proceeds_usd"] * fx
        tax_ils += sold["il_tax_ils"]
        if retired and lot.kind == "rsu" and scenario.text("section_102_track", "capital").lower() != "income":
            employment_ils += lot.shares * lot.vest_fmv_usd * fx
        elif retired and lot.kind == "espp":
            employment_ils += _espp_employment_ils(lot, lot.shares, sale_price, sale_date, fx)
    if retired and employment_ils and brackets:
        employment_tax = israeli_salary_tax(
            gross_ils=employment_ils,
            brackets=brackets,
            credit_points=scenario.num("il_credit_points", 2.75),
            credit_point_value_ils=credit_point,
            pension_employee_ils=0.0,
            pension_credit_rate=0.0,
            calibration_credit_ils=0.0,
            surtax_rate=scenario.num("il_surtax_rate", 0.03),
            surtax_threshold_ils=surtax_threshold,
        )
        tax_ils += employment_tax.income_tax + employment_tax.surtax
    return max(0.0, proceeds_ils - tax_ils), tax_ils


def _after_tax_liquid(
    ib_usd: float,
    ib_basis_usd: float,
    lots: list[Lot],
    sale_price: float,
    sale_date: date,
    kh_eligible: float,
    cash: float,
    fx: float,
    scenario: Scenario,
    cpi: float,
    retired: bool = False,
    brackets: list[tuple[float, float]] | None = None,
    credit_point: float = 2904,
    surtax_threshold: float = 721560,
) -> tuple[float, float, float]:
    """Spendable liquid wealth after Israeli tax on an IB or NVDA sale.

    monthly_spending_ils is the after-tax budget. Cash and unlocked hishtalmut
    are treated as already spendable. IB is taxed at il_cgt_rate on the gain.
    NVDA uses the same sale-tax rules as the accumulation years.
    """
    cgt = scenario.num("il_cgt_rate", 0.25)
    ib_gain_usd = max(0.0, ib_usd - ib_basis_usd)
    ib_tax_ils = ib_gain_usd * fx * cgt
    ib_after_tax_ils = max(0.0, ib_usd * fx - ib_tax_ils)
    nvda_after_tax_ils, nvda_tax_ils = _nvda_after_tax_ils(
        lots, sale_price, sale_date, fx, scenario, cpi, retired, brackets, credit_point, surtax_threshold
    )
    after_tax = ib_after_tax_ils + nvda_after_tax_ils + kh_eligible + cash
    return after_tax, ib_tax_ils + nvda_tax_ils, ib_after_tax_ils


def _cpi_from_acquire(lot: Lot, year: int, cpi: float) -> float:
    acquire_factor = _inflation_factor(lot.acquired.year, cpi)
    sale_factor = _inflation_factor(year, cpi)
    return sale_factor / acquire_factor if acquire_factor else 1.0


def _sell_lots(
    lots: list[Lot],
    lot_ids: list[int],
    shares_to_sell: float,
    mark: float,
    year_end: date,
    fx: float,
    scenario: Scenario,
    cpi: float,
    ordinary_rate: float,
) -> tuple[list[Lot], list[int], dict]:
    """Sell shares oldest first. ESPP can be sold after FIRE if cash, IB, and other NVDA are not enough."""
    sold = {
        "shares": 0.0,
        "proceeds_usd": 0.0,
        "il_tax_ils": 0.0,
        "il_income_tax_ils": 0.0,
        "il_capital_tax_ils": 0.0,
        "employment_ils": 0.0,
        "us_ordinary": 0.0,
        "us_short": 0.0,
        "us_long": 0.0,
    }
    kept_lots = []
    kept_ids = []
    ordered = sorted(zip(lot_ids, lots), key=lambda item: (item[1].acquired, item[0]))
    remaining = shares_to_sell
    for lot_id, lot in ordered:
        if lot.shares <= 1e-9:
            continue
        sell_shares = min(lot.shares, remaining) if remaining > 1e-9 else 0.0
        if sell_shares > 0:
            piece = _sale_tax_and_income(
                lot,
                sell_shares,
                mark,
                year_end,
                fx,
                scenario,
                _cpi_from_acquire(lot, year_end.year, cpi),
                ordinary_rate,
            )
            sold["shares"] += sell_shares
            sold["proceeds_usd"] += piece["proceeds_usd"]
            sold["il_tax_ils"] += piece["il_tax_ils"]
            sold["il_income_tax_ils"] += piece["il_income_tax_ils"]
            sold["il_capital_tax_ils"] += piece["il_capital_tax_ils"]
            if lot.kind == "rsu" and scenario.text("section_102_track", "capital").lower() != "income":
                sold["employment_ils"] += sell_shares * lot.vest_fmv_usd * fx
            elif lot.kind == "espp":
                sold["employment_ils"] += _espp_employment_ils(lot, sell_shares, mark, year_end, fx)
            sold["us_ordinary"] += piece["us_ordinary"]
            sold["us_short"] += piece["us_short"]
            sold["us_long"] += piece["us_long"]
            lot.shares -= sell_shares
            remaining -= sell_shares
        if lot.shares > 1e-9:
            kept_lots.append(lot)
            kept_ids.append(lot_id)
    return kept_lots, kept_ids, sold


def _copy_lots(lots: list[Lot], lot_ids: list[int]) -> tuple[list[Lot], list[int]]:
    copied = [
        Lot(lot.kind, lot.shares, lot.acquired, lot.basis_usd, lot.vest_fmv_usd, lot.offering_fmv_usd, lot.qualified_on)
        for lot in lots
    ]
    return copied, list(lot_ids)


def _sell_working_rsu(
    lots: list[Lot],
    lot_ids: list[int],
    shares_to_sell: float,
    mark: float,
    year: int,
    year_end: date,
    fx: float,
    scenario: Scenario,
    cpi: float,
    ordinary_rate: float,
) -> tuple[list[Lot], list[int], dict]:
    """Sell RSU lots oldest first. ESPP stays held until FIRE."""
    sold = {
        "shares": 0.0,
        "proceeds_usd": 0.0,
        "il_tax_ils": 0.0,
        "il_income_tax_ils": 0.0,
        "il_capital_tax_ils": 0.0,
        "us_ordinary": 0.0,
        "us_short": 0.0,
        "us_long": 0.0,
    }
    kept_lots = []
    kept_ids = []
    remaining = shares_to_sell
    ordered = sorted(
        zip(lot_ids, lots),
        key=lambda item: (item[1].kind != "rsu", item[1].acquired, item[0]),
    )
    for lot_id, lot in ordered:
        if lot.shares <= 1e-9:
            continue
        sell_shares = 0.0
        if lot.kind == "rsu" and remaining > 1e-9:
            sell_shares = min(lot.shares, remaining)
            remaining -= sell_shares
        if sell_shares > 0:
            acquire_factor = _inflation_factor(lot.acquired.year, cpi)
            sale_factor = _inflation_factor(year, cpi)
            cpi_from_acquire = sale_factor / acquire_factor if acquire_factor else 1.0
            piece = _sale_tax_and_income(
                lot, sell_shares, mark, year_end, fx, scenario, cpi_from_acquire, ordinary_rate
            )
            sold["shares"] += sell_shares
            sold["proceeds_usd"] += piece["proceeds_usd"]
            sold["il_tax_ils"] += piece["il_tax_ils"]
            sold["il_income_tax_ils"] += piece["il_income_tax_ils"]
            sold["il_capital_tax_ils"] += piece["il_capital_tax_ils"]
            sold["us_ordinary"] += piece["us_ordinary"]
            sold["us_short"] += piece["us_short"]
            sold["us_long"] += piece["us_long"]
            lot.shares -= sell_shares
        if lot.shares > 1e-9:
            kept_lots.append(lot)
            kept_ids.append(lot_id)
    us_long = sold["us_long"]
    us_short = sold["us_short"]
    if us_long < 0:
        us_short += us_long
        us_long = 0.0
    sold["us_short"] = us_short
    sold["us_long"] = us_long
    return kept_lots, kept_ids, sold


def _working_year_us_tax(
    taxable_ils: float,
    vest_usd: float,
    sold: dict,
    fx: float,
    salary_tax,
    il_vest_tax: float,
    espp_il_tax: float,
    scenario: Scenario,
    book: ScenarioBook,
    year: int,
    us_factor: float,
    pool: list[tuple[int, float]],
    prior_owed: float,
) -> tuple[float, object]:
    ordinary = taxable_ils / fx + vest_usd + sold["us_ordinary"] + sold["us_short"]
    us_tax = us_income_tax(
        ordinary_income_usd=ordinary,
        long_term_gain_usd=max(0.0, sold["us_long"]),
        standard_deduction_usd=scenario.num("us_standard_deduction", 16100) * us_factor,
        ordinary_brackets=inflate_brackets(book.us_brackets, us_factor),
        ltcg_zero_cap_usd=book.ltcg_zero_cap * us_factor,
        ltcg_fifteen_cap_usd=book.ltcg_fifteen_cap * us_factor,
        niit_rate=scenario.num("us_niit_rate", 0.038),
        niit_threshold_usd=scenario.num("us_niit_threshold_usd", 200000) * us_factor,
    )
    creditable = (
        salary_tax.income_tax
        + salary_tax.surtax
        + salary_tax.bituach_leumi
        + sold["il_tax_ils"]
        + il_vest_tax
        + espp_il_tax
    )
    ftc = apply_foreign_tax_credit(
        year=year,
        us_tax_usd=us_tax,
        creditable_ils=creditable,
        fx_ils_per_usd=fx,
        pool=pool,
        carry_years=scenario.integer("ftc_carry_years", 10),
        prior_owed_usd=prior_owed,
        enabled=scenario.flag("ftc_enabled"),
    )
    return us_tax, ftc


def _shares_to_zero_us_tax(
    lots: list[Lot],
    lot_ids: list[int],
    mark: float,
    year: int,
    year_end: date,
    fx: float,
    scenario: Scenario,
    cpi: float,
    ordinary_rate: float,
    taxable_ils: float,
    vest_usd: float,
    salary_tax,
    il_vest_tax: float,
    espp_il_tax: float,
    book: ScenarioBook,
    us_factor: float,
    pool: list[tuple[int, float]],
    prior_owed: float,
) -> float:
    """Smallest oldest-first RSU sale that brings US tax after FTC to 0."""
    held = sum(lot.shares for lot in lots if lot.kind == "rsu")
    if held <= 1e-9:
        return 0.0

    def owed_after(shares: float) -> float:
        preview_lots, preview_ids = _copy_lots(lots, lot_ids)
        _, _, sold = _sell_working_rsu(
            preview_lots, preview_ids, shares, mark, year, year_end, fx, scenario, cpi, ordinary_rate
        )
        _, ftc = _working_year_us_tax(
            taxable_ils,
            vest_usd,
            sold,
            fx,
            salary_tax,
            il_vest_tax,
            espp_il_tax,
            scenario,
            book,
            year,
            us_factor,
            pool,
            prior_owed,
        )
        return ftc.owed_usd

    if owed_after(0.0) <= 1e-6:
        return 0.0
    if owed_after(held) > 1e-6:
        return held
    low, high = 0.0, held
    for _ in range(40):
        mid = (low + high) / 2.0
        if owed_after(mid) <= 1e-6:
            high = mid
        else:
            low = mid
    return high


def _retired_nvda_sale(
    lots: list[Lot],
    lot_ids: list[int],
    shares_to_sell: float,
    mark: float,
    year_end: date,
    fx: float,
    scenario: Scenario,
    cpi: float,
    brackets: list[tuple[float, float]],
    credit_point: float,
    surtax_threshold: float,
    credit_points: float | None = None,
) -> dict:
    """Tax an NVDA sale after quitting, using progressive brackets instead of the salary rate."""
    preview_lots = [Lot(lot.kind, lot.shares, lot.acquired, lot.basis_usd, lot.vest_fmv_usd, lot.offering_fmv_usd, lot.qualified_on) for lot in lots]
    _, _, sold = _sell_lots(preview_lots, list(lot_ids), shares_to_sell, mark, year_end, fx, scenario, cpi, 0.0)
    employment_tax = israeli_salary_tax(
        gross_ils=sold["employment_ils"],
        brackets=brackets,
        credit_points=scenario.num("il_credit_points", 2.75) if credit_points is None else credit_points,
        credit_point_value_ils=credit_point,
        pension_employee_ils=0.0,
        pension_credit_rate=0.0,
        calibration_credit_ils=0.0,
        surtax_rate=scenario.num("il_surtax_rate", 0.03),
        surtax_threshold_ils=surtax_threshold,
    )
    # ordinary_rate 0 leaves only the capital-gains slice in il_tax_ils.
    employment_due = employment_tax.income_tax + employment_tax.surtax
    sold["il_income_tax_ils"] += employment_due
    sold["il_tax_ils"] += employment_due
    sold["marginal"] = marginal_rate(sold["employment_ils"], brackets) if sold["employment_ils"] else brackets[0][1]
    return sold


def _net_from_ib_sale(sell_usd: float, ib: float, ib_basis: float, fx: float, cgt: float) -> tuple[float, float, float]:
    if sell_usd <= 0 or ib <= 0:
        return 0.0, 0.0, 0.0
    sell_usd = min(sell_usd, ib)
    gain_usd = max(0.0, ib - ib_basis) * (sell_usd / ib)
    tax_ils = gain_usd * fx * cgt
    net_ils = sell_usd * fx - tax_ils
    return net_ils, tax_ils, gain_usd


def _sell_ib_for_net(
    need_ils: float, ib: float, ib_basis: float, fx: float, cgt: float
) -> tuple[float, float, float, float]:
    """Sell the smallest IB amount whose after-tax proceeds cover need_ils."""
    if need_ils <= 1e-6 or ib <= 0:
        return 0.0, 0.0, 0.0, 0.0
    full_net, _, _ = _net_from_ib_sale(ib, ib, ib_basis, fx, cgt)
    if full_net >= need_ils:
        low, high = 0.0, ib
        for _ in range(40):
            mid = (low + high) / 2.0
            net, _, _ = _net_from_ib_sale(mid, ib, ib_basis, fx, cgt)
            if net >= need_ils:
                high = mid
            else:
                low = mid
        sell_usd = high
    else:
        sell_usd = ib
    net, tax, gain = _net_from_ib_sale(sell_usd, ib, ib_basis, fx, cgt)
    return sell_usd, net, tax, gain


def _sell_nvda_for_net(
    need_ils: float,
    lots: list[Lot],
    lot_ids: list[int],
    mark: float,
    year_end: date,
    fx: float,
    scenario: Scenario,
    cpi: float,
    brackets: list[tuple[float, float]],
    credit_point: float,
    surtax_threshold: float,
    credit_points: float | None = None,
) -> tuple[dict | None, list[Lot], list[int], float]:
    """Sell the smallest NVDA amount whose after-tax proceeds cover need_ils."""
    shares_held = sum(lot.shares for lot in lots)
    if need_ils <= 1e-6 or shares_held <= 1e-9 or mark <= 0:
        return None, lots, lot_ids, 0.0

    def net_from_shares(shares: float) -> float:
        sold = _retired_nvda_sale(
            lots, lot_ids, shares, mark, year_end, fx, scenario, cpi, brackets, credit_point, surtax_threshold, credit_points
        )
        return sold["proceeds_usd"] * fx - sold["il_tax_ils"]

    if net_from_shares(shares_held) >= need_ils:
        low, high = 0.0, shares_held
        for _ in range(40):
            mid = (low + high) / 2.0
            if net_from_shares(mid) >= need_ils:
                high = mid
            else:
                low = mid
        sell_shares = high
    else:
        sell_shares = shares_held
    sold = _retired_nvda_sale(
        lots, lot_ids, sell_shares, mark, year_end, fx, scenario, cpi, brackets, credit_point, surtax_threshold, credit_points
    )
    lots, lot_ids, _ = _sell_lots(
        lots, lot_ids, sell_shares, mark, year_end, fx, scenario, cpi, 0.0
    )
    net = sold["proceeds_usd"] * fx - sold["il_tax_ils"]
    return sold, lots, lot_ids, net


def _withdraw_for_spending(
    need_ils: float,
    cash: float,
    vintages: list[Vintage],
    lock_years: int,
    year: int,
    unlock_year: int,
    ib: float,
    ib_basis: float,
    lots: list[Lot],
    lot_ids: list[int],
    mark: float,
    year_end: date,
    fx: float,
    scenario: Scenario,
    cpi: float,
    brackets: list[tuple[float, float]],
    credit_point: float,
    surtax_threshold: float,
    credit_points: float | None = None,
) -> dict:
    """Raise only enough after-tax cash to cover this year's spending.

    Order: cash, then IB and NVDA together in the mix set by
    post_fire_nvda_withdraw_share, then hishtalmut. If one taxable account
    cannot cover its share, the other covers the rest. Hishtalmut stays
    invested until those accounts cannot cover spending.
    """
    cgt = scenario.num("il_cgt_rate", 0.25)
    nvda_share = min(1.0, max(0.0, scenario.num("post_fire_nvda_withdraw_share", 0.6)))
    drawn = {
        "cash_ils": 0.0,
        "kh_ils": 0.0,
        "ib_usd": 0.0,
        "ib_tax_ils": 0.0,
        "ib_gain_usd": 0.0,
        "nvda": None,
        "unfunded_ils": 0.0,
        "vintages": list(vintages),
    }
    from_cash = min(cash, need_ils)
    drawn["cash_ils"] = from_cash
    need_ils -= from_cash

    nvda_need = need_ils * nvda_share
    ib_need = need_ils - nvda_need
    sell_usd, ib_net, ib_tax, ib_gain = _sell_ib_for_net(ib_need, ib, ib_basis, fx, cgt)
    drawn["ib_usd"] = sell_usd
    drawn["ib_tax_ils"] = ib_tax
    drawn["ib_gain_usd"] = ib_gain
    ib_left = ib - sell_usd
    basis_left = ib_basis * (ib_left / ib) if ib > 0 else 0.0
    nvda_need += max(0.0, ib_need - ib_net)
    need_ils -= ib_net

    sold, lots, lot_ids, nvda_net = _sell_nvda_for_net(
        nvda_need,
        lots,
        lot_ids,
        mark,
        year_end,
        fx,
        scenario,
        cpi,
        brackets,
        credit_point,
        surtax_threshold,
        credit_points,
    )
    drawn["nvda"] = sold
    need_ils -= nvda_net

    if need_ils > 1e-6 and ib_left > 0:
        extra_usd, extra_net, extra_tax, extra_gain = _sell_ib_for_net(
            need_ils, ib_left, basis_left, fx, cgt
        )
        drawn["ib_usd"] += extra_usd
        drawn["ib_tax_ils"] += extra_tax
        drawn["ib_gain_usd"] += extra_gain
        need_ils -= extra_net

    kept = []
    for vintage in sorted(vintages, key=lambda item: item.year):
        eligible = year >= unlock_year
        if need_ils > 1e-6 and eligible and vintage.amount_ils > 0:
            take = min(vintage.amount_ils, need_ils)
            drawn["kh_ils"] += take
            need_ils -= take
            vintage = Vintage(vintage.year, vintage.amount_ils - take)
        if vintage.amount_ils > 1e-6:
            kept.append(vintage)
    drawn["vintages"] = kept

    drawn["lots"] = lots
    drawn["lot_ids"] = lot_ids
    drawn["unfunded_ils"] = max(0.0, need_ils)
    drawn["cash"] = cash - drawn["cash_ils"]
    return drawn


def simulate_scenario(
    facts: Facts,
    scenario: Scenario,
    book: ScenarioBook,
    calibration_credit_ils: float,
) -> list[dict]:
    start_year = scenario.integer("start_year", facts.ib_as_of.year + 1)
    horizon = scenario.integer("horizon_end_year", start_year + 20)
    fx = scenario.num("fx_ils_per_usd", facts.ib_fx)
    cpi = scenario.num("cpi", 0.025)
    us_cpi = scenario.num("us_cpi", 0.025)
    price0 = scenario.num("nvda_price_usd", facts.nvda_price_usd) or facts.nvda_price_usd
    cagr = scenario.num("nvda_cagr")
    age0 = scenario.integer("age_at_end_of_2026", 26)
    path = PricePath(
        facts.ib_as_of,
        price0,
        cagr,
        book.price_overrides.get(scenario.name, {}),
        horizon + 5,
    )

    lots = _lots_from_facts(facts)
    next_id = len(lots)
    lot_ids = list(range(len(lots)))

    scheduled = [(vest.vest_date, vest.shares) for vest in facts.future_vests]
    grant_schedule = _new_grant_schedule(scenario, facts, start_year, horizon, path)
    scheduled.extend(_future_grant_vests(scenario, facts, start_year, horizon, path))

    pay_periods = _pay_periods(facts, scenario, horizon)
    ib = facts.ib_usd
    ib_basis = facts.ib_basis_usd
    cash = scenario.num("cash_ils")
    pension = scenario.num("pension_balance_ils")
    kh_balance = facts.kh_balance_ils or scenario.num("kh_balance_ils")
    lock_years = scenario.integer("kh_lock_years", 6)
    unlock_year = scenario.integer("kh_existing_unlock_year", start_year + lock_years)
    if facts.kh_liquidity_date is not None:
        unlock_year = facts.kh_liquidity_date.year
    vintages = []
    if kh_balance:
        vintages.append(Vintage(unlock_year - lock_years, kh_balance))

    pool: list[tuple[int, float]] = []
    opening_carry = scenario.num("opening_ftc_carry_usd")
    if opening_carry:
        pool.append((start_year - 1, opening_carry))
    prior_owed = 0.0

    rows = []
    snap_price = price0
    snap_nvda = sum(lot.shares for lot in lots) * snap_price
    snap_eligible = sum(v.amount_ils for v in vintages) if facts.ib_as_of.year >= unlock_year else 0.0
    snap_liquid_usd, snap_liquid_ils = _liquid(ib, snap_nvda, snap_eligible, cash, facts.ib_fx)
    spending0 = annual_spending_today(scenario)
    withdrawal_rate = scenario.num("withdrawal_rate", 0.04) or 0.04
    snap_after_tax, snap_withdrawal_tax, _ = _after_tax_liquid(
        ib,
        ib_basis,
        lots,
        snap_price,
        facts.ib_as_of,
        snap_eligible,
        cash,
        facts.ib_fx,
        scenario,
        scenario.num("cpi", 0.025),
    )
    rows.append(
        _row(
            scenario.name,
            facts.ib_as_of.year,
            "snapshot",
            age0,
            facts.ib_fx,
            1.0,
            snap_price,
            ib,
            sum(lot.shares for lot in lots),
            snap_nvda,
            kh_balance,
            snap_eligible,
            pension,
            cash,
            snap_liquid_usd,
            snap_liquid_ils,
            snap_liquid_ils,
            spending0,
            spending0,
            withdrawal_rate,
            snap_after_tax,
            snap_after_tax,
            snap_withdrawal_tax,
        )
    )

    retired = False
    for year in range(start_year, horizon + 1):
        year_end = date(year, 12, 31)
        age = age0 + (year - 2026)
        cpi_factor = _inflation_factor(year, cpi)
        il_factor = _bracket_factor(year, cpi, scenario.integer("il_brackets_frozen_through", 2027))
        us_factor = _us_factor(year, us_cpi)
        if retired:
            spending = fire_spending_for_year(scenario, year, cpi)
            shock = sum(amount for shock_year, amount, _ in book.shocks if shock_year == year)
            brackets = inflate_brackets(book.il_brackets, il_factor)
            credit_point = scenario.num("il_credit_point_ils", 2904) * il_factor
            surtax_threshold = scenario.num("il_surtax_threshold_ils", 721560) * il_factor
            us_brackets = inflate_brackets(book.us_brackets, us_factor)
            std_deduction = scenario.num("us_standard_deduction", 16100) * us_factor
            ltcg_zero = book.ltcg_zero_cap * us_factor
            ltcg_fifteen = book.ltcg_fifteen_cap * us_factor

            vintages = [
                Vintage(vintage.year, vintage.amount_ils * (1.0 + scenario.num("kh_return")))
                for vintage in vintages
            ]
            pension = pension * (1.0 + scenario.num("pension_return"))
            net_return = scenario.num("ib_nominal_return") - scenario.num("ib_tax_drag")
            ib = ib * (1.0 + net_return)
            mark = path.on(year_end)
            pension_income = _pension_income(pension, withdrawal_rate, age, scenario)
            side_job = _side_job_tax(
                side_job_gross_for_year(scenario, year, cpi),
                scenario,
                brackets,
                credit_point,
                surtax_threshold,
                il_factor,
            )
            cash += side_job["net_ils"]
            spending_need = max(0.0, spending - pension_income - side_job["net_ils"])
            drawn = _withdraw_for_spending(
                spending_need + shock,
                cash,
                vintages,
                lock_years,
                year,
                unlock_year,
                ib,
                ib_basis,
                lots,
                lot_ids,
                mark,
                year_end,
                fx,
                scenario,
                cpi,
                brackets,
                credit_point,
                surtax_threshold,
                side_job["credit_points_left"],
            )
            cash = drawn["cash"]
            vintages = drawn["vintages"]
            lots = drawn["lots"]
            lot_ids = drawn["lot_ids"]
            if drawn["ib_usd"] > 0 and ib > 0:
                frac = drawn["ib_usd"] / ib
                ib_basis = max(0.0, ib_basis * (1.0 - frac))
                ib -= drawn["ib_usd"]
            nvda_sale = drawn["nvda"] or {
                "shares": 0.0,
                "proceeds_usd": 0.0,
                "il_tax_ils": 0.0,
                "il_income_tax_ils": 0.0,
                "il_capital_tax_ils": 0.0,
                "employment_ils": 0.0,
                "us_ordinary": 0.0,
                "us_short": 0.0,
                "us_long": 0.0,
                "marginal": brackets[0][1],
            }
            us_long = max(0.0, nvda_sale["us_long"]) + drawn["ib_gain_usd"]
            us_short = nvda_sale["us_short"]
            if us_long < 0:
                us_short += us_long
                us_long = 0.0
            us_ordinary_income = nvda_sale["us_ordinary"] + us_short + side_job["gross_ils"] / fx
            us_tax = us_income_tax(
                ordinary_income_usd=us_ordinary_income,
                long_term_gain_usd=us_long,
                standard_deduction_usd=std_deduction,
                ordinary_brackets=us_brackets,
                ltcg_zero_cap_usd=ltcg_zero,
                ltcg_fifteen_cap_usd=ltcg_fifteen,
                niit_rate=scenario.num("us_niit_rate", 0.038),
                niit_threshold_usd=scenario.num("us_niit_threshold_usd", 200000) * us_factor,
            )
            us_marginal = us_marginal_rate(
                us_ordinary_income,
                us_long,
                std_deduction,
                us_brackets,
                ltcg_zero,
                ltcg_fifteen,
            )
            il_equity_tax = drawn["ib_tax_ils"] + nvda_sale["il_tax_ils"]
            ftc = apply_foreign_tax_credit(
                year=year,
                us_tax_usd=us_tax,
                creditable_ils=il_equity_tax + side_job["income_tax_ils"] + side_job["surtax_ils"] + side_job["bl_ils"],
                fx_ils_per_usd=fx,
                pool=pool,
                carry_years=scenario.integer("ftc_carry_years", 10),
                prior_owed_usd=prior_owed,
                enabled=scenario.flag("ftc_enabled"),
            )
            pool = ftc.pool
            prior_owed = ftc.owed_usd
            # US tax still owed is paid from cash, or left as unfunded spending.
            us_cash_ils = ftc.owed_usd * fx - ftc.refund_usd * fx
            if us_cash_ils > 0:
                paid = min(cash, us_cash_ils)
                cash -= paid
                drawn["unfunded_ils"] += us_cash_ils - paid
            elif us_cash_ils < 0:
                cash -= us_cash_ils

            eligible = sum(v.amount_ils for v in vintages) if year >= unlock_year else 0.0
            kh_balance = sum(v.amount_ils for v in vintages)
            shares_held = sum(lot.shares for lot in lots)
            nvda_usd = shares_held * mark
            liquid_usd, liquid_ils = _liquid(ib, nvda_usd, eligible, cash, fx)
            after_tax_liquid, withdrawal_tax, _ = _after_tax_liquid(
                ib,
                ib_basis,
                lots,
                mark,
                year_end,
                eligible,
                cash,
                fx,
                scenario,
                cpi,
                True,
                brackets,
                credit_point,
                surtax_threshold,
            )
            gross_withdrawal = (
                drawn["cash_ils"]
                + drawn["kh_ils"]
                + drawn["ib_usd"] * fx
                + nvda_sale["proceeds_usd"] * fx
            )
            rows.append(
                _row(
                    scenario.name,
                    year,
                    "retired",
                    age,
                    fx,
                    cpi_factor,
                    mark,
                    ib,
                    shares_held,
                    nvda_usd,
                    kh_balance,
                    eligible,
                    pension,
                    cash,
                    liquid_usd,
                    liquid_ils,
                    liquid_ils / cpi_factor,
                    spending,
                    spending_need,
                    withdrawal_rate,
                    after_tax_liquid,
                    after_tax_liquid / cpi_factor,
                    withdrawal_tax,
                    fire_spending=spending,
                    fire_need=max(0.0, spending - pension_income - side_job["net_ils"]),
                    extra={
                        "base_salary_ils": 0.0,
                        "gross_salary_ils": 0.0,
                        "monthly_gross_salary_ils": 0.0,
                        "taxable_gross_ils": 0.0,
                        "monthly_taxable_gross_ils": 0.0,
                        "monthly_net_pay_ils": 0.0,
                        "side_job_gross_ils": side_job["gross_ils"],
                        "side_job_net_ils": side_job["net_ils"],
                        "il_marginal_rate": nvda_sale["marginal"] if nvda_sale["employment_ils"] else 0.0,
                        "raise_rate": 0.0,
                        "il_salary_tax_ils": side_job["income_tax_ils"] + side_job["surtax_ils"],
                        "bl_health_ils": side_job["bl_ils"] + side_job["health_ils"],
                        "employee_pension_ils": 0.0,
                        "employee_kh_ils": 0.0,
                        "employer_pension_ils": 0.0,
                        "employer_kh_ils": 0.0,
                        "espp_contrib_ils": 0.0,
                        "espp_shares": 0.0,
                        "espp_bargain_usd": 0.0,
                        "rsu_grant_usd": 0.0,
                        "rsu_grant_shares": 0.0,
                        "rsu_vest_shares": 0.0,
                        "rsu_vest_usd": 0.0,
                        "shares_sold": nvda_sale["shares"],
                        "sale_proceeds_usd": nvda_sale["proceeds_usd"] + drawn["ib_usd"],
                        "sale_income_ils": drawn["ib_usd"] * fx + nvda_sale["proceeds_usd"] * fx,
                        "il_equity_tax_ils": il_equity_tax,
                        "nvda_sale_income_tax_ils": nvda_sale["il_income_tax_ils"],
                        "ib_sale_capital_tax_ils": drawn["ib_tax_ils"],
                        "nvda_sale_capital_tax_ils": nvda_sale["il_capital_tax_ils"],
                        "ib_nvda_sale_capital_tax_ils": drawn["ib_tax_ils"] + nvda_sale["il_capital_tax_ils"],
                        "ib_nvda_sale_tax_ils": drawn["ib_tax_ils"] + nvda_sale["il_tax_ils"],
                        "us_tax_usd": us_tax,
                        "us_marginal_rate": us_marginal,
                        "ftc_used_usd": ftc.used_usd,
                        "us_tax_owed_usd": ftc.owed_usd,
                        "ftc_refund_usd": ftc.refund_usd,
                        "ftc_carry_usd": ftc.carry_usd,
                        "savings_to_ib_ils": 0.0,
                        "shock_ils": shock,
                        "net_pay_ils": 0.0,
                        "pension_income_ils": pension_income,
                        "gross_withdrawal_ils": gross_withdrawal,
                        "monthly_gross_withdrawal_ils": gross_withdrawal / 12.0,
                        "withdrawal_cash_ils": drawn["cash_ils"],
                        "withdrawal_kh_ils": drawn["kh_ils"],
                        "withdrawal_ib_ils": drawn["ib_usd"] * fx,
                        "withdrawal_nvda_ils": nvda_sale["proceeds_usd"] * fx,
                        "unfunded_spending_ils": drawn["unfunded_ils"],
                    },
                )
            )
            continue
        marginal = _il_marginal_rate(scenario, year)
        il_brackets = cap_brackets(inflate_brackets(book.il_brackets, il_factor), marginal)
        us_brackets = inflate_brackets(book.us_brackets, us_factor)
        credit_point = scenario.num("il_credit_point_ils", 2904) * il_factor
        surtax_threshold = scenario.num("il_surtax_threshold_ils", 721560) * il_factor
        std_deduction = scenario.num("us_standard_deduction", 16100) * us_factor
        ltcg_zero = book.ltcg_zero_cap * us_factor
        ltcg_fifteen = book.ltcg_fifteen_cap * us_factor

        pay = _annual_payslip(pay_periods, year, scenario, il_factor, marginal)
        annual_base = pay["base"]
        raise_rate = pay["raise_rate"]
        gross = pay["cash"]
        taxable = pay["taxable"]
        social_ils = pay["social"]
        bl_ils = pay["bl"]
        health_ils = pay["health"]
        pension_employee = pay["employee_pension"]
        kh_employee = pay["employee_kh"]
        espp_contrib = pay["espp"]
        employer_pension = pay["employer_pension"]
        employer_kh = pay["employer_kh"]

        salary_tax = israeli_salary_tax(
            gross_ils=taxable,
            brackets=il_brackets,
            credit_points=scenario.num("il_credit_points", 2.75),
            credit_point_value_ils=credit_point,
            pension_employee_ils=pension_employee,
            pension_credit_rate=scenario.num("il_pension_credit_rate", 0.35),
            calibration_credit_ils=calibration_credit_ils * il_factor,
            surtax_rate=scenario.num("il_surtax_rate", 0.03),
            surtax_threshold_ils=surtax_threshold,
            social_ils=social_ils,
            bituach_leumi_ils=bl_ils,
            health_tax_ils=health_ils,
        )

        # Income-track vest tax is computed after vest values are known.
        vest_shares = 0.0
        vest_usd = 0.0
        year_vests = [(when, shares) for when, shares in scheduled if when.year == year]
        new_lots: list[tuple[int, Lot]] = []
        for when, shares in year_vests:
            vest_price = path.on(when)
            vest_shares += shares
            vest_usd += shares * vest_price
            lot = Lot("rsu", shares, when, vest_price, vest_price, 0.0)
            new_lots.append((next_id, lot))
            next_id += 1

        espp_shares = 0.0
        espp_bargain_usd = 0.0
        espp_il_tax = 0.0
        for month, day in ((2, 28), (8, 31)):
            purchase_date = date(year, month, day)
            lookback_month = month - 6
            lookback_year = year
            if lookback_month <= 0:
                lookback_month += 12
                lookback_year -= 1
            lookback_date = date(lookback_year, lookback_month, min(day, 28))
            purchase_fmv = path.on(purchase_date)
            lookback_price = path.on(lookback_date)
            purchase_price = _espp_purchase_price(
                lookback_price,
                purchase_fmv,
                scenario.num("espp_discount", 0.15),
                scenario.flag("espp_lookback"),
            )
            half_contrib_usd = (espp_contrib / 2.0) / fx
            if purchase_price <= 0:
                continue
            bought = half_contrib_usd / purchase_price
            espp_shares += bought
            bargain = bought * max(0.0, purchase_fmv - purchase_price)
            espp_bargain_usd += bargain
            # Section 102 trustee: the discount is employment income at sale, not at purchase.
            qualified_on = date(lookback_year + 2, lookback_month, min(day, 28))
            lot = Lot("espp", bought, purchase_date, purchase_price, purchase_fmv, lookback_price, qualified_on)
            new_lots.append((next_id, lot))
            next_id += 1

        for lot_id, lot in new_lots:
            lots.append(lot)
            lot_ids.append(lot_id)

        # Income track: vest value is Israeli employment income this year.
        il_vest_tax = 0.0
        if scenario.text("section_102_track", "capital").lower() == "income" and vest_usd > 0:
            combined = israeli_salary_tax(
                gross_ils=taxable + vest_usd * fx,
                brackets=il_brackets,
                credit_points=scenario.num("il_credit_points", 2.75),
                credit_point_value_ils=credit_point,
                pension_employee_ils=pension_employee,
                pension_credit_rate=scenario.num("il_pension_credit_rate", 0.35),
                calibration_credit_ils=calibration_credit_ils * il_factor,
                surtax_rate=scenario.num("il_surtax_rate", 0.03),
                surtax_threshold_ils=surtax_threshold,
            )
            salary_only = salary_tax.income_tax + salary_tax.surtax
            il_vest_tax = max(0.0, combined.income_tax + combined.surtax - salary_only)

        mark = path.on(year_end)
        # ESPP stays held. Until FIRE, sell only the RSU shares needed to use FTC
        # and bring US tax, including vest tax, to 0. Oldest lots go first.
        sale_rule = scenario.text("rsu_sale_rule", "ftc_zero").lower()
        held_rsu = sum(lot.shares for lot in lots if lot.kind == "rsu")
        if sale_rule == "fraction":
            sale_fraction = min(1.0, max(0.0, scenario.num("rsu_annual_sale_fraction", 0.10)))
            shares_to_sell = held_rsu * sale_fraction
        else:
            shares_to_sell = _shares_to_zero_us_tax(
                lots,
                lot_ids,
                mark,
                year,
                year_end,
                fx,
                scenario,
                cpi,
                marginal,
                taxable,
                vest_usd,
                salary_tax,
                il_vest_tax,
                espp_il_tax,
                book,
                us_factor,
                pool,
                prior_owed,
            )
        lots, lot_ids, sold = _sell_working_rsu(
            lots, lot_ids, shares_to_sell, mark, year, year_end, fx, scenario, cpi, marginal
        )
        sold_shares = sold["shares"]
        sale_proceeds = sold["proceeds_usd"]
        il_sale_tax = sold["il_tax_ils"]
        us_marginal = us_marginal_rate(
            taxable / fx + vest_usd + sold["us_ordinary"] + sold["us_short"],
            max(0.0, sold["us_long"]),
            std_deduction,
            us_brackets,
            ltcg_zero,
            ltcg_fifteen,
        )
        us_tax, ftc = _working_year_us_tax(
            taxable,
            vest_usd,
            sold,
            fx,
            salary_tax,
            il_vest_tax,
            espp_il_tax,
            scenario,
            book,
            year,
            us_factor,
            pool,
            prior_owed,
        )
        il_equity_tax = il_sale_tax + il_vest_tax + espp_il_tax
        pool = ftc.pool
        prior_owed = ftc.owed_usd

        net_pay = (
            gross
            - salary_tax.total
            - pension_employee
            - kh_employee
            - espp_contrib
        )
        spending = pre_fire_spending_for_year(scenario, year, cpi, start_year)
        fire_budget = fire_spending_for_year(scenario, year, cpi)
        shock = sum(amount for shock_year, amount, _ in book.shocks if shock_year == year)
        # Israeli equity tax paid in cash this year, plus US tax still owed, plus any shock.
        cash_tax_ils = il_vest_tax + espp_il_tax + ftc.owed_usd * fx - ftc.refund_usd * fx
        # Sale tax was withheld from proceeds already.
        savings = net_pay - spending - cash_tax_ils - shock
        sale_net_usd = sale_proceeds - il_sale_tax / fx

        # Hishtalmut and pension grow, then new contributions are added.
        grown = []
        for vintage in vintages:
            grown.append(Vintage(vintage.year, vintage.amount_ils * (1.0 + scenario.num("kh_return"))))
        vintages = grown
        deposit = kh_employee + employer_kh
        if deposit:
            vintages.append(Vintage(year, deposit * (1.0 + scenario.num("kh_return")) ** 0.5))
        eligible = 0.0
        kept_vintages = []
        kh_to_ib = 0.0
        for vintage in vintages:
            if year >= unlock_year:
                eligible += vintage.amount_ils
                if scenario.flag("kh_withdraw_when_eligible"):
                    kh_to_ib += vintage.amount_ils
                else:
                    kept_vintages.append(vintage)
            else:
                kept_vintages.append(vintage)
        if scenario.flag("kh_withdraw_when_eligible"):
            eligible = 0.0
        vintages = kept_vintages
        kh_balance = sum(v.amount_ils for v in vintages)

        pension = pension * (1.0 + scenario.num("pension_return"))
        pension += (pension_employee + employer_pension) * (1.0 + scenario.num("pension_return")) ** 0.5

        net_return = scenario.num("ib_nominal_return") - scenario.num("ib_tax_drag")
        inflow_usd = savings / fx + sale_net_usd + kh_to_ib / fx
        ib = ib * (1.0 + net_return) + inflow_usd * ((1.0 + net_return) ** 0.5)
        ib_basis = max(0.0, ib_basis + inflow_usd)
        if ib < 0:
            # Pull from cash before letting the brokerage balance go negative.
            cash += ib * fx
            ib = 0.0
            ib_basis = 0.0
        if cash < 0:
            cash = 0.0

        shares_held = sum(lot.shares for lot in lots)
        nvda_usd = shares_held * mark
        liquid_usd, liquid_ils = _liquid(ib, nvda_usd, eligible, cash, fx)
        pension_income = _pension_income(pension, withdrawal_rate, age, scenario)
        spending_need = max(0.0, spending - pension_income)
        side_job = _side_job_tax(
            side_job_gross_for_year(scenario, year, cpi),
            scenario,
            inflate_brackets(book.il_brackets, il_factor),
            credit_point,
            surtax_threshold,
            il_factor,
        )
        fire_need = max(0.0, fire_budget - pension_income - side_job["net_ils"])
        real_liquid = liquid_ils / cpi_factor
        after_tax_liquid, withdrawal_tax, _ = _after_tax_liquid(
            ib,
            ib_basis,
            lots,
            mark,
            year_end,
            eligible,
            cash,
            fx,
            scenario,
            cpi,
        )
        rows.append(
            _row(
                scenario.name,
                year,
                "projection",
                age,
                fx,
                cpi_factor,
                mark,
                ib,
                shares_held,
                nvda_usd,
                kh_balance,
                eligible,
                pension,
                cash,
                liquid_usd,
                liquid_ils,
                real_liquid,
                spending,
                spending_need,
                withdrawal_rate,
                after_tax_liquid,
                after_tax_liquid / cpi_factor,
                withdrawal_tax,
                fire_spending=fire_budget,
                fire_need=fire_need,
                extra={
                    "base_salary_ils": annual_base,
                    "gross_salary_ils": gross,
                    "monthly_gross_salary_ils": pay["monthly_cash"],
                    "taxable_gross_ils": taxable,
                    "monthly_taxable_gross_ils": pay["monthly_taxable"],
                    "il_marginal_rate": marginal,
                    "raise_rate": raise_rate,
                    "il_salary_tax_ils": salary_tax.income_tax + salary_tax.surtax,
                    "bl_health_ils": salary_tax.bituach_and_health,
                    "employee_pension_ils": pension_employee,
                    "employee_kh_ils": kh_employee,
                    "employer_pension_ils": employer_pension,
                    "employer_kh_ils": employer_kh,
                    "espp_contrib_ils": espp_contrib,
                    "espp_shares": espp_shares,
                    "espp_bargain_usd": espp_bargain_usd,
                    "rsu_grant_usd": sum(usd for _, grant_date, usd, _ in grant_schedule if grant_date.year == year),
                    "rsu_grant_shares": sum(shares for _, grant_date, _, shares in grant_schedule if grant_date.year == year),
                    "rsu_vest_shares": vest_shares,
                    "rsu_vest_usd": vest_usd,
                    "shares_sold": sold_shares,
                    "sale_proceeds_usd": sale_proceeds,
                    "sale_income_ils": sale_proceeds * fx,
                    "il_equity_tax_ils": il_equity_tax,
                    "nvda_sale_income_tax_ils": sold["il_income_tax_ils"],
                    "ib_sale_capital_tax_ils": 0.0,
                    "nvda_sale_capital_tax_ils": sold["il_capital_tax_ils"],
                    "ib_nvda_sale_capital_tax_ils": sold["il_capital_tax_ils"],
                    "ib_nvda_sale_tax_ils": sold["il_tax_ils"],
                    "us_tax_usd": us_tax,
                    "us_marginal_rate": us_marginal,
                    "ftc_used_usd": ftc.used_usd,
                    "us_tax_owed_usd": ftc.owed_usd,
                    "ftc_refund_usd": ftc.refund_usd,
                    "ftc_carry_usd": ftc.carry_usd,
                    "savings_to_ib_ils": savings,
                    "shock_ils": shock,
                    "net_pay_ils": net_pay,
                    "monthly_net_pay_ils": net_pay / 12.0,
                    "pension_income_ils": pension_income,
                    "side_job_gross_ils": 0.0,
                    "side_job_net_ils": 0.0,
                },
            )
        )
        if rows[-1].get("fire"):
            # The FIRE year is still a working year. Quit after it and drop unvested RSUs.
            retired = True
            scheduled = []
    return rows


def _row(
    scenario: str,
    year: int,
    kind: str,
    age: int,
    fx: float,
    cpi_factor: float,
    price: float,
    ib_usd: float,
    shares: float,
    nvda_usd: float,
    kh: float,
    kh_eligible: float,
    pension: float,
    cash: float,
    liquid_usd: float,
    liquid_ils: float,
    real_liquid: float,
    spending: float,
    spending_need: float,
    withdrawal_rate: float,
    after_tax_liquid_ils: float,
    real_after_tax_liquid_ils: float,
    withdrawal_tax_ils: float,
    extra: dict | None = None,
    fire_spending: float | None = None,
    fire_need: float | None = None,
) -> dict:
    fire_budget = spending if fire_spending is None else fire_spending
    fire_spending_need = spending_need if fire_need is None else fire_need
    years_covered = after_tax_liquid_ils / fire_budget if fire_budget else 0.0
    nvda_ils = nvda_usd * fx
    keep_ratio = (after_tax_liquid_ils / liquid_ils) if liquid_ils > 0 else 1.0
    keep_ratio = min(1.0, max(0.0, keep_ratio))
    gross_withdrawal = fire_spending_need / keep_ratio if keep_ratio else fire_spending_need
    row = {
        "scenario": scenario,
        "year": year,
        "kind": kind,
        "age": age,
        "fx": fx,
        "cpi_index": cpi_factor,
        "nvda_price_usd": price,
        "ib_usd": ib_usd,
        "ib_ils": ib_usd * fx,
        "nvda_shares": shares,
        "nvda_usd": nvda_usd,
        "nvda_ils": nvda_usd * fx,
        "kh_ils": kh,
        "kh_eligible_ils": kh_eligible,
        "pension_ils": pension,
        "cash_ils": cash,
        "liquid_usd": liquid_usd,
        "liquid_ils": liquid_ils,
        "real_liquid_ils": real_liquid,
        "after_tax_liquid_ils": after_tax_liquid_ils,
        "real_after_tax_liquid_ils": real_after_tax_liquid_ils,
        "withdrawal_tax_ils": withdrawal_tax_ils,
        "nvda_sale_income_tax_ils": 0.0,
        "ib_sale_capital_tax_ils": 0.0,
        "nvda_sale_capital_tax_ils": 0.0,
        "ib_nvda_sale_capital_tax_ils": 0.0,
        "ib_nvda_sale_tax_ils": 0.0,
        "total_nw_ils": liquid_ils + (kh - kh_eligible) + pension,
        "spending_ils": spending,
        "monthly_spending_ils": spending / 12.0,
        "spending_need_ils": spending_need,
        "monthly_spending_need_ils": spending_need / 12.0,
        "gross_withdrawal_ils": gross_withdrawal,
        "monthly_gross_withdrawal_ils": gross_withdrawal / 12.0,
        "years_of_spending": years_covered,
        "nvda_pct_of_liquid": (nvda_ils / liquid_ils) if liquid_ils else 0.0,
        "withdrawal_rate": withdrawal_rate,
        "fire_budget_ils": fire_budget,
        "fire": fire_spending_need <= 0 or after_tax_liquid_ils >= fire_spending_need / withdrawal_rate,
        "side_job_gross_ils": 0.0,
        "side_job_net_ils": 0.0,
    }
    if extra:
        row.update(extra)
    return row


def calibrate(facts: Facts, scenario: Scenario, book: ScenarioBook, credit: float) -> dict:
    """Replay the latest salary month as a full year and compare savings with To IB."""
    gross = facts.monthly_gross_ils * 12.0
    base = facts.monthly_base_ils * 12.0
    pension = base * scenario.num("pension_employee_rate", 0.07)
    kh_ceiling = scenario.num("kh_salary_ceiling_ils", 15712)
    kh = min(facts.monthly_base_ils, kh_ceiling) * scenario.num("kh_employee_rate", 0.025) * 12.0
    espp = base * facts.espp_pct
    tax = israeli_salary_tax(
        gross_ils=gross,
        brackets=book.il_brackets,
        credit_points=scenario.num("il_credit_points", 2.75),
        credit_point_value_ils=scenario.num("il_credit_point_ils", 2904),
        pension_employee_ils=pension,
        pension_credit_rate=scenario.num("il_pension_credit_rate", 0.35),
        calibration_credit_ils=credit,
        surtax_rate=scenario.num("il_surtax_rate", 0.03),
        surtax_threshold_ils=scenario.num("il_surtax_threshold_ils", 721560),
        social_ils=_monthly_social_tax(facts.monthly_gross_ils, scenario, 1.0) * 12.0,
        bituach_leumi_ils=_monthly_social_parts(facts.monthly_gross_ils, scenario, 1.0)[0] * 12.0,
        health_tax_ils=_monthly_social_parts(facts.monthly_gross_ils, scenario, 1.0)[1] * 12.0,
    )
    net = gross - tax.total - pension - kh - espp
    spending = facts.observed_annual_spending_ils
    # Salary-only US tax, with FTC, so the check includes a possible US bill.
    fx = scenario.num("fx_ils_per_usd", facts.ib_fx)
    us_tax = us_income_tax(
        ordinary_income_usd=gross / fx,
        long_term_gain_usd=0.0,
        standard_deduction_usd=scenario.num("us_standard_deduction", 16100),
        ordinary_brackets=book.us_brackets,
        ltcg_zero_cap_usd=book.ltcg_zero_cap,
        ltcg_fifteen_cap_usd=book.ltcg_fifteen_cap,
        niit_rate=0.0,
        niit_threshold_usd=scenario.num("us_niit_threshold_usd", 200000),
    )
    ftc = apply_foreign_tax_credit(
        year=2026,
        us_tax_usd=us_tax,
        creditable_ils=tax.creditable_ftc,
        fx_ils_per_usd=fx,
        pool=[],
        carry_years=10,
        prior_owed_usd=0.0,
        enabled=scenario.flag("ftc_enabled"),
    )
    modeled_to_ib = net - spending - ftc.owed_usd * fx
    actual_to_ib = facts.monthly_to_ib_ils * 12.0
    return {
        "scenario": scenario.name,
        "calibration_credit_ils": credit,
        "modeled_income_tax_monthly": (tax.income_tax + tax.surtax) / 12.0,
        "actual_income_tax_monthly": facts.monthly_mas_hachnasa_ils,
        "modeled_bl_monthly": tax.bituach_and_health / 12.0,
        "actual_bl_monthly": facts.monthly_bl_health_ils,
        "modeled_net_monthly": net / 12.0,
        "actual_net_monthly": facts.monthly_net_ils,
        "modeled_to_ib_annual": modeled_to_ib,
        "actual_to_ib_annual": actual_to_ib,
        "to_ib_gap_annual": modeled_to_ib - actual_to_ib,
        "us_tax_salary_only_usd": us_tax,
        "us_tax_owed_after_ftc_usd": ftc.owed_usd,
    }


def _fire_year_at_pre_fire_spend(
    facts: Facts,
    scenario: Scenario,
    book: ScenarioBook,
    calibration_credit_ils: float,
    monthly_ils: float,
) -> int | None:
    probe = Scenario(scenario.name, dict(scenario.values))
    probe.values["pre_fire_monthly_spending_ils"] = monthly_ils
    rows = simulate_scenario(facts, probe, book, calibration_credit_ils)
    fire_row = next((row for row in rows if row.get("fire")), None)
    return None if fire_row is None else int(fire_row["year"])


def max_pre_fire_monthly_for_fire_year(
    facts: Facts,
    scenario: Scenario,
    book: ScenarioBook,
    calibration_credit_ils: float,
    target_year: int,
    step_ils: int = 10,
) -> float | None:
    """Highest start-year monthly pre-FIRE spend that still FIREs in target_year or earlier."""

    def fire_year(monthly: int) -> int | None:
        return _fire_year_at_pre_fire_spend(facts, scenario, book, calibration_credit_ils, float(monthly))

    year_at_zero = fire_year(0)
    if year_at_zero is None or year_at_zero > target_year:
        return None

    low = 0
    current = max(0, int(round(scenario.num("pre_fire_monthly_spending_ils", 2500))))
    high = max(step_ils, ((current + step_ils - 1) // step_ils) * step_ils)
    while True:
        year = fire_year(high)
        if year is None or year > target_year:
            break
        low = high
        high *= 2
        if high > 1_000_000:
            return float(low)

    # Last monthly spend, on the step grid, that still meets the target year.
    while high - low > step_ils:
        mid = ((low + high) // (2 * step_ils)) * step_ils
        if mid <= low:
            mid = low + step_ils
        year = fire_year(mid)
        if year is not None and year <= target_year:
            low = mid
        else:
            high = mid
    return float(low)


def min_side_job_gross_for_fire_year(
    facts: Facts,
    scenario: Scenario,
    book: ScenarioBook,
    calibration_credit_ils: float,
    target_year: int,
    step_ils: int = 100,
) -> float | None:
    """Lowest today's-shekel annual side-job gross that FIREs in target_year or earlier."""

    def fire_year(gross: int) -> int | None:
        probe = Scenario(scenario.name, dict(scenario.values))
        probe.values["post_fire_side_job_gross_ils"] = float(gross)
        rows = simulate_scenario(facts, probe, book, calibration_credit_ils)
        fire_row = next((row for row in rows if row.get("fire")), None)
        return None if fire_row is None else int(fire_row["year"])

    if fire_year(0) is not None and fire_year(0) <= target_year:
        return 0.0

    low = 0
    high = step_ils
    while True:
        year = fire_year(high)
        if year is not None and year <= target_year:
            break
        low = high
        high *= 2
        if high > 2_000_000:
            return None

    while high - low > step_ils:
        mid = ((low + high) // (2 * step_ils)) * step_ils
        if mid <= low:
            mid = low + step_ils
        year = fire_year(mid)
        if year is not None and year <= target_year:
            high = mid
        else:
            low = mid
    return float(high)


def run_all(facts: Facts, book: ScenarioBook) -> tuple[list[dict], list[dict], list[dict]]:
    ledger: list[dict] = []
    calibrations: list[dict] = []
    summaries: list[dict] = []
    for scenario in book.scenarios:
        credit = salary_calibration_credit(facts, scenario, book)
        calibrations.append(calibrate(facts, scenario, book, credit))
        rows = simulate_scenario(facts, scenario, book, credit)
        ledger.extend(rows)
        summary = _summarize(
            scenario.name,
            rows,
            scenario.num("withdrawal_rate", 0.04) or 0.04,
            _pension_ages(scenario)[0],
        )
        fire_year = summary["fire_year"]
        if fire_year is None:
            summary["max_pre_fire_monthly_ils_same_fire_year"] = None
            summary["max_pre_fire_monthly_ils_delay_one_year"] = None
            summary["side_job_gross_ils_to_fire_one_year_earlier"] = None
        else:
            summary["max_pre_fire_monthly_ils_same_fire_year"] = max_pre_fire_monthly_for_fire_year(
                facts, scenario, book, credit, int(fire_year)
            )
            summary["max_pre_fire_monthly_ils_delay_one_year"] = max_pre_fire_monthly_for_fire_year(
                facts, scenario, book, credit, int(fire_year) + 1
            )
            summary["side_job_gross_ils_to_fire_one_year_earlier"] = min_side_job_gross_for_fire_year(
                facts, scenario, book, credit, int(fire_year) - 1
            )
        summaries.append(summary)
    return ledger, summaries, calibrations


def truncate_at_fire(rows: list[dict]) -> list[dict]:
    """Keep years through the first FIRE year. Later ages are omitted."""
    kept = []
    for row in rows:
        kept.append(row)
        if row.get("fire"):
            break
    return kept


def _summarize(
    name: str,
    rows: list[dict],
    withdrawal_rate: float,
    input_retirement_age: int,
) -> dict:
    fire_row = next((row for row in rows if row.get("fire")), None)
    snap = rows[0]
    fire_age = None if fire_row is None else fire_row["age"]
    return {
        "scenario": name,
        "withdrawal_rate": withdrawal_rate,
        "input_retirement_age": input_retirement_age,
        "snapshot_liquid_ils": snap["liquid_ils"],
        "snapshot_after_tax_liquid_ils": snap["after_tax_liquid_ils"],
        "snapshot_years_of_spending": snap["years_of_spending"],
        "fire_year": None if fire_row is None else fire_row["year"],
        "fire_age": fire_age,
        "fire_liquid_ils": None if fire_row is None else fire_row["liquid_ils"],
        "fire_after_tax_liquid_ils": None if fire_row is None else fire_row["after_tax_liquid_ils"],
        "fire_real_liquid_ils": None if fire_row is None else fire_row["real_liquid_ils"],
        "fire_spending_ils": None if fire_row is None else fire_row.get("fire_budget_ils", fire_row["spending_ils"]),
        "fire_monthly_spending_ils": None if fire_row is None else fire_row.get("fire_budget_ils", fire_row["spending_ils"]) / 12.0,
        "fire_monthly_gross_withdrawal_ils": None if fire_row is None else fire_row["monthly_gross_withdrawal_ils"],
        "fire_nvda_pct": None if fire_row is None else fire_row["nvda_pct_of_liquid"],
    }
