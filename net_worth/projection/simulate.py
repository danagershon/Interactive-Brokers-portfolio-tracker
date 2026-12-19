"""Year-by-year net-worth projection."""

from __future__ import annotations

from copy import deepcopy
from dataclasses import dataclass, field
from datetime import date

from projection.load_facts import Facts, LotFact
from projection.load_scenarios import Scenario, ScenarioBook
from projection.tax import (
    apply_foreign_tax_credit,
    inflate_brackets,
    israeli_salary_tax,
    us_income_tax,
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


def salary_calibration_credit(facts: Facts, scenario: Scenario, book: ScenarioBook) -> float:
    """Annual ILS credit that makes the bracket model match the latest payslip."""
    gross = facts.monthly_gross_ils * 12.0
    pension = facts.monthly_base_ils * 12.0 * scenario.num("pension_employee_rate")
    modeled = israeli_salary_tax(
        gross_ils=gross,
        brackets=book.il_brackets,
        credit_points=scenario.num("il_credit_points", 2.25),
        credit_point_value_ils=scenario.num("il_credit_point_ils", 2904),
        pension_employee_ils=pension,
        pension_credit_rate=scenario.num("il_pension_credit_rate", 0.35),
        calibration_credit_ils=0.0,
        surtax_rate=scenario.num("il_surtax_rate", 0.03),
        surtax_threshold_ils=scenario.num("il_surtax_threshold_ils", 721560),
        bl_rate=0.0,
        bl_ceiling_ils=0.0,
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


def _future_grant_vests(
    scenario: Scenario,
    facts: Facts,
    start_year: int,
    horizon: int,
    path: PricePath,
) -> list[tuple[date, float]]:
    grant_usd = scenario.num("annual_new_rsu_grant_usd")
    if grant_usd <= 0:
        return []
    month = scenario.integer("new_grant_month", 12)
    first_year = scenario.integer("first_new_grant_year", start_year)
    vest_count = scenario.integer("new_grant_vest_count", 16)
    grant_price_override = scenario.num("rsu_grant_price_usd", 0.0)
    scheduled: list[tuple[date, float]] = []
    for year in range(first_year, horizon + 1):
        grant_date = date(year, month, 15)
        price = grant_price_override if grant_price_override > 0 else path.on(grant_date)
        if price <= 0:
            continue
        shares = grant_usd / price
        base = shares / vest_count
        # First vest about 3 months after the grant, then quarterly.
        vest_month = month + 3
        vest_year = year
        if vest_month > 12:
            vest_month -= 12
            vest_year += 1
        for index in range(vest_count):
            current_month = vest_month + 3 * index
            current_year = vest_year + (current_month - 1) // 12
            current_month = (current_month - 1) % 12 + 1
            vest_date = date(current_year, current_month, 15)
            if vest_date > facts.ib_as_of:
                scheduled.append((vest_date, base))
    return scheduled


def _espp_purchase_price(lookback: float, purchase_fmv: float, discount: float, use_lookback: bool) -> float:
    reference = min(lookback, purchase_fmv) if use_lookback else purchase_fmv
    return reference * (1.0 - discount)


def _sale_tax_and_income(
    lot: Lot,
    shares: float,
    sale_price: float,
    sale_date: date,
    fx: float,
    scenario: Scenario,
    cpi_factor_from_acquire: float,
) -> dict:
    """Return sale proceeds, Israeli tax, US ordinary income, and US capital gain for one sale."""
    proceeds = shares * sale_price
    track = scenario.text("section_102_track", "capital").lower()
    cgt = scenario.num("il_cgt_rate", 0.25)
    ordinary_rate = scenario.num("il_rsu_ordinary_rate", 0.47)
    il_tax_ils = 0.0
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
            il_tax_ils = appreciation_ils * cgt
        else:
            il_tax_ils = vest_ils * ordinary_rate + appreciation_ils * cgt
        gain_usd = shares * (sale_price - lot.basis_usd)
        held_days = (sale_date - lot.acquired).days
        if held_days >= 365:
            us_long = max(0.0, gain_usd)
            us_short = min(0.0, gain_usd)  # losses reduce ordinary via the gain buckets below
        else:
            us_short = gain_usd
    else:
        purchase_fmv_ils = shares * lot.vest_fmv_usd * fx
        inflated_basis_ils = purchase_fmv_ils * cpi_factor_from_acquire
        appreciation_ils = max(0.0, sale_ils - inflated_basis_ils)
        il_tax_ils = appreciation_ils * cgt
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
        "il_tax_ils": il_tax_ils,
        "us_ordinary": us_ordinary,
        "us_short": us_short,
        "us_long": us_long,
        "shares": shares,
    }


def _raise_rate(year: int, start_year: int, latest_raise: float, decay: float, floor: float) -> float:
    """Raise applied in `year`. The first projection year uses latest_raise reduced by one decay step."""
    steps = year - start_year + 1
    rate = latest_raise * ((1.0 - decay) ** steps)
    return max(floor, rate)


def _espp_pct(scenario: Scenario, year: int) -> float:
    pct = scenario.num("espp_pct_of_base", 0.10)
    future = scenario.get("espp_pct_future")
    change_year = scenario.integer("espp_change_year", 0)
    if future is not None and str(future).strip() != "" and change_year and year >= change_year:
        pct = min(pct, float(future))
    return pct


def _liquid(ib_usd: float, nvda_usd: float, kh_eligible: float, cash: float, debt: float, fx: float) -> tuple[float, float]:
    liquid_usd = ib_usd + nvda_usd + (kh_eligible + cash - debt) / fx
    return liquid_usd, liquid_usd * fx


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
    scheduled.extend(_future_grant_vests(scenario, facts, start_year, horizon, path))

    ib = facts.ib_usd
    cash = scenario.num("cash_ils")
    debt = scenario.num("debt_ils")
    pension = scenario.num("pension_balance_ils")
    kh_balance = scenario.num("kh_balance_ils")
    lock_years = scenario.integer("kh_lock_years", 6)
    unlock_year = scenario.integer("kh_existing_unlock_year", start_year + lock_years)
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
    snap_eligible = sum(v.amount_ils for v in vintages if facts.ib_as_of.year - v.year >= lock_years)
    snap_liquid_usd, snap_liquid_ils = _liquid(ib, snap_nvda, snap_eligible, cash, debt, facts.ib_fx)
    spending0 = annual_spending_today(scenario)
    withdrawal_rate = scenario.num("withdrawal_rate", 0.04) or 0.04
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
            debt,
            snap_liquid_usd,
            snap_liquid_ils,
            snap_liquid_ils,
            spending0,
            spending0,
            withdrawal_rate,
        )
    )

    for year in range(start_year, horizon + 1):
        year_end = date(year, 12, 31)
        age = age0 + (year - 2026)
        cpi_factor = _inflation_factor(year, cpi)
        il_factor = _bracket_factor(year, cpi, scenario.integer("il_brackets_frozen_through", 2027))
        us_factor = _us_factor(year, us_cpi)
        il_brackets = inflate_brackets(book.il_brackets, il_factor)
        us_brackets = inflate_brackets(book.us_brackets, us_factor)
        credit_point = scenario.num("il_credit_point_ils", 2904) * il_factor
        surtax_threshold = scenario.num("il_surtax_threshold_ils", 721560) * il_factor
        bl_ceiling = scenario.num("bl_health_annual_ceiling_ils", 588360) * il_factor
        std_deduction = scenario.num("us_standard_deduction", 16100) * us_factor
        ltcg_zero = book.ltcg_zero_cap * us_factor
        ltcg_fifteen = book.ltcg_fifteen_cap * us_factor

        monthly_base = scenario.num("monthly_base_ils", facts.focal_base_ils)
        raise_rate = 0.0
        for raise_year in range(start_year, year + 1):
            raise_rate = _raise_rate(
                raise_year,
                start_year,
                scenario.num("annual_raise", 0.10),
                scenario.num("raise_decay", 0.10),
                scenario.num("raise_floor", 0.05),
            )
            monthly_base *= 1.0 + raise_rate
        gross = monthly_base * 12.0 * scenario.num("gross_to_base_ratio", facts.gross_to_base_ratio)
        pension_employee = monthly_base * 12.0 * scenario.num("pension_employee_rate")
        kh_employee = monthly_base * 12.0 * scenario.num("kh_employee_rate")
        espp_contrib = monthly_base * 12.0 * _espp_pct(scenario, year)
        employer_pension = monthly_base * 12.0 * (
            scenario.num("pension_employer_rate") + scenario.num("pension_severance_rate")
        )
        employer_kh = monthly_base * 12.0 * scenario.num("kh_employer_rate")

        salary_tax = israeli_salary_tax(
            gross_ils=gross,
            brackets=il_brackets,
            credit_points=scenario.num("il_credit_points", 2.25),
            credit_point_value_ils=credit_point,
            pension_employee_ils=pension_employee,
            pension_credit_rate=scenario.num("il_pension_credit_rate", 0.35),
            calibration_credit_ils=calibration_credit_ils * il_factor,
            surtax_rate=scenario.num("il_surtax_rate", 0.03),
            surtax_threshold_ils=surtax_threshold,
            bl_rate=scenario.num("bl_health_rate"),
            bl_ceiling_ils=bl_ceiling,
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
            espp_il_tax += bargain * fx * scenario.num("il_espp_discount_rate", 0.35)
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
                gross_ils=gross + vest_usd * fx,
                brackets=il_brackets,
                credit_points=scenario.num("il_credit_points", 2.25),
                credit_point_value_ils=credit_point,
                pension_employee_ils=pension_employee,
                pension_credit_rate=scenario.num("il_pension_credit_rate", 0.35),
                calibration_credit_ils=calibration_credit_ils * il_factor,
                surtax_rate=scenario.num("il_surtax_rate", 0.03),
                surtax_threshold_ils=surtax_threshold,
                bl_rate=0.0,
                bl_ceiling_ils=0.0,
            )
            salary_only = salary_tax.income_tax + salary_tax.surtax
            il_vest_tax = max(0.0, combined.income_tax + combined.surtax - salary_only)

        mark = path.on(year_end)
        sold_shares = 0.0
        sale_proceeds = 0.0
        il_sale_tax = 0.0
        us_ordinary_equity = 0.0
        us_short = 0.0
        us_long = 0.0
        # ESPP stays held. RSU sales are a yearly fraction, oldest lots first.
        # The Israeli tax on those sales can credit the US tax on RSU vests.
        sale_fraction = min(1.0, max(0.0, scenario.num("rsu_annual_sale_fraction", 0.10)))
        shares_to_sell = sum(lot.shares for lot in lots if lot.kind == "rsu") * sale_fraction
        kept_lots = []
        kept_ids = []
        ordered = sorted(
            zip(lot_ids, lots),
            key=lambda item: (item[1].kind != "rsu", item[1].acquired, item[0]),
        )
        for lot_id, lot in ordered:
            if lot.shares <= 1e-9:
                continue
            sell_shares = 0.0
            if lot.kind == "rsu" and shares_to_sell > 1e-9:
                sell_shares = min(lot.shares, shares_to_sell)
                shares_to_sell -= sell_shares
            if sell_shares > 0:
                acquire_factor = _inflation_factor(lot.acquired.year, cpi)
                sale_factor = _inflation_factor(year, cpi)
                cpi_from_acquire = sale_factor / acquire_factor if acquire_factor else 1.0
                sold = _sale_tax_and_income(lot, sell_shares, mark, year_end, fx, scenario, cpi_from_acquire)
                sold_shares += sell_shares
                sale_proceeds += sold["proceeds_usd"]
                il_sale_tax += sold["il_tax_ils"]
                us_ordinary_equity += sold["us_ordinary"]
                us_short += sold["us_short"]
                us_long += sold["us_long"]
                lot.shares -= sell_shares
            if lot.shares > 1e-9:
                kept_lots.append(lot)
                kept_ids.append(lot_id)
        lots = kept_lots
        lot_ids = kept_ids

        # Short-term gains and losses sit in ordinary income. Long-term losses offset long-term gains,
        # and any leftover loss offsets ordinary income up to the usual planning simplification of the full loss.
        if us_long < 0:
            us_short += us_long
            us_long = 0.0
        ordinary = gross / fx + vest_usd + us_ordinary_equity + us_short
        us_tax = us_income_tax(
            ordinary_income_usd=ordinary,
            long_term_gain_usd=max(0.0, us_long),
            standard_deduction_usd=std_deduction,
            ordinary_brackets=us_brackets,
            ltcg_zero_cap_usd=ltcg_zero,
            ltcg_fifteen_cap_usd=ltcg_fifteen,
            niit_rate=scenario.num("us_niit_rate", 0.038),
            niit_threshold_usd=scenario.num("us_niit_threshold_usd", 200000) * us_factor,
        )
        il_equity_tax = il_sale_tax + il_vest_tax + espp_il_tax
        creditable = salary_tax.income_tax + salary_tax.surtax + salary_tax.bituach_and_health + il_equity_tax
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
        pool = ftc.pool
        prior_owed = ftc.owed_usd

        net_pay = (
            gross
            - salary_tax.total
            - pension_employee
            - kh_employee
            - espp_contrib
        )
        spending = spending0 * cpi_factor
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
            if year - vintage.year >= lock_years:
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
        if ib < 0:
            # Pull from cash before letting the brokerage balance go negative.
            cash += ib * fx
            ib = 0.0
        if cash < 0:
            cash = 0.0

        shares_held = sum(lot.shares for lot in lots)
        nvda_usd = shares_held * mark
        liquid_usd, liquid_ils = _liquid(ib, nvda_usd, eligible, cash, debt, fx)
        pension_income = 0.0
        spending_need = spending
        if age >= scenario.integer("pension_access_age", 67):
            pension_income = pension * withdrawal_rate
            spending_need = max(0.0, spending - pension_income)
        real_liquid = liquid_ils / cpi_factor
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
                debt,
                liquid_usd,
                liquid_ils,
                real_liquid,
                spending,
                spending_need,
                withdrawal_rate,
                extra={
                    "base_salary_ils": monthly_base * 12.0,
                    "gross_salary_ils": gross,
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
                    "rsu_vest_shares": vest_shares,
                    "rsu_vest_usd": vest_usd,
                    "shares_sold": sold_shares,
                    "sale_proceeds_usd": sale_proceeds,
                    "il_equity_tax_ils": il_equity_tax,
                    "us_tax_usd": us_tax,
                    "ftc_used_usd": ftc.used_usd,
                    "us_tax_owed_usd": ftc.owed_usd,
                    "ftc_refund_usd": ftc.refund_usd,
                    "ftc_carry_usd": ftc.carry_usd,
                    "savings_to_ib_ils": savings,
                    "shock_ils": shock,
                    "net_pay_ils": net_pay,
                    "pension_income_ils": pension_income,
                },
            )
        )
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
    debt: float,
    liquid_usd: float,
    liquid_ils: float,
    real_liquid: float,
    spending: float,
    spending_need: float,
    withdrawal_rate: float,
    extra: dict | None = None,
) -> dict:
    years_covered = liquid_ils / spending if spending else 0.0
    nvda_ils = nvda_usd * fx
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
        "debt_ils": debt,
        "liquid_usd": liquid_usd,
        "liquid_ils": liquid_ils,
        "real_liquid_ils": real_liquid,
        "total_nw_ils": liquid_ils + (kh - kh_eligible) + pension,
        "spending_ils": spending,
        "monthly_spending_ils": spending / 12.0,
        "spending_need_ils": spending_need,
        "monthly_spending_need_ils": spending_need / 12.0,
        "years_of_spending": years_covered,
        "nvda_pct_of_liquid": (nvda_ils / liquid_ils) if liquid_ils else 0.0,
        "withdrawal_rate": withdrawal_rate,
        "fire": spending_need <= 0 or liquid_ils >= spending_need / withdrawal_rate,
    }
    if extra:
        row.update(extra)
    return row


def calibrate(facts: Facts, scenario: Scenario, book: ScenarioBook, credit: float) -> dict:
    """Replay the latest salary month as a full year and compare savings with To IB."""
    gross = facts.monthly_gross_ils * 12.0
    base = facts.monthly_base_ils * 12.0
    pension = base * scenario.num("pension_employee_rate")
    kh = base * scenario.num("kh_employee_rate")
    espp = base * facts.espp_pct
    tax = israeli_salary_tax(
        gross_ils=gross,
        brackets=book.il_brackets,
        credit_points=scenario.num("il_credit_points", 2.25),
        credit_point_value_ils=scenario.num("il_credit_point_ils", 2904),
        pension_employee_ils=pension,
        pension_credit_rate=scenario.num("il_pension_credit_rate", 0.35),
        calibration_credit_ils=credit,
        surtax_rate=scenario.num("il_surtax_rate", 0.03),
        surtax_threshold_ils=scenario.num("il_surtax_threshold_ils", 721560),
        bl_rate=scenario.num("bl_health_rate"),
        bl_ceiling_ils=scenario.num("bl_health_annual_ceiling_ils", 588360),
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
        creditable_ils=tax.income_tax + tax.surtax + tax.bituach_and_health,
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


def run_all(facts: Facts, book: ScenarioBook) -> tuple[list[dict], list[dict], list[dict]]:
    ledger: list[dict] = []
    calibrations: list[dict] = []
    summaries: list[dict] = []
    for scenario in book.scenarios:
        credit = salary_calibration_credit(facts, scenario, book)
        calibrations.append(calibrate(facts, scenario, book, credit))
        rows = truncate_at_fire(simulate_scenario(facts, scenario, book, credit))
        ledger.extend(rows)
        summaries.append(_summarize(scenario.name, rows, scenario.num("withdrawal_rate", 0.04) or 0.04))
    return ledger, summaries, calibrations


def truncate_at_fire(rows: list[dict]) -> list[dict]:
    """Keep years through the first FIRE year. Later ages are omitted."""
    kept = []
    for row in rows:
        kept.append(row)
        if row.get("fire"):
            break
    return kept


def _summarize(name: str, rows: list[dict], withdrawal_rate: float) -> dict:
    fire_row = next((row for row in rows if row.get("fire")), None)
    snap = rows[0]
    return {
        "scenario": name,
        "withdrawal_rate": withdrawal_rate,
        "snapshot_liquid_ils": snap["liquid_ils"],
        "snapshot_years_of_spending": snap["years_of_spending"],
        "fire_year": None if fire_row is None else fire_row["year"],
        "fire_age": None if fire_row is None else fire_row["age"],
        "fire_liquid_ils": None if fire_row is None else fire_row["liquid_ils"],
        "fire_real_liquid_ils": None if fire_row is None else fire_row["real_liquid_ils"],
        "fire_spending_ils": None if fire_row is None else fire_row["spending_ils"],
        "fire_monthly_spending_ils": None if fire_row is None else fire_row["monthly_spending_ils"],
        "fire_nvda_pct": None if fire_row is None else fire_row["nvda_pct_of_liquid"],
    }
