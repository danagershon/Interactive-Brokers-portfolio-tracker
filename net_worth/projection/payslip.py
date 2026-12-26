"""Monthly payslip gross, taxable gross, and net pay.

The cash total is סך כל התשלומים. Taxable gross is ברוטו למס הכנסה:
cash payments plus זקיפות שכר. Figures follow the NVIDIA/Mellanox payslip:
meals and travel are cash lines, keren hishtalmut above the ceiling is paid
as cash, meal שווי is grossed up, and employer pension deposits above the
exempt cap are imputed.
"""

from __future__ import annotations

from dataclasses import dataclass


@dataclass
class MonthlyPayslip:
    base_ils: float
    meals_ils: float
    transport_ils: float
    kh_payment_ils: float
    gilum_ils: float
    cash_gross_ils: float
    meal_shovi_ils: float
    insurance_shovi_ils: float
    pension_shovi_ils: float
    severance_shovi_ils: float
    zekifot_ils: float
    taxable_gross_ils: float
    employee_pension_ils: float
    employee_kh_ils: float
    employer_pension_ils: float
    employer_kh_ils: float
    espp_ils: float


def _gross_up(net_benefit: float, income_marginal: float, bl_marginal: float) -> float:
    """Cash gross-up that covers income tax and BL/health on a net benefit."""
    if net_benefit <= 0:
        return 0.0
    rate = min(0.95, max(0.0, income_marginal) + max(0.0, bl_marginal))
    if rate <= 0:
        return 0.0
    return round(net_benefit * rate / (1.0 - rate))


def monthly_payslip(
    base_ils: float,
    *,
    meals_ils: float,
    transport_ils: float,
    meal_shovi_ils: float,
    insurance_shovi_ils: float,
    kh_employee_rate: float,
    kh_employer_rate: float,
    kh_ceiling_ils: float,
    pension_employee_rate: float,
    pension_employer_rate: float,
    pension_severance_rate: float,
    pension_ceiling_ils: float,
    pension_exempt_rate: float,
    severance_ceiling_ils: float,
    espp_pct: float,
    income_marginal: float,
    bl_marginal: float,
) -> MonthlyPayslip:
    base = max(0.0, base_ils)
    kh_base = min(base, kh_ceiling_ils) if kh_ceiling_ils > 0 else base
    kh_payment = max(0.0, base - kh_base) * kh_employer_rate
    employee_kh = kh_base * kh_employee_rate
    employer_kh = kh_base * kh_employer_rate

    pension_deposit = base * pension_employer_rate
    pension_exempt = pension_exempt_rate * min(base, pension_ceiling_ils) if pension_ceiling_ils > 0 else pension_deposit
    pension_shovi = max(0.0, pension_deposit - pension_exempt)

    severance_deposit = base * pension_severance_rate
    severance_cap = pension_severance_rate * severance_ceiling_ils if severance_ceiling_ils > 0 else severance_deposit
    severance_shovi = max(0.0, severance_deposit - severance_cap)

    gilum = _gross_up(meal_shovi_ils, income_marginal, bl_marginal)
    cash = base + meals_ils + transport_ils + kh_payment + gilum
    zekifot = meal_shovi_ils + insurance_shovi_ils + pension_shovi + severance_shovi
    return MonthlyPayslip(
        base_ils=base,
        meals_ils=meals_ils,
        transport_ils=transport_ils,
        kh_payment_ils=kh_payment,
        gilum_ils=gilum,
        cash_gross_ils=cash,
        meal_shovi_ils=meal_shovi_ils,
        insurance_shovi_ils=insurance_shovi_ils,
        pension_shovi_ils=pension_shovi,
        severance_shovi_ils=severance_shovi,
        zekifot_ils=zekifot,
        taxable_gross_ils=cash + zekifot,
        employee_pension_ils=base * pension_employee_rate,
        employee_kh_ils=employee_kh,
        employer_pension_ils=pension_deposit + severance_deposit,
        employer_kh_ils=employer_kh,
        espp_ils=base * espp_pct,
    )
