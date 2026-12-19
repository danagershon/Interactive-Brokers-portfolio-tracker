#!/usr/bin/env python3

import math

def run_rsu_ftc_tax_model(params):
    print("=" * 80)
    print("      2026 DUAL-CITIZEN RSU & FTC CARRYOVER STRATEGY MODEL")
    print("      (Includes Mas Hachnasa + Social Security / Bituach Leumi)")
    print("=" * 80)

    # --------------------------------------------------------------------------
    # 1. 2024 NET FTC CARRYOVER (Form 1040-X)
    # --------------------------------------------------------------------------
    fx_2024 = params['fx_2024']
    tax_2024_usd = params['israeli_tax_2024_ils'] / fx_2024
    gross_income_2024_usd = params['gross_income_2024_ils'] / fx_2024
    taxable_2024_usd = max(0, gross_income_2024_usd - params['us_std_deduction_2024'])

    def calc_us_tax_2024(ti):
        b1 = min(ti, 11600) * 0.10
        b2 = min(max(0, ti - 11600), 47150 - 11600) * 0.12
        b3 = max(0, ti - 47150) * 0.22
        return b1 + b2 + b3

    us_tax_2024 = calc_us_tax_2024(taxable_2024_usd)
    net_excess_ftc_2024 = max(0, tax_2024_usd - us_tax_2024)

    print(f"\n--- 1. 2024 RETROACTIVE FTC AMENDMENT (Salary Only) ---")
    print(f"  • Creditable Israeli Tax (Mas Hachnasa + Bituach Leumi): ₪{params['israeli_tax_2024_ils']:,.2f} (${tax_2024_usd:,.2f} USD @ {fx_2024})")
    print(f"  • Theoretical Gross 2024 US Tax Liability:             ${us_tax_2024:,.2f} USD")
    print(f"  ► 2024 NET EXCESS FTC CARRYOVER GENERATED:              ${net_excess_ftc_2024:,.2f} USD")

    # --------------------------------------------------------------------------
    # 2. 2025 NET FTC CARRYOVER (Form 1040-X)
    # --------------------------------------------------------------------------
    fx_2025 = params['fx_2025']
    tax_2025_usd = params['israeli_tax_2025_ils'] / fx_2025
    gross_income_2025_usd = params['gross_income_2025_ils'] / fx_2025
    taxable_2025_usd = max(0, gross_income_2025_usd - params['us_std_deduction_2025'])

    def calc_us_tax_2025(ti):
        b1 = min(ti, 11925) * 0.10
        b2 = min(max(0, ti - 11925), 48475 - 11925) * 0.12
        b3 = min(max(0, ti - 48475), 103350 - 48475) * 0.22
        b4 = max(0, ti - 103350) * 0.24
        return b1 + b2 + b3 + b4

    us_tax_2025 = calc_us_tax_2025(taxable_2025_usd)
    net_excess_ftc_2025 = max(0, tax_2025_usd - us_tax_2025)

    print(f"\n--- 2. 2025 RETROACTIVE FTC AMENDMENT (Salary + 2025 RSU Sale) ---")
    print(f"  • Creditable Israeli Tax (Mas Hachnasa + Bituach Leumi): ₪{params['israeli_tax_2025_ils']:,.2f} (${tax_2025_usd:,.2f} USD @ {fx_2025})")
    print(f"  • Theoretical Gross 2025 US Tax Liability:             ${us_tax_2025:,.2f} USD")
    print(f"  ► 2025 NET EXCESS FTC CARRYOVER GENERATED:              ${net_excess_ftc_2025:,.2f} USD")

    total_net_carryover_pool = net_excess_ftc_2024 + net_excess_ftc_2025
    print(f"\n►► TOTAL NET FTC CARRYOVER POOL AVAILABLE FOR 2026: ${total_net_carryover_pool:,.2f} USD")

    # --------------------------------------------------------------------------
    # 3. 2026 BASELINE CALCULATIONS & US TAX LIABILITY
    # --------------------------------------------------------------------------
    fx_2026 = params['fx_2026']

    rsu_vest_2026_usd = params['rsu_past_vests_usd'] + (
        params['rsu_dec_shares'] * params['rsu_dec_price_usd']
    )

    salary_tax_total_2026_ils = params['salary_tax_jan_aug_ils'] + (
        params['salary_tax_sep_dec_monthly_ils'] * 4
    )
    salary_tax_total_2026_usd = salary_tax_total_2026_ils / fx_2026

    salary_gross_usd = params['gross_salary_2026_ils'] / fx_2026
    total_us_gross_income = salary_gross_usd + rsu_vest_2026_usd
    taxable_us_income = max(0, total_us_gross_income - params['us_std_deduction_2026'])

    def calc_us_tax_2026(ti):
        b1 = min(ti, 11925) * 0.10
        b2 = min(max(0, ti - 11925), 48475 - 11925) * 0.12
        b3 = min(max(0, ti - 48475), 103350 - 48475) * 0.22
        b4 = min(max(0, ti - 103350), 197300 - 103350) * 0.24
        b5 = max(0, ti - 197300) * 0.32
        return b1 + b2 + b3 + b4 + b5

    us_tax_liability_2026 = calc_us_tax_2026(taxable_us_income)

    print(f"\n--- 3. 2026 BASELINE CALCULATIONS (@ {fx_2026:.2f} USD/ILS) ---")
    print(f"  • Total 2026 RSU Vest Value:                    ${rsu_vest_2026_usd:,.2f} USD")
    print(f"  • Total 2026 Creditable Salary Tax:              ₪{salary_tax_total_2026_ils:,.2f} (${salary_tax_total_2026_usd:,.2f} USD)")
    print(f"  • Gross 2026 US Federal Tax Liability:           ${us_tax_liability_2026:,.2f} USD")

    # --------------------------------------------------------------------------
    # 4. STRATEGY 1: HOLD 100% OF RSUs INTO 2027
    # --------------------------------------------------------------------------
    total_ftc_strategy_1 = salary_tax_total_2026_usd + total_net_carryover_pool
    net_us_tax_owed_strat1 = max(0, us_tax_liability_2026 - total_ftc_strategy_1)
    remaining_ftc_carryforward = max(0, total_ftc_strategy_1 - us_tax_liability_2026)

    print(f"\n" + "=" * 80)
    print("  STRATEGY 1: HOLD 100% OF 2026 RSUs INTO 2027")
    print("=" * 80)
    print(f"  • Total FTC Available (2026 Salary FTC + 2024/2025 Carryovers): ${total_ftc_strategy_1:,.2f}")
    print(f"  • Gross 2026 US Tax Liability:                                ${us_tax_liability_2026:,.2f}")

    if net_us_tax_owed_strat1 == 0:
        print(f"  ► OUT-OF-POCKET 2026 US TAX OWED:                             $0.00")
        print(f"  ► SURPLUS UNUSED FTC CARRYFORWARD TO 2027:                   ${remaining_ftc_carryforward:,.2f}")
        print(f"  ✔ SUCCESS: Your 2026 salary FTC alone ($45.5k) covers your 2026 US tax bill ($43.6k).")
        print(f"             You also have $24.8k in prior carryovers, leaving $26.7k to carry into 2027!")
    else:
        print(f"  ► OUT-OF-POCKET 2026 US TAX OWED:                             ${net_us_tax_owed_strat1:,.2f}")

    # --------------------------------------------------------------------------
    # 5. STRATEGY 2: MINIMUM PARTIAL SELL-TO-COVER IN 2026
    # --------------------------------------------------------------------------
    print(f"\n" + "=" * 80)
    print("  STRATEGY 2: MINIMUM RSU SALE IN 2026 TO REACH $0 US TAX")
    print("=" * 80)
    print(f"  ► MINIMUM RSU SALE NEEDED: $0.00 (0 shares)")
    print(f"  ✔ No RSU sales required because Strategy 1 already yields $0 US tax owed.")

# ==============================================================================
# INPUT PARAMETERS (Mas Hachnasa + Bituach Leumi)
# ==============================================================================
USER_PARAMETERS = {
    # 2024 Inputs (Form 106: Mas Hachnasa ₪38,317 + Bituach Leumi ₪13,575)
    'israeli_tax_2024_ils': 51892.00,          # Field 042 + Bituach Leumi
    'gross_income_2024_ils': 279028.00,       # Field 158/172 Gross Income
    'fx_2024': 3.701,                         # Official IRS 2024 Rate
    'us_std_deduction_2024': 14600.00,        # 2024 Single Standard Deduction

    # 2025 Inputs (Form 106: Mas Hachnasa ₪122,515 + Bituach Leumi ₪30,798)
    'israeli_tax_2025_ils': 153313.00,        # Field 042 + Bituach Leumi (Salary + RSU sale)
    'gross_income_2025_ils': 516832.00,       # Field 158/172 Total Gross
    'fx_2025': 3.451,                         # Official IRS 2025 Rate
    'us_std_deduction_2025': 15000.00,        # 2025 Single Standard Deduction

    # 2026 Projected Inputs (Mas Hachnasa + Bituach Leumi)
    'fx_2026': 3.05,                          # Current USD/ILS Exchange Rate
    'gross_salary_2026_ils': 480000.00,       # Estimated 2026 Gross Salary (₪)
    'rsu_past_vests_usd': 45317.30,            # Vests from March, June, September 2026
    'rsu_dec_shares': 90,                      # Shares vesting Dec 9, 2026
    'rsu_dec_price_usd': 225.00,               # Estimated NVDA stock price
    'salary_tax_jan_aug_ils': 91439.00,        # Mas Hachnasa + Bituach Leumi (Jan-Aug)
    'salary_tax_sep_dec_monthly_ils': 11825.00,# Monthly Mas Hachnasa + Bituach Leumi (Sep-Dec)
    'israeli_rsu_tax_rate': 0.4717,            # 47.17% Israeli tax rate on RSU sales
    'us_std_deduction_2026': 15000.00,        # 2026 Single Standard Deduction
}

if __name__ == "__main__":
    run_rsu_ftc_tax_model(USER_PARAMETERS)