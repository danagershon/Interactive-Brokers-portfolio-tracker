"""Load current balances and compensation facts from the workbooks already in the repo."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

import pandas as pd


def _as_date(value) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    parsed = pd.to_datetime(value, errors="coerce")
    if pd.isna(parsed):
        raise ValueError(f"Could not parse date: {value!r}")
    return parsed.date()


def _num(value) -> float:
    number = pd.to_numeric(value, errors="coerce")
    if pd.isna(number):
        return 0.0
    return float(number)


@dataclass
class LotFact:
    kind: str
    shares: float
    acquired: date
    basis_usd: float
    vest_fmv_usd: float
    offering_fmv_usd: float
    qualified_on: date | None


@dataclass
class VestFact:
    vest_date: date
    shares: float
    award_id: str


@dataclass
class Facts:
    ib_as_of: date
    ib_fx: float
    ib_usd: float
    ib_ils: float
    equity_as_of: date
    nvda_price_usd: float
    salary_year: int
    salary_month: int
    monthly_base_ils: float
    monthly_gross_ils: float
    monthly_net_ils: float
    monthly_to_ib_ils: float
    monthly_mas_hachnasa_ils: float
    monthly_bl_health_ils: float
    monthly_espp_ils: float
    espp_pct: float
    employee_benefits_rate: float
    gross_to_base_ratio: float
    focal_base_ils: float
    held_lots: list[LotFact] = field(default_factory=list)
    future_vests: list[VestFact] = field(default_factory=list)
    catchup_shares: float = 0.0
    warnings: list[str] = field(default_factory=list)

    @property
    def held_shares(self) -> float:
        return sum(lot.shares for lot in self.held_lots) + self.catchup_shares

    @property
    def observed_annual_spending_ils(self) -> float:
        return max(0.0, (self.monthly_net_ils - self.monthly_to_ib_ils) * 12.0)


def load_ib_snapshot(path: Path) -> tuple[date, float, float, float]:
    raw = pd.read_excel(path, header=None)
    sums = raw[raw[2].astype(str) == "Sum of Accounts"]
    if sums.empty:
        raise ValueError(f"No 'Sum of Accounts' row in {path}")
    row = sums.iloc[-1]
    return _as_date(row[0]), _num(row[1]), _num(row[3]), _num(row[4])


def load_salary_baseline(path: Path) -> dict:
    salary = pd.read_excel(path, sheet_name="salary")
    salary = salary[salary["Source"].astype(str).str.lower() == "salary"].copy()
    for column in [
        "Gross Salary",
        "Base Salary",
        "ESPP %",
        "ESPP Cont",
        "Net Salary",
        "Mas Hachnasa",
        "Bituach Leumi",
        "Mas Briut",
        "To IB",
    ]:
        salary[column] = pd.to_numeric(salary[column], errors="coerce")
    salary = salary.dropna(subset=["Year", "Month", "Base Salary", "Gross Salary", "Net Salary"])
    if salary.empty:
        raise ValueError(f"No usable salary rows in {path}")
    last = salary.iloc[-1]
    gross = float(last["Gross Salary"])
    base = float(last["Base Salary"])
    residual = gross - float(last["Total Tax Deduction"] if "Total Tax Deduction" in salary.columns else 0)
    # Residual after tax, ESPP, and net pay is the employee pension + hishtalmut deduction.
    tax = _num(last.get("Total Tax Deduction"))
    espp = _num(last["ESPP Cont"])
    net = float(last["Net Salary"])
    benefits = gross - tax - espp - net
    bl = _num(last["Bituach Leumi"]) + _num(last["Mas Briut"])
    to_ib = _num(last["To IB"])
    return {
        "year": int(last["Year"]),
        "month": int(last["Month"]),
        "monthly_base_ils": base,
        "monthly_gross_ils": gross,
        "monthly_net_ils": net,
        "monthly_to_ib_ils": to_ib,
        "monthly_mas_hachnasa_ils": _num(last["Mas Hachnasa"]),
        "monthly_bl_health_ils": bl,
        "monthly_espp_ils": espp,
        "espp_pct": _num(last["ESPP %"]),
        "employee_benefits_rate": benefits / base if base else 0.0,
        "gross_to_base_ratio": gross / base if base else 1.0,
    }


def load_focal_base(path: Path) -> float:
    focal = pd.read_excel(path, sheet_name="focal")
    focal["Base Salary"] = pd.to_numeric(focal["Base Salary"], errors="coerce")
    focal = focal.dropna(subset=["Base Salary"])
    if focal.empty:
        return 0.0
    return float(focal.iloc[-1]["Base Salary"])


def _equity_as_of(path: Path) -> date:
    notes = pd.read_excel(path, sheet_name="notes")
    match = notes[notes["topic"].astype(str) == "source_as_of"]
    if match.empty:
        return date(1900, 1, 1)
    text = str(match.iloc[0]["detail"])
    found = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", text)
    if not found:
        return date(1900, 1, 1)
    month, day, year = (int(found.group(1)), int(found.group(2)), int(found.group(3)))
    return date(year, month, day)


def load_equity(path: Path, ib_as_of: date) -> tuple[date, float, list[LotFact], list[VestFact], float, list[str]]:
    warnings: list[str] = []
    summary = pd.read_excel(path, sheet_name="summary")
    price_rows = summary[summary["metric"].astype(str) == "implied_share_price_usd"]
    if price_rows.empty:
        raise ValueError(f"implied_share_price_usd missing from {path}")
    price = float(price_rows.iloc[0]["value"])
    equity_as_of = _equity_as_of(path)
    if (ib_as_of - equity_as_of).days > 45:
        warnings.append(
            f"Equity export is dated {equity_as_of.isoformat()}, IB snapshot is {ib_as_of.isoformat()}. "
            "Refresh the Schwab export before relying on share counts."
        )

    lots: list[LotFact] = []
    held = pd.read_excel(path, sheet_name="rsu_held")
    for _, row in held.iterrows():
        shares = _num(row.get("shares_available_to_sell"))
        if shares <= 0:
            continue
        basis = _num(row.get("acquisition_price_usd")) or price
        lots.append(
            LotFact(
                kind="rsu",
                shares=shares,
                acquired=_as_date(row["date_acquired"]),
                basis_usd=basis,
                vest_fmv_usd=basis,
                offering_fmv_usd=0.0,
                qualified_on=None,
            )
        )

    espp = pd.read_excel(path, sheet_name="espp_lots")
    for _, row in espp.iterrows():
        shares = _num(row.get("shares_available_to_sell"))
        if shares <= 0:
            continue
        qualified = row.get("qualifying_disposition_eligible_date")
        qualified_on = None if pd.isna(qualified) else _as_date(qualified)
        lots.append(
            LotFact(
                kind="espp",
                shares=shares,
                acquired=_as_date(row["purchase_date"]),
                basis_usd=_num(row.get("purchase_price")) or price,
                vest_fmv_usd=_num(row.get("purchase_fmv")) or price,
                offering_fmv_usd=_num(row.get("subscription_fmv")) or price,
                qualified_on=qualified_on,
            )
        )

    vests = pd.read_excel(path, sheet_name="rsu_vests")
    future: list[VestFact] = []
    catchup = 0.0
    for _, row in vests.iterrows():
        vest_date = _as_date(row["vest_date"])
        shares = _num(row["shares"])
        status = str(row.get("status", "")).lower()
        if vest_date > ib_as_of:
            future.append(VestFact(vest_date, shares, str(row.get("award_id", ""))))
        elif status == "unvested" and equity_as_of < vest_date <= ib_as_of:
            # Vest happened after the Schwab export and before the IB snapshot.
            # Count the shares as held. Do not tax them again; that year is closed.
            catchup += shares
    if catchup:
        warnings.append(
            f"Added {catchup:.0f} RSU shares that vested after the equity export and on or before the IB snapshot."
        )
    future.sort(key=lambda item: item.vest_date)
    return equity_as_of, price, lots, future, catchup, warnings


def load_facts(account_info: Path, salary: Path, equity: Path) -> Facts:
    ib_as_of, ib_fx, ib_usd, ib_ils = load_ib_snapshot(account_info)
    salary_facts = load_salary_baseline(salary)
    focal_base = load_focal_base(salary)
    equity_as_of, price, lots, future, catchup, warnings = load_equity(equity, ib_as_of)
    if salary_facts["monthly_to_ib_ils"] <= 0:
        warnings.append("Latest salary row has no To IB amount; the savings check will be skipped.")
    return Facts(
        ib_as_of=ib_as_of,
        ib_fx=ib_fx,
        ib_usd=ib_usd,
        ib_ils=ib_ils,
        equity_as_of=equity_as_of,
        nvda_price_usd=price,
        salary_year=salary_facts["year"],
        salary_month=salary_facts["month"],
        monthly_base_ils=salary_facts["monthly_base_ils"],
        monthly_gross_ils=salary_facts["monthly_gross_ils"],
        monthly_net_ils=salary_facts["monthly_net_ils"],
        monthly_to_ib_ils=salary_facts["monthly_to_ib_ils"],
        monthly_mas_hachnasa_ils=salary_facts["monthly_mas_hachnasa_ils"],
        monthly_bl_health_ils=salary_facts["monthly_bl_health_ils"],
        monthly_espp_ils=salary_facts["monthly_espp_ils"],
        espp_pct=salary_facts["espp_pct"],
        employee_benefits_rate=salary_facts["employee_benefits_rate"],
        gross_to_base_ratio=salary_facts["gross_to_base_ratio"],
        focal_base_ils=focal_base or salary_facts["monthly_base_ils"],
        held_lots=lots,
        future_vests=future,
        catchup_shares=catchup,
        warnings=warnings,
    )
