"""Load current balances and compensation facts from the workbooks already in the repo."""

from __future__ import annotations

import calendar
import re
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

import pandas as pd


DATA_DIR = Path(__file__).resolve().parents[1] / "data"
KH_DIR = DATA_DIR / "kh"

MONTH_NAMES = {
    "jan": 1,
    "january": 1,
    "feb": 2,
    "february": 2,
    "mar": 3,
    "march": 3,
    "apr": 4,
    "april": 4,
    "may": 5,
    "jun": 6,
    "june": 6,
    "jul": 7,
    "july": 7,
    "aug": 8,
    "august": 8,
    "sep": 9,
    "sept": 9,
    "september": 9,
    "oct": 10,
    "october": 10,
    "nov": 11,
    "november": 11,
    "dec": 12,
    "december": 12,
}
DEFAULT_FY_START_MONTH = 3
FY27 = 2027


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
class AwardFact:
    award_id: str
    award_date: date
    shares_granted: float


@dataclass
class FocalPeriod:
    fy: int
    start: date
    end: date
    base_ils: float
    raise_rate: float


@dataclass
class Facts:
    ib_as_of: date
    ib_fx: float
    ib_usd: float
    ib_ils: float
    ib_unrealized_usd: float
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
    focal_fy: int = 0
    focal_start: date | None = None
    focal_end: date | None = None
    focal_raise: float = 0.10
    focal_periods: list[FocalPeriod] = field(default_factory=list)
    held_lots: list[LotFact] = field(default_factory=list)
    future_vests: list[VestFact] = field(default_factory=list)
    rsu_awards: list[AwardFact] = field(default_factory=list)
    catchup_shares: float = 0.0
    kh_balance_ils: float = 0.0
    kh_seniority_date: date | None = None
    kh_liquidity_date: date | None = None
    warnings: list[str] = field(default_factory=list)

    @property
    def held_shares(self) -> float:
        return sum(lot.shares for lot in self.held_lots) + self.catchup_shares

    @property
    def ib_basis_usd(self) -> float:
        """Cost basis implied by IB unrealized PnL. Cash has no gain."""
        return self.ib_usd - self.ib_unrealized_usd

    @property
    def observed_annual_spending_ils(self) -> float:
        return max(0.0, (self.monthly_net_ils - self.monthly_to_ib_ils) * 12.0)


def load_ib_snapshot(path: Path) -> tuple[date, float, float, float, float]:
    raw = pd.read_excel(path, header=None)
    sums = raw[raw[2].astype(str) == "Sum of Accounts"]
    if sums.empty:
        raise ValueError(f"No 'Sum of Accounts' row in {path}")
    row = sums.iloc[-1]
    # Column 11 is IB Unrealized USD PnL. Column 12 is the ILS amount.
    unrealized = _num(row[11]) if len(row) > 11 else 0.0
    return _as_date(row[0]), _num(row[1]), _num(row[3]), _num(row[4]), unrealized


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


def _month_number(value) -> int | None:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        month = int(value)
        return month if 1 <= month <= 12 else None
    text = str(value).strip().lower().rstrip(".")
    if text.isdigit():
        month = int(text)
        return month if 1 <= month <= 12 else None
    return MONTH_NAMES.get(text)


def _month_start(year: int, month: int) -> date:
    return date(year, month, 1)


def _month_end(year: int, month: int) -> date:
    return date(year, month, calendar.monthrange(year, month)[1])


def default_fy_window(fy: int) -> tuple[date, date]:
    """FY28 and later run from March of the FY year through February of the next year."""
    return _month_start(fy, DEFAULT_FY_START_MONTH), _month_end(fy + 1, 2)


def load_focal_periods(path: Path) -> list[FocalPeriod]:
    focal = pd.read_excel(path, sheet_name="focal")
    periods: list[FocalPeriod] = []
    for _, row in focal.iterrows():
        fy = pd.to_numeric(row.get("FY (fiscal year)"), errors="coerce")
        base = pd.to_numeric(row.get("Base Salary"), errors="coerce")
        if pd.isna(fy) or pd.isna(base):
            continue
        fy = int(fy)
        start_year = pd.to_numeric(row.get("New Pay Start Year"), errors="coerce")
        start_month = _month_number(row.get("New Pay Start Month"))
        end_year = pd.to_numeric(row.get("Pay End Year"), errors="coerce")
        end_month = _month_number(row.get("Pay End Month"))
        # Later rows can hold a planned base or notes without a pay window.
        # Those are not focal periods; later years are generated from the raise levers.
        if pd.isna(start_year) or start_month is None:
            continue
        default_start, default_end = default_fy_window(fy)
        start = _month_start(int(start_year), start_month)
        if pd.isna(end_year) or end_month is None:
            end = date(2028, 2, 29) if fy == FY27 else default_end
        else:
            end = _month_end(int(end_year), end_month)
        raise_rate = pd.to_numeric(row.get("Base Salary Inc."), errors="coerce")
        periods.append(
            FocalPeriod(
                fy=fy,
                start=start,
                end=end,
                base_ils=float(base),
                raise_rate=0.0 if pd.isna(raise_rate) else float(raise_rate),
            )
        )
    periods.sort(key=lambda item: (item.start, item.fy))
    return periods


def load_focal_base(path: Path) -> float:
    periods = load_focal_periods(path)
    if not periods:
        return 0.0
    return periods[-1].base_ils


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


def load_equity(path: Path, ib_as_of: date) -> tuple[date, float, list[LotFact], list[VestFact], list[AwardFact], float, list[str]]:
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
    awards: list[AwardFact] = []
    award_sheet = pd.read_excel(path, sheet_name="rsu_awards")
    for _, row in award_sheet.iterrows():
        award_date = _as_date(row["award_date"])
        awards.append(
            AwardFact(
                award_id=str(row.get("award_id", "")),
                award_date=award_date,
                shares_granted=_num(row.get("shares_granted")),
            )
        )
    return equity_as_of, price, lots, future, awards, catchup, warnings


def _parse_ils_amount(text: str) -> float:
    return float(text.replace(",", "").replace("₪", "").strip())


def latest_kh_report(folder: Path | None = None) -> Path | None:
    """Newest hishtalmut PDF. Default folder is net_worth/data/kh, then net_worth/data."""
    folders = [folder] if folder is not None else [KH_DIR, DATA_DIR]
    for candidate in folders:
        if not candidate.exists():
            continue
        matches = [path for path in candidate.glob("*.pdf") if path.is_file()]
        if matches:
            return max(matches, key=lambda path: (path.stat().st_mtime, path.name))
    return None


def load_kh_statement(path: Path) -> dict:
    """Read balance, seniority date, and liquidity date from an Analyst hishtalmut report."""
    empty = {
        "kh_balance_ils": 0.0,
        "kh_seniority_date": None,
        "kh_liquidity_date": None,
        "warnings": [],
    }
    if not path.exists():
        empty["warnings"].append(f"No hishtalmut report at {path}.")
        return empty
    try:
        from pypdf import PdfReader
    except ImportError:
        empty["warnings"].append("pypdf is not installed, so the hishtalmut report was not read.")
        return empty

    text = "\n".join(page.extract_text() or "" for page in PdfReader(str(path)).pages)
    dates = [datetime.strptime(item, "%d/%m/%Y").date() for item in re.findall(r"\d{2}/\d{2}/\d{4}", text)]
    seniority = next((item for item in dates if item.year <= 2026 and item.month == 1 and item.day == 1), None)
    liquidity = None
    if seniority is not None:
        liquidity = next((item for item in dates if item.year == seniority.year + 6), None)
    amounts = [_parse_ils_amount(item) for item in re.findall(r"₪\s*[\d,]+\.\d{2}", text)]
    counts: dict[float, int] = {}
    for amount in amounts:
        counts[amount] = counts.get(amount, 0) + 1
    # The statement balance is the repeated account total, not a monthly deposit.
    repeated = [amount for amount, count in counts.items() if count >= 2 and amount > 2000]
    balance = max(repeated) if repeated else (max(amounts) if amounts else 0.0)

    post_period = 0.0
    if "לאחר" in text:
        monthly = [amount for amount in amounts if 0 < amount < 5000 and amount != balance]
        if monthly:
            post_period = monthly[-1]
    warnings = []
    if balance <= 0 or liquidity is None:
        warnings.append(f"Could not read a hishtalmut balance and liquidity date from {path.name}.")
    return {
        "kh_balance_ils": round(balance + post_period, 2),
        "kh_seniority_date": seniority,
        "kh_liquidity_date": liquidity,
        "warnings": warnings,
    }


def load_facts(account_info: Path, salary: Path, equity: Path, kh_report: Path | None = None) -> Facts:
    ib_as_of, ib_fx, ib_usd, ib_ils, ib_unrealized_usd = load_ib_snapshot(account_info)
    salary_facts = load_salary_baseline(salary)
    focal_periods = load_focal_periods(salary)
    latest_focal = focal_periods[-1] if focal_periods else None
    focal_base = latest_focal.base_ils if latest_focal else 0.0
    equity_as_of, price, lots, future, awards, catchup, warnings = load_equity(equity, ib_as_of)
    if salary_facts["monthly_to_ib_ils"] <= 0:
        warnings.append("Latest salary row has no To IB amount; the savings check will be skipped.")
    report = kh_report if kh_report is not None else latest_kh_report()
    if report is None:
        kh = {
            "kh_balance_ils": 0.0,
            "kh_seniority_date": None,
            "kh_liquidity_date": None,
            "warnings": [f"No hishtalmut PDF in {KH_DIR}."],
        }
    else:
        kh = load_kh_statement(report)
    warnings.extend(kh["warnings"])
    return Facts(
        ib_as_of=ib_as_of,
        ib_fx=ib_fx,
        ib_usd=ib_usd,
        ib_ils=ib_ils,
        ib_unrealized_usd=ib_unrealized_usd,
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
        focal_fy=0 if latest_focal is None else latest_focal.fy,
        focal_start=None if latest_focal is None else latest_focal.start,
        focal_end=None if latest_focal is None else latest_focal.end,
        focal_raise=0.10 if latest_focal is None or latest_focal.raise_rate <= 0 else latest_focal.raise_rate,
        focal_periods=focal_periods,
        held_lots=lots,
        future_vests=future,
        rsu_awards=awards,
        catchup_shares=catchup,
        kh_balance_ils=kh["kh_balance_ils"],
        kh_seniority_date=kh["kh_seniority_date"],
        kh_liquidity_date=kh["kh_liquidity_date"],
        warnings=warnings,
    )
