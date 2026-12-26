"""Read scenario levers, tax brackets, and shocks."""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd

from projection.tax import INF


YES = {"yes", "y", "true", "1", "1.0"}
LEVER_META_COLUMNS = {"sheet", "lever", "unit", "notes"}
LEGACY_LEVER_SHEET = "Scenarios"
LEVER_SHEETS = (
    "FIRE",
    "Inflation_FX",
    "IB",
    "NVDA",
    "Salary",
    "ESPP",
    "RSU",
    "IL_tax",
    "US_tax",
    "Hishtalmut",
    "Pension",
)


def as_bool(value) -> bool:
    if isinstance(value, bool):
        return value
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return False
    return str(value).strip().lower() in YES


def as_float(value, default: float | None = None) -> float | None:
    if value is None or (isinstance(value, float) and pd.isna(value)) or str(value).strip() == "":
        return default
    return float(value)


def as_int(value, default: int | None = None) -> int | None:
    number = as_float(value, None if default is None else float(default))
    if number is None:
        return default
    return int(number)


@dataclass
class Scenario:
    name: str
    values: dict

    def get(self, key: str, default=None):
        value = self.values.get(key, default)
        if value is None or (isinstance(value, float) and pd.isna(value)):
            return default
        return value

    def num(self, key: str, default: float = 0.0) -> float:
        value = as_float(self.get(key), default)
        return default if value is None else value

    def integer(self, key: str, default: int = 0) -> int:
        value = as_int(self.get(key), default)
        return default if value is None else value

    def flag(self, key: str) -> bool:
        return as_bool(self.get(key))

    def text(self, key: str, default: str = "") -> str:
        value = self.get(key, default)
        if value is None:
            return default
        return str(value).strip()


@dataclass
class ScenarioBook:
    scenarios: list[Scenario]
    il_brackets: list[tuple[float, float]]
    us_brackets: list[tuple[float, float]]
    ltcg_zero_cap: float
    ltcg_fifteen_cap: float
    shocks: list[tuple[int, float, str]] = field(default_factory=list)
    price_overrides: dict[str, dict[int, float]] = field(default_factory=dict)
    raw_levers: pd.DataFrame | None = None


def _read_brackets(path: Path, sheet: str, upper_col: str) -> list[tuple[float, float]]:
    frame = pd.read_excel(path, sheet_name=sheet)
    brackets = []
    for _, row in frame.iterrows():
        rate = as_float(row["rate"])
        if rate is None:
            continue
        upper = as_float(row[upper_col])
        brackets.append((INF if upper is None else upper, rate))
    if not brackets:
        raise ValueError(f"No brackets on sheet {sheet}")
    return brackets


def _lever_sheet_names(path: Path) -> list[str]:
    names = pd.ExcelFile(path).sheet_names
    topic_sheets = [name for name in LEVER_SHEETS if name in names]
    if topic_sheets:
        return topic_sheets
    if LEGACY_LEVER_SHEET in names:
        return [LEGACY_LEVER_SHEET]
    raise ValueError("Inputs workbook has no lever sheets")


def _read_levers(path: Path) -> pd.DataFrame:
    frames = []
    for sheet in _lever_sheet_names(path):
        frame = pd.read_excel(path, sheet_name=sheet)
        if "lever" not in frame.columns:
            raise ValueError(f"{sheet} sheet must have a lever column")
        frame.insert(0, "sheet", sheet)
        frames.append(frame)
    levers = pd.concat(frames, ignore_index=True)
    scenario_names = [column for column in levers.columns if column not in LEVER_META_COLUMNS]
    if not scenario_names:
        raise ValueError("Lever sheets have no scenario columns")
    seen: dict[str, str] = {}
    for _, row in levers.iterrows():
        key = str(row["lever"]).strip()
        if not key or key == "nan":
            continue
        sheet = str(row["sheet"])
        if key in seen:
            raise ValueError(f"Lever {key} appears on both {seen[key]} and {sheet}")
        seen[key] = sheet
    return levers


def load_scenarios(path: Path) -> ScenarioBook:
    levers = _read_levers(path)
    scenario_names = [column for column in levers.columns if column not in LEVER_META_COLUMNS]

    scenarios = []
    for name in scenario_names:
        values = {}
        for _, row in levers.iterrows():
            key = str(row["lever"]).strip()
            if not key or key == "nan":
                continue
            values[key] = row[name]
        scenarios.append(Scenario(str(name), values))

    ltcg = pd.read_excel(path, sheet_name="US_ltcg")
    ltcg_map = {str(row["name"]): as_float(row["value"]) for _, row in ltcg.iterrows()}

    shocks = []
    shock_frame = pd.read_excel(path, sheet_name="Shocks")
    for _, row in shock_frame.iterrows():
        year = as_int(row.get("year"))
        amount = as_float(row.get("amount_ils"))
        if year is None or amount is None:
            continue
        note = "" if pd.isna(row.get("note")) else str(row.get("note"))
        shocks.append((year, amount, note))

    price_overrides: dict[str, dict[int, float]] = {name: {} for name in scenario_names}
    if "NVDA_prices" in pd.ExcelFile(path).sheet_names:
        prices = pd.read_excel(path, sheet_name="NVDA_prices")
        for _, row in prices.iterrows():
            year = as_int(row.get("year"))
            if year is None:
                continue
            for name in scenario_names:
                price = as_float(row.get(name))
                if price is not None and price > 0:
                    price_overrides[str(name)][year] = price

    return ScenarioBook(
        scenarios=scenarios,
        il_brackets=_read_brackets(path, "IL_brackets", "upper_ils"),
        us_brackets=_read_brackets(path, "US_brackets", "upper_usd"),
        ltcg_zero_cap=ltcg_map.get("zero_rate_cap_usd") or 49450,
        ltcg_fifteen_cap=ltcg_map.get("fifteen_rate_cap_usd") or 545500,
        shocks=shocks,
        price_overrides=price_overrides,
        raw_levers=levers,
    )
