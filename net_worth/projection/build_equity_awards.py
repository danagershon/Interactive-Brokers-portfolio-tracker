"""Rebuild equity_awards.xlsx from a Schwab Equity Awards Center export."""

from __future__ import annotations

import argparse
from datetime import date, datetime
from pathlib import Path

import pandas as pd

from projection.excel_view import apply_workbook_view

SCHWAB_GLOB = "EquityAwardsCenter_EquityDetails_*.xlsx"
DATA_DIR = Path(__file__).resolve().parents[1] / "data"
SCHWAB_DIR = DATA_DIR / "schwab"


def _as_date(value) -> date | None:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    for fmt in ("%m-%d-%Y", "%Y-%m-%d", "%m/%d/%Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    parsed = pd.to_datetime(value, errors="coerce")
    if pd.isna(parsed):
        return None
    return parsed.date()


def _num(value) -> float:
    number = pd.to_numeric(value, errors="coerce")
    if pd.isna(number):
        return 0.0
    return float(number)


def _source_as_of(path: Path) -> str:
    disclaimer = pd.read_excel(path, sheet_name="Disclaimer", header=None)
    for value in disclaimer.iloc[:, 0].astype(str):
        if "as of" in value.lower():
            return value.split("as of", 1)[1].strip()
    return ""


def _parse_rsu_awards(path: Path) -> tuple[list[dict], list[dict]]:
    raw = pd.read_excel(path, sheet_name="Restricted Stock Units", header=None)
    awards: list[dict] = []
    vests: list[dict] = []
    current: dict | None = None
    reading_vests = False
    for _, row in raw.iterrows():
        first = row.iloc[0]
        second = row.iloc[1]
        if str(first).strip() == "Totals":
            break
        award_date = _as_date(first)
        if award_date is not None and str(row.iloc[2]).strip() == "RSU":
            current = {
                "award_id": str(int(row.iloc[8])) if pd.notna(row.iloc[8]) else "",
                "symbol": str(row.iloc[1]).strip(),
                "award_type": "RSU",
                "award_date": award_date,
                "award_price": _num(row.iloc[3]),
                "shares_granted": _num(row.iloc[4]),
                "shares_vested": _num(row.iloc[9]),
                "shares_unvested": _num(row.iloc[10]),
                "shares_canceled": _num(row.iloc[11]) if len(row) > 11 else 0.0,
                "tax_election": None if pd.isna(row.iloc[6]) else str(row.iloc[6]),
                "grant_agreement_status": None if pd.isna(row.iloc[7]) else str(row.iloc[7]),
                "unvested_market_value_usd": _num(row.iloc[5]),
            }
            awards.append(current)
            reading_vests = False
            continue
        if current is None:
            continue
        if str(second).strip() == "Vesting Schedule":
            reading_vests = True
            continue
        if str(second).strip() == "Vest Date":
            continue
        vest_date = _as_date(second)
        if reading_vests and vest_date is not None:
            vests.append(
                {
                    "award_id": current["award_id"],
                    "symbol": current["symbol"],
                    "award_date": current["award_date"],
                    "vest_date": vest_date,
                    "shares": _num(row.iloc[2]),
                }
            )
    return awards, vests


def _parse_held(path: Path) -> list[dict]:
    raw = pd.read_excel(path, sheet_name="Equity Award Shares")
    rows = []
    for _, row in raw.iterrows():
        if str(row.get("Award Date", "")).strip() == "Totals":
            continue
        acquired = _as_date(row.get("Date Acquired"))
        if acquired is None:
            continue
        shares = _num(row.get("Shares"))
        available = _num(row.get("Available to Sell"))
        rows.append(
            {
                "award_id": str(int(row["Award ID"])) if pd.notna(row.get("Award ID")) else "",
                "symbol": str(row.get("Symbol", "NVDA")),
                "award_date": _as_date(row.get("Award Date")),
                "share_type": str(row.get("Share Type", "Restricted Stock")),
                "date_acquired": acquired,
                "deposit_date": _as_date(row.get("Deposit Date")),
                "acquisition_price_usd": _num(row.get("Acquisition Price")),
                "shares": shares,
                "shares_held": available,
                "shares_sold": max(0.0, shares - available),
                "shares_available_to_sell": available,
                "market_value_usd": _num(row.get("Market Value")),
            }
        )
    return rows


def _parse_espp(path: Path) -> list[dict]:
    raw = pd.read_excel(path, sheet_name="Employee Stock Purchase Plans")
    rows = []
    for _, row in raw.iterrows():
        purchase = _as_date(row.get("Purchase Date"))
        if purchase is None:
            continue
        holding = row.get("Date Holding Period Met")
        qualified = str(holding).strip().lower() == "qualified"
        purchase_fmv = _num(row.get("Purchase FMV"))
        purchase_price = _num(row.get("Purchase Price"))
        shares = _num(row.get("Shares Purchased"))
        available = _num(row.get("Available to Sell"))
        rows.append(
            {
                "purchase_date": purchase,
                "symbol": str(row.get("Symbol", "NVDA")),
                "plan_id": int(_num(row.get("Plan Id"))),
                "deposit_date": _as_date(row.get("Deposit Date")),
                "subscription_date": _as_date(row.get("Subscription Date")),
                "purchase_price": purchase_price,
                "subscription_fmv": _num(row.get("Subscription FMV")),
                "purchase_fmv": purchase_fmv,
                "discount_to_purchase_fmv": 0.0 if purchase_fmv <= 0 else (purchase_fmv - purchase_price) / purchase_fmv,
                "shares_purchased": shares,
                "shares_available_to_sell": available,
                "shares_sold": max(0.0, shares - available),
                "is_qualified": qualified,
                "qualifying_disposition_eligible_date": None if qualified else _as_date(holding),
                "market_value_usd": _num(row.get("Market Value")),
            }
        )
    return rows


def build_equity_awards(source: Path, output: Path) -> dict:
    awards, vest_rows = _parse_rsu_awards(source)
    held = _parse_held(source)
    espp = _parse_espp(source)
    as_of_text = _source_as_of(source)
    as_of = None
    if as_of_text:
        found = pd.to_datetime(as_of_text.split("-")[-1].strip(), errors="coerce")
        if not pd.isna(found):
            as_of = found.date()
    if as_of is None:
        as_of = date.today()

    held_by_key = {(row["award_id"], row["date_acquired"]): row for row in held}
    rsu_vests = []
    for vest in vest_rows:
        match = held_by_key.get((vest["award_id"], vest["vest_date"]))
        vested = vest["vest_date"] <= as_of
        held_shares = 0.0 if match is None else match["shares_held"]
        available = 0.0 if match is None else match["shares_available_to_sell"]
        sold = vest["shares"] - available if vested else 0.0
        rsu_vests.append(
            {
                **vest,
                "status": "vested" if vested else "unvested",
                "shares_held": held_shares,
                "shares_sold": max(0.0, sold),
                "shares_available_to_sell": available,
                "acquisition_price_usd": None if match is None else match["acquisition_price_usd"],
                "deposit_date": None if match is None else match["deposit_date"],
                "held_market_value_usd": None if match is None else match["market_value_usd"],
            }
        )
    rsu_vests.sort(key=lambda row: (row["vest_date"], row["award_id"]))
    upcoming = [row for row in rsu_vests if row["status"] == "unvested"]

    held_shares = sum(row["shares_available_to_sell"] for row in held)
    espp_shares = sum(row["shares_available_to_sell"] for row in espp)
    held_mv = sum(row["market_value_usd"] for row in held)
    espp_mv = sum(row["market_value_usd"] for row in espp)
    total_shares = held_shares + espp_shares
    implied = 0.0 if total_shares <= 0 else (held_mv + espp_mv) / total_shares

    summary = [
        ("symbol", "NVDA"),
        ("implied_share_price_usd", round(implied, 4)),
        ("rsu_awards", len(awards)),
        ("rsu_shares_granted", sum(row["shares_granted"] for row in awards)),
        ("rsu_shares_vested", sum(row["shares_vested"] for row in awards)),
        ("rsu_shares_unvested", sum(row["shares_unvested"] for row in awards)),
        ("rsu_shares_held", held_shares),
        ("rsu_shares_sold", sum(row["shares_sold"] for row in held)),
        ("rsu_unvested_market_value_usd", round(sum(row["unvested_market_value_usd"] for row in awards), 2)),
        ("rsu_held_market_value_usd", round(held_mv, 2)),
        ("upcoming_vest_events", len(upcoming)),
        ("espp_lots", len(espp)),
        ("espp_shares_held", espp_shares),
        ("espp_market_value_usd", round(espp_mv, 2)),
        ("total_held_shares", total_shares),
        ("total_held_market_value_usd", round(held_mv + espp_mv, 2)),
    ]

    output.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        pd.DataFrame(summary, columns=["metric", "value"]).to_excel(writer, sheet_name="summary", index=False)
        pd.DataFrame(upcoming).to_excel(writer, sheet_name="upcoming_vests", index=False)
        pd.DataFrame(rsu_vests).to_excel(writer, sheet_name="rsu_vests", index=False)
        pd.DataFrame(awards).to_excel(writer, sheet_name="rsu_awards", index=False)
        pd.DataFrame(held).to_excel(writer, sheet_name="rsu_held", index=False)
        pd.DataFrame(espp).to_excel(writer, sheet_name="espp_lots", index=False)
        pd.DataFrame(
            [
                {
                    "name": "projection_price_usd",
                    "value": round(implied, 4),
                    "notes": "Share price to use for unvested RSU / ESPP projections. Prefilled with implied snapshot price.",
                },
                {"name": "fx_usd_ils", "value": None, "notes": "ILS per 1 USD, e.g. 3.05."},
                {
                    "name": "rsu_withholding_rate",
                    "value": None,
                    "notes": "Optional. Fractional tax withheld at vest if sell-to-cover / withhold shares.",
                },
                {
                    "name": "espp_sale_date",
                    "value": None,
                    "notes": "Optional. Assumed sale date for ESPP lots that are not yet qualified.",
                },
            ]
        ).to_excel(writer, sheet_name="assumptions", index=False)
        pd.DataFrame(
            [
                ("source_export", source.name),
                ("source_as_of", as_of_text),
                ("generated_at", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
                (
                    "how_to_read_in_python",
                    "pd.read_excel(path, sheet_name='rsu_vests')  # also: summary, rsu_awards, rsu_held, espp_lots, upcoming_vests",
                ),
                ("rsu_vests", "One row per vesting tranche. Use this sheet for future RSU income projections."),
                ("status", "vested = already vested (matched to Equity Award Shares when possible); unvested = still scheduled."),
                ("shares_held / shares_sold", "Filled for vested tranches from the Equity Award Shares tab. Sold shares are granted minus still available."),
                ("acquisition_price_usd", "Schwab acquisition/FMV price on the vest date. Blank for unvested tranches."),
                ("market_value_usd columns", "Snapshot values from the Schwab export, not live prices. Prefer implied_share_price_usd on summary, or your own input."),
                ("espp_lots", "One row per ESPP purchase. is_qualified is True when Schwab marks the holding period as Qualified."),
                ("upcoming_vests", "Unvested rsu_vests rows only, sorted by vest_date. Convenience sheet for projections."),
                ("assumptions", "Optional inputs for later Python projection scripts. Fill values here; leave notes as-is."),
            ],
            columns=["topic", "detail"],
        ).to_excel(writer, sheet_name="notes", index=False)

    workbook = __import__("openpyxl").load_workbook(output)
    apply_workbook_view(workbook)
    workbook.save(output)
    return {
        "source": str(source),
        "output": str(output),
        "as_of": as_of,
        "implied_price": implied,
        "awards": len(awards),
        "future_vest_shares": sum(row["shares"] for row in upcoming),
        "held_shares": total_shares,
    }


def latest_schwab_export(folder: Path | None = None) -> Path:
    """Newest Schwab export. Default folder is net_worth/data/schwab, then net_worth/data."""
    folders = [folder] if folder is not None else [SCHWAB_DIR, DATA_DIR]
    for candidate in folders:
        if not candidate.exists():
            continue
        matches = list(candidate.glob(SCHWAB_GLOB))
        if matches:
            return max(matches, key=lambda path: (path.name, path.stat().st_mtime))
    searched = ", ".join(str(path) for path in folders)
    raise FileNotFoundError(f"No Schwab export matching {SCHWAB_GLOB} in {searched}")


def parse_arguments() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Rebuild equity_awards.xlsx from a Schwab Equity Awards Center export.")
    parser.add_argument(
        "source",
        nargs="?",
        type=Path,
        help="Schwab export path. Defaults to the newest EquityAwardsCenter_EquityDetails_*.xlsx in net_worth/data/schwab.",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=DATA_DIR / "equity_awards.xlsx",
        help="Processed workbook written for the projection. Default: net_worth/data/equity_awards.xlsx",
    )
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_arguments()
    source = args.source if args.source is not None else latest_schwab_export()
    if not source.exists():
        raise FileNotFoundError(f"Schwab export not found: {source}")
    print(build_equity_awards(source, args.output))
