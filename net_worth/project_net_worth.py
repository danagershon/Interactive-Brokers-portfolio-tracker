#!/usr/bin/env python3
"""Project net worth and the FIRE year from the local investing workbooks."""

from __future__ import annotations

import argparse
import logging
import shutil
from datetime import datetime
from pathlib import Path

from projection.build_equity_awards import build_equity_awards, latest_schwab_export
from projection.build_inputs import write_inputs
from projection.load_facts import latest_kh_report, load_facts
from projection.load_scenarios import load_scenarios
from projection.simulate import run_all
from projection.write_output import write_output


ROOT = Path(__file__).resolve().parent.parent
DATA_DIR = ROOT / "net_worth" / "data"


def parse_arguments() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Project net worth and FIRE year.")
    parser.add_argument("--inputs", type=Path, default=DATA_DIR / "projection_inputs.xlsx")
    parser.add_argument("--equity", type=Path, default=DATA_DIR / "equity_awards.xlsx")
    parser.add_argument(
        "--schwab",
        type=Path,
        default=None,
        help="Schwab export path. Default is the newest EquityAwardsCenter_EquityDetails_*.xlsx in net_worth/data/schwab.",
    )
    parser.add_argument(
        "--kh-report",
        type=Path,
        default=None,
        help="Hishtalmut PDF path. Default is the newest PDF in net_worth/data/kh.",
    )
    parser.add_argument("--account-info", type=Path, default=ROOT / "shared_data" / "account_info.xlsx")
    parser.add_argument("--salary", type=Path, default=DATA_DIR / "Salary.xlsx")
    parser.add_argument(
        "--output",
        type=Path,
        default=None,
        help="Optional output path. Default writes a timestamped workbook under data/YYYY/MM/DD/.",
    )
    parser.add_argument(
        "--init-inputs",
        action="store_true",
        help="Rewrite the inputs workbook from the latest facts, then exit.",
    )
    return parser.parse_args()


def _run_stamp(when: datetime | None = None) -> tuple[datetime, Path, str]:
    when = when or datetime.now()
    folder = DATA_DIR / f"{when:%Y}" / f"{when:%m}" / f"{when:%d}"
    return when, folder, when.strftime("%Y%m%d_%H%M%S")


def archive_run(inputs: Path, schwab: Path, output: Path | None) -> tuple[Path, Path, Path]:
    """Copy this run's inputs and Schwab export, and choose a timestamped output path."""
    _, folder, stamp = _run_stamp()
    folder.mkdir(parents=True, exist_ok=True)
    inputs_copy = folder / f"projection_inputs_{stamp}.xlsx"
    shutil.copy2(inputs, inputs_copy)
    schwab_copy = folder / schwab.name
    if schwab.resolve() != schwab_copy.resolve():
        shutil.copy2(schwab, schwab_copy)
    output_path = output if output is not None else folder / f"projection_output_{stamp}.xlsx"
    output_path.parent.mkdir(parents=True, exist_ok=True)
    return inputs_copy, output_path, schwab_copy


def main() -> None:
    logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")
    args = parse_arguments()
    (DATA_DIR / "schwab").mkdir(parents=True, exist_ok=True)
    (DATA_DIR / "kh").mkdir(parents=True, exist_ok=True)
    schwab_path = args.schwab if args.schwab is not None else latest_schwab_export()
    if not schwab_path.exists():
        raise FileNotFoundError(f"Schwab export not found: {schwab_path}")
    build_equity_awards(schwab_path, args.equity)
    logging.info("Using Schwab export %s", schwab_path)

    kh_report = args.kh_report if args.kh_report is not None else latest_kh_report()
    if kh_report is not None:
        logging.info("Using hishtalmut report %s", kh_report)
    facts = load_facts(args.account_info, args.salary, args.equity, kh_report)
    if args.init_inputs or not args.inputs.exists():
        write_inputs(args.inputs, facts)
        logging.info("Wrote %s", args.inputs)
        if args.init_inputs:
            return

    book = load_scenarios(args.inputs)
    ledger, summaries, calibrations = run_all(facts, book)
    inputs_copy, output_path, schwab_copy = archive_run(args.inputs, schwab_path, args.output)
    write_output(output_path, facts, book, ledger, summaries, calibrations)

    print("FIRE summary")
    for summary in summaries:
        year = summary["fire_year"] or "not within horizon"
        rate = summary["withdrawal_rate"]
        print(
            f"  {summary['scenario']}: {rate:.1%} -> {year} (FIRE age {summary['fire_age']}, "
            f"pension input {summary['input_retirement_age']}), "
            f"snapshot after-tax liquid {summary['snapshot_after_tax_liquid_ils']:,.0f} ILS"
        )
        same = summary.get("max_pre_fire_monthly_ils_same_fire_year")
        delay = summary.get("max_pre_fire_monthly_ils_delay_one_year")
        if same is not None or delay is not None:
            same_text = "n/a" if same is None else f"{same:,.0f}"
            delay_text = "n/a" if delay is None else f"{delay:,.0f}"
            print(
                f"    max pre-FIRE monthly spend: {same_text} ILS to keep {year}, "
                f"{delay_text} ILS to delay FIRE by one year"
            )
        side = summary.get("side_job_gross_ils_to_fire_one_year_earlier")
        if fire_year_value := summary.get("fire_year"):
            side_text = "n/a" if side is None else f"{side:,.0f}"
            print(
                f"    side-job gross to FIRE one year earlier: {side_text} ILS/year "
                f"(today's shekels; target {int(fire_year_value) - 1})"
            )
    print("2027 salary and 35% bracket")
    for scenario in book.scenarios:
        row = next((item for item in ledger if item["scenario"] == scenario.name and item["year"] == 2027), None)
        if row is None:
            continue
        annual_taxable = row["taxable_gross_ils"]
        cap = 560280.0
        print(
            f"  {scenario.name}: monthly cash {row['monthly_gross_salary_ils']:,.2f}, "
            f"monthly net {row['monthly_net_pay_ils']:,.2f}, "
            f"monthly ברוטו למס {row['monthly_taxable_gross_ils']:,.2f}, "
            f"yearly ברוטו למס {annual_taxable:,.2f}, "
            f"room under 560,280: {cap - annual_taxable:,.2f}"
        )
    print("Savings check against the latest To IB column")
    print("  This replays the latest salary month. Projection years use the focal base, so their savings can differ.")
    for row in calibrations:
        print(
            f"  {row['scenario']}: modeled To IB {row['modeled_to_ib_annual']:,.0f} ILS/year, "
            f"actual {row['actual_to_ib_annual']:,.0f}, gap {row['to_ib_gap_annual']:,.0f}; "
            f"modeled net {row['modeled_net_monthly']:,.0f}/month vs actual {row['actual_net_monthly']:,.0f}"
        )
    for warning in facts.warnings:
        logging.warning(warning)
    logging.info("Saved inputs %s", inputs_copy)
    logging.info("Saved Schwab export %s", schwab_copy)
    logging.info("Wrote %s", output_path)


if __name__ == "__main__":
    main()
