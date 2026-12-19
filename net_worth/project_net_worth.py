#!/usr/bin/env python3
"""Project net worth and the FIRE year from the local investing workbooks."""

from __future__ import annotations

import argparse
import logging
from pathlib import Path

from projection.build_inputs import write_inputs
from projection.load_facts import load_facts
from projection.load_scenarios import load_scenarios
from projection.simulate import run_all
from projection.write_output import write_output


ROOT = Path(__file__).resolve().parent.parent


def parse_arguments() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Project net worth and FIRE year.")
    parser.add_argument("--inputs", type=Path, default=ROOT / "net_worth" / "data" / "projection_inputs.xlsx")
    parser.add_argument("--equity", type=Path, default=ROOT / "net_worth" / "data" / "equity_awards.xlsx")
    parser.add_argument("--account-info", type=Path, default=ROOT / "shared_data" / "account_info.xlsx")
    parser.add_argument("--salary", type=Path, default=ROOT / "net_worth" / "data" / "Salary.xlsx")
    parser.add_argument("--output", type=Path, default=ROOT / "net_worth" / "data" / "projection_output.xlsx")
    parser.add_argument(
        "--init-inputs",
        action="store_true",
        help="Rewrite the inputs workbook from the latest facts, then exit.",
    )
    return parser.parse_args()


def main() -> None:
    logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")
    args = parse_arguments()
    facts = load_facts(args.account_info, args.salary, args.equity)
    if args.init_inputs or not args.inputs.exists():
        write_inputs(args.inputs, facts)
        logging.info("Wrote %s", args.inputs)
        if args.init_inputs:
            return

    book = load_scenarios(args.inputs)
    ledger, summaries, calibrations = run_all(facts, book)
    write_output(args.output, facts, book, ledger, summaries, calibrations)

    print("FIRE summary")
    for summary in summaries:
        year = summary["fire_year"] or "not within horizon"
        rate = summary["withdrawal_rate"]
        print(
            f"  {summary['scenario']}: {rate:.1%} -> {year} (age {summary['fire_age']}), "
            f"snapshot liquid {summary['snapshot_liquid_ils']:,.0f} ILS"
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
    logging.info("Wrote %s", args.output)


if __name__ == "__main__":
    main()
