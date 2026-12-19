#!/usr/bin/env python3

"""
Main script to fetch IB account info and write to Excel
"""

import logging
import argparse
import pathlib
from ib_account_info_fetcher_class import IbAccountInfoFetcher


def set_logging_settings():
    """
    Set logging settings for the application: info level for all messages, warning level for ibapi messages
    """
    logging.basicConfig(level=logging.INFO, format='%(levelname)s: %(message)s')
    # ibapi logs every request/response at INFO; keep only our app messages at INFO
    logging.getLogger("ibapi").setLevel(logging.WARNING)


def parse_arguments():
    """
    Parse command line arguments:
    --excel: Whether to write the account info to an Excel file
    --json-config: Path to account JSON (default: account_config.json next to this script)
    """
    parser = argparse.ArgumentParser(description='Process some arguments.')
    parser.add_argument(
        '--excel',
        action='store_true',
        default=True,
        help='Whether to write the account info to an Excel file'
    )
    parser.add_argument(
        '--json-config',
        type=pathlib.Path,
        default=pathlib.Path(__file__).resolve().parent / "account_config.json",
        help='Path to account JSON (default: account_config.json next to this script)',
    )
    return parser.parse_args()


if __name__ == "__main__":
    set_logging_settings()
    args = parse_arguments()

    with IbAccountInfoFetcher(config_path=args.json_config) as ib_account_info_fetcher:
        sum_info, account_info = ib_account_info_fetcher.get_account_info(write_to_excel=args.excel)
        print("Sum of all accounts:\n", sum_info)
