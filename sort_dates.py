#!/usr/bin/env python3
"""Sort date strings into ascending chronological order."""

from __future__ import annotations

import argparse
import sys
from datetime import date, datetime
from typing import Iterable

DATE_FORMATS = (
    "%Y-%m-%d",
    "%Y/%m/%d",
    "%m/%d/%Y",
    "%d/%m/%Y",
    "%d-%m-%Y",
    "%b %d, %Y",
    "%B %d, %Y",
    "%d %b %Y",
    "%d %B %Y",
    "%Y-%m-%dT%H:%M:%S",
    "%Y-%m-%dT%H:%M:%SZ",
    "%Y-%m-%d %H:%M:%S",
)


def parse_date(value: str) -> date:
    """Parse a date or datetime string into a ``date``.

    Raises:
        ValueError: If none of the supported formats match.
    """
    text = value.strip()
    if not text:
        raise ValueError("empty date string")

    # ISO dates and datetimes (handles optional timezone offsets via fromisoformat)
    try:
        return datetime.fromisoformat(text.replace("Z", "+00:00")).date()
    except ValueError:
        pass

    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue

    raise ValueError(f"unrecognized date format: {value!r}")


def sort_dates_ascending(values: Iterable[str], output_format: str = "%Y-%m-%d") -> list[str]:
    """Return date strings sorted ascending, formatted uniformly."""
    parsed = [(parse_date(value), value) for value in values]
    parsed.sort(key=lambda item: item[0])
    return [item[0].strftime(output_format) for item in parsed]


def _read_inputs(args: argparse.Namespace) -> list[str]:
    values = list(args.dates)
    if args.file:
        with open(args.file, encoding="utf-8") as handle:
            values.extend(line.strip() for line in handle if line.strip())
    if not values and not sys.stdin.isatty():
        values.extend(line.strip() for line in sys.stdin if line.strip())
    return values


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Sort dates into ascending chronological order.",
    )
    parser.add_argument(
        "dates",
        nargs="*",
        help="Date strings to sort (also accepts --file or stdin)",
    )
    parser.add_argument(
        "-f",
        "--file",
        help="Read one date per line from this file",
    )
    parser.add_argument(
        "-o",
        "--output-format",
        default="%Y-%m-%d",
        help="strftime format for output (default: %%Y-%%m-%%d)",
    )
    args = parser.parse_args(argv)

    values = _read_inputs(args)
    if not values:
        parser.error("provide dates as arguments, via --file, or on stdin")

    try:
        sorted_dates = sort_dates_ascending(values, output_format=args.output_format)
    except ValueError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 1

    for item in sorted_dates:
        print(item)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
