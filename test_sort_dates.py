#!/usr/bin/env python3
"""Tests for ascending date sorting."""

import unittest

from sort_dates import parse_date, sort_dates_ascending


class SortDatesAscendingTests(unittest.TestCase):
    def test_sorts_iso_dates_ascending(self) -> None:
        dates = ["2026-07-27", "2024-01-01", "2025-12-31"]
        self.assertEqual(
            sort_dates_ascending(dates),
            ["2024-01-01", "2025-12-31", "2026-07-27"],
        )

    def test_mixed_formats_sorted_as_dates(self) -> None:
        dates = ["July 4, 2025", "2024-12-25", "01/15/2025", "15 Mar 2024"]
        self.assertEqual(
            sort_dates_ascending(dates),
            ["2024-03-15", "2024-12-25", "2025-01-15", "2025-07-04"],
        )

    def test_custom_output_format(self) -> None:
        dates = ["2025-02-01", "2024-11-30"]
        self.assertEqual(
            sort_dates_ascending(dates, output_format="%b %d, %Y"),
            ["Nov 30, 2024", "Feb 01, 2025"],
        )

    def test_parse_iso_datetime(self) -> None:
        self.assertEqual(parse_date("2026-07-27T14:33:00Z").isoformat(), "2026-07-27")

    def test_rejects_unrecognized_format(self) -> None:
        with self.assertRaises(ValueError):
            parse_date("not-a-date")


if __name__ == "__main__":
    unittest.main()
