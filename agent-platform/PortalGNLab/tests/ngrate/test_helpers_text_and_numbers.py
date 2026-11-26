"""Small pure helpers, each against the .NET behaviour its docstring names."""
from datetime import date

import pytest

from pgl.bmes_report.ngrate_chain.common import (
    calc_ppm,
    culture_key,
    format_double,
    normalize_key,
    normalize_text,
    nsum,
    parse_qty,
    process_type_order,
)
from pgl.bmes_report.ngrate_chain.periods import format_date_header, parse_date, week_of_year


def test_normalize_text_like_ngrate_service():
    assert normalize_text("  Over   glue\r\nFS ") == "Over glue FS"
    assert normalize_text("NG 'over' “bond”~x") == "NG over bond x"
    assert normalize_text("[A]+B") == "A_ B"  # "[" removed, "]" → "_", "+" → " "
    assert normalize_text("   ") == "" and normalize_text(None) == ""


def test_parse_qty_is_number_styles_any_with_zero_on_failure():
    assert parse_qty("1,234.5") == 1234.5
    assert parse_qty(" 42 ") == 42.0 and parse_qty("-3") == -3.0 and parse_qty("1e3") == 1000.0
    assert parse_qty("") == 0.0 and parse_qty("abc") == 0.0 and parse_qty("1_000") == 0.0 and parse_qty("nan") == 0.0
    assert format_double(15.0) == "15" and format_double(2.5) == "2.5"


def test_calc_ppm_rounds_half_to_even_and_needs_positive_input():
    assert calc_ppm(0, 5) == 0 and calc_ppm(-1, 5) == 0
    assert calc_ppm(30000, 80) == 2667  # 2,666.67
    assert float(round(2.5)) == 2.0 and float(round(3.5)) == 4.0  # Math.Round(x, 0) is MidpointRounding.ToEven too


def test_nsum_adds_left_to_right_like_linq_sum():
    values = [0.1] * 10
    total = 0.0
    for v in values:
        total += v
    assert nsum(values) == total != 1.0  # Python 3.12+ sum() would compensate and give 1.0


def test_week_of_year_first_day_rule_monday_start():
    # Calendar.GetWeekOfYear(CalendarWeekRule.FirstDay, DayOfWeek.Monday)
    assert week_of_year(date(2026, 1, 1)) == 1 and week_of_year(date(2026, 1, 4)) == 1  # Thu..Sun
    assert week_of_year(date(2026, 1, 5)) == 2
    assert week_of_year(date(2025, 12, 29)) == 53 and week_of_year(date(2025, 1, 1)) == 1
    assert week_of_year(date(2025, 1, 6)) == 2  # Jan 1 2025 is a Wednesday; the first Monday opens week 2


def test_dates_and_headers():
    assert parse_date("2026-04-01") == date(2026, 4, 1) and parse_date("2026-04-01T00:00:00") == date(2026, 4, 1)
    assert parse_date("20260401") is None and parse_date("2026-02-30") is None and parse_date("") is None
    assert format_date_header("2026-04-01") == "04/01" and format_date_header("abcdefg") == "cdefg"


def test_process_type_order_and_culture_sort():
    assert [process_type_order(t) for t in ("SUB", "MAIN", "FUNCTION", "VISUAL", "SUB4", "ETC")] == [1, 2, 3, 4, 1, 5]
    assert sorted(["SUB4", "SUB", "sub3", "Sub"], key=culture_key) == ["Sub", "SUB", "sub3", "SUB4"]  # letters first, case only breaks ties


def test_normalize_key_keeps_upper_case_letters_and_digits():
    assert normalize_key("MSM-X526/X626B") == "MSMX526X626B"
    assert normalize_key("Hearing Test") == "HEARINGTEST" and normalize_key(None) == ""
    assert normalize_key("원자재 1") == "원자재1"


@pytest.mark.parametrize("text,expected", [("40%", 0.4), ("100%", 1.0), ("", None), ("x", None), ("1%", 1.0)])
def test_share_parsing(text, expected):
    from pgl.bmes_report.ngrate_chain.cause import _parse_share

    assert _parse_share(text) == expected  # "1%" stays 1.0: only values above 1 are divided by 100 (:236)
