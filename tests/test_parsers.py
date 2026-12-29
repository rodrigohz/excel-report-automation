from datetime import date, datetime

from excel_report.parsers import parse_currency, parse_date, parse_quantity


def test_parse_currency_plain_number() -> None:
    assert parse_currency(1234.5) == 1234.5
    assert parse_currency(80) == 80.0


def test_parse_currency_strings() -> None:
    assert parse_currency("$1,234.50") == 1234.50
    assert parse_currency("USD 1,234.50") == 1234.50
    assert parse_currency("  $86.00 ") == 86.00
    assert parse_currency("(123.40)") == -123.40
    assert parse_currency("-$19.00") == -19.00


def test_parse_currency_rejects_garbage() -> None:
    assert parse_currency("not a number") is None
    assert parse_currency("") is None
    assert parse_currency(None) is None


def test_parse_date_formats() -> None:
    assert parse_date("2026-01-15") == date(2026, 1, 15)
    assert parse_date("01/15/2026") == date(2026, 1, 15)
    assert parse_date("1/5/26") == date(2026, 1, 5)
    assert parse_date("15-Jan-2026") == date(2026, 1, 15)
    assert parse_date("Jan 15, 2026") == date(2026, 1, 15)
    assert parse_date("2026/02/03") == date(2026, 2, 3)
    assert parse_date(datetime(2026, 3, 4, 9, 30)) == date(2026, 3, 4)
    assert parse_date(date(2026, 3, 4)) == date(2026, 3, 4)


def test_parse_date_rejects_invalid() -> None:
    assert parse_date("n/a") is None
    assert parse_date("02/30/2026") is None
    assert parse_date("") is None


def test_parse_quantity() -> None:
    assert parse_quantity("12") == 12.0
    assert parse_quantity("") is None
