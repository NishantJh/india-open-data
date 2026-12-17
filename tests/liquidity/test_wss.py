from datetime import date

import pytest

from indiaopendata.liquidity.parse.wss import NotWssTable, header_dates, parse_rbi_balance_sheet, parse_reserve_money


def test_header_dates_carry_years_across_columns():
    assert header_dates("2025 2026 Sep. 05 Aug. 28 Sep. 04") == [
        date(2025, 9, 5),
        date(2026, 8, 28),
        date(2026, 9, 4),
    ]
    assert header_dates("2025 2026 Jan. 03 Dec. 26 Jan. 02") == [
        date(2025, 1, 3),
        date(2025, 12, 26),
        date(2026, 1, 2),
    ]
    assert header_dates("2025-26 2026-27 2026 Mar. 31 Sep. 26") == [date(2026, 3, 31), date(2026, 9, 26)]


def test_rbi_balance_sheet(fixture_html):
    sheet = parse_rbi_balance_sheet(fixture_html("wss_rbi_balance_2026_09_04.html"))
    assert sheet.as_on == date(2026, 9, 4)
    assert sheet.notes_in_circulation == 4252033
    assert sheet.central_govt_deposits == 101
    assert sheet.bank_deposits == 810050
    assert sheet.rupee_securities == 2280480
    assert sheet.loans_to_centre == 0


def test_reserve_money(fixture_html):
    money = parse_reserve_money(fixture_html("wss_reserve_money_2026_09_26.html"))
    assert money.as_on == date(2026, 9, 26)
    assert money.net_rbi_credit_to_centre == 1855188
    assert money.currency_in_circulation == 4302657
    assert money.bankers_deposits == 845849


def test_other_pages_are_refused(fixture_html):
    with pytest.raises(NotWssTable):
        parse_reserve_money(fixture_html("wss_rbi_balance_2026_09_04.html"))
    with pytest.raises(NotWssTable):
        parse_rbi_balance_sheet(fixture_html("mmo_2025_09_18.html"))
