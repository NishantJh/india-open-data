from datetime import date

import pytest

from indiaopendata.liquidity.parse.mmo import NotMoneyMarketOperations, parse_mmo


def test_reads_the_headline_rows(fixture_html):
    record = parse_mmo(fixture_html("mmo_2025_09_18.html"))
    assert record.as_on == date(2025, 9, 18)
    assert record.released_on == date(2025, 9, 19)
    assert record.net_liquidity_injected == -22774.17
    assert record.liquidity_surplus == 22774.17
    assert record.net_from_today == -83678.0
    assert record.net_from_outstanding == 60903.83
    assert record.slf == 10318.83


def test_reads_reserves_government_cash_and_durable_liquidity(fixture_html):
    record = parse_mmo(fixture_html("mmo_2025_09_18.html"))
    assert record.cash_balances == 870238.01
    assert record.cash_balances_on == date(2025, 9, 18)
    assert record.reserve_requirement == 904057.0
    assert record.fortnight_ending == date(2025, 9, 19)
    assert record.excess_reserves == pytest.approx(870238.01 - 904057.0)
    assert record.gcb_surplus_reckoned == 25006.0
    assert record.net_durable_liquidity == 485401.0
    assert record.durable_as_on == date(2025, 8, 22)


def test_keeps_term_operations_and_drops_overnight_ones(fixture_html):
    record = parse_mmo(fixture_html("mmo_2025_09_18.html"))
    kinds = {(op.kind, op.amount, op.maturity) for op in record.operations}
    assert ("repo", 50000.0, date(2025, 9, 26)) in kinds
    assert ("repo", 585.0, date(2025, 9, 19)) in kinds
    assert all(op.amount not in (111533.0, 2849.0, 25006.0) for op in record.operations)


def test_refuses_other_releases(fixture_html):
    with pytest.raises(NotMoneyMarketOperations):
        parse_mmo(fixture_html("tbill_calendar_q3fy27.html"))


@pytest.mark.parametrize("wrapper", ['table class="brd-ptable1"', "table"])
def test_newer_page_layouts_parse_the_same(fixture_html, wrapper):
    """RBI moved releases from table.tablebg to table.brd-ptable1 in 2026; older and newer pages read the same."""
    html = fixture_html("mmo_2025_09_18.html")
    newer = html.replace('table class="tablebg"', wrapper)
    assert newer != html
    assert parse_mmo(newer) == parse_mmo(html)
