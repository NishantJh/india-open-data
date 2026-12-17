from datetime import date

from indiaopendata.liquidity.parse.forwards import parse_forward_book


def test_forward_book(fixture_html):
    book = parse_forward_book(fixture_html("forward_book_2026_09_30.html"), released_on=date(2026, 11, 25))
    assert book.as_on == date(2026, 9, 30)
    assert book.up_to_1m == -17849
    assert book.m1_to_3m == -9147
    assert book.m3_to_1y == -13216
    assert book.over_1y == -198963


def test_as_on_date_is_the_table_s_not_the_bulletin_s(fixture_html):
    # Real Bulletin pages show "Date : Nov 25, 2026" near the table title.
    html = fixture_html("forward_book_2026_09_30.html").replace(
        "No. 4A:", "Date : Nov 25, 2026 No. 4A: Maturity Breakdown of Outstanding Forwards Nov 25, 2026 No. 4A:", 1
    )
    book = parse_forward_book(html)
    assert book.as_on == date(2026, 9, 30)
    assert book.released_on == date(2026, 11, 25)
