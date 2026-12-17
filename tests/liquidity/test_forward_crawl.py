from datetime import date

from indiaopendata.liquidity.crawl import FORWARD_GAPS, crawl_forwards
from indiaopendata.liquidity.fetch import PoliteFetcher
from indiaopendata.liquidity.sources import FORWARD_BOOK_KNOWN_ID, bulletin_page_url
from indiaopendata.liquidity.store import Store


class Backend:
    def __init__(self, pages: dict[str, str]) -> None:
        self.pages = pages
        self.calls: list[str] = []

    def get(self, url: str, timeout_s: float, form: dict[str, str] | None = None) -> str:
        self.calls.append(url)
        return self.pages.get(url, "<html><body>Another Bulletin table</body></html>")


def _book(fixture_html, as_on: str) -> str:
    return fixture_html("forward_book_2026_09_30.html").replace("September 30, 2026", as_on)


def _fetcher(tmp_path, backend):
    return PoliteFetcher(backend, tmp_path / "raw", min_interval_s=0, sleep=lambda s: None)


def test_finds_earlier_months_back_to_the_oldest(tmp_path, fixture_html):
    known = FORWARD_BOOK_KNOWN_ID
    backend = Backend(
        {
            bulletin_page_url(known): _book(fixture_html, "September 30, 2026"),
            bulletin_page_url(known - 66): _book(fixture_html, "August 31, 2026"),
            bulletin_page_url(known - 66 - 64): _book(fixture_html, "July 31, 2026"),
        }
    )
    store = Store(tmp_path)
    counts = crawl_forwards(_fetcher(tmp_path, backend), store, 100, date(2026, 8, 1), date(2026, 12, 1))
    assert sorted(b.as_on for b in store.forward_books()) == [date(2026, 7, 31), date(2026, 8, 31), date(2026, 9, 30)]
    assert counts["forward_book"] == 3
    # The page shows no Bulletin date, so it counts as out eight weeks after the 'as on' date.
    assert min(b.released_on for b in store.forward_books()) == date(2026, 9, 25)
    # A second run fetches nothing: every page is known and the oldest month is reached.
    calls = len(backend.calls)
    crawl_forwards(_fetcher(tmp_path, backend), store, 100, date(2026, 8, 1), date(2026, 12, 1))
    assert len(backend.calls) == calls


def test_next_month_is_tried_again_until_it_is_out(tmp_path, fixture_html):
    known = FORWARD_BOOK_KNOWN_ID
    pages = {bulletin_page_url(known): _book(fixture_html, "September 30, 2026")}
    backend = Backend(pages)
    store = Store(tmp_path)
    today = date(2027, 1, 5)  # October's table is due
    counts = crawl_forwards(_fetcher(tmp_path, backend), store, 100, date(2026, 9, 30), today)
    assert counts["next_not_found"] == 1
    assert counts["fetched"] == 1 + len(FORWARD_GAPS)
    pages[bulletin_page_url(known + 67)] = _book(fixture_html, "October 31, 2026")
    fetcher = PoliteFetcher(backend, tmp_path / "raw", min_interval_s=0, sleep=lambda s: None, now=lambda: _later())
    crawl_forwards(fetcher, store, 100, date(2026, 9, 30), today)
    assert date(2026, 10, 31) in {b.as_on for b in store.forward_books()}


def _later():
    from datetime import UTC, datetime

    return datetime(2030, 1, 1, tzinfo=UTC)
