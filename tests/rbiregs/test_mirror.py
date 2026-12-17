import json
from datetime import UTC, date, datetime, timedelta

from indiaopendata.rbiregs.fetch import FetchError, PoliteFetcher
from indiaopendata.rbiregs.mirror import (
    Mirror,
    fill_years,
    mirror_documents,
    to_fetch,
)
from indiaopendata.rbiregs.parse.listing import ListEntry
from indiaopendata.rbiregs.sources import SourceKind

BASE = "https://rbi.org.in/Scripts/"
DOC = "<html><body><p>To all Scheduled Commercial Banks</p></body></html>"


class Backend:
    """Answers from a dict; a missing URL or an Exception value fails like a real site."""

    def __init__(self, pages):
        self.pages = pages
        self.calls = []

    def get(self, url, timeout_s, form=None):
        self.calls.append(url)
        body = self.pages.get(url, DOC)
        if isinstance(body, Exception):
            raise body
        return body


def fetcher(tmp_path, backend):
    clock = {"t": 0.0}

    def sleep(s):
        clock["t"] += s

    return PoliteFetcher(
        backend,
        tmp_path / "pages",
        clock=lambda: clock["t"],
        sleep=sleep,
        now=lambda: datetime(2026, 12, 17, tzinfo=UTC) + timedelta(seconds=clock["t"]),
    )


def entry(n, listed_on=date(2026, 12, 1), title="Master Direction - Know Your Customer"):
    return ListEntry(title, listed_on, None, f"{BASE}NotificationUser.aspx?Id={n}&Mode=0", n, None, None)


def test_new_documents_are_fetched_once_and_dated(tmp_path):
    backend = Backend({})
    f = fetcher(tmp_path, backend)
    mirror = Mirror(tmp_path, f)
    rows = [entry(1), entry(2)]
    assert mirror_documents(f, mirror, SourceKind.NOTIFICATIONS, rows, docs=10) == 2
    assert len(backend.calls) == 2
    assert mirror.dates(SourceKind.NOTIFICATIONS, rows[0].url) == ["2026-12-01"]
    assert mirror_documents(f, mirror, SourceKind.NOTIFICATIONS, rows, docs=10) == 0
    assert len(backend.calls) == 2


def test_rows_only_for_other_entities_are_left_out(tmp_path):
    mirror = Mirror(tmp_path, fetcher(tmp_path, Backend({})))
    nbfc = entry(3, title="Non-Banking Financial Companies - Scale Based Regulation")
    assert to_fetch(mirror, SourceKind.NOTIFICATIONS, [nbfc, entry(4)]) == [(entry(4), False)]


def test_a_new_date_on_the_list_reads_the_page_again(tmp_path):
    backend = Backend({})
    f = fetcher(tmp_path, backend)
    mirror = Mirror(tmp_path, f)
    mirror_documents(f, mirror, SourceKind.MASTER_DIRECTIONS, [entry(5)], docs=10)
    amended = entry(5, listed_on=date(2026, 12, 15))
    assert to_fetch(mirror, SourceKind.MASTER_DIRECTIONS, [amended]) == [(amended, True)]
    mirror_documents(f, mirror, SourceKind.MASTER_DIRECTIONS, [amended], docs=10)
    assert len(backend.calls) == 2
    assert mirror.dates(SourceKind.MASTER_DIRECTIONS, amended.url) == ["2026-12-01", "2026-12-15"]
    assert not mirror.pending_reread


def test_a_failed_re_read_keeps_the_date_unseen_and_is_reported(tmp_path):
    backend = Backend({})
    f = fetcher(tmp_path, backend)
    mirror = Mirror(tmp_path, f)
    mirror_documents(f, mirror, SourceKind.MASTER_DIRECTIONS, [entry(6)], docs=10)
    amended = entry(6, listed_on=date(2026, 12, 15))
    backend.pages[amended.url] = OSError("down")
    mirror_documents(f, mirror, SourceKind.MASTER_DIRECTIONS, [amended], docs=10)
    assert mirror.dates(SourceKind.MASTER_DIRECTIONS, amended.url) == ["2026-12-01"]
    assert mirror.pending_reread == [amended.url]
    assert mirror.failed == [amended.url]


def test_documents_past_the_budget_wait_for_the_next_run(tmp_path):
    f = fetcher(tmp_path, Backend({}))
    mirror = Mirror(tmp_path, f)
    rows = [entry(n) for n in range(7, 10)]
    assert mirror_documents(f, mirror, SourceKind.NOTIFICATIONS, rows, docs=2) == 2
    assert to_fetch(mirror, SourceKind.NOTIFICATIONS, rows) == [(rows[2], False)]
    assert mirror.dates(SourceKind.NOTIFICATIONS, rows[2].url) == []


def test_five_failures_in_a_row_stop_the_list(tmp_path):
    rows = [entry(n) for n in range(10, 17)]
    f = fetcher(tmp_path, Backend({row.url: OSError("down") for row in rows}))
    mirror = Mirror(tmp_path, f)
    try:
        mirror_documents(f, mirror, SourceKind.NOTIFICATIONS, rows, docs=10)
    except FetchError:
        pass
    else:
        raise AssertionError("expected the list to stop")
    assert len(mirror.failed) == 5


def test_listed_dates_survive_a_new_run(tmp_path):
    f = fetcher(tmp_path, Backend({}))
    mirror = Mirror(tmp_path, f)
    mirror_documents(f, mirror, SourceKind.FAQS, [entry(20)], docs=1)
    mirror.save()
    saved = json.loads((tmp_path / "listed.json").read_text())
    assert saved["faqs"][entry(20).url] == ["2026-12-01"]
    assert Mirror(tmp_path, f).dates(SourceKind.FAQS, entry(20).url) == ["2026-12-01"]


def test_fill_years_moves_to_older_years_once_newer_ones_are_full():
    used = {2026: 0, 2025: 3, 2024: 5}
    assert fill_years(2026, 2016, 5, lambda year, left: min(used.get(year, 0), left)) == [2026, 2025, 2024]
