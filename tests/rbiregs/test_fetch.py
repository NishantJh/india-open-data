from datetime import UTC, datetime, timedelta

import pytest

from indiaopendata.rbiregs.fetch import FetchError, PoliteFetcher

URL = "https://www.rbi.org.in/Scripts/NotificationUser.aspx?Id=1&Mode=0"


class FakeBackend:
    def __init__(self, bodies):
        self.bodies = list(bodies)
        self.calls = []

    def get(self, url, timeout_s, form=None):
        self.calls.append((url, form) if form else url)
        body = self.bodies.pop(0)
        if isinstance(body, Exception):
            raise body
        return body


class FakeTime:
    def __init__(self):
        self.t = 0.0
        self.slept = []
        self.wall = datetime(2026, 12, 11, tzinfo=UTC)

    def clock(self):
        return self.t

    def sleep(self, s):
        self.slept.append(s)
        self.t += s

    def now(self):
        return self.wall + timedelta(seconds=self.t)


def make(tmp_path, bodies, **kw):
    ft = FakeTime()
    backend = FakeBackend(bodies)
    f = PoliteFetcher(backend, tmp_path, clock=ft.clock, sleep=ft.sleep, now=ft.now, **kw)
    return f, backend, ft


def test_cache_hit_does_not_fetch(tmp_path):
    f, backend, _ = make(tmp_path, ["<p>a</p>"])
    first = f.get(URL)
    second = f.get(URL)
    assert backend.calls == [URL]
    assert second.from_cache and second.text() == first.text() == "<p>a</p>"


def test_changed_page_keeps_both_snapshots(tmp_path):
    f, _, ft = make(tmp_path, ["<p>a</p>", "<p>b</p>"])
    old = f.get(URL)
    ft.t += 100
    new = f.get(URL, max_age_s=10)
    assert old.path != new.path and old.path.read_text() == "<p>a</p>" and new.text() == "<p>b</p>"


def test_waits_between_requests(tmp_path):
    f, _, ft = make(tmp_path, ["a", "b"], min_interval_s=2.5)
    f.get(URL)
    f.get(URL + "x")
    assert ft.slept == [2.5]


def test_retries_then_fails(tmp_path):
    f, backend, _ = make(tmp_path, [OSError("x")] * 3, retries=3)
    with pytest.raises(FetchError):
        f.get(URL)
    assert len(backend.calls) == 3


def test_refuses_other_hosts(tmp_path):
    f, backend, _ = make(tmp_path, [])
    with pytest.raises(FetchError):
        f.get("https://example.com/")
    with pytest.raises(FetchError):
        f.get("http://www.rbi.org.in/")
    assert backend.calls == []


def test_form_request_needs_cache_key_and_uses_it(tmp_path):
    f, backend, _ = make(tmp_path, ["<p>2016</p>"])
    with pytest.raises(ValueError):
        f.get(URL, form={"hdnYear": "2016"})
    snap = f.get(URL, form={"hdnYear": "2016"}, cache_key="notifications:2016:0")
    again = f.get(URL, form={"hdnYear": "2016"}, cache_key="notifications:2016:0")
    assert backend.calls == [(URL, {"hdnYear": "2016"})] and again.from_cache and snap.text() == "<p>2016</p>"


class HTTPFail(Exception):
    def __init__(self, code, retry_after=None):
        super().__init__(code)
        self.code = code
        self.headers = {"Retry-After": retry_after} if retry_after else {}


def test_a_missing_page_is_not_asked_for_again(tmp_path):
    f, backend, ft = make(tmp_path, [HTTPFail(404)] * 3, retries=3)
    with pytest.raises(FetchError, match="after 1 tries"):
        f.get(URL)
    assert len(backend.calls) == 1 and ft.slept == []


def test_a_busy_site_gets_a_longer_rest(tmp_path):
    f, backend, ft = make(tmp_path, [HTTPFail(429, "45"), HTTPFail(503), HTTPFail(503, "9999"), "ok"], retries=4)
    assert f.get(URL).text() == "ok"
    rests = [s for s in ft.slept if s > 2.5]
    assert rests == [45.0, 30.0, 120.0]  # asked-for wait, busy minimum, capped


def test_no_rest_after_the_last_try(tmp_path):
    f, backend, ft = make(tmp_path, [OSError("x")] * 2, retries=2)
    with pytest.raises(FetchError):
        f.get(URL)
    assert ft.slept.count(2.5) <= 2 and 5.0 not in ft.slept
