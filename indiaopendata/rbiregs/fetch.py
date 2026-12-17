"""Polite, cached page fetching from RBI's sites.

The browser itself sits behind `PageBackend`, so tests and the crawler can swap it.
Every distinct page body is kept as its own snapshot and never overwritten.
"""

from __future__ import annotations

import hashlib
import json
import time
from collections.abc import Callable
from dataclasses import dataclass
from datetime import UTC, datetime
from pathlib import Path
from typing import Protocol
from urllib.parse import urlsplit

from indiaopendata.rbiregs.sources import ALLOWED_HOSTS


class PageBackend(Protocol):
    def get(self, url: str, timeout_s: float, form: dict[str, str] | None = None) -> str: ...


class FetchError(RuntimeError):
    pass


@dataclass(frozen=True)
class Snapshot:
    url: str
    fetched_at: datetime
    sha256: str
    path: Path
    from_cache: bool

    def text(self) -> str:
        return self.path.read_text(encoding="utf-8")


class PoliteFetcher:
    def __init__(
        self,
        backend: PageBackend,
        cache_dir: Path,
        min_interval_s: float = 2.5,
        timeout_s: float = 30.0,
        retries: int = 3,
        clock: Callable[[], float] = time.monotonic,
        sleep: Callable[[float], None] = time.sleep,
        now: Callable[[], datetime] = lambda: datetime.now(UTC),
    ) -> None:
        self._backend = backend
        self._cache_dir = cache_dir
        self._min_interval_s = min_interval_s
        self._timeout_s = timeout_s
        self._retries = retries
        self._clock = clock
        self._sleep = sleep
        self._now = now
        self._last_request: float | None = None

    def get(
        self,
        url: str,
        max_age_s: float | None = None,
        form: dict[str, str] | None = None,
        cache_key: str | None = None,
    ) -> Snapshot:
        """Latest snapshot of `url`; fetches when there is none or it is older than `max_age_s`.

        `form` posts the fields instead of a plain GET. Give a stable `cache_key` with it, because
        ASP.NET form state changes on every visit.
        """
        _check_host(url)
        if form is not None and cache_key is None:
            raise ValueError("A form request needs a cache_key")
        key = cache_key or url
        latest = self.latest(key)
        if latest is not None and (max_age_s is None or self._age_s(latest) <= max_age_s):
            return latest
        body = self._fetch_with_retries(url, form)
        return self._store(key, body, latest)

    def latest(self, key: str) -> Snapshot | None:
        index = self._read_index(key)
        if not index:
            return None
        entry = index[-1]
        return Snapshot(
            key, datetime.fromisoformat(entry["fetched_at"]), entry["sha256"], self._dir(key) / entry["file"], True
        )

    def _fetch_with_retries(self, url: str, form: dict[str, str] | None) -> str:
        last_error: Exception | None = None
        for attempt in range(self._retries):
            self._wait_turn()
            try:
                return self._backend.get(url, self._timeout_s, form)
            except Exception as exc:  # noqa: BLE001 - any backend failure is retried, then reported
                last_error = exc
                code = getattr(exc, "code", None)
                if code in _GONE:
                    break  # the page is not there; asking again will not bring it back
                if attempt + 1 < self._retries:
                    self._sleep(_backoff(exc, self._min_interval_s * (2**attempt)))
        raise FetchError(f"Could not fetch {url} after {attempt + 1} tries") from last_error

    def _wait_turn(self) -> None:
        if self._last_request is not None:
            wait = self._min_interval_s - (self._clock() - self._last_request)
            if wait > 0:
                self._sleep(wait)
        self._last_request = self._clock()

    def _store(self, url: str, body: str, latest: Snapshot | None) -> Snapshot:
        digest = hashlib.sha256(body.encode("utf-8")).hexdigest()
        fetched_at = self._now()
        index = self._read_index(url)
        if latest is not None and latest.sha256 == digest:
            index[-1]["checked_at"] = fetched_at.isoformat()
            self._write_index(url, index)
            return Snapshot(url, latest.fetched_at, digest, latest.path, False)
        folder = self._dir(url)
        folder.mkdir(parents=True, exist_ok=True)
        name = f"{fetched_at.strftime('%Y%m%dT%H%M%S%fZ')}-{digest[:12]}.html"
        (folder / name).write_text(body, encoding="utf-8")
        index.append({"fetched_at": fetched_at.isoformat(), "sha256": digest, "file": name, "url": url})
        self._write_index(url, index)
        return Snapshot(url, fetched_at, digest, folder / name, False)

    def _age_s(self, snapshot: Snapshot) -> float:
        index = self._read_index(snapshot.url)
        checked = datetime.fromisoformat(index[-1].get("checked_at", index[-1]["fetched_at"]))
        return (self._now() - checked).total_seconds()

    def _dir(self, url: str) -> Path:
        return self._cache_dir / hashlib.sha256(url.encode("utf-8")).hexdigest()[:32]

    def _read_index(self, url: str) -> list[dict[str, str]]:
        path = self._dir(url) / "index.json"
        return json.loads(path.read_text(encoding="utf-8")) if path.exists() else []

    def _write_index(self, url: str, index: list[dict[str, str]]) -> None:
        path = self._dir(url) / "index.json"
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(index, indent=1), encoding="utf-8")


# Status codes that will not change on a retry.
_GONE = {400, 401, 403, 404, 410}
# The longest a site's own Retry-After is followed, so one slow answer cannot stall the run.
MAX_BACKOFF_S = 120.0


def _backoff(exc: Exception, default_s: float) -> float:
    """Wait longer when the site says it is busy (429/503), as long as its Retry-After asks, up to a cap."""
    if getattr(exc, "code", None) not in (429, 503):
        return default_s
    headers = getattr(exc, "headers", None)
    raw = headers.get("Retry-After") if headers is not None else None
    try:
        asked = float(raw) if raw is not None else 0.0
    except ValueError:
        asked = 0.0  # an HTTP date; the default with a busy-site minimum is close enough
    return min(MAX_BACKOFF_S, max(default_s, asked, 30.0))


def _check_host(url: str) -> None:
    parts = urlsplit(url)
    if parts.scheme != "https" or (parts.hostname or "").lower() not in ALLOWED_HOSTS:
        raise FetchError(f"Refusing to fetch outside RBI's sites: {url}")
