"""Plain HTTPS backend. RBI's HTML pages need no browser; the browser backend is kept for pages that do."""

from __future__ import annotations

import urllib.parse
import urllib.request

USER_AGENT = "india-open-data/0.1 (open mirror of public RBI pages; one request every few seconds; +https://github.com/NishantJh/india-open-data)"


class HttpBackend:
    def get(self, url: str, timeout_s: float, form: dict[str, str] | None = None) -> str:
        data = urllib.parse.urlencode(form).encode("utf-8") if form is not None else None
        headers = {"User-Agent": USER_AGENT}
        if data is not None:
            headers["Content-Type"] = "application/x-www-form-urlencoded"
        request = urllib.request.Request(url, data=data, headers=headers)
        with urllib.request.urlopen(request, timeout=timeout_s) as response:  # noqa: S310 - host checked by fetcher
            charset = response.headers.get_content_charset() or "utf-8"
            return response.read().decode(charset, errors="replace")
