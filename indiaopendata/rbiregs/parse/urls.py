"""One spelling for RBI links, so the same document always gets the same address."""

from __future__ import annotations

from urllib.parse import urlsplit, urlunsplit

_RBI_HOSTS = {"rbi.org.in", "www.rbi.org.in", "rbidocs.rbi.org.in"}


def normalise_url(url: str) -> str:
    """Use https, drop `www.` from rbi.org.in, and spell the `/Scripts/` folder one way.

    RBI pages link to the same page as `http://www.rbi.org.in/scripts/...` and
    `https://rbi.org.in/Scripts/...`. Other sites are left alone.
    """
    parts = urlsplit(url)
    host = parts.hostname or ""
    if host not in _RBI_HOSTS:
        return url
    if host == "www.rbi.org.in":
        host = "rbi.org.in"
    path = parts.path
    if path.lower().startswith("/scripts/"):
        path = "/Scripts/" + path[len("/scripts/") :]
    return urlunsplit(("https", host, path, parts.query, ""))
