"""Read one press release page: its date, title and body."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date

from bs4 import Tag

from indiaopendata.liquidity.parse.common import cell_text, first_date, soup


@dataclass(frozen=True)
class Release:
    title: str
    released_on: date | None
    body: Tag | None
    text: str


def parse_release(html: str) -> Release:
    page = soup(html)
    # RBI's older pages wrap a release in table.tablebg, newer ones in table.brd-ptable1.
    table = page.find("table", class_=["tablebg", "brd-ptable1"])
    if table is None:
        header = page.find("td", class_="tableheader")
        table = header.find_parent("table") if header is not None else None
    if table is None:
        return Release("", None, None, "")
    title, released_on = "", None
    for header in table.find_all("td", class_="tableheader"):
        text = cell_text(header)
        if text.lower().startswith("date") and released_on is None:
            released_on = first_date(text)
        elif text and header.find("b") is not None and not title:
            title = text
    body = table.find("tr", class_="tablecontent1")
    text = cell_text(body) if body is not None else ""
    return Release(title, released_on, body, text)
