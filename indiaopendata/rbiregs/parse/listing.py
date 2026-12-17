"""Read RBI list pages: notifications, Master Directions, amendment directions, drafts and FAQs.

They share one layout: a `table.tablebg` whose `td.tableheader` rows are either a group
name (such as "Commercial Banks") or a date, followed by one row per document. The FAQ
list puts each FAQ's date in bold at the start of its link instead.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import date, datetime
from urllib.parse import parse_qs, urljoin, urlsplit

from bs4 import BeautifulSoup, Tag

from indiaopendata.rbiregs.parse.urls import normalise_url

_DATE = re.compile(r"^[A-Z][a-z]{2} \d{1,2}, \d{4}$")
_SIZE = re.compile(r"\b([\d.]+)\s*kb\b", re.IGNORECASE)


@dataclass(frozen=True)
class ListEntry:
    title: str
    listed_on: date | None
    group: str | None
    url: str | None
    rbi_id: int | None
    pdf_url: str | None
    pdf_kb: float | None


def parse_listing(html: str, page_url: str) -> list[ListEntry]:
    soup = BeautifulSoup(html, "lxml")
    table = soup.find("table", class_="tablebg")
    if table is None:
        return []
    entries: list[ListEntry] = []
    group: str | None = None
    listed_on: date | None = None
    for row in table.find_all("tr"):
        header = row.find("td", class_="tableheader")
        if header is not None:
            text = header.get_text(" ", strip=True)
            if _DATE.match(text):
                listed_on = datetime.strptime(text, "%b %d, %Y").date()
            else:
                group, listed_on = text, None
            continue
        entry = _entry(row, page_url, group, listed_on)
        if entry is not None:
            entries.append(entry)
    return entries


def form_fields(html: str) -> dict[str, str]:
    """Hidden ASP.NET form fields needed to ask the notifications page for another year or month."""
    soup = BeautifulSoup(html, "lxml")
    form = soup.find("form", id="form1")
    if form is None:
        return {}
    return {
        field["name"]: field.get("value", "")
        for field in form.find_all("input", attrs={"type": "hidden"})
        if field.get("name")
    }


def _entry(row: Tag, page_url: str, group: str | None, listed_on: date | None) -> ListEntry | None:
    cells = row.find_all("td", recursive=False)
    if not cells:
        return None
    link = cells[0].find("a", href=True)
    bold = link.find("b") if link else None
    if bold is not None and _DATE.match(bold.get_text(" ", strip=True)):
        listed_on = datetime.strptime(bold.get_text(" ", strip=True), "%b %d, %Y").date()
        bold.extract()
    title = " ".join(cells[0].get_text(" ", strip=True).split())
    if not title:
        return None
    url = normalise_url(urljoin(page_url, link["href"])) if link else None
    pdf = row.find("a", href=re.compile(r"\.pdf$", re.IGNORECASE))
    size = _SIZE.search(cells[-1].get_text(" ", strip=True)) if len(cells) > 1 else None
    return ListEntry(
        title=title,
        listed_on=listed_on,
        group=group,
        url=url,
        rbi_id=id_from(url),
        pdf_url=normalise_url(urljoin(page_url, pdf["href"])) if pdf else None,
        pdf_kb=float(size.group(1)) if size else None,
    )


def id_from(url: str | None) -> int | None:
    if url is None:
        return None
    query = {k.lower(): v for k, v in parse_qs(urlsplit(url).query).items()}
    value = query.get("id", [None])[0]
    return int(value) if value and value.isdigit() else None
