"""Read RBI's plain circular tables: withdrawn circulars and standalone circulars.

These pages hold one or more `table.tablebg` tables. Most start with a header row
("S No. | Circular Number | Circular Name/Title | Date"). The RRA 2.0 withdrawal table has
no header and reads "Date | Subject | Department". Each table's section is the text just
before it, such as "Circulars Withdrawn by the Department of Regulation".
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime
from urllib.parse import urljoin

from bs4 import BeautifulSoup, Tag

from indiaopendata.rbiregs.parse.listing import id_from
from indiaopendata.rbiregs.parse.urls import normalise_url

_COLUMNS = {
    "serial": ("s no", "sr. no", "sr no", "s. no"),
    "circular_no": ("circular number", "circular no"),
    "title": ("circular name", "subject", "title"),
    "issued_on": ("date",),
    "department": ("department",),
}
_NO_HEADER = ("issued_on", "title", "department")


@dataclass(frozen=True)
class CircularRow:
    section: str | None
    circular_no: str | None
    title: str
    issued_on: date | None
    department: str | None
    url: str | None
    rbi_id: int | None


def parse_circular_tables(html: str, page_url: str) -> list[CircularRow]:
    soup = BeautifulSoup(html, "lxml")
    rows: list[CircularRow] = []
    for table in soup.find_all("table", class_="tablebg"):
        section = _section(table)
        columns: tuple[str | None, ...] | None = None
        for tr in table.find_all("tr"):
            headings = tr.find_all("th")
            if headings:
                columns = tuple(_column(th.get_text(" ", strip=True)) for th in headings)
                continue
            cells = tr.find_all("td")
            if not cells:
                continue
            row = _row(cells, columns or _guess(cells), section, page_url)
            if row is not None:
                rows.append(row)
    return rows


def _row(cells: list[Tag], columns: tuple[str | None, ...], section: str | None, page_url: str) -> CircularRow | None:
    values: dict[str, str] = {}
    url = None
    for name, cell in zip(columns, cells, strict=False):
        if name is None:
            continue
        values[name] = " ".join(cell.get_text(" ", strip=True).split())
        link = cell.find("a", href=True)
        if link is not None and url is None:
            url = normalise_url(urljoin(page_url, link["href"]))
    title = values.get("title", "")
    if not title:
        return None
    return CircularRow(
        section=section,
        circular_no=values.get("circular_no") or None,
        title=title,
        issued_on=_date(values.get("issued_on", "")),
        department=values.get("department") or None,
        url=url,
        rbi_id=id_from(url),
    )


def _column(text: str) -> str | None:
    text = " ".join(text.lower().split())
    for name, starts in _COLUMNS.items():
        if text.startswith(starts):
            return name
    return None


def _guess(cells: list[Tag]) -> tuple[str | None, ...]:
    if len(cells) == len(_NO_HEADER) and _date(cells[0].get_text(" ", strip=True)) is not None:
        return _NO_HEADER
    return ()


def _section(table: Tag) -> str | None:
    text = table.find_previous(string=lambda s: s is not None and s.strip())
    return " ".join(text.split()) if text else None


def _date(text: str) -> date | None:
    text = " ".join(text.split())
    for fmt in ("%B %d, %Y", "%b %d, %Y", "%d.%m.%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None
