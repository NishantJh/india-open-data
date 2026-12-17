"""RBI's "List of Government of India Securities outstanding as on <date>" (Data Releases page).

Monthly. Every dated security still outstanding, with its maturity date and amount in ₹ crore,
special securities excluded. Redemptions are known flows: on maturity the Government pays the
holders out of its cash at RBI.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import date

from indiaopendata.liquidity.parse.common import dates_in, last_amount, soup, table_rows


class NotOutstandingList(ValueError):
    pass


@dataclass(frozen=True)
class OutstandingSecurity:
    security: str  # RBI's own name, such as "7.38% GS 2027"
    matures_on: date
    amount: float  # ₹ crore outstanding


@dataclass(frozen=True)
class OutstandingList:
    as_on: date
    securities: list[OutstandingSecurity]
    total: float | None  # the page's own total, to check the rows against


_TITLE = re.compile(r"securities\s+outstanding\s+as\s+on\s+(.{6,30}?\d{4})", re.IGNORECASE)
_TOTAL = re.compile(r"^\s*(grand\s+)?total\b", re.IGNORECASE)
_SECURITY = re.compile(r"\b(GS|SGrB|FRB|GOI)\b")


def _name(cells: list[str]) -> str | None:
    for cell in cells:
        if _SECURITY.search(cell):
            return " ".join(cell.split())
    return None


def parse_outstanding(html: str) -> OutstandingList:
    page = soup(html)
    text = " ".join(page.get_text(" ", strip=True).split())
    title = _TITLE.search(text)
    if not title or not dates_in(title.group(1)):
        raise NotOutstandingList("not the list of Government securities outstanding")
    as_on = dates_in(title.group(1))[0]
    securities: list[OutstandingSecurity] = []
    total: float | None = None
    for cells in table_rows(page):
        joined = " ".join(cells)
        value = last_amount(cells)
        if value is None:
            continue
        if any(_TOTAL.match(cell) for cell in cells):
            total = value
            continue
        name, dates = _name(cells), dates_in(joined)
        if name is None or not dates:
            continue
        matures_on = max(dates)  # issue date comes before maturity in the row
        if matures_on <= as_on or value <= 0:
            continue
        securities.append(OutstandingSecurity(name, matures_on, value))
    if not securities:
        raise NotOutstandingList("no securities in the table")
    return OutstandingList(as_on, securities, total)
