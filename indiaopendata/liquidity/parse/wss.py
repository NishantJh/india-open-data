"""Weekly Statistical Supplement tables used for government cash and currency.

Two tables, each published every week as its own page:

- "Reserve Bank of India - Liabilities and Assets": columns are a year-ago Friday, last week's
  Friday, this week's Friday, then the week and year variations. We read this week's column:
  rupee securities held by RBI (including T-bills), loans to the Central Government (Ways and Means
  Advances), Central Government deposits, notes in circulation and bank deposits.
- "Reserve Money: Components and Sources": the first two figure columns are the end of the last
  fiscal year and the latest date. We read the latest column: Net RBI credit to the Centre, currency
  in circulation and bankers' deposits with RBI.

The Centre's surplus cash is not in its deposit line (that shows a token ₹100 crore); it is invested
through RBI. So, as analysts do, the change in government cash is estimated from the change in Net
RBI credit to the Centre, adjusted for RBI's own holdings of government paper (see drivers.py).
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import date

from indiaopendata.liquidity.parse.common import amount, soup, table_rows

_YEAR = re.compile(r"\b((?:19|20)\d{2})\b(?![-–/]\d)")
_HEADER_DATE = re.compile(
    r"(?:(\d{4})\s+)?(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s+(\d{1,2})\b", re.IGNORECASE
)
_ITEM = re.compile(r"^\d{1,2}(\.\d{1,2})*\.?$")
_MONTHS = {m: i for i, m in enumerate("jan feb mar apr may jun jul aug sep oct nov dec".split(), start=1)}


class NotWssTable(ValueError):
    pass


@dataclass(frozen=True)
class RbiBalanceSheet:
    as_on: date
    notes_in_circulation: float | None
    central_govt_deposits: float | None
    bank_deposits: float | None  # scheduled commercial banks
    rupee_securities: float | None  # including Treasury Bills
    loans_to_centre: float | None  # Ways and Means Advances and overdraft


@dataclass(frozen=True)
class ReserveMoney:
    as_on: date
    net_rbi_credit_to_centre: float | None
    currency_in_circulation: float | None
    bankers_deposits: float | None


def header_dates(text: str) -> list[date]:
    """Column dates in a WSS header such as "2025 2026 Sep. 05 Aug. 28 Sep. 04".

    Years are written once per group, not per column, so the last column takes the latest year
    in the header and each column to its left steps back a year whenever its month and day come
    after the column to its right (the year-ago column, or a column before a new year).
    """
    years = [int(m.group(1)) for m in _YEAR.finditer(text)]
    pairs = [(_MONTHS[m.group(2)[:3].lower()], int(m.group(3))) for m in _HEADER_DATE.finditer(text)]
    if not years or not pairs:
        return []
    year = max(years)
    out: list[date] = []
    later: tuple[int, int] | None = None
    for month, day in reversed(pairs):
        if later is not None and (month, day) > later:
            year -= 1
        try:
            out.append(date(year, month, day))
        except ValueError:
            return []
        later = (month, day)
    return list(reversed(out))


def _header(text: str, title: str, first_row: str) -> str:
    """Text between the table's title and its first data row: where the column dates are."""
    lower = text.lower()
    start = lower.rfind(title)
    end = re.search(first_row, lower[start:])
    return text[start : start + end.start()] if end else text[start:]


def _numbers(cells: list[str]) -> list[float | None]:
    """Figure cells after the label, "-" kept as None so columns stay in place."""
    values: list[float | None] = []
    for text in cells:
        stripped = text.strip()
        if stripped in {"-", "–", "—"}:
            values.append(None)
            continue
        value = amount(stripped)
        if value is not None:
            values.append(value)
    return values


def _label(cells: list[str]) -> str:
    words = [c for c in cells if amount(c) is None and c.strip() not in {"-", "–", "—"}]
    return " ".join(words).lower()


def _rows(html: str) -> tuple[str, list[tuple[str, list[float | None]]]]:
    page = soup(html)
    text = " ".join(page.get_text(" ", strip=True).split())
    rows = []
    for cells in table_rows(page):
        if cells and _ITEM.match(cells[0].strip()):
            cells = cells[1:]  # item number such as "2.1" in its own cell
        rows.append((_label(cells), _numbers(cells)))
    return text, rows


def _pick(rows: list[tuple[str, list[float | None]]], pattern: str, column: int, after: str | None = None):
    """Value in `column` of the first row whose label matches `pattern` (after a row matching `after`)."""
    started = after is None
    for label, values in rows:
        if not started:
            started = re.search(after, label) is not None
            continue
        if re.search(pattern, label) and len(values) > column:
            return values[column]
    return None


def parse_rbi_balance_sheet(html: str) -> RbiBalanceSheet:
    text, rows = _rows(html)
    if "liabilities and assets" not in text.lower():
        raise NotWssTable("not the RBI Liabilities and Assets table")
    dates = header_dates(_header(text, "liabilities and assets", "notes issued|notes in circulation"))[:3]
    if len(dates) < 3:
        raise NotWssTable("column dates not found")
    as_on = dates[2]
    col = 2  # year ago, last week, this week
    # Liabilities come first, then assets; "central government" appears in both.
    return RbiBalanceSheet(
        as_on=as_on,
        notes_in_circulation=_pick(rows, r"notes in circulation", col),
        central_govt_deposits=_pick(rows, r"central government", col, after=r"^\s*2 deposits|deposits$"),
        bank_deposits=_pick(rows, r"scheduled commercial banks", col, after=r"deposits"),
        rupee_securities=_pick(rows, r"rupee securities", col),
        loans_to_centre=_pick(rows, r"central government", col, after=r"loans and advances"),
    )


def parse_reserve_money(html: str) -> ReserveMoney:
    text, rows = _rows(html)
    if "reserve money" not in text.lower() or "components and sources" not in text.lower():
        raise NotWssTable("not the Reserve Money: Components and Sources table")
    dates = header_dates(_header(text, "components and sources", "currency in circulation"))[:2]
    if len(dates) < 2:
        raise NotWssTable("column dates not found")
    as_on = dates[1]
    col = 1  # last fiscal year end, latest date
    return ReserveMoney(
        as_on=as_on,
        net_rbi_credit_to_centre=_pick(rows, r"net rbi credit to (the )?cent(re|er)", col),
        currency_in_circulation=_pick(rows, r"currency in circulation", col),
        bankers_deposits=_pick(rows, r"bankers'? deposits", col),
    )
