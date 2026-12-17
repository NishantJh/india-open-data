"""RBI Bulletin table "Maturity Breakdown (by Residual Maturity) of Outstanding Forwards of RBI".

Monthly, about eight weeks after the month it covers. US$ million; a net short position (-) means
RBI will deliver dollars and take in rupees when the forwards mature, unless they are rolled over.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import date, timedelta

from indiaopendata.liquidity.parse.common import dates_in, first_date, last_amount, soup, table_rows

BUCKETS = (  # label pattern, months from, months to
    (r"up\s*to\s*1\s*month", 0, 1),
    (r"1\s*month\s*and\s*up\s*to\s*3\s*months", 1, 3),
    (r"3\s*months\s*and\s*up\s*to\s*1\s*year", 3, 12),
    (r"more\s*than\s*1\s*year", 12, None),
)


class NotForwardBook(ValueError):
    pass


@dataclass(frozen=True)
class ForwardBook:
    as_on: date
    released_on: date | None
    up_to_1m: float | None  # net, US$ million
    m1_to_3m: float | None
    m3_to_1y: float | None
    over_1y: float | None


_BULLETIN_DATE = re.compile(r"\bDate\s*:\s*([A-Za-z]{3,9}\.?\s+\d{1,2},\s*\d{4})")
_AS_ON = re.compile(r"\bas\s+on\s+(.{6,30}?\d{4})", re.IGNORECASE)
PUBLICATION_LAG_DAYS = 56  # used when the page does not show the Bulletin's date


def parse_forward_book(html: str, released_on: date | None = None) -> ForwardBook:
    page = soup(html)
    text = " ".join(page.get_text(" ", strip=True).split())
    if released_on is None:
        found = _BULLETIN_DATE.search(text)
        released_on = first_date(found.group(1)) if found else None
    if not re.search(r"maturity breakdown.*outstanding forwards", text, re.IGNORECASE):
        raise NotForwardBook("not the forward book maturity table")
    # The table's own "As on" dates, not the Bulletin's issue date, which can sit next to the title.
    dates = [d for m in _AS_ON.finditer(text) for d in dates_in(m.group(1))[:1]]
    if not dates:
        raise NotForwardBook("no 'as on' date")
    dates = [max(dates)]
    values: dict[int, float | None] = {}
    for cells in table_rows(page):
        label = " ".join(cells[:1]).lower().replace("upto", "up to")
        for i in (3, 2, 1, 0):  # longer labels first: "1 month and up to 3 months" holds "up to 3 month"
            if re.search(BUCKETS[i][0], label):
                if i not in values:
                    values[i] = last_amount(cells[1:])
                break
    if released_on is None or released_on <= dates[0]:
        released_on = dates[0] + timedelta(days=PUBLICATION_LAG_DAYS)
    return ForwardBook(dates[0], released_on, values.get(0), values.get(1), values.get(2), values.get(3))
