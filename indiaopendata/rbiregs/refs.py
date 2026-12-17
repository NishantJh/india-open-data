"""Parse the reference numbers, titles and amendment instructions RBI uses."""

from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import date, datetime
from enum import StrEnum

_CIRCULAR_NO = re.compile(r"\bRBI/(?:(?P<dept>[A-Z]+)/)?(?P<fy>\d{4}-\d{2})/(?P<serial>\d+)\b")
_DEPT_REF = re.compile(
    r"\b(?P<codes>[A-Z]+(?:\([A-Z]+\))?(?:\.[A-Z]+(?:\([A-Z]+\))?)*)\.(?:No\.)?\s?(?P<serial>\d+)/(?P<file>[\d.-]+)/(?P<fy>\d{4}-\d{2})\b"
)
_UPDATED_AS_ON = re.compile(r"\(Updated as on (?P<date>[A-Z][a-z]+ \d{1,2}, \d{4})\)", re.IGNORECASE)
_EFFECTIVE_FROM = re.compile(r"\(Effective from (?P<date>[A-Z][a-z]+ \d{1,2}, \d{4})\)", re.IGNORECASE)
_AMENDMENT = re.compile(
    r"(?P<kind>Paragraph|Sub-paragraph|Clause|Annex)\s+(?P<target>[\w().-]+)\s+shall\s+be\s+"
    r"(?P<action>deleted|substituted|inserted|renumbered)",
    re.IGNORECASE,
)


@dataclass(frozen=True)
class CircularNumber:
    financial_year: str
    serial: int
    department: str | None


@dataclass(frozen=True)
class DepartmentRef:
    department: str
    divisions: tuple[str, ...]
    serial: int
    file_code: str
    financial_year: str


class AmendmentAction(StrEnum):
    DELETED = "deleted"
    SUBSTITUTED = "substituted"
    INSERTED = "inserted"
    RENUMBERED = "renumbered"


@dataclass(frozen=True)
class AmendmentInstruction:
    target_kind: str
    target: str
    action: AmendmentAction


def parse_circular_number(text: str) -> CircularNumber | None:
    """`RBI/2025-26/211` or `RBI/FMRD/2026-27/480`."""
    match = _CIRCULAR_NO.search(text)
    if match is None:
        return None
    return CircularNumber(match["fy"], int(match["serial"]), match["dept"])


def parse_department_ref(text: str) -> DepartmentRef | None:
    """`DOR.CRE.REC.402/07-01-001/2025-26` or `FMRD.DIRD.No.05/14.01.001/2026-27`."""
    match = _DEPT_REF.search(text)
    if match is None:
        return None
    codes = match["codes"].split(".")
    return DepartmentRef(codes[0], tuple(codes[1:]), int(match["serial"]), match["file"], match["fy"])


def parse_updated_as_on(title: str) -> date | None:
    """Date in a Master Direction title such as `... (Updated as on October 1, 2026)`."""
    return _title_date(_UPDATED_AS_ON, title)


def parse_effective_from(title: str) -> date | None:
    """Date in a title such as `... (Effective from April 1, 2027)`."""
    return _title_date(_EFFECTIVE_FROM, title)


def parse_amendment_instructions(text: str) -> list[AmendmentInstruction]:
    """Instructions such as `Paragraph 137 shall be deleted` in an amendment direction."""
    return [
        AmendmentInstruction(m["kind"].lower(), m["target"].rstrip("."), AmendmentAction(m["action"].lower()))
        for m in _AMENDMENT.finditer(text)
    ]


def _title_date(pattern: re.Pattern[str], title: str) -> date | None:
    match = pattern.search(title)
    if match is None:
        return None
    return datetime.strptime(match["date"], "%B %d, %Y").date()
