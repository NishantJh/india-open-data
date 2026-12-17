"""Read one RBI document page.

Notifications, amendment directions, Master Directions, Master Circulars, draft directions and
earlier versions keep their text in `.tablecontent2`. FAQs and press releases (where RBI posts
most drafts for comment) keep it in a `table.td` inside the page's `table.tablebg`, with the
date in a "Date : Apr 30, 2026" header.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, datetime
from urllib.parse import parse_qs, urljoin, urlsplit

from bs4 import BeautifulSoup, Tag

from indiaopendata.rbiregs.parse.urls import normalise_url
from indiaopendata.rbiregs.refs import parse_circular_number, parse_department_ref

_LONG_DATE = re.compile(r"\b([A-Z][a-z]+ \d{1,2}, \d{4})\b")
_PARA_NO = re.compile(r"^(\d+[A-Z]?)\.\s+")
_HEADER_DATE = re.compile(r"^Date\s*:\s*([A-Z][a-z]{2} \d{1,2}, \d{4})$")
_SIZE_ONLY = re.compile(r"^\(?\s*[\d.]+\s*kb\s*\)?$", re.IGNORECASE)
_VERSION = re.compile(r"Updated as on ([A-Z][a-z]{2} \d{1,2}, \d{4})")
_FOOTNOTE_LINE = re.compile(r"^\d+\s+(Substituted|Deleted|Inserted|Amended|Added|Renumbered)\b", re.IGNORECASE)


@dataclass(frozen=True)
class Paragraph:
    number: str | None
    chapter: str | None
    section: str | None
    text: str
    footnotes: tuple[str, ...] = ()


@dataclass
class Document:
    title: str
    circular_no: str | None
    department_ref: str | None
    department: str | None
    issued_on: date | None
    text: str
    paragraphs: list[Paragraph] = field(default_factory=list)
    links: list[tuple[str, str]] = field(default_factory=list)
    previous_versions_url: str | None = None


@dataclass(frozen=True)
class PreviousVersion:
    updated_on: date
    url: str
    history_id: int | None


def parse_document(html: str, page_url: str) -> Document | None:
    soup = BeautifulSoup(html, "lxml")
    content = soup.find(class_="tablecontent2") or soup.select_one("table.tablebg table.td")
    if content is None:
        return None
    headers = [" ".join(h.get_text(" ", strip=True).split()) for h in soup.find_all(class_="tableheader")]
    title = next((h for h in headers if h and not h.startswith("(") and not _is_meta(h)), "")
    header_date = next((m.group(1) for h in headers if (m := _HEADER_DATE.match(h))), None)
    text = content.get_text("\n", strip=True)
    head = text[:600]
    circular = parse_circular_number(head)
    dept = parse_department_ref(head)
    links = [
        (" ".join(a.get_text(" ", strip=True).split()), normalise_url(urljoin(page_url, a["href"])))
        for a in content.find_all("a", href=True)
        if not a["href"].startswith("#")
    ]
    previous = next((url for label, url in links if "PreVersion" in url), None)
    return Document(
        title=" ".join(title.split()),
        circular_no=_circular_text(head),
        department_ref=_dept_text(head),
        department=(dept.department if dept else circular.department if circular else None),
        issued_on=_first_date(head) or (datetime.strptime(header_date, "%b %d, %Y").date() if header_date else None),
        text=text,
        paragraphs=_paragraphs(content),
        links=[(label, url) for label, url in links if "PreVersion" not in url],
        previous_versions_url=previous,
    )


def _paragraphs(content: Tag) -> list[Paragraph]:
    paragraphs: list[Paragraph] = []
    chapter: str | None = None
    section: str | None = None
    number: str | None = None
    for block in content.find_all("p"):
        text = " ".join(block.get_text(" ", strip=True).split())
        if not text:
            continue
        heading = block.find(class_="head") if "head" not in (block.get("class") or []) else block
        # A bold run-in label ("1. Query:", "Response:") starts a paragraph; only a block that is
        # (nearly) all heading is a heading. Otherwise the FAQ answers and run-in text would be lost.
        run_in = ""
        if heading is not None:
            head_text = " ".join(heading.get_text(" ", strip=True).split())
            if len(head_text) < 0.8 * len(text):
                heading, run_in = None, head_text
        if heading is not None:
            if text.lower().startswith("chapter"):
                chapter, section = text, None
            else:
                section = text
                match = _PARA_NO.match(text)
                if match:
                    number = match.group(1)
            continue
        if _FOOTNOTE_LINE.match(text) or text == "Previous Versions":
            continue
        notes = tuple(sup["title"] for sup in block.find_all("sup", title=True))
        for sup in block.find_all("sup"):
            sup.decompose()
        clean = " ".join(block.get_text(" ", strip=True).split())
        match = _PARA_NO.match(clean)
        if match is None and run_in and clean.startswith(run_in):  # "Method of Issue 2. The Stock ..."
            match = _PARA_NO.match(clean[len(run_in) :].lstrip())
        if match:
            number = match.group(1)
        paragraphs.append(Paragraph(number, chapter, section, clean, notes))
    return paragraphs


def parse_previous_versions(html: str, page_url: str) -> list[PreviousVersion]:
    """The "Updated as on" list that RBI keeps for a Master Direction, oldest first."""
    soup = BeautifulSoup(html, "lxml")
    versions: list[PreviousVersion] = []
    for link in soup.select("table.tablebg a[href]"):
        match = _VERSION.search(link.get_text(" ", strip=True))
        if match is None:
            continue
        url = normalise_url(urljoin(page_url, link["href"]))
        query = {k.lower(): v for k, v in parse_qs(urlsplit(url).query).items()}
        hist = query.get("histid", [""])[0]
        versions.append(
            PreviousVersion(
                updated_on=datetime.strptime(match.group(1), "%b %d, %Y").date(),
                url=url,
                history_id=int(hist) if hist.isdigit() else None,
            )
        )
    return sorted(versions, key=lambda v: v.updated_on)


def _is_meta(header: str) -> bool:
    return bool(_HEADER_DATE.match(header) or _SIZE_ONLY.match(header))


def _circular_text(head: str) -> str | None:
    match = re.search(r"RBI/(?:[A-Z]+/)?\d{4}-\d{2}/\d+", head)
    return match.group(0) if match else None


def _dept_text(head: str) -> str | None:
    match = re.search(r"\b[A-Z]+(?:\([A-Z]+\))?(?:\.[A-Z]+(?:\([A-Z]+\))?)*\.(?:No\.)?\s?\d+/[\d.-]+/\d{4}-\d{2}", head)
    return match.group(0) if match else None


def _first_date(head: str) -> date | None:
    for candidate in _LONG_DATE.findall(head):
        try:
            return datetime.strptime(candidate, "%B %d, %Y").date()
        except ValueError:
            continue
    return None
