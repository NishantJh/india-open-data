from datetime import date
from pathlib import Path

from indiaopendata.rbiregs.parse.listing import form_fields, parse_listing

FIXTURES = Path(__file__).parent / "fixtures"
BASE = "https://rbi.org.in/Scripts/"


def read(name):
    return (FIXTURES / name).read_text(encoding="utf-8")


def test_notifications_listing():
    entries = parse_listing(read("notifications_2016.html"), BASE + "NotificationUser.aspx")
    assert entries, "expected rows"
    first = entries[0]
    assert first.listed_on == date(2016, 12, 31)
    assert first.rbi_id == 10808
    assert first.url == BASE + "NotificationUser.aspx?Id=10808&Mode=0"
    assert first.pdf_url.startswith("https://rbidocs.rbi.org.in/") and first.pdf_kb > 0
    assert all(e.group is None for e in entries)


def test_master_direction_listing_keeps_group_and_date():
    entries = parse_listing(read("master_directions_403.html"), BASE + "BS_ViewMasterDirections.aspx")
    assert entries[0].group == "Commercial Banks"
    assert entries[0].listed_on is not None
    assert "Credit Valuation Adjustment" in entries[0].title


def test_form_fields_read_hidden_inputs():
    assert set(form_fields(read("notifications_2016.html"))) >= {"__VIEWSTATE", "__EVENTVALIDATION", "hdnYear"}


def test_page_without_table():
    assert parse_listing("<html></html>", BASE) == []


def test_faq_date_comes_from_bold_text():
    entries = parse_listing(read("faqs.html"), BASE + "FAQDisplay.aspx")
    assert entries[0].title == "RBI as Banker to Government"
    assert entries[0].listed_on == date(2026, 11, 16)
    assert entries[0].group == "Banker to Government"


def test_amendment_links_drop_www():
    entries = parse_listing(read("amendment_directions.html"), BASE + "Fs_AmendmentDirections.aspx")
    assert entries[0].url.startswith(BASE + "NotificationUser.aspx?Id=")


def test_draft_directions_are_grouped_by_entity():
    entries = parse_listing(read("draft_directions.html"), BASE + "BS_ViewREwiseDraftDirections.aspx")
    assert entries[0].group == "Commercial Banks"
    assert entries[0].pdf_url.startswith("https://rbidocs.rbi.org.in/")
