from datetime import date
from pathlib import Path

from indiaopendata.rbiregs.parse.detail import parse_document, parse_previous_versions

FIXTURES = Path(__file__).parent / "fixtures"
BASE = "https://rbi.org.in/Scripts/"


def read(name):
    return (FIXTURES / name).read_text(encoding="utf-8")


def test_amendment_header_and_links():
    doc = parse_document(read("amendment_13297.html"), BASE + "NotificationUser.aspx?Id=13297&Mode=0")
    assert doc.title == "Reserve Bank of India (Commercial Banks – Credit Facilities) Amendment Directions, 2026"
    assert doc.circular_no == "RBI/2025-26/211"
    assert doc.department_ref == "DOR.CRE.REC.402/07-01-001/2025-26"
    assert doc.department == "DOR"
    assert doc.issued_on == date(2026, 2, 13)
    assert (
        "Reserve Bank of India (Commercial Banks – Credit Facilities) Directions, 2025",
        BASE + "BS_ViewMasDirections.aspx?id=13156",
    ) in doc.links


def test_master_direction_paragraphs_and_footnotes():
    doc = parse_document(read("master_direction_13136.html"), BASE + "BS_ViewMasDirections.aspx?id=13136")
    assert doc.department_ref == "DOR.SOG(SPE).REC.No.93/13-04-001/2025-26"
    assert doc.previous_versions_url == BASE + "NotificationPreVersion.aspx?id=13136"
    numbered = [p for p in doc.paragraphs if p.number]
    assert numbered and numbered[0].chapter and numbered[0].chapter.startswith("Chapter I")
    amended = [p for p in doc.paragraphs if p.footnotes]
    assert amended and amended[0].footnotes[0].startswith(("Substituted", "Deleted", "Inserted"))
    assert all("Substituted w.e.f." not in p.text for p in doc.paragraphs)


def test_page_without_content():
    assert parse_document("<html></html>", BASE) is None


def test_faq_pairs_each_answer_with_its_question():
    doc = parse_document(read("faq_68.html"), BASE + "FAQDisplay.aspx?Id=68")
    assert doc.title == "Payment of Pension to Government Pensioners"
    assert doc.issued_on == date(2026, 4, 30)
    answer = next(p for p in doc.paragraphs if p.number == "1")
    assert answer.section.startswith("1. Whether a Joint Account")
    assert answer.text.startswith("Yes")


def test_press_release_reads_title_and_header_date():
    doc = parse_document(read("press_release_64132.html"), BASE + "BS_PressReleaseDisplay.aspx?prid=64132")
    assert doc.title.startswith("RBI invites public comments on the draft Framework")
    assert doc.issued_on == date(2026, 12, 4)
    assert doc.paragraphs


def test_previous_versions_oldest_first():
    versions = parse_previous_versions(
        read("previous_versions_13136.html"), BASE + "NotificationPreVersion.aspx?id=13136"
    )
    assert [v.updated_on for v in versions] == [date(2025, 11, 28), date(2026, 10, 1)]
    assert versions[0].history_id == 336
    assert versions[0].url == BASE + "NotificationPreVersion.aspx?id=13136&Histid=336"


RUN_IN = """<html><body><table class="tablebg"><tr><td class="tableheader">Gold Monetization Scheme</td></tr>
<tr><td><table class="td"><tr><td>
<p><span class="head">(Updated as on March 25, 2025)</span></p>
<p><span class="head">1. Query:</span> Are banks required to obtain RBI approval?</p>
<p><span class="head">Response:</span> No. However, banks should submit implementation details.</p>
<p><span class="head">Method of Issue</span> 2. The Stock will be sold through Reserve Bank of India.</p>
</td></tr></table></td></tr></table></body></html>"""


def test_bold_run_in_labels_start_paragraphs_not_headings():
    doc = parse_document(RUN_IN, BASE + "FAQDisplay.aspx?Id=110")
    assert [(p.number, p.text[:16]) for p in doc.paragraphs] == [
        ("1", "1. Query: Are ba"),
        ("1", "Response: No. Ho"),
        ("2", "Method of Issue "),
    ]
    assert doc.paragraphs[0].section == "(Updated as on March 25, 2025)"
