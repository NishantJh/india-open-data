from datetime import date
from pathlib import Path

from indiaopendata.rbiregs.parse.tables import parse_circular_tables

FIXTURES = Path(__file__).parent / "fixtures"
BASE = "https://rbi.org.in/Scripts/"


def read(name):
    return (FIXTURES / name).read_text(encoding="utf-8")


def test_withdrawn_circulars_keep_their_section():
    rows = parse_circular_tables(read("withdrawn_circulars.html"), BASE + "NotificationUserWithdrawnCircular.aspx")
    sections = [r.section for r in rows]
    assert "Circulars Withdrawn by the Department of Regulation" in sections
    assert "Circulars Withdrawn by the Department of Supervision" in sections
    dor = next(r for r in rows if r.section.endswith("Department of Regulation"))
    assert dor.circular_no == "DOR.CRE.REC.402/07-01-001/2025-26"
    assert dor.issued_on == date(2026, 2, 13)


def test_table_without_header_reads_date_subject_department():
    rows = parse_circular_tables(read("withdrawn_circulars.html"), BASE + "NotificationUserWithdrawnCircular.aspx")
    rra = [r for r in rows if "RRA 2.0" in r.section]
    assert len(rra) == 3
    assert rra[0].issued_on == date(2019, 12, 24)
    assert rra[0].department == "Department of Payment and Settlement Systems"
    assert rra[0].circular_no is None


def test_standalone_links_use_one_spelling():
    rows = parse_circular_tables(read("standalone_circulars.html"), BASE + "BS_ViewListofstandalonecirculars.aspx")
    assert len(rows) == 3
    assert rows[0].url == BASE + "NotificationUser.aspx?Id=13325&Mode=0"
    assert rows[0].rbi_id == 13325


def test_rows_without_title_are_skipped():
    html = (
        '<table class="tablebg"><tr><th>Date</th><th>Subject</th></tr><tr><td>March 1, 2020</td><td></td></tr></table>'
    )
    assert parse_circular_tables(html, BASE) == []
