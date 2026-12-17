from datetime import date

from indiaopendata.rbiregs.refs import (
    AmendmentAction,
    parse_amendment_instructions,
    parse_circular_number,
    parse_department_ref,
    parse_effective_from,
    parse_updated_as_on,
)


def test_circular_number_plain_and_with_department():
    assert parse_circular_number("RBI/2025-26/211").serial == 211
    ref = parse_circular_number("RBI/FMRD/2026-27/480")
    assert (ref.department, ref.financial_year, ref.serial) == ("FMRD", "2026-27", 480)
    assert parse_circular_number("no reference here") is None


def test_department_ref():
    ref = parse_department_ref("DOR.CRE.REC.402/07-01-001/2025-26")
    assert (ref.department, ref.divisions, ref.serial, ref.financial_year) == ("DOR", ("CRE", "REC"), 402, "2025-26")
    fmrd = parse_department_ref("FMRD.DIRD.No.05/14.01.001/2026-27")
    assert (fmrd.department, fmrd.serial, fmrd.file_code) == ("FMRD", 5, "14.01.001")


def test_title_dates():
    title = (
        "Reserve Bank of India (Commercial Banks – Credit Facilities) Directions, 2025 (Updated as on October 1, 2026)"
    )
    assert parse_updated_as_on(title) == date(2026, 10, 1)
    assert parse_updated_as_on("(Updated as on October 01, 2026)") == date(2026, 10, 1)
    assert parse_effective_from("Directions, 2026 (Effective from April 1, 2027)") == date(2027, 4, 1)
    assert parse_updated_as_on("No date") is None


def test_amendment_instructions():
    text = "(i) Paragraph 137 shall be deleted. (ii) Sub-paragraph 5(11) shall be substituted with the following:"
    found = parse_amendment_instructions(text)
    assert [(i.target_kind, i.target, i.action) for i in found] == [
        ("paragraph", "137", AmendmentAction.DELETED),
        ("sub-paragraph", "5(11)", AmendmentAction.SUBSTITUTED),
    ]
