from indiaopendata.rbiregs.tags import doc_type, entity_tags, topic_tags


def test_entity_from_title_and_addressees():
    assert entity_tags("Reserve Bank of India (Commercial Banks – Credit Facilities) Directions, 2025") == {
        "commercial_banks"
    }
    assert "commercial_banks" in entity_tags("Lending to MSMEs", "The Chairman, All Scheduled Commercial Banks")
    assert entity_tags("Payments Banks - KYC") == {"payments_banks"}


def test_topic_from_department_code_and_title():
    assert "capital_adequacy" in topic_tags("Basel III Capital Regulations", "DOR.CAP.REC.15/21.06.201/2025-26")
    assert "kyc_aml" in topic_tags("Implementation of Section 51A of UAPA", "DOR.AML.REC.61/14.06.001/2025-26")
    assert "credit_lending" in topic_tags("Anything", "DOR.CRE.REC.402/07-01-001/2025-26")
    assert topic_tags("Something unrelated") == {"miscellaneous"}


def test_short_words_must_stand_alone():
    assert "liquidity_crr_slr" not in topic_tags("Scrutiny of accounts")
    assert "liquidity_crr_slr" in topic_tags("Maintenance of CRR")


def test_doc_type():
    base = "https://rbi.org.in/Scripts/"
    assert doc_type(base + "BS_ViewMasDirections.aspx?id=1", "X Directions") == "master_direction"
    assert doc_type(base + "NotificationUser.aspx?Id=1", "X Amendment Directions, 2026") == "amendment_direction"
    assert doc_type(base + "FAQDisplay.aspx?Id=68", "Pension") == "faq"
    assert doc_type(base + "NotificationUser.aspx?Id=1", "X", is_draft=True) == "draft"


def test_working_capital_is_lending_not_capital_adequacy():
    topics = topic_tags("Sanction of Additional Working Capital Limits to Micro and Small Enterprises")
    assert "credit_lending" in topics and "capital_adequacy" not in topics


def test_commercial_banks_named_by_sector_or_role():
    for addressees in (
        "All Public Sector Banks / Private Sector Banks / Foreign Banks",
        "All Category – I Authorised Dealer Banks",
        "All Banks having Currency Chests",
        "All member banks participating in RTGS",
    ):
        assert "commercial_banks" in entity_tags("Some circular", addressees), addressees
    assert entity_tags("NBFC lending", "All Non-Banking Financial Companies") == {"nbfcs"}


def test_crawl_scope_is_commercial_banks_for_now():
    from indiaopendata.rbiregs.mirror import row_for_banks
    from indiaopendata.rbiregs.parse.listing import ListEntry
    from indiaopendata.rbiregs.tags import entity_tags, for_commercial_banks

    def row(title, group):
        return ListEntry(title, None, group, "u", None, None, None)

    assert row_for_banks(row("Draft directions on capital", "Commercial Banks"))
    assert not row_for_banks(row("Draft directions on capital", "Non-Banking Financial Companies"))
    assert not row_for_banks(row("Prudential norms for Urban Co-operative Banks", None))
    assert row_for_banks(row("Auction of Government of India Dated Securities", None))  # names no entity
    assert for_commercial_banks(entity_tags("Lending to NBFCs", "All Commercial Banks"))


def test_title_naming_another_bank_kind_is_out_of_scope():
    from indiaopendata.rbiregs.tags import entity_tags, for_commercial_banks

    title = "Reserve Bank of India (Small Finance Banks - Know Your Customer) Directions, 2025"
    assert not for_commercial_banks(entity_tags(title, "All Small Finance Banks"), title)
    title = "Local Area Banks – Know Your Customer"
    assert not for_commercial_banks(entity_tags(title, "All Commercial Banks and Local Area Banks"), title)
    title = "Reserve Bank of India (Commercial Banks - Know Your Customer) Directions, 2025"
    assert for_commercial_banks(entity_tags(title, "All Commercial Banks"), title)
    title = "Lending to Payments Banks by Commercial Banks"
    assert for_commercial_banks(entity_tags(title), title)
