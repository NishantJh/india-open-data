import pytest

from indiaopendata.rbiregs.sources import SOURCES, master_direction_url, notification_url, previous_versions_url


def test_urls():
    assert notification_url(13297).endswith("NotificationUser.aspx?Id=13297&Mode=0")
    assert master_direction_url(13136).endswith("BS_ViewMasDirections.aspx?id=13136")
    assert previous_versions_url(12896, 361).endswith("NotificationPreVersion.aspx?id=12896&Histid=361")


@pytest.mark.parametrize("bad", [0, -1, True, "5"])
def test_bad_ids_rejected(bad):
    with pytest.raises(ValueError):
        notification_url(bad)


def test_drafts_flagged():
    assert {s.kind for s in SOURCES if s.is_draft} == {"drafts", "draft_directions_by_entity"}
