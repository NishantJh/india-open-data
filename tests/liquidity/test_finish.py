import json

from indiaopendata.liquidity.finish import finish, is_list_key
from indiaopendata.liquidity.sources import PRESS_RELEASES_URL


def test_list_pages_are_the_press_release_lists():
    assert is_list_key(PRESS_RELEASES_URL)
    assert is_list_key("press-releases:2026-12")
    assert not is_list_key("https://www.rbi.org.in/Scripts/BS_PressReleaseDisplay.aspx?prid=1")


def test_status_counts_parsed_records(tmp_path):
    (tmp_path / "parsed").mkdir()
    (tmp_path / "parsed" / "mmo.jsonl").write_text('{"a": 1}\n{"a": 2}\n')
    status = finish(tmp_path, crawl_ok=True)
    assert status["ok"] is True and status["records"] == {"mmo": 2}
    assert json.loads((tmp_path / "status.json").read_text())["records"] == {"mmo": 2}


def test_no_records_is_never_ok(tmp_path):
    assert finish(tmp_path, crawl_ok=True)["ok"] is False
