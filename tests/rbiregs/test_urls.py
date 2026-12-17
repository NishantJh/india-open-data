import pytest

from indiaopendata.rbiregs.parse.urls import normalise_url


@pytest.mark.parametrize(
    ("url", "expected"),
    [
        (
            "https://www.rbi.org.in/scripts/NotificationUser.aspx?Id=1&Mode=0",
            "https://rbi.org.in/Scripts/NotificationUser.aspx?Id=1&Mode=0",
        ),
        ("http://rbidocs.rbi.org.in/rdocs/a.PDF", "https://rbidocs.rbi.org.in/rdocs/a.PDF"),
        ("https://rbi.org.in/Scripts/x.aspx#top", "https://rbi.org.in/Scripts/x.aspx"),
        ("https://example.com/scripts/a", "https://example.com/scripts/a"),
    ],
)
def test_normalise_url(url, expected):
    assert normalise_url(url) == expected
