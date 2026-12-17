"""Where RBI publishes each kind of document, and how its pages are addressed."""

from __future__ import annotations

from dataclasses import dataclass
from enum import StrEnum

BASE = "https://rbi.org.in/Scripts"
ALLOWED_HOSTS = frozenset({"rbi.org.in", "www.rbi.org.in", "rbidocs.rbi.org.in"})


class SourceKind(StrEnum):
    NOTIFICATIONS = "notifications"
    MASTER_DIRECTIONS = "master_directions"
    AMENDMENT_DIRECTIONS = "amendment_directions"
    MASTER_CIRCULARS = "master_circulars"
    STANDALONE_CIRCULARS = "standalone_circulars"
    WITHDRAWN_CIRCULARS = "withdrawn_circulars"
    DRAFTS = "drafts"
    DRAFT_DIRECTIONS_BY_ENTITY = "draft_directions_by_entity"
    FAQS = "faqs"


@dataclass(frozen=True)
class Source:
    kind: SourceKind
    list_url: str
    is_draft: bool = False


SOURCES: tuple[Source, ...] = (
    Source(SourceKind.NOTIFICATIONS, f"{BASE}/NotificationUser.aspx"),
    Source(SourceKind.MASTER_DIRECTIONS, f"{BASE}/BS_ViewMasterDirections.aspx"),
    Source(SourceKind.AMENDMENT_DIRECTIONS, f"{BASE}/Fs_AmendmentDirections.aspx"),
    Source(SourceKind.MASTER_CIRCULARS, f"{BASE}/BS_ViewMasterCirculardetails.aspx"),
    Source(SourceKind.STANDALONE_CIRCULARS, f"{BASE}/BS_ViewListofstandalonecirculars.aspx"),
    Source(SourceKind.WITHDRAWN_CIRCULARS, f"{BASE}/NotificationUserWithdrawnCircular.aspx"),
    Source(SourceKind.DRAFTS, f"{BASE}/DraftNotificationsGuildelines.aspx", is_draft=True),
    Source(SourceKind.DRAFT_DIRECTIONS_BY_ENTITY, f"{BASE}/BS_ViewREwiseDraftDirections.aspx", is_draft=True),
    Source(SourceKind.FAQS, f"{BASE}/FAQDisplay.aspx"),
)

# Lists that are plain circular tables (circular number, title, date) rather than grouped lists.
TABLE_SOURCES = frozenset({SourceKind.STANDALONE_CIRCULARS, SourceKind.WITHDRAWN_CIRCULARS})


def source(kind: SourceKind) -> Source:
    return next(s for s in SOURCES if s.kind == kind)


# Master Direction lists by issuer, from the `did` links on the Master Directions page.
MASTER_DIRECTION_GROUPS: dict[int, str] = {
    403: "Commercial Banks (Department of Regulation)",
    419: "Commercial Banks (Department of Supervision)",
    334: "Banker and Debt Manager to Government",
    386: "Banker to Governments and Banks",
    338: "Consumer Education and Protection",
    343: "Financial Inclusion and Development",
    336: "Financial Market",
    432: "Foreign Exchange - Capital Account Transactions",
    433: "Foreign Exchange - Current Account Transactions",
    434: "Foreign Exchange - Others",
    339: "Issuer of Currency",
    344: "Payment and Settlement System",
}


def master_direction_group_url(group_id: int) -> str:
    """List of Master Directions for one issuer group, such as commercial banks."""
    _check_id(group_id)
    return f"{BASE}/BS_ViewMasterDirections.aspx?did={group_id}"


def notification_url(notification_id: int) -> str:
    """Detail page of one notification or amendment direction."""
    _check_id(notification_id)
    return f"{BASE}/NotificationUser.aspx?Id={notification_id}&Mode=0"


def master_direction_url(direction_id: int) -> str:
    """Current text of one Master Direction."""
    _check_id(direction_id)
    return f"{BASE}/BS_ViewMasDirections.aspx?id={direction_id}"


def previous_versions_url(direction_id: int, history_id: int | None = None) -> str:
    """List of earlier versions of a Master Direction, or one earlier version."""
    _check_id(direction_id)
    url = f"{BASE}/NotificationPreVersion.aspx?id={direction_id}"
    if history_id is not None:
        _check_id(history_id)
        url += f"&Histid={history_id}"
    return url


def _check_id(value: int) -> None:
    if not isinstance(value, int) or isinstance(value, bool) or value <= 0:
        raise ValueError(f"RBI page ids are positive integers, got {value!r}")
