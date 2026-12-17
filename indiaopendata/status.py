"""A small `status.json` beside each dataset, so readers can tell whether today's run worked."""

from __future__ import annotations

import json
from datetime import UTC, datetime
from pathlib import Path
from typing import Any


def write_status(folder: Path, ok: bool, **details: Any) -> dict[str, Any]:
    status = {"finished_at": datetime.now(UTC).isoformat(timespec="seconds"), "ok": ok, **details}
    folder.mkdir(parents=True, exist_ok=True)
    (folder / "status.json").write_text(json.dumps(status, indent=1, sort_keys=True) + "\n", encoding="utf-8")
    return status
