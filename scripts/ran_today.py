"""Print `true` when a dataset's status.json says a good run finished today (India time), else `false`.

python scripts/ran_today.py mirror/rbi-regs
"""

import json
import sys
from datetime import UTC, datetime, timedelta
from pathlib import Path

IST = timedelta(hours=5, minutes=30)


def ran_today(folder: Path, now: datetime) -> bool:
    path = folder / "status.json"
    if not path.exists():
        return False
    status = json.loads(path.read_text(encoding="utf-8"))
    finished = datetime.fromisoformat(status["finished_at"])
    return bool(status.get("ok")) and (finished + IST).date() == (now + IST).date()


if __name__ == "__main__":
    print("true" if ran_today(Path(sys.argv[1]), datetime.now(UTC)) else "false")
