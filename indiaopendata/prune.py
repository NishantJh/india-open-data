"""Drop old copies of list pages from a fetcher cache.

List pages carry ASP.NET form state that changes on every visit, so each daily read would add a new
copy that nobody needs. Documents are never pruned: every version RBI served is kept.
"""

from __future__ import annotations

import json
from collections.abc import Callable
from pathlib import Path


def keep_latest(cache_dir: Path, wanted: Callable[[str], bool]) -> int:
    """Keep only the newest copy of every cached page whose key `wanted` accepts. Returns copies removed."""
    removed = 0
    for index_path in sorted(cache_dir.glob("*/index.json")):
        entries = json.loads(index_path.read_text(encoding="utf-8"))
        if len(entries) <= 1 or not wanted(entries[-1].get("url", "")):
            continue
        for entry in entries[:-1]:
            (index_path.parent / entry["file"]).unlink(missing_ok=True)
            removed += 1
        index_path.write_text(json.dumps(entries[-1:], indent=1), encoding="utf-8")
    return removed
