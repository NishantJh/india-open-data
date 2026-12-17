import importlib.util
import json
from datetime import UTC, datetime
from pathlib import Path

spec = importlib.util.spec_from_file_location("ran_today", Path(__file__).parents[1] / "scripts" / "ran_today.py")
ran_today = importlib.util.module_from_spec(spec)
spec.loader.exec_module(ran_today)


def write(folder, finished_at, ok=True):
    (folder / "status.json").write_text(json.dumps({"finished_at": finished_at, "ok": ok}))


def test_a_good_run_earlier_today_in_india_counts(tmp_path):
    write(tmp_path, "2026-12-17T01:00:00+00:00")
    assert ran_today.ran_today(tmp_path, datetime(2026, 12, 17, 6, 0, tzinfo=UTC))


def test_yesterday_or_a_failed_run_does_not(tmp_path):
    write(tmp_path, "2026-12-16T17:00:00+00:00")  # 22:30 IST on the 16th
    assert not ran_today.ran_today(tmp_path, datetime(2026, 12, 17, 6, 0, tzinfo=UTC))
    write(tmp_path, "2026-12-17T01:00:00+00:00", ok=False)
    assert not ran_today.ran_today(tmp_path, datetime(2026, 12, 17, 6, 0, tzinfo=UTC))
    assert not ran_today.ran_today(tmp_path / "missing", datetime(2026, 12, 17, 6, 0, tzinfo=UTC))
