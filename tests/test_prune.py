import json

from indiaopendata.prune import keep_latest


def cached(root, name, key, files):
    folder = root / name
    folder.mkdir(parents=True)
    for f in files:
        (folder / f).write_text(f)
    entries = [{"fetched_at": f"2026-12-{i + 1:02d}", "sha256": f, "file": f, "url": key} for i, f in enumerate(files)]
    (folder / "index.json").write_text(json.dumps(entries))
    return folder


def test_only_list_pages_lose_their_old_copies(tmp_path):
    listing = cached(tmp_path, "a", "notifications:2026:0", ["1.html", "2.html"])
    document = cached(tmp_path, "b", "https://rbi.org.in/Scripts/NotificationUser.aspx?Id=1", ["1.html", "2.html"])
    assert keep_latest(tmp_path, lambda key: key.startswith("notifications:")) == 1
    assert sorted(p.name for p in listing.iterdir()) == ["2.html", "index.json"]
    assert [e["file"] for e in json.loads((listing / "index.json").read_text())] == ["2.html"]
    assert len(json.loads((document / "index.json").read_text())) == 2
