"""iter_folder_items while the folder changes under it (no Outlook needed)."""
from datetime import date, datetime, timezone

import pytest

from outlook_mail_archiver.outlook_com import iter_folder_items


class FakeItem:
    def __init__(self, entry_id, received=None):
        self.EntryID = entry_id
        self.ReceivedTime = received


class VanishedItem:
    """An item moved away after it was fetched: every property read fails."""

    def __getattr__(self, name):
        raise RuntimeError("The item has been moved or deleted.")


class FakeItems:
    """Live, 1-based and bounds-checked, like Outlook's Items collection."""

    def __init__(self, items):
        self.rows = list(items)
        self.broken = set()

    def Sort(self, *_):
        pass

    @property
    def Count(self):
        return len(self.rows)

    def Item(self, i):
        if i in self.broken:
            raise RuntimeError("unreadable")
        if not 1 <= i <= len(self.rows):
            raise RuntimeError("Array index out of bounds.")
        return self.rows[i - 1]


class FakeFolder:
    def __init__(self, items):
        self.Items = items


def _folder(n):
    items = FakeItems([FakeItem(f"m{k}") for k in range(1, n + 1)])
    return FakeFolder(items), items


def _scan(folder, on_item=None, **kw):
    got = []
    for item in iter_folder_items(folder, **kw):
        got.append(item.EntryID)
        if on_item:
            on_item(item.EntryID)
    return got


def _remove(items, *ids):
    items.rows = [r for r in items.rows if r.EntryID not in ids]


def test_unchanged_folder_is_read_once_in_order():
    folder, _ = _folder(4)
    assert _scan(folder) == ["m1", "m2", "m3", "m4"]


def test_empty_folder():
    folder, _ = _folder(0)
    assert _scan(folder) == []


def test_removing_a_read_item_neither_crashes_nor_skips_its_neighbour():
    folder, items = _folder(5)
    got = _scan(folder, lambda e: e == "m3" and _remove(items, "m1"))
    assert got == ["m1", "m2", "m3", "m4", "m5"]


def test_removing_an_unread_item_reads_all_the_others_once():
    folder, items = _folder(5)
    got = _scan(folder, lambda e: e == "m2" and _remove(items, "m4"))
    assert got == ["m1", "m2", "m3", "m5"]


def test_removing_several_items_and_the_tail():
    folder, items = _folder(8)
    got = _scan(folder, lambda e: e == "m5" and _remove(items, "m1", "m2", "m5", "m8"))
    assert got == ["m1", "m2", "m3", "m4", "m5", "m6", "m7"]


def test_emptying_the_folder_ends_the_scan():
    folder, items = _folder(3)
    assert _scan(folder, lambda e: items.rows.clear()) == ["m1"]


def test_new_mail_during_the_scan_does_not_repeat_or_drop_items():
    folder, items = _folder(4)
    got = _scan(folder, lambda e: e == "m2" and items.rows.insert(0, FakeItem("new")))
    assert got == ["m1", "m2", "m3", "m4"]


def test_item_removed_between_the_count_and_the_read():
    folder, items = _folder(3)
    real = items.Item

    def racing(i):
        if i == 3 and len(items.rows) == 3:
            _remove(items, "m1")
        return real(i)

    items.Item = racing
    assert _scan(folder) == ["m1", "m2", "m3"]


def test_error_on_an_item_that_is_still_there_is_not_hidden():
    folder, items = _folder(3)
    items.broken.add(2)
    with pytest.raises(RuntimeError, match="unreadable"):
        _scan(folder)


def test_item_that_vanished_after_fetching_is_still_handed_over():
    # The caller records it as a failure, so it is reported and never silent.
    items = FakeItems([FakeItem("m1", datetime(2026, 12, 20, tzinfo=timezone.utc)),
                       VanishedItem()])
    got = list(iter_folder_items(FakeFolder(items), date(2026, 12, 1)))
    assert len(got) == 2


def test_date_window_still_filters():
    rows = [FakeItem(f"d{d}", datetime(2026, 12, d, 12, tzinfo=timezone.utc))
            for d in (20, 10, 5)]
    got = _scan(FakeFolder(FakeItems(rows)),
                date_from=date(2026, 12, 8), date_to=date(2026, 12, 15))
    assert got == ["d10"]


def test_shift_between_the_count_and_a_read_that_still_succeeds():
    # m1 goes just before Item(2), which then returns m3. m2 must not be lost.
    folder, items = _folder(4)
    real = items.Item

    def racing(i):
        if i == 2 and len(items.rows) == 4:
            _remove(items, "m1")
        return real(i)

    items.Item = racing
    assert sorted(_scan(folder)) == ["m1", "m2", "m3", "m4"]
