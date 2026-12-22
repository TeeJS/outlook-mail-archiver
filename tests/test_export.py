import contextlib
import json
import zipfile

import pytest
from conftest import make_message

from outlook_mail_archiver.config import Config, ExportConfig, MailArchiverConfig
from outlook_mail_archiver import export as export_mod


class FakeStore:
    DisplayName = "Test Store"


@pytest.fixture
def fake_outlook(monkeypatch):
    registry: dict[str, list] = {}

    @contextlib.contextmanager
    def fake_session(store_name):
        yield None, FakeStore()

    def fake_find(store, spec):
        return spec if spec in registry else None

    def fake_iter(folder, date_from, date_to):
        yield from registry[folder]

    def fake_extract(item):
        return item  # items are already MessageData

    def fake_list_folders(store):
        from outlook_mail_archiver.paths import parse_config_path
        for spec in registry:
            yield parse_config_path(spec), spec

    monkeypatch.setattr(export_mod, "outlook_session", fake_session)
    monkeypatch.setattr(export_mod, "find_folder", fake_find)
    monkeypatch.setattr(export_mod, "iter_folder_items", fake_iter)
    monkeypatch.setattr(export_mod, "extract_message", fake_extract)
    monkeypatch.setattr(export_mod, "list_folders", fake_list_folders)
    return registry


def _config(tmp_path, folders):
    return Config(
        outlook_store="",
        export=ExportConfig(staging_dir=tmp_path, folders=folders),
        mail_archiver=MailArchiverConfig(),
        source_path=tmp_path / "config.toml",
    )


def _manifest(summary):
    return json.loads((summary.package_dir / "manifest.json").read_text("utf-8"))


def _zip_names(summary):
    names = []
    for z in sorted(summary.package_dir.glob("messages*.zip")):
        with zipfile.ZipFile(z) as zf:
            names += zf.namelist()
    return names


def test_export_basic(tmp_path, fake_outlook):
    fake_outlook["Inbox"] = [
        make_message(internet_message_id="<a@x>", subject="one"),
        make_message(internet_message_id="<b@x>", subject="two"),
    ]
    summary = export_mod.run_export(_config(tmp_path, ["Inbox"]))
    assert summary.exported == 2 and summary.ok
    assert len(_zip_names(summary)) == 2
    man = _manifest(summary)
    assert man["totals"]["exported"] == 2
    assert man["source_store"] == "Test Store"


def test_slash_folder_maps_to_single_dir(tmp_path, fake_outlook):
    fake_outlook[r"Qlik\/RMM"] = [make_message(internet_message_id="<a@x>")]
    summary = export_mod.run_export(_config(tmp_path, [r"Qlik\/RMM"]))
    names = _zip_names(summary)
    assert all(n.startswith("Qlik_RMM~") for n in names)
    assert all(n.count("/") == 1 for n in names)


def test_unsupported_item_skipped_not_dropped(tmp_path, fake_outlook):
    fake_outlook["Cal"] = [
        make_message(message_class="IPM.Appointment", subject="meeting"),
        make_message(internet_message_id="<a@x>", subject="mail"),
    ]
    summary = export_mod.run_export(_config(tmp_path, ["Cal"]))
    assert summary.exported == 1
    assert summary.skipped_unsupported == 1
    statuses = {m["status"] for m in _manifest(summary)["messages"]}
    assert "skipped-unsupported" in statuses


def test_true_duplicate_item_exported_once(tmp_path, fake_outlook):
    # Same PHYSICAL item (same EntryID) reached via two folders -> exported once.
    fake_outlook["A"] = [make_message(entry_id="SAME", internet_message_id="<a@x>")]
    fake_outlook["B"] = [make_message(entry_id="SAME", internet_message_id="<a@x>")]
    summary = export_mod.run_export(_config(tmp_path, ["A", "B"]))
    assert summary.exported == 1
    assert summary.skipped_duplicate == 1
    assert len(_zip_names(summary)) == 1


def test_message_id_conflict_both_exported(tmp_path, fake_outlook):
    # Regression: two DISTINCT items sharing a Message-ID but with different
    # bodies must BOTH be exported and the conflict flagged — never collapsed.
    fake_outlook["A"] = [make_message(entry_id="E_A", internet_message_id="<dup@x>",
                                      html_body="<p>one</p>")]
    fake_outlook["B"] = [make_message(entry_id="E_B", internet_message_id="<dup@x>",
                                      html_body="<p>two</p>")]
    summary = export_mod.run_export(_config(tmp_path, ["A", "B"]))
    assert summary.exported == 2
    assert len(_zip_names(summary)) == 2
    assert summary.conflicts == 1
    man = _manifest(summary)
    assert man["totals"]["conflicts"] == 1
    assert man["conflicts"][0]["kind"] == "different-body"
    assert set(man["conflicts"][0]["entry_ids"]) == {"E_A", "E_B"}


def test_degraded_mail_is_flagged(tmp_path, fake_outlook):
    # A real mail item that lost a recipient is exported but flagged degraded,
    # so it cannot later read as a clean success.
    fake_outlook["A"] = [make_message(internet_message_id="<a@x>",
                                      warnings=["recipient-2-unreadable: boom"])]
    summary = export_mod.run_export(_config(tmp_path, ["A"]))
    assert summary.exported == 1 and summary.degraded == 1
    man = _manifest(summary)
    assert man["totals"]["degraded"] == 1
    assert man["messages"][0]["degraded"] is True


def test_export_all_folders_star(tmp_path, fake_outlook):
    # "*" exports every folder in the store (one tree walk), no explicit list.
    fake_outlook["Inbox"] = [make_message(internet_message_id="<a@x>")]
    fake_outlook["Archive"] = [make_message(internet_message_id="<b@x>")]
    summary = export_mod.run_export(_config(tmp_path, ["*"]))
    assert summary.exported == 2
    dirs = {n.split("/")[0] for n in _zip_names(summary)}
    assert dirs == {"Inbox", "Archive"}


def test_incremental_skips_already_archived(tmp_path, fake_outlook):
    from outlook_mail_archiver.verify import ArchiveClient
    fake_outlook["Inbox"] = [
        make_message(internet_message_id="<a@x>"),   # already archived
        make_message(internet_message_id="<b@x>"),   # new
    ]
    cfg = Config(
        outlook_store="",
        export=ExportConfig(staging_dir=tmp_path, folders=["Inbox"], incremental=True),
        mail_archiver=MailArchiverConfig(base_url="http://x", api_key="k",
                                         import_account_id=3),
        source_path=tmp_path / "config.toml",
    )
    client = ArchiveClient("http://x", "k", 3, ids_provider=lambda: {"a@x"})
    summary = export_mod.run_export(cfg, archive_client=client)
    assert summary.exported == 1
    assert summary.skipped_already_archived == 1
    statuses = {m["status"] for m in _manifest(summary)["messages"]}
    assert "skipped-already-archived" in statuses
    assert len(_zip_names(summary)) == 1


def test_incremental_with_no_new_mail_leaves_no_zip(tmp_path, fake_outlook):
    # A frequent (e.g. hourly) sync mostly finds nothing new. Such a run must not
    # leave an empty messages.zip, or the sync script would drop and import an
    # empty file every time.
    from outlook_mail_archiver.verify import ArchiveClient
    fake_outlook["Inbox"] = [
        make_message(internet_message_id="<a@x>"),
        make_message(internet_message_id="<b@x>"),
    ]
    cfg = Config(
        outlook_store="",
        export=ExportConfig(staging_dir=tmp_path, folders=["Inbox"], incremental=True),
        mail_archiver=MailArchiverConfig(base_url="http://x", api_key="k",
                                         import_account_id=3),
        source_path=tmp_path / "config.toml",
    )
    client = ArchiveClient("http://x", "k", 3, ids_provider=lambda: {"a@x", "b@x"})
    summary = export_mod.run_export(cfg, archive_client=client)
    assert summary.exported == 0
    assert summary.skipped_already_archived == 2
    assert list(summary.package_dir.glob("messages*.zip")) == []
    assert _manifest(summary)["zip_parts"] == []


def test_zip_rollover_splits_into_parts(tmp_path, fake_outlook):
    # A tiny cap forces each message into its own ZIP part (for web-upload limits).
    fake_outlook["Inbox"] = [make_message(internet_message_id=f"<{i}@x>")
                             for i in range(3)]
    summary = export_mod.run_export(_config(tmp_path, ["Inbox"]), max_zip_bytes=1)
    parts = sorted(p.name for p in summary.package_dir.glob("messages*.zip"))
    assert parts == ["messages-02.zip", "messages-03.zip", "messages.zip"]
    man = _manifest(summary)
    assert set(man["zip_parts"]) == set(parts)
    assert len(_zip_names(summary)) == 3  # nothing lost across parts


def test_folder_not_found_is_failure(tmp_path, fake_outlook):
    summary = export_mod.run_export(_config(tmp_path, ["DoesNotExist"]))
    assert summary.failed == 1 and not summary.ok
    assert _manifest(summary)["errors"][0]["reason"] == "folder-not-found"


def test_folder_mapping_is_order_independent(tmp_path, fake_outlook):
    # 'A/B' (one name) and 'A_B' (one name) must map to stable, distinct dirs
    # regardless of selection order.
    fake_outlook[r"A\/B"] = [make_message(internet_message_id="<a@x>")]
    fake_outlook["A_B"] = [make_message(internet_message_id="<b@x>")]

    s1 = export_mod.run_export(_config(tmp_path / "r1", [r"A\/B", "A_B"]))
    s2 = export_mod.run_export(_config(tmp_path / "r2", ["A_B", r"A\/B"]))
    dirs1 = {n.split("/")[0] for n in _zip_names(s1)}
    dirs2 = {n.split("/")[0] for n in _zip_names(s2)}
    assert len(dirs1) == 2, f"folders collided: {dirs1}"
    assert dirs1 == dirs2, "folder mapping changed with selection order"


def test_item_that_vanished_mid_scan_is_a_failure_not_a_crash(tmp_path, fake_outlook, monkeypatch):
    class Vanished:
        def __getattr__(self, name):
            raise RuntimeError("The item has been moved or deleted.")

    good = make_message(internet_message_id="<a@x>", subject="one")
    fake_outlook["Inbox"] = [Vanished(), good]
    real = export_mod.extract_message
    monkeypatch.setattr(export_mod, "extract_message",
                        lambda item: item.EntryID if isinstance(item, Vanished) else real(item))
    summary = export_mod.run_export(_config(tmp_path, ["Inbox"]))
    assert summary.exported == 1
    assert summary.failed == 1
