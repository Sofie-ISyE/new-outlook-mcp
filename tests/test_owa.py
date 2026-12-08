"""New Outlook for Windows (owa) importer. Synthetic data only: the IndexedDB reader is faked where needed,
so these tests run on macOS too, without ccl_chromium_reader."""

from __future__ import annotations

import sys
import types
from datetime import datetime, timezone
from pathlib import Path

import pytest

from new_outlook_mcp import cli, doctor, paths, tools, watch
from new_outlook_mcp.importers import make_importer, platform_sources
from new_outlook_mcp.importers.owa import Mailbox, OwaImporter, as_text, open_copy
from new_outlook_mcp.sync import run_import

ORIGIN = "https_outlook.office.com_0.indexeddb.leveldb"
ME = "me@contoso.example"


# ------------------------------------------------------------------ synthetic EWS records


def folder(fid, name, kind=None, parent="root", account=ME):
    return {"id": fid, "displayName": name, "distinguishedFolderType": kind, "parentFolderId": parent,
            "mailboxInfo": {"mailboxSmtpAddress": account}}


ROOT = folder("root", "Top of Information Store", "msgfolderroot", parent=None)


def message(item, *, folder_id="inbox", subject="Budget", read=True, account=ME, mailbox_info=True, **extra):
    m = {"ItemId": {"Id": item, "mailboxInfo": {"mailboxSmtpAddress": account}} if mailbox_info else {"Id": item},
         "Subject": subject, "IsRead": read, "ParentFolderId": {"Id": folder_id},
         "DateTimeReceived": "2026-03-02T09:30:00+01:00", "Importance": "High", "Flag": {"FlagStatus": "Flagged"},
         "Categories": ["Red"], "Size": 2048, "HasAttachments": True, "ConversationId": {"Id": "conv-1"},
         "Preview": "Preview text"}
    m.update(extra)
    return m


def body(item, *, mid="<abc@mail.example>", folder_id="inbox", **extra):
    b = {"ItemId": {"Id": item, "ChangeKey": "ck"}, "InternetMessageId": mid, "Subject": "Budget",
         "ParentFolderId": {"Id": folder_id},
         "From": {"Mailbox": {"Name": "Ana Example", "EmailAddress": "ana@mail.example"}},
         "Sender": {"Mailbox": {"Name": "Ana Example", "EmailAddress": "ana@mail.example"}},
         "ToRecipients": [{"Name": "Me", "EmailAddress": ME}],
         "CcRecipients": [{"Name": "Bo", "EmailAddress": "bo@mail.example"}],
         "DateTimeSent": "2026-03-02T09:29:00+01:00",
         "NormalizedBody": {"BodyType": "HTML", "Value": "<p>Hello <b>team</b></p>", "IsTruncated": False},
         "Attachments": [{"Name": "plan.pdf", "ContentType": "application/pdf", "Size": 1234, "IsInline": False},
                         {"Name": "logo.png", "ContentType": "image/png", "Size": 99, "IsInline": True,
                          "ContentId": "logo@x"}]}
    b.update(extra)
    return b


def event(item, *, uid="040000008200E00074C5B7101A82E00800000000AAAA", start="2026-03-10T10:00:00+01:00",
          end="2026-03-10T11:00:00+01:00", kind="Single", calendar="cal-default", subject="Planning", **extra):
    e = {"ItemId": {"Id": item, "mailboxInfo": {"mailboxSmtpAddress": ME}}, "UID": uid, "Subject": subject,
         "Start": start, "End": end, "StartTimeZoneId": "W. Europe Standard Time", "IsAllDayEvent": False,
         "CalendarItemType": kind, "ParentFolderId": {"Id": calendar}, "IsCancelled": False,
         "Location": {"DisplayName": "Room 1"}, "ResponseType": "Accept", "FreeBusyType": "Busy",
         "Organizer": {"Mailbox": {"Name": "Ana Example", "EmailAddress": "ana@mail.example"}},
         "RequiredAttendees": [{"Mailbox": {"Name": "Me", "EmailAddress": ME}, "ResponseType": "Accept"}],
         "OptionalAttendees": [{"Mailbox": {"Name": "Bo", "EmailAddress": "bo@mail.example"},
                                "ResponseType": "Tentative"}],
         "Body": {"BodyType": "HTML", "Value": "<p>Agenda</p>"},
         "OnlineMeetingJoinUrl": "https://teams.example/join/1"}
    e.update(extra)
    return e


CALENDARS = [{"CalendarName": "Calendar", "FolderId": {"Id": "cal-default"}, "IsDefaultCalendar": True},
             {"CalendarName": "Team (shared)", "FolderId": {"Id": "cal-shared"}, "IsDefaultCalendar": False}]


def standard_box(**over) -> Mailbox:
    stores = {
        "folders": [ROOT, folder("inbox", "Inbox", "inbox"), folder("proj", "Projects", parent="inbox"),
                    folder("sent", "Sent Items", "sentitems")],
        "messages": [message("item-1"), message("item-2", folder_id="proj", read=False, subject="Other")],
        "messageBodies": [body("item-1"), body("item-2", mid="<other@mail.example>", folder_id="proj",
                                               Subject="Other")],
        "calendars": CALENDARS,
        "events": [],
    }
    stores.update(over)
    return Mailbox(stores=stores)


def importer_with(tmp_path, *boxes: Mailbox) -> OwaImporter:
    """An importer whose snapshot step yields the given mailboxes instead of reading IndexedDB."""

    class Fake(OwaImporter):
        def available(self):
            return True

        def snapshot(self, dest):
            self._copies = [(dest / "leveldb", None)]
            self._boxes = list(boxes)
            return dest

    return Fake(tmp_path / "Olk")


def records(imp, tmp_path):
    imp.snapshot(tmp_path)
    return list(imp.iter_records(tmp_path, skip_keys=set()))


# ------------------------------------------------------------------ reading values


def test_as_text_turns_latin1_bytes_back_into_text():
    raw = {"Subject": b"Zn\xe1mky", b"key": [b"caf\xe9", 3, None], "Nested": {"Name": b"Ji\xf8\xed"}}
    assert as_text(raw) == {"Subject": "Známky", "key": ["café", 3, None], "Nested": {"Name": "Jiøí"}}


def test_message_fields(tmp_path):
    recs = {r.subject: r for r in records(importer_with(tmp_path, standard_box()), tmp_path)}
    r = recs["Budget"]
    assert r.source == "owa" and r.message_id == "<abc@mail.example>"
    assert "item-1" not in r.source_key  # Exchange ids never reach logs or the sync table
    assert (r.from_name, r.from_addr) == ("Ana Example", "ana@mail.example") and r.sender_addr is None
    assert r.to == ["Me <me@contoso.example>"] and r.cc == ["Bo <bo@mail.example>"]
    assert r.date == datetime(2026, 3, 2, 8, 30, tzinfo=timezone.utc)
    assert (r.folder, r.account, r.conversation_id) == ("Inbox", ME, "conv-1")
    assert r.body_html.startswith("<p>") and "Hello team" in r.body_text
    assert (r.is_read, r.importance, r.flag_status, r.categories, r.size) == (True, "high", "flagged", ["Red"], 2048)
    assert [(a.filename, a.is_inline, a.local_path, a.storage) for a in r.attachments] == [
        ("plan.pdf", False, None, None), ("logo.png", True, None, None)]
    assert r.has_attachment is True
    assert recs["Other"].folder == "Inbox/Projects"


def test_bodies_without_list_entry_previews_and_missing_account(tmp_path):
    box = standard_box(
        messages=[message("item-1", mailbox_info=False),
                  message("item-3", subject="Only listed", mailbox_info=False)],
        messageBodies=[body("item-1"), body("item-9", mid="<lonely@mail.example>", Subject="Cached body")])
    imp = importer_with(tmp_path, box)
    recs = {r.subject: r for r in records(imp, tmp_path)}
    assert set(recs) == {"Budget", "Only listed", "Cached body"}
    assert recs["Only listed"].body_text == "Preview text" and recs["Only listed"].body_html is None
    assert recs["Budget"].account == ME  # from the folder when the item id lacks mailbox info
    notes = imp.stats.notes()
    assert any("preview text only: 1" in n for n in notes) and any("without a cached body: 1" in n for n in notes)


def test_one_bad_record_does_not_stop_the_run(tmp_path):
    box = standard_box(messageBodies=[body("item-1", Attachments=5), body("item-2", mid="<other@mail.example>")])
    imp = importer_with(tmp_path, box)
    recs = records(imp, tmp_path)
    assert [r.message_id for r in recs] == ["<other@mail.example>"] and imp.stats.errors == 1


def test_copies_merge_by_message_id_and_keep_the_received_folder(tmp_path, archive):
    shared = "<same@mail.example>"
    box = standard_box(
        messages=[message("sent-copy", folder_id="sent", read=True), message("inbox-copy", read=False)],
        messageBodies=[body("sent-copy", mid=shared, folder_id="sent"), body("inbox-copy", mid=shared)])
    other = standard_box(messages=[message("x-1", account="team@contoso.example")],
                         messageBodies=[body("x-1", mid=shared)])
    res = run_import(archive, importer_with(tmp_path, box, other), snapshot_base=tmp_path / "snaps")
    assert res.status == "ok", res.message
    assert (res.seen, res.inserted, res.merged) == (3, 1, 2)
    row = archive.conn.execute("SELECT * FROM messages").fetchone()
    assert row["is_read"] == 0  # unread while any copy is unread
    folder = archive.conn.execute("SELECT name FROM folders WHERE id = ?", (row["folder_id"],)).fetchone()
    assert folder["name"].endswith("Inbox")
    att = tools.list_attachments(archive, str(row["id"]))
    assert att["attachments"] and not any(a["available_locally"] for a in att["attachments"])


def test_rerun_is_idempotent_and_follows_read_state(tmp_path, archive):
    first = importer_with(tmp_path, standard_box())
    run_import(archive, first, snapshot_base=tmp_path / "s1")
    again = importer_with(tmp_path, standard_box(messages=[message("item-1", read=False),
                                                           message("item-2", folder_id="proj")]))
    res = run_import(archive, again, snapshot_base=tmp_path / "s2")
    assert (res.inserted, res.merged) == (0, 2)
    rows = {r["subject"]: r["is_read"] for r in archive.conn.execute("SELECT subject, is_read FROM messages")}
    assert rows == {"Budget": 0, "Other": 1}


# ------------------------------------------------------------------ calendar


def test_events(tmp_path):
    occ = dict(kind="Occurrence", uid="040000008200E00074C5B7101A82E00800000000BBBB")
    box = standard_box(events=[
        event("e-1"),
        event("e-2", start="2026-03-11T09:00:00+01:00", end="2026-03-11T09:30:00+01:00", **occ),
        event("e-3", start="2026-03-18T09:00:00+01:00", end="2026-03-18T09:30:00+01:00", **occ),
        event("e-master", kind="RecurringMaster", uid=occ["uid"]),
        event("e-4", uid="040000008200E00074C5B7101A82E00800000000CCCC", start="2026-03-20T00:00:00+01:00",
              end="2026-03-21T00:00:00+01:00", IsAllDayEvent=True, subject="Holiday"),
    ])
    imp = importer_with(tmp_path, box)
    imp.snapshot(tmp_path)
    evs = list(imp.iter_events(tmp_path))
    assert len(evs) == 4 and len({e.dedup_key() for e in evs}) == 4  # occurrences of one series stay apart
    single = evs[0]
    assert single.start == datetime(2026, 3, 10, 9, 0, tzinfo=timezone.utc) and single.calendar == "Calendar"
    assert (single.location, single.organizer_addr, single.my_response, single.busy_status) == (
        "Room 1", "ana@mail.example", "accepted", "busy")
    assert [(a.addr, a.role, a.response) for a in single.attendees] == [
        (ME, "required", "accepted"), ("bo@mail.example", "optional", "tentative")]
    assert single.body_text == "Agenda" and single.online_meeting_url == "https://teams.example/join/1"
    assert "e-1" not in single.source_key
    assert evs[1].recurrence_id == "2026-03-11T08:00:00+00:00"
    holiday = evs[3]
    assert holiday.all_day and holiday.start == datetime(2026, 3, 20, tzinfo=timezone.utc)
    assert any("masters skipped" in n for n in imp.stats.notes())


def test_same_meeting_in_a_shared_calendar_keeps_the_default_calendar_copy(tmp_path, archive):
    box = standard_box(events=[event("own", subject="Planning"),
                               event("shared", calendar="cal-shared", subject="Busy")])
    res = run_import(archive, importer_with(tmp_path, box), snapshot_base=tmp_path / "snaps")
    assert (res.events_seen, res.events_inserted) == (2, 1)
    row = archive.conn.execute(
        "SELECT e.subject, c.name FROM events e JOIN calendars c ON c.id = e.calendar_id").fetchone()
    assert tuple(row) == ("Planning", "Calendar")


# ------------------------------------------------------------------ files and reader


def _olk(tmp_path) -> Path:
    olk = tmp_path / "Olk"
    db = olk / "EBWebView" / "Default" / "IndexedDB" / ORIGIN
    db.mkdir(parents=True)
    (db / "CURRENT").write_bytes(b"MANIFEST-000001\n")
    (db / "000003.log").write_bytes(b"\x00" * 64)
    (db / "LOCK").write_bytes(b"")
    blob = db.with_name(ORIGIN.replace(".leveldb", ".blob")) / "1" / "00"
    blob.mkdir(parents=True)
    (blob / "1").write_bytes(b"blob")
    other = olk / "EBWebView" / "Default" / "IndexedDB" / "https_teams.example.com_0.indexeddb.leveldb"
    other.mkdir()
    (other / "CURRENT").write_bytes(b"x")
    cloud = olk / "EBWebView" / "Profile 2" / "IndexedDB" / "https_outlook.cloud.microsoft_0.indexeddb.leveldb"
    cloud.mkdir(parents=True)
    (cloud / "CURRENT").write_bytes(b"y")
    return olk


def test_snapshot_copies_outlook_databases_only_and_leaves_the_source_alone(tmp_path):
    olk = _olk(tmp_path)
    before = {p: p.read_bytes() for p in olk.rglob("*") if p.is_file()}
    imp = OwaImporter(olk)
    assert imp.available() and len(imp.databases()) == 2
    dest = tmp_path / "snap"
    imp.snapshot(dest)
    copied = sorted(p.relative_to(dest).as_posix() for p in dest.rglob("*") if p.is_file())
    assert copied == ["db1/blob/1/00/1", "db1/leveldb/000003.log", "db1/leveldb/CURRENT", "db2/leveldb/CURRENT"]
    assert imp.details["files_failed"] == 0
    assert {p: p.read_bytes() for p in olk.rglob("*") if p.is_file()} == before


def test_open_copy_keeps_only_the_newest_live_version(monkeypatch, tmp_path):
    class Live:
        Live, Deleted = "live", "deleted"

    class Rec:
        def __init__(self, key, seq, state):
            self.user_key, self.seq, self.state = key, seq, state

    class FakeDb:
        def __init__(self, leveldb, blobs):
            self._fetched_records = [Rec(b"a", 1, "live"), Rec(b"a", 5, "live"), Rec(b"b", 2, "live"),
                                     Rec(b"b", 7, "deleted"), Rec(b"c", 3, "live")]

        def read_record_precursor(self, *a, **k):
            raise ValueError("undecodable")

    pkg = types.ModuleType("ccl_chromium_reader")
    idb = types.ModuleType("ccl_chromium_reader.ccl_chromium_indexeddb")
    idb.IndexedDb = FakeDb
    sf = types.ModuleType("ccl_chromium_reader.storage_formats")
    lv = types.ModuleType("ccl_chromium_reader.storage_formats.ccl_leveldb")
    lv.KeyState = Live
    pkg.ccl_chromium_indexeddb, pkg.storage_formats, sf.ccl_leveldb = idb, sf, lv
    for name, mod in {"ccl_chromium_reader": pkg, "ccl_chromium_reader.ccl_chromium_indexeddb": idb,
                      "ccl_chromium_reader.storage_formats": sf,
                      "ccl_chromium_reader.storage_formats.ccl_leveldb": lv}.items():
        monkeypatch.setitem(sys.modules, name, mod)
    _, db = open_copy(tmp_path, None)
    assert sorted((r.user_key, r.seq) for r in db._fetched_records) == [(b"a", 5), (b"c", 3)]
    assert db.read_record_precursor() is None  # an undecodable record is skipped, not fatal
    assert "zstd" in sys.modules


# ------------------------------------------------------------------ platform plumbing


def test_registry_and_platform_sources(monkeypatch):
    monkeypatch.setenv("OUTLOOK_OWA_DIR", "/nowhere/Olk")
    assert make_importer("owa").source_path == Path("/nowhere/Olk")
    monkeypatch.setattr(sys, "platform", "win32")
    assert platform_sources() == ["owa", "ics"]
    monkeypatch.setattr(sys, "platform", "darwin")
    assert platform_sources() == ["legacy", "hxstore", "ics"]


def test_windows_paths(monkeypatch, tmp_path):
    monkeypatch.setattr(sys, "platform", "win32")
    monkeypatch.delenv("NEW_OUTLOOK_HOME")
    monkeypatch.delenv("NEW_OUTLOOK_LOG_DIR")
    monkeypatch.delenv("OUTLOOK_OWA_DIR", raising=False)
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "lad"))
    assert paths.app_dir() == tmp_path / "lad" / "new-outlook-mcp"
    assert paths.db_path() == tmp_path / "lad" / "new-outlook-mcp" / "archive.db"
    assert paths.log_dir() == tmp_path / "lad" / "new-outlook-mcp" / "logs"
    assert paths.owa_dir() == tmp_path / "lad" / "Microsoft" / "Olk"


def test_cli_sync_owa_missing_and_all_on_windows(tmp_path, monkeypatch, capsys):
    monkeypatch.setenv("OUTLOOK_OWA_DIR", str(tmp_path / "no-olk"))
    assert cli.main(["--db", str(tmp_path / "a.db"), "sync", "--source", "owa"]) == 1
    assert "[owa] unavailable" in capsys.readouterr().out
    monkeypatch.setattr(sys, "platform", "win32")
    cli.main(["--db", str(tmp_path / "a.db"), "sync"])
    out = capsys.readouterr().out
    assert "[owa]" in out and "[ics]" in out and "[hxstore]" not in out and "[legacy]" not in out


def test_launchd_is_refused_off_macos(monkeypatch, capsys):
    monkeypatch.setattr(sys, "platform", "win32")
    assert cli.main(["launchd", "install"]) == 2
    assert "macOS only" in capsys.readouterr().err


def test_doctor_on_windows(tmp_path, monkeypatch):
    monkeypatch.setattr(sys, "platform", "win32")
    monkeypatch.setattr(doctor, "windows_outlook_version", lambda: "1.2026.1103.200")
    monkeypatch.setenv("OUTLOOK_OWA_DIR", str(tmp_path / "missing"))
    checks = {c.name: c for c in doctor.run_checks(tmp_path / "none.db")}
    assert set(checks) == {"owa_source", "outlook_app", "archive", "agents"}
    assert checks["owa_source"].status == "error" and "does not exist" in checks["owa_source"].detail
    assert checks["outlook_app"].status == "ok" and checks["agents"].status == "skipped"
    (tmp_path / "empty" / "EBWebView").mkdir(parents=True)
    assert "no offline mail" in doctor.check_owa_source(tmp_path / "empty").detail
    found = doctor.check_owa_source(_olk(tmp_path))
    import importlib.util

    if importlib.util.find_spec("ccl_chromium_reader"):
        assert found.status == "ok" and "2 offline database" in found.detail
    else:
        assert found.status == "error" and "ccl_chromium_reader" in found.detail


@pytest.mark.skipif(sys.platform != "win32", reason="the Windows process probe needs kernel32")
def test_pid_alive_on_windows_never_signals(monkeypatch):
    import os
    import subprocess

    def forbidden(*a):
        raise AssertionError("os.kill sends CTRL_C_EVENT on Windows")

    monkeypatch.setattr(os, "kill", forbidden)
    assert watch.pid_alive(os.getpid())
    p = subprocess.Popen([sys.executable, "-c", "pass"])
    p.wait()
    assert not watch.pid_alive(p.pid) and not watch.pid_alive(0)
