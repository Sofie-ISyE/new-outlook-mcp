from __future__ import annotations

import re
from urllib.parse import parse_qs, unquote, urlsplit

import pytest

from new_outlook_mcp import tools
from new_outlook_mcp.db import normalize_subject
from new_outlook_mcp.model import MessageRecord


def test_search_fts_and_snippet(loaded):
    res = tools.search_emails(loaded, "zebra")
    assert res["total"] == 1
    assert "[zebra]" in res["results"][0]["snippet"]


def test_search_diacritics_and_prefix(archive):
    from datetime import datetime, timezone

    with archive.transaction():
        archive.upsert(MessageRecord(source="t", source_key="1", subject="Schůzka v Brně",
                                     date=datetime(2026, 1, 1, tzinfo=timezone.utc), body_text="Přijďte včas"))
    assert tools.search_emails(archive, "brne")["total"] == 1
    assert tools.search_emails(archive, "prijd*")["total"] == 1


def test_search_invalid_syntax_falls_back(loaded):
    res = tools.search_emails(loaded, 'budget "unclosed')
    assert "note" in res


def test_search_filters(loaded):
    assert tools.search_emails(loaded, None, from_="erin")["total"] == 1
    assert tools.search_emails(loaded, None, to="carol@")["total"] == 1
    assert tools.search_emails(loaded, None, folder="projects")["total"] == 1
    assert tools.search_emails(loaded, None, account="uni.example")["total"] == 4
    assert tools.search_emails(loaded, None, has_attachment=True)["total"] == 2
    r = tools.search_emails(loaded, None, date_from="2024-03-06", date_to="2024-05-10")
    assert {x["subject"] for x in r["results"]} == {"RE: Quarterly budget review", "Field trip logistics"}
    assert tools.search_emails(loaded, "budget", date_to="2024-03-05")["total"] == 1
    with pytest.raises(tools.ToolInputError):
        tools.search_emails(loaded, None, date_from="March")


def test_unread_filter_skips_messages_with_unknown_read_state(loaded):
    total = tools.search_emails(loaded, None)["total"]
    loaded.conn.execute("UPDATE messages SET is_read = NULL WHERE id = (SELECT MIN(id) FROM messages)")
    unread = tools.search_emails(loaded, None, unread=True)["total"]
    read = tools.search_emails(loaded, None, unread=False)["total"]
    assert unread + read == total - 1
    first = tools.get_email(loaded, str(loaded.conn.execute("SELECT MIN(id) FROM messages").fetchone()[0]))
    assert first["is_read"] is None


def test_search_like_wildcards_are_literal(loaded):
    assert tools.search_emails(loaded, None, from_="%")["total"] == 0


def test_paging(loaded):
    r1 = tools.search_emails(loaded, None, limit=2)
    assert r1["total"] == 4 and r1["next_offset"] == 2
    r2 = tools.search_emails(loaded, None, limit=2, offset=2)
    assert "next_offset" not in r2
    assert {x["id"] for x in r1["results"]}.isdisjoint({x["id"] for x in r2["results"]})


def test_list_recent_newest_first(loaded):
    dates = [r["date"] for r in tools.list_recent(loaded, limit=10)["results"]]
    assert dates == sorted(dates, reverse=True)


def test_get_email_body_paging(archive):
    with archive.transaction():
        pk = archive.upsert(MessageRecord(source="t", source_key="x", body_text="a" * 250 + "b" * 250)).pk
    first = tools.get_email(archive, str(pk), max_chars=300)
    assert first["truncated"] and first["next_offset"] == 300 and first["body_length"] == 500
    rest = tools.get_email(archive, str(pk), offset=first["next_offset"], max_chars=300)
    assert not rest["truncated"] and rest["body"] == "b" * 200


def test_get_email_unknown(loaded):
    with pytest.raises(tools.ToolInputError):
        tools.get_email(loaded, "999999")


def test_get_thread_by_headers(loaded):
    t = tools.get_thread(loaded, "alpha-2@example.net")
    assert t["thread_size"] == 2
    assert [m["subject"] for m in t["messages"]] == ["Quarterly budget review", "RE: Quarterly budget review"]
    t2 = tools.get_thread(loaded, "alpha-1@example.org")
    assert t2["thread_size"] == 2


def test_get_thread_subject_fallback(archive):
    from datetime import datetime, timezone

    with archive.transaction():
        a = archive.upsert(MessageRecord(source="t", source_key="1", subject="Room booking",
                                         date=datetime(2026, 2, 1, tzinfo=timezone.utc))).pk
        archive.upsert(MessageRecord(source="t", source_key="2", subject="AW: Room booking",
                                     date=datetime(2026, 2, 2, tzinfo=timezone.utc)))
        archive.upsert(MessageRecord(source="t", source_key="3", subject="Room booking",
                                     date=datetime(2020, 1, 1, tzinfo=timezone.utc)))
    t = tools.get_thread(archive, str(a))
    assert t["matched_by"] == "subject" and t["thread_size"] == 2


def test_normalize_subject():
    assert normalize_subject("RE: Fwd: AW: Hello  world") == "hello world"
    assert normalize_subject("Re[2]: x") == "x"


def test_dedup_hash_fallback(archive):
    from datetime import datetime, timezone

    d = datetime(2026, 3, 1, 9, 0, tzinfo=timezone.utc)
    with archive.transaction():
        r1 = archive.upsert(MessageRecord(source="a", source_key="1", subject="S", from_addr="X@EXAMPLE.org", date=d))
        r2 = archive.upsert(MessageRecord(source="b", source_key="9", subject="S", from_addr="x@example.org", date=d,
                                          body_text="filled later"))
    assert r1.inserted and not r2.inserted and r1.pk == r2.pk
    assert tools.get_email(archive, str(r1.pk))["body"] == "filled later"


def test_list_folders_and_status(loaded):
    folders = {f["folder"]: f["messages"] for f in tools.list_folders(loaded)["folders"]}
    assert folders == {"Inbox": 2, "Inbox/Projects": 1, "Sent Items": 1}
    st = tools.archive_status(loaded)
    cov = {c["source"]: c for c in st["coverage_by_source"]}
    assert cov["legacy"]["n"] == 5
    assert st["last_sync_by_source"][0]["status"] == "ok"


def test_build_mailto():
    url = tools.build_mailto(["a@example.org", "b@example.org"], cc="c@example.org", subject="Hi & bye",
                             body="Line 1\nŘádek 2")
    parts = urlsplit(url)
    assert parts.scheme == "mailto" and unquote(parts.path) == "a@example.org,b@example.org"
    q = parse_qs(parts.query)
    assert q["subject"] == ["Hi & bye"] and q["cc"] == ["c@example.org"]
    assert q["body"] == ["Line 1\r\nŘádek 2"]


def test_build_mailto_rejects_header_injection():
    with pytest.raises(tools.ToolInputError):
        tools.build_mailto("a@example.org\r\nBcc: x@example.org")
    with pytest.raises(tools.ToolInputError):
        tools.build_mailto("not-an-address")


def test_create_draft_uses_opener_and_never_sends():
    opened = []
    res = tools.create_draft(["a@example.org"], subject="S", body="B", opener=opened.append)
    assert res["opened"] and opened[0].startswith("mailto:a@example.org?")
    with pytest.raises(tools.ToolInputError):
        tools.create_draft(["a@example.org"], body="x" * 40000, opener=opened.append)


def test_open_in_outlook_targets_outlook_and_falls_back(monkeypatch):
    monkeypatch.setattr(tools.sys, "platform", "darwin")  # the macOS `open` route, whatever runs the tests
    calls = []

    def run(cmd, **kw):
        calls.append(cmd)
        if "-b" in cmd and fail:
            raise tools.subprocess.CalledProcessError(1, cmd)

    monkeypatch.setattr(tools.subprocess, "run", run)
    fail = False
    assert tools._open_in_outlook("mailto:a@example.org") == "Outlook"
    assert calls == [["open", "-b", "com.microsoft.Outlook", "mailto:a@example.org"]]
    calls.clear()
    fail = True
    assert tools._open_in_outlook("mailto:a@example.org") == "the default mail app"
    assert calls[-1] == ["open", "mailto:a@example.org"]


def test_windows_opens_drafts_with_the_default_handler(monkeypatch, tmp_path):
    monkeypatch.setattr(tools.sys, "platform", "win32")
    started, ran = [], []
    monkeypatch.setattr(tools.os, "startfile", started.append, raising=False)
    monkeypatch.setattr(tools.subprocess, "run", lambda cmd, **kw: ran.append(cmd))
    assert tools._open_in_outlook("mailto:a@example.org") == "the default mail app"
    assert started == ["mailto:a@example.org"]

    # With a file to attach: no AppleScript on Windows, so a mailto: draft opens and the file is shown in Explorer.
    pdf = tmp_path / "a.pdf"
    pdf.write_bytes(b"%PDF-1.4 x")
    out = tools.create_draft(["b@example.org"], subject="Hi", body="x", attachments=[str(pdf)])
    assert out["route"] == "mailto" and out["attachments_in_draft"] is False
    assert "not available on Windows" in out["fallback_reason"] and "File Explorer" in out["note"]
    assert started[-1].startswith("mailto:b@example.org") and ran == [["explorer", f"/select,{pdf}"]]


def _stub_draft(tmp_path, **kwargs):
    pdf = tmp_path / "a.pdf"
    pdf.write_bytes(b"%PDF-1.4 x")
    calls = {"opened": [], "revealed": [], "script": []}

    def scripter(args):
        calls["script"].append(args)
        return kwargs.get("in_draft", 1)

    def failing(args):
        raise tools.DraftScriptError("Outlook said no")

    res = tools.create_draft(["a@example.org"], cc=["c@example.org"], subject="S\nT", body="B", attachments=[str(pdf)],
                             opener=calls["opened"].append, revealer=calls["revealed"].append,
                             scripter=failing if kwargs.get("fail") else scripter)
    return res, calls, pdf


def test_create_draft_attaches_through_applescript(tmp_path):
    res, calls, pdf = _stub_draft(tmp_path)
    assert res["route"] == "applescript" and res["attachments_in_draft"] is True
    assert res["attachments"] == [{"path": str(pdf), "name": "a.pdf", "size_bytes": 10}]
    assert calls["script"][0] == ["S T", "B", "1", "1", "0", "a@example.org", "c@example.org", str(pdf)]
    assert not calls["opened"] and not calls["revealed"]


def test_create_draft_falls_back_honestly_when_script_fails(tmp_path):
    res, calls, pdf = _stub_draft(tmp_path, fail=True)
    assert res["route"] == "mailto" and res["attachments_in_draft"] is False
    assert "WITHOUT the attachments" in res["note"] and res["fallback_reason"] == "Outlook said no"
    assert calls["opened"][0].startswith("mailto:") and calls["revealed"] == [str(pdf)]


def test_create_draft_reports_a_partly_attached_draft(tmp_path):
    res, calls, pdf = _stub_draft(tmp_path, in_draft=0)
    assert res["attachments_in_draft"] is False and "holds 0 of 1" in res["note"]
    assert calls["revealed"] == [str(pdf)]


@pytest.mark.parametrize("path", ["relative.pdf", "/no/such/file.pdf", "/tmp"])
def test_create_draft_rejects_bad_attachment_paths(path):
    def forbidden(_):
        raise AssertionError("must not open a draft")

    with pytest.raises(tools.ToolInputError):
        tools.create_draft(["a@example.org"], attachments=[path], opener=forbidden, scripter=forbidden)


def test_draft_script_never_sends():
    assert not re.search(r"\bsend\b", tools.DRAFT_SCRIPT, re.I)


def test_create_draft_without_attachments_stays_on_mailto():
    opened = []
    res = tools.create_draft(["a@example.org"], subject="S", opener=opened.append)
    assert res["route"] == "mailto" and "attachments" not in res and len(opened) == 1


def _make_preview(archive, pk):
    archive.conn.execute("UPDATE messages SET first_source = 'hxstore', body_html = NULL WHERE id = ?", (pk,))
    archive.conn.commit()


def test_preview_only_message_is_marked_everywhere(loaded):
    pk = tools.list_recent(loaded)["results"][0]["id"]
    _make_preview(loaded, pk)
    assert next(r for r in tools.list_recent(loaded)["results"] if r["id"] == pk)["preview_only"] is True
    email = tools.get_email(loaded, str(pk))
    assert email["preview_only"] is True and "open the message in Outlook" in email["preview_note"]
    thread = tools.get_thread(loaded, str(pk))
    assert next(m for m in thread["messages"] if m["id"] == pk)["preview_only"] is True


def test_full_messages_are_not_marked_as_previews(loaded):
    pk = tools.list_recent(loaded)["results"][0]["id"]
    assert "preview_only" not in tools.get_email(loaded, str(pk))
    loaded.conn.execute("UPDATE messages SET first_source = 'hxstore', body_html = '<p>x</p>' WHERE id = ?", (pk,))
    loaded.conn.commit()
    assert "preview_only" not in tools.get_email(loaded, str(pk))


def _reply_fixture(archive, **fields):
    archive.conn.execute("INSERT OR IGNORE INTO accounts(name) VALUES ('me@uni.example.edu')")
    pk = tools.list_recent(archive)["results"][0]["id"]
    values = {"from_name": "Ann", "from_addr": "ann@example.org", "subject": "Plans", "body_text": "line one\nline two",
              "to_json": '["Me <ME@uni.example.edu>", "Bob <bob@example.org>"]', "cc_json": '["Cy <cy@example.org>"]', **fields}
    cols = ", ".join(f"{k} = ?" for k in values)
    archive.conn.execute(f"UPDATE messages SET {cols} WHERE id = ?", [*values.values(), pk])
    archive.conn.commit()
    return str(pk)


def _reply(archive, pk, **kwargs):
    calls = []

    def scripter(args):
        calls.append(args)
        return 0

    return tools.create_reply_draft(archive, pk, "My answer", scripter=scripter, **kwargs), calls[0]


def test_reply_goes_to_the_sender_with_quote_and_re(loaded):
    res, args = _reply(loaded, _reply_fixture(loaded))
    assert args[0] == "Re: Plans" and args[2:6] == ["1", "0", "0", "ann@example.org"]
    assert args[1].startswith("My answer\n\nOn ") and "> line one\n> line two" in args[1]
    assert res["route"] == "applescript" and res["in_thread"] is False and "not a reply linked" in res["note"]


def test_reply_all_leaves_out_my_own_address(loaded):
    res, _ = _reply(loaded, _reply_fixture(loaded), reply_all=True)
    assert res["to"] == ["ann@example.org", "bob@example.org"] and res["cc"] == ["cy@example.org"]


def test_replying_to_my_own_message_goes_to_its_recipients(loaded):
    res, _ = _reply(loaded, _reply_fixture(loaded, from_addr="me@uni.example.edu"))
    assert res["to"] == ["bob@example.org"]


def test_reply_keeps_an_existing_prefix_and_can_skip_the_quote(loaded):
    _, args = _reply(loaded, _reply_fixture(loaded, subject="RE: Plans"), include_quote=False)
    assert args[0] == "RE: Plans" and args[1] == "My answer"


def test_reply_says_when_only_a_preview_was_quoted(loaded):
    pk = _reply_fixture(loaded)
    loaded.conn.execute("UPDATE messages SET first_source = 'hxstore', body_html = NULL WHERE id = ?", (int(pk),))
    assert "Only a preview" in _reply(loaded, pk)[0]["note"]


def test_reply_fallback_without_files_does_not_mention_attachments(loaded):
    def failing(_):
        raise tools.DraftScriptError("no")

    opened = []
    res = tools.create_reply_draft(loaded, _reply_fixture(loaded), "x", scripter=failing, opener=opened.append)
    assert res["route"] == "mailto" and opened and "WITHOUT" not in res["note"]
