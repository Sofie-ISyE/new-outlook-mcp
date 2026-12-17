"""Learning a changed cache layout during sync, reading layouts that leave fields out, fingerprints."""

from __future__ import annotations

import json

import pytest

from hxsynth import mailbox, write_store
from new_outlook_mcp import cli, doctor, layoutprobe, layouts
from new_outlook_mcp.importers import hxformat as hx
from new_outlook_mcp.sync import sync


@pytest.fixture
def before_16_118(monkeypatch):
    """The decoder as it was before 16.118 was added to the code."""
    builds = {k: v for k, v in hx.BUILDS.items() if k != "16.118"}
    expected = {c: tuple(sorted({b[c] for b in builds.values()})) for c in hx.EXPECTED_FS}
    fields = {k: dict(v) for k, v in hx.FIELDS.items() if k[1] in expected.get(k[0], ())}
    monkeypatch.setattr(hx, "BUILDS", builds)
    monkeypatch.setattr(hx, "EXPECTED_FS", expected)
    monkeypatch.setattr(hx, "FIELDS", fields)
    monkeypatch.setattr(hx, "CODE_FIELDS", frozenset(fields))
    monkeypatch.setattr(hx, "CODE_BUILDS", tuple(builds))
    monkeypatch.setattr(layoutprobe, "MIN_EVIDENCE", 1)
    monkeypatch.setattr(layouts, "VERIFY_MIN", 1)
    monkeypatch.setattr(layouts, "_loaded", None)
    return hx.FS_16_118


_REAL_FIELDS = {k: dict(v) for k, v in hx.FIELDS.items()}


def test_learning_refuses_a_layout_it_cannot_check(archive, tmp_path, before_16_118, monkeypatch):
    monkeypatch.setattr(layouts, "VERIFY_MIN", 10_000)
    old, new = _old_and_new(tmp_path)
    assert sync(archive, ["hxstore"], source_paths={"hxstore": old}, snapshot_base=tmp_path / "s1")[0].status == "ok"
    res = sync(archive, ["hxstore"], source_paths={"hxstore": new}, snapshot_base=tmp_path / "s2")[0]
    assert res.status == "error" and "layout changed" in res.message
    assert "did not work: only" in res.message
    assert layouts.read_learned() == []
    assert (hx.C_MESSAGE, 0x610) not in hx.FIELDS


def test_learning_can_be_switched_off(archive, tmp_path, before_16_118, monkeypatch):
    monkeypatch.setenv("NEW_OUTLOOK_LEARN_LAYOUTS", "0")
    old, new = _old_and_new(tmp_path)
    sync(archive, ["hxstore"], source_paths={"hxstore": old}, snapshot_base=tmp_path / "s1")
    res = sync(archive, ["hxstore"], source_paths={"hxstore": new}, snapshot_base=tmp_path / "s2")[0]
    assert res.status == "error" and "did not work" not in res.message
    assert layouts.read_learned() == []


def _old_and_new(tmp_path):
    """A 16.115 store and the same mailbox as 16.118, written with the real offsets of each."""
    old = tmp_path / "old" / "Main Profile"
    new = tmp_path / "new" / "Main Profile"
    old.mkdir(parents=True)
    new.mkdir(parents=True)
    saved = hx.FIELDS
    hx.FIELDS = _REAL_FIELDS  # the writer needs the real 16.118 offsets
    try:
        write_store(old / "HxStore.hxd", mailbox(old, sizes=hx.FS_16_115))
        write_store(new / "HxStore.hxd", mailbox(new, sizes=hx.FS_16_118))
    finally:
        hx.FIELDS = saved
    return old / "HxStore.hxd", new / "HxStore.hxd"


def test_sync_learns_16_118_from_16_115(archive, tmp_path, before_16_118, monkeypatch):
    old, new = _old_and_new(tmp_path)
    assert sync(archive, ["hxstore"], source_paths={"hxstore": old}, snapshot_base=tmp_path / "s1")[0].status == "ok"
    res = sync(archive, ["hxstore"], source_paths={"hxstore": new}, snapshot_base=tmp_path / "s2")[0]
    assert res.status == "warning", res
    assert "learned from the archive" in res.message and "layout changed" not in res.message
    learned = layouts.read_learned()
    assert len(learned) == 1 and learned[0]["sizes"]["0xc9"] == "0x610"
    real = _REAL_FIELDS
    for key in ((hx.C_MESSAGE, 0x610), (hx.C_BODY, 0x762), (hx.C_ATTACHMENT, 0x326), (hx.C_FOLDER, 0x514)):
        for name in layouts.CORE_FIELDS.get(key[0], ()):
            assert hx.FIELDS[key][name] == real[key][name], (key, name)
    assert hx.FIELDS[(hx.C_BODY, 0x762)]["html"] == real[(hx.C_BODY, 0x762)]["html"]
    # A new process reads the saved layout; the next sync is plain ok.
    monkeypatch.setattr(layouts, "_loaded", None)
    again = sync(archive, ["hxstore"], source_paths={"hxstore": new}, snapshot_base=tmp_path / "s3")[0]
    assert again.status == "ok", again


def test_layout_that_leaves_a_field_out_reads_it_as_unknown(tmp_path, monkeypatch):
    p = tmp_path / "Main Profile"
    p.mkdir()
    write_store(p / "HxStore.hxd", mailbox(p, sizes=hx.FS_16_118))
    fields = {k: dict(v) for k, v in hx.FIELDS.items()}
    for name in ("flag_status", "has_attachment_bit", "state", "categories"):
        fields[(hx.C_MESSAGE, 0x610)][name] = None
    fields[(hx.C_ATTACHMENT, 0x326)]["inline"] = None
    monkeypatch.setattr(hx, "FIELDS", fields)
    msgs = {m.local_id: m for m in hx.iter_messages(hx.Store(p / "HxStore.hxd"))}
    m = msgs[0x5001]
    assert m.subject and m.flag_status is None and m.has_attachment is None and m.is_read is None
    assert m.importance == "high" and m.categories == []
    assert {a.name for a in m.attachments} >= {"agenda.pdf"}
    assert hx.unknown_fields(hx.C_MESSAGE, 0x610) == ["categories", "flag_status", "has_attachment_bit", "state"]


def test_fingerprint_places_a_field_that_moved_with_its_neighbours():
    old = layouts.Fingerprint(100, [((i * 37 % 11) / 10,) * 8 for i in range(200)])
    shifted = [(0.0,) * 8] * 3 + old.freq[:120] + [(0.5,) * 8] + old.freq[120:]
    new = layouts.Fingerprint(100, shifted)
    assert layouts.place_field(old, new, 50, range(48, 56))[0] == 53  # before the insertion: +3
    assert layouts.place_field(old, new, 150, range(148, 158))[0] == 154  # after it: +4
    flat = layouts.Fingerprint(100, [(0.0,) * 8] * 200)
    assert layouts.place_field(flat, flat, 50, range(48, 56))[0] is None  # all zero: no clear place


def test_fingerprint_places_a_bit_that_moved_inside_its_byte():
    bits = [((i * 7919) % 97) / 97 for i in range(800)]
    old = layouts.Fingerprint(100, [tuple(bits[i:i + 8]) for i in range(0, 800, 8)])
    moved = bits[:400] + [0.0] + bits[400:-1]  # one bit inserted at bit 400 (byte 50)
    new = layouts.Fingerprint(100, [tuple(moved[i:i + 8]) for i in range(0, 800, 8)])
    assert layouts.place_bit(old, new, 60, 0x40, range(58, 63))[0] == (60, 0x80)


def test_fingerprints_hold_no_mail_and_round_trip(tmp_path):
    p = tmp_path / "Main Profile"
    p.mkdir()
    write_store(p / "HxStore.hxd", mailbox(p, sizes=hx.FS_16_118))
    objs, _ = layoutprobe.load_objects(p / "HxStore.hxd")
    layouts.MIN_FINGERPRINT_OBJECTS, saved = 1, layouts.MIN_FINGERPRINT_OBJECTS
    try:
        assert layouts.save_fingerprints(objs) > 0
    finally:
        layouts.MIN_FINGERPRINT_OBJECTS = saved
    text = layouts.fingerprints_path().read_text()
    for secret in ("Workshop", "hana@example.org", "agenda"):
        assert secret not in text
    fps = layouts.load_fingerprints()
    key = (hx.C_MESSAGE, hx.FS_16_118[hx.C_MESSAGE])
    assert key in fps and len(fps[key].freq) == key[1]


def test_layouts_command_lists_and_forgets(archive, tmp_path, before_16_118, capsys):
    old, new = _old_and_new(tmp_path)
    sync(archive, ["hxstore"], source_paths={"hxstore": old}, snapshot_base=tmp_path / "s1")
    sync(archive, ["hxstore"], source_paths={"hxstore": new}, snapshot_base=tmp_path / "s2")
    build = layouts.read_learned()[0]["build"]
    assert cli.main(["layouts"]) == 0
    assert build in capsys.readouterr().out
    assert cli.main(["layouts", "forget", build]) == 0
    assert layouts.read_learned() == []
    assert cli.main(["layouts", "forget", "nope"]) == 1


def test_doctor_reports_a_learned_layout(archive, tmp_path, before_16_118):
    old, new = _old_and_new(tmp_path)
    sync(archive, ["hxstore"], source_paths={"hxstore": old}, snapshot_base=tmp_path / "s1")
    sync(archive, ["hxstore"], source_paths={"hxstore": new}, snapshot_base=tmp_path / "s2")
    c = doctor.check_learned({(hx.C_MESSAGE, 0x610), (hx.C_FOLDER, 0x514)})
    assert c is not None and c.name == "hxstore_learned" and "learned on this Mac" in c.detail
    assert doctor.check_learned({(hx.C_MESSAGE, 0x60F)}) is None
    json.dumps(doctor.report([c]))
