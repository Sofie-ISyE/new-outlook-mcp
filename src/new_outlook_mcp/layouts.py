"""Learn a changed HxStore layout on this Mac, so an Outlook update does not stop the sync.

When Outlook changes the size of a record class, the importer used to stop until someone updated
`importers/hxformat.py`. Now it first tries to learn the new layout itself:

1. `layoutprobe` tries every place each field could have moved to and scores each place against what
   the archive imported before the update. Right after an update the cache still holds hundreds of
   messages the archive knows, so this answer key is almost always there.
2. Fields the archive cannot place (flags that are never set, fields with no check) are placed from
   **fingerprints**: per byte and per bit, how often each bit is set across all records of a class.
   One is saved after every successful sync. Updates insert a few bytes (or bits) at one point and move
   everything after it, so the bytes around a field look the same before and after, only shifted.
3. A field that neither places with confidence is **not read** (its offset is None) instead of guessed.
   The sync goes on without it, and `new-outlook doctor` lists it.
4. The learned layout is checked by decoding the copy and comparing it with the archive. Only if
   subjects, dates and folders agree is it saved (`learned-layouts.json`) and used.

Learned layouts live on this Mac only. The probe report holds the proposal for `hxformat.py`, so the
code can catch up. `new-outlook layouts forget <build>` drops a learned layout. Nothing here stores
mail content: fingerprints are bit frequencies per offset, the reports offsets and counts.
"""

from __future__ import annotations

import base64
import collections
import copy
import json
import logging
import os
import sqlite3
import time
from collections.abc import Mapping
from dataclasses import dataclass, field
from pathlib import Path

from . import paths
from .importers import hxformat as hx

log = logging.getLogger(__name__)

LEARNED_FILE = "learned-layouts.json"
FINGERPRINT_FILE = "layout-fingerprints.json"
MIN_FINGERPRINT_OBJECTS = 20
WINDOW_BYTES = 12  # bytes compared on each side of a field
WINDOW_BITS = 48
MAX_DISTANCE = 0.04  # mean difference in bit frequency at the winning place
MIN_MARGIN = 0.04  # and the next place must be at least this much worse
VERIFY_MIN = 20  # archived messages the learned layout must be checked against
VERIFY_SHARE = 0.9

#: Fields a learned layout must read, or it is not used. The rest may be left unread.
CORE_FIELDS = {
    hx.C_MESSAGE: ("key", "subject", "received", "folder_ref", "from_addr"),
    hx.C_FOLDER: ("name",),
    hx.C_ACCOUNT: ("smtp",),
    hx.C_ATTACHMENT: ("message_ref", "name"),
    hx.C_RECIPIENT: ("name", "addr"),
    hx.C_EVENT: ("uid", "subject", "start", "end", "calendar"),
    hx.C_MAIL_ACCOUNT: ("account",),
}
#: Classes where at least one of these must be read.
ANY_OF = {hx.C_BODY: ("html", "html_full", "file")}

_loaded: Path | None = None


def enabled() -> bool:
    return os.environ.get("NEW_OUTLOOK_LEARN_LAYOUTS", "1") not in ("0", "false", "no")


def _key(cls: int, fs: int) -> str:
    return f"{cls:#x}:{fs:#x}"


def _unkey(k: str) -> tuple[int, int]:
    c, fs = k.split(":")
    return int(c, 16), int(fs, 16)


# -------------------------------------------------------------------------------- fingerprints

@dataclass
class Fingerprint:
    objects: int
    freq: list[tuple[float, ...]]  # per byte of the fixed region: how often each of its 8 bits is set

    def bits(self) -> list[float]:
        return [f for byte in self.freq for f in byte]

    def encode(self) -> dict:
        q = bytes(round(f * 255) for byte in self.freq for f in byte)
        return {"objects": self.objects, "bits": base64.b64encode(q).decode()}

    @classmethod
    def decode(cls, d: Mapping) -> Fingerprint:
        q = base64.b64decode(d["bits"])
        return cls(d["objects"], [tuple(v / 255 for v in q[i:i + 8]) for i in range(0, len(q), 8)])


def fingerprint(objs: Mapping[int, Mapping[int, list[hx.Obj]]], cls: int, fs: int) -> Fingerprint | None:
    """Bit frequencies over the newest copy of every object of `cls` with this size."""
    rows = []
    for copies in objs.get(cls, {}).values():
        same = [o for o in copies if o.fs == fs]
        if same:
            rows.append(max(same, key=lambda o: (o.stamp, o.block)).raw[:fs])
    if len(rows) < MIN_FINGERPRINT_OBJECTS:
        return None
    n, freq = len(rows), []
    for column in zip(*rows):
        counts = collections.Counter(column)
        freq.append(tuple(sum(v for k, v in counts.items() if k >> b & 1) / n for b in range(8)))
    return Fingerprint(n, freq)


def fingerprints_path() -> Path:
    return paths.app_dir() / FINGERPRINT_FILE


def load_fingerprints() -> dict[tuple[int, int], Fingerprint]:
    try:
        raw = json.loads(fingerprints_path().read_text())
    except (OSError, ValueError):
        return {}
    return {_unkey(k): Fingerprint.decode(v) for k, v in raw.items() if k.count(":") == 1}


def save_fingerprints(objs: Mapping[int, Mapping[int, list[hx.Obj]]]) -> int:
    """Record the fingerprint of every known layout in this store; returns how many were saved."""
    p = fingerprints_path()
    try:
        raw = json.loads(p.read_text())
    except (OSError, ValueError):
        raw = {}
    saved = 0
    for cls, sizes in hx.EXPECTED_FS.items():
        present = {o.fs for copies in objs.get(cls, {}).values() for o in copies}
        for fs in present & set(sizes):
            fp = fingerprint(objs, cls, fs)
            if fp is not None:
                raw[_key(cls, fs)] = fp.encode() | {"updated": time.strftime("%Y-%m-%d")}
                saved += 1
    if saved:
        p.parent.mkdir(parents=True, exist_ok=True)
        tmp = p.with_suffix(".tmp")
        tmp.write_text(json.dumps(raw, indent=1, sort_keys=True) + "\n")
        tmp.replace(p)
    return saved


def _distance(a: list, b: list, i: int, j: int, window: int, step: int) -> float | None:
    """Mean difference between a[i:i+window] and b[j:j+window] (step +1) or the windows ending there (-1)."""
    ds = []
    for k in range(window):
        x, y = i + step * k, j + step * k
        if not (0 <= x < len(a) and 0 <= y < len(b)):
            break
        av, bv = a[x], b[y]
        ds.append(sum(abs(p - q) for p, q in zip(av, bv)) / len(av) if isinstance(av, tuple) else abs(av - bv))
    return sum(ds) / len(ds) if len(ds) >= window // 2 else None


def _place(a: list, b: list, old: int, candidates, window: int) -> tuple[int | None, float, float]:
    """The candidate whose neighbourhood (on the side that moved with it) matches `old`'s best.

    A field moves with the bytes on at least one side of it, so each side is compared on its own
    and the closer side counts. Returns (winner or None, best distance, second-best distance)."""
    scores = []
    for c in candidates:
        sides = [d for d in (_distance(a, b, old, c, window, +1), _distance(a, b, old, c, window, -1)) if d is not None]
        if sides:
            scores.append((min(sides), c))
    if not scores:
        return None, 1.0, 1.0
    scores.sort()
    best, winner = scores[0]
    second = scores[1][0] if len(scores) > 1 else 1.0
    ok = best <= MAX_DISTANCE and second >= best + MIN_MARGIN
    return (winner if ok else None), best, second


def place_field(old_fp: Fingerprint, new_fp: Fingerprint, old: int, candidates) -> tuple[int | None, float, float]:
    return _place(old_fp.freq, new_fp.freq, old, [c for c in candidates if 0 <= c < len(new_fp.freq)], WINDOW_BYTES)


def place_bit(old_fp: Fingerprint, new_fp: Fingerprint, old_byte: int, old_mask: int,
              candidate_bytes) -> tuple[tuple[int, int] | None, float, float]:
    """Place one flag bit; bits inside a flag field can move by a bit or two, not only by whole bytes."""
    a, b = old_fp.bits(), new_fp.bits()
    old_bit = old_byte * 8 + old_mask.bit_length() - 1
    cands = [byte * 8 + k for byte in candidate_bytes if 0 <= byte < len(new_fp.freq) for k in range(8)]
    hit, best, second = _place(a, b, old_bit, cands, WINDOW_BITS)
    return ((hit // 8, 1 << (hit % 8)) if hit is not None else None), best, second


# -------------------------------------------------------------------------------- learned layouts

def learned_path() -> Path:
    return paths.app_dir() / LEARNED_FILE


def read_learned() -> list[dict]:
    try:
        return json.loads(learned_path().read_text()).get("layouts", [])
    except (OSError, ValueError):
        return []


def _write_learned(layouts: list[dict]) -> None:
    p = learned_path()
    p.parent.mkdir(parents=True, exist_ok=True)
    tmp = p.with_suffix(".tmp")
    tmp.write_text(json.dumps({"version": 1, "layouts": layouts}, indent=2) + "\n")
    tmp.replace(p)


def _decode_fields(entry: dict) -> tuple[dict[int, int], dict[tuple[int, int], dict]]:
    sizes = {int(c, 16): int(fs, 16) for c, fs in entry["sizes"].items()}
    fields = {}
    for k, f in entry["fields"].items():
        fields[_unkey(k)] = {name: (tuple(v) if isinstance(v, list) else v) for name, v in f.items()}
    return sizes, fields


def ensure_loaded(force: bool = False) -> list[str]:
    """Register the learned layouts with the decoder (once per process and app folder)."""
    global _loaded
    where = learned_path()
    if _loaded == where and not force:
        return []
    _loaded = where
    names = []
    for entry in read_learned():
        try:
            sizes, fields = _decode_fields(entry)
        except (KeyError, ValueError, TypeError):
            log.warning("ignoring an unreadable learned layout in %s", where)
            continue
        hx.register_layout(entry["build"], sizes, fields)
        names.append(entry["build"])
    return names


def forget(build: str) -> bool:
    layouts = read_learned()
    keep = [e for e in layouts if e.get("build") != build]
    if len(keep) == len(layouts):
        return False
    _write_learned(keep)
    return True


def learned_for(cls: int, fs: int) -> dict | None:
    """The learned layout entry that holds (cls, fs), if the code does not know it."""
    if (cls, fs) in hx.CODE_FIELDS:
        return None
    return next((e for e in read_learned() if _key(cls, fs) in e.get("fields", {})), None)


# -------------------------------------------------------------------------------- learning

@dataclass
class Learned:
    applied: bool
    build: str
    reason: str = ""
    unread: dict[str, list[str]] = field(default_factory=dict)  # class name -> fields not read
    from_fingerprint: dict[str, list[str]] = field(default_factory=dict)
    report_dir: Path | None = None

    def summary(self) -> str:
        parts = []
        if self.from_fingerprint:
            parts.append("placed from fingerprints: " + "; ".join(f"{c} {', '.join(f)}" for c, f in self.from_fingerprint.items()))
        if self.unread:
            parts.append("not read until they can be placed: " + "; ".join(f"{c} {', '.join(f)}" for c, f in self.unread.items()))
        return ". ".join(parts)


def _layout_from_report(rep) -> tuple[dict[int, int], dict[tuple[int, int], dict], dict, dict, list[str]]:
    """New sizes and field offsets from a probe report; fields it could not place become None."""
    from . import layoutprobe

    sizes, fields, unread, fingerprinted, missing = {}, {}, {}, {}, []
    for c in rep.classes:
        sizes[c.cls] = c.new_fs
        old = layoutprobe.reference_fields(c.cls, c.old_fs)
        new: dict = {name: None for name in old}
        name_of = layoutprobe._cname(c.cls)
        byte_owner: dict[str, tuple[int, int]] = {}
        for f in c.findings:
            if f.status not in layoutprobe.PLACED:
                continue
            if f.field == "strings":
                new["strings"] = tuple(f.derived)  # type: ignore[attr-defined]
            elif " / " in f.field:
                byte_field, bit_field = f.field.split(" / ")
                if byte_field in byte_owner and byte_owner[byte_field][0] != f.new:
                    # Two bits of one flag byte placed in different bytes: keep the better-supported one.
                    if f.matched <= byte_owner[byte_field][1]:
                        continue
                    for other in [k for k, v in new.items() if k.endswith("_bit") and hx.BIT_BYTES.get(k, "flags") == byte_field]:
                        new[other] = None
                new[byte_field], new[bit_field] = f.new, f.bit
                byte_owner[byte_field] = (f.new, f.matched)
            else:
                new[f.field] = f.new
            if f.status == "fingerprint":
                fingerprinted.setdefault(name_of, []).append(f.field)
        # A bit is read only together with its byte.
        for k in [k for k in new if k.endswith("_bit")]:
            if new.get(hx.BIT_BYTES.get(k, "flags")) is None:
                new[k] = None
        holes = sorted(k for k, v in new.items() if v is None)
        if holes:
            unread[name_of] = holes
        need = CORE_FIELDS.get(c.cls, ())
        missing += [f"{name_of} {k}" for k in need if new.get(k) is None]
        if c.cls in ANY_OF and all(new.get(k) is None for k in ANY_OF[c.cls]):
            missing.append(f"{name_of} {' or '.join(ANY_OF[c.cls])}")
        fields[(c.cls, c.new_fs)] = new
    return sizes, fields, unread, fingerprinted, missing


def _verify(hxd: Path, archive_db: Path) -> str | None:
    """Decode the copy with the new layout and compare it with the archive. None if it agrees."""
    store = hx.Store(hxd)
    conn = sqlite3.connect(f"file:{archive_db}?mode=ro", uri=True)
    try:
        keys = {r[0]: r[1] for r in conn.execute(
            "SELECT source_key, message_pk FROM message_sources WHERE source = 'hxstore'")}
        n = subj = date = folder = 0
        for m in hx.iter_messages(store):
            pk = keys.get(m.key)
            if pk is None:
                continue
            row = conn.execute("SELECT subject, date_ts, first_source FROM messages WHERE id = ?", (pk,)).fetchone()
            if not row or row[2] != "hxstore":
                continue
            n += 1
            subj += (m.subject or "") == (row[0] or "")
            when = m.date_received or m.date_sent
            date += row[1] is None or (when is not None and abs(when.timestamp() - row[1]) < 86400)
            folder += bool(m.folder or m.folder_type)
        events = {r[0]: r[1] for r in conn.execute(
            "SELECT uid, start_ts FROM events WHERE first_source = 'hxstore' AND uid IS NOT NULL")}
    finally:
        conn.close()
    if n < VERIFY_MIN:
        return f"only {n} archived messages to check the new layout against (need {VERIFY_MIN})"
    for what, ok in (("subjects", subj), ("dates", date), ("folders", folder)):
        if ok < VERIFY_SHARE * n:
            return f"decoded {what} agree with the archive for only {ok} of {n} messages"
    ev = [(e, events[e.uid]) for e in hx.iter_events(store) if e.uid in events]
    if len(ev) >= VERIFY_MIN:
        good = sum(1 for e, start in ev if start is None or (e.start and abs(e.start.timestamp() - start) < 120))
        if good < VERIFY_SHARE * len(ev):
            return f"decoded event times agree with the archive for only {good} of {len(ev)} events"
    return None


def learn(hxd: Path, archive_db: Path, *, outlook_version: str | None = None) -> Learned:
    """Learn the layout of the copy at `hxd`, check it, and use it if it holds up."""
    from . import layoutprobe

    build = f"{outlook_version or 'unknown'} (learned {time.strftime('%Y-%m-%d')})"
    objs, _ = layoutprobe.load_objects(hxd)
    rep = layoutprobe.probe_objects(objs, archive_db, outlook_version=outlook_version,
                                    fingerprints=load_fingerprints())
    report_dir = layoutprobe.save(rep)
    if not rep.classes:
        return Learned(False, build, "no class changed size", report_dir=report_dir)
    sizes, fields, unread, fingerprinted, missing = _layout_from_report(rep)
    if missing:
        return Learned(False, build, "could not place " + ", ".join(missing), unread, fingerprinted, report_dir)
    saved = (copy.deepcopy(hx.BUILDS), copy.deepcopy(hx.FIELDS), dict(hx.EXPECTED_FS))
    hx.register_layout(build, sizes, fields)
    try:
        problem = _verify(hxd, archive_db)
    except Exception as exc:  # a layout that cannot even decode the copy is not used
        problem = f"decoding with the new layout failed: {type(exc).__name__}: {exc}"
    if problem:
        hx.BUILDS.clear(), hx.BUILDS.update(saved[0])
        hx.FIELDS.clear(), hx.FIELDS.update(saved[1])
        hx.EXPECTED_FS.clear(), hx.EXPECTED_FS.update(saved[2])
        return Learned(False, build, problem, unread, fingerprinted, report_dir)
    entry = {
        "build": build, "outlook_version": outlook_version, "learned": time.strftime("%Y-%m-%dT%H:%M:%S"),
        "signature": rep.signature, "report": str(report_dir),
        "sizes": {f"{c:#x}": f"{fs:#x}" for c, fs in sizes.items()},
        "fields": {_key(*k): {n: (list(v) if isinstance(v, tuple) else v) for n, v in f.items()} for k, f in fields.items()},
        "unread": unread, "from_fingerprint": fingerprinted,
    }
    _write_learned([e for e in read_learned() if e.get("signature") != rep.signature] + [entry])
    (report_dir / "learned.txt").write_text(
        f"Learned and in use as {build}.\n" + (Learned(True, build, "", unread, fingerprinted).summary() or
                                               "Every field was placed.") + "\n")
    log.info("learned HxStore layout %s (%s)", build, rep.signature)
    return Learned(True, build, "", unread, fingerprinted, report_dir)
