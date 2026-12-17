"""New Outlook live cache (HxStore.hxd) importer.

Reads a *copy* of HxStore.hxd (made by `snapshot`) with `hxformat`. Bodies that
are too large for the store and attachment files live under the profile's
Files/ folder. Those are read in place, read-only, and never copied into
Outlook's folders. See docs/hxstore-notes.md for the format and what is
verified.
"""

from __future__ import annotations

import gzip
import logging
import shutil
import time
from collections.abc import Iterator
from pathlib import Path

from .. import mime, orphans
from ..calendar_store import AttendeeInfo, EventRecord
from ..ics import find_meeting_url
from ..model import AttachmentInfo, MessageRecord, first_plausible, normalize_message_id
from ..snapshot import SnapshotError
from . import hxformat
from .base import Importer
from .hxformat import HxStoreFormatError  # noqa: F401  (re-exported)

log = logging.getLogger(__name__)

MAX_BODY_FILE = 50 * 1024 * 1024
HFL_NAME = "hxcore.hfl"
#: A quiet store has about 0.1% torn/stale blocks. Copy again once when more than
#: MAX_FAILED_RATIO and at least MIN_FAILED_BLOCKS blocks fail.
MAX_FAILED_RATIO = 0.02
MIN_FAILED_BLOCKS = 5
COPY_ATTEMPTS = 2
#: Every event the server has stored carries a global object id in this form as its UID.
SERVER_UID_PREFIX = "040000008200E00074C5B7101A82E008"
RETRY_DELAY = 2.0


def _too_torn(b: hxformat.BlockStats) -> bool:
    return b.failed >= MIN_FAILED_BLOCKS and b.failed_ratio > MAX_FAILED_RATIO


#: When one Message-ID has copies in several folders, the archive shows the first of these.
_SECONDARY_FOLDERS = {"sentitems": 1, "drafts": 2, "deleteditems": 3}


def _folder_rank(m: hxformat.HxMessage) -> tuple[int, int]:
    return _SECONDARY_FOLDERS.get(m.folder_type or "", 0), m.local_id


def _fmt(name: str | None, addr: str | None) -> str | None:
    s = mime.format_address(name, addr)
    return s or None


class HxStoreImporter(Importer):
    name = "hxstore"
    expect_events = True
    incremental = False  # a live cache: re-read so folder moves and new downloads are picked up

    def __init__(self, source_path: Path, *, profile_dir: Path | None = None, index_orphans: bool = True,
                 include_small_images: bool = False, learn_layouts: bool | None = None):
        super().__init__(source_path)
        from .. import layouts

        layouts.ensure_loaded()
        #: Learn a changed cache layout from the archive instead of stopping (see layouts.py).
        self.learn_layouts = layouts.enabled() if learn_layouts is None else learn_layouts
        #: Fields the current layout does not read, by name (filled once the store is open).
        self.unread_fields: set[str] = set()
        #: Index files in Files/ that no record references (see orphans.py).
        self.index_orphans = index_orphans
        self.include_small_images = include_small_images
        #: Resolved paths of files that a message or attachment record points to.
        self.linked_files: set[str] = set()
        # "~" in HxStore file references means the profile folder that holds HxStore.hxd.
        self.profile_dir = Path(profile_dir) if profile_dir else self.source_path.parent
        self._store: hxformat.Store | None = None

    def available(self) -> bool:
        return self.source_path.is_file()

    def snapshot(self, dest: Path) -> Path:
        """Copy HxStore.hxd (+ hxcore.hfl) while Outlook may be running, then decode the copy.

        The scheduled sync cannot quit Outlook, so the copy may catch blocks mid-write.
        Such blocks fail their CRCs and are skipped; most objects exist in several
        copies, so older intact versions fill in. If more than MAX_FAILED_RATIO of the
        blocks fail, the copy is taken once more and the better of the two is used.
        """
        if not self.available():
            raise SnapshotError(f"HxStore not found: {self.source_path}")
        best: tuple[hxformat.Store, Path] | None = None
        for attempt in range(1, COPY_ATTEMPTS + 1):
            target = dest / f"attempt{attempt}"
            target.mkdir(parents=True, exist_ok=True)
            hxd = target / self.source_path.name
            shutil.copy2(self.source_path, hxd)
            hfl = self.source_path.with_name(HFL_NAME)
            if hfl.exists():
                shutil.copy2(hfl, target / HFL_NAME)
            try:
                store = hxformat.Store(hxd)  # raises on unknown version or changed layout
            except hxformat.HxStoreLayoutError as exc:
                store = self._learn_layout(hxd, exc)
            self.details["copy_attempts"] = attempt
            if best is None or store.blocks.failed_ratio < best[0].blocks.failed_ratio:
                best = (store, hxd)
            if not _too_torn(store.blocks):
                break
            log.warning("HxStore copy %d: %d of %d blocks failed; copying again", attempt,
                        store.blocks.failed, store.blocks.found)
            time.sleep(RETRY_DELAY)
        store, hxd = best
        b = store.blocks
        if _too_torn(b):
            self.stats.warnings.append(
                f"{b.failed} of {b.found} HxStore blocks failed CRC/LZ4 even after a second copy "
                "(Outlook was writing heavily); some recent changes may be missing until the next sync")
        self._store = store
        self._note_unread_fields(store)
        self._save_fingerprints(store)
        self.details.update({
            "store_version": store.version,
            "blocks_found": b.found, "blocks_ok": b.valid, "blocks_crc_failed": b.crc_failed,
            "blocks_decode_failed": b.decode_failed,
            "hxcore_hfl_copied": (hxd.parent / HFL_NAME).exists(),
            "objects": store.object_counts(),
        })
        return hxd

    # ---------------------------------------------------------------- layouts

    def _learn_layout(self, hxd: Path, exc: hxformat.HxStoreLayoutError) -> hxformat.Store:
        """Outlook changed a record layout: learn it from the archive, or stop as before."""
        from .. import layouts
        from ..doctor import outlook_version

        archive = getattr(self, "archive", None)
        if not self.learn_layouts or archive is None or getattr(archive, "path", None) is None:
            raise exc
        try:
            got = layouts.learn(hxd, Path(archive.path), outlook_version=outlook_version())
        except Exception as e:  # noqa: BLE001  learning must never hide the original error
            log.exception("learning the HxStore layout failed")
            raise hxformat.HxStoreLayoutError(exc.mismatches, learn_failed=f"{type(e).__name__}: {e}") from exc
        if not got.applied:
            raise hxformat.HxStoreLayoutError(exc.mismatches, learn_failed=got.reason) from exc
        note = got.summary()
        self.stats.warnings.append(
            f"Outlook changed how it stores mail; the new record layout was learned from the archive and is in use"
            f" ({got.build}). " + (note + ". " if note else "") + f"Report: {got.report_dir}")
        self.details["learned_layout"] = got.build
        return hxformat.Store(hxd)

    def _note_unread_fields(self, store: hxformat.Store) -> None:
        sizes = {(c, o.fs) for c, ids in store.by_class.items() for copies in ids.values() for o in copies[:1]}
        self.unread_fields = {f for c, fs in sizes for f in hxformat.unknown_fields(c, fs)}
        if self.unread_fields:
            self.details["unread_fields"] = sorted(self.unread_fields)

    def _save_fingerprints(self, store: hxformat.Store) -> None:
        from .. import layouts

        try:
            layouts.save_fingerprints(store.by_class)
        except OSError as e:
            log.warning("could not save layout fingerprints: %s", e)

    # ---------------------------------------------------------------- helpers

    def _store_for(self, snapshot: Path) -> hxformat.Store:
        if self._store is None or self._store.path != snapshot:
            self._store = hxformat.Store(snapshot)
        return self._store

    def resolve_ref(self, ref: str | None) -> Path | None:
        """'~/Files/S0/...' -> absolute path inside the profile folder, or None if outside/missing."""
        if not ref or not ref.startswith("~/"):
            return None
        root = self.profile_dir.resolve()
        p = (root / ref[2:]).resolve()
        try:
            p.relative_to(root)
        except ValueError:
            return None
        return p

    def _body_from_file(self, ref: str | None) -> str | None:
        p = self.resolve_ref(ref)
        if p is None or not p.is_file() or p.stat().st_size > MAX_BODY_FILE:
            return None
        data = p.read_bytes()
        try:
            data = gzip.decompress(data)
        except (OSError, EOFError):
            pass  # not gzip after all: use as is
        return data.decode("utf-8", errors="replace")

    # ---------------------------------------------------------------- mail

    def iter_records(self, snapshot: Path, *, skip_keys: set[str]) -> Iterator[MessageRecord]:
        store = self._store_for(snapshot)
        messages = list(hxformat.iter_messages(store))
        # One Message-ID can sit in two folders (mail to yourself: Inbox and Sent Items), and the archive
        # keeps one row for both. Every copy then reports the same live state, so the row does not
        # depend on the order of the copies: unread while any copy is unread (the Sent Items copy is
        # always read), and the folder, flag and categories of the received copy.
        unread: set[str] = set()
        home: dict[str, hxformat.HxMessage] = {}
        for m in messages:
            if not m.message_id:
                continue
            mid = normalize_message_id(m.message_id)
            if not m.is_read:
                unread.add(mid)
            if mid not in home or _folder_rank(m) < _folder_rank(home[mid]):
                home[mid] = m
        for m in messages:
            self.stats.seen += 1
            if m.key in skip_keys:
                self.stats.skipped += 1
                continue
            try:
                rec = self._record(m)
                if m.message_id:
                    mid = normalize_message_id(m.message_id)
                    if mid in unread:
                        rec.is_read = False
                    h = home[mid]
                    if h is not m and h.account == m.account:
                        rec.folder = h.folder or h.folder_type
                        rec.flag_status, rec.flag_due, rec.flag_completed = h.flag_status, h.flag_due, h.flag_completed
                        rec.categories = h.categories
                yield rec
            except Exception as exc:
                self.stats.errors += 1
                log.warning("hxstore message %s failed: %s", m.local_id, exc)

    def _record(self, m: hxformat.HxMessage) -> MessageRecord:
        rec = MessageRecord(source="hxstore", source_key=m.key)
        rec.message_id = m.message_id
        rec.subject = m.subject
        rec.from_name, rec.from_addr = m.from_name, m.from_addr
        if m.sender_addr and m.sender_addr.lower() != (m.from_addr or "").lower():
            rec.sender_name, rec.sender_addr = m.sender_name, m.sender_addr
        rec.to = [s for s in (_fmt(n, a) for n, a in m.to) if s]
        rec.cc = [s for s in (_fmt(n, a) for n, a in m.cc) if s]
        rec.bcc = [s for s in (_fmt(n, a) for n, a in m.bcc) if s]
        # 2032-01-02 is a "no date" sentinel on some drafts and deleted items.
        rec.date = first_plausible(m.date_received, m.date_sent, m.last_modified)
        rec.folder = m.folder or m.folder_type
        rec.account = m.account
        rec.in_reply_to = m.in_reply_to
        html = m.body_html
        if m.body_file_ref:
            body_path = self.resolve_ref(m.body_file_ref)
            if body_path is not None:
                self.linked_files.add(str(body_path))
        if not html and m.body_file_ref:
            html = self._body_from_file(m.body_file_ref)
            if html is None:
                self.stats.count("large bodies not cached locally")
        if html:
            rec.body_html = html
            rec.body_text = mime.html_to_text(html)
        elif m.preview:
            rec.body_text = m.preview
            self.stats.count("messages with preview text only")
        rec.has_attachment = bool(m.has_attachment)
        rec.is_read = m.is_read
        rec.importance = m.importance
        rec.flag_status, rec.flag_due, rec.flag_completed = m.flag_status, m.flag_due, m.flag_completed
        rec.categories = m.categories
        if m.categories is None:
            self.stats.count("messages with an unreadable category list")
        if (m.importance is None and "importance" not in self.unread_fields) or (
                m.flag_status is None and "flag_status" not in self.unread_fields):
            self.stats.count("messages with an unknown importance or flag code")
        for a in m.attachments:
            path = self.resolve_ref(a.file_ref)
            if path is not None:
                self.linked_files.add(str(path))
            cached = path is not None and path.is_file()
            rec.attachments.append(AttachmentInfo(
                filename=a.name, content_type=a.content_type, size=a.size, content_id=a.content_id,
                is_inline=a.is_inline, local_path=str(path) if cached else None,
                storage="file" if cached else None,
            ))
            if not cached:
                self.stats.count("attachments not cached locally")
        if any(not a.is_inline for a in rec.attachments):
            rec.has_attachment = True
        return rec

    # --------------------------------------------------------------- files

    def finish_files(self, archive) -> dict | None:
        """Index orphan files in Files/ once all messages are stored (their ids and bodies are needed)."""
        if not self.index_orphans:
            return None
        counts = orphans.index_files(archive, self.profile_dir, self.linked_files,
                                     include_small_images=self.include_small_images)
        if counts is None:
            return None
        self.details["files"] = counts
        for key, label in (("attachment_orphans", "orphan attachment files"), ("body_orphans", "orphan body files"),
                           ("body_linked_back", "orphan bodies matched to messages"),
                           ("bodies_upgraded", "preview-only messages upgraded from orphan bodies")):
            if counts.get(key):
                self.stats.count(label, counts[key])
        return counts

    # ------------------------------------------------------------ calendar

    def iter_events(self, snapshot: Path) -> Iterator[EventRecord]:
        store = self._store_for(snapshot)
        for e in hxformat.iter_events(store):
            if not e.uid and not e.subject:
                # Seen on 16.113.4: stub objects without strings, some typed as series masters.
                self.stats.count("empty event stubs skipped")
                continue
            if e.uid and not e.uid.upper().startswith(SERVER_UID_PREFIX):
                # A new event keeps the UID it was created with until the server has stored it. Outlook then
                # replaces the object (new id, server UID), so importing this one would leave a duplicate.
                self.stats.count("events not yet stored on the server skipped (imported on a later sync)")
                continue
            if e.recurrence_unparsed:
                self.stats.count("recurring series with an unknown pattern (first occurrence only)")
            try:
                yield self._event(e)
            except Exception as exc:
                self.stats.errors += 1
                log.warning("hxstore event %s failed: %s", e.local_id, exc)

    def _event(self, e: hxformat.HxEvent) -> EventRecord:
        rec = EventRecord(source="hxstore", source_key=f"event:{e.local_id:x}")
        rec.uid = e.uid
        rec.subject = e.subject
        rec.start, rec.end = e.start, e.end or e.start
        rec.tzid = e.tz
        rec.all_day = e.all_day
        rec.is_cancelled = e.is_cancelled
        rec.location = e.location
        rec.organizer_name, rec.organizer_addr = e.organizer_name, e.organizer_addr
        rec.attendees = [AttendeeInfo(name=a["name"], addr=a["addr"], response=a["response"],
                                      role="optional" if a["optional"] else "required") for a in e.attendees]
        if e.body_html:
            rec.body_text = mime.html_to_text(e.body_html)
        elif e.preview:
            rec.body_text = e.preview
        rec.online_meeting_url = e.online_meeting_url or find_meeting_url(e.location, rec.body_text)
        rec.rrule = e.rrule
        if e.rrule:
            day = (lambda t: t.date().isoformat()) if e.all_day else (lambda t: t.isoformat())
            rec.exdates = [day(t) for t in e.deleted_occurrences]
            if e.changed_occurrences:
                # Where a changed occurrence went is not in the event object, so it stays at its original time.
                self.stats.count("moved or edited occurrences shown at their original time", len(e.changed_occurrences))
        rec.my_response = e.my_response
        rec.busy_status = e.show_as
        rec.calendar = e.calendar
        rec.account = e.account
        if e.event_type in ("occurrence", "exception") and e.start:
            # Not seen in the sample: assume the stored start is the original occurrence start.
            rec.recurrence_id = e.start.date().isoformat() if e.all_day else e.start.isoformat()
        return rec
