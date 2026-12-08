"""New Outlook for Windows importer.

New Outlook for Windows is Outlook on the web (OWA) in an Edge WebView. Its offline copy of the
mailbox is Chromium IndexedDB:

    %LOCALAPPDATA%\\Microsoft\\Olk\\EBWebView\\<profile>\\IndexedDB\\
        https_outlook.office.com_0.indexeddb.leveldb     (or https_outlook.cloud.microsoft_0...)
        https_outlook.office.com_0.indexeddb.blob        (large values)

Inside, each signed-in mailbox has a database named `owa-offline-data-<uuid>` with object stores
`folders`, `messages` (list view), `messageBodies` (full item), `calendars` and `events`. Values are
Exchange Web Services JSON, so the field names are EWS names (ItemId.Id, InternetMessageId, ...).

`snapshot` copies the LevelDB and blob folders; `iter_records` and `iter_events` read only the copy,
through ccl_chromium_reader. That library has traps, handled in `open_copy` and `as_text`:
  * it returns old and deleted versions of records: only the newest live version per key is kept;
  * text with accents comes back as Latin-1 bytes;
  * it imports zstd at start-up although only browser caches need it;
  * one record it cannot decode must not stop the run.

Attachments are listed but their bytes are not stored locally (OWA fetches them on demand), so
every attachment is marked as not cached. Every run re-reads everything (`incremental = False`):
read state, folder and flags change in place.

Nothing here logs message content or ids: warnings carry counts and exception type names only.
"""

from __future__ import annotations

import collections
import hashlib
import logging
import os
import re
import shutil
import sys
import types
from collections.abc import Iterator
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path

from .. import mime
from ..calendar_store import AttendeeInfo, EventRecord
from ..ics import find_meeting_url
from ..model import AttachmentInfo, MessageRecord, first_plausible, normalize_message_id
from ..snapshot import SnapshotError
from .base import Importer

log = logging.getLogger(__name__)

MAIL_DB_PREFIX = "owa-offline-data"
#: IndexedDB folder of the Outlook web origin. The host moved from outlook.office.com to
#: outlook.cloud.microsoft; any outlook.* host is accepted.
ORIGIN_DIR = re.compile(r"^https?_outlook\.[a-z0-9.-]+_\d+\.indexeddb\.leveldb$", re.IGNORECASE)
STORES = ("folders", "messages", "messageBodies", "calendars", "events")
NOT_STORED_NOTE = "attachments not stored locally (Outlook downloads them on demand)"

_FOLDER_RANK = {"sentitems": 1, "drafts": 2, "deleteditems": 3, "junkemail": 4}
_IMPORTANCE = {"low": "low", "normal": "normal", "high": "high"}
_FLAG = {"notflagged": "none", "flagged": "flagged", "complete": "complete"}
_RESPONSE = {"accept": "accepted", "tentative": "tentative", "decline": "declined",
             "noresponsereceived": "none", "unknown": "none", "organizer": "organizer"}
_BUSY = {"free": "free", "tentative": "tentative", "busy": "busy", "oof": "oof",
         "workingelsewhere": "busy"}


# ------------------------------------------------------------------ value helpers


def as_text(value, depth: int = 0):
    """ccl_chromium_reader returns Latin-1 strings that contain accents as bytes: turn them back into str."""
    if isinstance(value, bytes):
        return value.decode("latin-1")
    if depth < 16:
        if isinstance(value, dict):
            return {as_text(k): as_text(v, depth + 1) for k, v in value.items()}
        if isinstance(value, (list, tuple)):
            return [as_text(v, depth + 1) for v in value]
    return value


def _empty(v) -> bool:
    return v is None or v == "" or v == [] or v == {} or type(v).__name__ == "_Undefined"


def get(value, *path):
    for key in path:
        if not isinstance(value, dict):
            return None
        value = value.get(key)
    return None if _empty(value) else value


def first(value, *names):
    """First non-empty field among `names`. EWS JSON mixes ItemId and itemId spellings."""
    for name in names:
        for spelling in (name, name[0].lower() + name[1:]):
            v = get(value, spelling)
            if v is not None:
                return v
    return None


def ident(value) -> str | None:
    if isinstance(value, dict):
        value = first(value, "Id")
    return value if isinstance(value, str) and value else None


def text(value) -> str | None:
    return value.strip() or None if isinstance(value, str) else None


def when(value) -> datetime | None:
    """EWS date strings ("2026-01-02T03:04:05+01:00", "...Z", sometimes with fractions) to aware UTC."""
    if isinstance(value, dict):
        value = first(value, "DateTime")
    if isinstance(value, str):
        try:
            value = datetime.fromisoformat(re.sub(r"\.\d+", "", value.strip()).replace("Z", "+00:00"))
        except ValueError:
            return None
    if not isinstance(value, datetime):
        return None
    return (value if value.tzinfo else value.replace(tzinfo=timezone.utc)).astimezone(timezone.utc)


def _day(value) -> datetime | None:
    """All-day events: the calendar day as written, at midnight UTC (see EventRecord)."""
    if isinstance(value, dict):
        value = first(value, "DateTime")
    if isinstance(value, str) and re.match(r"\d{4}-\d{2}-\d{2}", value):
        try:
            return datetime.fromisoformat(value[:10]).replace(tzinfo=timezone.utc)
        except ValueError:
            return None
    return when(value)


def mailbox(value) -> tuple[str | None, str | None]:
    """(name, address) of an EWS SingleRecipient / Attendee: {"Mailbox": {"Name", "EmailAddress"}}."""
    box = first(value, "Mailbox") if isinstance(value, dict) else None
    box = box if isinstance(box, dict) else value
    if not isinstance(box, dict):
        return None, None
    return text(first(box, "Name")), text(first(box, "EmailAddress", "SmtpEmailAddress"))


def _people(value) -> list[str]:
    out = []
    for item in value if isinstance(value, list) else []:
        s = mime.format_address(*mailbox(item))
        if s:
            out.append(s)
    return out


def _key(prefix: str, raw: str) -> str:
    """Stable source key that does not expose Exchange item ids in logs or the sync table."""
    return prefix + hashlib.sha256(raw.encode("utf-8")).hexdigest()[:32]


def _body(item: dict, *names: str) -> tuple[str | None, str | None]:
    """(html, text) from the first EWS body field that has a value."""
    for name in names:
        b = first(item, name)
        if isinstance(b, dict):
            value = first(b, "Value")
            if isinstance(value, str) and value.strip():
                if str(first(b, "BodyType") or "").lower() == "html":
                    return value, mime.html_to_text(value)
                return None, value
        elif isinstance(b, str) and b.strip():
            return None, b
    return None, None


# ------------------------------------------------------------------ reading IndexedDB


def open_copy(leveldb: Path, blobs: Path | None):
    """Open a copied IndexedDB folder, keeping only the newest live version of each record."""
    # The library imports zstd at start-up but needs it only for browser caches. Stub it if missing.
    try:
        import zstd  # noqa: F401
    except ImportError:
        sys.modules.setdefault("zstd", types.ModuleType("zstd"))
    from ccl_chromium_reader import ccl_chromium_indexeddb as idb
    from ccl_chromium_reader.storage_formats import ccl_leveldb

    db = idb.IndexedDb(leveldb, blobs)
    newest: dict = {}
    for rec in db._fetched_records:
        old = newest.get(rec.user_key)
        if old is None or rec.seq > old.seq:
            newest[rec.user_key] = rec
    db._fetched_records = [r for r in newest.values() if r.state == ccl_leveldb.KeyState.Live]

    original = db.read_record_precursor

    def tolerant(*args, **kwargs):
        try:
            return original(*args, **kwargs)
        except Exception:
            return None

    db.read_record_precursor = tolerant
    return idb, db


@dataclass
class Mailbox:
    """The stores of one owa-offline-data database, decoded."""

    stores: dict[str, list[dict]] = field(default_factory=dict)
    unreadable: int = 0


def read_mailboxes(leveldb: Path, blobs: Path | None) -> Iterator[Mailbox]:
    idb, db = open_copy(leveldb, blobs)
    try:
        for db_id in db.global_metadata.db_ids:
            if not str(db_id.name).startswith(MAIL_DB_PREFIX):
                continue
            number = db_id.dbid_no
            top = db.get_database_metadata(number, idb.DatabaseMetadataType.MaximumObjectStoreId) or 0
            box = Mailbox()
            for store_id in range(1, top + 1):
                name = db.get_object_store_metadata(number, store_id, idb.ObjectStoreMetadataType.StoreName)
                if name not in STORES:
                    continue
                prefix = idb.IndexedDb.make_prefix(number, store_id, 1)
                total = sum(1 for r in db._fetched_records if r.user_key.startswith(prefix))
                values = []
                for r in db.iterate_records(number, store_id, bad_deserializer_data_handler=lambda *_: None):
                    if isinstance(r.value, dict):
                        values.append(as_text(r.value))
                box.stores[name] = values
                box.unreadable += max(0, total - len(values))
            yield box
    finally:
        db.close()


# ------------------------------------------------------------------ importer


def _copy_tree(src: Path, dst: Path) -> tuple[int, int]:
    """Copy a folder that Outlook may be writing to. Returns (files copied, files that failed)."""
    files = failed = 0
    for root, _dirs, names in os.walk(src):
        target = dst / Path(root).relative_to(src)
        target.mkdir(parents=True, exist_ok=True)
        for name in names:
            if name == "LOCK":  # LevelDB's lock file: held open by Outlook, and not data
                continue
            try:
                shutil.copyfile(Path(root) / name, target / name)
                files += 1
            except OSError:
                failed += 1
    return files, failed


class OwaImporter(Importer):
    """New Outlook for Windows (OWA offline IndexedDB)."""

    name = "owa"
    expect_events = True
    incremental = False

    def __init__(self, source_path: Path):
        super().__init__(source_path)
        self._copies: list[tuple[Path, Path | None]] = []
        self._boxes: list[Mailbox] | None = None
        self._accounts: dict[str, str] = {}
        self._fallback_account: str | None = None

    # ---------------------------------------------------------------- source

    def databases(self) -> list[Path]:
        """The IndexedDB folders of Outlook's web origin, in every WebView profile."""
        root = self.source_path / "EBWebView"
        if not root.is_dir():
            return []
        return sorted(p for p in root.glob("*/IndexedDB/*.indexeddb.leveldb")
                      if p.is_dir() and ORIGIN_DIR.match(p.name))

    def available(self) -> bool:
        return bool(self.databases())

    def snapshot(self, dest: Path) -> Path:
        found = self.databases()
        if not found:
            raise SnapshotError(f"no New Outlook offline data under {self.source_path}")
        self._copies, self._boxes = [], None
        copied = failed = 0
        for n, leveldb in enumerate(found, 1):
            blobs = leveldb.with_name(leveldb.name[: -len(".leveldb")] + ".blob")
            target = dest / f"db{n}"
            c, f = _copy_tree(leveldb, target / "leveldb")
            copied, failed = copied + c, failed + f
            blob_copy = None
            if blobs.is_dir():
                c, f = _copy_tree(blobs, target / "blob")
                copied, failed = copied + c, failed + f
                blob_copy = target / "blob"
            self._copies.append((target / "leveldb", blob_copy))
        self.details.update(databases=len(found), files_copied=copied, files_failed=failed)
        if failed:
            self.stats.warnings.append(f"{failed} files could not be copied (Outlook was writing); "
                                       "some recent changes may be missing until the next sync")
        return dest

    def _mailboxes(self) -> list[Mailbox]:
        if self._boxes is None:
            boxes = []
            for leveldb, blobs in self._copies:
                try:
                    boxes.extend(read_mailboxes(leveldb, blobs))
                except Exception as exc:  # one unreadable database must not hide the others
                    self.stats.errors += 1
                    self.stats.warnings.append(f"a database copy could not be read ({type(exc).__name__})")
            unreadable = sum(b.unreadable for b in boxes)
            if unreadable:
                self.stats.count("records that could not be decoded", unreadable)
            self.details["mailboxes"] = len(boxes)
            self._boxes = boxes
        return self._boxes

    # ------------------------------------------------------------------ mail

    @staticmethod
    def _folder_accounts(box: Mailbox) -> dict[str, str]:
        """Folder id -> the mailbox address it belongs to."""
        out = {}
        for f in box.stores.get("folders", []):
            fid = ident(first(f, "id", "FolderId"))
            addr = text(get(f, "mailboxInfo", "mailboxSmtpAddress"))
            if fid and addr:
                out[fid] = addr
        return out

    @staticmethod
    def _folders(box: Mailbox) -> dict[str, tuple[str | None, str | None]]:
        """Folder id -> (path, distinguished type). Paths are display names joined by '/', below the root."""
        raw = {}
        for f in box.stores.get("folders", []):
            fid = ident(first(f, "id", "FolderId"))
            if fid:
                raw[fid] = f
        out: dict[str, tuple[str | None, str | None]] = {}
        for fid, f in raw.items():
            names, cur, seen = [], f, set()
            while cur is not None and len(names) < 20:
                kind = text(first(cur, "distinguishedFolderType"))
                if kind and kind.lower() == "msgfolderroot":
                    break
                name = text(first(cur, "displayName", "DisplayName"))
                if name:
                    names.append(name)
                parent = ident(first(cur, "parentFolderId", "ParentFolderId"))
                if not parent or parent in seen:
                    break
                seen.add(parent)
                cur = raw.get(parent)
            kind = text(first(f, "distinguishedFolderType"))
            out[fid] = ("/".join(reversed(names)) or None, kind.lower() if kind else None)
        return out

    def iter_records(self, snapshot: Path, *, skip_keys: set[str]) -> Iterator[MessageRecord]:
        if not self._copies:
            raise SnapshotError("snapshot() must run before iter_records()")
        records: list[tuple[MessageRecord, str | None]] = []
        for box in self._mailboxes():
            folders = self._folders(box)
            accounts = self._folder_accounts(box)
            # A database holds one mailbox: its most common address is the fallback account.
            fallback = collections.Counter(accounts.values()).most_common(1)
            self._fallback_account = fallback[0][0] if fallback else None
            self._accounts = accounts
            bodies = {}
            for b in box.stores.get("messageBodies", []):
                bid = ident(first(b, "ItemId"))
                if bid:
                    bodies[bid] = b
            listed = set()
            for m in box.stores.get("messages", []):
                mid = ident(first(m, "ItemId"))
                if not mid:
                    self.stats.count("messages without an item id skipped")
                    continue
                listed.add(mid)
                records.append(self._safe_record(m, bodies.get(mid), folders, mid))
            # A body whose list entry is gone (still cached, not in the list view) is still mail.
            for bid, b in bodies.items():
                if bid not in listed:
                    records.append(self._safe_record({}, b, folders, bid))
        records = [r for r in records if r is not None]

        # One Message-ID can be in two folders (mail to yourself) or two mailboxes. The archive keeps
        # one row; every copy reports the received copy's folder, and unread if any copy is unread.
        unread: set[str] = set()
        home: dict[str, tuple[MessageRecord, str | None]] = {}
        for rec, kind in records:
            if not rec.message_id:
                continue
            key = normalize_message_id(rec.message_id)
            if rec.is_read is False:
                unread.add(key)
            if key not in home or _FOLDER_RANK.get(kind or "", 0) < _FOLDER_RANK.get(home[key][1] or "", 0):
                home[key] = (rec, kind)
        for rec, _kind in records:
            self.stats.seen += 1
            if rec.source_key in skip_keys:
                self.stats.skipped += 1
                continue
            if rec.message_id:
                key = normalize_message_id(rec.message_id)
                if key in unread:
                    rec.is_read = False
                h = home[key][0]
                if h is not rec and h.account == rec.account:
                    rec.folder = h.folder
                    rec.flag_status, rec.categories = h.flag_status, h.categories
            yield rec

    def _safe_record(self, m: dict, body: dict | None, folders: dict, item_id: str):
        try:
            return self._record(m, body, folders, item_id)
        except Exception as exc:
            self.stats.errors += 1
            log.warning("owa: one message could not be converted (%s)", type(exc).__name__)
            return None

    def _record(self, m: dict, body: dict | None, folders: dict,
                item_id: str) -> tuple[MessageRecord, str | None]:
        b = body or {}
        both = (b, m)

        def pick(*names):
            for src in both:
                v = first(src, *names)
                if v is not None:
                    return v
            return None

        rec = MessageRecord(source="owa", source_key=_key("msg:", item_id))
        rec.message_id = text(first(b, "InternetMessageId"))
        rec.subject = text(pick("Subject"))
        rec.from_name, rec.from_addr = mailbox(pick("From"))
        sender = mailbox(pick("Sender"))
        if sender[1] and sender[1].lower() != (rec.from_addr or "").lower():
            rec.sender_name, rec.sender_addr = sender
        rec.to = _people(first(b, "ToRecipients"))
        rec.cc = _people(first(b, "CcRecipients"))
        rec.bcc = _people(first(b, "BccRecipients"))
        rec.date = first_plausible(when(pick("DateTimeReceived")), when(pick("DateTimeSent")),
                                   when(pick("DateTimeCreated")), when(pick("LastModifiedTime")))
        folder_id = ident(pick("ParentFolderId"))
        path, kind = folders.get(folder_id, (None, None)) if folder_id else (None, None)
        if folder_id and folder_id not in folders:
            self.stats.count("messages in a folder that is not cached")
        rec.folder = path or kind
        rec.account = (text(get(m, "ItemId", "mailboxInfo", "mailboxSmtpAddress"))
                       or self._accounts.get(folder_id or "") or self._fallback_account)
        conv = ident(pick("ConversationId"))
        rec.conversation_id = conv
        html, plain = _body(b, "NormalizedBody", "UniqueBody", "Body")
        if html:
            rec.body_html, rec.body_text = html, plain
        elif plain:
            rec.body_text = plain
        else:
            preview = text(pick("Preview"))
            if preview:
                rec.body_text = preview
                self.stats.count("messages with preview text only")
        if body is None:
            self.stats.count("messages without a cached body")
        read = pick("IsRead")
        rec.is_read = read if isinstance(read, bool) else None
        imp = pick("Importance")
        rec.importance = _IMPORTANCE.get(str(imp).lower()) if imp is not None else None
        flag = get(b, "Flag", "FlagStatus") or get(m, "Flag", "FlagStatus")
        rec.flag_status = _FLAG.get(str(flag).lower()) if flag is not None else None
        cats = first(m, "Categories")
        if cats is None:
            cats = first(b, "Categories")
        rec.categories = [c for c in cats if isinstance(c, str)] if isinstance(cats, list) else []
        size = pick("Size")
        rec.size = size if isinstance(size, int) else None
        has = pick("HasAttachments")
        rec.has_attachment = has if isinstance(has, bool) else None
        for a in first(b, "Attachments") or []:
            if not isinstance(a, dict):
                continue
            asize = first(a, "Size")
            rec.attachments.append(AttachmentInfo(
                filename=text(first(a, "Name")), content_type=text(first(a, "ContentType")),
                size=asize if isinstance(asize, int) else None, content_id=text(first(a, "ContentId")),
                is_inline=first(a, "IsInline") is True, local_path=None, storage=None))
            self.stats.count(NOT_STORED_NOTE)
        if any(not a.is_inline for a in rec.attachments):
            rec.has_attachment = True
        return rec, kind

    # -------------------------------------------------------------- calendar

    def iter_events(self, snapshot: Path) -> Iterator[EventRecord]:
        if not self._copies:
            return
        for box in self._mailboxes():
            calendars, default = {}, set()
            for c in box.stores.get("calendars", []):
                name = text(first(c, "CalendarName"))
                for fid in (ident(first(c, "FolderId")), ident(get(c, "calendarId", "id"))):
                    if fid and name:
                        calendars[fid] = name
                    if fid and first(c, "IsDefaultCalendar") is True:
                        default.add(fid)
            # The same meeting can sit in the user's own calendar and in a shared one, with one UID: the archive
            # keeps one row and the last copy stored wins. Store the default calendar's copy last, so its
            # subject and calendar are the ones kept (a shared calendar may show a different title).
            events = sorted(box.stores.get("events", []),
                            key=lambda e: ident(first(e, "ParentFolderId")) in default)
            for e in events:
                kind = str(first(e, "CalendarItemType") or "").lower()
                if kind == "recurringmaster":
                    # The offline store holds the occurrences themselves; the master would duplicate the first.
                    self.stats.count("recurring series masters skipped (their occurrences are imported)")
                    continue
                item_id = ident(first(e, "ItemId"))
                if not item_id:
                    self.stats.count("events without an item id skipped")
                    continue
                try:
                    yield self._event(e, item_id, kind, calendars)
                except Exception as exc:
                    self.stats.errors += 1
                    log.warning("owa: one event could not be converted (%s)", type(exc).__name__)

    def _event(self, e: dict, item_id: str, kind: str, calendars: dict) -> EventRecord:
        rec = EventRecord(source="owa", source_key=_key("event:", item_id))
        rec.uid = text(first(e, "UID"))
        rec.subject = text(first(e, "Subject"))
        rec.all_day = first(e, "IsAllDayEvent") is True
        conv = _day if rec.all_day else when
        rec.start = conv(first(e, "Start"))
        rec.end = conv(first(e, "End")) or rec.start
        rec.tzid = text(first(e, "StartTimeZoneId"))
        rec.is_cancelled = first(e, "IsCancelled") is True
        loc = first(e, "Location")
        rec.location = text(first(loc, "DisplayName")) if isinstance(loc, dict) else text(loc)
        if not rec.location:
            locs = first(e, "Locations")
            if isinstance(locs, list) and locs and isinstance(locs[0], dict):
                rec.location = text(first(locs[0], "DisplayName"))
        rec.organizer_name, rec.organizer_addr = mailbox(first(e, "Organizer"))
        for field_name, role in (("RequiredAttendees", "required"), ("OptionalAttendees", "optional"),
                                 ("Resources", "resource")):
            for a in first(e, field_name) or []:
                name, addr = mailbox(a)
                if not (name or addr):
                    continue
                resp = first(a, "ResponseType") if isinstance(a, dict) else None
                rec.attendees.append(AttendeeInfo(name=name, addr=addr, role=role,
                                                  response=_RESPONSE.get(str(resp).lower()) if resp else None))
        _html, plain = _body(e, "Body", "UniqueBody")
        rec.body_text = plain or text(first(e, "Preview"))
        url = text(first(e, "OnlineMeetingJoinUrl")) or text(get(e, "OnlineMeeting", "joinUrl"))
        rec.online_meeting_url = url or find_meeting_url(rec.location, rec.body_text)
        resp = first(e, "ResponseType")
        rec.my_response = _RESPONSE.get(str(resp).lower()) if resp else None
        busy = first(e, "FreeBusyType", "IntendedFreeBusyStatus")
        rec.busy_status = _BUSY.get(str(busy).lower()) if busy else None
        rec.calendar = calendars.get(ident(first(e, "ParentFolderId")) or "")
        rec.account = text(get(e, "ItemId", "mailboxInfo", "mailboxSmtpAddress"))
        if kind in ("occurrence", "exception") and rec.start:
            # One row per occurrence, keyed by its start, so occurrences of one series (same UID) stay apart.
            rec.recurrence_id = rec.start.date().isoformat() if rec.all_day else rec.start.isoformat()
        return rec
