"""Tool implementations. Plain functions over an Archive, so they are easy to test.

`server.py` exposes them over MCP.
"""

from __future__ import annotations

import json
import os
import re
import sqlite3
import subprocess
import sys
import time
from collections.abc import Callable
from datetime import date, datetime, timedelta, timezone
from pathlib import Path
from urllib.parse import quote

from . import attachments as att_mod
from . import config, privacy
from .db import Archive, normalize_subject
from .model import normalize_message_id

MAX_LIMIT = 200
DEFAULT_BODY_CHARS = 8000
MAX_MAILTO_LENGTH = 30000
DEFAULT_STALE_HOURS = 6.0


class ToolInputError(ValueError):
    pass


# ----------------------------------------------------------------- helpers

def _parse_date(value: str | None, *, end: bool = False) -> int | None:
    """Parse YYYY-MM-DD or an ISO datetime into unix seconds (UTC).

    A bare date used as an upper bound is inclusive (it means end of that day).
    """
    if not value:
        return None
    value = value.strip()
    try:
        if re.fullmatch(r"\d{4}-\d{2}-\d{2}", value):
            d = date.fromisoformat(value)
            dt = datetime(d.year, d.month, d.day, tzinfo=timezone.utc)
            if end:
                dt += timedelta(days=1)
            return int(dt.timestamp()) - (1 if end else 0)
        dt = datetime.fromisoformat(value.replace("Z", "+00:00"))
    except ValueError as exc:
        raise ToolInputError(f"invalid date {value!r}; use YYYY-MM-DD or ISO 8601") from exc
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    return int(dt.timestamp())


def _clamp_limit(limit: int) -> int:
    return max(1, min(int(limit), MAX_LIMIT))


def _like(value: str) -> str:
    return "%" + value.replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_") + "%"


def _fts_fallback(query: str) -> str:
    tokens = re.findall(r"\w[\w.@'-]*", query, flags=re.UNICODE)
    return " ".join('"' + t.replace('"', '""') + '"' for t in tokens)


def _addr(name: str | None, addr: str | None) -> str:
    if name and addr and name.lower() != addr.lower():
        return f"{name} <{addr}>"
    return addr or name or ""


PREVIEW_NOTE = ("Only a short preview of this message is on this Mac. For the full text, open the message "
                "in Outlook so it downloads, then run sync_now.")


#: Sources that mirror the live mailbox (as opposed to the frozen legacy archive and ICS feeds).
LIVE_SOURCES = ("hxstore", "owa")


def live_source() -> str:
    """The live mail source of this platform: New Outlook's cache on a Mac, its offline store on Windows."""
    return "owa" if sys.platform == "win32" else "hxstore"


def _preview_only(row: sqlite3.Row) -> bool:
    """New Outlook stores full bodies as HTML, so a message first seen in its cache without HTML is a preview."""
    return row["first_source"] in LIVE_SOURCES and not row["body_html"]


def _summary(row: sqlite3.Row, snippet: str | None = None) -> dict:
    to = json.loads(row["to_json"] or "[]")
    out = {
        "id": row["id"],
        "date": row["date_utc"],
        "from": _addr(row["from_name"], row["from_addr"]),
        "to": to[:5] + ([f"... +{len(to) - 5} more"] if len(to) > 5 else []),
        "subject": row["subject"] or "",
        "folder": row["folder"],
        "account": row["account"],
        "has_attachment": bool(row["has_attachment"]),
    }
    if row["is_read"] is not None:
        out["is_read"] = bool(row["is_read"])
    # Only what stands out, to keep result lists short. get_email has every field.
    if row["flag_status"] in ("flagged", "complete"):
        out["flag"] = row["flag_status"]
    if row["importance"] in ("low", "high"):
        out["importance"] = row["importance"]
    cats = json.loads(row["categories_json"] or "[]")
    if cats:
        out["categories"] = cats
    if snippet is not None:
        out["snippet"] = snippet
    else:
        body = row["body_text"] or ""
        out["snippet"] = re.sub(r"\s+", " ", body[:240]).strip()
    if _preview_only(row):
        out["preview_only"] = True
    return out


_BASE_SELECT = """
SELECT m.*, f.name AS folder, a.name AS account
FROM messages m
LEFT JOIN folders f ON f.id = m.folder_id
LEFT JOIN accounts a ON a.id = m.account_id
"""


def _resolve_id(archive: Archive, email_id: str | int) -> sqlite3.Row:
    """Find a message by archive id or Message-ID. Messages hidden by a privacy rule count as not found."""
    conn = archive.conn
    row = None
    s = str(email_id).strip()
    vis, vparams = privacy.message_visible(conn)
    if s.isdigit():
        row = conn.execute(_BASE_SELECT + f" WHERE m.id = ? AND {vis}", (int(s), *vparams)).fetchone()
    if row is None and s:
        row = conn.execute(_BASE_SELECT + f" WHERE m.message_id = ? AND {vis}",
                           (normalize_message_id(s), *vparams)).fetchone()
    if row is None:
        raise ToolInputError(f"no email with id {email_id!r}")
    return row


# ------------------------------------------------------------------- tools

def _filter_clauses(
    archive: Archive,
    *,
    from_: str | None = None,
    to: str | None = None,
    folder: str | None = None,
    account: str | None = None,
    date_from: str | None = None,
    date_to: str | None = None,
    has_attachment: bool | None = None,
    attachment_name: str | None = None,
    unread: bool | None = None,
    flagged: bool | None = None,
    importance: str | None = None,
    category: str | None = None,
) -> tuple[list[str], list[object]]:
    """SQL conditions (over messages m, folders f, accounts a) shared by every search mode.

    Always includes the privacy-scope condition, so every caller hides excluded mail.
    """
    where: list[str] = []
    params: list[object] = []
    if attachment_name:
        where.append("EXISTS (SELECT 1 FROM attachments x WHERE x.message_pk = m.id"
                     " AND x.filename LIKE ? ESCAPE '\\')")
        params.append(_like(attachment_name))
    if from_:
        where.append("(m.from_addr LIKE ? ESCAPE '\\' OR m.from_name LIKE ? ESCAPE '\\')")
        params += [_like(from_), _like(from_)]
    if to:
        where.append("(m.to_json LIKE ? ESCAPE '\\' OR m.cc_json LIKE ? ESCAPE '\\' OR m.bcc_json LIKE ? ESCAPE '\\')")
        params += [_like(to)] * 3
    if folder:
        where.append("f.name LIKE ? ESCAPE '\\'")
        params.append(_like(folder))
    if account:
        where.append("a.name LIKE ? ESCAPE '\\'")
        params.append(_like(account))
    lo, hi = _parse_date(date_from), _parse_date(date_to, end=True)
    if lo is not None:
        where.append("m.date_ts >= ?")
        params.append(lo)
    if hi is not None:
        where.append("m.date_ts <= ?")
        params.append(hi)
    if has_attachment is not None:
        where.append("m.has_attachment = ?")
        params.append(int(bool(has_attachment)))
    if unread is not None:
        # Messages whose read state is unknown (NULL) match neither value.
        where.append("m.is_read = ?")
        params.append(int(not unread))
    if flagged is not None:
        # A completed flag counts as not flagged. Unknown (NULL) matches neither value.
        where.append("m.flag_status = 'flagged'" if flagged else "m.flag_status IN ('none', 'complete')")
    if importance:
        if importance not in ("low", "normal", "high"):
            raise ToolInputError("importance must be 'low', 'normal' or 'high'")
        where.append("m.importance = ?")
        params.append(importance)
    if category:
        where.append("EXISTS (SELECT 1 FROM json_each(m.categories_json) c WHERE c.value LIKE ? ESCAPE '\\')")
        params.append(_like(category))
    vis, vparams = privacy.message_visible(archive.conn)
    where.append(vis)
    params += vparams

    return where, params


def stale_after_hours() -> float:
    """Hours after the last sync before results get a warning: $NEW_OUTLOOK_STALE_HOURS,
    else `stale_after_hours` in the [sync] table of config.toml, else the default."""
    try:
        raw = os.environ.get("NEW_OUTLOOK_STALE_HOURS") or config.load_config().get("sync", {}).get("stale_after_hours")
        hours = float(raw) if raw is not None else DEFAULT_STALE_HOURS
    except (OSError, TypeError, ValueError):
        return DEFAULT_STALE_HOURS
    return hours if hours > 0 else DEFAULT_STALE_HOURS


def _ago(seconds: float) -> str:
    minutes = max(0, int(seconds)) // 60
    if minutes < 120:
        return f"{minutes} minute{'' if minutes == 1 else 's'} ago"
    if minutes < 2880:
        return f"{minutes // 60} hours ago"
    return f"{minutes // 1440} days ago"


def _utc_label(iso: str | None) -> str:
    ts = _parse_ts(iso)
    return datetime.fromtimestamp(ts, timezone.utc).strftime("%Y-%m-%d %H:%M UTC") if ts is not None else "unknown"


def _failure_reason(message: str | None) -> str:
    head = (message or "").split(":", 1)[0].strip()
    if head == "PermissionError":
        return "PermissionError (Full Disk Access)"
    if re.fullmatch(r"\w*(Error|Exception)", head):
        return head
    return (message or "unknown error")[:120]


def _newest_message(archive: Archive, now: float) -> str | None:
    """Newest visible message date. Later than tomorrow means a placeholder date, so those are skipped."""
    conn = archive.conn
    vis, params = privacy.message_visible(conn)
    where = [vis, "m.date_ts <= ?"]
    params = [*params, int(now) + 86400]
    return conn.execute(f"SELECT MAX(m.date_utc) FROM messages m WHERE {' AND '.join(where)}", params).fetchone()[0]


def freshness(archive: Archive, *, now: float | None = None, stale_hours: float | None = None) -> dict:
    """How current the archive is, so a stale archive never looks like an empty result.

    `warning` is set when the live mail source failed its last sync or has not synced for `stale_hours`.
    The live source is hxstore: the legacy archive is frozen, so its age says nothing about new mail.
    """
    now = time.time() if now is None else now
    hours = stale_after_hours() if stale_hours is None else stale_hours
    sources: dict[str, dict] = {}
    for r in archive.conn.execute(
        """SELECT r.source, r.status, COALESCE(r.finished_at, r.started_at) AS at, r.message,
                  (SELECT MAX(COALESCE(s.finished_at, s.started_at)) FROM sync_runs s
                   WHERE s.source = r.source AND s.status IN ('ok', 'warning')) AS last_success
           FROM sync_runs r
           JOIN (SELECT source, MAX(id) AS id FROM sync_runs WHERE status != 'running' GROUP BY source) x
             ON x.id = r.id"""):
        sources[r["source"]] = {"last_successful_sync": r["last_success"], "last_attempt": r["at"],
                                "last_attempt_status": r["status"]}
        if r["status"] == "error":
            sources[r["source"]]["last_error"] = _failure_reason(r["message"])
    out: dict = {"newest_message": _newest_message(archive, now), "stale_after_hours": hours, "sources": sources}

    watched = [s for s in LIVE_SOURCES if s in sources] or list(sources)
    synced = [t for t in (_parse_ts(sources[s]["last_successful_sync"]) for s in watched) if t is not None]
    last = max(synced) if synced else None
    failed = [s for s in watched if "last_error" in sources[s]]
    parts = []
    if last is None:
        parts.append("Archive has no successful sync on record; results may be missing mail.")
    elif now - last > hours * 3600:
        label = datetime.fromtimestamp(last, timezone.utc).strftime("%Y-%m-%d %H:%M UTC")
        parts.append(f"Archive last synced {label} ({_ago(now - last)}); results may be missing newer mail.")
    for s in failed:
        parts.append(f"Last sync attempt failed ({s}, {_utc_label(sources[s]['last_attempt'])}): {sources[s]['last_error']}.")
    if parts:
        parts.append("Run diagnose for the fix." if failed else "Run sync_now.")
        out["warning"] = " ".join(parts)
    return out


def _with_freshness(out: dict, archive: Archive) -> dict:
    info = freshness(archive)
    warning = info.pop("warning", None)
    out["freshness"] = info
    if warning:
        out["warning"] = warning
    return out


def _with_warning(out: dict, archive: Archive) -> dict:
    """For single messages and threads: only say something when the archive may be missing newer mail."""
    warning = freshness(archive).get("warning")
    if warning:
        out["warning"] = warning
    return out


#: `fetch_if_few_results` asks Outlook for more when the archive finds fewer hits than this.
FEW_RESULTS = 3
#: Results the automatic fetch opens. Fewer than a direct fetch_from_outlook call, to keep a search short.
AUTO_FETCH_OPEN = 15
_FTS_OPERATORS = {"AND", "OR", "NOT", "NEAR"}


def outlook_query(query: str | None, *, from_: str | None = None, date_from: str | None = None,
                  date_to: str | None = None, has_attachment: bool | None = None) -> str:
    """The archive search as text for Outlook's search box: its words, plus the filters Outlook's
    search syntax can express. Empty when there is nothing to search for."""
    parts = [t for t in re.findall(r"\w[\w.@'-]*", query or "", flags=re.UNICODE) if t.upper() not in _FTS_OPERATORS]
    sender = " ".join(re.findall(r"[\w.@'-]+", from_ or "", flags=re.UNICODE))
    if sender:
        parts.append(f'from:"{sender}"' if " " in sender else f"from:{sender}")
    if not parts:
        return ""  # a date range alone would fetch a whole period: that is for a deliberate fetch_from_outlook call
    lo, hi = _parse_date(date_from), _parse_date(date_to, end=True)
    day = lambda ts: datetime.fromtimestamp(ts, tz=timezone.utc).strftime("%Y-%m-%d")  # noqa: E731
    if lo is not None or hi is not None:
        # Always a closed range: that is the one date form checked against Outlook's search box.
        first = day(lo) if lo is not None else "2000-01-01"
        last = day(hi) if hi is not None else datetime.now(timezone.utc).strftime("%Y-%m-%d")
        parts.append(f"received:{first}..{last}")
    if has_attachment:
        parts.append("hasattachments:yes")
    return " ".join(parts)


def search_emails(archive: Archive, query: str | None = None, *, fetch_if_few_results: bool = False,
                  fetcher=None, **kwargs) -> dict:
    """Search archived mail.

    With `fetch_if_few_results`, a first page with fewer than FEW_RESULTS hits makes Outlook search
    for the same thing (see fetch_from_outlook) and the archive is searched again.
    """
    out = _search_emails(archive, query, **kwargs)
    if fetch_if_few_results and not kwargs.get("offset") and out.get("total", 0) < FEW_RESULTS:
        asked = outlook_query(query, from_=kwargs.get("from_"), date_from=kwargs.get("date_from"),
                              date_to=kwargs.get("date_to"), has_attachment=kwargs.get("has_attachment"))
        if not asked:
            out["fetch_skipped"] = "nothing to ask Outlook for: give a query or a sender"
        else:
            found_before = out.get("total", 0)
            try:
                got = (fetcher or fetch_from_outlook)(archive, asked, open_top=AUTO_FETCH_OPEN)
            except ToolInputError as exc:
                out["fetch_error"] = str(exc)
            else:
                out = _search_emails(archive, query, **kwargs)
                out["fetched"] = {"outlook_query": asked, "result_rows": got["result_rows"], "opened": got["opened"],
                                  "new_in_archive": got["new_in_archive"], "found_before": found_before,
                                  "note": ("Outlook was asked because the archive had few hits. Results it only listed "
                                           "have a preview, not the full text, so they may match on subject or sender "
                                           "only. Outlook keeps writing for a moment: search again if this is still short.")}
                if got.get("warning"):
                    out["fetched"]["warning"] = got["warning"]
    return _with_freshness(out, archive)


def _search_emails(
    archive: Archive,
    query: str | None = None,
    *,
    from_: str | None = None,
    to: str | None = None,
    folder: str | None = None,
    account: str | None = None,
    date_from: str | None = None,
    date_to: str | None = None,
    has_attachment: bool | None = None,
    attachment_name: str | None = None,
    unread: bool | None = None,
    flagged: bool | None = None,
    importance: str | None = None,
    category: str | None = None,
    sort: str = "relevance",
    limit: int = 20,
    offset: int = 0,
    mode: str = "keyword",
) -> dict:
    limit = _clamp_limit(limit)
    offset = max(0, int(offset))
    if mode not in ("keyword", "semantic", "hybrid"):
        raise ToolInputError("mode must be 'keyword', 'semantic' or 'hybrid'")
    where, params = _filter_clauses(archive, from_=from_, to=to, folder=folder, account=account, date_from=date_from,
                                    date_to=date_to, has_attachment=has_attachment, attachment_name=attachment_name,
                                    unread=unread, flagged=flagged, importance=importance, category=category)
    fallback_note = None
    if mode == "semantic" or (mode == "hybrid" and (query or "").strip()):
        from . import semantic
        from .embedder import SemanticUnavailable

        try:
            return semantic.search_by_mode(archive, query, mode, where, params, sort=sort, limit=limit,
                                           offset=offset)
        except SemanticUnavailable as exc:
            if mode == "semantic":
                raise ToolInputError(str(exc)) from exc
            fallback_note = f"{exc} Showing keyword results."

    if sort not in ("relevance", "date_desc", "date_asc"):
        raise ToolInputError("sort must be 'relevance', 'date_desc' or 'date_asc'")

    query = (query or "").strip()
    if query:
        # bm25()/snippet() cannot be combined with a window function in one SELECT.
        sql = (
            "WITH hits AS MATERIALIZED ("
            "  SELECT rowid AS pk, bm25(messages_fts, 4.0, 2.0, 1.0, 1.0) AS score,"
            "         snippet(messages_fts, 3, '[', ']', ' … ', 24) AS snip"
            "  FROM messages_fts WHERE messages_fts MATCH ?)"
            " SELECT m.*, f.name AS folder, a.name AS account, hits.snip, hits.score,"
            " COUNT(*) OVER () AS total"
            " FROM hits JOIN messages m ON m.id = hits.pk"
            " LEFT JOIN folders f ON f.id = m.folder_id LEFT JOIN accounts a ON a.id = m.account_id"
            + (" WHERE " + " AND ".join(where) if where else "")
        )
        order = {"relevance": "hits.score", "date_desc": "m.date_ts DESC", "date_asc": "m.date_ts ASC"}[sort]
        sql += f" ORDER BY {order} LIMIT ? OFFSET ?"
        try:
            rows = archive.conn.execute(sql, [query, *params, limit, offset]).fetchall()
            used = query
        except sqlite3.OperationalError:
            # Invalid FTS5 syntax (unbalanced quotes, stray operators, "col:" prefixes ...).
            used = _fts_fallback(query)
            if not used:
                raise ToolInputError("query has no searchable words") from None
            rows = archive.conn.execute(sql, [used, *params, limit, offset]).fetchall()
        results = [_summary(r, r["snip"]) for r in rows]
    else:
        used = None
        order = "m.date_ts ASC" if sort == "date_asc" else "m.date_ts DESC"
        sql = (
            "SELECT m.*, f.name AS folder, a.name AS account, COUNT(*) OVER () AS total FROM messages m"
            " LEFT JOIN folders f ON f.id = m.folder_id LEFT JOIN accounts a ON a.id = m.account_id"
            + (" WHERE " + " AND ".join(where) if where else "")
            + f" ORDER BY {order} LIMIT ? OFFSET ?"
        )
        rows = archive.conn.execute(sql, [*params, limit, offset]).fetchall()
        results = [_summary(r) for r in rows]
    total = rows[0]["total"] if rows else 0
    out: dict = {"total": total, "offset": offset, "count": len(results), "results": results}
    if used is not None and used != query:
        out["note"] = f"query was not valid FTS5 syntax; searched for {used}"
    if fallback_note:
        out["note"] = fallback_note + (" " + out["note"] if "note" in out else "")
    if offset + len(results) < total:
        out["next_offset"] = offset + len(results)
    return out


def get_email(
    archive: Archive,
    email_id: str,
    *,
    offset: int = 0,
    max_chars: int = DEFAULT_BODY_CHARS,
    include_headers: bool = False,
) -> dict:
    row = _resolve_id(archive, email_id)
    body = row["body_text"] or ""
    offset = max(0, int(offset))
    max_chars = max(100, int(max_chars))
    chunk = body[offset: offset + max_chars]
    atts = archive.conn.execute(
        "SELECT filename, content_type, size FROM attachments WHERE message_pk = ? ORDER BY id", (row["id"],)
    ).fetchall()
    sources = archive.conn.execute(
        "SELECT DISTINCT source FROM message_sources WHERE message_pk = ? ORDER BY source", (row["id"],)
    ).fetchall()
    out = {
        "id": row["id"],
        "message_id": row["message_id"],
        "date": row["date_utc"],
        "from": _addr(row["from_name"], row["from_addr"]),
        "to": json.loads(row["to_json"]),
        "cc": json.loads(row["cc_json"]),
        "bcc": json.loads(row["bcc_json"]),
        "subject": row["subject"] or "",
        "folder": row["folder"],
        "account": row["account"],
        "in_reply_to": row["in_reply_to"],
        "is_read": None if row["is_read"] is None else bool(row["is_read"]),
        "importance": row["importance"],
        "flag": row["flag_status"],
        "categories": None if row["categories_json"] is None else json.loads(row["categories_json"]),
        "attachments": [dict(a) for a in atts],
        "sources": [s[0] for s in sources],
        "body": chunk,
        "body_offset": offset,
        "body_length": len(body),
        "truncated": offset + len(chunk) < len(body),
    }
    if row["sender_addr"]:
        out["sent_by"] = _addr(row["sender_name"], row["sender_addr"])  # sent on behalf of `from`
    if row["flag_due"]:
        out["flag_due"] = row["flag_due"]
    if row["flag_completed"]:
        out["flag_completed"] = row["flag_completed"]
    if out["truncated"]:
        out["next_offset"] = offset + len(chunk)
    if include_headers:
        out["headers"] = row["headers"]
    if _preview_only(row):
        out["preview_only"] = True
        out["preview_note"] = PREVIEW_NOTE
    return _with_warning(out, archive)


def get_thread(
    archive: Archive,
    email_id: str,
    *,
    max_messages: int = 50,
    body_chars: int = 1500,
    subject_fallback: bool = True,
) -> dict:
    row = _resolve_id(archive, email_id)
    conn = archive.conn
    ids: set[int] = {row["id"]}
    method = "headers"

    refs = set(json.loads(row["references_json"] or "[]"))
    if row["in_reply_to"]:
        refs.add(row["in_reply_to"])
    roots = {r for r in [row["thread_root"], row["message_id"]] if r}
    # Grow the set until no new message ids appear (handles forks in the chain).
    known_mids = set(refs) | roots
    for _ in range(5):
        if not known_mids:
            break
        marks = ",".join("?" * len(known_mids))
        found = conn.execute(
            f"SELECT id, message_id, thread_root FROM messages WHERE message_id IN ({marks}) "
            f"OR thread_root IN ({marks}) OR in_reply_to IN ({marks})",
            [*known_mids] * 3,
        ).fetchall()
        new_mids = {r["message_id"] for r in found if r["message_id"]} | {r["thread_root"] for r in found if r["thread_root"]}
        ids |= {r["id"] for r in found}
        if new_mids <= known_mids:
            break
        known_mids |= new_mids
    if row["conversation_id"]:
        ids |= {r[0] for r in conn.execute("SELECT id FROM messages WHERE conversation_id = ?", (row["conversation_id"],))}
        method = "headers+conversation_id"
    if len(ids) == 1 and subject_fallback and row["norm_subject"]:
        # No header links: fall back to the normalized subject within +-180 days.
        params: list[object] = [row["norm_subject"]]
        sql = "SELECT id FROM messages WHERE norm_subject = ?"
        if row["date_ts"] is not None:
            sql += " AND date_ts BETWEEN ? AND ?"
            params += [row["date_ts"] - 180 * 86400, row["date_ts"] + 180 * 86400]
        ids |= {r[0] for r in conn.execute(sql, params)}
        method = "subject"

    marks = ",".join("?" * len(ids))
    vis, vparams = privacy.message_visible(conn)
    rows = conn.execute(
        _BASE_SELECT + f" WHERE m.id IN ({marks}) AND {vis} ORDER BY m.date_ts IS NULL, m.date_ts ASC",
        [*ids, *vparams]
    ).fetchall()
    total = len(rows)
    rows = rows[-max(1, int(max_messages)):]
    messages = []
    for r in rows:
        body = r["body_text"] or ""
        messages.append({
            "id": r["id"],
            "date": r["date_utc"],
            "from": _addr(r["from_name"], r["from_addr"]),
            "to": json.loads(r["to_json"]),
            "subject": r["subject"] or "",
            "folder": r["folder"],
            "body": body[: max(0, int(body_chars))],
            "body_truncated": len(body) > body_chars,
            **({"preview_only": True} if _preview_only(r) else {}),
        })
    return _with_warning({"thread_size": total, "returned": len(messages), "matched_by": method, "messages": messages},
                         archive)


def list_recent(
    archive: Archive,
    *,
    limit: int = 20,
    folder: str | None = None,
    account: str | None = None,
    days: int | None = None,
    unread: bool | None = None,
    flagged: bool | None = None,
) -> dict:
    date_from = None
    if days:
        date_from = (datetime.now(timezone.utc) - timedelta(days=int(days))).isoformat()
    res = search_emails(archive, None, folder=folder, account=account, date_from=date_from, unread=unread,
                        flagged=flagged, sort="date_desc", limit=limit)
    return res


def list_folders(archive: Archive) -> dict:
    conn = archive.conn
    vis, vparams = privacy.message_visible(conn)
    hidden = privacy.hidden_folder_ids(conn)
    rows = conn.execute(
        f"""SELECT f.id, f.name AS folder, a.name AS account, COUNT(m.id) AS messages,
                  MIN(m.date_utc) AS oldest, MAX(m.date_utc) AS newest
           FROM folders f LEFT JOIN accounts a ON a.id = f.account_id
           LEFT JOIN messages m ON m.folder_id = f.id AND {vis}
           GROUP BY f.id ORDER BY a.name, f.name""", vparams
    ).fetchall()
    unfiled = conn.execute(f"SELECT COUNT(*) FROM messages m WHERE m.folder_id IS NULL AND {vis}",
                           vparams).fetchone()[0]
    out = {"folders": [{k: r[k] for k in r.keys() if k != "id"} for r in rows if r["id"] not in hidden]}
    if unfiled:
        out["messages_without_folder"] = unfiled
    return out


def archive_status(archive: Archive) -> dict:
    """Archive size and coverage, counted without the messages and events that privacy rules hide."""
    conn = archive.conn
    rules = privacy.load_rules()
    mf, ef = privacy.message_visible(conn, "m", rules), privacy.event_visible(conn, "e", rules)
    counts = archive.counts(message_filter=mf, event_filter=ef)
    counts["folders"] -= len(privacy.hidden_folder_ids(conn, rules))
    # Accounts whose mail is all hidden are already left out; also drop excluded accounts without mail.
    counts["accounts"] = sum(1 for n in archive.visible_accounts(mf) if privacy.account_visible(n, rules))
    return {
        "database": str(archive.path),
        "counts": counts,
        "accounts": archive.account_overview(mf),
        "coverage_by_source": archive.coverage(mf),
        "calendar_coverage_by_source": archive.calendar_coverage(ef),
        "last_sync_by_source": archive.last_runs(),
        "privacy": privacy.status(conn, rules),
        "sync_health": sync_health(archive),
    }


def _parse_ts(value: str | None) -> float | None:
    try:
        dt = datetime.fromisoformat(value) if value else None
    except ValueError:
        return None
    if dt is None:
        return None
    return (dt if dt.tzinfo else dt.replace(tzinfo=timezone.utc)).timestamp()


def sync_health(archive: Archive, *, now: float | None = None, state_path=None) -> dict:
    """Freshness of the archive: last sync, lag behind Outlook, watcher state, last drift warning."""
    from . import watch

    now = time.time() if now is None else now
    conn = archive.conn
    last = conn.execute(
        "SELECT MAX(COALESCE(finished_at, started_at)) FROM sync_runs WHERE status != 'running'").fetchone()[0]
    # The key keeps its name for existing clients; on Windows it is the newest New Outlook (owa) message.
    newest = max((c["last"] for c in archive.coverage() if c["source"] in LIVE_SOURCES and c["last"]), default=None)
    new_ts, last_ts = _parse_ts(newest), _parse_ts(last)
    drift = conn.execute(
        """SELECT source, status, COALESCE(finished_at, started_at) AS at, message FROM sync_runs
           WHERE status = 'error' OR message LIKE '%layout changed%' OR message LIKE '%format drift%'
           ORDER BY id DESC LIMIT 1""").fetchone()
    return {
        "last_sync_at": last,
        "newest_hxstore_message": newest,
        "lag_vs_now_s": round(now - new_ts) if new_ts is not None else None,
        "lag_vs_last_sync_s": round(last_ts - new_ts) if new_ts is not None and last_ts is not None else None,
        "watcher": watch.watcher_status(state_path, now=now),
        "last_drift_warning": dict(drift) if drift else None,
    }


def _attachment_rows(archive: Archive, message_pk: int) -> list[att_mod.AttachmentRow]:
    """Attachments of a message, one per file even when several sources list it.

    Rows whose bytes are available locally win over rows that are not.
    """
    rows = [att_mod.AttachmentRow.from_row(r) for r in archive.conn.execute(
        "SELECT * FROM attachments WHERE message_pk = ? ORDER BY id", (message_pk,))]
    best: dict[tuple, att_mod.AttachmentRow] = {}
    order: list[tuple] = []
    for r in rows:
        key = ((r.filename or "").lower(), (r.content_type or "").lower(), r.content_id or "",
               r.id if not r.filename and not r.content_id else 0)
        if key not in best:
            order.append(key)
            best[key] = r
        elif not att_mod.available(archive, best[key]) and att_mod.available(archive, r):
            best[key] = r
    return [best[k] for k in order]


def _attachment_summary(archive: Archive, r: att_mod.AttachmentRow) -> dict:
    avail = att_mod.available(archive, r)
    out = {
        "attachment_id": r.id,
        "filename": r.display_name,
        "content_type": r.content_type,
        "size": r.size,
        "is_inline": r.is_inline,
        "source": r.source,
        "available_locally": avail,
    }
    if not avail:
        out["note"] = att_mod.NOT_CACHED
    return out


def list_attachments(archive: Archive, email_id: str, *, include_inline: bool = False) -> dict:
    row = _resolve_id(archive, email_id)
    rows = _attachment_rows(archive, row["id"])
    shown = [r for r in rows if include_inline or not r.is_small_inline_image]
    out: dict = {
        "email_id": row["id"],
        "subject": row["subject"] or "",
        "attachments": [_attachment_summary(archive, r) for r in shown],
    }
    hidden = len(rows) - len(shown)
    if hidden:
        out["hidden_inline_images"] = hidden
        out["note"] = f"{hidden} small inline image(s) hidden (e.g. signature logos); pass include_inline=true."
    if row["has_attachment"] and not rows:
        out["note"] = ("Outlook marks this message as having attachments, but no attachment details are "
                       "stored locally. " + att_mod.NOT_CACHED)
    return out


def get_attachment(
    archive: Archive,
    attachment_id: int | str,
    *,
    mode: str = "text",
    offset: int = 0,
    max_chars: int = DEFAULT_BODY_CHARS,
    opener: Callable[[str], None] | None = None,
) -> dict:
    if mode not in ("path", "open", "text"):
        raise ToolInputError("mode must be 'path', 'open' or 'text'")
    if str(attachment_id).strip().lower().startswith(ORPHAN_PREFIX):
        return _get_orphan(archive, attachment_id, mode=mode, offset=offset, max_chars=max_chars, opener=opener)
    try:
        att = att_mod.get_row(archive, attachment_id)
        vis, vparams = privacy.message_visible(archive.conn)
        if not archive.conn.execute(f"SELECT 1 FROM messages m WHERE m.id = ? AND {vis}",
                                    (att.message_pk, *vparams)).fetchone():
            raise att_mod.AttachmentError(f"no attachment with id {attachment_id!r}")
        out = _attachment_summary(archive, att)
        if not out["available_locally"]:
            raise ToolInputError(att_mod.NOT_CACHED)
        if mode == "path":
            out["path"] = str(att_mod.materialize(archive, att))
            return out
        if mode == "open":
            path = att_mod.materialize(archive, att)
            (opener or _open_url)(str(path))
            out["path"] = str(path)
            out["opened"] = True
            return out
        text, kind = att_mod.extract_text(archive, att)
    except att_mod.AttachmentError as exc:
        raise ToolInputError(str(exc)) from exc
    out["kind"] = kind
    if text is None:
        out["path"] = str(att_mod.materialize(archive, att))
        out["note"] = (f"No text extraction for {kind} files. The file is at `path`"
                       + (" (images can be viewed by opening that path)." if kind == "image" else "."))
        return out
    return _page_text(out, text, offset, max_chars)


def _page_text(out: dict, text: str, offset: int, max_chars: int) -> dict:
    offset = max(0, int(offset))
    max_chars = max(100, int(max_chars))
    chunk = text[offset: offset + max_chars]
    out.update(text=chunk, text_offset=offset, text_length=len(text),
               truncated=offset + len(chunk) < len(text))
    if out["truncated"]:
        out["next_offset"] = offset + len(chunk)
    return out


# ------------------------------------------------------------ orphan files

ORPHAN_PREFIX = "orphan:"
ORPHAN_NOTE = ("This file is in Outlook's Files/ cache but no message in the archive owns it. "
               "Its text was copied into the archive when it was indexed.")


def _file_iso(ts: int | None) -> str | None:
    return datetime.fromtimestamp(ts, timezone.utc).isoformat(timespec="seconds") if ts else None


def _orphan_on_disk(row: sqlite3.Row) -> bool:
    return bool(row["exists_now"]) and bool(row["local_path"]) and Path(row["local_path"]).is_file()


def _orphan_summary(row: sqlite3.Row) -> dict:
    out = {
        "attachment_id": f"{ORPHAN_PREFIX}{row['id']}",
        "kind": row["kind"],
        "filename": row["filename"],
        "content_type": row["content_type"],
        "size": row["size"],
        "file_date": _file_iso(row["mtime"]),
        "source": "files-cache",
        "available_locally": _orphan_on_disk(row),
        "has_text": bool(row["text"]),
    }
    if row["message_pk"] is not None:
        out["email_id"] = row["message_pk"]
    return out


def _orphan_row(archive: Archive, attachment_id: int | str) -> sqlite3.Row:
    s = str(attachment_id).strip()
    n = s[len(ORPHAN_PREFIX):] if s.lower().startswith(ORPHAN_PREFIX) else s
    if not n.isdigit() or not archive.has_orphan_table():
        raise ToolInputError(f"invalid orphan file id {attachment_id!r}; use 'orphan:<number>' from search_files")
    row = archive.conn.execute("SELECT * FROM orphan_files WHERE id = ?", (int(n),)).fetchone()
    if row is None:
        raise ToolInputError(f"no orphan file with id {attachment_id!r}")
    return row


def _get_orphan(archive: Archive, attachment_id, *, mode: str, offset: int, max_chars: int,
                opener: Callable[[str], None] | None) -> dict:
    row = _orphan_row(archive, attachment_id)
    if privacy.orphan_hidden(archive.conn, row):
        raise ToolInputError(f"no orphan file with id {attachment_id!r}")
    out = _orphan_summary(row)
    out["note"] = ORPHAN_NOTE
    if mode in ("path", "open"):
        if not out["available_locally"]:
            raise ToolInputError("The file is no longer in Outlook's Files/ folder. "
                                 "Only its text is kept: use mode='text'.")
        out["path"] = row["local_path"]
        if mode == "open":
            (opener or _open_url)(row["local_path"])
            out["opened"] = True
        return out
    out["text_kind"] = row["text_kind"]
    if not row["text"]:
        out["note"] += (f" No text was extracted ({row['text_kind'] or 'unknown'} file)."
                        + (" The file is at `path`." if out["available_locally"] else ""))
        if out["available_locally"]:
            out["path"] = row["local_path"]
        return out
    return _page_text(out, row["text"], offset, max_chars)


def search_files(
    archive: Archive,
    query: str | None = None,
    *,
    kind: str | None = None,
    date_from: str | None = None,
    date_to: str | None = None,
    limit: int = 20,
    offset: int = 0,
) -> dict:
    """Search files in Outlook's Files/ cache that no archived message owns (orphans).

    Dates are the file's modification time. Bodies that were matched back to a message are
    searchable through search_emails and are not listed here.
    """
    if kind not in (None, "attachment", "body"):
        raise ToolInputError("kind must be 'attachment' or 'body'")
    limit = _clamp_limit(limit)
    offset = max(0, int(offset))
    if not archive.has_orphan_table():
        return {"total": 0, "offset": offset, "count": 0, "results": [],
                "note": "No orphan files indexed yet. Run a sync of the hxstore source."}
    where = ["o.message_pk IS NULL"]
    params: list[object] = []
    if kind:
        where.append("o.kind = ?")
        params.append(kind)
    lo, hi = _parse_date(date_from), _parse_date(date_to, end=True)
    if lo is not None:
        where.append("o.mtime >= ?")
        params.append(lo)
    if hi is not None:
        where.append("o.mtime <= ?")
        params.append(hi)
    query = (query or "").strip()
    used = None
    if query:
        sql = (
            "WITH hits AS MATERIALIZED ("
            "  SELECT rowid AS pk, bm25(orphan_fts, 4.0, 1.0) AS score,"
            "         snippet(orphan_fts, 1, '[', ']', ' … ', 24) AS snip"
            "  FROM orphan_fts WHERE orphan_fts MATCH ?)"
            " SELECT o.*, hits.snip FROM hits JOIN orphan_files o ON o.id = hits.pk"
            " WHERE " + " AND ".join(where) + " ORDER BY hits.score"
        )
        try:
            rows = archive.conn.execute(sql, [query, *params]).fetchall()
            used = query
        except sqlite3.OperationalError:
            used = _fts_fallback(query)
            if not used:
                raise ToolInputError("query has no searchable words") from None
            rows = archive.conn.execute(sql, [used, *params]).fetchall()
    else:
        sql = ("SELECT o.*, NULL AS snip FROM orphan_files o WHERE "
               + " AND ".join(where) + " ORDER BY o.mtime DESC")
        rows = archive.conn.execute(sql, params).fetchall()
    # Privacy rules are checked per file (they look at names and text); the orphan set is small.
    rules = privacy.load_rules()
    if rules.active:
        rows = [r for r in rows if not privacy.orphan_hidden(archive.conn, r, rules)]
    total = len(rows)
    rows = rows[offset:offset + limit]
    results = []
    for r in rows:
        item = _orphan_summary(r)
        item["snippet"] = r["snip"] or re.sub(r"\s+", " ", (r["text"] or "")[:240]).strip()
        results.append(item)
    out: dict = {"total": total, "offset": offset, "count": len(results), "results": results}
    if used is not None and used != query:
        out["note"] = f"query was not valid FTS5 syntax; searched for {used}"
    if offset + len(results) < total:
        out["next_offset"] = offset + len(results)
    return out


def _addresses(value: list[str] | str | None) -> list[str]:
    items = (value if isinstance(value, list) else re.split(r"[,;]", value)) if value else []
    out = [i.strip() for i in items if i and i.strip()]
    for addr in out:
        if "@" not in addr or any(c in addr for c in "\r\n"):
            raise ToolInputError(f"invalid email address: {addr!r}")
    return out


def build_mailto(
    to: list[str] | str | None = None,
    *,
    cc: list[str] | str | None = None,
    bcc: list[str] | str | None = None,
    subject: str | None = None,
    body: str | None = None,
) -> str:
    """Build an RFC 6068 mailto: URL."""

    def enc(s: str) -> str:
        return quote(s, safe="")

    to_l, cc_l, bcc_l = _addresses(to), _addresses(cc), _addresses(bcc)
    url = "mailto:" + ",".join(quote(a, safe="@") for a in to_l)
    q = []
    if cc_l:
        q.append("cc=" + ",".join(quote(a, safe="@") for a in cc_l))
    if bcc_l:
        q.append("bcc=" + ",".join(quote(a, safe="@") for a in bcc_l))
    if subject:
        q.append("subject=" + enc(subject.replace("\r", " ").replace("\n", " ")))
    if body:
        q.append("body=" + enc(body.replace("\r\n", "\n").replace("\n", "\r\n")))
    if q:
        url += "?" + "&".join(q)
    return url


def _open_url(url: str) -> None:
    if sys.platform == "win32":
        os.startfile(url)  # the registered handler: the default mail app for mailto:, else the file's app
        return
    subprocess.run(["open", url], check=True, timeout=30)


OUTLOOK_BUNDLE_ID = "com.microsoft.Outlook"


def _open_in_outlook(target: str) -> str:
    """Open a mailto: link or .ics file in Outlook even when another app is the default mail app.
    Falls back to the default app if Outlook is not installed. Returns the app that opened it.
    On Windows there is no way to pick the app: the default handler opens it."""
    if sys.platform == "win32":
        _open_url(target)
        return "the default mail app"
    try:
        subprocess.run(["open", "-b", OUTLOOK_BUNDLE_ID, target], check=True, timeout=30, capture_output=True)
        return "Outlook"
    except subprocess.CalledProcessError:
        _open_url(target)
        return "the default mail app"


# Builds a draft and shows it. There is deliberately no send command here: the user sends it.
DRAFT_SCRIPT = """
on fileRef(p)
    return POSIX file p
end fileRef

on run argv
    set toCount to (item 3 of argv) as integer
    set ccCount to (item 4 of argv) as integer
    set bccCount to (item 5 of argv) as integer
    set i to 6
    tell application "Microsoft Outlook"
        set m to make new outgoing message with properties {subject:(item 1 of argv), plain text content:(item 2 of argv)}
        repeat toCount times
            make new to recipient at m with properties {email address:{address:(item i of argv)}}
            set i to i + 1
        end repeat
        repeat ccCount times
            make new cc recipient at m with properties {email address:{address:(item i of argv)}}
            set i to i + 1
        end repeat
        repeat bccCount times
            make new bcc recipient at m with properties {email address:{address:(item i of argv)}}
            set i to i + 1
        end repeat
        repeat while i <= (count of argv)
            make new attachment at m with properties {file:my fileRef(item i of argv)}
            set i to i + 1
        end repeat
        set attached to count of attachments of m
        open m
        activate
    end tell
    return attached
end run
"""

ATTACHMENT_WARN_BYTES = 25 * 1024 * 1024


class DraftScriptError(RuntimeError):
    pass


def _run_draft_script(args: list[str]) -> int:
    """Create the draft through Outlook's AppleScript interface. Returns how many files it holds."""
    if sys.platform != "darwin":
        raise DraftScriptError("attaching files needs Outlook for Mac's scripting, which is not available on "
                               f"{'Windows' if sys.platform == 'win32' else sys.platform}")
    try:
        # "-" reads the script from stdin and ends option parsing, so a body starting with "-" is safe.
        proc = subprocess.run(["osascript", "-", *args], input=DRAFT_SCRIPT, capture_output=True, text=True, timeout=60)
    except (OSError, subprocess.TimeoutExpired) as exc:
        raise DraftScriptError(f"{type(exc).__name__}") from exc
    if proc.returncode != 0:
        detail = proc.stderr.strip()[:300]
        if "-1743" in detail:
            detail = "macOS has not allowed this program to control Microsoft Outlook (Privacy & Security > Automation)"
        raise DraftScriptError(detail)
    try:
        return int(proc.stdout.strip())
    except ValueError as exc:
        raise DraftScriptError(f"unexpected reply from Outlook: {proc.stdout.strip()[:80]!r}") from exc


def _file_browser() -> str:
    return "File Explorer" if sys.platform == "win32" else "Finder"


def _reveal_in_finder(path: str) -> None:
    cmd = ["explorer", f"/select,{path}"] if sys.platform == "win32" else ["open", "-R", path]
    try:
        subprocess.run(cmd, check=False, timeout=30, capture_output=True)
    except (OSError, subprocess.TimeoutExpired):
        pass  # showing the file is a courtesy; the result already says the files are not attached


def _check_attachments(paths: list[str] | None) -> list[dict]:
    files = []
    for raw in paths or []:
        p = Path(raw)
        if not p.is_absolute():
            raise ToolInputError(f"attachment path must be absolute: {raw!r}")
        if not p.is_file():
            raise ToolInputError(f"attachment not found or not a file: {raw!r}")
        files.append({"path": str(p), "name": p.name, "size_bytes": p.stat().st_size})
    return files


def create_draft(
    to: list[str] | str | None = None,
    *,
    cc: list[str] | str | None = None,
    bcc: list[str] | str | None = None,
    subject: str | None = None,
    body: str | None = None,
    attachments: list[str] | None = None,
    always_script: bool = False,
    opener: Callable[[str], str | None] | None = None,
    scripter: Callable[[list[str]], int] | None = None,
    revealer: Callable[[str], None] | None = None,
) -> dict:
    """Open a draft in Outlook for the user to review. Never sends anything.

    With attachments (or `always_script`, which avoids the mailto: length limit) the draft is built through
    Outlook's AppleScript interface. If that fails it opens a mailto: draft and reveals any files in Finder,
    and the result says they are not attached.
    """
    files = _check_attachments(attachments)
    url = build_mailto(to, cc=cc, bcc=bcc, subject=subject, body=body)
    reveal = revealer or _reveal_in_finder

    def open_mailto() -> str:
        if len(url) > MAX_MAILTO_LENGTH:
            raise ToolInputError(
                f"draft is too long for a mailto: link ({len(url)} > {MAX_MAILTO_LENGTH} chars). Shorten the body."
            )
        return (opener or _open_in_outlook)(url) or "Outlook"

    if not files and not always_script:
        app = open_mailto()
        return {
            "opened": True,
            "app": app,
            "route": "mailto",
            "note": f"A draft window was opened in {app}. Nothing was sent; review and send it manually.",
            "mailto_length": len(url),
        }

    out: dict = {"opened": True}
    if files:
        out["attachments"] = files
    total = sum(f["size_bytes"] for f in files)
    if total > ATTACHMENT_WARN_BYTES:
        out["size_warning"] = f"Attachments total {total // (1024 * 1024)} MB; the mail server may refuse a message this large."
    args = [(subject or "").replace("\r", " ").replace("\n", " "), (body or "").replace("\r\n", "\n"),
            *(str(len(_addresses(v))) for v in (to, cc, bcc)),
            *_addresses(to), *_addresses(cc), *_addresses(bcc), *(f["path"] for f in files)]
    try:
        in_draft = (scripter or _run_draft_script)(args)
    except DraftScriptError as exc:
        app = open_mailto()
        for f in files:
            reveal(f["path"])
        out.update(app=app, route="mailto", fallback_reason=str(exc))
        if not files:
            out["note"] = f"A draft window was opened in {app}. Nothing was sent; review and send it manually."
            return out
        return {**out, "attachments_in_draft": False,
                "note": f"A draft window was opened in {app}, WITHOUT the attachments: they could not be added "
                        f"automatically. The files are shown in {_file_browser()}; drag them into the draft. "
                        "Nothing was sent; review and send it manually."}
    out.update(app="Outlook", route="applescript")
    if not files:
        out["note"] = "A draft window was opened in Outlook. Nothing was sent; review and send it manually."
        return out
    out.update(attachments_in_draft=in_draft == len(files), files_in_draft=in_draft)
    if in_draft == len(files):
        out["note"] = (f"A draft window was opened in Outlook with {in_draft} attachment(s). "
                       "Nothing was sent; review and send it manually.")
    else:
        for f in files:
            reveal(f["path"])
        out["note"] = (f"A draft window was opened in Outlook, but it holds {in_draft} of {len(files)} attachments. "
                       f"The files are shown in {_file_browser()}; drag in any that are missing. "
                       "Nothing was sent; review and send it manually.")
    return out


MAX_QUOTED_CHARS = 4000
_ADDRESS = re.compile(r"[\w.+'-]+@[\w.-]+")
_REPLY_PREFIX = re.compile(r"^\s*(re|aw|antw|odp|sv)\s*:", re.I)


def _addresses_in(entries: list[str]) -> list[str]:
    found = (_ADDRESS.search(e) for e in entries)
    return [m.group(0) for m in found if m]


def _reply_recipients(row: sqlite3.Row, own: set[str], *, reply_all: bool) -> tuple[list[str], list[str]]:
    """(to, cc) for a reply. Replying to your own message goes to the people you wrote to."""
    to_entries = _addresses_in(json.loads(row["to_json"] or "[]"))
    cc_entries = _addresses_in(json.loads(row["cc_json"] or "[]"))
    sender = row["from_addr"]
    seen = set(own)

    def fresh(addrs: list[str]) -> list[str]:
        out = []
        for a in addrs:
            if a.lower() not in seen:
                seen.add(a.lower())
                out.append(a)
        return out

    if sender and sender.lower() not in own:
        to = fresh([sender])
        if reply_all:
            to += fresh(to_entries)
    else:
        to = fresh(to_entries)
        if not reply_all:
            to = to[:1]
    return to or ([sender] if sender else []), fresh(cc_entries) if reply_all else []


def create_reply_draft(
    archive: Archive,
    email_id: str,
    body: str = "",
    *,
    reply_all: bool = False,
    attachments: list[str] | None = None,
    include_quote: bool = True,
    **draft_options,
) -> dict:
    """Open a draft that answers an archived email: recipients, Re: subject and the original quoted.
    Never sends. It is a new message, because Outlook offers no way to reply to a recent message by script."""
    row = _resolve_id(archive, email_id)
    own = {r[0].lower() for r in archive.conn.execute("SELECT name FROM accounts WHERE name LIKE '%@%'")}
    to, cc = _reply_recipients(row, own, reply_all=reply_all)
    if not to:
        raise ToolInputError("this email has no sender or recipient address to reply to")
    subject = row["subject"] or ""
    if not _REPLY_PREFIX.match(subject):
        subject = f"Re: {subject}"
    text = body or ""
    original = row["body_text"] or ""
    if include_quote and original:
        cut = len(original) > MAX_QUOTED_CHARS
        quoted = "\n".join(f"> {line}" for line in original[:MAX_QUOTED_CHARS].splitlines())
        who = _addr(row["from_name"], row["from_addr"])
        text = f"{text}\n\nOn {_utc_label(row['date_utc'])}, {who} wrote:\n{quoted}" + ("\n> [...]" if cut else "")
    out = create_draft(to, cc=cc or None, subject=subject, body=text, attachments=attachments, always_script=True,
                       **draft_options)
    out.update(to=to, cc=cc, subject=subject, in_thread=False)
    notes = [out["note"], "This is a new message quoting the original, not a reply linked to its thread."]
    if include_quote and _preview_only(row):
        notes.append("Only a preview of the original was available to quote.")
    out["note"] = " ".join(notes)
    return out


def semantic_search(archive: Archive, query: str, *, mode: str = "hybrid", limit: int = 10, **filters) -> dict:
    return _with_freshness(_semantic_search(archive, query, mode=mode, limit=limit, **filters), archive)


def _semantic_search(archive: Archive, query: str, *, mode: str = "hybrid", limit: int = 10, **filters) -> dict:
    """Search by meaning (see semantic.py). Filters: from_, to, folder, account, date_from, date_to,
    has_attachment, attachment_name, unread, flagged, importance, category."""
    from . import semantic
    from .embedder import SemanticUnavailable

    try:
        return semantic.semantic_search(archive, query, mode=mode, limit=limit, **filters)
    except SemanticUnavailable as exc:
        raise ToolInputError(str(exc)) from exc


def find_similar(archive: Archive, email_id: str | None = None, *, attachment_id: int | None = None,
                 limit: int = 10) -> dict:
    """Messages or attachments that resemble an email or an attachment."""
    from . import semantic
    from .embedder import SemanticUnavailable

    try:
        return semantic.find_similar(archive, email_id=email_id, attachment_id=attachment_id, limit=limit)
    except SemanticUnavailable as exc:
        raise ToolInputError(str(exc)) from exc


# --------------------------------------------------------- fetch from Outlook

#: Outlook writes what a search loaded to its cache a few seconds later.
FETCH_SETTLE_SECONDS = 8.0


def fetch_from_outlook(archive: Archive, query: str, *, open_top: int = 25, scroll: bool = True,
                       runner=None, syncer=None, sleep=time.sleep) -> dict:
    """Run `query` in Outlook's own search so that Outlook downloads the matching mail, then import it.

    See outlook_ui.py for what this does to Outlook's window and mailbox.
    """
    from . import outlook_ui

    if runner is None and sys.platform != "darwin":
        raise ToolInputError("fetch_from_outlook operates the Outlook for Mac window and is not available on "
                             "Windows. Open or search the mail in New Outlook yourself, then run sync_now.")
    try:
        run = outlook_ui.run_search(query, open_top=open_top, scroll_rounds=30 if scroll else 0, runner=runner)
    except ValueError as exc:
        raise ToolInputError(str(exc)) from exc
    except outlook_ui.OutlookUIError as exc:
        raise ToolInputError(f"Could not operate Outlook: {exc}") from exc

    def known() -> tuple[int, int]:
        row = archive.conn.execute(
            """SELECT COUNT(*), SUM(m.body_html IS NOT NULL AND m.body_html != '')
               FROM messages m WHERE EXISTS (SELECT 1 FROM message_sources s
                                             WHERE s.message_pk = m.id AND s.source = 'hxstore')""").fetchone()
        return row[0] or 0, row[1] or 0

    before = known()
    sleep(FETCH_SETTLE_SECONDS)
    if syncer is None:
        from .sync import sync as syncer
    results = syncer(archive, [live_source()])
    after = known()
    out = {
        "query": " ".join(query.split()),
        "result_rows": run.rows,
        "opened": run.opened,
        "new_in_archive": after[0] - before[0],
        "now_with_full_body": after[1] - before[1],
        "sync": [{"source": r.source, "status": r.status, "new": r.inserted, "message": r.message[:300]}
                 for r in results],
        "note": ("Outlook shows results in rows that include group headers and conversations, so `result_rows` is "
                 "not a message count. Results that were only scrolled past arrive with subject, sender and a "
                 "preview; opened ones arrive complete, with their conversation. Mail the archive already had "
                 "is not counted as new. Outlook writes to its cache with a delay: the watcher picks up the rest."),
    }
    if run.note:
        out["warning"] = run.note
    return _with_freshness(out, archive)


__all__ = [
    "ToolInputError", "semantic_search", "find_similar", "search_emails", "get_email", "get_thread", "list_recent",
    "list_folders", "archive_status", "list_attachments", "get_attachment", "search_files", "build_mailto",
    "create_draft", "normalize_subject", "fetch_from_outlook",
]
