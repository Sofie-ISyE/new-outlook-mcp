"""Health checks with a fix for each problem: `new-outlook doctor` and the `diagnose` MCP tool.

Each check says what is wrong in plain words and what to do about it. The checks run in the
calling process, so run from the MCP server they show what the server itself can and cannot read.
"""

from __future__ import annotations

import os
import plistlib
import shutil
import sys
import tempfile
from dataclasses import asdict, dataclass
from pathlib import Path

from . import launchd, paths

OUTLOOK_APP = Path("/Applications/Microsoft Outlook.app")
STALE_AFTER_S = 2 * 86400

ACCESS_FIX = (
    "macOS checks Full Disk Access for the program that opens the file, not for the app that started it. "
    "Claude starts MCP servers through a helper that drops its own permissions, so granting Claude is not enough. "
    "Give Full Disk Access to uv (System Settings > Privacy & Security > Full Disk Access, +, Cmd-Shift-G, "
    "{uv}) and start the server and the LaunchAgents through uv: `{launcher}`. "
    "`new-outlook launchd install --via-uv` does that for the agents."
)


@dataclass
class Check:
    name: str
    status: str  # ok, warning, error, skipped
    detail: str
    fix: str = ""


def uv_path() -> str | None:
    found = shutil.which("uv")
    if found:
        return found
    default = Path.home() / ".local/bin/uv"
    return str(default) if default.exists() else None


def uv_launcher(uv: str | None = None) -> list[str]:
    """Command prefix that runs this package's Python under uv, so macOS checks uv's Full Disk Access."""
    uv = uv or uv_path()
    if not uv:
        raise RuntimeError("uv not found; install it from https://docs.astral.sh/uv/")
    return [uv, "run", "--no-project", "--python", sys.executable]


def _access_fix() -> str:
    uv = uv_path() or "~/.local/bin/uv"
    server = shutil.which("new-outlook-mcp") or "new-outlook-mcp"
    return ACCESS_FIX.format(uv=uv, launcher=f"{uv} run --no-project --python {sys.executable} {server}")


def outlook_version(app: Path = OUTLOOK_APP) -> str | None:
    try:
        with open(app / "Contents/Info.plist", "rb") as fh:
            return plistlib.load(fh).get("CFBundleShortVersionString")
    except (OSError, plistlib.InvalidFileException):
        return None


def check_access(hxd: Path) -> Check:
    if not hxd.exists():
        return Check("hxstore_access", "skipped", f"no New Outlook cache at {hxd}")
    try:
        with open(hxd, "rb") as fh:
            fh.read(16)
    except PermissionError:
        return Check("hxstore_access", "error", f"macOS blocks this process ({sys.executable}) from reading {hxd}",
                     _access_fix())
    return Check("hxstore_access", "ok", "New Outlook's cache is readable")


def check_layout(hxd: Path, version: str | None) -> Check:
    """Decode a copy of the cache and compare record sizes with the ones the decoder knows."""
    from .importers import hxformat

    with tempfile.TemporaryDirectory(prefix="new-outlook-doctor-") as tmp:
        copy = Path(tmp) / hxd.name
        try:
            shutil.copy2(hxd, copy)
            store = hxformat.Store(copy, strict=False)
        except PermissionError:
            return Check("hxstore_layout", "skipped", "cache not readable (see hxstore_access)")
        except hxformat.HxStoreFormatError as exc:
            return Check("hxstore_layout", "error", f"unknown cache format: {exc}",
                         "Outlook changed its cache format; the decoder must be updated before syncing works again.")
    mismatch = store.objects.layout_mismatch
    outlook = f"Outlook {version}" if version else "Outlook"
    sizes = {(c, o.fs) for c, ids in store.by_class.items() for copies in ids.values() for o in copies}
    if not mismatch:
        ok = Check("hxstore_layout", "ok", f"{outlook}: record layout matches the decoder")
        ok.sizes = sizes  # type: ignore[attr-defined]
        return ok
    changes = ", ".join(f"class {c:#x} {fs:#x} (known: {hxformat.expected_sizes(c)})" for (c, fs) in sorted(mismatch))
    return Check("hxstore_layout", "error", f"{outlook} changed the cache layout: {changes}",
                 "Sync refuses to import until the decoder learns the new layout. Compare snapshots with "
                 "`new-outlook experiment` and update EXPECTED_FS and the field offsets in importers/hxformat.py "
                 "(see docs/hxstore-notes.md).")


def check_outlook_app() -> Check:
    if not OUTLOOK_APP.exists():
        return Check("outlook_app", "warning", "Microsoft Outlook is not in /Applications",
                     "Drafts open in the default mail app instead.")
    return Check("outlook_app", "ok", f"Outlook {outlook_version() or '(unknown version)'}; drafts open there")


def check_freshness(db: Path) -> Check:
    from .db import Archive
    from .tools import live_source, sync_health

    source = live_source()
    if not db.exists():
        return Check("archive", "error", f"no archive at {db}", "Run `new-outlook sync`.")
    with Archive(db, readonly=True) as archive:
        h = sync_health(archive)
        last = next((r for r in archive.last_runs() if r["source"] == source), None)
    lag = h["lag_vs_now_s"]
    newest = h["newest_hxstore_message"] or "none"
    if last and last.get("status") == "error":
        return Check("archive", "error", f"last {source} sync failed: {last.get('message')}; newest message {newest}",
                     "Fix the checks above, then run `new-outlook sync`.")
    if lag is not None and lag > STALE_AFTER_S:
        agents = ("install the agents so it stays current" if sys.platform == "darwin"
                  else "run it again whenever you want newer mail (scheduled sync on Windows is not implemented yet)")
        return Check("archive", "warning", f"newest New Outlook message is {lag // 86400} days old ({newest})",
                     f"Run `new-outlook sync`, and {agents}.")
    return Check("archive", "ok", f"newest New Outlook message {newest}")


# ------------------------------------------------------------------ Windows


def windows_outlook_version() -> str | None:
    """Version of the New Outlook for Windows package (Microsoft.OutlookForWindows), if installed."""
    import re
    import subprocess

    try:
        p = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command",
                            "(Get-AppxPackage Microsoft.OutlookForWindows).Version"],
                           capture_output=True, text=True, timeout=60)
    except (OSError, subprocess.SubprocessError):
        return None
    v = (getattr(p, "stdout", None) or "").strip()
    return v if re.fullmatch(r"[\d.]+", v) else None


def check_owa_source(olk: Path | None = None) -> Check:
    """New Outlook for Windows: is its offline store there, and may this process read it?"""
    from .importers.owa import OwaImporter

    olk = olk or paths.owa_dir()
    imp = OwaImporter(olk)
    found = imp.databases()
    if not olk.is_dir():
        return Check("owa_source", "error", f"New Outlook's data folder does not exist: {olk}",
                     "Install New Outlook for Windows and sign in, or set OUTLOOK_OWA_DIR.")
    if not found:
        return Check("owa_source", "error", "New Outlook holds no offline mail on this PC",
                     "In New Outlook: Settings > General > Offline, turn on offline mail. If it cannot be "
                     "switched on, your IT department may have disabled it.")
    import importlib.util

    if importlib.util.find_spec("ccl_chromium_reader") is None:
        return Check("owa_source", "error", "ccl_chromium_reader is not installed in this Python",
                     "Reinstall new-outlook-mcp on Windows; the dependency is installed on Windows only.")
    try:
        current = found[0] / "CURRENT"
        with open(current, "rb") as fh:
            fh.read(16)
    except PermissionError:
        return Check("owa_source", "error", f"this process ({sys.executable}) may not read New Outlook's data",
                     "Run sync as the Windows user who uses Outlook.")
    except OSError:
        pass  # no CURRENT file: the sync will say what it can read
    return Check("owa_source", "ok", f"{len(found)} offline database folder(s) of New Outlook found and readable")


def check_windows_outlook() -> Check:
    version = windows_outlook_version()
    if not version:
        return Check("outlook_app", "warning", "New Outlook for Windows (Microsoft.OutlookForWindows) not found",
                     "Drafts open in the default mail app.")
    return Check("outlook_app", "ok", f"New Outlook {version}; drafts open in the default mail app")


def run_windows_checks(db: Path | None = None) -> list[Check]:
    checks = [check_owa_source(), check_windows_outlook(), check_freshness(db or paths.db_path())]
    checks.append(Check("agents", "skipped", "scheduled sync is not implemented on Windows yet",
                        "Run `new-outlook sync --source owa` by hand when you want newer mail."))
    return checks


def check_agents() -> list[Check]:
    out = []
    for label, what in ((launchd.LABEL, "periodic sync"), (launchd.WATCH_LABEL, "file watcher")):
        p = launchd.plist_path(label)
        name = "agent_" + ("watch" if label == launchd.WATCH_LABEL else "sync")
        if not p.exists():
            out.append(Check(name, "warning", f"{what} LaunchAgent not installed",
                             "`new-outlook launchd install --via-uv" + (" --watch`" if "watch" in name else "`")))
            continue
        try:
            with open(p, "rb") as fh:
                args = plistlib.load(fh).get("ProgramArguments", [])
        except (OSError, plistlib.InvalidFileException) as exc:
            out.append(Check(name, "warning", f"cannot read {p}: {exc}"))
            continue
        if args and Path(args[0]).name == "uv":
            out.append(Check(name, "ok", f"{what} LaunchAgent installed, runs through uv"))
        else:
            out.append(Check(name, "warning", f"{what} LaunchAgent does not run through uv",
                             "Unless its Python has Full Disk Access, reinstall it with `--via-uv`."))
    return out


def check_learned(sizes: set[tuple[int, int]]) -> Check | None:
    """Say when the cache is read with a layout learned on this Mac, and which fields it does not read."""
    from . import layouts
    from .importers import hxformat

    learned = {e["build"]: e for k in sizes if (e := layouts.learned_for(*k))}
    if not learned:
        return None
    unread = sorted({f"{hxformat_name(c)} {f}" for c, fs in sizes for f in hxformat.unknown_fields(c, fs)})
    names = ", ".join(learned)
    reports = "; ".join(e.get("report", "") for e in learned.values())
    fix = ("Add the proposal in the report to importers/hxformat.py so the code knows this layout "
           f"(paste the report into a Claude session). Report: {reports}")
    if unread:
        return Check("hxstore_learned", "warning",
                     f"reading Outlook's cache with a layout learned on this Mac ({names}); not read yet: {', '.join(unread)}",
                     "Those fields stay empty for new mail until they can be placed. A flag that is never set "
                     "cannot be placed: flag or mark a few messages, then `new-outlook layouts forget "
                     f"'{next(iter(learned))}'` and sync to learn again. " + fix)
    return Check("hxstore_learned", "ok", f"reading Outlook's cache with a layout learned on this Mac ({names}); "
                 "every field placed", fix)


def hxformat_name(cls: int) -> str:
    from .layoutprobe import _cname

    return _cname(cls)


def run_checks(db: Path | None = None, *, layout: bool = True) -> list[Check]:
    if sys.platform == "win32":
        return run_windows_checks(db)
    from . import layouts

    layouts.ensure_loaded()
    hxd = paths.hxstore_path()
    checks = [check_access(hxd)]
    if layout and checks[0].status == "ok":
        checks.append(check_layout(hxd, outlook_version()))
        learned = check_learned(getattr(checks[-1], "sizes", set()))
        if learned:
            checks.append(learned)
    checks.append(check_outlook_app())
    checks.append(check_freshness(db or paths.db_path()))
    if sys.platform == "darwin":
        checks.extend(check_agents())
    return checks


def report(checks: list[Check]) -> dict:
    worst = "error" if any(c.status == "error" for c in checks) else (
        "warning" if any(c.status == "warning" for c in checks) else "ok")
    return {"status": worst, "process": f"{sys.executable} (pid {os.getpid()})",
            "checks": [asdict(c) for c in checks]}
