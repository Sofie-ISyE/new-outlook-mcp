# New Outlook for Windows

The server also runs on Windows 11 with **New Outlook for Windows** (the `Microsoft.OutlookForWindows` app, not classic Outlook). It reads the offline copy of your mailbox that New Outlook keeps on disk, through a separate importer: the `owa` source. Everything else (archive, search, calendar, privacy rules, the MCP tools) is shared with the Mac version.

## What it reads

New Outlook for Windows is Outlook on the web in an Edge WebView. Its offline mail is Chromium IndexedDB:

```
%LOCALAPPDATA%\Microsoft\Olk\EBWebView\<profile>\IndexedDB\
    https_outlook.office.com_0.indexeddb.leveldb      (newer installs: https_outlook.cloud.microsoft_0...)
    https_outlook.office.com_0.indexeddb.blob
```

Each signed-in mailbox has a database `owa-offline-data-<uuid>` with the stores `folders`, `messages`, `messageBodies`, `calendars` and `events`. The values are Exchange Web Services JSON. Sync copies the LevelDB and blob folders to a snapshot, reads only the copy with [ccl_chromium_reader](https://github.com/cclgroupltd/ccl_chromium_reader), and deletes the copy afterwards. Outlook's own files are never opened for anything but copying.

| Archive field | From |
|---|---|
| Message-ID (merging) | `messageBodies.InternetMessageId` |
| Body | `NormalizedBody` (HTML), else `UniqueBody`/`Body`, else the list `Preview` |
| Sender, recipients | `From`, `Sender`, `ToRecipients`, `CcRecipients`, `BccRecipients` |
| Folder | `ParentFolderId` resolved through `folders` into a path below the mailbox root |
| State | `IsRead`, `Importance`, `Flag.FlagStatus`, `Categories` (follow Outlook on every sync) |
| Events | `events`: one record per occurrence (`CalendarItemType` Single, Occurrence, Exception); series masters are skipped |

What is not available offline:

- **Attachment files.** They are listed with name, type and size, but New Outlook downloads them only when you open them, so `get_attachment` reports them as not stored locally.
- **Older mail.** New Outlook keeps a window of recent mail offline (Settings > General > Offline sets how much). Mail outside that window is not on disk.
- **Recurrence rules.** The store holds expanded occurrences, so each one is imported as its own event.

## Install

Requires Python 3.12 or 3.13 and Git. With [uv](https://docs.astral.sh/uv/) (`winget install astral-sh.uv`):

```powershell
git clone https://github.com/michalhron/new-outlook-mcp.git
cd new-outlook-mcp
uv venv --python 3.13
uv pip install -e .
.venv\Scripts\new-outlook.exe sync --source owa
.venv\Scripts\new-outlook.exe doctor
```

`ccl_chromium_reader` is not on PyPI. It is pinned to a commit in `pyproject.toml` and installed on Windows only. Installing with uv applies the overrides in `[tool.uv]`, which fetch its `ccl_simplesnappy` dependency as a zip and skip `zstd` (only needed for browser caches, and without a build for ARM PCs).

Connect Claude Code:

```powershell
claude mcp add new-outlook --scope user -- "<full path>\.venv\Scripts\new-outlook-mcp.exe"
```

## Differences from the Mac version

- `sync --source all` (and `sync_now` with `all`) means `owa` and `ics` on Windows; the Mac sources are not reported as missing.
- **No background sync yet.** There is no launchd on Windows and no Windows scheduler support, so run `new-outlook sync --source owa` when you want newer mail, or ask Claude to run `sync_now`. `new-outlook launchd` refuses to run.
- `doctor` checks the `owa` source and the Outlook package instead of Full Disk Access, the HxStore layout and the LaunchAgents.
- **Drafts** open through the `mailto:` handler with `os.startfile`, so they open in your default mail app. Files cannot be attached automatically: the draft opens without them and File Explorer shows them so you can drag them in.
- `fetch_from_outlook` operates the Outlook for Mac window and says it is not available on Windows.
- The archive and logs default to `%LOCALAPPDATA%\new-outlook-mcp`. `config.toml` is protected by the folder's permissions; Windows has no POSIX file modes.

## If Claude runs inside the Claude desktop app

The Claude desktop app for Windows is a packaged app. Windows redirects its writes under `%LOCALAPPDATA%` and `%APPDATA%` into the app's private storage, so an archive created by an MCP server that Claude started is not the one your own terminal sees, and the other way round. Keep the archive outside AppData and use the same location everywhere:

```powershell
[Environment]::SetEnvironmentVariable('NEW_OUTLOOK_HOME', "$HOME\.new-outlook-mcp", 'User')
claude mcp add new-outlook --scope user -e "NEW_OUTLOOK_HOME=$HOME\.new-outlook-mcp" -- "<full path>\.venv\Scripts\new-outlook-mcp.exe"
```

For the same reason, if `uv` fails while installing Python with "Missing expected target directory", set `UV_PYTHON_INSTALL_DIR` to a folder outside AppData.

## Checking without showing mail

`new-outlook doctor` and the sync summary report counts only. The `owa` importer never logs message content or Exchange ids: its warnings carry counts and exception type names, and its source keys are hashes of the item ids.
