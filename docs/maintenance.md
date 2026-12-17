# Limitations and maintenance

## Known limitations

- The archive only sees what Outlook keeps on this Mac. New Outlook caches about the last two months densely, plus older items you opened or searched for. Search for old mail in Outlook to bring it into the cache, or let the `fetch_from_outlook` tool run that search ([tools.md](tools.md#fetching-older-mail)).
- `fetch_from_outlook` depends on the layout of Outlook's window and can stop working after an Outlook update. Attachment files of fetched mail still need a click in Outlook.
- Read state, folder, flag and categories of New Outlook mail are the state at the last sync. Once a message has left Outlook's cache, the archive keeps the last state it saw: a later move, or a deletion, is not noticed. Drafts usually count as unread.
- A message with copies in two folders (mail to yourself) is one archive row, shown in the folder of the received copy.
- Flag, importance and categories are known for mail seen in New Outlook's cache only, not for mail that exists only in the legacy archive.
- Bcc recipients are known only for mail you sent, from its Sent Items copy.
- Recurring events in New Outlook: every repeat pattern and deleted occurrences are decoded. An occurrence that was moved or edited still shows at its original time, because the cache does not hold where it went. A published ICS feed has those too ([calendar.md](calendar.md)).
- An event you just created appears after the sync that follows Outlook saving it to the server.
- A meeting you declined disappears from New Outlook's cache, so it is not in the archive's calendar unless a sync saw it before you answered.
- Orphan files carry the date of the file and have no sender or folder.
- Free/busy covers only your own calendar.
- Changes in Outlook reach its cache file within about a minute, and the archive with the sync after that. (`hxcore.hfl` turned out to be a diagnostic log, not a journal, so there is nothing fresher to read.)
- The body of a New Outlook message is the part that message added. Quoted history is left out unless that is all Outlook stored.
- Folders are flat, by name: where New Outlook stores nesting has not been found.
- Search by meaning has no similarity cutoff, does not re-embed messages that a later sync completes, and does not cover orphan files. See [semantic-search.md](semantic-search.md#limits).

## When an Outlook update changes the cache

New Outlook's cache format is undocumented and can change with any update. Most updates add a few bytes to some record classes, which moves the fields after that point. The importer checks the fixed size of every class it reads, and does not read a size it does not know.

**Usually the sync fixes this itself.** When a size is new, the sync learns the new layout before importing anything (`layouts.py`):

1. **From the archive.** Right after an update, the cache still holds hundreds of messages the archive already knows. For each field, every place it could have moved to is scored against those values. A field counts as placed only when one place clearly wins.
2. **From fingerprints.** Some fields have no evidence in the archive, such as a flag nobody has set yet. After every sync, the importer saves how often each bit of each record class is set (`layout-fingerprints.json`, bit frequencies only, no mail). An inserted byte moves the bytes around a field with it, so the bytes around the field look the same before and after, just shifted. A field is placed this way only when one place matches clearly better than the others, and never against the archive's evidence.
3. **Fields it cannot place are not read.** They stay empty for new mail instead of being guessed. Subjects, senders, dates, folders and bodies keep coming in.
4. **The result is checked before use.** The copy is decoded with the new layout and compared with the archive: subjects, dates and folders must agree for 90% of the messages, and event times for 90% of the events. Only then is the layout saved in `learned-layouts.json` and used. Otherwise the import stops, as before.

The run that learns a layout ends with status `warning` and a notification that names the fields placed from fingerprints and the fields not read. `new-outlook doctor` shows a layout learned on this Mac, and lists the fields it doesn't read. `new-outlook layouts` lists learned layouts and `new-outlook layouts forget <build>` drops one. To learn it again, for example after flagging a few messages so the flag can be placed, forget it and sync. Set `NEW_OUTLOOK_LEARN_LAYOUTS=0` to turn learning off.

A learned layout lives on this Mac only. To add it to the code, take `proposal.py` from its report in `~/Library/Application Support/new-outlook-mcp/layout-probe/<time>/`, add the sizes to `BUILDS` and the offsets to `FIELDS` in `importers/hxformat.py`, and add a dated entry to [hxstore-notes.md](hxstore-notes.md). Paste the report into a Claude session to have this done. Once the code knows a layout, the code's offsets win over a learned one.

**When learning does not work,** the import stops, imports nothing from that store, and names the class, the sizes it found, and why learning failed. That happens when a message's key, subject, date, folder or sender (or the equivalent for folders, attachments and events) can't be placed, or when the check against the archive fails. Your archive stays searchable, and the legacy archive and ICS feeds keep working. Then:

1. Read the report the sync saved in `layout-probe/<time>/`. `report.txt` marks each field `found`, `derived` (from its neighbours), `fingerprint`, `ambiguous` or `no evidence`, with offsets and counts only. Run the probe by hand with `new-outlook layout-probe`, or test it on a layout already solved with `--reference 16.115 --hxstore <older copy>`.
2. If fields are ambiguous, look at them by hand. `new-outlook experiment start drift1 --kind pair` takes a copy for a before/after comparison (it also runs on an unknown layout); follow the printed steps and run `new-outlook experiment finish drift1`.
3. Update `importers/hxformat.py` as above, run the tests, then `new-outlook sync --source hxstore` and `new-outlook doctor`.

A torn copy, where Outlook wrote to the file during the copy, is retried once. If too many blocks still fail their checksums, the sync is skipped and the watcher backs off for 5 minutes. This is normal while Outlook is busy and needs no action.

Other warnings in `new-outlook status`:

| Warning | Meaning |
|---|---|
| A source returned zero records after earlier runs found some | Outlook moved or emptied the file, or the format changed. Check the paths in [getting-started.md](getting-started.md#configuration). |
| Sync lag is growing | The watcher is not running. `new-outlook launchd install --watch` restarts it. Check the logs in `~/Library/Logs/new-outlook-mcp/`. |
| Permission errors | The program that opens Outlook's files lacks Full Disk Access. Giving it to Claude is not enough. Run `new-outlook doctor`, and see [getting-started.md](getting-started.md#give-it-access-to-outlooks-files). |
| HxStore layout changed | Outlook was updated and changed its cache records, and learning the new layout did not work. Sync refuses to import rather than misread them; the message says why, and the layout probe report proposes the new offsets (see above). |
| The new record layout was learned from the archive | Outlook changed its cache records and the sync learned the new layout itself. Nothing to do; the fields it does not read yet are listed, and `new-outlook doctor` shows them too. |

## Backups

Everything the project creates lives in `~/Library/Application Support/new-outlook-mcp/`. Back up that folder. The legacy backup in `~/new-outlook-legacy-backup` is worth keeping too, since Outlook may remove the legacy data one day.

## Plans

Committed work is in [ROADMAP.md](ROADMAP.md). Ideas that are not committed are in [IDEAS.md](IDEAS.md).
