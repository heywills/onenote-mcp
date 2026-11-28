# Last-Modified Time

## API edits don't move it

- `UpdatePageContent` never changes the page's `lastModifiedTime`, in the page XML or the hierarchy.
- Checked for 75 seconds after edits.
- Unverified: which edits do move it. Probably typing in OneNote, and sync.

## The expected-time guard

`UpdatePageContent` and `DeletePageContent` take `dateExpectedLastModified`.

- OneNote refuses the call with `0x80042010` when the time passed is older than the page's.
- It compares in UTC. On a UTC-8 machine:
  - the exact time, parsed as UTC, was accepted
  - the same time as local time, 8 hours earlier, was refused
  - the read time minus 1 second was refused
- `default(DateTime)` (`DateTime.MinValue`) skips the check.
- Parse the attribute with `DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal`.

## Limits

- The value has whole seconds (`.000Z`), so the guard can miss an edit made in the same second as the read.
- The guard can't catch edits made through the API, including this server's.
