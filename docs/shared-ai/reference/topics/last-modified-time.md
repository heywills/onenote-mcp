# Last-Modified Time

## API edits don't move it

- `UpdatePageContent` never changes the page's `lastModifiedTime`, in the page XML or the hierarchy. (probe: edits, then reads for 75 seconds)
- OneNote moves a new page's time by itself, about half a second after the API creates it, with no content change. Seen on 18 of 30 new pages in the OneDrive test notebook. (probe)
- On a new page with an image, it also moves `lastModifiedTime` on the image's OE and its outline within half a second. Seen on 3 of 30. (probe)
- Unverified: which other edits move it. Probably typing in OneNote, and sync.

## The expected-time guard

`UpdatePageContent` and `DeletePageContent` take `dateExpectedLastModified`.

- OneNote refuses the call with `0x80042010` when the time passed is older than the page's. (test: `RefusesAnUpdateWithAStaleTime`)
- It compares in UTC. On a UTC-8 machine:
  - the exact time, parsed as UTC, was accepted (test: `RefusesAnUpdateWithAStaleTime`)
  - the read time minus 1 second was refused (test: `RefusesAnUpdateWithAStaleTime`)
  - the same time as local time, 8 hours earlier, was refused (probe)
- `default(DateTime)` (`DateTime.MinValue`) skips the check. (every live test that updates a page)
- Parse the attribute with `DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal`. (test: `RefusesAnUpdateWithAStaleTime` uses the server's parser)
- Unverified for `DeletePageContent`: only `UpdatePageContent` was checked.

## Limits

- The value has whole seconds (`.000Z`), so the guard can miss an edit made in the same second as the read.
- The guard can't catch edits made through the API, including this server's.
