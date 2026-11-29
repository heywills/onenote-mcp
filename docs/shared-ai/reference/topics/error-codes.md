# Error Codes

The HRESULTs OneNote's COM API returns, as `COMException.HResult`.

| Code | Meaning |
| ---- | ------- |
| `0x80042000` | The XML is malformed |
| `0x80042001` | The XML is invalid for the OneNote schema |
| `0x80042004` | Section not found |
| `0x80042005` | Page not found |
| `0x80042006` | File not found |
| `0x80042007` | Couldn't insert the image |
| `0x80042009` | Couldn't insert the HTML: text elements take inline HTML only |
| `0x8004200B` | The section is read-only |
| `0x8004200C` | The page is read-only, as every page in Deleted Pages is |
| `0x8004200E` | Page object not found, such as a paragraph passed to `DeletePageContent` |
| `0x8004200F` | OneNote hasn't downloaded this image yet |
| `0x80042010` | The page changed since it was read: the expected last-modified time is older than the page's |
| `0x80042011` | Section group not found |
| `0x80042014` | Object not found |
| `0x80042015` | Notebook not found |
| `0x80042017` | Invalid name |
| `0x80042019` | Invalid search query |
| `0x8004201B` | The section is password-protected and locked, such as in `UpdateHierarchy` |
| `0x8004201C` | Blocked by policy |
| `0x8004201D` | OneNote hasn't synced this content yet |
| `0x800706BA`, `0x800706BE`, `0x80010108` | RPC errors: OneNote closed or restarted. See [COM interop](com-interop.md). |

## Seen live

- `0x80042005` for a bad page ID. (test: `ReportsOneNoteErrors`)
- `0x80042010` for a stale expected time. (test: `RefusesAnUpdateWithAStaleTime`)
- `0x80042001` for a Position without `z`, a Size without `height`, or an empty Outline. (probe)
- `0x8004200E` from `DeletePageContent` on a paragraph. (probe)
- The others come from the names in OneNote's API docs.

## Sync errors

OneNote shows these in its window, not through COM.

- `0xE000089E bb8p1`: "can't sync your notes right now". Seen once on a section in a new personal-OneDrive notebook. It stayed stuck through retries, even for pages typed by hand. Microsoft doesn't document it. (probe)
- `0xE0001474 31x4j`: "the server is busy". Cleared by a second Shift+F9. (probe)

## Refusals that change nothing

- `0x80042001`, `0x8004200E`, and `0x80042010` leave the page as it was. (test: `RefusesAnUpdateWithAStaleTime` for `0x80042010`; probe for the rest)
- Unverified: the other update errors above, such as `0x80042007`, also leave it as it was. OneNote seems to apply an update whole.
- Unverified: an RPC error can come after OneNote applied the update.
