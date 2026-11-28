# Deleting

## Page content

- `DeletePageContent(pageId, objectId)` removes an outline. (test: `EditsAPageInPlace`)
- Unverified: it removes a page-level element too, such as an image outside any outline.
- On a paragraph OE, it fails with `0x8004200E`. To remove a paragraph, re-send its outline without it. See [Updating page content](update-page-content.md). (probe)

## Pages

- `DeleteHierarchy(pageId)` moves a page to its notebook's Deleted Pages. The page gets a new ID there. (test: `DeletesPagesOnly`)
- `DeleteHierarchy(id, DateTime.MinValue, true)` deletes for good, skipping Deleted Pages. (every live test's cleanup)
- Deleting a parent page leaves its subpages in the section. (probe)
- Pages in Deleted Pages are read-only: updates and deletes fail with "The page is read-only". (probe)
- OneNote empties Deleted Pages after 60 days. (OneNote's docs)
- Unverified: in a notebook with page history turned off, a delete may skip Deleted Pages.

## Recycle Bin markers

- A page in Deleted Pages has `isInRecycleBin="true"` in the hierarchy. (test: `DeletesPagesOnly`)
- A section in the Recycle Bin carries `isInRecycleBin` on its own element, not only on its parent. (probe: every Recycle Bin section in 6 notebooks)
