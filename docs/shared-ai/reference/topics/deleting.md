# Deleting

## Page content

- `DeletePageContent(pageId, objectId)` removes an outline or a page-level element, such as an image outside any outline.
- On a paragraph OE, it fails with `0x8004200E`. To remove a paragraph, re-send its outline without it. See [Updating page content](update-page-content.md).

## Pages

- `DeleteHierarchy(pageId)` moves a page to its notebook's Deleted Pages. The page gets a new ID there.
- `DeleteHierarchy(id, DateTime.MinValue, true)` deletes for good, skipping Deleted Pages.
- Deleting a parent page leaves its subpages in the section.
- Pages in Deleted Pages are read-only: updates and deletes fail with "The page is read-only".
- OneNote empties Deleted Pages after 60 days.
- Unverified: in a notebook with page history turned off, a delete may skip Deleted Pages.

## Recycle Bin markers

- A page in Deleted Pages has `isInRecycleBin="true"` in the hierarchy.
- A section in the Recycle Bin carries `isInRecycleBin` on its own element, not only on its parent.
