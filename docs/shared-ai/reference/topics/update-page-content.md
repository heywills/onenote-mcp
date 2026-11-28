# Updating Page Content

`UpdatePageContent(xml, dateExpectedLastModified, xs2013, false)`. The XML is a `Page` with its `ID` and the elements to change.

## Changing an outline

- An Outline sent with its `objectID` replaces all of that outline's paragraphs with the ones sent. (test: `EditsAPageInPlace`)
  - Paragraphs left out are removed. (probe)
  - An OE sent with its `objectID` keeps the ID. New OEs get new IDs. (probe)
- Outlines left out of the update stay unchanged. (test: `AppendsANewOutlineBelowAnAttachedFile`)
- A Position and Size left out are kept, including `isSetByUser`. (probe)
- An OE stub with only its ID, `<one:OE objectID="x"/>`, wipes that paragraph's content. Send each OE whole. (probe)
- Re-sending an outline as read with `piBasic`, plus new OEs, keeps:
  - text, tables, and nested OEs (test: `AppendsToTheBottomOutline`)
  - images, whose bytes stay readable through `GetBinaryPageContent` (probe)
  - the table's own OE gets a new ID (probe)
- Elements checked to survive a re-send: Position, Size, Meta, Indents, Indent, OEChildren, OE, T, List, Bullet, Number, Tag, Table, Columns, Column, Row, Cell, Image, CallbackID, OCRData, OCRText, OCRToken. (probe)
- Not checked: InsertedFile, ink, and media. Don't re-send them.
- Unverified: re-sending `selected` attributes moves the user's selection.

## Renaming

- Send the `Title` with its OE's `objectID` and a new `T`. (test: `EditsAPageInPlace`)

## Adding an outline

- A Position without a Size works. (test: `AppendsANewOutlineBelowAnAttachedFile`)
- A Position needs `z`, and a Size needs `height`, or the update fails with `0x80042001`. OneNote recomputes the height. (probe; test: `RoundTripsPositionedOutlines` for a placed outline)
- An Outline with no content fails with `0x80042001`. (probe)
- An outline without a Position lands at OneNote's default spot, which can be over other outlines. (probe)

## Size

- An update with 44 MB of images was accepted, in about 4 seconds. (probe)

## Related

- [Last-modified time](last-modified-time.md) for the expected-time guard
- [Deleting](deleting.md) for removing outlines
