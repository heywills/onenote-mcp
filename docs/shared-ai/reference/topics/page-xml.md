# Page XML

How OneNote stores content, and what it rewrites.

## Text and formatting

- `one:T` holds inline HTML only. Block structure is OEs. (every live test)
- Whole-line formatting moves to the OE's `style` attribute. Inline formatting becomes styled spans. (test: `RoundTripsHtmlThroughOneNote`)
- OneNote splits a paragraph into several T runs: where only the color or font changes, and around the cursor. A T can carry its own style. (probe)
- OneNote rewrites `#FF0000` to `red` and copies alignment into the OE style. (test: `RoundTripsHtmlThroughOneNote`)
- OneNote line-wraps its own style markup differently on each read. (test: `RoundTripsHtmlThroughOneNote`)
- OneNote adds `lang` attributes and trims trailing spaces. (probe: 11 real pages copied and compared)
- A bare `<br>` in a T is dropped. (probe) A `<br>` followed by a newline is kept, as `<br />`. (test: `RoundTripsHtmlThroughOneNote`)
- `&nbsp;` is kept. (test: `RoundTripsMarkdownThroughOneNote`)
- A tab in code is stored as 8 spaces. (test: `RoundTripsMarkdownThroughOneNote`)
- A style that is italic, such as Quote, h4, or h6, has its italic copied onto the text. (test: `RoundTripsMarkdownThroughOneNote`)
- Bare URLs are turned into links. (probe)

## Lists

- `numberSequence` picks the numeral style: 0 = `1.`, 1 = `I.`, 2 = `i.`, 3 = `A.`, 4 = `a.`, 5 = `1st`, 6 = `One`. (probe)
- The number text can be a letter or roman numeral, such as `a.` or `iv.`. (probe)
- Numbering continues across sibling lists with the same `numberFormat`, even with paragraphs between them. Alternating `##.` and `##)` restarts each list at 1. (test: `RestartsEachNumberedListInOneNote`)
- Nested lists under different parents restart on their own. (test: `RestartsEachNumberedListInOneNote`)

## Structure

- A page without a `Title` element is named after its first line, so that line repeats the name. (probe)
- So is a page whose `Title` has no text. `UpdatePageContent` without the `Title` leaves it in place, so a new page keeps its empty `Title`. (test: `CreatesAnUntitledPage`)
- Schema order: `TagDef`s, then `QuickStyleDef`s, then the rest. QuickStyleDefs must sit together, before the content. (no live test)
- An image is its own OE: `<one:Image format="png|jpg"><one:Size …/><one:Data>base64</one:Data></one:Image>`. An OE can hold a List and an Image. (test: `EditsAnOutlineWithAnImage`)
- A table's header row is marked by `hasHeaderRow="true"`. Cell shading is `shadingColor` as `#RRGGBB`. (test: `RoundTripsHtmlThroughOneNote`)
- An outline's Size has `isSetByUser="true"` only when the user set its width. Otherwise OneNote grows the outline to fit. (test: `RoundTripsPositionedOutlines`)
  - That Size's width is the outline's width now, and OneNote wraps text at it. It's wider than short text: an outline holding only "Agreed" reports 74.94pt. (probe)
  - Its height is the height shown: one line of 11pt Aptos is 13.43pt. (probe)
- Paragraph spacing is `spaceBefore`/`spaceAfter` in points, on the OE or its `QuickStyleDef`. OneNote keeps it on an OE sent by `UpdatePageContent`, and keeps a list nested under a non-list OE. (test: `KeepsMarkdownSpacingAndListsUnderHeadings`)
- Spacing set in OneNote desktop lands on each OE, not the style. A page's style table is its own: no notebook or app defaults. (probe)

## Tags

- A page lists its tags as `TagDef`s. Each tagged OE holds `Tag`s that point to one by index. (test: `RoundTripsTaskItemsThroughOneNote`)
- Checkbox symbols seen in real pages: 3 (To Do) and 94 (Attendance, Discuss with). Nothing else marks a tag as a checkbox. (test: `RoundTripsHtmlThroughOneNote` for 94; probe: real pages)

## Elements in real pages

A scan of 600 recent pages found these. (probe)

- Inside outlines: Position, Size, OEChildren, OE, T, List, Bullet, Tag, Table, Columns, Column, Row, Cell, Image, CallbackID, OCRData, OCRText, OCRToken, Number, Meta, and InsertedFile (on 4 pages)
- At page level: PageSettings, QuickStyleDef, Outline, Title, TagDef, Meta, MeetingInfo, and Image
- No ink. Where ink sits in the XML is unverified.
