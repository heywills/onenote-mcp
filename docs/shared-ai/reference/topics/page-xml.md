# Page XML

How OneNote stores content, and what it rewrites, all checked live.

## Text and formatting

- `one:T` holds inline HTML only. Block structure is OEs.
- Whole-line formatting moves to the OE's `style` attribute. Inline formatting becomes styled spans.
- OneNote splits a paragraph into several T runs: where only the color or font changes, and around the cursor. A T can carry its own style.
- OneNote rewrites `#FF0000` to `red`, copies alignment into the OE style, line-wraps styles, adds `lang` attributes, and trims trailing spaces.
- A bare `<br>` in a T is dropped. A `<br>` followed by a newline is kept, as `<br />`.
- `&nbsp;` is kept.
- A tab in code is stored as 8 spaces.
- A style that is italic, such as Quote, h4, or h6, has its italic copied onto the text.
- Bare URLs are turned into links.

## Lists

- `numberSequence` picks the numeral style: 0 = `1.`, 1 = `I.`, 2 = `i.`, 3 = `A.`, 4 = `a.`, 5 = `1st`, 6 = `One`.
- The number text can be a letter or roman numeral, such as `a.` or `iv.`.
- Numbering continues across sibling lists with the same `numberFormat`, even with paragraphs between them. Alternating `##.` and `##)` restarts each list at 1.
- Nested lists under different parents restart on their own.

## Structure

- A page without a `Title` element is named after its first line, so that line repeats the name.
- Schema order: `TagDef`s, then `QuickStyleDef`s, then the rest. QuickStyleDefs must sit together, before the content.
- An image is its own OE: `<one:Image format="png|jpg"><one:Size …/><one:Data>base64</one:Data></one:Image>`. An OE can hold a List and an Image.
- A table's header row is marked by `hasHeaderRow="true"`. Cell shading is `shadingColor` as `#RRGGBB`.
- An outline's Size has `isSetByUser="true"` only when the user set its width. Otherwise OneNote grows the outline to fit.

## Tags

- A page lists its tags as `TagDef`s. Each tagged OE holds `Tag`s that point to one by index.
- Checkbox symbols seen in real pages: 3 (To Do) and 94 (Attendance, Discuss with). Nothing else marks a tag as a checkbox.

## Elements in real pages

A scan of 600 recent pages found these:

- Inside outlines: Position, Size, OEChildren, OE, T, List, Bullet, Tag, Table, Columns, Column, Row, Cell, Image, CallbackID, OCRData, OCRText, OCRToken, Number, Meta, and InsertedFile (on 4 pages)
- At page level: PageSettings, QuickStyleDef, Outline, Title, TagDef, Meta, MeetingInfo, and Image
- No ink. Where ink sits in the XML is unverified.
