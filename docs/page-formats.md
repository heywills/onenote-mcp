# Page formats

How the tools read and write pages, and what each format keeps.

## Reading pages

The read tools save to `outputPath`, an absolute file path, and return the path. Images go full size into a folder next to the page: `page.md` gets `page_images`. Pass `inline=true` to get the page as Markdown in the response instead, with callback IDs for the image tools. Results over 10,000 characters fail.

Markdown keeps headings, nested lists, tables, code, inline formatting, links, and images. `format=html` also keeps:
- Colors, highlights, fonts, and sizes
- Alignment and indented paragraphs
- Table header rows and cell shading
- Image sizes
- OneNote's line spacing and indents, with stand-ins for Aptos, Calibri, Segoe UI, and Lucida Console where the browser lacks them
- Where each note container sits, so a margin note stays beside its text. Each is a `div class="outline"`: to edit such a page, add text inside a div, or it lands over the main text. An image placed freely on such a page comes back inside a note container of its own. Containers in one column, each below the last, flow top to bottom instead.

An image OneNote hasn't downloaded yet shows as `[Image N: reason]`, with any text OneNote recognized in it. Open the page in OneNote desktop, then save it again.

## Creating pages

The create tool takes the body inline or from `inputPath`, an absolute UTF-8 file path. The title comes from the `title` parameter, the Markdown's leading `# ` heading, or the HTML's `<title>`. With none, the page is untitled, and OneNote lists it by its first line. An untitled page reads back with a bare `#` or an empty `<title>`.

`onenote_get_page`, `onenote_get_page_by_link`, `onenote_create_page`, and `onenote_append_to_page` take `format`: `markdown` or `html`. A path ending in `.md`, `.html`, or `.htm` sets it, and a `format` that disagrees is refused. Inline content, and other paths, need `format`. Inline reads are Markdown only.

Local PNG, JPEG, GIF, BMP, and TIFF images are embedded:
- From a file: images inside the file's folder, by relative path
- Inline: absolute paths only
- Images over 10 MB are shrunk.

These stay links, and the result counts both:
- Web images
- Network shares and mapped network drives, and every image of a file on a share
- Files outside the folder, and links that lead out of it
- Files over 50 MB, and images that would push the page past 50 MB
- Images inside headings, links, formatting, or table headers

## Editing pages

Save the page with `onenote_get_page` and `edit=true`, change the file, then pass it to `onenote_edit_page`. The page keeps its ID and links.
- A marker comment before each note container splits the file. Change the text under a marker to replace that note container. Remove the text and keep the marker to delete it. A missing marker refuses the edit.
- A note container saved with no text, such as ink, stays. Edits don't move note containers.
- Text before the first marker, or under a bare `<!-- onenote-outline -->`, goes in a new note container at the bottom. Change the title to rename the page.
- Only changed note containers are rewritten. Their paragraphs are recreated, so links to them break. From Markdown, they lose what Markdown can't hold, such as colors: use `format=html` to keep it.
- Refuses note containers with ink, attached files, audio, or video. Ones with images that couldn't be saved, or can't be added again, can be deleted but not changed.
- Refuses note containers that changed in OneNote since the save. Save the page again before another edit.
- Images outside any note container can be deleted, not changed.
- The result's `deleted` names each deleted note container and image by its first line of text.

## Appending to pages

`onenote_append_to_page` adds Markdown or HTML to the bottom of a page, keeping its ID. It takes the body inline or from `inputPath`, with images as the create tools take them.
- The content joins the end of the note container that reaches furthest down the page.
- It goes in a new note container below instead when something else on the page reaches lower, when that note container holds ink or an attached file, or when OneNote refuses it. The result's `placed` says which.
- An edit in OneNote in the same second as the append can be lost.
- Margin notes in HTML flatten into the content.

## Tags

Pages keep their OneNote tags:
- Checkbox tags (To Do, Attendance) are task items in Markdown: `- [ ]` and `- [x]`. Creating from Markdown turns task items into To Do checkboxes.
- Other tags (Important, Question) are labels in brackets, such as `[Important]`. Creating from Markdown keeps them as text.
- HTML keeps tags with `data-tag` attributes, so `onenote_create_page` restores them.

## Search

Search matches page titles that contain every query word, then page text through Windows Search, which finds indexed pages only. Title matches come first, then text matches, each newest first, up to `maxResults` (20).
- Title search finds new pages that Windows Search hasn't indexed yet.
- A query with `OR`, `NOT`, `-word`, `+word`, or a property filter such as `author:x` searches text only.
- Deleted pages are skipped.

## Moving pages

`onenote_move_page` moves a page and its subpages to a section in any notebook, at the end or after `afterPageId` as that page's sibling. Pass the page's own section to reorder it. Pages that change section get new IDs, and the result lists each old and new ID. Their "Copy link to page" page-id stays the same.

## Deleting pages

`onenote_delete_page` moves a page to its notebook's Deleted Pages, where OneNote keeps it for 60 days. It refuses sections and notebooks. The page's subpages stay in the section.

## Notebooks

`onenote_create_notebook` takes the notebook's folder, ending in its name: a OneDrive or SharePoint URL, or an absolute local path. It opens a notebook already there, and its `status` says which.
- OneNote keeps notebooks in `Documents/OneNote` in a work OneDrive, `Documents` in a personal OneDrive, and `SiteAssets` on a team site.
- Refuses a local folder with other files, or one OneDrive syncs, such as a SharePoint library. The error names the web URL to pass instead, so OneNote syncs the notebook itself.
- A web URL's status is "created or opened": OneNote doesn't say which.

COM can't delete a notebook. `onenote_close_notebook` undoes a mistake, and leaves the files.

## Sections and section groups

`onenote_create_section` and `onenote_create_section_group` refuse a name already used in that notebook or group, ignoring case.

`onenote_delete_section` and `onenote_delete_section_group` move sections to the notebook's Recycle Bin, where OneNote keeps them for 60 days.
- A deleted group's sections, nested ones too, go there loose, without the group. OneNote renames one whose name is already there.
- They refuse the Recycle Bin, Deleted Pages, and sections already in the Recycle Bin. OneNote deletes those for good.

## Markdown limits

Markdown can't hold everything a OneNote page can:
- Indented paragraphs outside a list come back flush, because indented Markdown reads as code.
- An image in a paragraph splits it: text, image, text. In a list item, it moves below the item text.
- A hard line break splits a paragraph in two, and becomes a space in a list item. OneNote drops line breaks inside a paragraph.
- Headings, tables, and code inside a quote lose the quote. Nested quotes flatten to one level.
- Code blocks lose their language, and OneNote stores a tab in code as 8 spaces.
- Note containers come one after another, so a margin note follows the main text.
- Numbered lists start at 1. Separate lists alternate between `1.` and `1)` in OneNote, so each restarts.
- Bold covering a whole table header cell is dropped, since the header row is already bold. So is italic covering a whole h4 or h6 heading.
- Tags in table cells, checkboxes on headings, labels on empty paragraphs, and a To Do's bullet don't survive.

Both formats drop ink and paragraph spacing, and tags on plain code lines and on paragraphs that hold only an image. OneNote also rewrites some markup (`#FF0000` becomes `red`) and drops trailing spaces.
