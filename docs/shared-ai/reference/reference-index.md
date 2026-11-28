# Reference Index

Verified facts about the systems this server calls. Details are in each topic.

## OneNote COM

- [COM interop](topics/com-interop.md): `Application2Class` only, one call at a time, reconnect after RPC errors
- [Error codes](topics/error-codes.md): what each HRESULT means, and which ones change nothing
- [Page XML](topics/page-xml.md): how OneNote stores and rewrites text, formatting, lists, tags, and tables
- [Updating page content](topics/update-page-content.md): an outline sent by ID replaces all its paragraphs; ID-only stubs wipe text
- [Last-modified time](topics/last-modified-time.md): API edits never move it; the expected-time guard compares in UTC
- [Deleting](topics/deleting.md): `DeletePageContent` removes outlines, not paragraphs; Deleted Pages is read-only
- [Hierarchy and moves](topics/hierarchy.md): a page that changes section gets a new ID, but its link's page-id stays
- [Links](topics/links.md): "Copy link to page" formats, and how OneNote stores links
- [Images](topics/images.md): missing images, recognized text, and what `GetBinaryPageContent` returns

## Windows Search

- [Windows Search](topics/windows-search.md): `FindPages` returns Deleted Pages and indexed pages only

## Windows files

- [Windows files](topics/windows-files.md): network paths send credentials, OneDrive placeholders, names Windows changes

## Libraries

- [Markdig](topics/markdig.md): parsing that surprised us
