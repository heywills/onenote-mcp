# Reference Index

Verified facts about the systems this server calls. Details are in each topic.

- Checked on OneNote 16.0.20625.20142 (64-bit). After an Office update, rerun the live tests, then update this build and the one in the README.
- Each fact names its proof:
  - `(test: Name)`: a test in `tests/OneNoteMcp.Tests/LiveTests.cs`, checked on every live run
  - `(every live test)`: every live test depends on it
  - `(probe)`: checked once by hand, with no test to repeat it
  - `(no live test)`, or a source such as `(OneNote's docs)`: not checked here
  - `Unverified:`: believed, not checked

## OneNote COM

- [COM interop](topics/com-interop.md): `Application2Class` only, one call at a time, reconnect after RPC errors, a live reference keeps OneNote running, the "cleaning up" error on open, stale reads after a cold start, `SyncHierarchy` doesn't wait
- [Error codes](topics/error-codes.md): what each HRESULT means, which ones change nothing, and sync errors seen in OneNote's window
- [Page XML](topics/page-xml.md): how OneNote stores and rewrites text, formatting, spacing, lists, tags, and tables; a page with no title, or an empty one, is named after its first line
- [Updating page content](topics/update-page-content.md): an outline sent by ID replaces all its paragraphs; ID-only stubs wipe text
- [Last-modified time](topics/last-modified-time.md): API edits never move it, but OneNote moves a new page's on its own; the expected-time guard compares in UTC
- [Deleting](topics/deleting.md): `DeletePageContent` removes outlines, not paragraphs; Deleted Pages is read-only; deleting in the Recycle Bin is for good
- [Hierarchy and moves](topics/hierarchy.md): a notebook's `name` is its folder, `nickname` the name OneNote shows; creating and closing notebooks, where OneNote keeps them, personal OneDrive sync, creating sections and groups; an existing name opens the existing one; a page that changes section gets a new ID, but its link's page-id stays
- [Links](topics/links.md): "Copy link to page" formats and the COM calls that give them, how OneNote stores links, and its auto-links on write
- [Images](topics/images.md): missing images, recognized text, and what `GetBinaryPageContent` returns

## Browsers

- [Browser layout](topics/browser-layout.md): browsers can't use Aptos; OneNote's line height, 24pt indents, and paragraph spacing; OneNote for the web is no layout reference, and its link opens the page for editing

## Windows Search

- [Windows Search](topics/windows-search.md): `FindPages` returns Deleted Pages and indexed pages only

## Windows files

- [Windows files](topics/windows-files.md): network paths send credentials, OneDrive placeholders and sync folders, names Windows changes

## Libraries

- [Markdig](topics/markdig.md): parsing that surprised us
