# Hierarchy and Moves

## IDs

- A page ID starts with its section's ID: page `{section}{1}{E…}` is in section `{section}{1}{B0}`. (probe)
- OneNote compares IDs without regard to case. (no live test)

## Notebook names

- A notebook's `name` is its folder name. `nickname` is the name OneNote shows, and the same as `name` until the notebook is renamed. `GetHierarchy` and `FindPages` both return it. (probe)
- `UpdateHierarchy` with a new `nickname` renames the notebook and keeps its folder name. (test: `CreatesAndClosesNotebooks`)
- A local notebook closed and reopened loses its nickname: it shows its folder name again. Unverified for OneDrive and SharePoint notebooks. (test: `CreatesAndClosesNotebooks`)

## Creating notebooks and sections

- `OpenHierarchy(folderPath, "", out id, cftNotebook)` opens the notebook at that path, or creates it. A OneDrive or SharePoint URL works. (every live test)
- A local folder path also works, and the new notebook gets its own Deleted Pages. (probe)
- OneNote's own notebooks sit in `https://<tenant>-my.sharepoint.com/personal/<user>/Documents/OneNote/<name>/` in a work OneDrive, `https://d.docs.live.net/<id>/Documents/<name>/` in a personal OneDrive, and `https://<tenant>.sharepoint.com/sites/<site>/SiteAssets/<name>/` on a team site. (probe: `GetHierarchy` paths of notebooks OneNote created)
- A notebook created on a personal OneDrive syncs, and so do sections and pages added right after. One first sync left a section stuck, and three retries didn't repeat it: see `0xE000089E` in [Error codes](error-codes.md). (probe)
- A notebook's ID changed once while it was open, during sync tests. Its section and page IDs stayed. Cause unknown. (probe)
- An open notebook's path, with a trailing slash or other case, returns its ID. (probe)
- Any folder becomes a notebook, even one with other files. A missing parent folder is created. A relative path fails with `0x80042006`. (probe)
- A new local notebook's folder stays empty until a section is added. Then it has a `.onetoc2` file. (probe; test: `CreatesAndClosesNotebooks` checks the `.onetoc2` after a section)
- A reopened OneDrive notebook lists no sections at first. They appear within seconds. (probe)
- COM can't delete a notebook. `CloseNotebook` only removes it from the list. (probe)
- A closed notebook's ID is gone. Reopening it gives a new ID. (test: `CreatesAndClosesNotebooks`)
- A OneDrive section created and deleted before its upload finishes comes back when sync runs, with a new ID. (probe)
- `OpenHierarchy("Name.one", parentId, out id, cftSection)` creates a section at the end of a notebook or section group. `cftFolder` with a bare name creates a section group. (test: `CreatesAndDeletesSections`)
- A name already used there, ignoring case, opens the existing section or group. (test: `CreatesAndDeletesSections`)
- A section and a section group can share a name. (probe)
- A section name without `.one` fails with `0x80042004`. A section or notebook as the parent fails with `0x80042014`. (probe)
- A `/` or `\` in the name creates nested section groups. A `..` segment becomes `__`, `#` becomes `_`, and `?` fails with `0x80042006`. (probe)

## Moving pages

`UpdateHierarchy` with a section's page list, from `GetHierarchy(sectionId, hsPages)`:

- Adding a page from another section moves it there. (test: `MovesPagesBetweenSections`) Unverified across notebooks.
- A page that changes section gets a new ID. Its link's `page-id`, from `GetHyperlink`, stays the same, so the new ID can be found by it. (test: `MovesPagesBetweenSections`)
- Reordering pages within a section keeps their IDs. (probe)
- Unverified: a locked target section fails with `0x8004201B`.

## Subpages

- A section lists subpages as the pages right after their parent with a deeper `pageLevel`. (probe)
- The deepest level is 3. (no live test)

## Scoped reads

- `GetHierarchy` and `FindPages` with a section or section group as the start node return that node as the root, without its notebook element. (probe; test: `FindsNewPagesByTitle` checks the server still names the notebook)
- Unverified: `GetHyperlink` can fail for pages that sync just added.
