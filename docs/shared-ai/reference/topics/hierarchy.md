# Hierarchy and Moves

## IDs

- A page ID starts with its section's ID: page `{section}{1}{E…}` is in section `{section}{1}{B0}`. (probe)
- OneNote compares IDs without regard to case. (no live test)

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
