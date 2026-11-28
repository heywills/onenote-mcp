# Hierarchy and Moves

## IDs

- A page ID starts with its section's ID: page `{section}{1}{E…}` is in section `{section}{1}{B0}`.
- OneNote compares IDs without regard to case.

## Moving pages

`UpdateHierarchy` with a section's page list, from `GetHierarchy(sectionId, hsPages)`:

- Adding a page from another section, in any notebook, moves it there.
- A page that changes section gets a new ID. Its link's `page-id`, from `GetHyperlink`, stays the same, so the new ID can be found by it.
- Reordering pages within a section keeps their IDs.
- A locked target section fails with `0x8004201B`.

## Subpages

- A section lists subpages as the pages right after their parent with a deeper `pageLevel`.
- The deepest level is 3.

## Scoped reads

- `GetHierarchy` and `FindPages` with a section or section group as the start node return that node as the root, without its notebook element.
- `GetHyperlink` can fail for pages that sync just added.
