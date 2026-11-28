# Windows Search

OneNote's `FindPages` searches through Windows Search.

- It finds indexed pages only.
- It returns pages from Deleted Pages. Filter them out with `isInRecycleBin`.
- With a section or section group as the start node, it returns that node as the root, without its notebook element.
- A Deleted Pages or Recycle Bin scope returns nothing.
- The query takes Windows Search syntax: `OR`, `NOT`, `-word`, `+word`, and property filters such as `author:x` or `System.Title:plan`.
- Unverified: text results stop at 100. One query returned exactly 100.
- Unverified: when a notebook is offline, `GetHierarchy` can fail while `FindPages` still works.
