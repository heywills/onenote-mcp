# Windows Search

OneNote's `FindPages` searches through Windows Search.

- It finds indexed pages only. A page created moments ago isn't indexed yet. (test: `FindsNewPagesByTitle`)
- It returns pages from Deleted Pages. Filter them out with `isInRecycleBin`. (probe: a search for test pages returned 16 deleted ones; test: `DeletesPagesOnly` checks the server skips them)
- With a section or section group as the start node, it returns that node as the root, without its notebook element. (probe; test: `FindsNewPagesByTitle` checks the server still names the notebook)
- A Deleted Pages or Recycle Bin scope returns nothing. (probe)
- The query takes Windows Search syntax: `OR`, `NOT`, `-word`, `+word`, and property filters such as `author:x` or `System.Title:plan`. (Windows Search docs)
- Unverified: text results stop at 100. One query returned exactly 100.
- Unverified: when a notebook is offline, `GetHierarchy` can fail while `FindPages` still works.
