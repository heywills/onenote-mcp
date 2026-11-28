# Markdig

Probes against Markdig with this repo's pipeline. Unit tests in `MarkdownTests` cover the server's handling.

- With task lists on, `- [x](url) link` reads as a checked task, not a link. (probe)
- A backslash in a URL is written as `%5C`, which breaks `\\server\share` links. (probe; test: `RoundTripsMarkdownThroughOneNote`)
- CommonMark rules that mattered (CommonMark spec):
  - A list starting above 1 can't interrupt a paragraph.
  - `-` then a blank line then `  x` is an empty item.
  - Emphasis follows the flanking rules, so a `*` next to a space doesn't open or close it.
