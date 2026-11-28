# Links

## "Copy link to page"

It gives two links:

- `onenote:https://…/Section.one#Page%20title&section-id={…}&page-id={…}&end` (test: `OpensPageByLink`)
- `https://…/_layouts/…Doc.aspx?…wd=target(Section.one|{section-id}/Page title|{page-id}/)` (probe)

Facts:

- The title in the link drops `&` and `#`. A page titled "Q&A #1 50% done" gets `#QA%201 50% done`, and the link still opens it. (test: `FollowsAPageLinkReadFromAPage`)
- The title after `#` can hold raw spaces. (probe)
- The `page-id` survives a move to another section. See [Hierarchy and moves](hierarchy.md). (test: `MovesPagesBetweenSections`)

## How OneNote stores links

- A link to a page in the same notebook, written as `onenote:https://…/S.one#P&section-id={…}&page-id={…}&end`, is stored in a relative form: `onenote:#P%20…&section-id=%7B…%7D&page-id=%7B…%7D&end&base-path=https://…/S.one`. (test: `FollowsAPageLinkReadFromAPage`)
- A `\\server\share` link is stored as `file://server/share`. (test: `RoundTripsMarkdownThroughOneNote`)
