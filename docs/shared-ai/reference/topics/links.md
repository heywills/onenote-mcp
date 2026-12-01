# Links

## "Copy link to page"

It gives two links:

- `onenote:https://…/Section.one#Page%20title&section-id={…}&page-id={…}&end` (test: `OpensPageByLink`)
- `https://…/_layouts/…Doc.aspx?…wd=target(Section.one|{section-id}/Page title|{page-id}/)` (probe)

Facts:

- `GetHyperlinkToObject` gives the first link, `GetWebHyperlinkToObject` the second. (test: `OpensPageByLink`)
- The page XML can't build the web link: its `wdpartid` and `wdsectionfileid` aren't in it. (probe)
- In a local notebook, `GetWebHyperlinkToObject` returns an empty string, without an error. (test: `ReadsALocalPageWithoutAWebLink`)
- The title in either link can hold `--`. Written as `-%2D`, SharePoint's redirect turns it back into `--`, so the link opens the same URL. (probe) Unverified: OneNote desktop opening an `onenote:` link with `-%2D`.
- The title in the link drops `&` and `#`. A page titled "Q&A #1 50% done" gets `#QA%201 50% done`, and the link still opens it. (test: `FollowsAPageLinkReadFromAPage`)
- The title after `#` can hold raw spaces. (probe)
- In a local notebook, the first link is `onenote:///\\HOST\…\Section.one#…`. It can name the folder through a share, such as `\\HOST\Users` for `C:\Users`, and drop the backslash after the share (`\\HOST\Usersname\…`), so it doesn't match the section's `path`. (probe)
- `onenote_get_page_by_link` reads only links to notebooks on the web, not local ones. (probe)
- The `page-id` survives a move to another section. See [Hierarchy and moves](hierarchy.md). (test: `MovesPagesBetweenSections`)

## How OneNote stores links

- A link to a page in the same notebook, written as `onenote:https://…/S.one#P&section-id={…}&page-id={…}&end`, is stored in a relative form: `onenote:#P%20…&section-id=%7B…%7D&page-id=%7B…%7D&end&base-path=https://…/S.one`. (test: `FollowsAPageLinkReadFromAPage`)
- A `\\server\share` link is stored as `file://server/share`. (test: `RoundTripsMarkdownThroughOneNote`)
- `UpdatePageContent` auto-links plain-text URLs and Windows paths, even in code font. A path link stops at the first space: `\\server\my share` links `\\server\my`. `&#92;` entities, split spans, and an `<a>` without `href` don't stop it. Only an invisible character, such as a word joiner, does. (probe)
