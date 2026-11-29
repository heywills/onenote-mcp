# OneNote MCP server

Lets AI assistants read, search, write, and organize your OneNote notebooks.

## Solution

Most OneNote MCP servers use the Microsoft Graph API. This one drives OneNote desktop directly, through its COM API:

| Graph API | This server |
|---|---|
| Needs an Entra app registration and consent, which some organizations restrict | Uses OneNote desktop's own sign-in |
| Different paths for personal, SharePoint, and Teams notebooks | Every notebook open in OneNote desktop |
| Metadata-heavy responses that fill the AI's context | Short summaries, and pages saved to files |
| Images behind authenticated downloads | Images saved next to the page, where the AI can see them |
| Can add to a note container, but can't replace, move, or delete one | Edits one note container and leaves the rest of the page alone |

Pages save to Markdown or HTML files, with their images. The AI edits the file, and the server applies the changes. The page keeps its links.

## Compatibility

- Windows with OneNote desktop from Microsoft 365. The Store version of OneNote has no COM API.
- Tested on OneNote 16.0.20625.20142 (64-bit)
- .NET 10 SDK, to build
- Any MCP client that runs stdio servers. The steps below use Claude Code.

## Installation

1. Clone the repo and build:
   ```powershell
   git clone https://github.com/heywills/onenote-mcp.git
   cd onenote-mcp
   dotnet publish src/OneNoteMcp -c Release -o publish
   ```
2. Register the server at user scope:
   ```powershell
   claude mcp add onenote --scope user -- "C:/path/to/onenote-mcp/publish/OneNoteMcp.exe"
   ```
   For another client, add the exe as a stdio server. For example, in Claude Desktop or Cursor:
   ```json
   { "mcpServers": { "onenote": { "command": "C:/path/to/onenote-mcp/publish/OneNoteMcp.exe" } } }
   ```
3. Restart the client and ask: `Use the onenote MCP server to list my notebooks.`

OneNote starts on the first call if it's closed.

## Usage

Ask in plain language. For example:
- `Find the Acme meeting notes where we discussed the Bynder integration`
- `Fix the typos in my Acme weekly meeting notes`
- `Save my "Acme integration decisions" page to C:\work\acme-integration-decisions.md`
- `Save C:\work\acme-weekly-status.md to the "Meeting" section in "Acme notes"`

### Tools

| Tool | Purpose |
|---|---|
| `onenote_list_notebooks` | Open notebooks |
| `onenote_list_sections` | Sections in a notebook, including section groups |
| `onenote_list_pages` | Pages in a section |
| `onenote_get_notebook_tree` | Notebooks, groups, sections, and page titles |
| `onenote_search` | Search all notebooks |
| `onenote_search_in` | Search one notebook, section group, or section |
| `onenote_get_page` | Save a page as Markdown or HTML |
| `onenote_get_page_by_link` | Save a page from a "Copy link to page" link |
| `onenote_get_page_raw` | Save a page as OneNote XML, for debugging |
| `onenote_get_page_images` | Images on a page, for the AI to see |
| `onenote_get_image` | One image from a page |
| `onenote_create_page` | New page from HTML |
| `onenote_create_page_from_markdown` | New page from Markdown |
| `onenote_edit_page` | Apply changes to a saved page |
| `onenote_append_to_page` | Add Markdown or HTML to the bottom of a page |
| `onenote_move_page` | Move a page and its subpages, or reorder it |
| `onenote_delete_page` | Move a page to Deleted Pages |
| `onenote_create_notebook` | New notebook in a OneDrive or local folder, or open the one there |
| `onenote_close_notebook` | Remove a notebook from OneNote's list, keeping its files |
| `onenote_create_section` | New section in a notebook or section group |
| `onenote_create_section_group` | New section group in a notebook or section group |
| `onenote_delete_section` | Move a section to the Recycle Bin |
| `onenote_delete_section_group` | Move a section group's sections to the Recycle Bin |

## Limits

- Notebooks must be open in OneNote desktop.
- Editing pages needs an AI app that can read and write files, such as Claude Code or Cursor. Other apps can read, create, and add to pages.
- Search finds page text after Windows Search indexes it. New pages match by title only.
- Markdown drops colors, fonts, and where note containers sit. HTML keeps them.
- Can't edit note containers with ink, attached files, audio, or video.
- Can't delete a notebook. Close it instead.
- Deleted pages and sections stay in OneNote for 60 days.

See [page formats](docs/page-formats.md) for the details.

## Troubleshooting

- **"Section not found. Is the notebook open in OneNote desktop?"**: open the notebook in OneNote, then retry.
- **An image isn't downloaded**: open the page in OneNote desktop so it downloads, then retry.
- **An error ends with a code, such as "The page is read-only (0x8004200C)"**: it comes from OneNote. That one means the page is in Deleted Pages.

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md).

## License

[MIT](LICENSE). Started as a fork of [wgthomas/onenote-mcp](https://github.com/wgthomas/onenote-mcp).
