# Contributing

## Building

The build references OneNote's interop assembly, which Office installs, so it builds only where OneNote desktop is installed.

`dotnet publish` can't copy files while an MCP client runs the server: Windows locks the exe. Close the client, or publish to another folder and point the client at it.

The build treats code complexity analyzer findings as warnings. Keep it at 0 warnings.

## Tests

```powershell
dotnet test
```

Live tests run against OneNote desktop when `ONENOTE_LIVE_FOLDER` names a OneDrive or SharePoint folder. They use the `onenote-mcp live tests` notebook there, and create it on the first run. Their pages are deleted permanently, except the delete test's page, which stays in Deleted Pages.

```powershell
$env:ONENOTE_LIVE_FOLDER = "https://contoso-my.sharepoint.com/personal/me_contoso_com/Documents/OneNote"; dotnet test
```

The folder must be a web URL: `onenote_get_page_by_link` doesn't read local notebook links.

## How it works

- Calls OneNote through `Application2Class` in OneNote's interop assembly. Late binding fails in 64-bit .NET, because OneNote registers its type library for 32-bit only.
- COM calls run one at a time, as OneNote requires.
- Converts between OneNote's page XML and Markdown (Markdig) or HTML (AngleSharp).
- [Page formats](docs/page-formats.md) covers how the tools read and write pages.
