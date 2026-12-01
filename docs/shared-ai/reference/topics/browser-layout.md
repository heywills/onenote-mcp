# Browser Layout

How a browser shows OneNote's fonts and spacing, checked in Chrome on Windows against OneNote desktop.

## Fonts

- Browsers can't use Aptos. Office downloads it to `%LOCALAPPDATA%\Microsoft\FontCache\4\CloudFonts` for its own apps only, and no public font service has it. (probe)
- Text set to `font-family:Aptos` alone shows in the browser's default font, Times. (probe)
- OneNote for the web also shows Aptos text in another font, so its layout drifts from the desktop app's. Compare layouts with the desktop app. (probe)
- Calibri, Segoe UI, and Lucida Console come with Windows. (probe)

## Spacing

- A line is the font's ascent plus descent, with no gap: 1.221 × the size for Aptos (1923 + 577 of 2048), 13.43pt for 11pt. Chrome's `normal` line height matches it for Aptos and Calibri. Arial's is 1.15. (probe)
- Each indent level is 24pt. A list's bullet hangs in its indent. (probe: an export with real Aptos and 24pt indents matched every outline's height in the desktop app within 1pt)
- No space between paragraphs unless `spaceBefore` or `spaceAfter` sets it. (probe)

## Side notes

- With the export's font stand-ins, side notes on a 24,000pt page stayed within 3 lines of their places beside the main text in the desktop app. OneNote for the web drifted further. (probe)

## OneNote for the web

- A "Copy link to page" web link opens the page for editing. Keys typed there, even Ctrl+F, go into the page. Scroll only. (probe)
- The page is in a cross-origin frame loaded with a sign-in token, so scripts in the outer page can't read it. (probe)
