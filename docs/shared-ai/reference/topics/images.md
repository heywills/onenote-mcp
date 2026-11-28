# Images

## Reading

- `GetBinaryPageContent(pageId, callbackId)` returns the image as base64. The callback ID comes from the `CallbackID` element in `piBasic` page XML. (test: `EditsAnOutlineWithAnImage`; `ReturnsImages` when `ONENOTE_LIVE_IMAGE_LINK` is set)
- An image that hasn't synced can come back empty, or fail with `0x8004200F`. (probe)
- OneNote can keep an image's recognized text (`OCRData`) without the image, as on older cloud notebooks. (probe)
- Callback IDs stay the same between reads of an unchanged page. (test: `EditsAnOutlineWithAnImage`)
- GDI+ can't read every type OneNote stores, such as some vector formats. (probe)

## Getting a missing image

- Unverified here: `SyncHierarchy` doesn't download a missing image. ChristianCruger/onenote-mcp reported this.
- Not tried: `NavigateTo`. It moves the user's OneNote window.

## Writing

- An image is its own OE. See [Page XML](page-xml.md).
- An update with 44 MB of images was accepted. (probe)
- Unverified: OneNote adds recognized text to a new image some time after the insert.
