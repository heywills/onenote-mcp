# COM Interop

- Use `Application2Class` from Office's interop assembly, version 15.0, in the GAC: `%WINDIR%\assembly\GAC_MSIL\Microsoft.Office.Interop.OneNote\15.0.0.0__71e9bce111e9429c\`. (every live test)
- Late binding fails in 64-bit .NET. OneNote registers its type library for 32-bit only. (no live test)
- OneNote handles one COM call at a time. Serialize calls. (no live test)
- These RPC errors mean OneNote closed or restarted. Create a new `Application2Class` before the next call. (no live test)
  - `0x800706BA`: RPC server unavailable
  - `0x800706BE`: remote procedure call failed
  - `0x80010108`: the object disconnected during the call
- Unverified: after an RPC error during an update, OneNote may have applied it.
- Read pages with `PageInfo.piBasic` and schema `XMLSchema.xs2013`. `piBasic` returns image callback IDs, not image data. (every live test)
