# Windows Files

Windows behavior, from Windows docs and the server's path checks. No live tests.

## Network paths

- Opening a UNC path or a mapped network drive sends the user's Windows credentials to that host.
- A path can reach a share in many spellings: `\\host`, `//host`, `file://host`, percent-encoded forms, or a mapped drive letter (`DriveType.Network`).

## Links

- Reading a file follows every symbolic link or junction on its path, including ones in the folders above it.
- OneDrive placeholders are reparse points, but have no `LinkTarget`.

## Names

- Windows drops a trailing dot or space from a file name, so the file lands under another name.
- A `:` in a name writes to an NTFS alternate data stream.
- `CON`, `PRN`, `AUX`, `NUL`, `COM1`-`COM9`, `LPT1`-`LPT9`, and the superscript forms `COM¹`-`COM³` and `LPT¹`-`LPT³` open devices. `NUL` resolves to a `\\.\` device path.

## Text files

- UTF-16 without a byte-order mark reads as valid UTF-8 with a NUL between characters.
