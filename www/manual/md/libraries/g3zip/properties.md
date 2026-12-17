# G3ZIP Properties

## Overview

This page lists the properties exposed by `G3ZIP`.

## Properties

| Property | Access | Type | Description |
|---|---|---|---|
| `Path` | Read-only | String | Full path of the active ZIP archive. |
| `Mode` | Read-only | String | Current mode (`r` for read or `w` for write). |
| `Count` | Read-only | Integer | Number of entries in the open reader archive; `0` when not in read mode. |

## ASPZip.EasyZip Compatibility Properties

| Property | Access | Type | Description |
|---|---|---|---|
| `ZipFileName` | Read/Write | String | Path to the target or source ZIP archive. |
| `BasePath` | Read/Write | String | Optional base directory used to resolve relative source paths or fallback extraction paths. |
| `DestDirectory` | Read/Write | String | Default destination directory used by `UnZip`. |
| `ExtractPath` | Read/Write | String | Alias of `DestDirectory`. |
| `AddOptions` | Read/Write | Integer | Bitmask flags controlling archive creation (`AddDirNames` = 1, `AddZipTime` = 2, `AddRecurseDirs` = 4, `AddHiddenFiles` = 8, `AddEncrypt` = 16, `AddSeparateDirs` = 32). |
| `ExtractOptions` | Read/Write | Integer | Bitmask flags reserved for extraction options. |
| `Overwrite` | Read/Write | Boolean | Controls whether `UnZip` overwrites existing files. Defaults to `True`. |
| `PathInfo` | Read/Write | Boolean | When `True`, preserves relative directory paths during `Zip`. |
| `Debug` | Read/Write | Boolean | Enables or disables compatibility debug state. |
| `Password` | Read/Write | String | Stores optional password configuration. |
| `Error` | Read-only | Integer | Status code of the last operation (`0` indicates success). |
| `LastMessage` | Read-only | String | Descriptive status or error message from the last operation. |
| `SuccessCNT` | Read-only | Integer | Number of entries processed by the last operation. |
| `ArgsCount` | Read-only | Integer | Number of arguments currently queued via `ArgsAdd`. |

## XStandard.Zip Compatibility Properties

| Property | Access | Type | Description |
|---|---|---|---|
| `ErrorCode` | Read-only | Integer | Status code of the last operation (`0` indicates success). |
| `ErrorDescription` | Read-only | String | Descriptive status or error message from the last operation. |
| `Version` | Read-only | String | Compatibility implementation version string. |

## Archive Entry Item Properties

Items returned by `Contents(zipPath)` and `GetZipItems()` expose the following read-only properties:

| Property | Access | Type | Description |
|---|---|---|---|
| `Name` | Read-only | String | Base file or folder name of the archive entry. |
| `Path` | Read-only | String | Relative folder path inside the archive with trailing slash, or empty string for root entries. |
| `FullName` | Read-only | String | Complete entry path inside the archive. |
| `Size` | Read-only | Integer | Uncompressed size in bytes. |
| `CompressedSize` | Read-only | Integer | Compressed size in bytes. |
| `Date` | Read-only | Date | Last modification timestamp of the entry. |
| `Type` | Read-only | Integer | Entry classification (`1` for folder, `2` for file). |
| `CRC` | Read-only | Integer | CRC-32 checksum of the entry. |
| `Encrypted` | Read-only | Boolean | Indicates whether the entry is encrypted. |
| `Comment` | Read-only | String | Entry comment string. |

## Remarks

- Instantiate the primary object with `Server.CreateObject("G3ZIP")`, or use the compatibility aliases `Server.CreateObject("ASPZip.EasyZip")` and `Server.CreateObject("XStandard.Zip")`.
