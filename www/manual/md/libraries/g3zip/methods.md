# G3ZIP Methods

## Overview

This page summarizes every method exposed by `G3ZIP` in G3Pix AxonASP.

## Methods

| Method | Returns | Description |
|---|---|---|
| `Open(path)` | Boolean | Opens an existing ZIP archive for read mode. Returns `True` on success; otherwise `False`. |
| `Create(path)` | Boolean | Creates a ZIP archive for write mode. Returns `True` on success; otherwise `False`. |
| `AddFile(sourcePath [, nameInZip])` | Boolean | Adds one file to an archive in write mode. Returns `True` on success; otherwise `False`. |
| `AddFolder(sourcePath [, nameInZip])` | Boolean | Adds one folder recursively to an archive in write mode. Returns `True` on success; otherwise `False`. |
| `AddText(nameInZip, text)` | Boolean | Adds text content as an entry in write mode. Returns `True` on success; otherwise `False`. |
| `ExtractAll(destinationPath)` | Boolean | Extracts all entries in read mode. Returns `True` on success; otherwise `False`. |
| `ExtractFile(nameInZip, destinationPath)` | Boolean | Extracts one entry in read mode. Returns `True` on success; otherwise `False`. |
| `List()` | Array | Returns an array of entry names from the open archive. |
| `GetInfo(nameInZip)` | Scripting.Dictionary or Empty | Returns metadata dictionary for one entry, or Empty when argument is missing or entry is not found. |
| `Close()` | Boolean | Closes archive resources and returns `True`. |

## ASPZip.EasyZip Compatibility Methods

| Method | Returns | Description |
|---|---|---|
| `ArgsClear()` | Boolean | Clears queued source or filter arguments and returns `True`. |
| `ArgsAdd(patternOrPath)` | Integer | Appends a file path, folder path, or wildcard pattern to the queue and returns the updated argument count. |
| `Zip()` | Integer | Creates `ZipFileName` from queued arguments. Returns `0` on success or a non-zero error code on failure. |
| `UnZip([destinationDir])` | Integer | Extracts entries matching queued arguments (or all entries when empty) from `ZipFileName`. Returns `0` on success or a non-zero error code on failure. |
| `RemoveZip()` | Integer | Removes entries matching queued arguments from `ZipFileName`. Returns `0` on success or a non-zero error code on failure. |
| `GetZipItemsCount()` | Integer | Returns the total number of entries in `ZipFileName`. |
| `GetZipItems()` | Collection | Returns a `Collection` of archive entry objects with `Name`, `Path`, `Size`, `Date`, `Type`, `CompressedSize`, `FullName`, `CRC`, `Encrypted`, and `Comment` properties. |
| `GetZipItem_FileName(index)` | String | Returns the archive path and filename for the zero-based entry index. |
| `GetZipItem_Name(index)` | String | Alias of `GetZipItem_FileName(index)`. |
| `GetZipItem_CompressedSize(index)` | Integer | Returns the compressed byte size for the zero-based entry index. |
| `GetZipItem_UnCompressedSize(index)` | Integer | Returns the uncompressed byte size for the zero-based entry index. |
| `GetZipItem_Date(index)` | Date | Returns the modification timestamp for the zero-based entry index. |
| `GetZipItem_Time(index)` | String | Returns the modification time formatted as `HH:MM:SS` for the zero-based entry index. |
| `GetZipItem_Ratio(index)` | Integer | Returns the compression savings percentage (`0` to `100`) for the zero-based entry index. |
| `GetZipItem_CRC(index)` | Integer | Returns the CRC-32 checksum for the zero-based entry index. |
| `GetZipItem_FileAttr(index)` | Integer | Returns the external file attributes bitmask for the zero-based entry index. |
| `GetZipItem_Encrypted(index)` | Boolean | Returns `True` when the zero-based entry is encrypted; otherwise `False`. |
| `GetZipItem_Comment(index)` | String | Returns the entry comment for the zero-based entry index. |

## XStandard.Zip Compatibility Methods

| Method | Returns | Description |
|---|---|---|
| `Pack(sourcePath, zipPath [, storePath] [, newPath] [, compressionLevel])` | Boolean | Adds files or folders to `zipPath` (creating or appending). Returns `True` on success; otherwise `False`. |
| `UnPack(zipPath, destinationFolder [, pattern])` | Boolean | Extracts matching entries (all entries if `pattern` is omitted) to `destinationFolder`. Returns `True` on success; otherwise `False`. |
| `Contents(zipPath)` | Collection | Returns a `Collection` of entry items supporting `Count`, one-based `Item(index)`, and `For Each` enumeration. |
| `Move(sourceEntry, destinationEntry, zipPath)` | Boolean | Renames or moves an entry or folder prefix inside `zipPath`. Returns `True` if at least one entry was moved; otherwise `False`. |
| `Delete(itemPath, zipPath)` | Boolean | Deletes matching files, folder prefixes, or wildcard patterns inside `zipPath`. Returns `True` if at least one entry was deleted; otherwise `False`. |

## Remarks

- Instantiate the primary object with `Server.CreateObject("G3ZIP")`, or use the compatibility aliases `Server.CreateObject("ASPZip.EasyZip")` and `Server.CreateObject("XStandard.Zip")`.
- Method names are case-insensitive.
- Write operations require write mode; read/extract operations require read mode.
