# Audit ProgIDs Before Migration with the ProgID Audit Tool

## Overview

The ProgID Audit tool (`axonasp-progid-audit`) is a command-line utility in the `progid-audit` folder of the G3Pix AxonASP repository. It scans Classic ASP files for `Server.CreateObject` ProgIDs and reports, in a single pass, which ProgIDs AxonASP supports and which ones it does not.

Run the tool over a legacy application before you migrate it. An unsupported custom component no longer surfaces only when its page is first requested at runtime. The audit lists every unsupported usage with its file name and line number up front, so the team knows the full migration scope before the first page runs.

The supported list mirrors the `Server.CreateObject` dispatch of the AxonASP virtual machine, including its aliases (for example `Persits.Upload` and `CDO.Message`) and versioned ProgIDs (for example `MSXML2.ServerXMLHTTP.6.0` and `WinHttp.WinHttpRequest.5.1`), plus the G3Crypto ProgIDs. Matching is case-insensitive, exactly as at runtime.

## Syntax

```text
axonasp-progid-audit [flags] <directory>
```

Build the tool from the repository root:

```sh
go build -o axonasp-progid-audit ./progid-audit
```

Audit a directory and print the report to the console:

```sh
./axonasp-progid-audit ./legacy-app
```

Write the same report to a text file instead of the console:

```sh
./axonasp-progid-audit -output report.txt ./legacy-app
```

Print every ProgID supported by AxonASP:

```sh
./axonasp-progid-audit -list-supported
```

## Parameters and Arguments

The tool requires exactly one argument: the **directory** that contains the ASP files to audit. Subdirectories are scanned recursively by default.

| Flag | Type | Required | Default | Description |
| --- | --- | --- | --- | --- |
| `-output` | String | Optional | Console | Writes the report to the named text file instead of the console. The file content is identical to the console report. |
| `-recursive` | Boolean | Optional | `true` | Scans subdirectories recursively. Use `-recursive=false` to scan only the top directory. |
| `-ext` | String | Optional | `.asp` | Comma-separated file extensions to scan, for example `-ext .asp,.asa,.inc`. |
| `-all` | Boolean | Optional | `false` | Also lists the supported ProgIDs found. By default only unsupported and unresolved usages are listed. |
| `-strict` | Boolean | Optional | `false` | Fails the audit also when a ProgID is a dynamic expression that cannot be verified statically. |
| `-list-supported` | Boolean | Optional | `false` | Prints every ProgID supported by AxonASP and exits. No directory argument is required with this flag. |

## Return Values

The tool prints a plain-text report with the following exact sections:

- **Header:** The audited directory, the number of files scanned, and the total ProgID usages split into supported, unsupported, and unresolved counts.
- **UNSUPPORTED ProgIDs:** One line per usage that AxonASP cannot create, in the form `file:line  Server.CreateObject("ProgID")`. Paths are relative to the audited directory.
- **UNRESOLVED ProgIDs:** One line per dynamic ProgID expression, in the form `file:line  Server.CreateObject(expression)`. These usages need manual verification.
- **SUPPORTED ProgIDs:** One line per supported usage. This section appears only with the `-all` flag.
- **Result:** A single summary line that starts with `Result: OK`, `Result: OK with warnings`, or `Result: FAIL`.

The process exit code is exact and stable for use in scripts and continuous integration:

| Exit Code | Meaning |
| --- | --- |
| `0` | Every static ProgID found is supported by AxonASP. |
| `1` | At least one unsupported ProgID was found. With `-strict`, an unresolved dynamic ProgID also returns `1`. |
| `2` | Usage error or input/output error, for example a missing directory argument or an unwritable `-output` file. |

## Remarks

- The tool detects `Server.CreateObject("ProgID")`, bare VBScript `CreateObject("ProgID")`, JavaScript `new ActiveXObject("ProgID")`, the two-argument form `GetObject("", "ProgID")`, and `<object progid="ProgID">` declarations, as used in `global.asa`.
- String literal concatenation is resolved statically. `Server.CreateObject("ADODB." & "Connection")` is reported as the supported ProgID `ADODB.Connection`.
- A ProgID built from a variable or any other dynamic expression cannot be verified statically. The tool reports it as **UNRESOLVED** with its file and line instead of guessing. Review each unresolved usage manually, or gate the migration on it with `-strict`.
- Only server-side code is scanned: `<% ... %>` blocks and `<script runat="server">` blocks. Comments, HTML text, and example code inside string literals produce no findings. A file with no ASP tag that is a full HTML document is treated as documentation and skipped. Any other file without ASP tags is scanned as a code fragment, which covers include files audited with `-ext .asp,.inc`.
- VBScript pages and JavaScript pages (`<%@ Language="JavaScript" %>`) are both supported, including VBScript line continuations.
- Legacy Windows-1252 encoded files are read correctly. ASCII ProgIDs and line numbers stay exact.
- The supported list assumes a default AxonASP build: no `lib_*_disabled` build tags and a non-WASM target. A library removed with a disabled build tag is reported as supported by the audit but fails at runtime in that custom build.
- An empty ProgID, `Server.CreateObject("")`, is reported as unsupported, because it raises an invalid class string error at runtime.

## Code Example

Create a small legacy application with one supported page and one page that uses a custom component:

`legacy-app/default.asp`:

```asp
<%
Dim fso
Set fso = Server.CreateObject("Scripting.FileSystemObject")
Set fso = Nothing
%>
```

`legacy-app/admin/upload.asp`:

```asp
<%
Dim upload
Set upload = Server.CreateObject("Acme.FileUpload")
%>
```

Run the audit from the folder that contains `legacy-app`:

```sh
./axonasp-progid-audit ./legacy-app
```

The tool prints this exact report and exits with code `1`:

```text
AxonASP ProgID Audit
Directory: ./legacy-app
Files scanned: 2
ProgID usages found: 2 (supported: 1, unsupported: 1, unresolved: 0)

UNSUPPORTED ProgIDs (AxonASP cannot create these objects)
  admin/upload.asp:3  Server.CreateObject("Acme.FileUpload")

Result: FAIL - 1 unsupported ProgID usage(s) in 1 file(s).
```

Replace `Acme.FileUpload` with a supported ProgID, for example `G3FileUploader`, and run the audit again. The report then ends with `Result: OK - every ProgID found is supported by AxonASP.` and the exit code is `0`.
