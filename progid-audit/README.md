# AxonASP ProgID Audit (`progid-audit`)

Static audit tool for Classic ASP migrations. It scans `.asp` files for
`Server.CreateObject` ProgIDs and reports, in one pass and before any page
is requested at runtime, which ProgIDs AxonASP supports and which ones it
does not. An unsupported custom component no longer surfaces only when the
page is first requested: the audit lists every unsupported usage with its
file and line number up front.

The supported list mirrors the `Server.CreateObject` dispatch in
`axonvm/vm.go`, including its aliases (for example `Persits.Upload`,
`CDO.Message`, `Microsoft.XMLHTTP`) and versioned ProgIDs (for example
`MSXML2.ServerXMLHTTP.6.0`, `WinHttp.WinHttpRequest.5.1`), plus the
G3Crypto ProgIDs resolved in `axonvm/lib_g3crypto.go`. It assumes a
default AxonASP build: no `lib_*_disabled` build tags and a non-WASM
target.

## Build

```sh
go build -o axonasp-progid-audit ./progid-audit
```

## Usage

```sh
axonasp-progid-audit <directory>
axonasp-progid-audit -output report.txt <directory>
```

The report goes to the console by default. Use `-output <file>` to write
the same report to a text file instead.

### Flags

| Flag | Default | Description |
| --- | --- | --- |
| `-output <file>` | console | Write the report to this text file. |
| `-recursive` | `true` | Scan subdirectories recursively. Use `-recursive=false` for the top directory only. |
| `-ext <list>` | `.asp` | Comma-separated file extensions to scan, for example `-ext .asp,.asa,.inc`. |
| `-all` | `false` | Also list the supported ProgIDs found. |
| `-strict` | `false` | Fail also when a ProgID is dynamic and cannot be verified statically. |
| `-list-supported` | `false` | Print every ProgID supported by AxonASP and exit. |

### Exit codes

| Code | Meaning |
| --- | --- |
| `0` | Every static ProgID found is supported. |
| `1` | At least one unsupported ProgID was found (or, with `-strict`, one unresolved dynamic ProgID). |
| `2` | Usage or I/O error. |

## What is detected

- `Server.CreateObject("ProgID")` and bare VBScript `CreateObject("ProgID")`
- JScript `new ActiveXObject("ProgID")`
- `GetObject("", "ProgID")` (the two-argument form)
- `<object progid="ProgID">` declarations, as used in `global.asa`
- String literal concatenation: `Server.CreateObject("ADODB." & "Connection")`
- VBScript and JScript pages (`<%@ Language="JScript" %>`), including
  `<script runat="server">` blocks, comments, and line continuations
- Legacy Windows-1252 encoded files

ProgIDs built from variables or other dynamic expressions cannot be
verified statically. They are reported separately as `UNRESOLVED` with
file and line, so they can be checked manually instead of failing at
runtime.

## Example

```text
$ axonasp-progid-audit ./legacy-app
AxonASP ProgID Audit
Directory: ./legacy-app
Files scanned: 128
ProgID usages found: 64 (supported: 59, unsupported: 3, unresolved: 2)

UNSUPPORTED ProgIDs (AxonASP cannot create these objects)
  admin/upload.asp:14  Server.CreateObject("Acme.FileUpload")
  reports/chart.asp:8  Server.CreateObject("Acme.ChartFX")
  reports/chart.asp:31  Server.CreateObject("Acme.ChartFX")

UNRESOLVED ProgIDs (dynamic expression, verify manually)
  include/factory.asp:22  Server.CreateObject(progID)

Result: FAIL - 3 unsupported ProgID usage(s) in 2 file(s).
```
