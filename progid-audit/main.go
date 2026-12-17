/*
 * AxonASP Server
 * Copyright (C) 2026 G3pix Ltda. All rights reserved.
 *
 * Developed by Lucas Guimarães - G3pix Ltda
 * Contact: https://g3pix.com.br
 * Project URL: https://g3pix.com.br/axonasp
 *
 * This Source Code Form is subject to the terms of the Mozilla Public
 * License, v. 2.0. If a copy of the MPL was not distributed with this
 * file, You can obtain one at https://mozilla.org/MPL/2.0/.
 *
 * Attribution Notice:
 * If this software is used in other projects, the name "AxonASP Server"
 * must be cited in the documentation or "About" section.
 *
 * Contribution Policy:
 * Modifications to the core source code of AxonASP Server must be
 * made available under this same license terms.
 */

// Command axonasp-progid-audit statically scans Classic ASP files for
// Server.CreateObject ProgIDs and reports, in a single pass and before any
// page is requested at runtime, which ProgIDs AxonASP supports and which
// ones it does not.
//
// The supported ProgID list mirrors the Server.CreateObject dispatch in
// axonvm/vm.go (including its versioned aliases) plus the G3Crypto ProgID
// resolver in axonvm/lib_g3crypto.go. It assumes a default AxonASP build:
// no lib_*_disabled build tags and a non-WASM target. Keep this list in
// sync with axonvm/vm.go whenever a library is added or renamed there.
//
//go:generate goversioninfo -icon=icon_progid.ico -64=true
package main

import (
	"flag"
	"fmt"
	"io"
	"io/fs"
	"os"
	"path/filepath"
	"regexp"
	"sort"
	"strconv"
	"strings"
	"unicode/utf8"
)

// supportedProgIDs maps every lowercase ProgID accepted by the
// Server.CreateObject dispatch in axonvm/vm.go to its canonical spelling.
// Versioned Windows ProgIDs that vm.go rewrites to a base ProgID are
// listed as aliases of that base entry.
var supportedProgIDs = map[string]string{
	"adodb.command":              "ADODB.Command",
	"adodb.connection":           "ADODB.Connection",
	"adodb.recordset":            "ADODB.Recordset",
	"adodb.stream":               "ADODB.Stream",
	"adodbole.connection":        "ADODBOLE.Connection",
	"adox.catalog":               "ADOX.Catalog",
	"asp.pdf":                    "ASP.PDF (alias of G3PDF)",
	"aspupload":                  "AspUpload (alias of G3FileUploader)",
	"aspzip.easyzip":             "ASPZip.EasyZip (alias of G3ZIP)",
	"cdo.message":                "CDO.Message (alias of G3MAIL)",
	"cdonts.newmail":             "CDONTS.NewMail (alias of G3MAIL)",
	"collection":                 "Collection",
	"g3axon":                     "G3AXON",
	"g3axon.functions":           "G3AXON.Functions (alias of G3AXON)",
	"g3axonlive":                 "G3AXONLIVE",
	"g3date":                     "G3DATE",
	"g3db":                       "G3DB",
	"g3fc":                       "G3FC",
	"g3files":                    "G3FILES",
	"g3fileuploader":             "G3FileUploader",
	"g3http":                     "G3HTTP",
	"g3http.functions":           "G3HTTP.Functions (alias of G3HTTP)",
	"g3image":                    "G3IMAGE",
	"g3json":                     "G3JSON",
	"g3mail":                     "G3MAIL",
	"g3md":                       "G3MD",
	"g3pdf":                      "G3PDF",
	"g3search":                   "G3SEARCH",
	"g3stringbuilder":            "G3STRINGBUILDER",
	"g3tar":                      "G3TAR",
	"g3template":                 "G3TEMPLATE",
	"g3test":                     "G3Test (alias of G3TestSuite)",
	"g3testsuite":                "G3TestSuite",
	"g3zip":                      "G3ZIP",
	"g3zlib":                     "G3ZLIB",
	"g3zstd":                     "G3ZSTD",
	"microsoft.xmldom":           "Microsoft.XMLDOM (alias of MSXML2.DOMDocument)",
	"microsoft.xmlhttp":          "Microsoft.XMLHTTP (alias of MSXML2.ServerXMLHTTP)",
	"mswc.adrotator":             "MSWC.AdRotator",
	"mswc.browsertype":           "MSWC.BrowserType",
	"mswc.contentrotator":        "MSWC.ContentRotator",
	"mswc.counters":              "MSWC.Counters",
	"mswc.myinfo":                "MSWC.MyInfo",
	"mswc.nextlink":              "MSWC.NextLink",
	"mswc.pagecounter":           "MSWC.PageCounter",
	"mswc.permissionchecker":     "MSWC.PermissionChecker",
	"mswc.tools":                 "MSWC.Tools",
	"msxml2.domdocument":         "MSXML2.DOMDocument",
	"msxml2.domdocument.3.0":     "MSXML2.DOMDocument.3.0 (alias of MSXML2.DOMDocument)",
	"msxml2.domdocument.6.0":     "MSXML2.DOMDocument.6.0 (alias of MSXML2.DOMDocument)",
	"msxml2.serverxmlhttp":       "MSXML2.ServerXMLHTTP",
	"msxml2.serverxmlhttp.3.0":   "MSXML2.ServerXMLHTTP.3.0 (alias of MSXML2.ServerXMLHTTP)",
	"msxml2.serverxmlhttp.6.0":   "MSXML2.ServerXMLHTTP.6.0 (alias of MSXML2.ServerXMLHTTP)",
	"msxml2.xmlhttp":             "MSXML2.XMLHTTP (alias of MSXML2.ServerXMLHTTP)",
	"msxml2.xmlhttp.3.0":         "MSXML2.XMLHTTP.3.0 (alias of MSXML2.ServerXMLHTTP)",
	"msxml2.xmlhttp.6.0":         "MSXML2.XMLHTTP.6.0 (alias of MSXML2.ServerXMLHTTP)",
	"persits.jpeg":               "Persits.Jpeg",
	"persits.mailsender":         "Persits.MailSender (alias of G3MAIL)",
	"persits.pdf":                "Persits.PDF (alias of G3PDF)",
	"persits.upload":             "Persits.Upload (alias of G3FileUploader)",
	"regexp":                     "RegExp (alias of VBScript.RegExp)",
	"scripting.dictionary":       "Scripting.Dictionary",
	"scripting.filesystemobject": "Scripting.FileSystemObject",
	"smtpsvg.mailer":             "SMTPsvg.Mailer (alias of G3MAIL)",
	"softartisans.fileup":        "SoftArtisans.FileUp (alias of G3FileUploader)",
	"vbscript.regexp":            "VBScript.RegExp",
	"winhttp.winhttprequest.5.1": "WinHttp.WinHttpRequest.5.1 (alias of MSXML2.ServerXMLHTTP)",
	"wscript.shell":              "WScript.Shell",
	"xstandard.zip":              "XStandard.Zip (alias of G3ZIP)",
}

// isSupportedProgID reports whether AxonASP can create the given ProgID,
// mirroring the dispatch in axonvm/vm.go and g3cryptoResolveProgID in
// axonvm/lib_g3crypto.go. Matching is case-insensitive and ignores
// surrounding whitespace, exactly as the runtime does.
func isSupportedProgID(progID string) bool {
	key := strings.ToLower(strings.TrimSpace(progID))
	if key == "" {
		return false
	}
	if _, ok := supportedProgIDs[key]; ok {
		return true
	}
	return isSupportedCryptoProgID(key)
}

// isSupportedCryptoProgID mirrors g3cryptoResolveProgID: G3Crypto and
// G3.Crypto activate the library directly, and legacy .NET hash provider
// names (any identifier containing "cryptoservice" whose normalized form
// names a known hash algorithm) activate it with a default algorithm.
func isSupportedCryptoProgID(key string) bool {
	if key == "g3crypto" || key == "g3.crypto" {
		return true
	}
	if !strings.Contains(key, "cryptoservice") {
		return false
	}
	clean := strings.NewReplacer("-", "", "_", "", ".", "").Replace(key)
	switch clean {
	case "md5cryptoservice", "md5cryptoserviceprovider",
		"systemsecuritycryptographymd5cryptoserviceprovider",
		"sha1cryptoservice", "sha1cryptoserviceprovider",
		"systemsecuritycryptographysha1cryptoserviceprovider",
		"sha256cryptoservice", "sha256cryptoserviceprovider",
		"systemsecuritycryptographysha256cryptoserviceprovider",
		"sha384cryptoservice", "sha384cryptoserviceprovider",
		"systemsecuritycryptographysha384cryptoserviceprovider",
		"sha512cryptoservice", "sha512cryptoserviceprovider",
		"systemsecuritycryptographysha512cryptoserviceprovider",
		"sha3256cryptoservice", "sha3256cryptoserviceprovider",
		"sha3512cryptoservice", "sha3512cryptoserviceprovider":
		return true
	}
	return false
}

// finding is one ProgID usage located in a scanned file.
type finding struct {
	file    string // Path relative to the scanned directory.
	line    int    // 1-based line number.
	call    string // Call form found, e.g. Server.CreateObject.
	progID  string // Static ProgID; empty when unresolved.
	expr    string // Source expression when the ProgID is dynamic.
	support bool   // True when AxonASP supports progID.
}

// scanResult aggregates every finding of one audit run.
type scanResult struct {
	filesScanned int
	findings     []finding
}

// options holds the command-line configuration of one audit run.
type options struct {
	dir           string
	output        string
	recursive     bool
	extensions    map[string]bool
	showAll       bool
	strict        bool
	listSupported bool
}

// main parses flags, runs the audit, and exits with status 0 when every
// static ProgID is supported, 1 when an unsupported ProgID is found (or,
// with -strict, when a dynamic ProgID cannot be verified), and 2 on usage
// or I/O errors.
func main() {
	opts, err := parseOptions(os.Args[1:], os.Stderr)
	if err != nil {
		fmt.Fprintln(os.Stderr, "error:", err)
		os.Exit(2)
	}
	if opts.listSupported {
		writeSupportedList(os.Stdout)
		return
	}

	result, err := scanDirectory(opts)
	if err != nil {
		fmt.Fprintln(os.Stderr, "error:", err)
		os.Exit(2)
	}

	report := buildReport(opts, result)
	if opts.output != "" {
		if err := os.WriteFile(opts.output, []byte(report), 0o644); err != nil {
			fmt.Fprintln(os.Stderr, "error: write output file:", err)
			os.Exit(2)
		}
		fmt.Fprintf(os.Stdout, "Report written to %s\n", opts.output)
	} else {
		fmt.Fprint(os.Stdout, report)
	}

	if exitCode(opts, result) != 0 {
		os.Exit(exitCode(opts, result))
	}
}

// parseOptions reads the command-line flags and the target directory.
func parseOptions(args []string, stderr io.Writer) (options, error) {
	var opts options
	var extList string
	flags := flag.NewFlagSet("axonasp-progid-audit", flag.ContinueOnError)
	flags.SetOutput(stderr)
	flags.StringVar(&opts.output, "output", "", "write the report to this text file instead of the console")
	flags.BoolVar(&opts.recursive, "recursive", true, "scan subdirectories recursively")
	flags.StringVar(&extList, "ext", ".asp", "comma-separated file extensions to scan")
	flags.BoolVar(&opts.showAll, "all", false, "also list the supported ProgIDs found")
	flags.BoolVar(&opts.strict, "strict", false, "fail also when a ProgID is dynamic and cannot be verified statically")
	flags.BoolVar(&opts.listSupported, "list-supported", false, "print every ProgID supported by AxonASP and exit")
	flags.Usage = func() {
		fmt.Fprintln(stderr, "Usage: axonasp-progid-audit [flags] <directory>")
		fmt.Fprintln(stderr, "Statically scan ASP files for Server.CreateObject ProgIDs and")
		fmt.Fprintln(stderr, "report which ones AxonASP does not support, before runtime.")
		flags.PrintDefaults()
	}
	if err := flags.Parse(args); err != nil {
		return opts, err
	}
	if opts.listSupported {
		return opts, nil
	}
	if flags.NArg() != 1 {
		flags.Usage()
		return opts, fmt.Errorf("exactly one directory argument is required")
	}
	opts.dir = flags.Arg(0)
	info, err := os.Stat(opts.dir)
	if err != nil {
		return opts, err
	}
	if !info.IsDir() {
		return opts, fmt.Errorf("%s is not a directory", opts.dir)
	}
	opts.extensions = make(map[string]bool)
	for ext := range strings.SplitSeq(extList, ",") {
		ext = strings.ToLower(strings.TrimSpace(ext))
		if ext == "" {
			continue
		}
		if !strings.HasPrefix(ext, ".") {
			ext = "." + ext
		}
		opts.extensions[ext] = true
	}
	if len(opts.extensions) == 0 {
		return opts, fmt.Errorf("no file extension to scan")
	}
	return opts, nil
}

// exitCode returns the process exit status for one finished audit.
func exitCode(opts options, result scanResult) int {
	for _, f := range result.findings {
		if f.expr == "" && !f.support {
			return 1
		}
		if opts.strict && f.expr != "" {
			return 1
		}
	}
	return 0
}

// scanDirectory walks the target directory and scans every matching file.
func scanDirectory(opts options) (scanResult, error) {
	var result scanResult
	err := filepath.WalkDir(opts.dir, func(path string, entry fs.DirEntry, err error) error {
		if err != nil {
			return err
		}
		if entry.IsDir() {
			if path != opts.dir && !opts.recursive {
				return filepath.SkipDir
			}
			return nil
		}
		if !opts.extensions[strings.ToLower(filepath.Ext(entry.Name()))] {
			return nil
		}
		rel, relErr := filepath.Rel(opts.dir, path)
		if relErr != nil {
			rel = path
		}
		findings, scanErr := scanFile(path, filepath.ToSlash(rel))
		if scanErr != nil {
			return scanErr
		}
		result.filesScanned++
		result.findings = append(result.findings, findings...)
		return nil
	})
	if err != nil {
		return result, err
	}
	sort.Slice(result.findings, func(i, j int) bool {
		if result.findings[i].file != result.findings[j].file {
			return result.findings[i].file < result.findings[j].file
		}
		return result.findings[i].line < result.findings[j].line
	})
	return result, nil
}

// scanFile reads one ASP file and returns every ProgID usage in it.
func scanFile(path, rel string) ([]finding, error) {
	raw, err := os.ReadFile(path)
	if err != nil {
		return nil, err
	}
	source := decodeSource(raw)
	return scanSource(source, rel), nil
}

// decodeSource returns the file content as text. Legacy ASP files are
// often Windows-1252; bytes that are not valid UTF-8 are mapped one to
// one so ASCII ProgIDs and line numbers stay exact.
func decodeSource(raw []byte) string {
	if utf8.Valid(raw) {
		return strings.TrimPrefix(string(raw), "\ufeff")
	}
	var builder strings.Builder
	builder.Grow(len(raw))
	for _, b := range raw {
		builder.WriteRune(rune(b))
	}
	return builder.String()
}

// segment is one server-side code region of an ASP file.
type segment struct {
	start   int // Byte offset of the code in the full source.
	code    string
	jscript bool // True for JScript, false for VBScript.
}

// scanSource extracts the server-side code of one ASP file and finds every
// CreateObject, GetObject, ActiveXObject, and <object progid> usage.
func scanSource(source, rel string) []finding {
	lineOf := lineIndex(source)
	var findings []finding

	for _, seg := range codeSegments(source) {
		code := stripComments(seg.code, seg.jscript)
		findings = append(findings, scanCode(code, seg, rel, lineOf)...)
	}
	findings = append(findings, scanObjectTags(source, rel, lineOf)...)

	sort.Slice(findings, func(i, j int) bool { return findings[i].line < findings[j].line })
	return findings
}

// lineIndex returns a function mapping a byte offset to its 1-based line.
func lineIndex(source string) func(int) int {
	starts := []int{0}
	for i := 0; i < len(source); i++ {
		if source[i] == '\n' {
			starts = append(starts, i+1)
		}
	}
	return func(offset int) int {
		line := sort.Search(len(starts), func(i int) bool { return starts[i] > offset })
		return line
	}
}

var (
	// directivePattern matches an ASP page directive <%@ ... %>.
	directivePattern = regexp.MustCompile(`(?s)<%@(.*?)%>`)
	// languagePattern matches Language="JScript" inside a directive.
	languagePattern = regexp.MustCompile(`(?i)language\s*=\s*"?([a-z]+)"?`)
	// scriptTagPattern matches a <script ...>...</script> block.
	scriptTagPattern = regexp.MustCompile(`(?is)<script\b([^>]*)>(.*?)</script\s*>`)
	// runatServerPattern matches runat="server" in script tag attributes.
	runatServerPattern = regexp.MustCompile(`(?i)runat\s*=\s*"?server"?`)
	// scriptLanguagePattern matches a JScript language/type attribute.
	scriptLanguagePattern = regexp.MustCompile(`(?i)(?:language|type)\s*=\s*"?(?:text/)?(jscript|javascript)`)
	// objectTagPattern matches <object ... progid="..."> declarations.
	objectTagPattern = regexp.MustCompile(`(?is)<object\b[^>]*?\bprogid\s*=\s*"([^"]*)"|<object\b[^>]*?\bprogid\s*=\s*'([^']*)'`)
	// callPattern matches a ProgID factory call name and its open paren.
	// The gap class also accepts VBScript line continuations (" _").
	callPattern = regexp.MustCompile(`(?i)\b(server[ \t]*\.[ \t]*createobject|createobject|activexobject|getobject)(?:[ \t\r\n]|_[ \t]*\r?\n)*\(`)
)

// codeSegments returns the server-side code regions of an ASP file: the
// <% ... %> blocks and the <script runat="server"> blocks. A file without
// any ASP tag is treated as one VBScript fragment, which covers include
// files scanned through -ext.
func codeSegments(source string) []segment {
	pageJScript := false
	if match := directivePattern.FindStringSubmatch(source); match != nil {
		if lang := languagePattern.FindStringSubmatch(match[1]); lang != nil {
			pageJScript = isJScriptName(lang[1])
		}
	}

	var segments []segment
	for i := 0; i < len(source); {
		open := strings.Index(source[i:], "<%")
		if open < 0 {
			break
		}
		open += i
		if strings.HasPrefix(source[open:], "<%@") {
			end := strings.Index(source[open:], "%>")
			if end < 0 {
				break
			}
			i = open + end + 2
			continue
		}
		codeStart := open + 2
		if codeStart < len(source) && source[codeStart] == '=' {
			codeStart++
		}
		end := strings.Index(source[codeStart:], "%>")
		if end < 0 {
			segments = append(segments, segment{start: codeStart, code: source[codeStart:], jscript: pageJScript})
			break
		}
		segments = append(segments, segment{start: codeStart, code: source[codeStart : codeStart+end], jscript: pageJScript})
		i = codeStart + end + 2
	}

	for _, match := range scriptTagPattern.FindAllStringSubmatchIndex(source, -1) {
		attrs := source[match[2]:match[3]]
		if !runatServerPattern.MatchString(attrs) {
			continue
		}
		segments = append(segments, segment{
			start:   match[4],
			code:    source[match[4]:match[5]],
			jscript: scriptLanguagePattern.MatchString(attrs),
		})
	}

	if len(segments) == 0 {
		// A file with no ASP tag that is a full HTML document contains
		// documentation examples, not executable code. Anything else is
		// treated as a code fragment, which covers include files.
		if strings.Contains(strings.ToLower(source), "<html") {
			return nil
		}
		return []segment{{start: 0, code: source, jscript: pageJScript}}
	}
	sort.Slice(segments, func(i, j int) bool { return segments[i].start < segments[j].start })
	return segments
}

// isJScriptName reports whether a Language directive value names JScript.
func isJScriptName(name string) bool {
	name = strings.ToLower(name)
	return name == "jscript" || name == "javascript"
}

// stripComments blanks out comments while preserving every byte offset
// and line break, so matches keep their original line numbers. String
// literals are left untouched.
func stripComments(code string, jscript bool) string {
	out := []byte(code)
	blank := func(from, to int) {
		for i := from; i < to && i < len(out); i++ {
			if out[i] != '\n' {
				out[i] = ' '
			}
		}
	}
	for i := 0; i < len(code); i++ {
		switch {
		case code[i] == '"':
			i = skipString(code, i, '"', jscript)
		case jscript && (code[i] == '\'' || code[i] == '`'):
			i = skipString(code, i, code[i], true)
		case jscript && code[i] == '/' && i+1 < len(code) && code[i+1] == '/':
			end := strings.IndexByte(code[i:], '\n')
			if end < 0 {
				end = len(code) - i
			}
			blank(i, i+end)
			i += end - 1
		case jscript && code[i] == '/' && i+1 < len(code) && code[i+1] == '*':
			end := strings.Index(code[i+2:], "*/")
			if end < 0 {
				blank(i, len(code))
				i = len(code)
			} else {
				blank(i, i+2+end+2)
				i += 2 + end + 1
			}
		case !jscript && code[i] == '\'':
			end := strings.IndexByte(code[i:], '\n')
			if end < 0 {
				end = len(code) - i
			}
			blank(i, i+end)
			i += end - 1
		case !jscript && isRemComment(code, i):
			end := strings.IndexByte(code[i:], '\n')
			if end < 0 {
				end = len(code) - i
			}
			blank(i, i+end)
			i += end - 1
		}
	}
	return string(out)
}

// isRemComment reports whether offset i starts a VBScript REM comment:
// the word REM at the start of a line or right after a statement colon.
func isRemComment(code string, i int) bool {
	if i+3 > len(code) || !strings.EqualFold(code[i:i+3], "rem") {
		return false
	}
	if i+3 < len(code) && isWordByte(code[i+3]) {
		return false
	}
	for j := i - 1; j >= 0; j-- {
		switch code[j] {
		case ' ', '\t', '\r':
			continue
		case '\n', ':', '%':
			return true
		default:
			return false
		}
	}
	return true
}

// isWordByte reports whether b can appear inside an identifier.
func isWordByte(b byte) bool {
	return b == '_' || ('0' <= b && b <= '9') || ('a' <= b && b <= 'z') || ('A' <= b && b <= 'Z')
}

// skipString returns the index of the closing quote of the string literal
// starting at i, or the last index of its line when it is unterminated.
// VBScript escapes a quote by doubling it; JScript uses backslash escapes.
func skipString(code string, i int, quote byte, jscript bool) int {
	for j := i + 1; j < len(code); j++ {
		switch {
		case jscript && code[j] == '\\':
			j++
		case code[j] == '\n' && quote != '`':
			return j - 1
		case code[j] == quote:
			if !jscript && quote == '"' && j+1 < len(code) && code[j+1] == '"' {
				j++
				continue
			}
			return j
		}
	}
	return len(code) - 1
}

// stringSpans returns the byte ranges of every string literal in code,
// so call names written inside example strings are not reported.
func stringSpans(code string, jscript bool) [][2]int {
	var spans [][2]int
	for i := 0; i < len(code); i++ {
		if code[i] == '"' || (jscript && (code[i] == '\'' || code[i] == '`')) {
			end := skipString(code, i, code[i], jscript)
			spans = append(spans, [2]int{i, end})
			i = end
		}
	}
	return spans
}

// insideSpans reports whether offset lies inside one of the spans.
func insideSpans(spans [][2]int, offset int) bool {
	for _, span := range spans {
		if span[0] < offset && offset < span[1] {
			return true
		}
	}
	return false
}

// scanCode finds every ProgID factory call inside one code segment.
func scanCode(code string, seg segment, rel string, lineOf func(int) int) []finding {
	spans := stringSpans(code, seg.jscript)
	var findings []finding
	for _, match := range callPattern.FindAllStringSubmatchIndex(code, -1) {
		if insideSpans(spans, match[0]) {
			continue
		}
		name := strings.ToLower(code[match[2]:match[3]])
		name = strings.ReplaceAll(strings.ReplaceAll(name, " ", ""), "\t", "")
		// Reject member calls on other objects, e.g. foo.CreateObject(.
		if match[0] > 0 && code[match[0]-1] == '.' && !strings.HasPrefix(name, "server.") {
			continue
		}
		openParen := match[1] - 1
		args := splitArguments(code, openParen, seg.jscript)

		call := "CreateObject"
		argIndex := 0
		switch name {
		case "server.createobject":
			call = "Server.CreateObject"
		case "activexobject":
			call = "ActiveXObject"
		case "getobject":
			call = "GetObject"
			// GetObject(path) binds to a file; only the two-argument
			// form GetObject(path, progID) names a ProgID.
			if len(args) < 2 {
				continue
			}
			argIndex = 1
		}
		if argIndex >= len(args) {
			continue
		}

		f := finding{file: rel, line: lineOf(seg.start + match[0]), call: call}
		if progID, ok := staticString(args[argIndex], seg.jscript); ok {
			f.progID = progID
			f.support = isSupportedProgID(progID)
		} else {
			f.expr = compactExpression(args[argIndex])
		}
		findings = append(findings, f)
	}
	return findings
}

// scanObjectTags finds <object progid="..."> declarations, the static
// object form used in global.asa and ASP pages.
func scanObjectTags(source, rel string, lineOf func(int) int) []finding {
	var findings []finding
	for _, match := range objectTagPattern.FindAllStringSubmatchIndex(source, -1) {
		progID := ""
		if match[2] >= 0 {
			progID = source[match[2]:match[3]]
		} else if match[4] >= 0 {
			progID = source[match[4]:match[5]]
		}
		findings = append(findings, finding{
			file:    rel,
			line:    lineOf(match[0]),
			call:    "<object progid>",
			progID:  progID,
			support: isSupportedProgID(progID),
		})
	}
	return findings
}

// splitArguments returns the top-level arguments of the call whose open
// parenthesis is at openParen. Nested parentheses and string literals are
// honored; an unterminated call yields the arguments found so far.
func splitArguments(code string, openParen int, jscript bool) []string {
	var args []string
	depth := 0
	argStart := openParen + 1
	for i := openParen; i < len(code); i++ {
		switch {
		case code[i] == '"':
			i = skipString(code, i, '"', jscript)
		case jscript && (code[i] == '\'' || code[i] == '`'):
			i = skipString(code, i, code[i], true)
		case code[i] == '(':
			depth++
		case code[i] == ')':
			depth--
			if depth == 0 {
				if arg := strings.TrimSpace(code[argStart:i]); arg != "" || len(args) > 0 {
					args = append(args, code[argStart:i])
				}
				return args
			}
		case code[i] == ',' && depth == 1:
			args = append(args, code[argStart:i])
			argStart = i + 1
		}
	}
	if argStart < len(code) {
		args = append(args, code[argStart:])
	}
	return args
}

// staticString evaluates an argument that is a string literal, or a
// concatenation of string literals with & (VBScript) or + (JScript). It
// returns false for any dynamic expression.
func staticString(expr string, jscript bool) (string, bool) {
	expr = strings.TrimSpace(expr)
	// Remove VBScript line continuations before parsing.
	expr = regexp.MustCompile(`_[ \t]*\r?\n`).ReplaceAllString(expr, " ")
	if expr == "" {
		return "", false
	}
	var value strings.Builder
	for {
		expr = strings.TrimSpace(expr)
		if expr == "" {
			return "", false
		}
		quote := expr[0]
		if quote != '"' && !(jscript && (quote == '\'' || quote == '`')) {
			return "", false
		}
		end := skipString(expr, 0, quote, jscript)
		if end <= 0 || expr[end] != quote {
			return "", false
		}
		literal, ok := unquoteLiteral(expr[:end+1], quote, jscript)
		if !ok {
			return "", false
		}
		value.WriteString(literal)
		rest := strings.TrimSpace(expr[end+1:])
		if rest == "" {
			return value.String(), true
		}
		if rest[0] != '&' && rest[0] != '+' {
			return "", false
		}
		expr = rest[1:]
	}
}

// unquoteLiteral converts one quoted literal to its string value.
func unquoteLiteral(literal string, quote byte, jscript bool) (string, bool) {
	inner := literal[1 : len(literal)-1]
	if !jscript {
		return strings.ReplaceAll(inner, `""`, `"`), true
	}
	if quote == '"' {
		if unquoted, err := strconv.Unquote(literal); err == nil {
			return unquoted, true
		}
	}
	var value strings.Builder
	for i := 0; i < len(inner); i++ {
		if inner[i] == '\\' && i+1 < len(inner) {
			i++
			switch inner[i] {
			case 'n':
				value.WriteByte('\n')
			case 't':
				value.WriteByte('\t')
			case 'r':
				value.WriteByte('\r')
			default:
				value.WriteByte(inner[i])
			}
			continue
		}
		value.WriteByte(inner[i])
	}
	return value.String(), true
}

// compactExpression renders a dynamic argument on one short line.
func compactExpression(expr string) string {
	expr = strings.Join(strings.Fields(expr), " ")
	if len(expr) > 80 {
		expr = expr[:77] + "..."
	}
	if expr == "" {
		expr = "(empty)"
	}
	return expr
}

// buildReport renders the audit result as plain text for the console or
// for the -output file. The content is identical in both destinations.
func buildReport(opts options, result scanResult) string {
	var supported, unsupported, unresolved []finding
	for _, f := range result.findings {
		switch {
		case f.expr != "":
			unresolved = append(unresolved, f)
		case f.support:
			supported = append(supported, f)
		default:
			unsupported = append(unsupported, f)
		}
	}

	var report strings.Builder
	report.WriteString("G3pix ❖ AxonASP ProgID Audit\n")
	fmt.Fprintf(&report, "Directory: %s\n", opts.dir)
	fmt.Fprintf(&report, "Files scanned: %d\n", result.filesScanned)
	fmt.Fprintf(&report, "ProgID usages found: %d (supported: %d, unsupported: %d, unresolved: %d)\n",
		len(result.findings), len(supported), len(unsupported), len(unresolved))

	if len(unsupported) > 0 {
		report.WriteString("\nUNSUPPORTED ProgIDs (AxonASP cannot create these objects)\n")
		writeFindings(&report, unsupported)
	}
	if len(unresolved) > 0 {
		report.WriteString("\nUNRESOLVED ProgIDs (dynamic expression, verify manually)\n")
		writeFindings(&report, unresolved)
	}
	if opts.showAll && len(supported) > 0 {
		report.WriteString("\nSUPPORTED ProgIDs\n")
		writeFindings(&report, supported)
	}

	report.WriteString("\n")
	switch {
	case len(unsupported) > 0:
		files := make(map[string]bool)
		for _, f := range unsupported {
			files[f.file] = true
		}
		fmt.Fprintf(&report, "Result: FAIL - %d unsupported ProgID usage(s) in %d file(s).\n",
			len(unsupported), len(files))
	case len(unresolved) > 0:
		fmt.Fprintf(&report, "Result: OK with warnings - every static ProgID is supported, "+
			"but %d dynamic ProgID(s) need manual verification.\n", len(unresolved))
	default:
		report.WriteString("Result: OK - every ProgID found is supported by AxonASP.\n")
	}
	return report.String()
}

// writeFindings writes one report section, one finding per line.
func writeFindings(report *strings.Builder, findings []finding) {
	for _, f := range findings {
		if f.expr != "" {
			fmt.Fprintf(report, "  %s:%d  %s(%s)\n", f.file, f.line, f.call, f.expr)
		} else if f.progID == "" {
			fmt.Fprintf(report, "  %s:%d  %s(\"\")  [empty ProgID]\n", f.file, f.line, f.call)
		} else {
			fmt.Fprintf(report, "  %s:%d  %s(\"%s\")\n", f.file, f.line, f.call, f.progID)
		}
	}
}

// writeSupportedList prints every ProgID AxonASP supports, sorted.
func writeSupportedList(out io.Writer) {
	names := make([]string, 0, len(supportedProgIDs))
	for _, canonical := range supportedProgIDs {
		names = append(names, canonical)
	}
	sort.Strings(names)
	fmt.Fprintln(out, "ProgIDs supported by AxonASP Server.CreateObject:")
	for _, name := range names {
		fmt.Fprintln(out, "  "+name)
	}
	fmt.Fprintln(out, "  G3Crypto, G3.Crypto")
	fmt.Fprintln(out, "  Legacy .NET hash providers, e.g. System.Security.Cryptography.SHA256CryptoServiceProvider")
}
