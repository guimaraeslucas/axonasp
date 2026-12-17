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
package main

import (
	"os"
	"path/filepath"
	"strings"
	"testing"
)

// TestIsSupportedProgID verifies the supported list mirrors the runtime
// dispatch, including aliases, versioned ProgIDs, and crypto providers.
func TestIsSupportedProgID(t *testing.T) {
	supported := []string{
		"Scripting.FileSystemObject",
		"scripting.dictionary",
		" ADODB.Connection ",
		"ADODBOLE.Connection",
		"MSXML2.ServerXMLHTTP.6.0",
		"MSXML2.XMLHTTP.3.0",
		"WinHttp.WinHttpRequest.5.1",
		"Microsoft.XMLDOM",
		"Persits.Upload",
		"ASPZip.EasyZip",
		"aspZip.EasyZIP",
		"XStandard.Zip",
		"CDO.Message",
		"G3JSON",
		"G3Crypto",
		"G3.Crypto",
		"System.Security.Cryptography.SHA256CryptoServiceProvider",
		"MD5CryptoServiceProvider",
		"RegExp",
		"Collection",
	}
	for _, progID := range supported {
		if !isSupportedProgID(progID) {
			t.Errorf("isSupportedProgID(%q) = false, want true", progID)
		}
	}
	unsupported := []string{
		"",
		"   ",
		"MyCompany.CustomComponent",
		"ADODB.Recordset.2.8",
		"Scripting.FileSystemObject.1",
		"System.Security.Cryptography.RSACryptoServiceProvider",
		"G3Unknown",
	}
	for _, progID := range unsupported {
		if isSupportedProgID(progID) {
			t.Errorf("isSupportedProgID(%q) = true, want false", progID)
		}
	}
}

// TestScanSourceVBScript verifies detection of supported, unsupported,
// concatenated, and dynamic ProgIDs with exact line numbers, and that
// comments and HTML text produce no findings.
func TestScanSourceVBScript(t *testing.T) {
	source := "<html>\n" +
		"<body>Server.CreateObject(\"Html.Text\")</body>\n" +
		"<%\n" +
		"' Server.CreateObject(\"Commented.Out\")\n" +
		"REM Server.CreateObject(\"Rem.Comment\")\n" +
		"Set fso = Server.CreateObject(\"Scripting.FileSystemObject\")\n" +
		"Set conn = Server.CreateObject(\"ADODB.\" & \"Connection\")\n" +
		"Set custom = Server.CreateObject(\"MyCompany.CustomComponent\")\n" +
		"Set dyn = Server.CreateObject(progID)\n" +
		"Set bare = CreateObject(\"Scripting.Dictionary\")\n" +
		"Set other = foo.CreateObject(\"Not.Server\")\n" +
		"%>\n"
	findings := scanSource(source, "page.asp")
	if len(findings) != 5 {
		t.Fatalf("got %d findings, want 5: %+v", len(findings), findings)
	}
	want := []struct {
		line    int
		progID  string
		support bool
		expr    string
	}{
		{6, "Scripting.FileSystemObject", true, ""},
		{7, "ADODB.Connection", true, ""},
		{8, "MyCompany.CustomComponent", false, ""},
		{9, "", false, "progID"},
		{10, "Scripting.Dictionary", true, ""},
	}
	for i, w := range want {
		f := findings[i]
		if f.line != w.line || f.progID != w.progID || f.support != w.support || f.expr != w.expr {
			t.Errorf("finding %d = %+v, want line %d progID %q support %v expr %q",
				i, f, w.line, w.progID, w.support, w.expr)
		}
	}
}

// TestScanSourceJScript verifies JScript pages: single-quoted strings,
// ActiveXObject, concatenation with +, and // comments.
func TestScanSourceJScript(t *testing.T) {
	source := "<%@ Language=\"JScript\" %>\n" +
		"<%\n" +
		"// var x = new ActiveXObject(\"Commented.Out\");\n" +
		"var http = new ActiveXObject('MSXML2.ServerXMLHTTP.6.0');\n" +
		"var mail = Server.CreateObject(\"Persits.\" + \"MailSender\");\n" +
		"var custom = new ActiveXObject(\"Acme.Widget\");\n" +
		"%>\n"
	findings := scanSource(source, "page.asp")
	if len(findings) != 3 {
		t.Fatalf("got %d findings, want 3: %+v", len(findings), findings)
	}
	if !findings[0].support || findings[0].line != 4 {
		t.Errorf("finding 0 = %+v, want supported at line 4", findings[0])
	}
	if findings[1].progID != "Persits.MailSender" || !findings[1].support {
		t.Errorf("finding 1 = %+v, want supported Persits.MailSender", findings[1])
	}
	if findings[2].progID != "Acme.Widget" || findings[2].support {
		t.Errorf("finding 2 = %+v, want unsupported Acme.Widget", findings[2])
	}
}

// TestScanSourceForms verifies GetObject, <object progid>, script
// runat="server" blocks, and VBScript line continuations.
func TestScanSourceForms(t *testing.T) {
	source := "<object runat=\"server\" scope=\"application\" id=\"dict\" progid=\"Scripting.Dictionary\"></object>\n" +
		"<script language=\"VBScript\" runat=\"server\">\n" +
		"Set rs = GetObject(\"\", \"ADODB.Recordset\")\n" +
		"Set doc = GetObject(\"C:\\data\\file.doc\")\n" +
		"</script>\n" +
		"<%\n" +
		"Set zip = Server.CreateObject( _\n" +
		"    \"G3ZIP\")\n" +
		"%>\n"
	findings := scanSource(source, "global.asa")
	if len(findings) != 3 {
		t.Fatalf("got %d findings, want 3: %+v", len(findings), findings)
	}
	if findings[0].call != "<object progid>" || !findings[0].support || findings[0].line != 1 {
		t.Errorf("finding 0 = %+v, want supported <object progid> at line 1", findings[0])
	}
	if findings[1].progID != "ADODB.Recordset" || findings[1].line != 3 {
		t.Errorf("finding 1 = %+v, want ADODB.Recordset at line 3", findings[1])
	}
	if findings[2].progID != "G3ZIP" || !findings[2].support || findings[2].line != 7 {
		t.Errorf("finding 2 = %+v, want supported G3ZIP at line 7", findings[2])
	}
}

// TestScanSourceStringLiterals verifies that call names written inside
// example strings are ignored, and that a pure HTML document with an
// .asp extension produces no findings.
func TestScanSourceStringLiterals(t *testing.T) {
	source := "<%\n" +
		"Response.Write \"<h2>CreateObject('WScript.Shell')</h2>\"\n" +
		"Response.Write \"Set FSO = Server.CreateObject(\"\"Scripting.FileSystemObject\"\")\"\n" +
		"Set fso = Server.CreateObject(\"Scripting.FileSystemObject\")\n" +
		"%>\n"
	findings := scanSource(source, "page.asp")
	if len(findings) != 1 || findings[0].line != 4 {
		t.Errorf("findings = %+v, want one finding at line 4", findings)
	}

	html := "<html><body><pre>Set r = Server.CreateObject(\"G3REGEXP\")</pre></body></html>"
	if findings := scanSource(html, "doc.asp"); len(findings) != 0 {
		t.Errorf("HTML document findings = %+v, want none", findings)
	}
}

// TestScanDirectoryAndReport verifies the end-to-end audit over a folder
// tree, the report content, and the exit-code rules.
func TestScanDirectoryAndReport(t *testing.T) {
	dir := t.TempDir()
	write := func(rel, content string) {
		path := filepath.Join(dir, rel)
		if err := os.MkdirAll(filepath.Dir(path), 0o755); err != nil {
			t.Fatal(err)
		}
		if err := os.WriteFile(path, []byte(content), 0o644); err != nil {
			t.Fatal(err)
		}
	}
	write("ok.asp", "<% Set fso = Server.CreateObject(\"Scripting.FileSystemObject\") %>")
	write("sub/bad.asp", "<%\nSet x = Server.CreateObject(\"Acme.Widget\")\nSet y = Server.CreateObject(name)\n%>")
	write("notes.txt", "<% Set x = Server.CreateObject(\"Ignored.File\") %>")

	opts := options{dir: dir, recursive: true, extensions: map[string]bool{".asp": true}}
	result, err := scanDirectory(opts)
	if err != nil {
		t.Fatal(err)
	}
	if result.filesScanned != 2 {
		t.Errorf("filesScanned = %d, want 2", result.filesScanned)
	}
	report := buildReport(opts, result)
	for _, want := range []string{
		"UNSUPPORTED ProgIDs",
		"sub/bad.asp:2",
		"Acme.Widget",
		"UNRESOLVED ProgIDs",
		"Result: FAIL - 1 unsupported ProgID usage(s) in 1 file(s).",
	} {
		if !strings.Contains(report, want) {
			t.Errorf("report does not contain %q:\n%s", want, report)
		}
	}
	if code := exitCode(opts, result); code != 1 {
		t.Errorf("exitCode = %d, want 1", code)
	}

	opts.recursive = false
	result, err = scanDirectory(opts)
	if err != nil {
		t.Fatal(err)
	}
	if result.filesScanned != 1 {
		t.Errorf("non-recursive filesScanned = %d, want 1", result.filesScanned)
	}
	if code := exitCode(opts, result); code != 0 {
		t.Errorf("non-recursive exitCode = %d, want 0", code)
	}
}

// TestDecodeSource verifies legacy Windows-1252 bytes keep ASCII ProgIDs
// and line numbers intact.
func TestDecodeSource(t *testing.T) {
	raw := []byte("<% ' caf\xe9\nSet x = Server.CreateObject(\"G3JSON\") %>")
	findings := scanSource(decodeSource(raw), "legacy.asp")
	if len(findings) != 1 || findings[0].line != 2 || !findings[0].support {
		t.Errorf("findings = %+v, want one supported finding at line 2", findings)
	}
}
