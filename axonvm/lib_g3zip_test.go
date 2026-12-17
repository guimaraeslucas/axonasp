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
package axonvm

import (
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestG3Zip(t *testing.T) {
	vm := NewVM(nil, nil, 0)
	vm.host = &MockHost{}

	zipLib := vm.newG3ZipObject()
	if zipLib.Type != VTNativeObject {
		t.Fatalf("expected VTNativeObject, got %v", zipLib.Type)
	}

	obj := vm.g3zipItems[zipLib.Num]
	if obj == nil {
		t.Fatal("expected object in vm items")
	}

	defer os.Remove("test.zip")

	// Create zip
	res := obj.DispatchMethod("Create", []Value{NewString("test.zip")})
	if res.Type != VTBool || res.Num == 0 {
		t.Fatal("Failed to create zip")
	}

	obj.DispatchMethod("AddText", []Value{NewString("hello.txt"), NewString("world")})
	obj.DispatchMethod("Close", nil)

	// Read zip
	res = obj.DispatchMethod("Open", []Value{NewString("test.zip")})
	if res.Type != VTBool || res.Num == 0 {
		t.Fatal("Failed to open zip")
	}

	list := obj.DispatchMethod("List", nil)
	if list.Type != VTArray {
		t.Fatalf("expected Array, got %v", list.Type)
	}

	count := obj.DispatchPropertyGet("Count")
	if count.Num != 1 {
		t.Errorf("expected 1 file in zip, got %d", count.Num)
	}

	info := obj.DispatchMethod("GetFileInfo", []Value{NewString("hello.txt")})
	if info.Type != VTNativeObject {
		t.Fatalf("expected GetFileInfo to return native object, got %#v", info)
	}

	obj.DispatchMethod("Close", nil)
}

func TestG3ZipAddFileAbsolutePath(t *testing.T) {
	vm := NewVM(nil, nil, 0)
	vm.host = &MockHost{}

	zipLib := vm.newG3ZipObject()
	obj := vm.g3zipItems[zipLib.Num]
	if obj == nil {
		t.Fatal("expected object in vm items")
	}

	tmpFile, err := os.CreateTemp("", "axonasp-g3zip-*.txt")
	if err != nil {
		t.Fatalf("failed to create temp file: %v", err)
	}
	tmpFilePath := tmpFile.Name()
	if _, err := tmpFile.WriteString("absolute path content"); err != nil {
		tmpFile.Close()
		os.Remove(tmpFilePath)
		t.Fatalf("failed to write temp file: %v", err)
	}
	tmpFile.Close()
	defer os.Remove(tmpFilePath)

	zipFile, err := os.CreateTemp("", "axonasp-g3zip-*.zip")
	if err != nil {
		t.Fatalf("failed to create temp zip placeholder: %v", err)
	}
	zipPath := zipFile.Name()
	zipFile.Close()
	os.Remove(zipPath)
	defer os.Remove(zipPath)

	res := obj.DispatchMethod("Create", []Value{NewString(zipPath)})
	if res.Type != VTBool || res.Num == 0 {
		t.Fatal("failed to create zip using absolute path")
	}

	res = obj.DispatchMethod("AddFile", []Value{NewString(tmpFilePath), NewString("nested/file.txt")})
	if res.Type != VTBool || res.Num == 0 {
		t.Fatal("expected AddFile with absolute path to succeed")
	}

	obj.DispatchMethod("Close", nil)

	res = obj.DispatchMethod("Open", []Value{NewString(zipPath)})
	if res.Type != VTBool || res.Num == 0 {
		t.Fatal("failed to reopen generated zip")
	}

	list := obj.DispatchMethod("List", nil)
	if list.Type != VTArray {
		t.Fatalf("expected list to be array, got %v", list.Type)
	}
	entries := list.Arr.Values
	if len(entries) != 1 {
		t.Fatalf("expected 1 entry in zip, got %d", len(entries))
	}
	if entries[0].String() != "nested/file.txt" {
		t.Fatalf("expected normalized zip entry name nested/file.txt, got %q", entries[0].String())
	}

	obj.DispatchMethod("Close", nil)
}

// TestG3ZipEasyZipAlias verifies ASPZip.EasyZip compatibility methods and properties through Server.CreateObject.
func TestG3ZipEasyZipAlias(t *testing.T) {
	rootDir := t.TempDir()
	srcDir := filepath.Join(rootDir, "src")
	outDir := filepath.Join(rootDir, "out")
	if err := os.MkdirAll(srcDir, 0o755); err != nil {
		t.Fatalf("failed to create src dir: %v", err)
	}
	if err := os.WriteFile(filepath.Join(srcDir, "alpha.txt"), []byte("alpha content"), 0o644); err != nil {
		t.Fatalf("failed to write alpha.txt: %v", err)
	}
	if err := os.WriteFile(filepath.Join(srcDir, "beta.txt"), []byte("beta content"), 0o644); err != nil {
		t.Fatalf("failed to write beta.txt: %v", err)
	}
	if err := os.WriteFile(filepath.Join(srcDir, "skip.log"), []byte("ignored"), 0o644); err != nil {
		t.Fatalf("failed to write skip.log: %v", err)
	}

	source := `<%
Dim zip, i, count, names
Set zip = Server.CreateObject("ASPZip.EasyZip")
zip.ZipFileName = Server.MapPath("easy.zip")
zip.ArgsClear
zip.ArgsAdd Server.MapPath("src/*.txt")
zip.Zip
Response.Write zip.Error & "|" & zip.SuccessCNT & "|"

count = zip.GetZipItemsCount()
names = ""
For i = 0 To count - 1
    If i > 0 Then names = names & ","
    names = names & zip.GetZipItem_FileName(i) & ":" & zip.GetZipItem_UnCompressedSize(i) & ":" & IsDate(zip.GetZipItem_Date(i))
Next
Response.Write count & "|" & names & "|"

zip.DestDirectory = Server.MapPath("out")
zip.ArgsClear
zip.ArgsAdd "*.*"
zip.UnZip
Response.Write zip.Error & "|" & zip.SuccessCNT & "|"

zip.ArgsClear
zip.ArgsAdd "beta.txt"
zip.RemoveZip
Response.Write zip.Error & "|" & zip.SuccessCNT & "|" & zip.GetZipItemsCount()
Set zip = Nothing
%>`

	host := NewMockHost()
	host.Server().SetRootDir(rootDir)
	out := runASPSourceForTestWithHost(t, source, host)

	want := "0|2|2|alpha.txt:13:True,beta.txt:12:True|0|2|0|1|1"
	if out != want {
		t.Fatalf("ASPZip.EasyZip output = %q, want %q", out, want)
	}

	alphaBytes, err := os.ReadFile(filepath.Join(outDir, "alpha.txt"))
	if err != nil || string(alphaBytes) != "alpha content" {
		t.Fatalf("extracted alpha.txt mismatch: err=%v content=%q", err, string(alphaBytes))
	}
	betaBytes, err := os.ReadFile(filepath.Join(outDir, "beta.txt"))
	if err != nil || string(betaBytes) != "beta content" {
		t.Fatalf("extracted beta.txt mismatch: err=%v content=%q", err, string(betaBytes))
	}
}

// TestG3ZipXStandardAlias verifies XStandard.Zip compatibility methods, Contents iteration, Move, Delete, and UnPack.
func TestG3ZipXStandardAlias(t *testing.T) {
	rootDir := t.TempDir()
	srcDir := filepath.Join(rootDir, "docs")
	if err := os.MkdirAll(srcDir, 0o755); err != nil {
		t.Fatalf("failed to create docs dir: %v", err)
	}
	if err := os.WriteFile(filepath.Join(srcDir, "one.txt"), []byte("first file"), 0o644); err != nil {
		t.Fatalf("failed to write one.txt: %v", err)
	}
	if err := os.WriteFile(filepath.Join(srcDir, "two.jpg"), []byte("jpg bytes"), 0o644); err != nil {
		t.Fatalf("failed to write two.jpg: %v", err)
	}

	source := `<%
Dim objZip, objContents, objItem, itemsInfo
Set objZip = Server.CreateObject("XStandard.Zip")
Response.Write objZip.Pack(Server.MapPath("docs/one.txt"), Server.MapPath("xstd.zip"), False, "sub", 9) & "|"
Response.Write objZip.Pack(Server.MapPath("docs/two.jpg"), Server.MapPath("xstd.zip"), False, "", 6) & "|"

Set objContents = objZip.Contents(Server.MapPath("xstd.zip"))
Response.Write objContents.Count & "|"
Response.Write objContents.Item(1).Name & "|"
itemsInfo = ""
For Each objItem In objContents
    itemsInfo = itemsInfo & objItem.Path & objItem.Name & ":" & objItem.Size & ":" & objItem.Type & ";"
Next
Response.Write itemsInfo & "|"

Response.Write objZip.Move("sub/one.txt", "renamed/one.txt", Server.MapPath("xstd.zip")) & "|"
Response.Write objZip.Delete("two.jpg", Server.MapPath("xstd.zip")) & "|"
Response.Write objZip.Contents(Server.MapPath("xstd.zip")).Count & "|"
Response.Write objZip.UnPack(Server.MapPath("xstd.zip"), Server.MapPath("unpack"), "*.txt") & "|"
Response.Write objZip.ErrorCode
Set objZip = Nothing
%>`

	host := NewMockHost()
	host.Server().SetRootDir(rootDir)
	out := runASPSourceForTestWithHost(t, source, host)

	wantParts := []string{
		"True|True|2|one.txt|",
		"sub/one.txt:10:2;",
		"two.jpg:9:2;",
		"|True|True|1|True|0",
	}
	for _, part := range wantParts {
		if !strings.Contains(out, part) {
			t.Fatalf("XStandard.Zip output %q missing expected %q", out, part)
		}
	}

	unpackedPath := filepath.Join(rootDir, "unpack", "renamed", "one.txt")
	unpackedBytes, err := os.ReadFile(unpackedPath)
	if err != nil || string(unpackedBytes) != "first file" {
		t.Fatalf("expected unpacked file at %s, err=%v content=%q", unpackedPath, err, string(unpackedBytes))
	}
}
