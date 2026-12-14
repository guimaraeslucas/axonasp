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
	"net/http"
	"net/http/httptest"
	"os"
	"path/filepath"
	"runtime"
	"testing"
)

// TestIsPathWithinPrefix verifies exact, nested, sibling-prefix, and OS-aware case matching.
func TestIsPathWithinPrefix(t *testing.T) {
	base := filepath.Join(t.TempDir(), "axonasp-pages")
	nested := filepath.Join(base, "sub", "directory-listing.html")
	sibling := base + "-public"
	siblingFile := filepath.Join(sibling, "file.html")
	rootPrefix := filepath.VolumeName(base) + string(os.PathSeparator)

	if !isPathWithinPrefix(base, base) {
		t.Fatalf("expected exact match for %q", base)
	}
	if !isPathWithinPrefix(nested, base) {
		t.Fatalf("expected nested path %q to match prefix %q", nested, base)
	}
	if isPathWithinPrefix(sibling, base) {
		t.Fatalf("expected sibling dir %q not to match prefix %q", sibling, base)
	}
	if isPathWithinPrefix(siblingFile, base) {
		t.Fatalf("expected sibling file %q not to match prefix %q", siblingFile, base)
	}
	if !isPathWithinPrefix(nested, rootPrefix) {
		t.Fatalf("expected path %q to match root prefix %q", nested, rootPrefix)
	}
	if isPathWithinPrefix("", base) || isPathWithinPrefix(base, "") {
		t.Fatalf("expected empty inputs to return false")
	}

	if isCaseInsensitiveFS() {
		upperNested := filepath.Join(filepath.Dir(base), "AXONASP-PAGES", "directory-listing.html")
		mixedBase := filepath.Join(filepath.Dir(base), "Axonasp-Pages")
		if !isPathWithinPrefix(upperNested, base) {
			t.Fatalf("expected uppercase path %q to match prefix %q on %s", upperNested, base, runtime.GOOS)
		}
		if !isPathWithinPrefix(mixedBase, base) {
			t.Fatalf("expected mixed-case dir %q to match prefix %q on %s", mixedBase, base, runtime.GOOS)
		}
	}
}

// TestHandleRequestBlocksDirectoryCaseVariants verifies that blocked_dirs cannot be
// bypassed using uppercase or mixed-case URL segments on case-insensitive filesystems.
func TestHandleRequestBlocksDirectoryCaseVariants(t *testing.T) {
	root := t.TempDir()
	blockedDir := filepath.Join(root, "axonasp-pages")
	publicSiblingDir := filepath.Join(root, "axonasp-pages-public")
	if err := os.MkdirAll(blockedDir, 0o755); err != nil {
		t.Fatalf("create blocked dir: %v", err)
	}
	if err := os.MkdirAll(publicSiblingDir, 0o755); err != nil {
		t.Fatalf("create public sibling dir: %v", err)
	}

	if err := os.WriteFile(filepath.Join(blockedDir, "directory-listing.html"), []byte("<html>blocked</html>"), 0o644); err != nil {
		t.Fatalf("write html file: %v", err)
	}
	if err := os.WriteFile(filepath.Join(blockedDir, "secret.asp"), []byte("<% Response.Write \"secret\" %>"), 0o644); err != nil {
		t.Fatalf("write asp file: %v", err)
	}
	if err := os.WriteFile(filepath.Join(publicSiblingDir, "ok.txt"), []byte("ok"), 0o644); err != nil {
		t.Fatalf("write public file: %v", err)
	}

	originalRootDir := RootDir
	originalDefaultPages := DefaultPages
	originalExecuteAsASP := ExecuteAsASPExtensions
	originalBlockedExtensions := BlockedExtensions
	originalBlockedFiles := BlockedFiles
	originalBlockedDirs := BlockedDirs
	originalBlockedPrefixes := blockedDirPrefixes
	originalWebConfig := activeWebConfig
	originalDirectoryListing := directoryListingRenderer
	defer func() {
		RootDir = originalRootDir
		DefaultPages = originalDefaultPages
		ExecuteAsASPExtensions = originalExecuteAsASP
		BlockedExtensions = originalBlockedExtensions
		BlockedFiles = originalBlockedFiles
		BlockedDirs = originalBlockedDirs
		blockedDirPrefixes = originalBlockedPrefixes
		activeWebConfig = originalWebConfig
		directoryListingRenderer = originalDirectoryListing
	}()

	RootDir = root
	DefaultPages = []string{"default.asp"}
	ExecuteAsASPExtensions = []string{".asp"}
	BlockedExtensions = nil
	BlockedFiles = nil
	BlockedDirs = []string{blockedDir}
	blockedDirPrefixes = buildBlockedDirPrefixes(BlockedDirs)
	activeWebConfig = nil
	directoryListingRenderer = nil

	cases := []struct {
		path   string
		status int
	}{
		{path: "/axonasp-pages/directory-listing.html", status: http.StatusNotFound},
		{path: "/AXONASP-PAGES/directory-listing.html", status: http.StatusNotFound},
		{path: "/Axonasp-Pages/directory-listing.html", status: http.StatusNotFound},
		{path: "/AXONASP-PAGES/secret.asp", status: http.StatusNotFound},
		{path: "/axonasp-pages-public/ok.txt", status: http.StatusOK},
	}

	for _, tc := range cases {
		rec := httptest.NewRecorder()
		req := httptest.NewRequest(http.MethodGet, "http://example.local"+tc.path, nil)
		handleRequest(rec, req)
		if rec.Code != tc.status {
			t.Fatalf("path %q: expected status %d, got %d", tc.path, tc.status, rec.Code)
		}
	}
}

// TestHandleRequestBlocksPhysicalPathAliases verifies that symlinks and Windows
// filesystem aliases (such as trailing dots) cannot bypass blocked_dirs or blocked_files.
func TestHandleRequestBlocksPhysicalPathAliases(t *testing.T) {
	root := t.TempDir()
	blockedDir := filepath.Join(root, "axonasp-pages")
	if err := os.MkdirAll(blockedDir, 0o755); err != nil {
		t.Fatalf("create blocked dir: %v", err)
	}
	if err := os.WriteFile(filepath.Join(blockedDir, "directory-listing.html"), []byte("<html>blocked</html>"), 0o644); err != nil {
		t.Fatalf("write html file: %v", err)
	}
	if err := os.WriteFile(filepath.Join(root, "global.asa"), []byte("<script language=\"vbscript\" runat=\"server\"></script>"), 0o644); err != nil {
		t.Fatalf("write global.asa: %v", err)
	}

	originalRootDir := RootDir
	originalDefaultPages := DefaultPages
	originalExecuteAsASP := ExecuteAsASPExtensions
	originalBlockedExtensions := BlockedExtensions
	originalBlockedFiles := BlockedFiles
	originalBlockedDirs := BlockedDirs
	originalBlockedPrefixes := blockedDirPrefixes
	originalWebConfig := activeWebConfig
	originalDirectoryListing := directoryListingRenderer
	defer func() {
		RootDir = originalRootDir
		DefaultPages = originalDefaultPages
		ExecuteAsASPExtensions = originalExecuteAsASP
		BlockedExtensions = originalBlockedExtensions
		BlockedFiles = originalBlockedFiles
		BlockedDirs = originalBlockedDirs
		blockedDirPrefixes = originalBlockedPrefixes
		activeWebConfig = originalWebConfig
		directoryListingRenderer = originalDirectoryListing
	}()

	RootDir = root
	DefaultPages = []string{"default.asp"}
	ExecuteAsASPExtensions = []string{".asp"}
	BlockedExtensions = nil
	BlockedFiles = []string{"global.asa"}
	BlockedDirs = []string{blockedDir}
	blockedDirPrefixes = buildBlockedDirPrefixes(BlockedDirs)
	activeWebConfig = nil
	directoryListingRenderer = nil

	if runtime.GOOS == "windows" {
		t.Run("windows_trailing_dots", func(t *testing.T) {
			for _, path := range []string{"/axonasp-pages./directory-listing.html", "/global.asa."} {
				rec := httptest.NewRecorder()
				req := httptest.NewRequest(http.MethodGet, "http://example.local"+path, nil)
				handleRequest(rec, req)
				if rec.Code != http.StatusNotFound {
					t.Fatalf("path %q: expected status %d, got %d", path, http.StatusNotFound, rec.Code)
				}
			}
		})
	}

	t.Run("symlink_alias", func(t *testing.T) {
		symlinkPath := filepath.Join(root, "alias-pages")
		if err := os.Symlink(blockedDir, symlinkPath); err != nil {
			t.Skipf("symlinks unavailable in this environment: %v", err)
		}
		rec := httptest.NewRecorder()
		req := httptest.NewRequest(http.MethodGet, "http://example.local/alias-pages/directory-listing.html", nil)
		handleRequest(rec, req)
		if rec.Code != http.StatusNotFound {
			t.Fatalf("symlink path expected status %d, got %d", http.StatusNotFound, rec.Code)
		}
	})
}
