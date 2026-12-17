//go:build !wasm && !lib_g3zip_disabled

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
	"archive/zip"
	"compress/flate"
	"errors"
	"io"
	"os"
	"path"
	"path/filepath"
	"strconv"
	"strings"
	"time"
)

const (
	easyZipAddDirNames     int64 = 1
	easyZipAddZipTime      int64 = 2
	easyZipAddRecurseDirs  int64 = 4
	easyZipAddHiddenFiles  int64 = 8
	easyZipAddEncrypt      int64 = 16
	easyZipAddSeparateDirs int64 = 32

	xstandardZipVersion = "AxonASP G3ZIP 1.0"
)

// g3zipEntryMeta holds cached metadata for one entry inside a ZIP archive.
type g3zipEntryMeta struct {
	fullName       string
	name           string
	relDir         string
	compressedSize int64
	size           int64
	modified       time.Time
	crc32          uint32
	isDir          bool
	externalAttrs  uint32
	encrypted      bool
	comment        string
}

// g3zipCompat stores per-instance state for ASPZip.EasyZip and XStandard.Zip aliases.
type g3zipCompat struct {
	progID         string
	zipFileName    string
	basePath       string
	destDirectory  string
	password       string
	lastMessage    string
	args           []string
	addOptions     int64
	extractOptions int64
	successCount   int64
	errorCode      int64
	overwrite      bool
	pathInfo       bool
	debug          bool

	cachedPath    string
	cachedModTime time.Time
	cachedSize    int64
	cachedItems   []g3zipEntryMeta
}

// G3ZipEntry exposes one archive item returned by XStandard.Zip.Contents or EasyZIP.GetZipItems.
type G3ZipEntry struct {
	name           string
	path           string
	fullName       string
	comment        string
	size           int64
	compressedSize int64
	itemType       int64 // 1 = folder, 2 = file
	modified       time.Time
	crc32          uint32
	encrypted      bool
}

// newG3ZipCompat allocates compatibility state with defaults matching legacy components.
func newG3ZipCompat(progID string) *g3zipCompat {
	return &g3zipCompat{
		progID:    progID,
		overwrite: true,
	}
}

// newG3ZipObjectWithProgID instantiates G3Zip with compatibility state initialized for an alias ProgID.
func (vm *VM) newG3ZipObjectWithProgID(progID string) Value {
	obj := &G3Zip{
		vm:     vm,
		compat: newG3ZipCompat(progID),
	}
	id := vm.nextDynamicNativeID
	vm.nextDynamicNativeID++
	vm.g3zipItems[id] = obj
	return Value{Type: VTNativeObject, Num: id}
}

// newG3ZipEntryObject registers a G3ZipEntry in the VM and returns its native handle.
func (vm *VM) newG3ZipEntryObject(entry *G3ZipEntry) Value {
	id := vm.nextDynamicNativeID
	vm.nextDynamicNativeID++
	vm.g3zipEntryItems[id] = entry
	return Value{Type: VTNativeObject, Num: id}
}

// DispatchPropertyGet returns metadata properties for a G3ZipEntry item.
func (e *G3ZipEntry) DispatchPropertyGet(propertyName string) Value {
	switch strings.ToLower(propertyName) {
	case "name":
		return NewString(e.name)
	case "path":
		return NewString(e.path)
	case "fullname":
		return NewString(e.fullName)
	case "size":
		return NewInteger(e.size)
	case "compressedsize":
		return NewInteger(e.compressedSize)
	case "date":
		return NewDate(e.modified)
	case "type":
		return NewInteger(e.itemType)
	case "crc":
		return NewInteger(int64(e.crc32))
	case "encrypted":
		return NewBool(e.encrypted)
	case "comment":
		return NewString(e.comment)
	}
	return NewEmpty()
}

// DispatchMethod routes method-style property reads on G3ZipEntry.
func (e *G3ZipEntry) DispatchMethod(methodName string, args []Value) Value {
	return e.DispatchPropertyGet(methodName)
}

func (z *G3Zip) ensureCompat() *g3zipCompat {
	if z.compat == nil {
		z.compat = newG3ZipCompat("g3zip")
	}
	return z.compat
}

func (c *g3zipCompat) invalidateCache() {
	c.cachedPath = ""
	c.cachedModTime = time.Time{}
	c.cachedSize = 0
	c.cachedItems = nil
}

func (c *g3zipCompat) setSuccess(count int64) {
	c.errorCode = 0
	c.lastMessage = ""
	c.successCount = count
}

func (c *g3zipCompat) setError(code int64, msg string) {
	c.errorCode = code
	c.lastMessage = msg
	c.successCount = 0
}

func compatToInt64(v Value) int64 {
	switch v.Type {
	case VTInteger:
		return v.Num
	case VTDouble:
		return int64(v.Flt)
	case VTBool:
		if v.Num != 0 {
			return 1
		}
		return 0
	case VTString:
		parsed, err := strconv.ParseInt(strings.TrimSpace(v.String()), 10, 64)
		if err == nil {
			return parsed
		}
	}
	return 0
}

func compatToBool(v Value) bool {
	if b, ok := v.CoerceBool(); ok {
		return b
	}
	return false
}

// dispatchCompatPropertyGet handles ASPZip.EasyZip and XStandard.Zip property reads.
func (z *G3Zip) dispatchCompatPropertyGet(propertyName string) (Value, bool) {
	c := z.ensureCompat()
	switch strings.ToLower(propertyName) {
	case "zipfilename":
		return NewString(c.zipFileName), true
	case "basepath":
		return NewString(c.basePath), true
	case "destdirectory", "extractpath":
		return NewString(c.destDirectory), true
	case "addoptions":
		return NewInteger(c.addOptions), true
	case "extractoptions":
		return NewInteger(c.extractOptions), true
	case "overwrite":
		return NewBool(c.overwrite), true
	case "pathinfo":
		return NewBool(c.pathInfo), true
	case "debug":
		return NewBool(c.debug), true
	case "password":
		return NewString(c.password), true
	case "error", "errorcode":
		return NewInteger(c.errorCode), true
	case "lastmessage", "errordescription":
		return NewString(c.lastMessage), true
	case "successcnt":
		return NewInteger(c.successCount), true
	case "argscount":
		return NewInteger(int64(len(c.args))), true
	case "version":
		return NewString(xstandardZipVersion), true
	case "adddirnames":
		return NewInteger(easyZipAddDirNames), true
	case "addziptime":
		return NewInteger(easyZipAddZipTime), true
	case "addrecursedirs":
		return NewInteger(easyZipAddRecurseDirs), true
	case "addhiddenfiles":
		return NewInteger(easyZipAddHiddenFiles), true
	case "addencrypt":
		return NewInteger(easyZipAddEncrypt), true
	case "addseparatedirs":
		return NewInteger(easyZipAddSeparateDirs), true
	}
	return NewEmpty(), false
}

// dispatchCompatPropertySet handles ASPZip.EasyZip and XStandard.Zip property assignments.
func (z *G3Zip) dispatchCompatPropertySet(propertyName string, args []Value) bool {
	if len(args) < 1 {
		return false
	}
	c := z.ensureCompat()
	val := args[0]
	switch strings.ToLower(propertyName) {
	case "zipfilename":
		next := val.String()
		if next != c.zipFileName {
			c.zipFileName = next
			c.invalidateCache()
		}
		return true
	case "basepath":
		c.basePath = val.String()
		return true
	case "destdirectory", "extractpath":
		c.destDirectory = val.String()
		return true
	case "addoptions":
		c.addOptions = compatToInt64(val)
		return true
	case "extractoptions":
		c.extractOptions = compatToInt64(val)
		return true
	case "overwrite":
		c.overwrite = compatToBool(val)
		return true
	case "pathinfo":
		c.pathInfo = compatToBool(val)
		return true
	case "debug":
		c.debug = compatToBool(val)
		return true
	case "password":
		c.password = val.String()
		return true
	}
	return false
}

// dispatchCompatMethod handles ASPZip.EasyZip and XStandard.Zip methods.
func (z *G3Zip) dispatchCompatMethod(method string, args []Value) (Value, bool) {
	c := z.ensureCompat()
	switch method {
	// ASPZip.EasyZip methods
	case "argsclear":
		c.args = c.args[:0]
		return NewBool(true), true
	case "argsadd":
		if len(args) < 1 {
			return NewInteger(int64(len(c.args))), true
		}
		item := strings.TrimSpace(args[0].String())
		if item != "" {
			c.args = append(c.args, item)
		}
		return NewInteger(int64(len(c.args))), true
	case "zip":
		return NewInteger(z.easyZip()), true
	case "unzip":
		destDir := ""
		if len(args) >= 1 {
			destDir = args[0].String()
		}
		return NewInteger(z.easyUnZip(destDir)), true
	case "removezip":
		return NewInteger(z.easyRemoveZip()), true
	case "getzipitemscount", "getzipitemcount":
		items, ok := z.loadCompatEntries()
		if !ok {
			return NewInteger(0), true
		}
		return NewInteger(int64(len(items))), true
	case "getzipitems":
		return z.compatItemsCollection(c.zipFileName), true
	case "getzipitem_filename", "getzipitem_name":
		entry, ok := z.compatEntryAt(args)
		if !ok {
			return NewString(""), true
		}
		return NewString(entry.fullName), true
	case "getzipitem_compressedsize":
		entry, ok := z.compatEntryAt(args)
		if !ok {
			return NewInteger(0), true
		}
		return NewInteger(entry.compressedSize), true
	case "getzipitem_uncompressedsize":
		entry, ok := z.compatEntryAt(args)
		if !ok {
			return NewInteger(0), true
		}
		return NewInteger(entry.size), true
	case "getzipitem_date":
		entry, ok := z.compatEntryAt(args)
		if !ok {
			return NewEmpty(), true
		}
		return NewDate(entry.modified), true
	case "getzipitem_time":
		entry, ok := z.compatEntryAt(args)
		if !ok {
			return NewString(""), true
		}
		return NewString(entry.modified.Format("15:04:05")), true
	case "getzipitem_ratio":
		entry, ok := z.compatEntryAt(args)
		if !ok || entry.size <= 0 {
			return NewInteger(0), true
		}
		ratio := 100 - (entry.compressedSize*100)/entry.size
		if ratio < 0 {
			ratio = 0
		} else if ratio > 100 {
			ratio = 100
		}
		return NewInteger(ratio), true
	case "getzipitem_crc":
		entry, ok := z.compatEntryAt(args)
		if !ok {
			return NewInteger(0), true
		}
		return NewInteger(int64(entry.crc32)), true
	case "getzipitem_fileattr":
		entry, ok := z.compatEntryAt(args)
		if !ok {
			return NewInteger(0), true
		}
		return NewInteger(int64(entry.externalAttrs)), true
	case "getzipitem_encrypted":
		entry, ok := z.compatEntryAt(args)
		if !ok {
			return NewBool(false), true
		}
		return NewBool(entry.encrypted), true
	case "getzipitem_comment":
		entry, ok := z.compatEntryAt(args)
		if !ok {
			return NewString(""), true
		}
		return NewString(entry.comment), true

	// XStandard.Zip methods
	case "pack":
		if len(args) < 2 {
			c.setError(1, "Pack requires source path and zip path")
			return NewBool(false), true
		}
		storePath := false
		if len(args) >= 3 {
			storePath = compatToBool(args[2])
		}
		newPath := ""
		if len(args) >= 4 {
			newPath = args[3].String()
		}
		compressionLevel := 6
		if len(args) >= 5 {
			compressionLevel = int(compatToInt64(args[4]))
		}
		return NewBool(z.xstandardPack(args[0].String(), args[1].String(), storePath, newPath, compressionLevel)), true
	case "unpack":
		if len(args) < 2 {
			c.setError(1, "UnPack requires zip path and destination folder")
			return NewBool(false), true
		}
		pattern := "*"
		if len(args) >= 3 && strings.TrimSpace(args[2].String()) != "" {
			pattern = args[2].String()
		}
		return NewBool(z.xstandardUnPack(args[0].String(), args[1].String(), pattern)), true
	case "contents":
		if len(args) < 1 {
			c.setError(1, "Contents requires zip path")
			return z.vm.newCollectionObject(), true
		}
		return z.compatItemsCollection(args[0].String()), true
	case "move":
		if len(args) < 3 {
			c.setError(1, "Move requires source entry, destination entry, and zip path")
			return NewBool(false), true
		}
		return NewBool(z.xstandardMove(args[0].String(), args[1].String(), args[2].String())), true
	case "delete":
		if len(args) < 2 {
			c.setError(1, "Delete requires item path and zip path")
			return NewBool(false), true
		}
		return NewBool(z.xstandardDelete(args[0].String(), args[1].String())), true
	}
	return NewEmpty(), false
}

func (z *G3Zip) compatEntryAt(args []Value) (g3zipEntryMeta, bool) {
	if len(args) < 1 {
		return g3zipEntryMeta{}, false
	}
	idx := int(compatToInt64(args[0]))
	items, ok := z.loadCompatEntries()
	if !ok || idx < 0 || idx >= len(items) {
		return g3zipEntryMeta{}, false
	}
	return items[idx], true
}

func (z *G3Zip) resolveCompatPath(rawPath string) string {
	trimmed := strings.TrimSpace(rawPath)
	if trimmed == "" {
		return ""
	}
	if filepath.IsAbs(trimmed) || strings.HasPrefix(trimmed, "\\\\") || filepath.VolumeName(trimmed) != "" {
		return filepath.Clean(trimmed)
	}
	c := z.ensureCompat()
	if strings.TrimSpace(c.basePath) != "" {
		baseFull := z.getFullPath(c.basePath)
		return filepath.Clean(filepath.Join(baseFull, trimmed))
	}
	return z.getFullPath(trimmed)
}

func parseArchiveEntryMeta(f *zip.File) g3zipEntryMeta {
	slashName := strings.TrimLeft(filepath.ToSlash(f.Name), "/")
	isDir := f.FileInfo().IsDir() || strings.HasSuffix(slashName, "/")
	trimmed := strings.TrimSuffix(slashName, "/")
	baseName := path.Base(trimmed)
	if baseName == "." || baseName == "/" {
		baseName = ""
	}
	dirPart := path.Dir(trimmed)
	relDir := ""
	if dirPart != "." && dirPart != "/" && dirPart != "" {
		relDir = dirPart + "/"
	}
	return g3zipEntryMeta{
		fullName:       f.Name,
		name:           baseName,
		relDir:         relDir,
		compressedSize: int64(f.CompressedSize64),
		size:           int64(f.UncompressedSize64),
		modified:       f.Modified,
		crc32:          f.CRC32,
		isDir:          isDir,
		externalAttrs:  f.ExternalAttrs,
		encrypted:      (f.Flags & 0x1) != 0,
		comment:        f.Comment,
	}
}

func (z *G3Zip) loadCompatEntriesFromPath(zipPath string) ([]g3zipEntryMeta, error) {
	c := z.ensureCompat()
	trimmed := strings.TrimSpace(zipPath)
	if trimmed == "" {
		if z.reader != nil {
			items := make([]g3zipEntryMeta, len(z.reader.File))
			for i, f := range z.reader.File {
				items[i] = parseArchiveEntryMeta(f)
			}
			return items, nil
		}
		return nil, errors.New("zip file path is empty")
	}

	fullPath := z.getFullPath(trimmed)
	info, err := os.Stat(fullPath)
	if err != nil {
		return nil, err
	}
	if c.cachedPath == fullPath && c.cachedSize == info.Size() && c.cachedModTime.Equal(info.ModTime()) && c.cachedItems != nil {
		return c.cachedItems, nil
	}

	r, err := zip.OpenReader(fullPath)
	if err != nil {
		return nil, err
	}
	defer r.Close()

	items := make([]g3zipEntryMeta, len(r.File))
	for i, f := range r.File {
		items[i] = parseArchiveEntryMeta(f)
	}
	c.cachedPath = fullPath
	c.cachedSize = info.Size()
	c.cachedModTime = info.ModTime()
	c.cachedItems = items
	return items, nil
}

func (z *G3Zip) loadCompatEntries() ([]g3zipEntryMeta, bool) {
	c := z.ensureCompat()
	items, err := z.loadCompatEntriesFromPath(c.zipFileName)
	if err != nil {
		c.setError(1, err.Error())
		return nil, false
	}
	c.errorCode = 0
	c.lastMessage = ""
	return items, true
}

func (z *G3Zip) compatItemsCollection(zipPath string) Value {
	c := z.ensureCompat()
	col := z.vm.newCollectionObject()
	items, err := z.loadCompatEntriesFromPath(zipPath)
	if err != nil {
		c.setError(1, err.Error())
		return col
	}
	c.errorCode = 0
	c.lastMessage = ""
	for _, item := range items {
		itemType := int64(2)
		if item.isDir {
			itemType = 1
		}
		entry := &G3ZipEntry{
			name:           item.name,
			path:           item.relDir,
			fullName:       item.fullName,
			comment:        item.comment,
			size:           item.size,
			compressedSize: item.compressedSize,
			itemType:       itemType,
			modified:       item.modified,
			crc32:          item.crc32,
			encrypted:      item.encrypted,
		}
		entryVal := z.vm.newG3ZipEntryObject(entry)
		z.vm.dispatchCollectionMethod(col.Num, "Add", []Value{entryVal})
	}
	return col
}

// matchWildcard matches Classic ASP/Windows patterns (treating * and *.* as match-all) case-insensitively.
func matchWildcard(pattern, candidate string) bool {
	p := strings.ToLower(strings.TrimSpace(filepath.ToSlash(pattern)))
	c := strings.ToLower(strings.TrimSpace(filepath.ToSlash(candidate)))
	if p == "" || p == "*" || p == "*.*" {
		return true
	}
	if ok, err := path.Match(p, c); err == nil && ok {
		return true
	}
	if !strings.Contains(p, "/") {
		if ok, err := path.Match(p, path.Base(c)); err == nil && ok {
			return true
		}
	}
	return false
}

func matchAnyWildcard(patterns []string, candidate string) bool {
	if len(patterns) == 0 {
		return true
	}
	for _, p := range patterns {
		if matchWildcard(p, candidate) {
			return true
		}
	}
	return false
}

type compatSourceFile struct {
	diskPath string
	zipName  string
}

func (z *G3Zip) collectSourceFiles(spec string, storePath bool, newPath string, recurse bool) ([]compatSourceFile, error) {
	trimmed := strings.TrimSpace(spec)
	if trimmed == "" {
		return nil, nil
	}
	prefix := strings.Trim(filepath.ToSlash(strings.TrimSpace(newPath)), "/")
	wrapName := func(relName string) string {
		clean := strings.TrimLeft(filepath.ToSlash(relName), "/")
		if prefix != "" {
			if clean == "" {
				return prefix
			}
			return prefix + "/" + clean
		}
		return clean
	}

	resolved := z.resolveCompatPath(trimmed)
	hasWildcard := strings.ContainsAny(trimmed, "*?")
	if !hasWildcard {
		info, err := os.Stat(resolved)
		if err != nil {
			return nil, err
		}
		if !info.IsDir() {
			zipName := filepath.Base(resolved)
			if storePath {
				if rel, relErr := z.relativeStorePath(resolved); relErr == nil && rel != "" {
					zipName = rel
				}
			}
			return []compatSourceFile{{diskPath: resolved, zipName: wrapName(zipName)}}, nil
		}

		var out []compatSourceFile
		baseRoot := filepath.Dir(resolved)
		if !storePath {
			baseRoot = resolved
		}
		err = filepath.WalkDir(resolved, func(p string, d os.DirEntry, walkErr error) error {
			if walkErr != nil {
				return walkErr
			}
			if d.IsDir() {
				if !recurse && p != resolved {
					return filepath.SkipDir
				}
				return nil
			}
			rel, err := filepath.Rel(baseRoot, p)
			if err != nil {
				rel = filepath.Base(p)
			}
			out = append(out, compatSourceFile{diskPath: p, zipName: wrapName(rel)})
			return nil
		})
		return out, err
	}

	dirPart := filepath.Dir(resolved)
	pat := filepath.Base(resolved)
	info, err := os.Stat(dirPart)
	if err != nil {
		return nil, err
	}
	if !info.IsDir() {
		return nil, os.ErrNotExist
	}

	var out []compatSourceFile
	err = filepath.WalkDir(dirPart, func(p string, d os.DirEntry, walkErr error) error {
		if walkErr != nil {
			return walkErr
		}
		if d.IsDir() {
			if !recurse && p != dirPart {
				return filepath.SkipDir
			}
			return nil
		}
		if !matchWildcard(pat, d.Name()) {
			return nil
		}
		zipName := d.Name()
		if storePath {
			if rel, relErr := z.relativeStorePath(p); relErr == nil && rel != "" {
				zipName = rel
			}
		} else if recurse {
			if rel, relErr := filepath.Rel(dirPart, p); relErr == nil && rel != "" {
				zipName = rel
			}
		}
		out = append(out, compatSourceFile{diskPath: p, zipName: wrapName(zipName)})
		return nil
	})
	return out, err
}

func (z *G3Zip) relativeStorePath(absPath string) (string, error) {
	c := z.ensureCompat()
	if strings.TrimSpace(c.basePath) != "" {
		base := z.getFullPath(c.basePath)
		if rel, err := filepath.Rel(base, absPath); err == nil && !strings.HasPrefix(rel, "..") {
			return filepath.ToSlash(rel), nil
		}
	}
	if z.vm != nil && z.vm.host != nil && z.vm.host.Server() != nil {
		root := z.vm.host.Server().MapPath("/")
		if rel, err := filepath.Rel(root, absPath); err == nil && !strings.HasPrefix(rel, "..") {
			return filepath.ToSlash(rel), nil
		}
	}
	wd, err := os.Getwd()
	if err == nil {
		if rel, relErr := filepath.Rel(wd, absPath); relErr == nil && !strings.HasPrefix(rel, "..") {
			return filepath.ToSlash(rel), nil
		}
	}
	return filepath.Base(absPath), nil
}

func writeCompatSourceEntry(zw *zip.Writer, src compatSourceFile, compressionLevel int) error {
	fileToZip, err := os.Open(src.diskPath)
	if err != nil {
		return err
	}
	defer fileToZip.Close()

	info, err := fileToZip.Stat()
	if err != nil {
		return err
	}
	header, err := zip.FileInfoHeader(info)
	if err != nil {
		return err
	}
	header.Name = src.zipName
	if compressionLevel == 0 {
		header.Method = zip.Store
	} else {
		header.Method = zip.Deflate
	}
	entryWriter, err := zw.CreateHeader(header)
	if err != nil {
		return err
	}
	_, err = io.Copy(entryWriter, fileToZip)
	return err
}

func configureDeflateLevel(zw *zip.Writer, level int) {
	if level <= 0 {
		return
	}
	if level > 9 {
		level = 9
	}
	zw.RegisterCompressor(zip.Deflate, func(out io.Writer) (io.WriteCloser, error) {
		return flate.NewWriter(out, level)
	})
}

func (z *G3Zip) easyZip() int64 {
	c := z.ensureCompat()
	if strings.TrimSpace(c.zipFileName) == "" {
		c.setError(1, "ZipFileName is empty")
		return c.errorCode
	}
	if len(c.args) == 0 {
		c.setError(2, "No source arguments added")
		return c.errorCode
	}

	z.Close()
	fullZipPath := z.getFullPath(c.zipFileName)
	if err := os.MkdirAll(filepath.Dir(fullZipPath), 0755); err != nil {
		c.setError(3, err.Error())
		return c.errorCode
	}

	storePath := c.pathInfo || (c.addOptions&easyZipAddDirNames) != 0
	recurse := (c.addOptions & easyZipAddRecurseDirs) != 0

	seen := make(map[string]struct{})
	var files []compatSourceFile
	for _, arg := range c.args {
		argRecurse := recurse
		if !strings.ContainsAny(arg, "*?") {
			if info, err := os.Stat(z.resolveCompatPath(arg)); err == nil && info.IsDir() {
				argRecurse = true
			}
		}
		collected, err := z.collectSourceFiles(arg, storePath, "", argRecurse)
		if err != nil {
			c.setError(4, err.Error())
			return c.errorCode
		}
		for _, f := range collected {
			key := strings.ToLower(f.zipName)
			if _, exists := seen[key]; exists {
				continue
			}
			seen[key] = struct{}{}
			files = append(files, f)
		}
	}

	tmpFile, err := os.CreateTemp(filepath.Dir(fullZipPath), ".axonasp-zip-*")
	if err != nil {
		c.setError(5, err.Error())
		return c.errorCode
	}
	tmpPath := tmpFile.Name()
	cleanupTmp := true
	defer func() {
		if cleanupTmp {
			os.Remove(tmpPath)
		}
	}()

	zw := zip.NewWriter(tmpFile)
	var written int64
	for _, src := range files {
		if err := writeCompatSourceEntry(zw, src, flate.DefaultCompression); err != nil {
			zw.Close()
			tmpFile.Close()
			c.setError(6, err.Error())
			return c.errorCode
		}
		written++
	}

	if err := zw.Close(); err != nil {
		tmpFile.Close()
		c.setError(6, err.Error())
		return c.errorCode
	}
	if err := tmpFile.Close(); err != nil {
		c.setError(6, err.Error())
		return c.errorCode
	}
	if err := os.Rename(tmpPath, fullZipPath); err != nil {
		c.setError(7, err.Error())
		return c.errorCode
	}
	cleanupTmp = false
	c.invalidateCache()
	c.setSuccess(written)
	return 0
}

func (z *G3Zip) easyUnZip(destArg string) int64 {
	c := z.ensureCompat()
	if strings.TrimSpace(c.zipFileName) == "" {
		c.setError(1, "ZipFileName is empty")
		return c.errorCode
	}
	fullZipPath := z.getFullPath(c.zipFileName)

	targetRaw := strings.TrimSpace(destArg)
	if targetRaw == "" {
		targetRaw = strings.TrimSpace(c.destDirectory)
	}
	if targetRaw == "" {
		targetRaw = strings.TrimSpace(c.basePath)
	}
	var targetDir string
	if targetRaw == "" {
		targetDir = filepath.Dir(fullZipPath)
	} else {
		targetDir = z.getFullPath(targetRaw)
	}

	count, err := z.extractWithPatterns(fullZipPath, targetDir, c.args, c.overwrite)
	if err != nil {
		c.setError(2, err.Error())
		return c.errorCode
	}
	c.setSuccess(count)
	return 0
}

func (z *G3Zip) easyRemoveZip() int64 {
	c := z.ensureCompat()
	if strings.TrimSpace(c.zipFileName) == "" {
		c.setError(1, "ZipFileName is empty")
		return c.errorCode
	}
	if len(c.args) == 0 {
		c.setSuccess(0)
		return 0
	}

	fullZipPath := z.getFullPath(c.zipFileName)
	removed, err := z.rewriteArchive(fullZipPath, func(f *zip.File, zw *zip.Writer) (bool, error) {
		if matchAnyWildcard(c.args, f.Name) {
			return true, nil
		}
		return false, zw.Copy(f)
	})
	if err != nil {
		c.setError(2, err.Error())
		return c.errorCode
	}
	c.invalidateCache()
	c.setSuccess(removed)
	return 0
}

func (z *G3Zip) extractWithPatterns(fullZipPath, targetDir string, patterns []string, overwrite bool) (int64, error) {
	r, err := zip.OpenReader(fullZipPath)
	if err != nil {
		return 0, err
	}
	defer r.Close()

	cleanTarget := filepath.Clean(targetDir)
	if err := os.MkdirAll(cleanTarget, 0755); err != nil {
		return 0, err
	}

	var count int64
	for _, f := range r.File {
		if !matchAnyWildcard(patterns, f.Name) {
			continue
		}
		destPath := filepath.Clean(filepath.Join(cleanTarget, f.Name))
		if !strings.HasPrefix(destPath, cleanTarget+string(os.PathSeparator)) && destPath != cleanTarget {
			return count, errors.New("archive entry escapes destination directory")
		}
		if f.FileInfo().IsDir() || strings.HasSuffix(f.Name, "/") {
			if err := os.MkdirAll(destPath, 0755); err != nil {
				return count, err
			}
			continue
		}
		if !overwrite {
			if _, statErr := os.Stat(destPath); statErr == nil {
				continue
			}
		}
		if err := os.MkdirAll(filepath.Dir(destPath), 0755); err != nil {
			return count, err
		}
		dstFile, err := os.OpenFile(destPath, os.O_WRONLY|os.O_CREATE|os.O_TRUNC, f.Mode())
		if err != nil {
			return count, err
		}
		rc, err := f.Open()
		if err != nil {
			dstFile.Close()
			return count, err
		}
		_, copyErr := io.Copy(dstFile, rc)
		rc.Close()
		closeErr := dstFile.Close()
		if copyErr != nil {
			return count, copyErr
		}
		if closeErr != nil {
			return count, closeErr
		}
		count++
	}
	return count, nil
}

// rewriteArchive reads fullZipPath, applies transform to each entry, writes to a temp file, closes all handles, and swaps it in.
func (z *G3Zip) rewriteArchive(fullZipPath string, transform func(f *zip.File, zw *zip.Writer) (modified bool, err error)) (int64, error) {
	z.Close()
	r, err := zip.OpenReader(fullZipPath)
	if err != nil {
		return 0, err
	}

	tmpFile, err := os.CreateTemp(filepath.Dir(fullZipPath), ".axonasp-zip-*")
	if err != nil {
		r.Close()
		return 0, err
	}
	tmpPath := tmpFile.Name()
	cleanupTmp := true
	defer func() {
		if cleanupTmp {
			os.Remove(tmpPath)
		}
	}()

	zw := zip.NewWriter(tmpFile)
	var changed int64
	for _, f := range r.File {
		didModify, stepErr := transform(f, zw)
		if stepErr != nil {
			zw.Close()
			tmpFile.Close()
			r.Close()
			return 0, stepErr
		}
		if didModify {
			changed++
		}
	}

	if err := zw.Close(); err != nil {
		tmpFile.Close()
		r.Close()
		return 0, err
	}
	if err := tmpFile.Close(); err != nil {
		r.Close()
		return 0, err
	}
	if err := r.Close(); err != nil {
		return 0, err
	}
	if err := os.Rename(tmpPath, fullZipPath); err != nil {
		return 0, err
	}
	cleanupTmp = false
	return changed, nil
}

func (z *G3Zip) xstandardPack(sourcePath, zipPath string, storePath bool, newPath string, compressionLevel int) bool {
	c := z.ensureCompat()
	if strings.TrimSpace(sourcePath) == "" || strings.TrimSpace(zipPath) == "" {
		c.setError(1, "Source path and zip path are required")
		return false
	}

	z.Close()
	fullZipPath := z.getFullPath(zipPath)
	if err := os.MkdirAll(filepath.Dir(fullZipPath), 0755); err != nil {
		c.setError(2, err.Error())
		return false
	}

	sources, err := z.collectSourceFiles(sourcePath, storePath, newPath, true)
	if err != nil {
		c.setError(3, err.Error())
		return false
	}

	if compressionLevel < 0 {
		compressionLevel = 0
	} else if compressionLevel > 9 {
		compressionLevel = 9
	}

	replacing := make(map[string]struct{}, len(sources))
	for _, src := range sources {
		replacing[strings.ToLower(strings.TrimLeft(filepath.ToSlash(src.zipName), "/"))] = struct{}{}
	}

	var existingReader *zip.ReadCloser
	if _, statErr := os.Stat(fullZipPath); statErr == nil {
		existingReader, err = zip.OpenReader(fullZipPath)
		if err != nil {
			c.setError(4, err.Error())
			return false
		}
	}

	tmpFile, err := os.CreateTemp(filepath.Dir(fullZipPath), ".axonasp-zip-*")
	if err != nil {
		if existingReader != nil {
			existingReader.Close()
		}
		c.setError(5, err.Error())
		return false
	}
	tmpPath := tmpFile.Name()
	cleanupTmp := true
	defer func() {
		if cleanupTmp {
			os.Remove(tmpPath)
		}
	}()

	zw := zip.NewWriter(tmpFile)
	configureDeflateLevel(zw, compressionLevel)

	if existingReader != nil {
		for _, f := range existingReader.File {
			key := strings.ToLower(strings.TrimLeft(filepath.ToSlash(f.Name), "/"))
			if _, overwriteEntry := replacing[key]; overwriteEntry {
				continue
			}
			if err := zw.Copy(f); err != nil {
				zw.Close()
				tmpFile.Close()
				existingReader.Close()
				c.setError(6, err.Error())
				return false
			}
		}
	}

	var added int64
	for _, src := range sources {
		if err := writeCompatSourceEntry(zw, src, compressionLevel); err != nil {
			zw.Close()
			tmpFile.Close()
			if existingReader != nil {
				existingReader.Close()
			}
			c.setError(6, err.Error())
			return false
		}
		added++
	}

	if err := zw.Close(); err != nil {
		tmpFile.Close()
		if existingReader != nil {
			existingReader.Close()
		}
		c.setError(6, err.Error())
		return false
	}
	if err := tmpFile.Close(); err != nil {
		if existingReader != nil {
			existingReader.Close()
		}
		c.setError(6, err.Error())
		return false
	}
	if existingReader != nil {
		if err := existingReader.Close(); err != nil {
			c.setError(6, err.Error())
			return false
		}
	}
	if err := os.Rename(tmpPath, fullZipPath); err != nil {
		c.setError(7, err.Error())
		return false
	}
	cleanupTmp = false
	c.invalidateCache()
	c.setSuccess(added)
	return true
}

func (z *G3Zip) xstandardUnPack(zipPath, destFolder, pattern string) bool {
	c := z.ensureCompat()
	if strings.TrimSpace(zipPath) == "" || strings.TrimSpace(destFolder) == "" {
		c.setError(1, "Zip path and destination folder are required")
		return false
	}
	fullZipPath := z.getFullPath(zipPath)
	targetDir := z.getFullPath(destFolder)
	var patterns []string
	if strings.TrimSpace(pattern) != "" {
		patterns = []string{pattern}
	}
	count, err := z.extractWithPatterns(fullZipPath, targetDir, patterns, true)
	if err != nil {
		c.setError(2, err.Error())
		return false
	}
	c.setSuccess(count)
	return true
}

func (z *G3Zip) xstandardMove(sourceEntry, destinationEntry, zipPath string) bool {
	c := z.ensureCompat()
	src := strings.TrimLeft(filepath.ToSlash(strings.TrimSpace(sourceEntry)), "/")
	dst := strings.TrimLeft(filepath.ToSlash(strings.TrimSpace(destinationEntry)), "/")
	if src == "" || dst == "" || strings.TrimSpace(zipPath) == "" {
		c.setError(1, "Source entry, destination entry, and zip path are required")
		return false
	}

	srcNoSlash := strings.TrimSuffix(src, "/")
	dstNoSlash := strings.TrimSuffix(dst, "/")
	fullZipPath := z.getFullPath(zipPath)

	moved, err := z.rewriteArchive(fullZipPath, func(f *zip.File, zw *zip.Writer) (bool, error) {
		entryName := strings.TrimLeft(filepath.ToSlash(f.Name), "/")
		var newName string
		switch {
		case strings.EqualFold(entryName, src):
			newName = dst
		case strings.EqualFold(strings.TrimSuffix(entryName, "/"), srcNoSlash) && strings.HasSuffix(entryName, "/"):
			newName = dstNoSlash + "/"
		case len(entryName) > len(srcNoSlash)+1 && strings.EqualFold(entryName[:len(srcNoSlash)+1], srcNoSlash+"/"):
			newName = dstNoSlash + entryName[len(srcNoSlash):]
		default:
			return false, zw.Copy(f)
		}

		hdr := f.FileHeader
		hdr.Name = newName
		rc, openErr := f.Open()
		if openErr != nil {
			return false, openErr
		}
		w, createErr := zw.CreateHeader(&hdr)
		if createErr != nil {
			rc.Close()
			return false, createErr
		}
		_, copyErr := io.Copy(w, rc)
		rc.Close()
		if copyErr != nil {
			return false, copyErr
		}
		return true, nil
	})
	if err != nil {
		c.setError(2, err.Error())
		return false
	}
	c.invalidateCache()
	if moved == 0 {
		c.setError(3, "Entry not found in archive")
		return false
	}
	c.setSuccess(moved)
	return true
}

func (z *G3Zip) xstandardDelete(itemPath, zipPath string) bool {
	c := z.ensureCompat()
	target := strings.TrimLeft(filepath.ToSlash(strings.TrimSpace(itemPath)), "/")
	if target == "" || strings.TrimSpace(zipPath) == "" {
		c.setError(1, "Item path and zip path are required")
		return false
	}

	targetNoSlash := strings.TrimSuffix(target, "/")
	fullZipPath := z.getFullPath(zipPath)

	deleted, err := z.rewriteArchive(fullZipPath, func(f *zip.File, zw *zip.Writer) (bool, error) {
		entryName := strings.TrimLeft(filepath.ToSlash(f.Name), "/")
		entryNoSlash := strings.TrimSuffix(entryName, "/")
		if strings.EqualFold(entryName, target) ||
			strings.EqualFold(entryNoSlash, targetNoSlash) ||
			(len(entryName) > len(targetNoSlash)+1 && strings.EqualFold(entryName[:len(targetNoSlash)+1], targetNoSlash+"/")) ||
			matchWildcard(target, entryName) {
			return true, nil
		}
		return false, zw.Copy(f)
	})
	if err != nil {
		c.setError(2, err.Error())
		return false
	}
	c.invalidateCache()
	c.setSuccess(deleted)
	return deleted > 0
}
