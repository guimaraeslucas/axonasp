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
package asp

import (
	"os"
	"path/filepath"
	"testing"
	"time"
)

// TestSessionCaseInsensitiveContents verifies case-insensitive Session storage semantics.
func TestSessionCaseInsensitiveContents(t *testing.T) {
	session := NewSessionWithID("abc")
	session.Set("UserName", NewApplicationString("lucas"))

	value, ok := session.Get("username")
	if !ok {
		t.Fatalf("expected key to exist")
	}
	if value.Type != ApplicationValueString || value.Str != "lucas" {
		t.Fatalf("unexpected value: %#v", value)
	}
}

// TestSessionProperties verifies SessionID numeric, timeout, LCID, and codepage behavior.
func TestSessionProperties(t *testing.T) {
	session := NewSessionWithID("sid-123")

	if session.SessionIDNumeric() <= 0 {
		t.Fatalf("expected positive numeric SessionID")
	}

	session.SetTimeout(0)
	if session.GetTimeout() != 20 {
		t.Fatalf("expected default timeout 20, got %d", session.GetTimeout())
	}

	session.SetLCID(0)
	if session.GetLCID() != resolveDefaultSessionLCID() {
		t.Fatalf("expected default LCID %d, got %d", resolveDefaultSessionLCID(), session.GetLCID())
	}

	session.SetCodePage(0)
	if session.GetCodePage() != 65001 {
		t.Fatalf("expected default codepage 65001, got %d", session.GetCodePage())
	}
}

// TestSessionPersistenceRoundtrip verifies disk persistence lifecycle for session data.
func TestSessionPersistenceRoundtrip(t *testing.T) {
	tempDir := t.TempDir()
	SetSessionStorageDir(filepath.Join(tempDir, "session"))
	t.Cleanup(func() { SetSessionStorageDir("") })

	session, err := CreateSession()
	if err != nil {
		t.Fatalf("CreateSession returned error: %v", err)
	}

	session.Set("Counter", NewApplicationInteger(9))
	session.SetTimeout(25)
	if err := session.Save(); err != nil {
		t.Fatalf("Save returned error: %v", err)
	}

	loaded, found, err := LoadSession(session.ID)
	if err != nil {
		t.Fatalf("LoadSession returned error: %v", err)
	}
	if !found {
		t.Fatalf("expected saved session to be found")
	}

	counter, ok := loaded.Get("counter")
	if !ok || counter.Type != ApplicationValueInteger || counter.Num != 9 {
		t.Fatalf("unexpected loaded counter value: %#v, found=%v", counter, ok)
	}
	if loaded.GetTimeout() != 25 {
		t.Fatalf("expected timeout 25, got %d", loaded.GetTimeout())
	}
}

// TestSessionStaticObjectsPersistenceRoundtrip verifies Session.StaticObjects survives disk roundtrip.
func TestSessionStaticObjectsPersistenceRoundtrip(t *testing.T) {
	tempDir := t.TempDir()
	SetSessionStorageDir(filepath.Join(tempDir, "session"))
	t.Cleanup(func() { SetSessionStorageDir("") })

	session, err := CreateSession()
	if err != nil {
		t.Fatalf("CreateSession returned error: %v", err)
	}

	session.AddStaticObject("SessObj", NewApplicationString("__AXON_STATIC_OBJECT_PROGID__:Scripting.Dictionary"))
	if err := session.Save(); err != nil {
		t.Fatalf("Save returned error: %v", err)
	}

	loaded, found, err := LoadSession(session.ID)
	if err != nil {
		t.Fatalf("LoadSession returned error: %v", err)
	}
	if !found {
		t.Fatalf("expected saved session to be found")
	}

	staticObj, ok := loaded.GetStaticObject("sessobj")
	if !ok {
		t.Fatalf("expected static object to be restored")
	}
	if staticObj.Type != ApplicationValueString || staticObj.Str != "__AXON_STATIC_OBJECT_PROGID__:Scripting.Dictionary" {
		t.Fatalf("unexpected restored static object value: %#v", staticObj)
	}
}

// TestSessionLockAndAbandon verifies lock tracking and abandon state behavior.
func TestSessionLockAndAbandon(t *testing.T) {
	session := NewSessionWithID("lock")

	session.Lock()
	session.Lock()
	if !session.IsLocked() || session.GetLockCount() != 2 {
		t.Fatalf("unexpected lock state: locked=%v count=%d", session.IsLocked(), session.GetLockCount())
	}

	session.Abandon()
	if !session.IsAbandoned() {
		t.Fatalf("expected session to be marked abandoned")
	}
	if session.Count() != 0 {
		t.Fatalf("expected empty contents after abandon")
	}

	session.Unlock()
	session.Unlock()
	if session.IsLocked() || session.GetLockCount() != 0 {
		t.Fatalf("expected unlocked state after unlock calls")
	}
}

// TestGetOrCreateSessionReusesRegisteredInstance verifies that repeated lookups for one
// ASP session ID reuse the same in-memory Session object.
func TestGetOrCreateSessionReusesRegisteredInstance(t *testing.T) {
	tempDir := t.TempDir()
	SetSessionStorageDir(filepath.Join(tempDir, "session"))
	t.Cleanup(func() { SetSessionStorageDir("") })

	session, err := CreateSession()
	if err != nil {
		t.Fatalf("CreateSession returned error: %v", err)
	}
	session.Set("Counter", NewApplicationInteger(7))
	if err := session.Save(); err != nil {
		t.Fatalf("Save returned error: %v", err)
	}

	first, isNew, err := GetOrCreateSession(session.ID)
	if err != nil {
		t.Fatalf("GetOrCreateSession returned error: %v", err)
	}
	if isNew {
		t.Fatalf("expected existing session to be reused")
	}

	second, isNew, err := GetOrCreateSession(session.ID)
	if err != nil {
		t.Fatalf("second GetOrCreateSession returned error: %v", err)
	}
	if isNew {
		t.Fatalf("expected second lookup to reuse existing session")
	}
	if first != second {
		t.Fatalf("expected the same in-memory Session pointer to be reused")
	}

	second.Set("Counter", NewApplicationInteger(11))
	value, ok := first.Get("counter")
	if !ok || value.Type != ApplicationValueInteger || value.Num != 11 {
		t.Fatalf("expected shared session mutation to be visible, got %#v found=%v", value, ok)
	}
}

// TestSessionSaveIfDirty verifies that SaveIfDirty skips disk writes when state is clean.
func TestSessionSaveIfDirty(t *testing.T) {
	tempDir := t.TempDir()
	SetSessionStorageDir(filepath.Join(tempDir, "session"))
	t.Cleanup(func() { SetSessionStorageDir("") })

	session := NewSessionWithID("dirty-check")
	if err := session.Save(); err != nil {
		t.Fatalf("Save returned error: %v", err)
	}
	if session.IsDirty() {
		t.Fatalf("expected clean session after Save")
	}

	path := sessionFilePath(session.ID)
	before, err := os.ReadFile(path)
	if err != nil {
		t.Fatalf("failed reading baseline session file: %v", err)
	}

	if err := session.SaveIfDirty(); err != nil {
		t.Fatalf("SaveIfDirty returned error: %v", err)
	}

	afterNoChange, err := os.ReadFile(path)
	if err != nil {
		t.Fatalf("failed reading unchanged session file: %v", err)
	}
	if string(before) != string(afterNoChange) {
		t.Fatalf("expected no file change when session is clean")
	}

	session.Set("Counter", NewApplicationInteger(42))
	if !session.IsDirty() {
		t.Fatalf("expected session to be dirty after mutation")
	}
	if err := session.SaveIfDirty(); err != nil {
		t.Fatalf("SaveIfDirty after mutation returned error: %v", err)
	}
	if session.IsDirty() {
		t.Fatalf("expected clean session after SaveIfDirty")
	}

	afterChange, err := os.ReadFile(path)
	if err != nil {
		t.Fatalf("failed reading changed session file: %v", err)
	}
	if string(before) == string(afterChange) {
		t.Fatalf("expected file change after dirty session flush")
	}
}

// TestFlushRegisteredSessions verifies force and dirty-only flush modes against registered sessions.
func TestFlushRegisteredSessions(t *testing.T) {
	tempDir := t.TempDir()
	SetSessionStorageDir(filepath.Join(tempDir, "session"))
	t.Cleanup(func() { SetSessionStorageDir("") })

	defaultSessionStore.resetRegistry()

	session := NewSessionWithID("flush-1")
	registerSession(session)

	if err := FlushRegisteredSessions(false); err != nil {
		t.Fatalf("dirty flush failed: %v", err)
	}
	if session.IsDirty() {
		t.Fatalf("expected session clean after dirty flush")
	}

	session.Set("Name", NewApplicationString("axon"))
	if err := FlushRegisteredSessions(true); err != nil {
		t.Fatalf("forced flush failed: %v", err)
	}
	if session.IsDirty() {
		t.Fatalf("expected session clean after forced flush")
	}
}

// TestFlushRegisteredSessionsRemovesExpiredRegistered verifies expired registered sessions are deleted from disk and registry.
func TestFlushRegisteredSessionsRemovesExpiredRegistered(t *testing.T) {
	tempDir := t.TempDir()
	SetSessionStorageDir(filepath.Join(tempDir, "session"))
	t.Cleanup(func() { SetSessionStorageDir("") })

	defaultSessionStore.resetRegistry()

	session := NewSessionWithID("expired-registered")
	session.SetTimeout(1)
	session.mu.Lock()
	session.LastAccessed = time.Now().Add(-2 * time.Minute)
	session.dirty = false
	session.mu.Unlock()

	if err := session.Save(); err != nil {
		t.Fatalf("Save returned error: %v", err)
	}
	registerSession(session)

	if err := FlushRegisteredSessions(false); err != nil {
		t.Fatalf("FlushRegisteredSessions returned error: %v", err)
	}

	if _, err := os.Stat(sessionFilePath(session.ID)); !os.IsNotExist(err) {
		t.Fatalf("expected expired registered session file to be deleted, got err=%v", err)
	}
	if existing := getRegisteredSession(session.ID); existing != nil {
		t.Fatalf("expected expired registered session to be unregistered")
	}
}

// TestFlushRegisteredSessionsRemovesExpiredOrphanedDiskSession verifies orphaned expired files are cleaned during flush cycle.
func TestFlushRegisteredSessionsRemovesExpiredOrphanedDiskSession(t *testing.T) {
	tempDir := t.TempDir()
	SetSessionStorageDir(filepath.Join(tempDir, "session"))
	t.Cleanup(func() { SetSessionStorageDir("") })

	defaultSessionStore.resetRegistry()

	expired := NewSessionWithID("orphan-expired")
	expired.SetTimeout(1)
	expired.mu.Lock()
	expired.LastAccessed = time.Now().Add(-2 * time.Minute)
	expired.dirty = false
	expired.mu.Unlock()
	if err := expired.Save(); err != nil {
		t.Fatalf("Save expired returned error: %v", err)
	}

	active := NewSessionWithID("orphan-active")
	active.SetTimeout(20)
	active.mu.Lock()
	active.LastAccessed = time.Now()
	active.dirty = false
	active.mu.Unlock()
	if err := active.Save(); err != nil {
		t.Fatalf("Save active returned error: %v", err)
	}

	if err := FlushRegisteredSessions(false); err != nil {
		t.Fatalf("FlushRegisteredSessions returned error: %v", err)
	}

	if _, err := os.Stat(sessionFilePath(expired.ID)); !os.IsNotExist(err) {
		t.Fatalf("expected expired orphaned session file to be deleted, got err=%v", err)
	}
	if _, err := os.Stat(sessionFilePath(active.ID)); err != nil {
		t.Fatalf("expected active orphaned session file to remain, got err=%v", err)
	}
}

// TestSessionStoreIsolationAndCleanup verifies site-isolated stores honor default and script-defined timeouts independently.
func TestSessionStoreIsolationAndCleanup(t *testing.T) {
	dirA := filepath.Join(t.TempDir(), "site_a", "sessions")
	dirB := filepath.Join(t.TempDir(), "site_b", "sessions")
	storeA := NewSessionStore(dirA)
	storeB := NewSessionStore(dirB)

	sAScriptExpired, err := storeA.CreateSession()
	if err != nil {
		t.Fatalf("CreateSession storeA script expired failed: %v", err)
	}
	sAScriptExpired.SetTimeout(1)
	sAScriptExpired.mu.Lock()
	sAScriptExpired.LastAccessed = time.Now().Add(-2 * time.Minute)
	sAScriptExpired.mu.Unlock()
	if err := sAScriptExpired.Save(); err != nil {
		t.Fatalf("Save sAScriptExpired failed: %v", err)
	}

	sADefaultExpired, err := storeA.CreateSession()
	if err != nil {
		t.Fatalf("CreateSession storeA default expired failed: %v", err)
	}
	sADefaultExpired.mu.Lock()
	sADefaultExpired.LastAccessed = time.Now().Add(-21 * time.Minute)
	sADefaultExpired.mu.Unlock()
	if err := sADefaultExpired.Save(); err != nil {
		t.Fatalf("Save sADefaultExpired failed: %v", err)
	}

	sAActive, err := storeA.CreateSession()
	if err != nil {
		t.Fatalf("CreateSession storeA active failed: %v", err)
	}
	sAActive.SetTimeout(60)
	if err := sAActive.Save(); err != nil {
		t.Fatalf("Save sAActive failed: %v", err)
	}

	sBExpired, err := storeB.CreateSession()
	if err != nil {
		t.Fatalf("CreateSession storeB expired failed: %v", err)
	}
	sBExpired.SetTimeout(1)
	sBExpired.mu.Lock()
	sBExpired.LastAccessed = time.Now().Add(-2 * time.Minute)
	sBExpired.mu.Unlock()
	if err := sBExpired.Save(); err != nil {
		t.Fatalf("Save sBExpired failed: %v", err)
	}

	if err := storeA.FlushRegisteredSessions(false); err != nil {
		t.Fatalf("storeA FlushRegisteredSessions failed: %v", err)
	}

	if _, err := os.Stat(sessionFilePathInDir(dirA, sAScriptExpired.ID)); !os.IsNotExist(err) {
		t.Fatalf("expected script-expired session in storeA to be deleted, got err=%v", err)
	}
	if _, err := os.Stat(sessionFilePathInDir(dirA, sADefaultExpired.ID)); !os.IsNotExist(err) {
		t.Fatalf("expected default-expired session in storeA to be deleted, got err=%v", err)
	}
	if _, err := os.Stat(sessionFilePathInDir(dirA, sAActive.ID)); err != nil {
		t.Fatalf("expected active session in storeA to remain, got err=%v", err)
	}
	if _, err := os.Stat(sessionFilePathInDir(dirB, sBExpired.ID)); err != nil {
		t.Fatalf("expected storeB session to remain untouched when storeA flushes, got err=%v", err)
	}
}

// TestSessionStoreGetOrCreateExpiresInMemorySession verifies expired in-memory sessions are deleted and replaced on access.
func TestSessionStoreGetOrCreateExpiresInMemorySession(t *testing.T) {
	dir := filepath.Join(t.TempDir(), "sessions")
	store := NewSessionStore(dir)

	oldSession, err := store.CreateSession()
	if err != nil {
		t.Fatalf("CreateSession failed: %v", err)
	}
	oldID := oldSession.ID
	oldSession.SetTimeout(1)
	oldSession.mu.Lock()
	oldSession.LastAccessed = time.Now().Add(-2 * time.Minute)
	oldSession.mu.Unlock()
	if err := oldSession.Save(); err != nil {
		t.Fatalf("Save failed: %v", err)
	}

	nextSession, isNew, err := store.GetOrCreateSession(oldID)
	if err != nil {
		t.Fatalf("GetOrCreateSession failed: %v", err)
	}
	if !isNew {
		t.Fatalf("expected expired in-memory session to trigger new session creation")
	}
	if nextSession.ID == oldID {
		t.Fatalf("expected a new session ID after expiration")
	}
	if _, err := os.Stat(sessionFilePathInDir(dir, oldID)); !os.IsNotExist(err) {
		t.Fatalf("expected expired session file %s to be deleted, got err=%v", oldID, err)
	}
}

// TestSessionStoreCleanStorageDir verifies startup cleanup deletes files, subdirectories, and registry entries.
func TestSessionStoreCleanStorageDir(t *testing.T) {
	dir := filepath.Join(t.TempDir(), "sessions")
	store := NewSessionStore(dir)

	session, err := store.CreateSession()
	if err != nil {
		t.Fatalf("CreateSession failed: %v", err)
	}
	if err := session.Save(); err != nil {
		t.Fatalf("Save failed: %v", err)
	}

	nestedDir := filepath.Join(dir, "nested")
	if err := os.MkdirAll(nestedDir, 0o755); err != nil {
		t.Fatalf("MkdirAll failed: %v", err)
	}
	if err := os.WriteFile(filepath.Join(nestedDir, "stale.g3ses"), []byte("stale"), 0o600); err != nil {
		t.Fatalf("WriteFile nested failed: %v", err)
	}

	if err := store.CleanStorageDir(); err != nil {
		t.Fatalf("CleanStorageDir failed: %v", err)
	}

	if existing := store.getRegistered(session.ID); existing != nil {
		t.Fatalf("expected registry to be cleared after CleanStorageDir")
	}
	entries, err := os.ReadDir(dir)
	if err != nil {
		t.Fatalf("ReadDir failed: %v", err)
	}
	if len(entries) != 0 {
		t.Fatalf("expected empty sessions directory after CleanStorageDir, got %d entries", len(entries))
	}
}

// TestSessionStoreAutoFlushLifecycle verifies StartAutoFlush periodically sweeps expired registered and orphaned disk sessions.
func TestSessionStoreAutoFlushLifecycle(t *testing.T) {
	dir := filepath.Join(t.TempDir(), "sessions")
	store := NewSessionStore(dir)

	registeredExpired, err := store.CreateSession()
	if err != nil {
		t.Fatalf("CreateSession registeredExpired failed: %v", err)
	}
	registeredExpired.SetTimeout(1)
	registeredExpired.mu.Lock()
	registeredExpired.LastAccessed = time.Now().Add(-2 * time.Minute)
	registeredExpired.mu.Unlock()
	if err := registeredExpired.Save(); err != nil {
		t.Fatalf("Save registeredExpired failed: %v", err)
	}

	orphanExpired, err := store.CreateSession()
	if err != nil {
		t.Fatalf("CreateSession orphanExpired failed: %v", err)
	}
	orphanExpired.SetTimeout(1)
	orphanExpired.mu.Lock()
	orphanExpired.LastAccessed = time.Now().Add(-2 * time.Minute)
	orphanExpired.mu.Unlock()
	if err := orphanExpired.Save(); err != nil {
		t.Fatalf("Save orphanExpired failed: %v", err)
	}
	store.unregister(orphanExpired.ID)

	active, err := store.CreateSession()
	if err != nil {
		t.Fatalf("CreateSession active failed: %v", err)
	}
	active.SetTimeout(30)
	if err := active.Save(); err != nil {
		t.Fatalf("Save active failed: %v", err)
	}

	store.StartAutoFlush(20 * time.Millisecond)
	t.Cleanup(func() {
		store.StopAutoFlush()
		store.StopAutoFlush()
	})

	deadline := time.Now().Add(2 * time.Second)
	for time.Now().Before(deadline) {
		_, err1 := os.Stat(sessionFilePathInDir(dir, registeredExpired.ID))
		_, err2 := os.Stat(sessionFilePathInDir(dir, orphanExpired.ID))
		if os.IsNotExist(err1) && os.IsNotExist(err2) {
			break
		}
		time.Sleep(15 * time.Millisecond)
	}

	if _, err := os.Stat(sessionFilePathInDir(dir, registeredExpired.ID)); !os.IsNotExist(err) {
		t.Fatalf("expected registered expired session to be removed by auto-flush, got err=%v", err)
	}
	if _, err := os.Stat(sessionFilePathInDir(dir, orphanExpired.ID)); !os.IsNotExist(err) {
		t.Fatalf("expected orphaned expired session to be removed by auto-flush, got err=%v", err)
	}
	if _, err := os.Stat(sessionFilePathInDir(dir, active.ID)); err != nil {
		t.Fatalf("expected active session to remain during auto-flush, got err=%v", err)
	}

	store.StopAutoFlush()
	store.StopAutoFlush()
}

// TestSessionDeletedOrAbandonedDoesNotResurrectOnSave verifies Save does not recreate deleted or abandoned sessions.
func TestSessionDeletedOrAbandonedDoesNotResurrectOnSave(t *testing.T) {
	dir := filepath.Join(t.TempDir(), "sessions")
	store := NewSessionStore(dir)

	deletedSession, err := store.CreateSession()
	if err != nil {
		t.Fatalf("CreateSession deletedSession failed: %v", err)
	}
	if err := deletedSession.Save(); err != nil {
		t.Fatalf("Save deletedSession failed: %v", err)
	}
	if err := deletedSession.Delete(); err != nil {
		t.Fatalf("Delete failed: %v", err)
	}
	deletedSession.Set("Key", NewApplicationString("value"))
	if err := deletedSession.Save(); err != nil {
		t.Fatalf("Save after Delete returned error: %v", err)
	}
	if _, err := os.Stat(sessionFilePathInDir(dir, deletedSession.ID)); !os.IsNotExist(err) {
		t.Fatalf("expected deleted session not to be recreated on Save, got err=%v", err)
	}

	abandonedSession, err := store.CreateSession()
	if err != nil {
		t.Fatalf("CreateSession abandonedSession failed: %v", err)
	}
	abandonedSession.Abandon()
	if err := abandonedSession.Save(); err != nil {
		t.Fatalf("Save after Abandon returned error: %v", err)
	}
	if _, err := os.Stat(sessionFilePathInDir(dir, abandonedSession.ID)); !os.IsNotExist(err) {
		t.Fatalf("expected abandoned session not to be written on Save, got err=%v", err)
	}
}

// TestSessionStoreDrainsPendingAsyncWritesOnDirSwitchAndStop verifies queued async saves finish before directory teardown.
func TestSessionStoreDrainsPendingAsyncWritesOnDirSwitchAndStop(t *testing.T) {
	t.Cleanup(func() { SetSessionStorageDir("") })

	for i := range 25 {
		dirDefault, err := os.MkdirTemp("", "axonasp-drain-default-*")
		if err != nil {
			t.Fatalf("MkdirTemp default (%d) failed: %v", i, err)
		}
		SetSessionStorageDir(dirDefault)
		session, err := CreateSession()
		if err != nil {
			_ = os.RemoveAll(dirDefault)
			t.Fatalf("CreateSession (%d) failed: %v", i, err)
		}
		session.Set("Iter", NewApplicationInteger(int64(i)))
		if !session.QueueSaveIfDirty() {
			_ = os.RemoveAll(dirDefault)
			t.Fatalf("expected QueueSaveIfDirty to enqueue default session (%d)", i)
		}
		SetSessionStorageDir("")
		if err := os.RemoveAll(dirDefault); err != nil {
			t.Fatalf("os.RemoveAll after SetSessionStorageDir (%d) failed: %v", i, err)
		}

		dirStore, err := os.MkdirTemp("", "axonasp-drain-store-*")
		if err != nil {
			t.Fatalf("MkdirTemp store (%d) failed: %v", i, err)
		}
		store := NewSessionStore(dirStore)
		store.StartAutoFlush(time.Minute)
		storeSession, err := store.CreateSession()
		if err != nil {
			store.StopAutoFlush()
			_ = os.RemoveAll(dirStore)
			t.Fatalf("store.CreateSession (%d) failed: %v", i, err)
		}
		storeSession.Set("Iter", NewApplicationInteger(int64(i)))
		if !storeSession.QueueSaveIfDirty() {
			store.StopAutoFlush()
			_ = os.RemoveAll(dirStore)
			t.Fatalf("expected QueueSaveIfDirty to enqueue store session (%d)", i)
		}
		store.StopAutoFlush()
		if err := os.RemoveAll(dirStore); err != nil {
			t.Fatalf("os.RemoveAll after StopAutoFlush (%d) failed: %v", i, err)
		}
	}
}
