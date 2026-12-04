package caddy

import (
	"encoding/binary"
	"net/http"
	"net/http/httptest"
	"os"
	"path/filepath"
	"strings"
	"testing"
	"time"

	"github.com/caddyserver/caddy/v2"

	"g3pix.com.br/axonasp/v2/axonconfig"
	"g3pix.com.br/axonasp/v2/axonvm"
	"g3pix.com.br/axonasp/v2/axonvm/asp"
)

func TestCustomIndexResolution(t *testing.T) {
	tempDir := t.TempDir()

	// Test 1: Priority order - index.asp, default.asp, home.asp, main.asp
	// Create all 4 files
	files := []string{"index.asp", "default.asp", "home.asp", "main.asp"}
	for _, f := range files {
		_ = os.WriteFile(filepath.Join(tempDir, f), []byte("<% Response.Write \"ok\" %>"), 0644)
	}

	res, ok := resolveDefaultASPPath(tempDir, "/")
	if !ok || res != "/index.asp" {
		t.Fatalf("expected /index.asp, got %s (ok=%v)", res, ok)
	}

	// Remove index.asp -> default.asp should be next
	_ = os.Remove(filepath.Join(tempDir, "index.asp"))
	res, ok = resolveDefaultASPPath(tempDir, "/")
	if !ok || res != "/default.asp" {
		t.Fatalf("expected /default.asp, got %s (ok=%v)", res, ok)
	}

	// Remove default.asp -> home.asp should be next
	_ = os.Remove(filepath.Join(tempDir, "default.asp"))
	res, ok = resolveDefaultASPPath(tempDir, "/")
	if !ok || res != "/home.asp" {
		t.Fatalf("expected /home.asp, got %s (ok=%v)", res, ok)
	}

	// Remove home.asp -> main.asp should be next
	_ = os.Remove(filepath.Join(tempDir, "home.asp"))
	res, ok = resolveDefaultASPPath(tempDir, "/")
	if !ok || res != "/main.asp" {
		t.Fatalf("expected /main.asp, got %s (ok=%v)", res, ok)
	}

	// Remove main.asp -> should return false so Caddy falls back
	_ = os.Remove(filepath.Join(tempDir, "main.asp"))
	res, ok = resolveDefaultASPPath(tempDir, "/")
	if ok || res != "/" {
		t.Fatalf("expected fallback (ok=false), got %s (ok=%v)", res, ok)
	}
}

func TestCloakSensitiveFiles(t *testing.T) {
	a := &AxonASP{
		SiteName: "test_cloak",
	}

	mockHandler := caddyhttpHandlerFunc(func(w http.ResponseWriter, r *http.Request) error {
		w.WriteHeader(http.StatusOK)
		_, _ = w.Write([]byte("passed_to_next"))
		return nil
	})

	testCases := []struct {
		urlPath      string
		expectedCode int
	}{
		{"/global.asa", http.StatusNotFound},
		{"/GLOBAL.ASA", http.StatusNotFound},
		{"/MyInfo.xml", http.StatusNotFound},
		{"/myinfo.xml", http.StatusNotFound},
		{"/sub/global.asa", http.StatusNotFound},
		{"/sub/MyInfo.xml", http.StatusNotFound},
		{"/allowed.asp", http.StatusOK},
		{"/index.html", http.StatusOK},
	}

	for _, tc := range testCases {
		req := httptest.NewRequest("GET", tc.urlPath, nil)
		rec := httptest.NewRecorder()

		// Create dummy file for non-cloaked tests if needed
		_ = a.ServeHTTP(rec, req, mockHandler)

		if rec.Code != tc.expectedCode {
			t.Errorf("Path %s: expected status %d, got %d", tc.urlPath, tc.expectedCode, rec.Code)
		}
	}
}

func TestTempDirAlignmentAndSubfolders(t *testing.T) {
	a := &AxonASP{
		SiteName: "site_alpha",
	}

	req := httptest.NewRequest("GET", "http://site_alpha.local/", nil)
	siteTemp := a.resolveSiteTempDir(req)

	caddyTemp := caddyNativeTempDir()
	expectedPrefix := filepath.Join(caddyTemp, "axonasp", "site_alpha")
	if siteTemp != expectedPrefix {
		t.Fatalf("expected site temp dir %s, got %s", expectedPrefix, siteTemp)
	}

	a.setupSiteTempDir(siteTemp)

	cacheDir := filepath.Join(siteTemp, "cache")
	sessionsDir := filepath.Join(siteTemp, "sessions")

	if info, err := os.Stat(cacheDir); err != nil || !info.IsDir() {
		t.Errorf("expected cache subfolder at %s", cacheDir)
	}
	if info, err := os.Stat(sessionsDir); err != nil || !info.IsDir() {
		t.Errorf("expected sessions subfolder at %s", sessionsDir)
	}

	// Verify Viper override
	viperTemp := axonconfig.NewViper().GetString("global.temp_dir")
	if viperTemp != siteTemp {
		t.Errorf("expected Viper global.temp_dir to be %s, got %s", siteTemp, viperTemp)
	}
}

type caddyhttpHandlerFunc func(w http.ResponseWriter, r *http.Request) error

func (f caddyhttpHandlerFunc) ServeHTTP(w http.ResponseWriter, r *http.Request) error {
	return f(w, r)
}

func TestAxonLiveEndpointHandling(t *testing.T) {
	tempDir := t.TempDir()

	a := &AxonASP{
		SiteName:      "test_axonlive",
		GlobalAsaPath: filepath.Join(tempDir, "global.asa"),
	}
	t.Cleanup(func() { _ = a.Cleanup() })
	_ = os.WriteFile(filepath.Join(tempDir, "global.asa"), []byte(""), 0644)

	mockHandler := caddyhttpHandlerFunc(func(w http.ResponseWriter, r *http.Request) error {
		w.WriteHeader(http.StatusNotFound)
		return nil
	})

	// 1. GET /g3al/ -> 405 Method Not Allowed
	req := httptest.NewRequest("GET", "/g3al/", nil)
	rec := httptest.NewRecorder()
	_ = a.ServeHTTP(rec, req, mockHandler)
	if rec.Code != http.StatusMethodNotAllowed {
		t.Errorf("GET /g3al/: expected %d, got %d", http.StatusMethodNotAllowed, rec.Code)
	}

	// 2. POST /g3al/ without X-G3AxonLive header -> 400 Bad Request
	req = httptest.NewRequest("POST", "/g3al/", strings.NewReader(`{"sessionId":"s1","componentId":"c1","eventName":"click"}`))
	rec = httptest.NewRecorder()
	_ = a.ServeHTTP(rec, req, mockHandler)
	if rec.Code != http.StatusBadRequest {
		t.Errorf("POST /g3al/ missing header: expected %d, got %d", http.StatusBadRequest, rec.Code)
	}

	// 3. POST /g3al/ with header but unregistered session -> 404 Not Found
	req = httptest.NewRequest("POST", "/g3al/", strings.NewReader(`{"sessionId":"unregistered","componentId":"c1","eventName":"click"}`))
	req.Header.Set("X-G3AxonLive", "true")
	req.AddCookie(&http.Cookie{Name: "ASPSESSIONID", Value: "unregistered"})
	rec = httptest.NewRecorder()
	_ = a.ServeHTTP(rec, req, mockHandler)
	if rec.Code != http.StatusNotFound {
		t.Errorf("POST /g3al/ unregistered session: expected %d, got %d", http.StatusNotFound, rec.Code)
	}

	// 4. Register page and test valid AxonLive dispatch
	sessionID := "test-session-123"
	scriptURL := "/live.asp"
	aspContent := `<%
Dim AxonLive
Set AxonLive = Server.CreateObject("G3AXONLIVE")
If AxonLive.InitPage() Then
    Response.Write "{""success"":true}"
End If
%>`
	_ = os.WriteFile(filepath.Join(tempDir, "live.asp"), []byte(aspContent), 0644)

	// First execute live.asp once via GET to initialize scriptCache / VM if needed, or register directly
	axonvm.G3ALRegisterPage(sessionID, scriptURL)

	reqBody := `{"sessionId":"test-session-123","componentId":"btn1","eventName":"click"}`
	req = httptest.NewRequest("POST", "/g3al", strings.NewReader(reqBody))
	req.Header.Set("X-G3AxonLive", "true")
	req.Header.Set("Content-Type", "application/json")
	req.AddCookie(&http.Cookie{Name: "ASPSESSIONID", Value: sessionID})

	// Provision scriptCache if needed
	a.scriptCache = axonvm.NewScriptCache(axonvm.BytecodeCacheMemoryOnly, "", 64)
	a.application = asp.NewApplication()

	rec = httptest.NewRecorder()
	_ = a.ServeHTTP(rec, req, mockHandler)

	if rec.Code != http.StatusOK {
		t.Errorf("POST /g3al valid session: expected %d, got %d. Body: %s", http.StatusOK, rec.Code, rec.Body.String())
	}
}

// TestResolveRuntimeVersionPrefersInjectedValue verifies a linker injected version
// always wins over the build info derived fallback.
func TestResolveRuntimeVersionPrefersInjectedValue(t *testing.T) {
	previous := Version
	t.Cleanup(func() { Version = previous })

	Version = "2.3.22.c0935f3"
	if got := resolveRuntimeVersion(); got != "2.3.22.c0935f3" {
		t.Fatalf("expected injected version, got %q", got)
	}
}

// TestResolveRuntimeVersionFallsBackToBuildInfo verifies a bare xcaddy build still
// reports an AxonASP version instead of the unset default.
func TestResolveRuntimeVersionFallsBackToBuildInfo(t *testing.T) {
	previous := Version
	t.Cleanup(func() { Version = previous })

	Version = ""
	got := resolveRuntimeVersion()
	if !strings.HasPrefix(got, axonaspVersionLine+".") {
		t.Fatalf("expected version to start with %q, got %q", axonaspVersionLine+".", got)
	}
	if strings.TrimSpace(got) == "" {
		t.Fatalf("expected a resolved version, got %q", got)
	}
}

// TestNormalizeBuildVersion covers release tags and the pseudo-versions xcaddy
// records for local modules.
func TestNormalizeBuildVersion(t *testing.T) {
	cases := []struct {
		input string
		want  string
	}{
		{input: "v2.3.22", want: "2.3.22"},
		{input: "2.3.22", want: "2.3.22"},
		{input: "v0.0.0-20260907212856-9ded92f3cc7a", want: "2.3.0.9ded92f"},
		{input: "v0.0.0", want: ""},
		{input: "", want: ""},
	}

	for _, tc := range cases {
		if got := normalizeBuildVersion(tc.input); got != tc.want {
			t.Errorf("normalizeBuildVersion(%q) = %q, want %q", tc.input, got, tc.want)
		}
	}
}

// TestAcquireVMReusesPooledInstances guards the pooling contract of the handler:
// a released VM must be handed back for the next request instead of allocating a
// brand new interpreter instance.
func TestAcquireVMReusesPooledInstances(t *testing.T) {
	tempDir := t.TempDir()
	page := filepath.Join(tempDir, "pool.asp")
	if err := os.WriteFile(page, []byte("<% Response.Write \"pool\" %>"), 0644); err != nil {
		t.Fatalf("write page: %v", err)
	}

	site := &AxonASP{scriptCache: axonvm.NewScriptCache(axonvm.BytecodeCacheMemoryOnly, "", 4)}
	program, err := site.scriptCache.LoadOrCompileWithOptions(page, axonvm.ScriptCompileOptions{})
	if err != nil {
		t.Fatalf("compile: %v", err)
	}

	first := site.AcquireVM(program)
	first.Release()

	second := site.AcquireVM(program)
	defer second.Release()

	if first != second {
		t.Fatalf("expected the released VM instance to be reused by the next request")
	}
}

// TestCleanupReleasesRuntimeResources ensures module unload drops pooled VMs and
// leaves the handler able to serve again if Caddy re-provisions it.
func TestCleanupReleasesRuntimeResources(t *testing.T) {
	tempDir := t.TempDir()
	page := filepath.Join(tempDir, "cleanup.asp")
	if err := os.WriteFile(page, []byte("<% Response.Write \"cleanup\" %>"), 0644); err != nil {
		t.Fatalf("write page: %v", err)
	}

	site := &AxonASP{scriptCache: axonvm.NewScriptCache(axonvm.BytecodeCacheMemoryOnly, "", 4)}
	program, err := site.scriptCache.LoadOrCompileWithOptions(page, axonvm.ScriptCompileOptions{})
	if err != nil {
		t.Fatalf("compile: %v", err)
	}

	idle := site.AcquireVM(program)
	idle.Release()

	if err := site.Cleanup(); err != nil {
		t.Fatalf("cleanup: %v", err)
	}

	reused := site.AcquireVM(program)
	defer reused.Release()
	if reused == idle {
		t.Fatalf("expected Cleanup to purge the retained VM instance")
	}

	// Cleanup must stay idempotent: Caddy can unload the same module twice.
	if err := site.Cleanup(); err != nil {
		t.Fatalf("second cleanup: %v", err)
	}
}

func writeTestAxonASPConfig(t *testing.T, dir string, cleanOnStartup bool, flushIntervalSeconds int) string {
	t.Helper()
	configPath := filepath.Join(dir, "axonasp.toml")
	content := "[global]\n"
	if cleanOnStartup {
		content += "clean_sessions_on_startup = true\n"
	} else {
		content += "clean_sessions_on_startup = false\n"
	}
	content += "session_flush_interval_seconds = " + strconvItoa(flushIntervalSeconds) + "\n\n[g3axonlive]\ng3axonlive_active = false\n"
	if err := os.WriteFile(configPath, []byte(content), 0o600); err != nil {
		t.Fatalf("write test config: %v", err)
	}
	return configPath
}

func strconvItoa(v int) string {
	if v == 0 {
		return "0"
	}
	neg := v < 0
	if neg {
		v = -v
	}
	var buf [20]byte
	i := len(buf)
	for v > 0 {
		i--
		buf[i] = byte('0' + v%10)
		v /= 10
	}
	if neg {
		i--
		buf[i] = '-'
	}
	return string(buf[i:])
}

func writeTestSessionFile(t *testing.T, path string, sessionID string, lastAccessed time.Time, timeoutMinutes int16) {
	t.Helper()
	if err := os.MkdirAll(filepath.Dir(path), 0o755); err != nil {
		t.Fatalf("mkdir session dir: %v", err)
	}
	var header [55]byte
	copy(header[0:6], "G3SES\x00")
	header[6] = 1
	copy(header[7:31], sessionID)
	binary.LittleEndian.PutUint64(header[31:39], uint64(lastAccessed.Unix()))
	binary.LittleEndian.PutUint64(header[39:47], uint64(lastAccessed.Unix()))
	binary.LittleEndian.PutUint16(header[47:49], uint16(timeoutMinutes))
	binary.LittleEndian.PutUint16(header[49:51], 1033)
	binary.LittleEndian.PutUint32(header[51:55], 65001)

	// Minimal empty Data and StaticObjects blocks: 0x1E + uint32(4) + uint32(0) each.
	var payload [55 + 18]byte
	copy(payload[:55], header[:])
	payload[55] = 0x1E
	binary.LittleEndian.PutUint32(payload[56:60], 4)
	payload[64] = 0x1E
	binary.LittleEndian.PutUint32(payload[65:69], 4)

	if err := os.WriteFile(path, payload[:], 0o600); err != nil {
		t.Fatalf("write test session file: %v", err)
	}
}

func waitForFileExists(t *testing.T, path string, timeout time.Duration) {
	t.Helper()
	deadline := time.Now().Add(timeout)
	for time.Now().Before(deadline) {
		if _, err := os.Stat(path); err == nil {
			return
		}
		time.Sleep(15 * time.Millisecond)
	}
	t.Fatalf("timed out waiting for file %s to exist", path)
}

func waitForFileRemoved(t *testing.T, path string, timeout time.Duration) {
	t.Helper()
	deadline := time.Now().Add(timeout)
	for time.Now().Before(deadline) {
		if _, err := os.Stat(path); os.IsNotExist(err) {
			return
		}
		time.Sleep(20 * time.Millisecond)
	}
	t.Fatalf("timed out waiting for file %s to be removed", path)
}

func sessionCookieValue(rec *httptest.ResponseRecorder) string {
	for _, c := range rec.Result().Cookies() {
		if c.Name == "ASPSESSIONID" {
			return c.Value
		}
	}
	return ""
}

// TestProvisionCleansSessionsOnStartupWhenConfigured verifies clean_sessions_on_startup removes stale site sessions.
func TestProvisionCleansSessionsOnStartupWhenConfigured(t *testing.T) {
	t.Setenv("CADDY_DATA_DIR", t.TempDir())
	t.Cleanup(func() { axonconfig.SetCustomConfigPath("") })

	siteRoot := t.TempDir()
	globalASA := filepath.Join(siteRoot, "global.asa")
	if err := os.WriteFile(globalASA, []byte(""), 0o644); err != nil {
		t.Fatalf("write global.asa: %v", err)
	}
	configPath := writeTestAxonASPConfig(t, t.TempDir(), true, 60)

	sessionsDir := filepath.Join(caddyNativeTempDir(), "axonasp", "site_startup_clean", "sessions")
	staleFile := filepath.Join(sessionsDir, "STALESESSION123456789012.g3ses")
	writeTestSessionFile(t, staleFile, "STALESESSION123456789012", time.Now(), 20)

	site := &AxonASP{
		SiteName:      "site_startup_clean",
		ConfigFile:    configPath,
		GlobalAsaPath: globalASA,
	}
	if err := site.Provision(caddy.Context{}); err != nil {
		t.Fatalf("Provision failed: %v", err)
	}
	t.Cleanup(func() { _ = site.Cleanup() })

	if _, err := os.Stat(staleFile); !os.IsNotExist(err) {
		t.Fatalf("expected stale session file to be deleted on startup, got err=%v", err)
	}
}

// TestProvisionPreservesActiveAndCleansExpiredWhenStartupCleanDisabled verifies startup preserves active sessions and sweeps expired ones.
func TestProvisionPreservesActiveAndCleansExpiredWhenStartupCleanDisabled(t *testing.T) {
	t.Setenv("CADDY_DATA_DIR", t.TempDir())
	t.Cleanup(func() { axonconfig.SetCustomConfigPath("") })

	siteRoot := t.TempDir()
	globalASA := filepath.Join(siteRoot, "global.asa")
	if err := os.WriteFile(globalASA, []byte(""), 0o644); err != nil {
		t.Fatalf("write global.asa: %v", err)
	}
	configPath := writeTestAxonASPConfig(t, t.TempDir(), false, 60)

	sessionsDir := filepath.Join(caddyNativeTempDir(), "axonasp", "site_preserve_active", "sessions")
	expiredFile := filepath.Join(sessionsDir, "EXPIREDSESS1234567890123.g3ses")
	activeFile := filepath.Join(sessionsDir, "ACTIVESESS12345678901234.g3ses")
	writeTestSessionFile(t, expiredFile, "EXPIREDSESS1234567890123", time.Now().Add(-2*time.Minute), 1)
	writeTestSessionFile(t, activeFile, "ACTIVESESS12345678901234", time.Now(), 30)

	site := &AxonASP{
		SiteName:      "site_preserve_active",
		ConfigFile:    configPath,
		GlobalAsaPath: globalASA,
	}
	if err := site.Provision(caddy.Context{}); err != nil {
		t.Fatalf("Provision failed: %v", err)
	}
	t.Cleanup(func() { _ = site.Cleanup() })

	if _, err := os.Stat(expiredFile); !os.IsNotExist(err) {
		t.Fatalf("expected expired session file to be cleaned on startup, got err=%v", err)
	}
	if _, err := os.Stat(activeFile); err != nil {
		t.Fatalf("expected active session file to remain when clean_sessions_on_startup=false, got err=%v", err)
	}
}

// TestMultiSiteSessionIsolationAndScriptTimeoutCleanup verifies per-site session directories, script-set Session.Timeout persistence, and periodic cleanup isolation.
func TestMultiSiteSessionIsolationAndScriptTimeoutCleanup(t *testing.T) {
	t.Setenv("CADDY_DATA_DIR", t.TempDir())
	t.Cleanup(func() { axonconfig.SetCustomConfigPath("") })

	configPath := writeTestAxonASPConfig(t, t.TempDir(), true, 1)

	rootA := t.TempDir()
	rootB := t.TempDir()
	_ = os.WriteFile(filepath.Join(rootA, "global.asa"), []byte(""), 0o644)
	_ = os.WriteFile(filepath.Join(rootB, "global.asa"), []byte(""), 0o644)
	_ = os.WriteFile(filepath.Join(rootA, "set.asp"), []byte("<% Session.Timeout = 1 : Session(\"site\") = \"A\" : Response.Write \"A\" %>"), 0o644)
	_ = os.WriteFile(filepath.Join(rootB, "set.asp"), []byte("<% Session.Timeout = 30 : Session(\"site\") = \"B\" : Response.Write \"B\" %>"), 0o644)

	siteA := &AxonASP{
		SiteName:      "site_a",
		ConfigFile:    configPath,
		GlobalAsaPath: filepath.Join(rootA, "global.asa"),
	}
	if err := siteA.Provision(caddy.Context{}); err != nil {
		t.Fatalf("siteA Provision failed: %v", err)
	}
	t.Cleanup(func() { _ = siteA.Cleanup() })

	siteB := &AxonASP{
		SiteName:      "site_b",
		ConfigFile:    configPath,
		GlobalAsaPath: filepath.Join(rootB, "global.asa"),
	}
	if err := siteB.Provision(caddy.Context{}); err != nil {
		t.Fatalf("siteB Provision failed: %v", err)
	}
	t.Cleanup(func() { _ = siteB.Cleanup() })

	next := caddyhttpHandlerFunc(func(w http.ResponseWriter, r *http.Request) error {
		w.WriteHeader(http.StatusNotFound)
		return nil
	})

	reqA := httptest.NewRequest("GET", "http://sitea.local/set.asp", nil)
	recA := httptest.NewRecorder()
	if err := siteA.ServeHTTP(recA, reqA, next); err != nil {
		t.Fatalf("siteA ServeHTTP failed: %v", err)
	}
	if recA.Code != http.StatusOK || recA.Body.String() != "A" {
		t.Fatalf("unexpected siteA response: code=%d body=%q", recA.Code, recA.Body.String())
	}
	idA := sessionCookieValue(recA)
	if idA == "" {
		t.Fatalf("expected ASPSESSIONID cookie from siteA")
	}

	reqB := httptest.NewRequest("GET", "http://siteb.local/set.asp", nil)
	recB := httptest.NewRecorder()
	if err := siteB.ServeHTTP(recB, reqB, next); err != nil {
		t.Fatalf("siteB ServeHTTP failed: %v", err)
	}
	if recB.Code != http.StatusOK || recB.Body.String() != "B" {
		t.Fatalf("unexpected siteB response: code=%d body=%q", recB.Code, recB.Body.String())
	}
	idB := sessionCookieValue(recB)
	if idB == "" {
		t.Fatalf("expected ASPSESSIONID cookie from siteB")
	}

	sessionsDirA := filepath.Join(caddyNativeTempDir(), "axonasp", "site_a", "sessions")
	sessionsDirB := filepath.Join(caddyNativeTempDir(), "axonasp", "site_b", "sessions")
	fileA := filepath.Join(sessionsDirA, idA+".g3ses")
	fileB := filepath.Join(sessionsDirB, idB+".g3ses")

	waitForFileExists(t, fileA, 2*time.Second)
	waitForFileExists(t, fileB, 2*time.Second)

	// Verify script-defined Session.Timeout = 1 was persisted in site_a's binary session header.
	rawA, err := os.ReadFile(fileA)
	if err != nil || len(rawA) < 49 {
		t.Fatalf("failed reading siteA session file: err=%v len=%d", err, len(rawA))
	}
	if gotTimeout := int16(binary.LittleEndian.Uint16(rawA[47:49])); gotTimeout != 1 {
		t.Fatalf("expected persisted Session.Timeout=1 in siteA, got %d", gotTimeout)
	}

	// Drop an expired script-timeout session into site_a and verify the live 1s sweeper cleans it without touching site_b.
	expiredInA := filepath.Join(sessionsDirA, "EXPIREDSCRIPT12345678901.g3ses")
	writeTestSessionFile(t, expiredInA, "EXPIREDSCRIPT12345678901", time.Now().Add(-2*time.Minute), 1)
	waitForFileRemoved(t, expiredInA, 4*time.Second)

	if _, err := os.Stat(fileB); err != nil {
		t.Fatalf("expected site_b active session to remain after site_a sweep, got err=%v", err)
	}

	// Unload siteA and verify siteB remains fully operational.
	if err := siteA.Cleanup(); err != nil {
		t.Fatalf("siteA Cleanup failed: %v", err)
	}

	reqB2 := httptest.NewRequest("GET", "http://siteb.local/set.asp", nil)
	reqB2.AddCookie(&http.Cookie{Name: "ASPSESSIONID", Value: idB})
	recB2 := httptest.NewRecorder()
	if err := siteB.ServeHTTP(recB2, reqB2, next); err != nil {
		t.Fatalf("siteB second ServeHTTP after siteA Cleanup failed: %v", err)
	}
	if recB2.Code != http.StatusOK || recB2.Body.String() != "B" {
		t.Fatalf("unexpected siteB second response: code=%d body=%q", recB2.Code, recB2.Body.String())
	}
}

// TestCaddySessionAbandonDeletesFromSiteDir verifies Session.Abandon deletes the abandoned file from the site's sessions folder.
func TestCaddySessionAbandonDeletesFromSiteDir(t *testing.T) {
	t.Setenv("CADDY_DATA_DIR", t.TempDir())
	t.Cleanup(func() { axonconfig.SetCustomConfigPath("") })

	configPath := writeTestAxonASPConfig(t, t.TempDir(), true, 60)
	root := t.TempDir()
	_ = os.WriteFile(filepath.Join(root, "global.asa"), []byte(""), 0o644)
	_ = os.WriteFile(filepath.Join(root, "login.asp"), []byte("<% Session(\"user\") = \"alice\" : Response.Write \"ok\" %>"), 0o644)
	_ = os.WriteFile(filepath.Join(root, "logout.asp"), []byte("<% Session.Abandon : Response.Write \"bye\" %>"), 0o644)
	_ = os.WriteFile(filepath.Join(root, "check.asp"), []byte("<% Response.Write \"user=\" & Session(\"user\") %>"), 0o644)

	site := &AxonASP{
		SiteName:      "site_abandon",
		ConfigFile:    configPath,
		GlobalAsaPath: filepath.Join(root, "global.asa"),
	}
	if err := site.Provision(caddy.Context{}); err != nil {
		t.Fatalf("Provision failed: %v", err)
	}
	t.Cleanup(func() { _ = site.Cleanup() })

	next := caddyhttpHandlerFunc(func(w http.ResponseWriter, r *http.Request) error {
		w.WriteHeader(http.StatusNotFound)
		return nil
	})

	req1 := httptest.NewRequest("GET", "http://abandon.local/login.asp", nil)
	rec1 := httptest.NewRecorder()
	if err := site.ServeHTTP(rec1, req1, next); err != nil {
		t.Fatalf("login ServeHTTP failed: %v", err)
	}
	oldID := sessionCookieValue(rec1)
	if oldID == "" {
		t.Fatalf("expected ASPSESSIONID cookie on login")
	}

	sessionsDir := filepath.Join(caddyNativeTempDir(), "axonasp", "site_abandon", "sessions")
	oldFile := filepath.Join(sessionsDir, oldID+".g3ses")
	waitForFileExists(t, oldFile, 2*time.Second)

	req2 := httptest.NewRequest("GET", "http://abandon.local/logout.asp", nil)
	req2.AddCookie(&http.Cookie{Name: "ASPSESSIONID", Value: oldID})
	rec2 := httptest.NewRecorder()
	if err := site.ServeHTTP(rec2, req2, next); err != nil {
		t.Fatalf("logout ServeHTTP failed: %v", err)
	}
	if rec2.Code != http.StatusOK || rec2.Body.String() != "bye" {
		t.Fatalf("unexpected logout response: code=%d body=%q", rec2.Code, rec2.Body.String())
	}

	waitForFileRemoved(t, oldFile, 2*time.Second)

	req3 := httptest.NewRequest("GET", "http://abandon.local/check.asp", nil)
	req3.AddCookie(&http.Cookie{Name: "ASPSESSIONID", Value: oldID})
	rec3 := httptest.NewRecorder()
	if err := site.ServeHTTP(rec3, req3, next); err != nil {
		t.Fatalf("check ServeHTTP failed: %v", err)
	}
	if rec3.Code != http.StatusOK || rec3.Body.String() != "user=" {
		t.Fatalf("expected cleared session after abandon, got code=%d body=%q", rec3.Code, rec3.Body.String())
	}
	newID := sessionCookieValue(rec3)
	if newID == "" || newID == oldID {
		t.Fatalf("expected new ASPSESSIONID cookie on follow-up request after abandon, old=%q new=%q", oldID, newID)
	}
	waitForFileExists(t, filepath.Join(sessionsDir, newID+".g3ses"), 2*time.Second)
}
