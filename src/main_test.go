package main

import (
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestPayloadHasTheApp(t *testing.T) {
	files, err := payload()
	if err != nil {
		t.Fatal(err)
	}
	want := map[string]bool{
		"Start-SmtpMigrationGui.ps1":          false,
		"Start-SmtpMigration.ps1":             false,
		"SmtpMigration/SmtpMigration.psd1":    false,
		"SmtpMigration/SmtpMigration.psm1":    false,
		"SelfTest/Invoke-SelfTest.ps1":        false,
		"Samples/AccountsToChange.sample.csv": false,
		"AppUpdates.ps1":                      false,
	}
	for _, f := range files {
		if _, ok := want[f.Path]; ok {
			want[f.Path] = true
		}
		if strings.HasSuffix(f.Path, ".exe") || strings.HasSuffix(f.Path, ".dll") {
			t.Errorf("unexpected binary embedded: %s", f.Path)
		}
	}
	for p, found := range want {
		if !found {
			t.Errorf("missing embedded file %s", p)
		}
	}
}

func TestUnpackVerifiesAndRepairs(t *testing.T) {
	root := t.TempDir()
	dir, err := unpack(root)
	if err != nil {
		t.Fatal(err)
	}
	files, _ := payload()
	if !verifyTree(dir, files) {
		t.Fatal("fresh unpack does not verify")
	}
	// Tamper with one file: the next start must notice and replace it.
	gui := filepath.Join(dir, "Start-SmtpMigrationGui.ps1")
	if err := os.WriteFile(gui, []byte("Write-Host tampered"), 0o644); err != nil {
		t.Fatal(err)
	}
	if verifyTree(dir, files) {
		t.Fatal("tampered tree still verifies (negative control)")
	}
	dir2, err := unpack(root)
	if err != nil {
		t.Fatal(err)
	}
	if dir2 != dir || !verifyTree(dir2, files) {
		t.Fatal("unpack did not repair the tampered copy")
	}
}

func TestUnpackRemovesOtherVersionsOnly(t *testing.T) {
	root := t.TempDir()
	stale := filepath.Join(root, "app", "0.9.0-abcdef123456")
	os.MkdirAll(stale, 0o755)
	os.WriteFile(filepath.Join(stale, "x.ps1"), []byte("x"), 0o644)
	keep := filepath.Join(root, "settings.json")
	os.WriteFile(keep, []byte("{}"), 0o644)
	if _, err := unpack(root); err != nil {
		t.Fatal(err)
	}
	if _, err := os.Stat(stale); !os.IsNotExist(err) {
		t.Fatal("old unpacked version was not removed")
	}
	if _, err := os.Stat(keep); err != nil {
		t.Fatal("settings outside app/ must never be touched")
	}
}

func TestWriteTreeRefusesTraversal(t *testing.T) {
	for _, bad := range []string{"../evil.ps1", "a/../../evil.ps1", "/abs.ps1", "C:/x.ps1"} {
		if err := writeTree(t.TempDir(), []payloadFile{{Path: bad, Data: []byte("x")}}); err == nil {
			t.Errorf("path %q was accepted", bad)
		}
	}
}

func TestParseArgs(t *testing.T) {
	o, err := parseArgs(nil)
	if err != nil || o.Mode != "gui" {
		t.Fatal("no arguments should open the window")
	}
	o, _ = parseArgs([]string{"--cli", "-OldDomain", "a.example.com"})
	if o.Mode != "cli" || len(o.CliArgs) != 2 {
		t.Fatalf("cli args not passed through: %+v", o)
	}
	sum := strings.Repeat("ab", 32)
	o, err = parseArgs([]string{"--install-update", "--staged", "s.exe", "--sha256", sum, "--version", "1.2.0", "--target", "t.exe", "--wait-pid", "42", "--wait-pid", "43"})
	if err != nil || o.Mode != "install-update" || len(o.WaitPIDs) != 2 || o.NewVer != "1.2.0" {
		t.Fatalf("install args: %+v %v", o, err)
	}
	o, err = parseArgs([]string{"--smoke-test", "r.txt", "--screenshots", "shots"})
	if err != nil || o.Mode != "smoke" || o.Shots != "shots" {
		t.Fatalf("smoke args: %+v %v", o, err)
	}
	for _, bad := range [][]string{
		{"--smoke-test"},
		{"--smoke-test", "r.txt", "--bogus"},
		{"--install-update", "--staged", "s.exe"},
		{"--install-update", "--staged", "s.exe", "--sha256", "zz", "--version", "1", "--target", "t"},
		{"--install-update", "--staged", "s.exe", "--sha256", sum, "--version", "1", "--target", "t", "--wait-pid", "-1"},
		{"--bogus"},
		{"--demo", "extra"},
		{"--extract-scripts"},
	} {
		if _, err := parseArgs(bad); err == nil {
			t.Errorf("accepted %v", bad)
		}
	}
}

func TestCompareVersions(t *testing.T) {
	cases := []struct {
		a, b string
		want int
	}{
		{"1.0.0", "1.0.0", 0}, {"1.0.0", "1.0.1", -1}, {"1.10.0", "1.9.9", 1}, {"v2.0.0", "1.99.99", 1}, {"1.0.0-test.1", "1.0.0", 0},
	}
	for _, c := range cases {
		if got := compareVersions(c.a, c.b); got != c.want {
			t.Errorf("compare(%s,%s)=%d want %d", c.a, c.b, got, c.want)
		}
	}
}

func TestCheckPEHeader(t *testing.T) {
	dir := t.TempDir()
	good := make([]byte, 2048)
	good[0], good[1] = 'M', 'Z'
	good[0x3c] = 0x80
	copy(good[0x80:], "PE\x00\x00")
	good[0x84], good[0x85] = 0x64, 0x86
	p := filepath.Join(dir, "good.exe")
	os.WriteFile(p, good, 0o644)
	if err := checkPEHeader(p); err != nil {
		t.Fatalf("valid x64 header rejected: %v", err)
	}
	bad := append([]byte(nil), good...)
	bad[0x84], bad[0x85] = 0x4c, 0x01 // x86
	os.WriteFile(p, bad, 0o644)
	if checkPEHeader(p) == nil {
		t.Fatal("x86 executable accepted")
	}
	zip := append([]byte("PK\x03\x04"), good[4:]...)
	os.WriteFile(p, zip, 0o644)
	if checkPEHeader(p) == nil {
		t.Fatal("zip accepted as an executable")
	}
}
