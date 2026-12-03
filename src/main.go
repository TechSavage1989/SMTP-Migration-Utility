// Command SmtpMigrationUtility is the single-file launcher for the SMTP Migration
// Utility. The PowerShell application (src/app) is embedded in the executable.
// On start it is unpacked into a per-user, per-version folder, checked against
// the hashes recorded at build time, and run with Windows PowerShell 3.0 or later.
//
// The launcher also installs updates that the app has already downloaded and
// verified (--install-update); it never downloads anything by itself.
package main

import (
	"crypto/sha256"
	"embed"
	"encoding/hex"
	"errors"
	"fmt"
	"io"
	"io/fs"
	"os"
	"path"
	"path/filepath"
	"sort"
	"strings"
)

// version is set at build time: -ldflags "-X main.version=1.2.3".
var version = "0.0.0-dev"

const (
	appName     = "SMTP Migration Utility"
	appFolder   = "SmtpMigrationUtility"
	exeName     = "SmtpMigrationUtility.exe"
	productName = "SMTP Migration Utility"
)

//go:embed all:app
var embedded embed.FS

// payloadFile is one embedded application file.
type payloadFile struct {
	Path string // slash-separated, relative to app/
	Data []byte
	Hash string // lowercase hex SHA-256
}

// payload returns every embedded file in a stable order.
func payload() ([]payloadFile, error) {
	var files []payloadFile
	err := fs.WalkDir(embedded, "app", func(p string, d fs.DirEntry, err error) error {
		if err != nil {
			return err
		}
		if d.IsDir() {
			return nil
		}
		data, err := embedded.ReadFile(p)
		if err != nil {
			return err
		}
		sum := sha256.Sum256(data)
		files = append(files, payloadFile{Path: strings.TrimPrefix(p, "app/"), Data: data, Hash: hex.EncodeToString(sum[:])})
		return nil
	})
	if err != nil {
		return nil, err
	}
	sort.Slice(files, func(i, j int) bool { return files[i].Path < files[j].Path })
	if len(files) == 0 {
		return nil, errors.New("the executable contains no application files")
	}
	return files, nil
}

// payloadID identifies the exact embedded content, so a rebuilt executable
// with the same version number never reuses another build's files.
func payloadID(files []payloadFile) string {
	h := sha256.New()
	for _, f := range files {
		io.WriteString(h, f.Path)
		h.Write([]byte{0})
		io.WriteString(h, f.Hash)
		h.Write([]byte{0})
	}
	return hex.EncodeToString(h.Sum(nil))[:12]
}

// safeVersionName keeps only characters that are valid in a folder name.
func safeVersionName(v string) string {
	var b strings.Builder
	for _, r := range v {
		if (r >= '0' && r <= '9') || (r >= 'a' && r <= 'z') || (r >= 'A' && r <= 'Z') || r == '.' || r == '-' {
			b.WriteRune(r)
		}
	}
	if b.Len() == 0 {
		return "unknown"
	}
	return b.String()
}

// verifyTree reports whether dir holds exactly the expected bytes for every file.
func verifyTree(dir string, files []payloadFile) bool {
	for _, f := range files {
		data, err := os.ReadFile(filepath.Join(dir, filepath.FromSlash(f.Path)))
		if err != nil {
			return false
		}
		sum := sha256.Sum256(data)
		if hex.EncodeToString(sum[:]) != f.Hash {
			return false
		}
	}
	return true
}

// writeTree writes every file below dir, refusing any path that would leave it.
func writeTree(dir string, files []payloadFile) error {
	for _, f := range files {
		clean := path.Clean(f.Path)
		if clean != f.Path || strings.HasPrefix(clean, "../") || clean == ".." || path.IsAbs(clean) || strings.Contains(clean, ":") {
			return fmt.Errorf("unsafe embedded path %q", f.Path)
		}
		target := filepath.Join(dir, filepath.FromSlash(clean))
		if err := os.MkdirAll(filepath.Dir(target), 0o755); err != nil {
			return err
		}
		if err := os.WriteFile(target, f.Data, 0o644); err != nil {
			return err
		}
	}
	return nil
}

// unpack makes sure root/app/<version>-<id> holds the embedded application and
// returns that folder. Other unpacked versions are removed (best effort).
func unpack(root string) (string, error) {
	files, err := payload()
	if err != nil {
		return "", err
	}
	base := filepath.Join(root, "app")
	name := safeVersionName(version) + "-" + payloadID(files)
	dir := filepath.Join(base, name)
	if verifyTree(dir, files) {
		cleanOtherVersions(base, name)
		return dir, nil
	}
	if err := os.MkdirAll(base, 0o755); err != nil {
		return "", err
	}
	tmp, err := os.MkdirTemp(base, name+".tmp-")
	if err != nil {
		return "", err
	}
	defer os.RemoveAll(tmp)
	if err := writeTree(tmp, files); err != nil {
		return "", err
	}
	if !verifyTree(tmp, files) {
		return "", errors.New("the unpacked application files do not match the executable")
	}
	// A damaged or partial earlier copy is replaced.
	if _, statErr := os.Stat(dir); statErr == nil {
		if err := os.RemoveAll(dir); err != nil {
			return "", fmt.Errorf("could not replace a damaged copy in %s: %w", dir, err)
		}
	}
	if err := os.Rename(tmp, dir); err != nil {
		// Another copy of the launcher may have finished first.
		if verifyTree(dir, files) {
			return dir, nil
		}
		return "", err
	}
	cleanOtherVersions(base, name)
	return dir, nil
}

// cleanOtherVersions removes app-owned folders of other versions. A folder in
// use by a running copy cannot be removed and is left for next time.
func cleanOtherVersions(base, keep string) {
	entries, err := os.ReadDir(base)
	if err != nil {
		return
	}
	for _, e := range entries {
		if e.Name() == keep || !e.IsDir() {
			continue
		}
		os.RemoveAll(filepath.Join(base, e.Name()))
	}
}

// extractTo writes a plain copy of the application scripts for administrators.
func extractTo(dir string) error {
	files, err := payload()
	if err != nil {
		return err
	}
	if err := os.MkdirAll(dir, 0o755); err != nil {
		return err
	}
	if err := writeTree(dir, files); err != nil {
		return err
	}
	if !verifyTree(dir, files) {
		return errors.New("the extracted files do not match the executable")
	}
	return nil
}

// options is the parsed command line.
type options struct {
	Mode     string // gui, demo, selftest, cli, extract, version, help, install-update, smoke
	CliArgs  []string
	Smoke    string // result file for --smoke-test
	Shots    string // screenshot folder for --smoke-test
	Extract  string
	Staged   string
	Sha256   string
	NewVer   string
	Target   string
	WaitPIDs []int
}

func parseArgs(args []string) (options, error) {
	o := options{Mode: "gui"}
	if len(args) == 0 {
		return o, nil
	}
	switch strings.ToLower(args[0]) {
	case "--demo", "/demo":
		o.Mode = "demo"
	case "--selftest", "--self-test", "/selftest":
		o.Mode = "selftest"
	case "--cli", "/cli":
		o.Mode = "cli"
		o.CliArgs = append([]string(nil), args[1:]...)
		return o, nil
	case "--version", "-v", "/version":
		o.Mode = "version"
	case "--help", "-h", "/?", "/help":
		o.Mode = "help"
	case "--extract-scripts":
		if len(args) < 2 || strings.TrimSpace(args[1]) == "" {
			return o, errors.New("--extract-scripts needs a folder")
		}
		o.Mode = "extract"
		o.Extract = args[1]
		return o, nil
	case "--smoke-test":
		// Testing: open the window with demo data, render, write a result file, close.
		if len(args) < 2 || strings.TrimSpace(args[1]) == "" {
			return o, errors.New("--smoke-test needs a result file")
		}
		o.Mode = "smoke"
		o.Smoke = args[1]
		if len(args) == 4 && strings.EqualFold(args[2], "--screenshots") {
			o.Shots = args[3]
		} else if len(args) != 2 {
			return o, errors.New("usage: --smoke-test <file> [--screenshots <folder>]")
		}
		return o, nil
	case "--install-update":
		o.Mode = "install-update"
		rest := args[1:]
		for i := 0; i < len(rest); i++ {
			key := strings.ToLower(rest[i])
			if i+1 >= len(rest) {
				return o, fmt.Errorf("%s needs a value", rest[i])
			}
			val := rest[i+1]
			i++
			switch key {
			case "--staged":
				o.Staged = val
			case "--sha256":
				o.Sha256 = strings.ToLower(val)
			case "--version":
				o.NewVer = val
			case "--target":
				o.Target = val
			case "--wait-pid":
				var pid int
				if _, err := fmt.Sscanf(val, "%d", &pid); err != nil || pid <= 0 {
					return o, fmt.Errorf("bad process id %q", val)
				}
				o.WaitPIDs = append(o.WaitPIDs, pid)
			default:
				return o, fmt.Errorf("unknown option %s", rest[i-1])
			}
		}
		if o.Staged == "" || o.Target == "" || o.NewVer == "" || len(o.Sha256) != 64 {
			return o, errors.New("--install-update needs --staged, --sha256, --version and --target")
		}
		if _, err := hex.DecodeString(o.Sha256); err != nil {
			return o, errors.New("--sha256 must be 64 hex characters")
		}
		return o, nil
	default:
		return o, fmt.Errorf("unknown option %s (try --help)", args[0])
	}
	if len(args) > 1 {
		return o, fmt.Errorf("unexpected argument %s", args[1])
	}
	return o, nil
}

const helpText = `SMTP Migration Utility

SmtpMigrationUtility.exe                 Open the app.
SmtpMigrationUtility.exe --demo          Open the app with sample accounts (nothing real is changed).
SmtpMigrationUtility.exe --selftest      Run the built-in self-test in a console window.
SmtpMigrationUtility.exe --cli [args]    Run the command-line version (Start-SmtpMigration.ps1) in this console.
                                         From cmd.exe use: start /wait SmtpMigrationUtility.exe --cli ...
SmtpMigrationUtility.exe --extract-scripts <folder>
                                         Save a plain copy of the PowerShell scripts.
SmtpMigrationUtility.exe --version       Show the version.`

// sha256File returns the lowercase hex SHA-256 of a file.
func sha256File(p string) (string, error) {
	f, err := os.Open(p)
	if err != nil {
		return "", err
	}
	defer f.Close()
	h := sha256.New()
	if _, err := io.Copy(h, f); err != nil {
		return "", err
	}
	return hex.EncodeToString(h.Sum(nil)), nil
}

// checkPEHeader rejects anything that is not a 64-bit Windows executable.
func checkPEHeader(p string) error {
	f, err := os.Open(p)
	if err != nil {
		return err
	}
	defer f.Close()
	st, err := f.Stat()
	if err != nil {
		return err
	}
	if st.Size() < 1024 || st.Size() > 200<<20 {
		return fmt.Errorf("unexpected file size %d", st.Size())
	}
	head := make([]byte, 1024)
	if _, err := io.ReadFull(f, head); err != nil {
		return err
	}
	if head[0] != 'M' || head[1] != 'Z' {
		return errors.New("not a Windows executable (no MZ header)")
	}
	off := int(uint32(head[0x3c]) | uint32(head[0x3d])<<8 | uint32(head[0x3e])<<16 | uint32(head[0x3f])<<24)
	if off <= 0 || off+6 > len(head) {
		return errors.New("bad PE header offset")
	}
	if string(head[off:off+4]) != "PE\x00\x00" {
		return errors.New("not a PE executable")
	}
	machine := uint16(head[off+4]) | uint16(head[off+5])<<8
	if machine != 0x8664 {
		return fmt.Errorf("unexpected machine type 0x%x (expected x64)", machine)
	}
	return nil
}

// compareVersions compares X.Y.Z strings; a missing or bad part counts as 0.
func compareVersions(a, b string) int {
	pa, pb := versionParts(a), versionParts(b)
	for i := 0; i < 3; i++ {
		if pa[i] != pb[i] {
			if pa[i] < pb[i] {
				return -1
			}
			return 1
		}
	}
	return 0
}

func versionParts(v string) [3]int {
	var out [3]int
	v = strings.TrimPrefix(strings.TrimSpace(v), "v")
	if i := strings.IndexAny(v, "-+"); i >= 0 {
		v = v[:i]
	}
	for i, part := range strings.SplitN(v, ".", 3) {
		n := 0
		for _, r := range part {
			if r < '0' || r > '9' {
				n = 0
				break
			}
			n = n*10 + int(r-'0')
		}
		out[i] = n
	}
	return out
}

func main() {
	os.Exit(run(os.Args[1:]))
}
