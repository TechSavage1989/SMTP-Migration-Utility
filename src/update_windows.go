//go:build windows

package main

import (
	"errors"
	"fmt"
	"io"
	"os"
	"os/exec"
	"path/filepath"
	"strings"
	"syscall"
	"time"
	"unsafe"
)

var (
	versionDLL                  = syscall.NewLazyDLL("version.dll")
	procGetFileVersionInfoSizeW = versionDLL.NewProc("GetFileVersionInfoSizeW")
	procGetFileVersionInfoW     = versionDLL.NewProc("GetFileVersionInfoW")
	procVerQueryValueW          = versionDLL.NewProc("VerQueryValueW")
)

// fileVersionString reads one string (ProductName, FileVersion, ...) from an
// executable's version resource.
func fileVersionString(file, name string) (string, error) {
	p, _ := syscall.UTF16PtrFromString(file)
	size, _, _ := procGetFileVersionInfoSizeW.Call(uintptr(unsafe.Pointer(p)), 0)
	if size == 0 {
		return "", errors.New("the file has no version information")
	}
	buf := make([]byte, size)
	if r, _, e := procGetFileVersionInfoW.Call(uintptr(unsafe.Pointer(p)), 0, size, uintptr(unsafe.Pointer(&buf[0]))); r == 0 {
		return "", e
	}
	q, _ := syscall.UTF16PtrFromString(`\StringFileInfo\040904b0\` + name)
	var out uintptr
	var n uint32
	if r, _, _ := procVerQueryValueW.Call(uintptr(unsafe.Pointer(&buf[0])), uintptr(unsafe.Pointer(q)), uintptr(unsafe.Pointer(&out)), uintptr(unsafe.Pointer(&n))); r == 0 || n == 0 {
		return "", fmt.Errorf("no %s in the version information", name)
	}
	// The value points into buf; read it from there without converting the pointer back.
	off := int(out - uintptr(unsafe.Pointer(&buf[0])))
	if off < 0 || off+int(n)*2 > len(buf) {
		return "", errors.New("bad version information")
	}
	chars := make([]uint16, n)
	for i := range chars {
		chars[i] = uint16(buf[off+2*i]) | uint16(buf[off+2*i+1])<<8
	}
	return strings.TrimRight(syscall.UTF16ToString(chars), "\x00"), nil
}

// verifyStaged checks the downloaded update before anything is replaced.
func verifyStaged(o options) error {
	sum, err := sha256File(o.Staged)
	if err != nil {
		return err
	}
	if !strings.EqualFold(sum, o.Sha256) {
		return errors.New("the downloaded file does not match the release's SHA-256 digest")
	}
	if err := checkPEHeader(o.Staged); err != nil {
		return err
	}
	name, err := fileVersionString(o.Staged, "ProductName")
	if err != nil {
		return err
	}
	if name != productName {
		return fmt.Errorf("the download is %q, not %s", name, productName)
	}
	fv, err := fileVersionString(o.Staged, "FileVersion")
	if err != nil {
		return err
	}
	if fv != o.NewVer {
		return fmt.Errorf("the download is version %s, not %s", fv, o.NewVer)
	}
	if compareVersions(o.NewVer, version) <= 0 {
		return fmt.Errorf("version %s is not newer than the installed %s", o.NewVer, version)
	}
	return nil
}

func waitForExit(pid int, timeout time.Duration) error {
	p, err := os.FindProcess(pid)
	if err != nil {
		return nil // already gone
	}
	done := make(chan struct{})
	go func() { p.Wait(); close(done) }()
	select {
	case <-done:
		return nil
	case <-time.After(timeout):
		return fmt.Errorf("process %d is still running", pid)
	}
}

func copyFile(src, dst string) error {
	in, err := os.Open(src)
	if err != nil {
		return err
	}
	defer in.Close()
	out, err := os.OpenFile(dst, os.O_CREATE|os.O_TRUNC|os.O_WRONLY, 0o755)
	if err != nil {
		return err
	}
	if _, err := io.Copy(out, in); err != nil {
		out.Close()
		return err
	}
	if err := out.Sync(); err != nil {
		out.Close()
		return err
	}
	return out.Close()
}

// installUpdate replaces the executable with a verified download, keeps one
// previous version for recovery, starts the new version and waits until its
// window reports healthy. If it does not, the previous version is put back.
func installUpdate(o options) int {
	fail := func(msg string) int {
		messageBox("The update was not installed.\n\n"+msg+"\n\nThe current version is unchanged.", mbIconError)
		return 1
	}
	target, err := filepath.Abs(o.Target)
	if err != nil {
		return fail(err.Error())
	}
	// Only the running app's own file is ever replaced.
	if !strings.EqualFold(target, selfPath()) {
		return fail("The update target is not this app's executable.")
	}
	for _, pid := range o.WaitPIDs {
		if err := waitForExit(pid, 2*time.Minute); err != nil {
			return fail("The app did not close: " + err.Error())
		}
	}
	if err := verifyStaged(o); err != nil {
		return fail(err.Error())
	}
	root, err := dataRoot()
	if err != nil {
		return fail(err.Error())
	}

	// Keep exactly one previous version in per-user storage for recovery.
	rollbackDir := filepath.Join(root, "rollback")
	os.RemoveAll(rollbackDir)
	if err := os.MkdirAll(rollbackDir, 0o755); err == nil {
		copyFile(target, filepath.Join(rollbackDir, fmt.Sprintf("SmtpMigrationUtility-%s.exe", safeVersionName(version))))
	}

	dir := filepath.Dir(target)
	old := target + ".old"
	next := target + ".new"
	os.Remove(old)
	os.Remove(next)
	// Stage on the target's own volume first, so the final step is a rename.
	if err := copyFile(o.Staged, next); err != nil {
		os.Remove(next)
		return fail("Could not write to " + dir + ". Move the app to a folder you can change, or ask an administrator.\n\n" + err.Error())
	}
	if sum, err := sha256File(next); err != nil || !strings.EqualFold(sum, o.Sha256) {
		os.Remove(next)
		return fail("The copied file did not verify.")
	}
	if err := os.Rename(target, old); err != nil {
		os.Remove(next)
		return fail("Could not move the current version aside: " + err.Error())
	}
	if err := os.Rename(next, target); err != nil {
		os.Rename(old, target)
		os.Remove(next)
		return fail("Could not put the new version in place: " + err.Error())
	}

	healthy := filepath.Join(root, "update", "healthy-"+safeVersionName(o.NewVer)+".txt")
	os.Remove(healthy)
	cmd := exec.Command(target)
	if err := cmd.Start(); err != nil {
		restore(target, old)
		return fail("The new version could not start, so the previous version was put back: " + err.Error())
	}
	exited := make(chan struct{})
	go func() { cmd.Wait(); close(exited) }()
	deadline := time.After(90 * time.Second)
	for {
		if _, err := os.Stat(healthy); err == nil {
			os.Remove(o.Staged)
			return 0 // the new app removes the .old copy once this helper has exited
		}
		select {
		case <-exited:
			restore(target, old)
			startPrevious(target)
			return fail("The new version closed before its window opened, so the previous version was put back.")
		case <-deadline:
			// Close the new launcher and the PowerShell window it started.
			exec.Command("taskkill.exe", "/T", "/F", "/PID", fmt.Sprint(cmd.Process.Pid)).Run()
			time.Sleep(2 * time.Second)
			restore(target, old)
			startPrevious(target)
			return fail("The new version did not open its window within 90 seconds, so the previous version was put back.")
		case <-time.After(500 * time.Millisecond):
		}
	}
}

func restore(target, old string) {
	for i := 0; i < 10; i++ {
		os.Remove(target)
		if os.Rename(old, target) == nil {
			return
		}
		time.Sleep(time.Second)
	}
}

func startPrevious(target string) {
	exec.Command(target).Start()
}
