//go:build windows

package main

import (
	"errors"
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"strings"
	"syscall"
	"time"
	"unsafe"
)

var (
	kernel32         = syscall.NewLazyDLL("kernel32.dll")
	user32           = syscall.NewLazyDLL("user32.dll")
	procAttachConsol = kernel32.NewProc("AttachConsole")
	procAllocConsole = kernel32.NewProc("AllocConsole")
	procMessageBoxW  = user32.NewProc("MessageBoxW")
	procAllowSetFore = user32.NewProc("AllowSetForegroundWindow")
)

const (
	mbOK           = 0x0
	mbIconError    = 0x10
	mbIconWarning  = 0x30
	mbIconInfo     = 0x40
	createNewConso = 0x00000010
	createNoWindow = 0x08000000
)

// messageBox shows a dialog and also records the text in the launcher log.
// SMTPMIGRATION_NO_DIALOGS=1 (automated tests) skips the dialog.
func messageBox(text string, flags uintptr) {
	if root, err := dataRoot(); err == nil {
		if f, err := os.OpenFile(filepath.Join(root, "launcher.log"), os.O_CREATE|os.O_APPEND|os.O_WRONLY, 0o644); err == nil {
			fmt.Fprintf(f, "%s  %s  %s\r\n", time.Now().Format("2006-01-02 15:04:05"), version, strings.ReplaceAll(text, "\n", " "))
			f.Close()
		}
	}
	if os.Getenv("SMTPMIGRATION_NO_DIALOGS") == "1" {
		return
	}
	t, _ := syscall.UTF16PtrFromString(text)
	c, _ := syscall.UTF16PtrFromString(appName)
	procMessageBoxW.Call(0, uintptr(unsafe.Pointer(t)), uintptr(unsafe.Pointer(c)), flags)
}

// attachConsole connects to the console of the program that started us (cmd or
// PowerShell), or opens a new one. It returns console in/out files for children.
func attachConsole() (in, out *os.File, err error) {
	if r, _, _ := procAttachConsol.Call(uintptr(^uint32(0))); r == 0 {
		if r2, _, e := procAllocConsole.Call(); r2 == 0 {
			return nil, nil, fmt.Errorf("no console: %v", e)
		}
	}
	in, err = os.OpenFile("CONIN$", os.O_RDWR, 0)
	if err != nil {
		return nil, nil, err
	}
	out, err = os.OpenFile("CONOUT$", os.O_RDWR, 0)
	if err != nil {
		in.Close()
		return nil, nil, err
	}
	return in, out, nil
}

// say prints to the parent console when there is one, otherwise shows a dialog.
func say(text string, flags uintptr) {
	if r, _, _ := procAttachConsol.Call(uintptr(^uint32(0))); r != 0 {
		if out, err := os.OpenFile("CONOUT$", os.O_RDWR, 0); err == nil {
			fmt.Fprintln(out, "")
			fmt.Fprintln(out, text)
			out.Close()
			return
		}
	}
	messageBox(text, flags)
}

// dataRoot is the per-user folder for unpacked files, settings, logs and updates.
func dataRoot() (string, error) {
	base := os.Getenv("LOCALAPPDATA")
	if base == "" {
		d, err := os.UserCacheDir()
		if err != nil {
			return "", err
		}
		base = d
	}
	root := filepath.Join(base, appFolder)
	return root, os.MkdirAll(root, 0o755)
}

func powershellPath() string {
	sys := os.Getenv("SystemRoot")
	if sys == "" {
		sys = `C:\Windows`
	}
	return filepath.Join(sys, "System32", "WindowsPowerShell", "v1.0", "powershell.exe")
}

func psQuote(s string) string { return "'" + strings.ReplaceAll(s, "'", "''") + "'" }

func selfPath() string {
	exe, err := os.Executable()
	if err != nil {
		return ""
	}
	if r, err := filepath.EvalSymlinks(exe); err == nil {
		exe = r
	}
	return exe
}

func run(args []string) int {
	o, err := parseArgs(args)
	if err != nil {
		say(err.Error()+"\n\n"+helpText, mbIconWarning)
		return 2
	}
	switch o.Mode {
	case "version":
		say(appName+" "+version, mbIconInfo)
		return 0
	case "help":
		say(helpText, mbIconInfo)
		return 0
	case "extract":
		if err := extractTo(o.Extract); err != nil {
			say("Could not extract the scripts: "+err.Error(), mbIconError)
			return 1
		}
		say("The PowerShell scripts were saved to "+o.Extract, mbIconInfo)
		return 0
	case "install-update":
		return installUpdate(o)
	}

	root, err := dataRoot()
	if err != nil {
		messageBox("Could not create the app's data folder: "+err.Error(), mbIconError)
		return 1
	}
	appDir, err := unpack(root)
	if err != nil {
		messageBox("Could not prepare the app files in "+root+":\n\n"+err.Error(), mbIconError)
		return 1
	}
	ps := powershellPath()
	if _, err := os.Stat(ps); err != nil {
		messageBox("Windows PowerShell was not found at "+ps+".\n\nThis app needs Windows PowerShell 3.0 or later (built into Windows Server 2012 and later).", mbIconError)
		return 1
	}
	exe := selfPath()

	switch o.Mode {
	case "selftest":
		script := filepath.Join(appDir, "SelfTest", "Invoke-SelfTest.ps1")
		cmd := exec.Command(ps, "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command",
			"& "+psQuote(script)+"; Write-Host ''; Read-Host 'Press Enter to close' | Out-Null")
		cmd.SysProcAttr = &syscall.SysProcAttr{CreationFlags: createNewConso}
		if err := cmd.Start(); err != nil {
			messageBox("Could not start the self-test: "+err.Error(), mbIconError)
			return 1
		}
		return 0
	case "cli":
		in, out, err := attachConsole()
		if err != nil {
			messageBox("The command-line mode needs a console: "+err.Error(), mbIconError)
			return 1
		}
		defer in.Close()
		defer out.Close()
		full := append([]string{"-NoProfile", "-ExecutionPolicy", "Bypass", "-File", filepath.Join(appDir, "Start-SmtpMigration.ps1")}, o.CliArgs...)
		cmd := exec.Command(ps, full...)
		cmd.Stdin, cmd.Stdout, cmd.Stderr = in, out, out
		if err := cmd.Run(); err != nil {
			var ee *exec.ExitError
			if errors.As(err, &ee) {
				return ee.ExitCode()
			}
			fmt.Fprintln(out, "Could not start PowerShell:", err)
			return 1
		}
		return 0
	}

	// The window (normal or demo mode).
	go removeOldCopy(exe)
	gui := filepath.Join(appDir, "Start-SmtpMigrationGui.ps1")
	full := []string{"-NoProfile", "-STA", "-ExecutionPolicy", "Bypass", "-File", gui,
		"-LauncherPath", exe, "-AppVersion", version, "-DataRoot", root}
	if o.Mode == "demo" {
		full = append(full, "-DemoMode")
	}
	if o.Mode == "smoke" {
		full = append(full, "-SmokeTest", o.Smoke)
		if o.Shots != "" {
			full = append(full, "-ScreenshotDir", o.Shots)
		}
	}
	cmd := exec.Command(ps, full...)
	// No console at all: errors are shown in a message box and saved to startup-error.log.
	// (HideWindow alone is ignored when Windows Terminal is the default console host.)
	cmd.SysProcAttr = &syscall.SysProcAttr{HideWindow: true, CreationFlags: createNoWindow}
	if err := cmd.Start(); err != nil {
		messageBox("Could not start Windows PowerShell: "+err.Error(), mbIconError)
		return 1
	}
	// The launcher is the program the user started, so Windows lets it choose the foreground
	// window. Pass that right on, or the app's window can open behind other windows.
	procAllowSetFore.Call(uintptr(cmd.Process.Pid))
	err = cmd.Wait()
	var ee *exec.ExitError
	if errors.As(err, &ee) && ee.ExitCode() != 1 {
		// Exit code 1 means the app already explained the error itself.
		messageBox(fmt.Sprintf("The app closed unexpectedly (exit code %d).\n\nIf it keeps happening, run:\n  SmtpMigrationUtility.exe --selftest", ee.ExitCode()), mbIconError)
		return ee.ExitCode()
	}
	if err != nil && ee == nil {
		return 1
	}
	return 0
}

// removeOldCopy deletes the copy a finished update left beside the executable.
// The update helper may still be running from it for a few seconds.
func removeOldCopy(exe string) {
	if exe == "" {
		return
	}
	old := exe + ".old"
	for i := 0; i < 20; i++ {
		if _, err := os.Stat(old); os.IsNotExist(err) {
			return
		}
		if os.Remove(old) == nil {
			return
		}
		time.Sleep(3 * time.Second)
	}
}
