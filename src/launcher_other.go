//go:build !windows

package main

import "fmt"

// The app runs only on Windows. This stub lets the shared code be built and
// unit-tested on other systems.
func run(args []string) int {
	o, err := parseArgs(args)
	if err != nil {
		fmt.Println(err)
		return 2
	}
	switch o.Mode {
	case "version":
		fmt.Println(appName, version)
		return 0
	case "extract":
		if err := extractTo(o.Extract); err != nil {
			fmt.Println(err)
			return 1
		}
		return 0
	}
	fmt.Println(appName + " runs on Windows only.")
	return 1
}
