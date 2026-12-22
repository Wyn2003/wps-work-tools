//go:build !windows

package main

import "fmt"

func report(silent bool, msg string, isErr bool) { fmt.Println(msg) }
func askInstallOrUninstall() int                 { return 1 }
func askRetryCloseWps() bool                     { return false }
func wpsRunning() bool                           { return false }
