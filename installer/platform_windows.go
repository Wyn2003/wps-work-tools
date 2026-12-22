//go:build windows

package main

import (
	"fmt"
	"strings"
	"syscall"
	"unsafe"
)

var (
	user32          = syscall.NewLazyDLL("user32.dll")
	procMessageBoxW = user32.NewProc("MessageBoxW")
	kernel32        = syscall.NewLazyDLL("kernel32.dll")
	procSnapshot    = kernel32.NewProc("CreateToolhelp32Snapshot")
	procProcess32First = kernel32.NewProc("Process32FirstW")
	procProcess32Next  = kernel32.NewProc("Process32NextW")
	procCloseHandle    = kernel32.NewProc("CloseHandle")
)

const (
	mbOK            = 0x00000000
	mbYesNoCancel   = 0x00000003
	mbRetryCancel   = 0x00000005
	mbIconInfo      = 0x00000040
	mbIconWarning   = 0x00000030
	mbIconError     = 0x00000010
	idYes           = 6
	idNo            = 7
	idRetry         = 4
	th32csSnapProcess = 0x00000002
)

func messageBox(text, title string, flags uintptr) int {
	t, _ := syscall.UTF16PtrFromString(text)
	ti, _ := syscall.UTF16PtrFromString(title)
	r, _, _ := procMessageBoxW.Call(0, uintptr(unsafe.Pointer(t)), uintptr(unsafe.Pointer(ti)), flags)
	return int(r)
}

func report(silent bool, msg string, isErr bool) {
	if silent {
		fmt.Println(msg)
		return
	}
	flags := uintptr(mbOK | mbIconInfo)
	if isErr {
		flags = mbOK | mbIconError
	}
	messageBox(msg, "WPS 工作工具插件", flags)
}

// returns 1 install, -1 uninstall, 0 cancel
func askInstallOrUninstall() int {
	r := messageBox("将把“工作工具”插件安装到 WPS 文字和 WPS 表格（离线、免管理员权限）。\n\n安装前请先完全关闭 WPS（包括托盘图标）。\n\n点“是”安装，点“否”卸载，点“取消”退出。",
		"WPS 工作工具插件", mbYesNoCancel|mbIconInfo)
	switch r {
	case idYes:
		return 1
	case idNo:
		return -1
	default:
		return 0
	}
}

func askRetryCloseWps() bool {
	r := messageBox("检测到 WPS 还在运行。请先完全关闭 WPS 文字、WPS 表格和托盘里的 WPS 图标，然后点“重试”。",
		"WPS 工作工具插件", mbRetryCancel|mbIconWarning)
	return r == idRetry
}

type processEntry32 struct {
	Size            uint32
	Usage           uint32
	ProcessID       uint32
	DefaultHeapID   uintptr
	ModuleID        uint32
	Threads         uint32
	ParentProcessID uint32
	PriClassBase    int32
	Flags           uint32
	ExeFile         [260]uint16
}

func wpsRunning() bool {
	snap, _, _ := procSnapshot.Call(th32csSnapProcess, 0)
	if snap == ^uintptr(0) {
		return false
	}
	defer procCloseHandle.Call(snap)
	var e processEntry32
	e.Size = uint32(unsafe.Sizeof(e))
	r, _, _ := procProcess32First.Call(snap, uintptr(unsafe.Pointer(&e)))
	targets := map[string]bool{"wps.exe": true, "et.exe": true, "wpp.exe": true, "wpscloudsvr.exe": true}
	for r != 0 {
		name := strings.ToLower(syscall.UTF16ToString(e.ExeFile[:]))
		if targets[name] {
			return true
		}
		e.Size = uint32(unsafe.Sizeof(e))
		r, _, _ = procProcess32Next.Call(snap, uintptr(unsafe.Pointer(&e)))
	}
	return false
}
