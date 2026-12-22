package main

import (
	"embed"
	"fmt"
	"io/fs"
	"os"
	"path/filepath"
	"strings"
)

//go:embed all:payload
var payloadFS embed.FS

func jsaddonsDir() (string, error) {
	if v := os.Getenv("WPSWORKTOOLS_JSADDONS_DIR"); v != "" {
		return v, nil
	}
	appData := os.Getenv("APPDATA")
	if appData == "" {
		home, err := os.UserHomeDir()
		if err != nil {
			return "", err
		}
		appData = filepath.Join(home, "AppData", "Roaming")
	}
	return filepath.Join(appData, "kingsoft", "wps", "jsaddons"), nil
}

func main() {
	args := strings.Join(os.Args[1:], " ")
	silent := strings.Contains(args, "/silent") || strings.Contains(args, "--silent")
	uninstall := strings.Contains(args, "/uninstall") || strings.Contains(args, "--uninstall")

	dir, err := jsaddonsDir()
	if err != nil {
		report(silent, "安装失败：无法确定 WPS 加载项目录："+err.Error(), true)
		os.Exit(1)
	}

	if !uninstall && !silent {
		choice := askInstallOrUninstall()
		if choice == 0 {
			return // cancel
		}
		uninstall = choice < 0
	}

	// WPS must be fully closed, otherwise it may rewrite publish.xml on exit.
	for wpsRunning() {
		if silent {
			report(true, "WPS 正在运行，请先完全关闭 WPS（包括托盘图标）再安装。", true)
			os.Exit(2)
		}
		if !askRetryCloseWps() {
			return
		}
	}

	if uninstall {
		if err := uninstallFrom(dir); err != nil {
			report(silent, "卸载失败："+err.Error(), true)
			os.Exit(1)
		}
		report(silent, "卸载完成。已移除“工作工具”插件条目和文件，其他加载项未受影响；你的插件设置保存在 WPS 中，未被删除。重新打开 WPS 后生效。", false)
		return
	}

	payloadRoot, _ := fs.Sub(payloadFS, "payload")
	if err := installTo(dir, payloadRoot); err != nil {
		report(silent, "安装失败："+err.Error(), true)
		os.Exit(1)
	}
	report(silent, "安装完成！\n\n接下来：\n1. 打开 WPS 文字或 WPS 表格（请先登录 WPS 账号，访客状态下加载项可能不可用）。\n2. 首次打开时若弹出是否信任/允许加载项 WpsWorkTools，请点“允许”或“确定”（文字和表格可能各弹一次）。\n3. 顶部会出现“工作工具”页签：文字里有“随机数”和“照片统一尺寸”，表格里有“随机数”。\n\n安装目录："+dir, false)
	fmt.Println("installed to", dir)
}
