package main

import (
	"encoding/json"
	"fmt"
	"io/fs"
	"os"
	"path/filepath"
	"regexp"
	"strings"
	"time"
)

const (
	addinName    = "WpsWorkTools"
	addinVersion = "1.7.0"
	addinFolder  = addinName + "_" + addinVersion
)

func ourEntries() string {
	return fmt.Sprintf("  <jsplugin name=\"%s\" enable=\"enable_dev\" url=\"file://\" type=\"wps\" version=\"%s\"/>\n"+
		"  <jsplugin name=\"%s\" enable=\"enable_dev\" url=\"file://\" type=\"et\" version=\"%s\"/>\n",
		addinName, addinVersion, addinName, addinVersion)
}

var ourEntryRe = regexp.MustCompile(`(?s)[ \t]*<jsplugin(?:online)?\b[^>]*\bname\s*=\s*"` + addinName + `"[^>]*(?:/>|>.*?</jsplugin(?:online)?>)[ \t]*\r?\n?`)

// mergePublish returns publish.xml content with our entries added/replaced,
// preserving every other entry and surrounding text.
func mergePublish(existing string) (string, error) {
	if strings.TrimSpace(existing) == "" {
		return "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<jsplugins>\n" + ourEntries() + "</jsplugins>\n", nil
	}
	if !strings.Contains(existing, "<jsplugins") || !strings.Contains(existing, "</jsplugins>") {
		return "", fmt.Errorf("现有 publish.xml 格式无法识别（缺少 jsplugins 根节点），为避免破坏其他加载项已停止安装")
	}
	cleaned := ourEntryRe.ReplaceAllString(existing, "")
	idx := strings.LastIndex(cleaned, "</jsplugins>")
	return cleaned[:idx] + ourEntries() + cleaned[idx:], nil
}

// removeFromPublish removes only our entries.
func removeFromPublish(existing string) string {
	return ourEntryRe.ReplaceAllString(existing, "")
}

func backupFile(path string) error {
	data, err := os.ReadFile(path)
	if err != nil {
		if os.IsNotExist(err) {
			return nil
		}
		return err
	}
	stamp := time.Now().Format("20060102-150405")
	return os.WriteFile(path+".backup-"+stamp, data, 0o644)
}

func writeFileAtomic(path string, data []byte) error {
	tmp := path + ".tmp-wpsworktools"
	if err := os.WriteFile(tmp, data, 0o644); err != nil {
		return err
	}
	if err := os.Rename(tmp, path); err != nil {
		_ = os.Remove(tmp)
		// Windows rename cannot overwrite in some cases; fall back to direct write.
		return os.WriteFile(path, data, 0o644)
	}
	return nil
}

// updateAuthAddin enables/disables our addin in authaddin.json; other addins
// are preserved. On install a missing file is created with our addin enabled,
// so WPS does not ask to allow loading on every startup. An unparseable
// existing file is left alone.
func updateAuthAddin(dir string, install bool) error {
	path := filepath.Join(dir, "authaddin.json")
	data, err := os.ReadFile(path)
	root := map[string]interface{}{}
	if err != nil {
		if !install {
			return nil
		}
		// File missing: create it below with our addin enabled.
	} else if json.Unmarshal(data, &root) != nil {
		return nil
	}
	changed := false
	for _, host := range []string{"wps", "et"} {
		hostObj, _ := root[host].(map[string]interface{})
		if hostObj == nil {
			if !install {
				continue
			}
			hostObj = map[string]interface{}{}
			root[host] = hostObj
		}
		names := []string{}
		if nl, ok := hostObj["namelist"].(string); ok && nl != "" {
			for _, n := range strings.Split(nl, ";") {
				if n != "" && n != addinName {
					names = append(names, n)
				}
			}
		}
		if install {
			names = append(names, addinName)
			entry, _ := hostObj[addinName].(map[string]interface{})
			if entry == nil {
				entry = map[string]interface{}{}
			}
			entry["name"] = addinName
			entry["enable"] = true
			hostObj[addinName] = entry
		} else {
			delete(hostObj, addinName)
		}
		hostObj["namelist"] = strings.Join(names, ";")
		changed = true
	}
	if !changed {
		return nil
	}
	if err := backupFile(path); err != nil {
		return err
	}
	out, err := json.MarshalIndent(root, "", "  ")
	if err != nil {
		return err
	}
	return writeFileAtomic(path, append(out, '\n'))
}

func copyPayload(payload fs.FS, destDir string) error {
	return fs.WalkDir(payload, ".", func(path string, d fs.DirEntry, err error) error {
		if err != nil {
			return err
		}
		if path == "." || d.Name() == ".keep" {
			return nil
		}
		target := filepath.Join(destDir, filepath.FromSlash(path))
		if d.IsDir() {
			return os.MkdirAll(target, 0o755)
		}
		data, err := fs.ReadFile(payload, path)
		if err != nil {
			return err
		}
		if err := os.MkdirAll(filepath.Dir(target), 0o755); err != nil {
			return err
		}
		return os.WriteFile(target, data, 0o644)
	})
}


// removeOldVersionFolders deletes WpsWorkTools_<oldversion> folders (any
// version other than keep; keep=="" removes all). Other addins untouched.
func removeOldVersionFolders(jsaddonsDir, keep string) error {
	entries, err := os.ReadDir(jsaddonsDir)
	if err != nil {
		if os.IsNotExist(err) {
			return nil
		}
		return err
	}
	for _, e := range entries {
		if !e.IsDir() {
			continue
		}
		name := e.Name()
		if strings.HasPrefix(name, addinName+"_") && name != keep {
			if err := os.RemoveAll(filepath.Join(jsaddonsDir, name)); err != nil {
				return err
			}
		}
	}
	return nil
}

// installTo installs into a jsaddons directory. payload root must contain
// the addinFolder directory.
func installTo(jsaddonsDir string, payload fs.FS) error {
	sub, err := fs.Sub(payload, addinFolder)
	if err != nil {
		return err
	}
	for _, req := range []string{"ribbon.xml", "index.html", "main.js", "js/ribbon.js"} {
		if _, err := fs.Stat(sub, req); err != nil {
			return fmt.Errorf("安装包内载荷不完整：缺少 %s/%s", addinFolder, req)
		}
	}
	if err := os.MkdirAll(jsaddonsDir, 0o755); err != nil {
		return err
	}
	dest := filepath.Join(jsaddonsDir, addinFolder)
	// Remove stale files from a previous version of our addin only.
	_ = os.RemoveAll(dest)
	if err := copyPayload(sub, dest); err != nil {
		return err
	}
	// Cover-upgrade: drop folders of older versions (e.g. WpsWorkTools_1.0.0).
	if err := removeOldVersionFolders(jsaddonsDir, addinFolder); err != nil {
		return err
	}
	publishPath := filepath.Join(jsaddonsDir, "publish.xml")
	existing := ""
	if data, err := os.ReadFile(publishPath); err == nil {
		existing = string(data)
	} else if !os.IsNotExist(err) {
		return err
	}
	merged, err := mergePublish(existing)
	if err != nil {
		return err
	}
	if existing != "" {
		if err := backupFile(publishPath); err != nil {
			return err
		}
	}
	if err := writeFileAtomic(publishPath, []byte(merged)); err != nil {
		return err
	}
	return updateAuthAddin(jsaddonsDir, true)
}

func uninstallFrom(jsaddonsDir string) error {
	publishPath := filepath.Join(jsaddonsDir, "publish.xml")
	if data, err := os.ReadFile(publishPath); err == nil {
		if err := backupFile(publishPath); err != nil {
			return err
		}
		if err := writeFileAtomic(publishPath, []byte(removeFromPublish(string(data)))); err != nil {
			return err
		}
	}
	if err := updateAuthAddin(jsaddonsDir, false); err != nil {
		return err
	}
	if err := os.RemoveAll(filepath.Join(jsaddonsDir, addinFolder)); err != nil {
		return err
	}
	return removeOldVersionFolders(jsaddonsDir, "")
}
