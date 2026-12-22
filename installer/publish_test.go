package main

import (
	"os"
	"path/filepath"
	"strings"
	"testing"
	"testing/fstest"
)

func TestMergePreservesOthers(t *testing.T) {
	existing := "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<jsplugins>\n" +
		"  <jspluginonline name=\"other\" type=\"wps\" url=\"https://example.com/\" enable=\"enable\"/>\n" +
		"  <jsplugin name=\"keepme\" enable=\"enable_dev\" url=\"file://\" type=\"et\" version=\"2.0\"/>\n" +
		"</jsplugins>\n"
	merged, err := mergePublish(existing)
	if err != nil {
		t.Fatal(err)
	}
	for _, want := range []string{`name="other"`, `name="keepme"`, `name="WpsWorkTools"`, `type="wps"`, `type="et"`} {
		if !strings.Contains(merged, want) {
			t.Fatalf("merged missing %s:\n%s", want, merged)
		}
	}
	// Re-merge must not duplicate our entries.
	again, err := mergePublish(merged)
	if err != nil {
		t.Fatal(err)
	}
	if c := strings.Count(again, `name="WpsWorkTools"`); c != 2 {
		t.Fatalf("expected 2 entries after re-merge, got %d", c)
	}
	removed := removeFromPublish(again)
	if strings.Contains(removed, "WpsWorkTools") || !strings.Contains(removed, `name="other"`) || !strings.Contains(removed, `name="keepme"`) {
		t.Fatalf("uninstall removal wrong:\n%s", removed)
	}
}

func TestMergeEmptyAndInvalid(t *testing.T) {
	m, err := mergePublish("")
	if err != nil || !strings.Contains(m, "<jsplugins>") {
		t.Fatalf("empty merge: %v %s", err, m)
	}
	if _, err := mergePublish("<html></html>"); err == nil {
		t.Fatal("invalid publish.xml should error")
	}
}

func TestInstallUninstallTempDir(t *testing.T) {
	dir := t.TempDir()
	// Pre-existing other addin + authaddin
	os.WriteFile(filepath.Join(dir, "publish.xml"), []byte("<jsplugins>\n  <jspluginonline name=\"other\" type=\"wps\" url=\"https://example.com/\" enable=\"enable\"/>\n</jsplugins>\n"), 0o644)
	os.WriteFile(filepath.Join(dir, "authaddin.json"), []byte(`{"wps":{"namelist":"other","other":{"name":"other","enable":true}},"et":{"namelist":""}}`), 0o644)
	payload := fstest.MapFS{
		addinFolder + "/ribbon.xml":       {Data: []byte("<customUI/>")},
		addinFolder + "/index.html":       {Data: []byte("<html/>")},
		addinFolder + "/main.js":          {Data: []byte("//x")},
		addinFolder + "/js/ribbon.js":     {Data: []byte("//x")},
		addinFolder + "/ui/taskpane.html": {Data: []byte("<html/>")},
	}
	if err := installTo(dir, payload); err != nil {
		t.Fatal(err)
	}
	if _, err := os.Stat(filepath.Join(dir, addinFolder, "ribbon.xml")); err != nil {
		t.Fatal("payload not installed", err)
	}
	pub, _ := os.ReadFile(filepath.Join(dir, "publish.xml"))
	if !strings.Contains(string(pub), `name="other"`) || strings.Count(string(pub), `name="WpsWorkTools"`) != 2 {
		t.Fatalf("publish wrong:\n%s", pub)
	}
	entries, _ := os.ReadDir(dir)
	backupFound := false
	for _, e := range entries {
		if strings.HasPrefix(e.Name(), "publish.xml.backup-") {
			backupFound = true
		}
	}
	if !backupFound {
		t.Fatal("publish.xml backup not created")
	}
	auth, _ := os.ReadFile(filepath.Join(dir, "authaddin.json"))
	if !strings.Contains(string(auth), "WpsWorkTools") || !strings.Contains(string(auth), `"other"`) {
		t.Fatalf("authaddin wrong:\n%s", auth)
	}
	if err := uninstallFrom(dir); err != nil {
		t.Fatal(err)
	}
	pub, _ = os.ReadFile(filepath.Join(dir, "publish.xml"))
	if strings.Contains(string(pub), "WpsWorkTools") || !strings.Contains(string(pub), `name="other"`) {
		t.Fatalf("after uninstall publish wrong:\n%s", pub)
	}
	if _, err := os.Stat(filepath.Join(dir, addinFolder)); !os.IsNotExist(err) {
		t.Fatal("addin folder not removed")
	}
	auth, _ = os.ReadFile(filepath.Join(dir, "authaddin.json"))
	if strings.Contains(string(auth), "WpsWorkTools") || !strings.Contains(string(auth), `"other"`) {
		t.Fatalf("after uninstall authaddin wrong:\n%s", auth)
	}
}

func TestUpgradeFromOldVersion(t *testing.T) {
	dir := t.TempDir()
	// Simulate 1.0.0 installed: old folder, old publish entries, other addin.
	os.MkdirAll(filepath.Join(dir, "WpsWorkTools_1.0.0", "ui"), 0o755)
	os.WriteFile(filepath.Join(dir, "WpsWorkTools_1.0.0", "main.js"), []byte("//old"), 0o644)
	os.MkdirAll(filepath.Join(dir, "other_2.0"), 0o755)
	os.WriteFile(filepath.Join(dir, "publish.xml"), []byte("<jsplugins>\n"+
		"  <jspluginonline name=\"other\" type=\"wps\" url=\"https://example.com/\" enable=\"enable\"/>\n"+
		"  <jsplugin name=\"WpsWorkTools\" enable=\"enable_dev\" url=\"file://\" type=\"wps\" version=\"1.0.0\"/>\n"+
		"  <jsplugin name=\"WpsWorkTools\" enable=\"enable_dev\" url=\"file://\" type=\"et\" version=\"1.0.0\"/>\n"+
		"</jsplugins>\n"), 0o644)
	payload := fstest.MapFS{
		addinFolder + "/ribbon.xml":   {Data: []byte("<customUI/>")},
		addinFolder + "/index.html":   {Data: []byte("<html/>")},
		addinFolder + "/main.js":      {Data: []byte("//new")},
		addinFolder + "/js/ribbon.js": {Data: []byte("//new")},
	}
	if err := installTo(dir, payload); err != nil {
		t.Fatal(err)
	}
	if _, err := os.Stat(filepath.Join(dir, "WpsWorkTools_1.0.0")); !os.IsNotExist(err) {
		t.Fatal("old version folder not removed on upgrade")
	}
	if _, err := os.Stat(filepath.Join(dir, addinFolder, "index.html")); err != nil {
		t.Fatal("new payload missing index.html", err)
	}
	if _, err := os.Stat(filepath.Join(dir, "other_2.0")); err != nil {
		t.Fatal("other addin folder must be preserved", err)
	}
	pub, _ := os.ReadFile(filepath.Join(dir, "publish.xml"))
	if strings.Contains(string(pub), `version="1.0.0"`) || strings.Count(string(pub), `name="WpsWorkTools"`) != 2 ||
		!strings.Contains(string(pub), `version="`+addinVersion+`"`) || !strings.Contains(string(pub), `name="other"`) {
		t.Fatalf("publish after upgrade wrong:\n%s", pub)
	}
	// Uninstall also cleans a stray old folder.
	os.MkdirAll(filepath.Join(dir, "WpsWorkTools_1.0.0"), 0o755)
	if err := uninstallFrom(dir); err != nil {
		t.Fatal(err)
	}
	for _, gone := range []string{addinFolder, "WpsWorkTools_1.0.0"} {
		if _, err := os.Stat(filepath.Join(dir, gone)); !os.IsNotExist(err) {
			t.Fatalf("%s not removed on uninstall", gone)
		}
	}
	if _, err := os.Stat(filepath.Join(dir, "other_2.0")); err != nil {
		t.Fatal("other addin folder must survive uninstall", err)
	}
}
