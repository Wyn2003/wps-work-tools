#!/usr/bin/env bash
# 测试并打包 WpsWorkTools-Setup.exe（在 Linux 上交叉编译 Windows 程序）
set -euo pipefail
cd "$(dirname "$0")"
GO="${GO:-go}"
command -v "$GO" >/dev/null || GO="$HOME/workspace/.tools/go/bin/go"

echo "== JS 语法检查 =="
node --check addon/main.js
node --check addon/js/util.js
node --check addon/js/ribbon.js
node --check addon/js/random.js
node --check addon/js/calc.js
node --check addon/js/red.js
node --check addon/js/report.js
node --check addon/js/ai.js
node --check addon/js/taskpane.js

echo "== XML 校验 =="
python3 -c "import xml.etree.ElementTree as ET; ET.parse('addon/ribbon.xml'); ET.parse('addon/manifest.xml'); print('ribbon.xml + manifest.xml ok')"
for f in addon/index.html addon/main.js addon/js/util.js addon/js/ribbon.js addon/images/random.svg addon/images/photo.svg addon/images/red.svg addon/images/calc.svg addon/images/report.svg addon/js/ai.js addon/images/ai.svg addon/images/prefix.svg; do test -f "$f" || { echo "缺少 $f"; exit 1; }; done
echo "加载层文件齐全（index.html/main.js/js/util.js/js/ribbon.js）"

echo "== 随机数单元测试 =="
node tests/random.test.js
node tests/taskpane_table.test.js
node tests/prefix_taskpane.test.js
node tests/calc.test.js
node tests/calc_taskpane.test.js
node tests/calc_engine.test.js
node tests/calc_five.test.js
node tests/wcalc_taskpane.test.js
node tests/red.test.js
node tests/red_taskpane.test.js
node tests/perf.test.js
node tests/report.test.js
node tests/report_taskpane.test.js
node tests/ai.test.js
node tests/ai_taskpane.test.js

echo "== 样本 DOCX 静态核对 =="
python3 tests/sample_check.py ../user/files/_____0_6sgu.docx

echo "== 同步载荷到安装器 =="
rm -rf installer/payload/WpsWorkTools_*
mkdir -p installer/payload/WpsWorkTools_1.8.1
cp -r addon/* installer/payload/WpsWorkTools_1.8.1/
cp README.md installer/payload/WpsWorkTools_1.8.1/README.md

echo "== 安装器逻辑测试 =="
(cd installer && "$GO" vet ./... && "$GO" test ./...)

echo "== 交叉编译 Windows EXE (amd64 + 386) =="
mkdir -p ../your_files/wps-work-tools
(cd installer && GOOS=windows GOARCH=amd64 CGO_ENABLED=0 "$GO" build -trimpath -ldflags "-s -w -H windowsgui" -o ../../your_files/wps-work-tools/WpsWorkTools-Setup.exe .)
(cd installer && GOOS=windows GOARCH=386 CGO_ENABLED=0 "$GO" build -trimpath -ldflags "-s -w -H windowsgui" -o /tmp/WpsWorkTools-Setup-386.exe .)
cp README.md ../your_files/wps-work-tools/README.md
ls -lh ../your_files/wps-work-tools/
file ../your_files/wps-work-tools/WpsWorkTools-Setup.exe /tmp/WpsWorkTools-Setup-386.exe || true
echo "构建完成"
