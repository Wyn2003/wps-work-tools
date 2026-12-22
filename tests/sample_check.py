#!/usr/bin/env python3
"""静态核对样本 DOCX：正文图片数/尺寸/表格内/页脚排除。不修改样本。"""
import collections, sys, zipfile
import xml.etree.ElementTree as ET

path = sys.argv[1] if len(sys.argv) > 1 else "workspace/user/files/_____0_6sgu.docx"
z = zipfile.ZipFile(path)
NS = {"wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
      "a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
def local(t): return t.rsplit("}", 1)[-1]

def drawings(part):
    try:
        root = ET.fromstring(z.read(part))
    except KeyError:
        return []
    parent = {c: p for p in root.iter() for c in p}
    out = []
    for d in root.iter():
        if local(d.tag) in ("inline", "anchor"):
            ext = d.find(".//wp:extent", NS)
            blip = d.find(".//a:blip", NS)
            if blip is None:
                continue
            anc, cur = [], d
            while cur in parent:
                cur = parent[cur]; anc.append(local(cur.tag))
            out.append((local(d.tag), round(int(ext.get("cx"))/360000, 2),
                        round(int(ext.get("cy"))/360000, 2), "tbl" in anc))
    return out

body = drawings("word/document.xml")
footer = sum(len(drawings(f"word/footer{i}.xml")) for i in (1, 2, 3))
sizes = collections.Counter((w, h) for _, w, h, _ in body)
print(f"正文图片: {len(body)} 处 (嵌入式 {sum(1 for x in body if x[0]=='inline')}, 浮动 {sum(1 for x in body if x[0]=='anchor')})")
print(f"其中 14.00x11.00cm: {sizes[(14.0, 11.0)]} 处; 表格内: {sum(1 for x in body if x[3])} 处")
print(f"页脚图片: {footer} 张 (页脚实为页码文本框，非图片；插件按 story 排除页眉页脚)")
assert len(body) == 35, len(body)
assert sizes[(14.0, 11.0)] == 28
assert sum(1 for x in body if x[3]) == 1
assert footer == 0
print("sample check passed")
