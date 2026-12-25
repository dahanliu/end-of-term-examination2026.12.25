# -*- coding: utf-8 -*-
"""解剖参考答案 pptx：结构总览。"""
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

P = Path(r"F:\2026.09事物\教学\AI生成期末模拟卷\湿地候鸟家园（上机任务）12.21\湿地候鸟家园（参考答案）1221.pptx")
P2 = Path(r"F:\2026.09事物\教学\AI生成期末模拟卷\湿地候鸟家园（上机任务）12.21\湿地候鸟家园（半成品）.ppt")

print("半成品前8字节:", P2.read_bytes()[:8].hex())

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
}

with zipfile.ZipFile(P) as z:
    names = z.namelist()
    print("\n== 包内条目 ==")
    for n in sorted(names):
        if n.endswith("/"):
            continue
        print(f"  {n:60s} {z.getinfo(n).file_size:>9}")
    parts = {n: z.read(n) for n in names if n.endswith(".xml")}

def load(n):
    return ET.fromstring(parts[n])

pres = load("ppt/presentation.xml")
sz = pres.find("p:sldSz", NS)
print("\n幻灯片尺寸 cx,cy =", sz.get("cx"), sz.get("cy"),
      "->", int(sz.get("cx")) / 360000, "x", int(sz.get("cy")) / 360000, "cm")

print("\n== 节 ===")
for s in pres.iter("{http://schemas.openxmlformats.org/presentationml/2006/main}section"):
    print("  section:", s.attrib)

print("\n== 母版/版式 ==")
for n in sorted(parts):
    if re.match(r"ppt/slideMasters/slideMaster\d+\.xml$", n):
        t = load(n)
        csld = t.find("p:cSld", NS)
        print(f"  [{n}] name={csld.get('name')}")
        bg = t.find("p:cSld/p:bg", NS)
        if bg is not None:
            for line in ET.tostring(bg, encoding="unicode").split("\n"):
                print("     ", line.strip()[:200])
    if re.match(r"ppt/slideLayouts/slideLayout\d+\.xml$", n):
        t = load(n)
        csld = t.find("p:cSld", NS)
        print(f"  [{n}] name={csld.get('name')} type={t.get('type')} "
              f"master={t.get('matchingName')}")
