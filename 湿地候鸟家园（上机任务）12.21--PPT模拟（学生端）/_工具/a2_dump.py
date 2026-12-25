# -*- coding: utf-8 -*-
"""逐个打印 slide / 关键 layout 的 XML。用法: python a2_dump.py slide1 ..."""
import sys
import zipfile
import xml.dom.minidom as md

P = r"F:\2026.09事物\教学\AI生成期末模拟卷\湿地候鸟家园（上机任务）12.21\湿地候鸟家园（参考答案）1221.pptx"
targets = sys.argv[1:] or ["ppt/slides/slide1.xml"]
with zipfile.ZipFile(P) as z:
    for t in targets:
        raw = z.read(t).decode("utf-8")
        print("=" * 30, t, "=" * 30)
        print(md.parseString(raw).toprettyxml(indent=" ")[:20000])
