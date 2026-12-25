# -*- coding: utf-8 -*-
import zipfile, os
from lxml import etree
DST = r'F:\2026.09事物\教学\AI生成期末模拟卷\湿地候鸟家园（上机任务）\湿地候鸟家园（参考答案）.pptx'
z = zipfile.ZipFile(DST)
bad = 0
for n in z.namelist():
    if n.endswith(".xml") or n.endswith(".rels"):
        try:
            etree.fromstring(z.read(n))
        except Exception as e:
            bad += 1; print("解析失败", n, e)
print("XML 部件解析失败数:", bad)
print("总大小 KB:", round(os.path.getsize(DST)/1024, 1))
print("媒体:", [x for x in z.namelist() if "media" in x and (x.endswith('.wav') or x.endswith('.jpg') or x.endswith('.jpeg'))])
