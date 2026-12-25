# -*- coding: utf-8 -*-
import zipfile, os
from lxml import etree
from pptx import Presentation

DST = r'F:\2026.09事物\教学\AI生成期末模拟卷\湿地候鸟家园（上机任务）\湿地候鸟家园（参考答案）.pptx'
z = zipfile.ZipFile(DST)
bad = z.testzip()
print("zip test:", "OK" if bad is None else bad)
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
for n in range(1, 7):
    t = etree.fromstring(z.read("ppt/slides/slide%d.xml" % n))
    tr = t.find("p:transition", {"p": P})
    tm = t.find("p:timing", {"p": P})
    adv = tr.get("advTm") if tr is not None else None
    click = tr.get("advClick") if tr is not None else None
    eff = t.findall(".//p:cTn[@presetClass]", {"p": P})
    classes = [e.get("presetClass") for e in eff]
    pics = t.findall(".//p:pic", {"p": P})
    audio = [p for p in pics if p.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}audioFile") is not None]
    print("slide%d 切换advTm=%s click=%s 动画%s 图片%d 音频框%d" % (n, adv, click, classes, len(pics), len(audio)))

prs = Presentation(DST)
print("python-pptx 打开成功，页数:", len(prs.slides._sldIdLst))
# 检查超链接 rels
for n in [2, 3, 4, 5]:
    rels = z.read("ppt/slides/_rels/slide%d.xml.rels" % n).decode("utf-8")
    print("slide%d rels 含slide链接:" % n, "relationships/slide" in rels)
print("wav 媒体:", [x for x in z.namelist() if x.endswith('.wav')])
print("总大小 KB:", round(os.path.getsize(DST)/1024, 1))
