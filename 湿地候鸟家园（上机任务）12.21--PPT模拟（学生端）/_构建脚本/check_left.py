# -*- coding: utf-8 -*-
import zipfile
from lxml import etree
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
z = zipfile.ZipFile(r'F:\2026.09事物\教学\AI生成期末模拟卷\湿地候鸟家园（上机任务）\湿地候鸟家园（参考答案）.pptx')
for n in range(1, 7):
    t = etree.fromstring(z.read("ppt/slides/slide%d.xml" % n))
    texts = [e.text for e in t.iter("{%s}t" % A) if e.text]
    left = [x for x in texts if "【插入图片" in x]
    print("slide%d 残留占位:%s 文字:%s" % (n, left, [x[:16] for x in texts]))
mx = etree.fromstring(z.read("ppt/slideMasters/slideMaster1.xml"))
bg = mx.find(".//{http://schemas.openxmlformats.org/presentationml/2006/main}bg")
print("母版背景:", etree.tostring(bg, encoding="unicode")[:200])
