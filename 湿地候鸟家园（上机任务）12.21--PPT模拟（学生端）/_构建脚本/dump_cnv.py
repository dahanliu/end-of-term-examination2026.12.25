# -*- coding: utf-8 -*-
import zipfile
from lxml import etree
z = zipfile.ZipFile(r'F:\2026.09事物\教学\AI生成期末模拟卷\湿地候鸟家园（上机任务）\湿地候鸟家园（参考答案）.pptx')
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
for n in [2, 3]:
    t = etree.fromstring(z.read("ppt/slides/slide%d.xml" % n))
    print("=== slide%d ===" % n)
    for c in t.iter("{%s}cNvPr" % P):
        hl = c.find("{%s}hlinkClick" % A)
        txt = ""
        par = c.getparent().getparent()
        if par is not None:
            tt = par.find(".//{%s}t" % A)
            if tt is not None: txt = tt.text
        print(" id=%s name=%s hlink=%s text=%s" % (c.get("id"), c.get("name"),
              hl.get("{%s}id" % "http://schemas.openxmlformats.org/officeDocument/2006/relationships") if hl is not None else None, txt))
