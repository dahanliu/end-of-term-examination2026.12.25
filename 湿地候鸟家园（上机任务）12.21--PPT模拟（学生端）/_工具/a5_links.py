# -*- coding: utf-8 -*-
"""查：动作按钮声音、末页超链接目标、第2页强调动画细节、返回按钮跳转目标。"""
import re
import zipfile
import xml.etree.ElementTree as ET

P = r"F:\2026.09事物\教学\AI生成期末模拟卷\湿地候鸟家园（上机任务）12.21\湿地候鸟家园（参考答案）1221.pptx"
with zipfile.ZipFile(P) as z:
    for n in ("slide3", "slide4", "slide5"):
        s = z.read("ppt/slides/%s.xml" % n).decode("utf-8")
        rel = z.read("ppt/slides/_rels/%s.xml.rels" % n).decode("utf-8")
        print("== %s ==" % n)
        for m in re.finditer(r"<a:hlinkClick.*?(?:/>|</a:hlinkClick>)", s, re.S):
            print("  hlink:", m.group(0)[:300])
        print("  rels:", re.findall(r'Id="([^"]+)" Type="[^"]*/(\w+)" Target="([^"]+)"', rel))
        print("  snd:", re.findall(r"<a:snd[^>]*>", s))
        i = s.find("snd")
        if i > 0:
            print("  ...", s[max(0, i - 300):i + 120])
    s2 = z.read("ppt/slides/slide2.xml").decode("utf-8")
    print("\n== slide2 强调动画体 ==")
    for m in re.finditer(r"<p:cTn id=\"5\".*?</p:cTn>", s2, re.S):
        print(m.group(0)[:2000])
    s6 = z.read("ppt/slides/slide6.xml").decode("utf-8")
    r6 = z.read("ppt/slides/_rels/slide6.xml.rels").decode("utf-8")
    print("\n== slide6 rels ==")
    print(r6)
    print("\n== slide6 段落 ==")
    print(re.findall(r"<a:p>.*?</a:p>", s6, re.S)[:5])
