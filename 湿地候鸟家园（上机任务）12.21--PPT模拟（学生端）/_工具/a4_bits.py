# -*- coding: utf-8 -*-
"""查母版背景填充、页6/页3/页5 原始片段。"""
import re
import zipfile

P = r"F:\2026.09事物\教学\AI生成期末模拟卷\湿地候鸟家园（上机任务）12.21\湿地候鸟家园（参考答案）1221.pptx"
with zipfile.ZipFile(P) as z:
    m = z.read("ppt/slideMasters/slideMaster1.xml").decode("utf-8")
    i = m.find("<p:bg>")
    j = m.find("</p:bg>") + 7
    print("== 母版 bg ==")
    print(m[i:j])
    print("\n== 母版 cSld name ==")
    print(re.findall(r'<p:cSld[^>]*>', m)[:3])

    for n in ("ppt/slides/slide3.xml", "ppt/slides/slide5.xml", "ppt/slides/slide6.xml"):
        s = z.read(n).decode("utf-8")
        print("\n== %s 长度 %d ==" % (n, len(s)))
        for pat in (r"<a:chOff[^>]*>", r"<a:chExt[^>]*>", r'<a:prstGeom prst="[^"]*"',
                    r'<p:transition[^>]*>', r"<p:animMotion[^>]*>", r'<p:cTn[^>]*presetID="[^"]*"[^>]*>',
                    r'<a:videoFile[^>]*>', r"<p:video[^>]*>", r'<p:audio[^>]*>',
                    r'<p:cMediaNode[^>]*>', r'<a:hlinkClick[^>]*>', r'<p14:trim[^>]*>',
                    r'<a:off [^>]*>', r'<a:ext [^>]*>', r'<p:cond [^>]*>', r'<a:t>[^<]*</a:t>',
                    r"<p:custDataLst>", r'<a:blip r:embed="[^"]*"'):
            hits = re.findall(pat, s)
            if hits:
                print("  %-28s %s" % (pat[:28], hits[:10]))
