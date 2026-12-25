# -*- coding: utf-8 -*-
import zipfile, re
z = zipfile.ZipFile(r'F:\2026.09事物\教学\AI生成期末模拟卷\湿地候鸟家园（上机任务）\湿地候鸟家园（参考答案）.pptx')
for n in [2, 3, 4, 5]:
    x = z.read("ppt/slides/slide%d.xml" % n).decode("utf-8")
    for m in re.finditer(r'<p:cNvPr id="(\d+)"[^>]*>(.*?)</p:cNvPr>', x):
        hl = re.search(r'hlinkClick r:id="(rId\d+)"', m.group(2))
        if hl:
            print("slide%d 形状%s -> %s" % (n, m.group(1), hl.group(1)))
mx = z.read("ppt/slideMasters/slideMaster1.xml").decode("utf-8")
print("母版背景纯色:", "srgbClr val=\"EAF3EC\"" in mx)
print("母版标题字体微软雅黑:", "微软雅黑" in mx)
