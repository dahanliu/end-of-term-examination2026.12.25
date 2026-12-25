# -*- coding: utf-8 -*-
import re, sys
p = r"F:\2026.09事物\教学\AI生成期末模拟卷\参考资料等\score_core.py"
src = open(p, encoding="utf-8").read()
print("总行数", src.count("\n"))
print("=== 顶层函数与类 ===")
for m in re.finditer(r"^(?:def |class )(\w+)", src, re.M):
    print(m.group(0))
print("=== 关键字命中 ===")
for kw in ["transition", "timing", "anim", "audio", "video", "hyperlink", "hlink",
           "layout", "master", "texfill", "pattFill", "blipFill", "action", "sldjump",
           "wind", "chime", "sound"]:
    print(kw, src.lower().count(kw.lower()))
