# -*- coding: utf-8 -*-
import re
p = r"F:\2026.09事物\教学\AI生成期末模拟卷\参考资料等\07-6.3探秘海洋（基础版）\score_core.py"
src = open(p, encoding="utf-8").read()
print("总行数", src.count("\n"))
for kw in ["transition","timing","anim","audio","video","hyperlink","hlink","pattFill","blipFill","sldjump","sldLayout","sldMaster","grpSp","cNvPr","txBody"]:
    print(kw, src.count(kw))
print("--- PptShape 正文 ---")
i = src.index("class PptShape")
print(src[i:i+2600])
