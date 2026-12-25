# -*- coding: utf-8 -*-
from pptx import Presentation
p = Presentation(r'F:\2026.09事物\教学\AI生成期末模拟卷\湿地候鸟家园（上机任务）\湿地候鸟家园（参考答案）.pptx')
for i, s in enumerate(p.slides):
    out = []
    for sh in s.shapes:
        t = sh.text_frame.text[:20] if sh.has_text_frame else "<pic>"
        out.append((sh.shape_id, str(sh.shape_type), t))
    print(i+1, out)
