# -*- coding: utf-8 -*-
"""用 score_core.Ppt 试读参考答案，验证几何/文字/版式可用。"""
import sys
from pathlib import Path

sys.path.insert(0, r"F:\2026.09事物\教学\AI生成期末模拟卷\参考资料等\07-6.3探秘海洋（基础版）")
from score_core import Ppt  # noqa

P = r"F:\2026.09事物\教学\AI生成期末模拟卷\湿地候鸟家园（上机任务）12.21\湿地候鸟家园（参考答案）1221.pptx"
ppt = Ppt(P)
print("页面", ppt.slide_w, ppt.slide_h, "页数", len(ppt.slides))
print("母版背景", ppt.master_bg)
print("版式列表", [ppt.layout_info(k) for k in sorted(ppt.parts) if "slideLayouts/slideLayout" in k and k.endswith(".xml")])
for s in ppt.slides:
    print("\n--- 第%d张 layout=%r type=%r" % (s.index, s.layout_name, s.layout_type))
    for sh in s.shapes:
        p = sh
        print("   %-10s id=%-6s name=%-18r ph=%-10s x=%s y=%s w=%s h=%s video=%s ratio=%s img=%s txt=%r" % (
            p.kind, p.shape_id, p.name[:18],
            (p.ph_type or "-") + "/" + (p.ph_idx or "0"),
            p.left, p.top, p.width, p.height, p.is_video,
            round(p.ratio, 3) if p.ratio else None,
            round(p.img_ratio(), 3) if p.img_ratio() else None,
            (p.text or "")[:40].replace("\n", "|")))
