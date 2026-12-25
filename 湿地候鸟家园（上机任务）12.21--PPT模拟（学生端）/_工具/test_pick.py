# -*- coding: utf-8 -*-
"""验证“打开作答文档”改为学生自己选文件后的逻辑。"""
import sys
from pathlib import Path

ROOT = Path(r"F:\2026.09事物\教学\AI生成期末模拟卷")
TASK_DIR = ROOT / "湿地候鸟家园（上机任务）12.21"
sys.path.insert(0, str(ROOT))
import score_core  # noqa

cfg = score_core.load_task_config("湿地候鸟家园（上机任务）12.21")
print("manual_pick 开关：", cfg.get("manual_pick"))

app = score_core.StudentApp(cfg)
app.set_identity("09", "测试")

# 1) 默认文件名不存在 + 未选文件 → 批改应提示先选文件（不再自动挑选）
print("need_pick（未选文件、默认文件不存在）：", app.need_pick())
r = app.grade_all()
print("grade_all 返回：", r.get("error", "（未拦下）"))

# 2) 目录里有别的候选文件时，auto_pick_doc 也不应自动切换
print("auto_pick_doc 返回：", app.auto_pick_doc())

# 3) 选一个不在工作目录的 pptx → 应被拒绝
outside = ROOT / "参考资料等" / "07-6.3探秘海洋（基础版）" / "score_core.py"
ok, msg = app.set_doc(outside)
print("set_doc（目录外）：", ok, msg)

# 4) 选工作目录内的参考答案 → 应接受并置为评分对象
ok, msg = app.set_doc(str(TASK_DIR / "湿地候鸟家园（参考答案）1221.pptx"))
print("set_doc（目录内）：", ok, msg)
print("need_pick（已选文件）：", app.need_pick())
app.grade_all()
print("一键批改总分：", round(sum(x["score"] for x in app.results.values()), 1))

# 5) 页面文字检查
html = score_core._FALLBACK_WEB["学生端.html"]
print("按钮文字固定：", "$('openDoc').textContent='打开作答文档'" in html)
print("仍有旧的文件名改写逻辑：", "textContent='打开'+(S.doc_file" in html)
