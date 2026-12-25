# -*- coding: utf-8 -*-
"""排查学生端逐项批改与自检的差异。"""
import sys
from pathlib import Path

ROOT = Path(r"F:\2026.09事物\教学\AI生成期末模拟卷")
TASK_DIR = ROOT / "湿地候鸟家园（上机任务）12.21"
sys.path.insert(0, str(ROOT))
import score_core  # noqa

cfg = score_core.load_task_config("湿地候鸟家园（上机任务）12.21")
app = score_core.StudentApp(cfg)
ok = app.set_doc(str(TASK_DIR / "湿地候鸟家园（参考答案）1221.pptx"))
print("set_doc ->", ok, "| doc_path:", app.doc_path, "| err:", app.ctx().error)
app.set_identity("01", "张三")
print("identity ok:", app.valid_identity())
for c in cfg["checks"]:
    app.grade_one(c["key"])
for c in cfg["checks"]:
    r = app.results[c["key"]]
    print("%-4s %5.1f/%-3d %s" % (c["key"], r["score"], c["max"], r["feedback"][:70]))
