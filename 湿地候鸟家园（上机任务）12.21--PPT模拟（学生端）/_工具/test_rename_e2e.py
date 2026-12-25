# -*- coding: utf-8 -*-
"""端到端验证：把任务目录改成带“07-PPT”前缀的名字，教师端下拉、载入、批改、表内分数是否都对。"""
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

SRC = Path(r"F:\2026.09事物\教学\AI生成期末模拟卷")
TASK = SRC / "湿地候鸟家园（上机任务）12.21"

tmp = Path(tempfile.mkdtemp(prefix="e2e_"))
(new_task := tmp / "07-PPT湿地候鸟家园（上机任务）12.21").mkdir()
for f in ("湿地候鸟家园评分程序.py", "湿地候鸟家园（参考答案）1221.pptx",
          "任务要求及分值-new.txt"):
    shutil.copy2(TASK / f, new_task / f)
shutil.copy2(SRC / "score_core.py", tmp / "score_core.py")
(tmp / "score_data").mkdir()

code = r'''
import json, sys
from pathlib import Path
sys.path.insert(0, r"%(root)s")
import score_core as s
print("ROOT:", s.ROOT.name)
print("发现任务:", s.discover_tasks())
cfg = s.load_task_config("07-PPT湿地候鸟家园（上机任务）12.21")
print("载入任务:", cfg["name"], "| 检查项:", len(cfg["checks"]), "| 满分:", sum(c["max"] for c in cfg["checks"]))
st = s.TeacherState()
st.reset_for_new_roster("名单.txt", [{"序号": "2", "姓名": "葛依依"}])
# 学生端按“评分程序里的显示名”上报（模拟旧版学生端）
st.event({"type":"login","task":"湿地候鸟家园（上机任务）12.21","sid":"2","name":"葛依依"},"10.0.0.5")
st.event({"type":"score","task":"湿地候鸟家园（上机任务）12.21","sid":"2","name":"葛依依",
          "score":40,"total":100,"item":"二① 5/5"},"10.0.0.5")
snap = st.snapshot(s.discover_tasks(), "07-PPT湿地候鸟家园（上机任务）12.21")
print("表内:", [(r["序号"], r["姓名"], r["score"]) for r in snap["rows"]])
print("在线:", snap["online"], "| 未满分:", snap["unfull"], "| 最新评分任务:", snap["last_score_task"])
# 批量批改（对参考答案，应 100 分）
rep = s.grade_folder(st, r"%(task)s", "07-PPT湿地候鸟家园（上机任务）12.21")
print("批量批改 matched:", [(m["file"], m["score"]) for m in rep["matched"]])
''' % {"root": str(tmp), "task": str(new_task)}
r = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, encoding="utf-8")
print(r.stdout)
if r.returncode:
    print("STDERR:", r.stderr[-1500:])
shutil.rmtree(tmp, ignore_errors=True)
