# -*- coding: utf-8 -*-
"""复现并验证：任务目录被改名（加“07-PPT”前缀）后成绩能否回到名单表格。

模拟场景：学生端评分程序里写的任务名是“湿地候鸟家园（上机任务）12.21”，
教师端目录被改名为“07-PPT湿地候鸟家园（上机任务）12.21”，下拉框用目录名。
"""
import json
import shutil
import sys
import tempfile
from pathlib import Path

CORE_ROOT = Path(r"F:\2026.09事物\教学\AI生成期末模拟卷")
sys.path.insert(0, str(CORE_ROOT))
import score_core  # noqa

tmp = Path(tempfile.mkdtemp(prefix="alias_"))
task_dir = tmp / "07-PPT湿地候鸟家园（上机任务）12.21"
task_dir.mkdir()
(task_dir / "任务要求及分值-new.txt").write_text("示例要求", encoding="utf-8")
(tmp / "score_data").mkdir()

score_core.ROOT = tmp
score_core.DATA_DIR = tmp / "score_data"
score_core.TEACHER_STATE_FILE = score_core.DATA_DIR / "teacher_state.json"

print("发现的任务：", score_core.discover_tasks())
print("归一化：", score_core.norm_task_name("07-PPT湿地候鸟家园（上机任务）12.21"))
print("对齐结果：", score_core.resolve_task_name("湿地候鸟家园（上机任务）12.21"))

st = score_core.TeacherState()
st.reset_for_new_roster("面点261学生名单.txt", [
    {"序号": "1", "姓名": "包蕊宁"}, {"序号": "2", "姓名": "葛依依"}])

# 学生端上报：任务名没有“07-PPT”前缀
st.event({"type": "login", "task": "湿地候鸟家园（上机任务）12.21", "sid": "2", "name": "葛依依"}, "10.3.25.19")
st.event({"type": "score", "task": "湿地候鸟家园（上机任务）12.21", "sid": "2", "name": "葛依依",
          "score": 40, "total": 100, "item": "二①·母版背景纹理填充（5分） 5.0/5",
          "source": "学生端单项"}, "10.3.25.19")

print("成绩写入的任务键：", list(st.scores.keys()))
snap = st.snapshot(score_core.discover_tasks(), "07-PPT湿地候鸟家园（上机任务）12.21")
for row in snap["rows"]:
    print("  行：", row["序号"], row["姓名"], "得分=", row["score"] or "—")
print("快照字段：", [k for k in snap.keys() if k != "rows"])
print("在线人数：", snap.get("online"), "| 未满分：", snap.get("unfull"), "| 已满分：", snap.get("full_count"))

# 反向：学生端上报带前缀，教师端目录没前缀
print("\n反向场景：")
print("对齐结果：", score_core.resolve_task_name("07-PPT某任务", ["某任务"]))

# 老数据（已经错存到另一个键）也要能读出来
st.scores["湿地候鸟家园（上机任务）12.21"] = st.scores.pop("07-PPT湿地候鸟家园（上机任务）12.21")
snap2 = st.snapshot(score_core.discover_tasks(), "07-PPT湿地候鸟家园（上机任务）12.21")
print("旧数据兼容：", [(r["序号"], r["姓名"], r["score"]) for r in snap2["rows"]])
shutil.rmtree(tmp, ignore_errors=True)
