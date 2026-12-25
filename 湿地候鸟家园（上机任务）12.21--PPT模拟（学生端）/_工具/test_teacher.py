# -*- coding: utf-8 -*-
"""验证教师端链路：任务发现 → 载入 TASK → 批量批改 → 大屏快照；以及学生端单机批改。"""
import shutil
import sys
from pathlib import Path

ROOT = Path(r"F:\2026.09事物\教学\AI生成期末模拟卷")
TASK_DIR = ROOT / "湿地候鸟家园（上机任务）12.21"
TMP = TASK_DIR / "_工具" / "_tmp2"
if TMP.exists():
    shutil.rmtree(TMP)
TMP.mkdir(parents=True)

sys.path.insert(0, str(ROOT))
import score_core  # noqa

# —— 沙箱：所有数据写进 _tmp2，且不向真实教师端发送事件 ——
# （教训：以前这里只改了 DATA_DIR，TEACHER_STATE_FILE 还是真实路径，测试把真实班级数据覆盖了）
score_core.DATA_DIR = TMP
score_core.TEACHER_STATE_FILE = TMP / "teacher_state.json"
score_core.PENDING_FILE = TMP / "pending_events.json"
score_core.ADDR_FILE = TMP / "teacher_addr.txt"
score_core.TeacherClient.post_event = lambda self, p: False
score_core.TeacherClient.ping = lambda self, a, timeout=1.0: False
score_core.TeacherClient.discover = lambda self, timeout=1.6, scan=True: None

print("ROOT =", score_core.ROOT)
print("数据沙箱 =", score_core.TEACHER_STATE_FILE)
print("发现的任务：", score_core.discover_tasks())

cfg = score_core.load_task_config("湿地候鸟家园（上机任务）12.21")
print("任务名：", cfg["name"], " 检查项：", len(cfg["checks"]),
      " 满分：", sum(c["max"] for c in cfg["checks"]))
print("答案扩展名：", cfg["answer_ext"], " 默认文件名：", cfg["doc_file"])

# 学生端单机批改（不开服务）
app = score_core.StudentApp(cfg)
app.set_doc(str(TASK_DIR / "湿地候鸟家园（参考答案）1221.pptx"))
app.set_identity("01", "张三")
total = 0
for c in cfg["checks"]:
    app.grade_one(c["key"])
for k, r in app.results.items():
    total += r["score"]
print("学生端逐项批改合计：", round(total, 1))

# 教师端批量批改
folder = TMP / "一班"
folder.mkdir()
shutil.copy(TASK_DIR / "湿地候鸟家园（参考答案）1221.pptx", folder / "01张三（湿地候鸟）.pptx")
shutil.copy(TASK_DIR / "湿地候鸟家园（参考答案）1221.pptx", folder / "02李四（湿地候鸟）.pptx")
shutil.copy(TASK_DIR / "湿地候鸟家园（半成品）.ppt", folder / "03王五（湿地候鸟）.ppt")

score_core.DATA_DIR = TMP
state = score_core.TeacherState()
state.reset_for_new_roster("名单", [{"序号": "01", "姓名": "张三"},
                                   {"序号": "02", "姓名": "李四"},
                                   {"序号": "03", "姓名": "王五"}])
rep = score_core.grade_folder(state, folder, "湿地候鸟家园（上机任务）12.21")
print("批量批改结果：", {k: rep[k] for k in rep if k in ("graded", "count", "files", "total")} or rep)
snap = state.snapshot(score_core.discover_tasks(), "湿地候鸟家园（上机任务）12.21")
for row in snap["rows"]:
    print("   大屏行：", row["序号"], row["姓名"], row["score"], row.get("full"))
print("大屏统计：人数", snap["roster_count"], "满分", snap["full"])
