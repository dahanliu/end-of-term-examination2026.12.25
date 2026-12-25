# -*- coding: utf-8 -*-
"""修复被测试脚本覆盖的教师端数据文件。

背景：测试脚本误用真实 TEACHER_STATE_FILE，14:15 把 score_data\teacher_state.json
覆盖成了“张三/李四/王五”三个假人。这里：
1) 把被污染的文件另存为 teacher_state.污染备份.json；
2) 用真实名单文件 面点261学生名单.txt 重建 roster（34 人），成绩留空；
3) 清掉测试脚本产生的 pending_events.json。
"""
import shutil
import sys
from pathlib import Path

ROOT = Path(r"F:\2026.09事物\教学\AI生成期末模拟卷")
ROSTER_TXT = Path(r"F:\2026.09事物\教学\《信息技术》\公共名单等资料\面点261学生名单.txt")
sys.path.insert(0, str(ROOT))
import score_core as s  # noqa

data = ROOT / "score_data"
state_file = data / "teacher_state.json"
bak = data / "teacher_state.污染备份.json"

if state_file.exists():
    shutil.copy2(state_file, bak)
    print("已备份被污染的文件 ->", bak.name)

raw = ROSTER_TXT.read_bytes()
rows = s.parse_roster(ROSTER_TXT.name, raw)
print("名单人数：", len(rows), "| 前3：", rows[:3])

payload = {
    "roster_file": ROSTER_TXT.name,
    "roster": rows,
    "scores": {},
    "online": {},
    "events": [],
    "batch_reports": {},
    "last_score_task": "",
    "saved_at": "2026-12-21 15:00:00",
}
state_file.write_text(__import__("json").dumps(payload, ensure_ascii=False, indent=1),
                      encoding="utf-8")
print("已重建 teacher_state.json（名单已就位，成绩为空，等学生重新提交或批量批改）")

pending = data / "pending_events.json"
if pending.exists():
    pending.unlink()
    print("已删除测试脚本产生的 pending_events.json")

# 复核：能正常加载
st = s.TeacherState()
print("复核：名单", len(st.roster), "人，任务数", len(st.scores))
