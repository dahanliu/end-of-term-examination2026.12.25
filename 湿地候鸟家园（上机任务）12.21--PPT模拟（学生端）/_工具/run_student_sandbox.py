# -*- coding: utf-8 -*-
"""独立进程里模拟学生端：不填任何 IP，直接自动发现教师端并上报一条成绩。"""
import sys
import tempfile
import time
from pathlib import Path

sys.path.insert(0, r"F:\2026.09事物\教学\AI生成期末模拟卷")
import score_core as s  # noqa

tmp = Path(tempfile.mkdtemp(prefix="stu_"))
s.DATA_DIR = tmp
s.TEACHER_STATE_FILE = tmp / "t.json"
s.PENDING_FILE = tmp / "p.json"
s.ADDR_FILE = tmp / "a.txt"

c = s.TeacherClient()
t0 = time.time()
addr = c.discover(timeout=2.2)
print(f"第一次自动发现 -> {addr}（{time.time()-t0:.1f}s）")

t0 = time.time()
addr2 = s.TeacherClient().discover(timeout=2.2)
print(f"第二次（已缓存地址）-> {addr2}（{time.time()-t0:.1f}s）")
print("上报测试事件：", c.post_event({"type": "score", "task": "湿地候鸟家园（上机任务）12.21",
                                 "sid": "2", "name": "葛依依", "score": 25, "total": 100}))
