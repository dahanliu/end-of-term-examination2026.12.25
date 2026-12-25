# -*- coding: utf-8 -*-
"""在独立进程里启动大屏（数据目录沙箱化），用于验证学生端自动发现。"""
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, r"F:\2026.09事物\教学\AI生成期末模拟卷")
import score_core as s  # noqa

tmp = Path(tempfile.mkdtemp(prefix="teacher_"))
s.DATA_DIR = tmp
s.TEACHER_STATE_FILE = tmp / "t.json"
s.PENDING_FILE = tmp / "p.json"
s.ADDR_FILE = tmp / "a.txt"
print("沙箱数据目录：", tmp, flush=True)
s.run_teacher_app()
