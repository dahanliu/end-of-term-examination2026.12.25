# -*- coding: utf-8 -*-
"""测试沙箱：把 score_core 的数据目录指到临时目录，并切断向真实教师端的上报。

用法（必须在 score_core 导入之后、创建 StudentApp/TeacherState 之前调用）：
    import sandbox; sandbox.apply()
"""
import tempfile
from pathlib import Path

ACTIVE = {"dir": None, "posts": []}


def apply(score_core, keep_root=True):
    tmp = Path(tempfile.mkdtemp(prefix="sandbox_"))
    ACTIVATE = {
        "dir": tmp,
    }
    score_core.DATA_DIR = tmp
    score_core.TEACHER_STATE_FILE = tmp / "teacher_state.json"
    score_core.PENDING_FILE = tmp / "pending_events.json"
    score_core.ADDR_FILE = tmp / "teacher_addr.txt"
    # 任务匹配规则文件也是模块级常量，不改会写脏老师真实的规则配置
    score_core.TASK_RULES_FILE = tmp / "task_rules.json"
    score_core.IDENTITY_FILE = tmp / "student_identity.json"
    # 绝不把测试成绩发到正在运行的教师端
    score_core.TeacherClient.post_event = lambda self, p: (ACTIVE["posts"].append(p), False)[1]
    score_core.TeacherClient.ping = lambda self, a, timeout=1.0: False
    score_core.TeacherClient.discover = lambda self, timeout=1.6, scan=True: None
    ACTIVATE.update(ACTIVE)
    ACTIVE.update(ACTIVATE)
    print("   [沙箱] 数据目录：", tmp)
    return tmp
