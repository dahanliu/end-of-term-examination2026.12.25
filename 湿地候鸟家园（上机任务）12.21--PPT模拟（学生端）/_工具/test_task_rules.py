# -*- coding: utf-8 -*-
"""教师端“任务匹配”自测：模拟学生端上报不同任务名，验证成绩能否落到正确的任务里。

用法（在本文件所在目录执行）：
    python test_task_rules.py
"""
import json
import sys
import tempfile
import threading
import urllib.request
from http.server import ThreadingHTTPServer
from pathlib import Path

BASE = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(BASE))

import score_core as sc  # noqa: E402

TMP = Path(tempfile.mkdtemp(prefix="rules_test_"))
sc.DATA_DIR = TMP
sc.TEACHER_STATE_FILE = TMP / "teacher_state.json"
sc.TASK_RULES_FILE = TMP / "task_rules.json"
sc.ADDR_FILE = TMP / "teacher_addr.txt"
sc.PENDING_FILE = TMP / "pending_events.json"

TEACHER_TASK = "湿地候鸟家园（上机任务）12.21--PPT模拟（学生端）"
STUDENT_RAW = "湿地候鸟家园（上机任务）"
OTHER_RAW = "01图文排版"

# 测试时把“教师端自动发现的任务目录”固定成真实目录名，不依赖当前磁盘结构
sc._discover_tasks_cached = lambda ttl=10.0: [TEACHER_TASK]

ROSTER = [
    {"序号": "01", "姓名": "张三"},
    {"序号": "02", "姓名": "李四"},
    {"序号": "03", "姓名": "王五"},
]

FAIL = []


def check(cond, msg):
    print(("  [OK]   " if cond else "  [FAIL] ") + msg)
    if not cond:
        FAIL.append(msg)


def tasks_of(state):
    return state.task_list()


def score_event(state, sid, name, task, score):
    return state.event({"type": "score", "task": task, "sid": sid, "name": name,
                        "score": score, "total": 100, "item": "测试项 5/5",
                        "time": "2026-12-22 09:00:00"}, "10.0.0.9")


def row_of(snap, sid):
    return next((r for r in snap["rows"] if r["序号"] == sid), {})


def main():
    print("== 1. 名单 + 学生端上报（任务名被改短）")
    state = sc.TeacherState()
    state.reset_for_new_roster("茶艺261.txt", ROSTER)
    score_event(state, "01", "张三", STUDENT_RAW, 88)
    snap = state.snapshot(tasks_of(state), TEACHER_TASK)
    check(row_of(snap, "01").get("score") == 88, "上报名短短版也能自动归入教师任务，成绩 88 可见")
    check(snap["raw_tasks"][0]["source"] in ("auto",), "汇总里标记为“自动匹配”")

    print("== 2. 完全不同名的任务（01图文排版）默认不归入本任务")
    score_event(state, "02", "李四", OTHER_RAW, 60)
    snap = state.snapshot(tasks_of(state), TEACHER_TASK)
    check(row_of(snap, "02").get("score") == "", "李四在主任务下仍无成绩（未误归类）")
    raw2 = next(x for x in snap["raw_tasks"] if x["name"] == OTHER_RAW)
    check(raw2["source"] == "none", "汇总里标记为“未匹配”，等待老师指定")

    print("== 3. 老师新增任务名 01图文排版，成绩应归到新任务")
    with state.lock:
        state.extra_tasks.append(OTHER_RAW)
        state.save_rules()
    snap = state.snapshot(tasks_of(state), OTHER_RAW)
    check(row_of(snap, "02").get("score") == 60, "新任务 01图文排版 下能看到李四 60 分")
    snap_main = state.snapshot(tasks_of(state), TEACHER_TASK)
    check(row_of(snap_main, "02").get("score") == "", "主任务下依然没有李四的成绩")

    print("== 4. 老师手动规则优先：把短名指到 01图文排版")
    with state.lock:
        state.rules = {STUDENT_RAW: OTHER_RAW}
        state.save_rules()
    snap = state.snapshot(tasks_of(state), OTHER_RAW)
    check(row_of(snap, "01").get("score") == 88, "规则生效：张三 88 分归入 01图文排版")
    snap_main = state.snapshot(tasks_of(state), TEACHER_TASK)
    check(row_of(snap_main, "01").get("score") == "", "主任务下张三不再出现成绩")

    print("== 5. 清空成绩不影响规则；重启后规则仍在")
    state.reset_for_new_roster("茶艺261.txt", ROSTER)
    state2 = sc.TeacherState()
    check(state2.rules == {STUDENT_RAW: OTHER_RAW}, "规则已写入 task_rules.json 并可重新载入")
    check(OTHER_RAW in state2.extra_tasks, "新增任务名同样持久化")

    print("== 6. HTTP 接口（/api/rules、/api/rules/save、/api/tasks/add）")
    handler = sc.bind_handler(sc.TeacherHandler, state=state2)
    server = ThreadingHTTPServer(("127.0.0.1", 0), handler)
    port = server.server_address[1]
    threading.Thread(target=server.serve_forever, daemon=True).start()
    base = "http://127.0.0.1:%d" % port

    def get(path):
        with urllib.request.urlopen(base + path, timeout=5) as r:
            return json.loads(r.read().decode("utf-8"))

    def post(path, body):
        req = urllib.request.Request(base + path, data=json.dumps(body).encode("utf-8"),
                                     headers={"Content-Type": "application/json"})
        with urllib.request.urlopen(req, timeout=5) as r:
            return json.loads(r.read().decode("utf-8"))

    d = get("/api/rules")
    check(d.get("ok") is True and isinstance(d.get("raw_tasks"), list), "GET /api/rules 返回任务汇总")

    # 通过 HTTP 走一遍学生端上报（真实路径），再核对汇总与成绩
    d = post("/api/event", {"type": "score", "task": STUDENT_RAW, "sid": "03", "name": "王五",
                            "score": 77, "total": 100, "item": "测试项 5/5",
                            "time": "2026-12-22 10:00:00"})
    check(d.get("ok") is True, "POST /api/event 上报成绩成功")

    d = get("/api/rules")
    check(any(x["name"] == STUDENT_RAW for x in d["raw_tasks"]), "汇总里含学生端上报名")

    d = post("/api/rules/save", {"rules": {STUDENT_RAW: TEACHER_TASK}, "extra_tasks": [OTHER_RAW]})
    check(d.get("ok") is True and d["rules"] == {STUDENT_RAW: TEACHER_TASK}, "保存规则成功")
    check(d.get("raw_tasks"), "保存后回传最新汇总")

    d = post("/api/tasks/add", {"name": "06-测试新任务"})
    check(d.get("ok") is True and "06-测试新任务" in d["tasks"], "新增任务出现在任务列表")

    d = post("/api/tasks/remove", {"name": "06-测试新任务"})
    check(d.get("ok") is True and "06-测试新任务" not in d["tasks"], "删除新增任务成功")

    st = get("/api/state?task=" + urllib.parse.quote(TEACHER_TASK))
    check(any(x["name"] == STUDENT_RAW for x in st.get("raw_tasks", [])), "/api/state 也带任务汇总")
    check(STUDENT_RAW in st.get("rules", {}), "/api/state 带当前规则")
    server.shutdown()

    print()
    if FAIL:
        print("测试失败 %d 项：" % len(FAIL))
        for f in FAIL:
            print("  -", f)
        return 1
    print("全部通过。临时数据目录：", TMP)
    return 0


if __name__ == "__main__":
    import urllib.parse  # noqa: F401  (供 quote 使用)
    sys.exit(main())
