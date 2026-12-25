# -*- coding: utf-8 -*-
"""验证学生端 /api/discover、/api/teacher 接口（不启动完整学生端界面）。"""
import json
import sys
import tempfile
import threading
import time
import urllib.request
from http.server import ThreadingHTTPServer
from pathlib import Path

sys.path.insert(0, r"F:\2026.09事物\教学\AI生成期末模拟卷")
import score_core as s  # noqa

tmp = Path(tempfile.mkdtemp(prefix="api_"))
s.DATA_DIR = tmp
s.TEACHER_STATE_FILE = tmp / "t.json"
s.PENDING_FILE = tmp / "p.json"
s.ADDR_FILE = tmp / "a.txt"


class FakeApp:
    name = "湿地候鸟家园（上机任务）12.21"
    client = s.TeacherClient()

    def state(self):
        return {"teacher": self.client.addr}


handler = s.bind_handler(s.StudentHandler, app=FakeApp())
port = 8911
server = ThreadingHTTPServer(("127.0.0.1", port), handler)
threading.Thread(target=server.serve_forever, daemon=True).start()
time.sleep(0.3)


def post(path, payload):
    req = urllib.request.Request(f"http://127.0.0.1:{port}{path}",
                                 data=json.dumps(payload).encode(),
                                 headers={"Content-Type": "application/json"})
    t0 = time.time()
    with urllib.request.urlopen(req, timeout=30) as r:
        return json.loads(r.read().decode()), round(time.time() - t0, 2)


def get(path):
    t0 = time.time()
    with urllib.request.urlopen(f"http://127.0.0.1:{port}{path}", timeout=30) as r:
        return json.loads(r.read().decode()), round(time.time() - t0, 2)


print("POST /api/discover（未启动教师端）:", post("/api/discover", {}))
print("GET  /api/teacher （未启动教师端）:", get("/api/teacher"))
print("GET  /api/teacher（第二次，页面轮询）:", get("/api/teacher"))
server.shutdown()

