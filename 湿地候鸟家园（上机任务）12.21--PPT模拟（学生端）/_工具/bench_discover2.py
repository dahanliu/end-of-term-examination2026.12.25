# -*- coding: utf-8 -*-
"""定位广播地址计算为何偶发很慢。"""
import socket
import subprocess
import sys
import threading
import time
from http.server import ThreadingHTTPServer
from pathlib import Path
import tempfile

sys.path.insert(0, r"F:\2026.09事物\教学\AI生成期末模拟卷")
import score_core as s  # noqa

tmp = Path(tempfile.mkdtemp(prefix="d3_"))
s.DATA_DIR = tmp
s.TEACHER_STATE_FILE = tmp / "t.json"
s.PENDING_FILE = tmp / "p.json"
s.ADDR_FILE = tmp / "a.txt"

state = s.TeacherState()
server = ThreadingHTTPServer(("0.0.0.0", s.HTTP_PORT), s.bind_handler(s.TeacherHandler, state=state))
stop = threading.Event()
threading.Thread(target=server.serve_forever, daemon=True).start()
threading.Thread(target=s.udp_announce, args=(stop,), daemon=True).start()
time.sleep(0.6)

t0 = time.time()
print("psutil import:", end=" ")
try:
    import psutil
    print("存在")
except Exception as e:
    print("无", e)
print("import 耗时", round(time.time() - t0, 2))

for i in range(3):
    t0 = time.time()
    r = subprocess.run(["ipconfig"], capture_output=True, text=True, encoding="gbk", errors="ignore")
    print(f"ipconfig #{i}", round(time.time() - t0, 2))

for i in range(3):
    t0 = time.time()
    print(f"broadcast_addresses #{i}", s.broadcast_addresses(), round(time.time() - t0, 2))

t0 = time.time()
c = s.TeacherClient()
print("client 构造", round(time.time() - t0, 2), "| addr =", c.addr)
t0 = time.time()
print("discover ->", c.discover(), round(time.time() - t0, 2))
stop.set()
server.shutdown()
