# -*- coding: utf-8 -*-
"""拆解 discover() 各步骤耗时。"""
import sys
import tempfile
import threading
import time
from http.server import ThreadingHTTPServer
from pathlib import Path

sys.path.insert(0, r"F:\2026.09事物\教学\AI生成期末模拟卷")
import score_core as s  # noqa

tmp = Path(tempfile.mkdtemp(prefix="d2_"))
s.DATA_DIR = tmp
s.TEACHER_STATE_FILE = tmp / "t.json"
s.PENDING_FILE = tmp / "p.json"
s.ADDR_FILE = tmp / "a.txt"

state = s.TeacherState()
handler = s.bind_handler(s.TeacherHandler, state=state)
server = ThreadingHTTPServer(("0.0.0.0", s.HTTP_PORT), handler)
stop = threading.Event()
threading.Thread(target=server.serve_forever, daemon=True).start()
threading.Thread(target=s.udp_announce, args=(stop,), daemon=True).start()
time.sleep(0.6)

c = s.TeacherClient()
t0 = time.time(); ip = s.local_lan_ip(); print("local_lan_ip", round(time.time()-t0, 2))
t0 = time.time(); print("broadcast_addresses", s.broadcast_addresses(), round(time.time()-t0, 2))
t0 = time.time(); b = c._broadcast(1.6); print("broadcast ->", b, round(time.time()-t0, 2))
t0 = time.time(); sc = c._tcp_scan(); print("scan ->", sc, round(time.time()-t0, 2))
print("ping teacher:", c.ping("10.3.24.53:8899"))
stop.set()
server.shutdown()
