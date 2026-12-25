# -*- coding: utf-8 -*-
"""端到端验证“学生端自动发现教师端”：本机起大屏服务，再用学生端客户端自动找。

注意：数据目录已沙箱化，不会碰真实 teacher_state.json。
"""
import sys
import tempfile
import threading
import time
from http.server import ThreadingHTTPServer
from pathlib import Path

CORE = Path(r"F:\2026.09事物\教学\AI生成期末模拟卷")
sys.path.insert(0, str(CORE))
import score_core as s  # noqa

tmp = Path(tempfile.mkdtemp(prefix="disc_"))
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
print("大屏已在", s.HTTP_PORT, "端口启动；本机IP", s.local_lan_ip())

print("== 1) 不带任何配置直接 discover() ==")
c = s.TeacherClient()
t0 = time.time()
addr = c.discover(timeout=1.6, scan=True)
print("   找到：", addr, f"（耗时 {time.time()-t0:.1f}s）")

print("== 2) 只发 UDP 广播（不扫描）==")
s.ADDR_FILE.unlink(missing_ok=True)
c2 = s.TeacherClient()
t0 = time.time()
addr2 = c2._broadcast(1.6)
print("   广播找到：", addr2, f"（耗时 {time.time()-t0:.1f}s）")

print("== 3) 后台自动发现线程是否会把地址写进配置 ==")
s.ADDR_FILE.unlink(missing_ok=True)
c3 = s.TeacherClient()
threading.Thread(target=c3.auto_discover_loop, daemon=True).start()
for _ in range(20):
    if c3.addr:
        break
    time.sleep(0.5)
print("   自动发现结果：", c3.addr, "| 配置已保存：", s.ADDR_FILE.exists())

stop.set()
server.shutdown()
