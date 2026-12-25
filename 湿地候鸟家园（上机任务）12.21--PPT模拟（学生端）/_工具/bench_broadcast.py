# -*- coding: utf-8 -*-
"""单独测 _broadcast 的耗时与收到内容（跨进程教师端）。"""
import socket
import sys
import tempfile
import time
from pathlib import Path

sys.path.insert(0, r"F:\2026.09事物\教学\AI生成期末模拟卷")
import score_core as s  # noqa

tmp = Path(tempfile.mkdtemp(prefix="stu2_"))
s.DATA_DIR = tmp
s.ADDR_FILE = tmp / "a.txt"

# 裸 socket 观察应答
sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
sock.setsockopt(socket.SOL_SOCKET, socket.SO_BROADCAST, 1)
sock.settimeout(2.0)
print("广播地址：", s.broadcast_addresses())
t0 = time.time()
for tgt in s.broadcast_addresses():
    sock.sendto(s.MAGIC_ASK, (tgt, s.UDP_PORT))
try:
    data, peer = sock.recvfrom(1024)
    print("收到应答：", data, "from", peer, f"{time.time()-t0:.2f}s")
except Exception as e:
    print("没收到应答：", e, f"{time.time()-t0:.2f}s")
sock.close()

c = s.TeacherClient()
t0 = time.time()
print("_broadcast ->", c._broadcast(2.2), f"{time.time()-t0:.2f}s")
t0 = time.time()
print("ping ->", c.ping("10.3.24.53:8899"), f"{time.time()-t0:.2f}s")
