# -*- coding: utf-8 -*-
"""测量 TCP 扫描耗时，用来定扫描预算。"""
import sys
import time
from pathlib import Path

sys.path.insert(0, r"F:\2026.09事物\教学\AI生成期末模拟卷")
import score_core as s  # noqa
from concurrent.futures import ThreadPoolExecutor, as_completed

ip = s.local_lan_ip()
o = ip.split(".")
base = ".".join(o[:3])
one = [f"{base}.{h}:8899" for h in range(1, 255)]
three = [f"{o[0]}.{o[1]}.{int(o[2])+d}.{h}:8899" for d in (-1, 0, 1) for h in range(1, 255)]


def scan(cands, timeout, workers):
    t0 = time.time()

    def probe(a):
        try:
            s.http_get(f"http://{a}/api/ping", timeout=timeout)
            return a
        except Exception:
            return None
    with ThreadPoolExecutor(max_workers=workers) as pool:
        for fut in as_completed([pool.submit(probe, a) for a in cands]):
            if fut.result():
                break
    return time.time() - t0


print("单网段 254 个 @0.35s/128并发：", round(scan(one, 0.35, 128), 2), "秒")
print("三个网段 762 个 @0.35s/128并发：", round(scan(three, 0.35, 128), 2), "秒")
print("三个网段 762 个 @0.25s/256并发：", round(scan(three, 0.25, 256), 2), "秒")
