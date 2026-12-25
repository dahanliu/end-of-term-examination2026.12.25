# -*- coding: utf-8 -*-
"""通过真实 HTTP 接口验证 /api/open 在手动选择模式下的三种结果。"""
import json
import sys
import threading
import urllib.request
from http.server import ThreadingHTTPServer
from pathlib import Path

ROOT = Path(r"F:\2026.09事物\教学\AI生成期末模拟卷")
TASK_DIR = ROOT / "湿地候鸟家园（上机任务）12.21"
sys.path.insert(0, str(ROOT))
import score_core  # noqa
sys.path.insert(0, str(Path(__file__).resolve().parent))
import sandbox  # noqa
sandbox.apply(score_core)   # 测试数据只写临时目录，也不向真实教师端上报

cfg = score_core.load_task_config("湿地候鸟家园（上机任务）12.21")
app = score_core.StudentApp(cfg)
app.set_identity("09", "测试")

# 用假对话框替代真实弹窗：按队列依次返回
queue = []


def fake(initial_dir, title="", expected=None, preselect=True):
    print("  对话框标题：", title, "| 初始目录：", Path(initial_dir).name, "| 预填文件名：", preselect)
    return queue.pop(0), ""


score_core.choose_file_dialog = fake
opened = []


def fake_open(p):
    opened.append(Path(p).name)
    return True, "已打开 %s。" % Path(p).name


score_core.open_local_file = fake_open

handler = score_core.bind_handler(score_core.StudentHandler, app=app)
srv = ThreadingHTTPServer(("127.0.0.1", 0), handler)
port = srv.server_address[1]
threading.Thread(target=srv.serve_forever, daemon=True).start()


def post(path, body):
    req = urllib.request.Request(f"http://127.0.0.1:{port}{path}",
                                 data=json.dumps(body).encode(), method="POST",
                                 headers={"Content-Type": "application/json"})
    return json.loads(urllib.request.urlopen(req).read().decode())


outside = ROOT / "参考资料等" / "湿地候鸟家园（上机任务）" / "湿地候鸟家园（半成品）.pptx"

print("① 选目录外的文件：")
queue.append(outside)
r = post("/api/open", {"file": "", "choose": True})
print("   ok=", r["ok"], "| 提示：", r["message"].replace("\n", " / "))
print("   评分文件是否被改动：", app.selected_doc)

print("② 选 .ppt 格式文件：")
queue.append(TASK_DIR / "湿地候鸟家园（半成品）.ppt")
r = post("/api/open", {"file": "", "choose": True})
print("   ok=", r["ok"], "| 提示：", r["message"])

print("③ 在目录内选 pptx：")
queue.append(TASK_DIR / "湿地候鸟家园（参考答案）1221.pptx")
r = post("/api/open", {"file": "", "choose": True})
print("   ok=", r["ok"], "| 提示：", r["message"])
print("   评分文件：", app.selected_doc, "| 已调用打开：", opened)

print("④ 取消选择：")
queue.append(None)
r = post("/api/open", {"file": "", "choose": True})
print("   ok=", r["ok"], "| 提示：", r["message"])
srv.shutdown()
