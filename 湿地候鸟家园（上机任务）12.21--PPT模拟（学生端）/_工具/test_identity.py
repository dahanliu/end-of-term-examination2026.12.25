# -*- coding: utf-8 -*-
"""验证：先填序号姓名再选文件时不清空身份；界面能显示当前批改文件的完整路径。"""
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

picked = TASK_DIR / "湿地候鸟家园（参考答案）1221.pptx"
score_core.choose_file_dialog = lambda *a, **k: (picked, "")
score_core.open_local_file = lambda p: (True, "已打开 %s。" % Path(p).name)

handler = score_core.bind_handler(score_core.StudentHandler, app=app)
srv = ThreadingHTTPServer(("127.0.0.1", 0), handler)
port = srv.server_address[1]
threading.Thread(target=srv.serve_forever, daemon=True).start()


def post(path, body):
    req = urllib.request.Request(f"http://127.0.0.1:{port}{path}",
                                 data=json.dumps(body).encode(), method="POST",
                                 headers={"Content-Type": "application/json"})
    return json.loads(urllib.request.urlopen(req).read().decode())


# 模拟：学生在输入框里填了序号姓名（还没点保存），就直接点“打开作答文档”
r = post("/api/open", {"file": "", "choose": True, "sid": "07", "name": "赵六"})
print("打开结果：")
print(r["message"].replace("\n", " / "))
st = r["state"]
print("状态里的序号姓名：", st["identity"])
print("doc_full：", st["doc_full"])
print("身份是否被保留：", st["identity"]["sid"] == "07" and st["identity"]["name"] == "赵六")

# 再批改一次，确认仍然评的是这个文件
r2 = post("/api/grade", {"key": "all", "sid": "07", "name": "赵六"})
print("一键批改总分：", r2["total"], "| 文件：", r2["doc_full"])

html = score_core._FALLBACK_WEB["学生端.html"]
print("页面有“当前批改的文件”行：", 'id="docpath"' in html)
print("draw 里用 doc_full 显示：", "S.doc_full" in html)
print("不再用空值覆盖输入框：", "$('sid').value=(S.identity&&S.identity.sid)||''" not in html)
srv.shutdown()
