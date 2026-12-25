# -*- coding: utf-8 -*-
"""验证：① 序号不再被用来“认出”别的学生；② 广播地址/扫描候选覆盖相邻网段。"""
import sys
import tempfile
from pathlib import Path

CORE = Path(r"F:\2026.09事物\教学\AI生成期末模拟卷")
sys.path.insert(0, str(CORE))
import score_core as s  # noqa

tmp = Path(tempfile.mkdtemp(prefix="attr_"))
s.DATA_DIR = tmp
s.TEACHER_STATE_FILE = tmp / "t.json"
s.PENDING_FILE = tmp / "p.json"
s.ADDR_FILE = tmp / "a.txt"

st = s.TeacherState()
st.reset_for_new_roster("面点261", [{"序号": "1", "姓名": "包蕊宁"},
                                  {"序号": "2", "姓名": "葛依依"},
                                  {"序号": "7", "姓名": "来诗媛"}])

print("== 场景1：序号01但姓名写“张三”（测试脚本/写错姓名）==")
st.event({"type": "score", "task": "湿地候鸟家园（上机任务）12.21", "sid": "01",
          "name": "张三", "score": 100, "total": 100}, "10.3.24.53")
print("   成绩键：", list(st.scores.get("湿地候鸟家园（上机任务）12.21", {}).keys()))
snap = st.snapshot(s.discover_tasks(), "湿地候鸟家园（上机任务）12.21")
print("   表格：", [(r["序号"], r["姓名"], r["score"] or "—") for r in snap["rows"]])

print("== 场景2：序号2 + 姓名正确（葛依依）==")
st.event({"type": "score", "task": "湿地候鸟家园（上机任务）12.21", "sid": "02",
          "name": "葛依依", "score": 30, "total": 100}, "10.3.25.19")
snap = st.snapshot(s.discover_tasks(), "湿地候鸟家园（上机任务）12.21")
print("   表格：", [(r["序号"], r["姓名"], r["score"] or "—") for r in snap["rows"]])

print("== 场景3：只填了序号（无姓名）==")
st.event({"type": "score", "task": "湿地候鸟家园（上机任务）12.21", "sid": "7",
          "name": "", "score": 0, "total": 100}, "10.3.25.20")
print("   （姓名为空会被 service 直接拒绝，库内键不变）")
print("   成绩键：", list(st.scores.get("湿地候鸟家园（上机任务）12.21", {}).keys()))

print("\n本机网卡：", s.lan_interfaces())
print("广播地址：", s.broadcast_addresses())
client = s.TeacherClient()
cands = client._lan_candidates()
print("扫描候选数：", len(cands), "| 前5：", cands[:5])
print("是否覆盖相邻网段 10.3.24.x：", any(c.startswith("10.3.24.") for c in cands))
