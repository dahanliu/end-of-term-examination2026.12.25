# -*- coding: utf-8 -*-
"""敏感度测试：在临时目录生成若干“被打坏”的副本，检查各检查项是否按预期扣分。"""
import importlib.util
import re
import shutil
import sys
import zipfile
from pathlib import Path

TASK_DIR = Path(r"F:\2026.09事物\教学\AI生成期末模拟卷\湿地候鸟家园（上机任务）12.21")
sys.path.insert(0, str(TASK_DIR.parent))
from score_core import Ctx, safe_check  # noqa

spec = importlib.util.spec_from_file_location("grader", str(TASK_DIR / "湿地候鸟家园评分程序.py"))
grader = importlib.util.module_from_spec(spec)
sys.modules["grader"] = grader
spec.loader.exec_module(grader)

SRC = TASK_DIR / "湿地候鸟家园（参考答案）1221.pptx"
TMP = TASK_DIR / "_工具" / "_tmp"
TMP.mkdir(parents=True, exist_ok=True)
NAME = "01张三（湿地候鸟）.pptx"


def rewrite(src, dst, fn):
    with zipfile.ZipFile(src) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in items:
            new = fn(info.filename, data)
            if new is None:
                continue
            z.writestr(info, new)


def drop_re(pattern, targets=("ppt/slides/", "ppt/slideLayouts/")):
    def fn(name, data):
        if not any(name.startswith(t) for t in targets):
            return data
        s = data.decode("utf-8")
        return re.sub(pattern, "", s, flags=re.S).encode("utf-8")
    return fn


def score(path):
    ctx = Ctx(path, TASK_DIR, NAME)
    total, rows = 0.0, []
    for c in grader.TASK["checks"]:
        r = ctx.missing_result(c["max"], c["title"]) if ctx.error else \
            safe_check(c["func"], ctx, c["max"], c["title"])
        total += r["score"]
        rows.append((c["key"], r["score"], c["max"], r["feedback"][:60]))
    return round(total, 1), rows


def show(title, path):
    total, rows = score(path)
    print("\n### %s -> 总分 %.1f" % (title, total))
    for k, s, m, fb in rows:
        print("    %-4s %5.1f/%-3d %s" % (k, s, m, "" if s >= m - 0.05 else fb))
    return total


base = TMP / "99基准（湿地候鸟）.pptx"
shutil.copy(SRC, base)
show("原样（仅改名）", TMP / NAME)
print("（基准文件：%s）" % base.name)

v = TMP / NAME
rewrite(base, v, drop_re(r"<p:transition[^>]*>.*?</p:transition>|<p:transition[^>]*/>"))
show("删掉所有切换", v)

rewrite(base, v, drop_re(r"<p:timing>.*?</p:timing>"))
show("删掉所有动画timing", v)

rewrite(base, v, drop_re(r'name="末尾2"') or (lambda n, d: d))
show("版式改名（保留）", v)


def rename_layout(name, data):
    if not name.startswith("ppt/slideLayouts/slideLayout12"):
        return data
    return data.decode("utf-8").replace('name="末尾2"', 'name="末尾X"').encode("utf-8")


rewrite(base, v, rename_layout)
show("末尾2 改名为 末尾X", v)


def strip_slide3_pics(name, data):
    if name != "ppt/slides/slide3.xml":
        return data
    s = data.decode("utf-8")
    s = re.sub(r"<p:grpSp>.*?</p:grpSp>", "", s, flags=re.S)
    return s.encode("utf-8")


rewrite(base, v, strip_slide3_pics)
show("删掉第3张的组合图片", v)


def kill_audio(name, data):
    if name != "ppt/slides/slide1.xml":
        return data
    s = data.decode("utf-8")
    s = re.sub(r"<p:audio>.*?</p:audio>", "", s, flags=re.S)
    s = s.replace("<p14:trim end=\"35232.000000\"/>", "")
    return s.encode("utf-8")


rewrite(base, v, kill_audio)
show("删掉背景音乐与截取", v)


def not_pptx():
    p = TMP / "01张三（湿地候鸟）.ppt"
    shutil.copy(base, p)
    return p


show("交 .ppt 半成品（扩展名）", not_pptx())
print("\n临时文件目录：", TMP)
