# -*- coding: utf-8 -*-
"""评分点自测：核对本次要求调整后的分值与判定（4.② 内容文本框+标题居中、5.③ 末页去自动换片、9 视频 6 分）。

用法（在本文件所在目录执行）：
    python test_checks_align.py [半成品转换来的.pptx]
不带参数时只跑分值/判定单元测试。
"""
import importlib.util
import sys
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path

BASE = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(BASE))
import score_core as sc  # noqa: E402

spec = importlib.util.spec_from_file_location("scorer", BASE / "湿地候鸟家园评分程序.py")
scorer = importlib.util.module_from_spec(spec)
spec.loader.exec_module(scorer)

FAIL = []


def check(cond, msg):
    print(("  [OK]   " if cond else "  [FAIL] ") + msg)
    if not cond:
        FAIL.append(msg)


P = scorer.P
A = scorer.A

LAYOUT_XML = """
<p:sldLayout xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:cSld name="末尾2"><p:spTree>
    <p:sp><p:nvSpPr><p:cNvPr id="2" name="标题 1"/><p:cNvSpPr/><p:nvPr>
        <p:ph type="title"/></p:nvPr></p:nvSpPr>
      <p:txBody><a:bodyPr/><a:lstStyle/>
        <a:p><a:pPr algn="{algn}"/><a:r><a:rPr lang="zh-CN"/><a:t>单击此处编辑母版标题样式</a:t></a:r></a:p>
      </p:txBody></p:sp>
    {body}
    <p:sp><p:nvSpPr><p:cNvPr id="10" name="太阳形 9"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="182880" y="182880"/><a:ext cx="914400" cy="914400"/></a:xfrm>
        <a:prstGeom prst="sun"><a:avLst/></a:prstGeom>
        <a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></p:spPr>
      <p:txBody><a:bodyPr/><a:p/></p:txBody></p:sp>
  </p:spTree></p:cSld>
</p:sldLayout>
"""

BODY_PH = """
    <p:sp><p:nvSpPr><p:cNvPr id="3" name="内容占位符 2"/><p:cNvSpPr/><p:nvPr>
        <p:ph idx="1"/></p:nvPr></p:nvSpPr>
      <p:txBody><a:bodyPr/><a:p/></p:txBody></p:sp>
"""


def fake_layout(algn, keep_body):
    root = ET.fromstring(LAYOUT_XML.format(algn=algn, body=BODY_PH if keep_body else ""))
    phs = ["title"]
    if keep_body:
        phs.append("obj")   # 标题和内容版式里的内容占位符
    return {"part": "ppt/slideLayouts/slideLayout99.xml", "name": "末尾2",
            "type": "obj", "phs": phs, "root": root}


def c4_score(algn, keep_body):
    lay = fake_layout(algn, keep_body)
    old = scorer.find_layout
    scorer.find_layout = lambda ppt, kw: lay if kw in lay["name"] else None
    try:
        # c4 只用到 find_layout，ppt 传任意非 None 占位
        ctx = sc.Ctx.__new__(sc.Ctx)
        ctx.doc = object()
        ctx.path = Path("01张三（湿地候鸟）.pptx")
        r = scorer.c4_layout(ctx)
    finally:
        scorer.find_layout = old
    return r


def main():
    print("== 分值结构")
    total = sum(c["max"] for c in scorer.TASK["checks"])
    check(total == 100, f"各评分点分值合计 {total} 分（应为 100）")
    keys = [c["key"] for c in scorer.TASK["checks"]]
    check(len(keys) == len(set(keys)), f"评分点 key 不重复（{len(keys)} 项）")
    by_key = {c["key"]: c for c in scorer.TASK["checks"]}
    check(by_key["c6"]["max"] + by_key["c7"]["max"] + by_key["c7b"]["max"] == 12,
          "切换三小项合计 12 分（5+5+2）")
    check(by_key["c11"]["max"] == 6, "视频一项 6 分")
    check(by_key["c7b"]["max"] == 2 and "自动换片" in by_key["c7b"]["req"][0],
          "5.③“末页去掉自动换片”独立成 2 分评分点")
    check(all("（" not in c["title"] for c in scorer.TASK["checks"]),
          "评分点标题不再重复带“（N分）”，避免界面出现两遍分值")

    print("== 4.② 内容文本框 + 标题水平居中")
    r = c4_score("ctr", keep_body=False)
    msgs = " | ".join(str(m) for m in r["messages"])
    check(all(x is True for x in r["details"][:4]),
          "删掉内容文本框 + 标题居中的两项均通过：" + msgs)
    ok_score = r["score"]

    r2 = c4_score("l", keep_body=True)
    msgs2 = " | ".join(str(m) for m in r2["messages"])
    check(r2["score"] < ok_score, f"保留内容文本框且标题未居中时扣分（{ok_score} → {r2['score']}）")
    check(r2["details"][1] is False and r2["details"][3] is False,
          "两种问题都被准确指出：" + msgs2)

    print("== 5.③ 末页自动换片")
    tmp = Path(tempfile.mkdtemp(prefix="align_"))
    from pptx import Presentation
    prs = Presentation()
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    p = tmp / "测试.pptx"
    prs.save(p)

    def set_last_adv(path, adv):
        import zipfile, re
        zin = zipfile.ZipFile(path)
        parts = {n: zin.read(n) for n in zin.namelist()}
        zin.close()
        name = "ppt/slides/slide2.xml"
        txt = parts[name].decode("utf-8")
        txt = re.sub(r"<p:transition[^>]*>.*?</p:transition>|<p:transition[^>]*/>", "", txt,
                    flags=re.S)
        if adv:
            txt = txt.replace("</p:sld>",
                              '<p:transition advClick="1" advTm="%d"><p:fade/></p:transition>'
                              "</p:sld>" % adv)
        parts[name] = txt.encode("utf-8")
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for n, d in parts.items():
                z.writestr(n, d)

    set_last_adv(p, 3000)
    r3 = scorer.c7b_last_no_advance(sc.Ctx(p))
    check(r3["score"] == 0, "末页仍有自动换片 → 0 分")
    check("自动换片" in r3["messages"][0], "提示指出末页还保留自动换片")

    set_last_adv(p, 0)
    r4 = scorer.c7b_last_no_advance(sc.Ctx(p))
    check(r4["score"] == 2, "末页去掉自动换片 → 2 分")

    print("== 9 视频项（6 分，不再重复考查自动换片）")
    r5 = scorer.c11_video(sc.Ctx(p))
    check(r5["max"] == 6, "视频项满分 6")
    check(all("自动换片" not in str(m) for m in r5["messages"]),
          "视频项不再判断末页自动换片")

    if len(sys.argv) > 1:
        deck = Path(sys.argv[1])
        print(f"== 冒烟：整份文件跑完 13 个评分点（{deck.name}）")
        ctx = sc.Ctx(deck, BASE, "01张三（湿地候鸟）.pptx")
        s = 0.0
        for c in scorer.TASK["checks"]:
            r = sc.safe_check(c["func"], ctx, c["max"], c["title"])
            s += r["score"]
            print(f"   {c['title']}：{r['score']}/{r['max']}")
        check(0 <= s <= 100, f"总分 {s:.1f} 落在 0—100 之间且无异常")

    print()
    if FAIL:
        print("失败 %d 项：" % len(FAIL))
        for f in FAIL:
            print("  -", f)
        return 1
    print("全部通过。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
