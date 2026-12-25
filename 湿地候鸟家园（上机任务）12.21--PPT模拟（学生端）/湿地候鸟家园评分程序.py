# -*- coding: utf-8 -*-
"""《湿地·候鸟的家园》PPT 上机任务 · 评分程序（满分 100 分）

评分项与「任务要求及分值-new.txt」一一对应：
    一 文件与基本操作 25（命名 5 + 插入复制删除移动 20）
    二 幻灯片母版     20（背景纹理 5 + 新建"末尾2"版式 10 + 应用版式 5）
    三 切换与动画     37（切换 12 + 对象动画 15 + 超链接与动作 10）
    四 音频           10
    五 视频            6
    六 打包            2

解析 pptx 只用 score_core 内置的 Ppt（标准库实现），学生机无需安装 python-pptx；
切换 / 动画 / 超链接 / 声音 / 音频截取 / 视频 / 母版背景等 WPS 特有写法，
由本文件内置的轻量 XML 解析完成（见文件下半部分“XML 解析工具”）。
"""
import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(DIR.parent))
from score_core import (Ctx, mk_result, safe_check, run_student_app,  # noqa: E402
                        selftest, close)

DOC = "01张三（湿地候鸟）.pptx"            # 学生应保存成的默认文件名
REF_NAME = "湿地候鸟家园（参考答案）1221.pptx"

# 评分常量 ---------------------------------------------------------------
SLIDE_W, SLIDE_H = 33.867, 19.05        # WPS 16:9 宽屏（厘米）
SIZE_TOL = 0.30                         # 尺寸容差（厘米）
POS_TOL = 0.60                          # 位置/对齐容差（厘米）
PIC_H = 7.0                             # 第4张图片统一高度
PIC_W35 = 12.50                         # 第3张图片宽度
PIC_H35 = 9.50                          # 第3张图片高度
VIDEO_W = 18.0                          # 视频宽度
TRANS_MS = 500                          # 切换速度 0.50 秒
ADV_MS = 3000                           # 自动换片 3 秒

# 文字素材（与“文字素材.txt”一致）
T1_MAIN = "湿地·候鸟的家园"
T2_CATALOG = ["目录", "湿地之美", "候鸟故事", "守护行动"]
T3_TITLE = "一、湿地之美"
T3_BODY = ["湿地是陆地与水体之间的天然纽带，水面开阔、芦苇丛生，是水鸟栖息、觅食和繁殖的家园",
           "它涵养水源、净化水质、调节气候，也为众多动植物提供了不可替代的生存环境"]
T4_TITLE = "二、候鸟故事"
T4_BODY = ["每年春秋两季，成群的候鸟沿着固定的路线南北迁徙，飞越山川与湖泊，抵达适宜的栖息地",
           "丹顶鹤、大雁等水鸟在这里停歇、觅食，再继续飞向远方，湿地成了它们旅途中重要的"]
T5_TITLE = "三、守护行动"
T5_BODY = ["不向湿地与河流丢弃垃圾", "减少塑料用品，保护栖息地",
           "参与志愿护鸟与生态宣传", "发现受伤候鸟及时联系相关部门"]
T6_TITLE = "谢谢观看"
T6_BODY = ["更多请欣赏", "中国湿地博物馆官网"]
URL = "https://www.hzxh.gov.cn/zgsdbwgxxyjy/index.html"
URL_KEY = "zgsdbwgxxyjy"                  # 超链接匹配用的关键片段


# ---------------------------------------------------------------- 通用工具
def norm(text):
    """去掉空白（含全角空格）并统一中英文标点，便于文字比对。"""
    text = re.sub(r"\s+", "", str(text or ""))
    for a, b in (("，", ","), ("。", "."), ("！", "!"), ("？", "?"), ("；", ";"),
                 ("：", ":"), ("“", '"'), ("”", '"'), ("‘", "'"), ("’", "'"),
                 ("、", ","), ("（", "("), ("）", ")"), ("—", "-"), ("－", "-")):
        text = text.replace(a, b)
    return text


def has_all(text, *chunks):
    t = norm(text)
    return all(norm(c) in t for c in chunks)


def cm(v):
    return "?" if v is None else f"{v:.2f}"


def no_doc(total):
    """打不开文件（多半是直接交了 .ppt 半成品）时的统一结果。"""
    return mk_result(total, [(False,
                              "无法打开 .pptx 文件：请先把“湿地候鸟家园（半成品）.ppt”"
                              "另存为 .pptx 再完成修改；直接交 .ppt 半成品按 0 分计")])


def page_text(slide):
    return "\n".join(s.text for s in slide.shapes if s.kind == "sp" and s.text)


def title_text(ppt, idx):
    s = ppt.slide(idx)
    return s.title_text() if s is not None else ""


def body_lines(slide, *keywords):
    """页面上的正文文字形状（优先按关键词定位）。"""
    if keywords:
        s = slide.shape_text(*keywords)
        if s is not None:
            return s
    cands = [x for x in slide.body_shapes() if x.text.strip()]
    return max(cands, key=lambda x: len(x.text)) if cands else None


def pics(slide):
    return [p for p in slide.pics() if not p.is_video]


def group_pics(slide, grp):
    """组合内部（含多层组合）的图片：score_core 不填 group.children，这里按元素祖先判断。"""
    if grp is None:
        return []
    pm = {c: p for p in slide.tree.iter() for c in p}
    out = []
    for p in slide.pics():
        node, inside = p.el, False
        while node in pm:
            node = pm[node]
            if node is grp.el:
                inside = True
                break
        if inside:
            out.append(p)
    return out


def video_pic(slide):
    for p in slide.pics():
        if p.is_video:
            return p
    return None


def same_row(values, tol=POS_TOL):
    vals = [v for v in values if v is not None]
    return len(vals) == len(values) and len(vals) >= 2 and (max(vals) - min(vals)) <= tol


def centered_x(shape, tol=0.5):
    return bool(shape is not None and shape.center_x is not None and
                abs(shape.center_x - SLIDE_W / 2) <= tol)


# ================================================================ XML 解析工具
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"


def _q(ns, tag):
    return "{%s}%s" % (ns, tag)


def P(tag):
    return _q(P_NS, tag)


def A(tag):
    return _q(A_NS, tag)


def R(tag):
    return _q(R_NS, tag)


def MC(tag):
    return _q(MC_NS, tag)


def P14(tag):
    return _q(P14_NS, tag)


def _int(v, default=None):
    try:
        return int(float(v))
    except Exception:
        return default


def xml_of(ppt, name):
    if not name:
        return None
    s = ppt.parts.get(name)
    if not s:
        return None
    try:
        return ET.fromstring(s.encode("utf-8"))
    except Exception:
        return None


def slide_xml(ppt, idx):
    s = ppt.slide(idx)
    return xml_of(ppt, s.part) if s is not None else None


def _parent_map(root):
    return {c: p for p in root.iter() for c in p}


def transition_of(root):
    """读取页面切换（WPS 会把 p14:dur 写进 mc:AlternateContent）。"""
    if root is None:
        return None
    cands = []
    tr = root.find(P("transition"))
    if tr is not None:
        cands.append(tr)
    for ac in root.findall(MC("AlternateContent")):
        for ch in ac:
            tt = ch.find(P("transition"))
            if tt is not None:
                cands.append(tt)
    if not cands:
        return None
    best = max(cands, key=lambda e: (len(e.attrib), len(list(e))))
    kinds = [c.tag.split("}")[-1] for c in best]
    return {
        "kinds": kinds,
        "kind": kinds[0] if kinds else "",
        "dur": _int(best.get(P14("dur"))),
        "spd": best.get("spd"),
        "adv": _int(best.get("advTm")),
        "adv_raw": best.get("advTm"),
        "click": best.get("advClick"),
    }


def trans_ok_speed(tr):
    """切换速度 0.50 秒：优先看 p14:dur，其次兼容 spd 档位。"""
    if tr is None:
        return False, "未设置切换"
    if tr["dur"] is not None:
        return (350 <= tr["dur"] <= 750), f"切换速度 {tr['dur'] / 1000:.2f} 秒（应 0.50 秒）"
    if tr["spd"]:
        return tr["spd"] in ("fast", "med"), f"切换速度档位 {tr['spd']}（应 0.50 秒）"
    return False, "切换速度为默认（未设置 0.50 秒）"


def _first(el, *tags):
    for t in tags:
        got = el.find(".//" + t)
        if got is not None:
            return got
    return None


def anims_of(root):
    """解析 timing：返回按文档顺序排列的动画列表。"""
    out = []
    if root is None:
        return out
    timing = root.find(P("timing"))
    if timing is None:
        return out
    pm = _parent_map(root)
    order = 0
    for ctn in timing.iter(P("cTn")):
        pid = ctn.get("presetID")
        if not pid:
            continue
        order += 1
        scale_by = scale_to = None
        sc = _first(ctn, P("animScale"), A("animScale"))
        if sc is not None:
            b = _first(sc, P("by"), A("by"))
            t = _first(sc, P("to"), A("to"))
            scale_by = _int(b.get("x")) if b is not None else None
            scale_to = _int(t.get("x")) if t is not None else None
        mo = _first(ctn, P("animMotion"), A("animMotion"))
        rot = _first(ctn, P("animRot"), A("animRot"))
        dur = None
        for c2 in ctn.iter(P("cTn")):
            if c2 is not ctn and c2.get("dur"):
                dur = _int(c2.get("dur"))
                break
        delay = 0
        node = ctn
        while node is not None and node in pm:
            node = pm[node]
            st = node.find(P("stCondLst"))
            if st is None:
                continue
            for cnd in st.findall(P("cond")):
                d = cnd.get("delay")
                if d and d != "indefinite":
                    delay = max(delay, _int(d, 0))
        out.append({
            "i": order,
            "preset": _int(pid),
            "cls": ctn.get("presetClass") or "",
            "sub": _int(ctn.get("presetSubtype")),
            "node": ctn.get("nodeType") or "",
            "targets": [e.get("spid") for e in ctn.iter(P("spTgt"))],
            "scale_by": scale_by,
            "scale_to": scale_to,
            "path": (mo.get("path") or "") if mo is not None else "",
            "rot_by": _int(rot.get("by")) if rot is not None else None,
            "accel": _int(ctn.get("accel")),
            "decel": _int(ctn.get("decel")),
            "auto_rev": ctn.get("autoRev"),
            "repeat": ctn.get("repeatCount") or "",
            "dur": dur,
            "delay": delay,
        })
    return out


def links_of(ppt, slide, root):
    """{形状id: [ {action, target, snd} ... ]}  —— 含文字级超链接。"""
    out = {}
    if root is None:
        return out
    rel = ppt.rel_map(slide.part)
    holders = (P("sp"), P("pic"), P("graphicFrame"), P("cxnSp"))
    for sp in root.iter():
        if sp.tag not in holders:
            continue
        cnv = None
        for path in ("nvSpPr", "nvPicPr", "nvGraphicFramePr", "nvCxnSpPr"):
            cnv = sp.find("./" + P(path) + "/" + P("cNvPr"))
            if cnv is not None:
                break
        sid = cnv.get("id") if cnv is not None else None
        items = []
        for hk in sp.iter(A("hlinkClick")):
            rid = hk.get(R("id")) or ""
            tgt, typ = rel.get(rid, ("", ""))
            snd = hk.find(A("snd"))
            items.append({
                "action": hk.get("action") or "",
                "rid": rid,
                "target": tgt or "",
                "rtype": typ or "",
                "snd": (snd.get("name") or "") if snd is not None else "",
            })
        if items:
            out.setdefault(sid, []).extend(items)
    return out


def media_of(root):
    """返回 (音频节点, 视频节点, 截取信息)。"""
    audios, videos, trims = [], [], []
    if root is None:
        return audios, videos, trims
    for m in root.iter(P14("media")):
        tr = m.find(P14("trim"))
        trims.append({
            "embed": m.get(R("embed")),
            "start": _int(tr.get("start")) if tr is not None else None,
            "end": _int(tr.get("end")) if tr is not None else None,
        })
    for ctl in root.iter(P("audio")):
        n = ctl.find(P("cMediaNode"))
        if n is None:
            continue
        tgt = n.find(".//" + P("spTgt"))
        ctn = n.find(P("cTn"))
        audios.append({
            "vol": _int(n.get("vol")),
            "numSld": _int(n.get("numSld")),
            "repeat": (ctn.get("repeatCount") or "") if ctn is not None else "",
            "tgt": tgt.get("spid") if tgt is not None else None,
        })
    for ctl in root.iter(P("video")):
        n = ctl.find(P("cMediaNode"))
        videos.append({"full": ctl.get("fullScrn"), "node": n is not None})
    return audios, videos, trims


def anim_of(anims, target_id, cls=None):
    """取出作用在某个形状上的动画。"""
    out = []
    for a in anims:
        if target_id is not None and str(target_id) not in [str(t) for t in a["targets"]]:
            continue
        if cls and a["cls"] != cls:
            continue
        out.append(a)
    return out


def bg_info(ppt):
    """母版背景：纹理填充（图片平铺）+ 透明度。"""
    info = {"tile": False, "alpha": None, "patt": False, "blip": False, "kind": None}
    root = xml_of(ppt, "ppt/slideMasters/slideMaster1.xml")
    if root is None:
        return info
    bg = root.find(P("cSld") + "/" + P("bg"))
    if bg is None:
        return info
    bgpr = bg.find(P("bgPr"))
    if bgpr is None:
        return info
    bf = bgpr.find(A("blipFill"))
    if bf is not None:
        info["kind"] = "blipFill"
        info["blip"] = bf.find(A("blip")) is not None
        info["tile"] = bf.find(A("tile")) is not None or bf.find(A("stretch")) is not None
        am = bf.find(".//" + A("alphaModFix"))
        if am is not None:
            info["alpha"] = _int(am.get("amt"))
    pf = bgpr.find(A("pattFill"))
    if pf is not None:
        info["kind"] = "pattFill"
        info["patt"] = True
    return info


def layouts_of(ppt):
    out = []
    for name in sorted(ppt.parts):
        if not re.match(r"ppt/slideLayouts/slideLayout\d+\.xml$", name):
            continue
        root = xml_of(ppt, name)
        if root is None:
            continue
        csld = root.find(P("cSld"))
        phs = []
        for sp in root.iter(P("sp")):
            ph = sp.find(".//" + P("ph"))
            if ph is not None:
                phs.append(ph.get("type") or "obj")
        out.append({"part": name,
                    "name": (csld.get("name") if csld is not None else "") or "",
                    "type": root.get("type"),
                    "phs": phs, "root": root})
    return out


def find_layout(ppt, keyword):
    for lay in layouts_of(ppt):
        if keyword in lay["name"]:
            return lay
    return None


# ================================================================ 一、文件与基本操作（25）
def c1_name(ctx):
    """1.（5分）另存为 pptx 并按“2位序号+姓名（湿地候鸟）.pptx”命名。"""
    stem = Path(ctx.path).stem
    if any(w in stem for w in ("参考答案", "答案", "参考", "样稿")):
        return mk_result(5, [(True, "参考答案不检查文件名")], ok_text="参考答案不检查文件名。")
    suffix = Path(ctx.path).suffix.lower()
    if suffix != ".pptx":
        return mk_result(5, [(False, f"文件不是 .pptx 格式（当前 {suffix or '无扩展名'}）："
                                    "交 .ppt 半成品按 0 分计")],
                         advice=f"文件不是 .pptx 格式（当前 {suffix or '无扩展名'}）。"
                                "正确做法：打开半成品 → 文件 → 另存为 → 选 pptx 格式，"
                                f"文件名写成“{DOC}”。")
    head = re.match(r"^\d{2}(?!\d)", stem)
    rest = re.sub(r"^[0-9]{1,3}\s*", "", stem)
    cjk = re.findall(r"[\u4e00-\u9fa5]", rest.split("（")[0].split("(")[0])
    tests = [
        (True, ""),
        (bool(head), f"文件名不是以“2 位序号”开头（当前：{stem}）"),
        (len(cjk) >= 2, f"序号后面没有写姓名（当前：{rest[:12]}）"),
    ]
    return mk_result(5, [(ok, msg, w) for (ok, msg), w in zip(tests, [2, 1.5, 1.5])],
                     advice="；".join(m for ok, m in tests if not ok) +
                     f"。正确做法：打开半成品 → 文件 → 另存为 → 选择 pptx 格式，"
                     f"文件名写成“{DOC}”。")


def c2_basic(ctx):
    """2.（20分）幻灯片的插入、复制、删除与移动，以及占位内容与图片摆放。"""
    ppt = ctx.doc
    if ppt is None:
        return no_doc(20)
    n = len(ppt.slides)
    s1_txt = page_text(ppt.slide(1)) if n >= 1 else ""
    s2_txt = page_text(ppt.slide(2)) if n >= 2 else ""
    s1 = ppt.slide(1)
    cover = bool(s1 is not None and has_all(s1_txt, "湿地", "候鸟"))
    catalog = bool("目录" in norm(s2_txt))
    lay1 = (s1.layout_name or "") if s1 is not None else ""
    ph1 = [x.ph_type for x in (s1.shapes if s1 is not None else []) if x.has_ph]
    sub1 = next((x for x in s1.shapes if x.has_ph and x.ph_type == "subTitle"), None) if s1 else None
    sub_txt = norm(sub1.text) if sub1 is not None else ""
    placeholder_left = any("单击此处" in page_text(s) for s in ppt.slides)

    # ⑤ 占位文字替换
    def body_ok(idx, chunks):
        s = ppt.slide(idx)
        return bool(s is not None and has_all(page_text(s), *chunks))

    # ⑥ 图片摆放
    def p3():
        s = ppt.slide(3)
        if s is None:
            return None, []
        grp = next((x for x in s.shapes if x.kind == "group"), None)
        return grp, group_pics(s, grp)

    def p4():
        return pics(ppt.slide(4)) if ppt.slide(4) is not None else []

    def p5():
        return pics(ppt.slide(5)) if ppt.slide(5) is not None else []

    grp3, inner3 = p3()
    pics4, pics5 = p4(), p5()
    size3 = bool(len(inner3) == 2 and all(
        close(p.width, PIC_W35, 0.35) and close(p.height, PIC_H35, 0.35) for p in inner3))
    size3_msg = "未找到组合" if grp3 is None else \
        "组合中图片为 " + "、".join(f"{cm(p.width)}×{cm(p.height)}" for p in inner3) + \
        "（应 12.50×9.50）" if inner3 else "组合中没有图片"
    align3 = bool(len(inner3) == 2 and same_row([p.bottom for p in inner3]))
    center3 = bool(grp3 is not None and centered_x(grp3, 0.5))
    ratio4 = bool(len(pics4) == 3 and all(
        p.aspect_locked() and close(p.height, PIC_H, 0.35) for p in pics4))
    ratio4_msg = "第4张图片数 %d 张" % len(pics4) if len(pics4) != 3 else \
        "、".join(f"{cm(p.width)}×{cm(p.height)}{'' if p.aspect_locked() else '(比例被拉伸)'}"
                 for p in pics4)
    bottom4 = bool(len(pics4) == 3 and same_row([p.bottom for p in pics4]))
    span4 = sorted(pics4, key=lambda p: p.left or 0)
    gap4 = bool(len(span4) == 3 and all(
        (b.left or 0) - (a.right or 0) <= 0.6 for a, b in zip(span4, span4[1:])))
    whole4 = bool(len(pics4) == 3 and span4 and
                  abs(((span4[0].left or 0) + (span4[-1].right or 0)) / 2 - SLIDE_W / 2) <= 0.6 and
                  not any(x.kind == "group" for x in ppt.slide(4).shapes))
    pic5 = pics5[0] if pics5 else None
    text5 = body_lines(ppt.slide(5)) if ppt.slide(5) is not None else None
    keep5 = bool(pic5 is not None and pic5.aspect_locked())
    top5 = bool(pic5 is not None and text5 is not None and pic5.top is not None and
                text5.top is not None and abs(pic5.top - text5.top) <= POS_TOL)

    tests = [
        (cover, f"第1张不是封面页（当前文字：{s1_txt[:18]}）"),
        (catalog, "第2张不是目录页（没有“目录”字样），第1、2张可能没有交换"),
        ("标题幻灯片" in lay1 or "title" == (s1.layout_type or ""),
         f"第1张版式不是“标题幻灯片”（当前：{lay1 or '未知'}）"),
        (any(t in ("title", "ctrTitle") for t in ph1), "第1张标题不在“标题”占位符里"),
        (sub1 is not None, "第1张没有副标题占位框（原第3张的内容没有移进来）"),
        (all(k in sub_txt for k in ("班级", "姓名", "学号")),
         f"副标题没有填写班级、姓名、学号（当前：{sub_txt[:20]}）"),
        (n == 6, f"幻灯片不是 6 张（当前 {n} 张），第3、6张多余页可能没有删除"),
        (not placeholder_left, "页面上还残留“单击此处……”的占位提示文字"),
        (body_ok(3, (T3_TITLE, *T3_BODY)), "第3张标题或正文与要求不一致"),
        (body_ok(4, (T4_TITLE, *T4_BODY)), "第4张标题或正文与要求不一致"),
        (body_ok(5, (T5_TITLE, *T5_BODY)), "第5张要点文字与要求不一致"),
        (size3, "第3张组合里 2 张图片尺寸不对：" + size3_msg),
        (grp3 is not None and align3, "第3张 2 张图片没有组合，或底部没有对齐"),
        (center3, "第3张图片组合后没有水平居中"),
        (ratio4, "第4张 3 张图片未锁定纵横比 / 高度不是 7 厘米：" + ratio4_msg),
        (bottom4, "第4张 3 张图片底部没有对齐"),
        (gap4, "第4张 3 张图片没有左右相邻"),
        (whole4, "第4张 3 张图片整体没有居中，或仍然做了组合"),
        (keep5, "第5张图片比例被拉伸（未保持原始大小）"),
        (top5, "第5张图片没有与左侧文本框顶部对齐"),
    ]
    weights = [1, 1, 1.5, 0.5, 1, 1, 1.2, 0.8, 1.3, 1.3, 1.4,
               1, 1, 1, 1.2, 0.6, 0.6, 0.6, 1, 1]
    advice = "；".join(m for ok, m in tests if not ok) + \
        "。正确做法：先交换第1、2张并把第1张版式改“标题幻灯片”，把原第3张的班级姓名学号" \
        "移到第1张副标题点位框；删掉第3、6张多余页；再按各页占位框替换文字与图片；" \
        "第3张两图 12.50×9.50 底部对齐→组合→水平居中；第4张3图锁纵横比高度7厘米、" \
        "底部对齐、左右相邻、整体居中、不组合；第5张图片保持原比例并与左侧文本框顶部对齐。"
    return mk_result(20, [(ok, msg, w) for (ok, msg), w in zip(tests, weights)], advice=advice)


# ================================================================ 二、幻灯片母版（20）
def c3_master(ctx):
    """4.①（5分）总版式背景：纹理填充——泥土1，透明底 60%。"""
    ppt = ctx.doc
    if ppt is None:
        return no_doc(5)
    info = bg_info(ppt)
    texture = bool(info["blip"] and info["tile"]) or info["patt"]
    alpha = info["alpha"]
    alpha_ok = bool(alpha is not None and 25000 <= alpha <= 55000)
    tests = [
        (texture, f"总版式背景不是“纹理填充”（当前：{info['kind'] or '无/纯色'}）"),
        (alpha_ok, "纹理填充没有设置“透明度 60%%”（当前透明度：%s）" %
         ("未设置" if alpha is None else f"{round(100 - alpha / 1000.0)}%")),
    ]
    return mk_result(5, [(ok, msg, w) for (ok, msg), w in zip(tests, [3, 2])],
                     advice="；".join(m for ok, m in tests if not ok) +
                     "。正确做法：视图→幻灯片母版→点最上面的总版式→右键“设置背景格式”→"
                     "纹理填充→选“泥土1”→把“透明度”调到 60%。")


CONTENT_PH = {"subTitle", "body", "obj", "pic", "tbl", "chart", "dgm", "media", "clipArt"}


def layout_title_centered(lay):
    """版式里的标题占位符是否设置了“文字水平居中”。

    不同软件写法不一样，三种都要认：
    1) PowerPoint：占位符段落里写 <a:pPr algn="ctr"/>；
    2) WPS：写在占位符的默认段落属性里 <a:lstStyle><a:lvl1pPr algn="ctr">；
    3) 形状居中：<a:bodyPr anchorCtr="1"/>。
    """
    import re as _re
    algn_tag = _re.compile(r"^(pPr|lvl[1-9]pPr)$")
    for sp in lay["root"].iter(P("sp")):
        ph = sp.find(".//" + P("ph"))
        if ph is None or (ph.get("type") or "") not in ("title", "ctrTitle"):
            continue
        body = sp.find(P("txBody"))
        if body is None:
            continue
        for node in body.iter():
            tag = node.tag if isinstance(node.tag, str) else ""
            local = tag.rsplit("}", 1)[-1]
            if algn_tag.match(local) and str(node.get("algn") or "") == "ctr":
                return True
        body_pr = body.find(A("bodyPr"))
        if body_pr is not None and str(body_pr.get("anchorCtr") or "") == "1":
            return True
    return False


def c4_layout(ctx):
    """4.②（10分）复制“标题和内容”版式 → 命名“末尾2” → 删内容文本框、标题水平居中 → 太阳形 → 陀螺旋。"""
    ppt = ctx.doc
    if ppt is None:
        return no_doc(10)
    lay = find_layout(ppt, "末尾2")
    if lay is None:
        return mk_result(10, [(False, "母版里没有名为“末尾2”的新版式")],
                         advice="母版里没有名为“末尾2”的新版式。正确做法：① 进入幻灯片母版；"
                                "② 选中“标题和内容”版式→右键“复制版式”；③ 右键“重命名版式”，"
                                "输入“末尾2”；④ 删除新版式里的内容文本框，并把标题占位框的文字"
                                "设为“水平居中”；⑤ 插入→形状→星与旗帜→太阳形，填充红色，"
                                "放到左上角，并加“强调—陀螺旋”动画（开始：与上一动画同时；"
                                "计时—重复：直到幻灯片末尾）。")
    root = lay["root"]
    content_left = sorted(set(lay["phs"]) & CONTENT_PH)
    no_content = not content_left
    has_title = any(t in ("title", "ctrTitle") for t in lay["phs"])
    title_mid = layout_title_centered(lay)
    sun, sun_fill, sun_pos = None, False, False
    for sp in root.iter(P("sp")):
        prst = sp.find(".//" + A("prstGeom"))
        if prst is None or prst.get("prst") != "sun":
            continue
        sun = sp
        solid = sp.find(".//" + A("srgbClr"))
        if solid is not None:
            v = (solid.get("val") or "").upper()
            if len(v) == 6:
                r, g, b = int(v[0:2], 16), int(v[2:4], 16), int(v[4:6], 16)
                sun_fill = r >= 180 and g <= 90 and b <= 90
        xf = sp.find(P("spPr") + "/" + A("xfrm"))
        if xf is not None:
            off = xf.find(A("off"))
            if off is not None:
                x, y = int(off.get("x")) / 360000.0, int(off.get("y")) / 360000.0
                sun_pos = x <= 2.0 and y <= 2.0
    spin = None
    for a in anims_of(root):
        if a["cls"] == "emph" and (a["rot_by"] is not None or a["preset"] == 8):
            spin = a
            break
    spin_ok = bool(spin is not None and spin["node"] == "withEffect" and
                   spin["repeat"] == "indefinite")
    tests = [
        (len(lay["phs"]) > 0, "“末尾2”版式没有占位符（不是复制出来的版式）"),
        (no_content, "“末尾2”版式里的内容文本框（占位框）还没有删除" +
         ("" if no_content else f"（还有：{'、'.join(content_left)}）")),
        (has_title, "“末尾2”版式里没有标题占位符"),
        (title_mid, "“末尾2”版式标题占位框的文字没有设为“水平居中”"),
        (sun is not None, "“末尾2”版式里没有插入“太阳形”"),
        (sun_fill, "太阳形的填充色不是红色"),
        (spin_ok, "太阳形没有加“强调—陀螺旋”动画，或开始方式不是“与上一动画同时”、"
                  "或没有“重复：直到幻灯片末尾”"),
        (sun_pos, "太阳形没有放在幻灯片左上角"),
    ]
    return mk_result(10, [(ok, msg, w) for (ok, msg), w in
                          zip(tests, [1, 1.5, 1, 1.5, 1.5, 1, 1.5, 1])],
                     advice="；".join(m for ok, m in tests if not ok) +
                     "。正确做法：复制“标题和内容”版式并重命名为“末尾2”→删除版式里的内容文本框"
                     "（标题框保留）→选中标题占位框，把段落设为“水平居中”→"
                     "插入太阳形（填充红色）放左上角→动画选“强调—陀螺旋”，"
                     "开始“与上一动画同时”，计时里“重复：直到幻灯片末尾”。")


def c5_apply_layout(ctx):
    """4.③（5分）把“末尾2”版式应用到末尾页，文字进入点位框，删除多余文本框。"""
    ppt = ctx.doc
    if ppt is None:
        return no_doc(5)
    n = len(ppt.slides)
    s = ppt.slide(n) if n else None
    if s is None:
        return mk_result(5, [(False, "没有幻灯片")])
    lay = s.layout_name or ""
    title = s.title_shape()
    title_ok = bool(title is not None and title.has_ph and norm(title.text) and
                    has_all(title.text, "谢"))
    texts = [x for x in s.shapes if x.kind == "sp" and x.text.strip()]
    extra = [x for x in texts if x is not title]
    clean = len(extra) <= 1 and not any("单击此处" in x.text for x in texts)
    tests = [
        ("末尾2" in lay, f"最后一页的版式不是“末尾2”（当前：{lay or '未知'}）"),
        (title_ok, "“谢谢观看”没有放进新版式的标题点位框里"),
        (clean, f"页面上还留着多余的文本框（当前共 {len(texts)} 个文字框）"),
    ]
    return mk_result(5, [(ok, msg, w) for (ok, msg), w in zip(tests, [2, 1.5, 1.5])],
                     advice="；".join(m for ok, m in tests if not ok) +
                     "。正确做法：回到普通视图，选中最后一页→开始→版式→选“末尾2”，"
                     "把“谢谢观看”拖进新版式的标题占位框，删除原来多余的文本框"
                     "（包括末页那个写着“【02-湿地候鸟水鸟活动短片.mp4】”的占位文本框，"
                     "它只提示这里要插入视频）。")


# ================================================================ 三、切换与动画（37）
def c6_transition(ctx):
    """5.①（5分）全部“淡出”，速度 0.50 秒。"""
    ppt = ctx.doc
    if ppt is None:
        return no_doc(5)
    n = len(ppt.slides)
    tests = []
    for i in range(1, n + 1):
        tr = transition_of(slide_xml(ppt, i))
        ok = bool(tr is not None and "fade" in tr["kinds"])
        tests.append((ok, f"第{i}张不是“淡出”切换" +
                      ("" if tr is None else f"（当前：{tr['kind'] or '无'}）")))
    slow = []
    for i in range(1, n + 1):
        tr = transition_of(slide_xml(ppt, i))
        ok, why = trans_ok_speed(tr)
        if not ok:
            slow.append(f"第{i}张{why}")
    tests.append((not slow, "、".join(slow) or "切换速度正确"))
    weights = [4.2 / max(1, n)] * n + [0.8]
    return mk_result(5, [(ok, msg, w) for (ok, msg), w in zip(tests, weights)],
                     advice="；".join(m for ok, m in tests if not ok) +
                     "。正确做法：开始→切换→选“淡出”→持续时间设为 0.50 秒→"
                     "点“应用到全部”。")


def c7_auto_advance(ctx):
    """5.②（5分）自动换片每 3 秒一次，同时保留“单击鼠标时换片”。"""
    ppt = ctx.doc
    if ppt is None:
        return no_doc(5)
    n = len(ppt.slides)
    bad_tm, bad_click = [], []
    for i in range(1, min(5, n) + 1):
        tr = transition_of(slide_xml(ppt, i))
        adv = tr["adv"] if tr else None
        if not (adv is not None and 2500 <= adv <= 3500):
            bad_tm.append(f"第{i}张" + ("未设置自动换片" if adv is None else f"为 {adv} 毫秒"))
        if tr is not None and str(tr["click"]) == "0":
            bad_click.append(f"第{i}张关掉了“单击鼠标时换片”")
    tests = [
        (not bad_tm, "前 5 张没有每 3 秒自动换片：" + "、".join(bad_tm[:4])),
        (not bad_click, "、".join(bad_click[:4])),
    ]
    return mk_result(5, [(ok, msg, w) for (ok, msg), w in zip(tests, [4, 1])],
                     advice="；".join(m for ok, m in tests if not ok) +
                     "。正确做法：切换→勾选“设置自动换片时间”填 00:03.00，"
                     "同时勾选“单击鼠标时”，再点“应用到全部”。")


def c7b_last_no_advance(ctx):
    """5.③（2分）把最后一页的切换——自动换片去掉。"""
    ppt = ctx.doc
    if ppt is None:
        return no_doc(2)
    n = len(ppt.slides)
    if not n:
        return mk_result(2, [(False, "没有幻灯片")])
    tr = transition_of(slide_xml(ppt, n))
    adv = tr["adv"] if tr else None
    no_adv = adv is None
    msg = ("最后一页还保留着“自动换片”" +
           ("" if adv is None else f"（{adv / 1000:.2f} 秒）") +
           "，需要把这一页的“设置自动换片时间”取消")
    return mk_result(2, [(no_adv, msg)],
                     advice=(msg + "。正确做法：选中最后一页→开始→切换→"
                             "把“设置自动换片时间”前的勾去掉（其他页保持 3 秒自动换片）。"))


def _entrance(anims, spid, preset=None, sub=None, filter_word=None):
    for a in anims:
        if a["cls"] != "entr":
            continue
        if spid is not None and str(spid) not in [str(t) for t in a["targets"]]:
            continue
        if preset is not None and a["preset"] != preset:
            continue
        if sub is not None and a["sub"] != sub:
            continue
        return a
    return None


def c8_animation(ctx):
    """6.（15分）对象动画：进入 / 退出 / 强调 / 动作路径。"""
    ppt = ctx.doc
    if ppt is None:
        return no_doc(15)
    tests = []
    for idx in (1, 3, 4, 5):
        s = ppt.slide(idx)
        root = slide_xml(ppt, idx)
        anims = anims_of(root)
        tid = s.title_shape().shape_id if s is not None and s.title_shape() else None
        a = _entrance(anims, tid, preset=22)
        ok = bool(a is not None and a["node"] == "afterEffect")
        tests.append((ok, f"第{idx}张大标题没有“擦除—自左侧—上一动画之后”的进入动画"
                          + ("" if a else "（未找到擦除动画）")))

    # ② 第1张副标题：飞出、到底部、单击时
    s1 = ppt.slide(1)
    sub = next((x for x in s1.shapes if x.has_ph and x.ph_type == "subTitle"), None) if s1 else None
    anims1 = anims_of(slide_xml(ppt, 1))
    a = None
    for x in anims1:
        if x["cls"] == "exit" and (sub is None or str(sub.shape_id) in [str(t) for t in x["targets"]]):
            a = x
            break
    exit_ok = bool(a is not None and a["preset"] == 2 and
                   (a["sub"] == 4 or a["node"] == "clickEffect") and
                   a["node"] == "clickEffect")
    tests.append((exit_ok, "第1张副标题没有“飞出—到底部—单击时”的退出动画"
                           + ("" if a else "（未找到退出动画）")))

    # ③ 第2张 3 个副标题：强调、尺寸 150%、快速、平稳、自动翻转
    s2 = ppt.slide(2)
    anims2 = anims_of(slide_xml(ppt, 2))
    for word in ("湿地之美", "候鸟故事", "守护行动"):
        sh = s2.shape_text(word) if s2 is not None else None
        hit, smooth, why = None, False, ""
        if sh is not None:
            for x in anims2:
                if x["cls"] != "emph":
                    continue
                if str(sh.shape_id) not in [str(t) for t in x["targets"]]:
                    continue
                v = x["scale_to"] or x["scale_by"]
                if v is not None and 130000 <= v <= 175000:
                    hit = x
                    break
            smooth = bool(hit is not None and hit["accel"] and hit["decel"])
        if sh is None:
            why = "（页面上没有找到这段文字）"
        elif hit is None:
            why = "（没有尺寸 150% 的强调动画）"
        elif not smooth:
            why = "（没有“平稳开始、平稳结束”）"
        elif str(hit["auto_rev"]) != "1":
            why = "（没有勾选“自动翻转”）"
        ok = bool(hit is not None and smooth and str(hit["auto_rev"]) == "1")
        tests.append((ok, "第2张的目录文字“%s”没有“强调—尺寸150%%—平稳开始平稳结束—自动翻转”%s"
                      % (word, why)))

    # ④ 第5张图片：路径—心形—上一动画之后
    anims5 = anims_of(slide_xml(ppt, 5))
    shapes5 = [x for x in ppt.slide(5).shapes if x.kind == "pic"] if ppt.slide(5) else []
    pid = str(shapes5[0].shape_id) if shapes5 else None
    path = None
    for x in anims5:
        if x["cls"] == "path" and (pid is None or pid in [str(t) for t in x["targets"]]):
            path = x
            break
    heart = bool(path is not None and len(path["path"]) > 60 and "Z" in path["path"])
    path_ok = bool(heart and path["node"] == "afterEffect")
    tests.append((path_ok, "第5张图片没有“动作路径—心形—上一动画之后”"
                           + ("" if path else "（未找到路径动画）")))

    weights = [1.5] * 4 + [3] + [1.5] * 3 + [1.5]
    return mk_result(15, [(ok, msg, w) for (ok, msg), w in zip(tests, weights)],
                     advice="；".join(m for ok, m in tests if not ok) +
                     "。正确做法：动画→选中标题→添加动画→进入—擦除，效果选项“自左侧”，"
                     "开始“上一动画之后”；副标题用退出—飞出（到底部，单击时）；"
                     "目录页三条文字用强调—放大/缩小（150%、平稳开始结束、自动翻转）；"
                     "第5张图片用动作路径—心形，开始“上一动画之后”。")


def c9_links(ctx):
    """7.（10分）超链接与动作按钮。"""
    ppt = ctx.doc
    if ppt is None:
        return no_doc(10)
    tests = []
    # ① 目录三条 → 第3、4、5张
    s2 = ppt.slide(2)
    links2 = links_of(ppt, s2, slide_xml(ppt, 2)) if s2 is not None else {}
    want = {"湿地之美": "slide3.xml", "候鸟故事": "slide4.xml", "守护行动": "slide5.xml"}
    by_shape = {}
    for sh in (s2.shapes if s2 is not None else []):
        if sh.shape_id in links2:
            by_shape[norm(sh.text)] = links2[sh.shape_id]
    for word, target in want.items():
        hit = False
        for txt, ls in by_shape.items():
            if norm(word) not in txt:
                continue
            for l in ls:
                if l["target"].endswith(target):
                    hit = True
        tests.append((hit, f"目录里的“{word}”没有链接到第 {target[5]} 张"))

    # ② 第3、4、5张动作按钮：文字“返回”→ 目录页 + 声音“风铃”
    btn_msgs = []
    for idx in (3, 4, 5):
        s = ppt.slide(idx)
        root = slide_xml(ppt, idx)
        links = links_of(ppt, s, root) if s is not None else {}
        btn = None
        for sh in (s.shapes if s is not None else []):
            if "返回" in norm(sh.text) or "动作按钮" in (sh.name or ""):
                btn = sh
                break
        has_btn = btn is not None
        back = False
        snd = ""
        if has_btn and btn.shape_id in links:
            for l in links[btn.shape_id]:
                if l["target"].endswith("slide2.xml"):
                    back = True
                if l["snd"]:
                    snd = l["snd"]
        sound_ok = bool(snd and ("chime" in snd.lower() or "风铃" in snd))
        btn_msgs.append((has_btn, back, sound_ok, idx))
    tests.append((all(m[0] for m in btn_msgs),
                  "第%s张没有插入“返回”动作按钮" %
                  "、".join(str(m[3]) for m in btn_msgs if not m[0])))
    tests.append((all(m[1] for m in btn_msgs),
                  "第%s张的“返回”按钮不能跳回目录页" %
                  "、".join(str(m[3]) for m in btn_msgs if not m[1])))
    tests.append((all(m[2] for m in btn_msgs),
                  "第%s张的“返回”按钮没有播放声音“风铃”" %
                  "、".join(str(m[3]) for m in btn_msgs if not m[2])))

    # ③ 末页右下角两行文字 + 官网超链接
    n = len(ppt.slides)
    sl = ppt.slide(n)
    root6 = slide_xml(ppt, n)
    links6 = links_of(ppt, sl, root6) if sl is not None else {}
    box = next((x for x in (sl.shapes if sl is not None else [])
                if x.kind == "sp" and "更多请欣赏" in norm(x.text)), None)
    two_lines = False
    if box is not None:
        lines = [p.text for p in box.paras if p.text.strip()]
        two_lines = len(lines) >= 2 and has_all(box.text, *T6_BODY)
    right_bottom = bool(box is not None and box.right is not None and
                        box.right > SLIDE_W * 0.55 and box.top is not None and
                        box.top > SLIDE_H * 0.6)
    url_ok = False
    if box is not None:
        for l in links6.get(box.shape_id, []):
            tgt = (l["target"] or "").lower()
            if URL_KEY in tgt or URL.lower() in tgt:
                url_ok = True
    tests.append((two_lines, "最后一页没有分 2 行输入“更多请欣赏：/中国湿地博物馆官网”"))
    tests.append((right_bottom, "“更多请欣赏”文本框没有放在页面右下角"))
    tests.append((url_ok, "“中国湿地博物馆官网”文字没有添加官网超链接"))

    weights = [1.33, 1.33, 1.34] + [1, 1, 1] + [1, 0.5, 1.5]
    return mk_result(10, [(ok, msg, w) for (ok, msg), w in zip(tests, weights)],
                     advice="；".join(m for ok, m in tests if not ok) +
                     "。正确做法：目录三条文字分别“插入→链接”（本文档中的位置）到第3、4、5张；"
                     "第3、4、5张插入“动作按钮：自定义”，文字写“返回”，"
                     "链接到目录页，并在“动作设置”里勾选“播放声音—风铃”；"
                     "末页右下角文本框分两行输入文字，选中“中国湿地博物馆官网”→插入超链接→"
                     "粘贴 https://www.hzxh.gov.cn/zgsdbwgxxyjy/index.html")


# ================================================================ 四、音频（10）
def c10_audio(ctx):
    """8.（10分）背景音乐：插入、背景音乐、音量低、截取 0—40 秒、动画顺序在标题之后。"""
    ppt = ctx.doc
    if ppt is None:
        return no_doc(10)
    s1 = ppt.slide(1)
    root = slide_xml(ppt, 1)
    audios, _, trims = media_of(root)
    audio_shape = None
    for sh in (s1.shapes if s1 is not None else []):
        if "背景音乐" in (sh.name or "") or "曾经的你" in (sh.name or ""):
            audio_shape = sh
            break
    has_audio = bool(audios) or audio_shape is not None
    bgm = bool(audios and (audios[0]["numSld"] or 0) > 1 or
               audios and audios[0]["repeat"] == "indefinite")
    vol = audios[0]["vol"] if audios else None
    low = bool(vol is not None and vol <= 60000)
    end = next((t["end"] for t in trims if t["end"]), None)
    cut_ok = bool(end is not None and 30000 <= end <= 45000)
    # 动画顺序：音乐在标题之后
    anims = anims_of(root)
    title_id = s1.title_shape().shape_id if s1 is not None and s1.title_shape() else None
    t_i, m_i = None, None
    for a in anims:
        if a["cls"] in ("mediacall",):
            if audio_shape is not None and str(audio_shape.shape_id) in [str(t) for t in a["targets"]]:
                m_i = a["i"]
            elif m_i is None:
                m_i = a["i"]
        if t_i is None and title_id is not None and \
                str(title_id) in [str(t) for t in a["targets"]]:
            t_i = a["i"]
    order_ok = bool(t_i is not None and m_i is not None and m_i > t_i)
    tests = [
        (has_audio, "第1张没有插入“01-背景音乐-曾经的你.mp3”"),
        (bgm, "音乐没有设为“背景音乐”（不能跨页播放）"),
        (low, "音乐音量没有调低" + ("" if vol is None else f"（当前 {vol / 1000:.0f}%）")),
        (cut_ok, "音乐没有修剪成开头约 40 秒（00:00—00:40）" +
         ("" if end is None else f"（当前截到 {end / 1000:.2f} 秒）")),
        (order_ok, "动画顺序里音乐没有排在“标题1：湿地候鸟的家园”之后"),
    ]
    return mk_result(10, [(ok, msg, w) for (ok, msg), w in
                          zip(tests, [1.5, 1.5, 1, 3, 3])],
                     advice="；".join(m for ok, m in tests if not ok) +
                     "。正确做法：第1张插入 mp3→播放→勾选“跨幻灯片播放”（背景音乐）→"
                     "音量设为“低”→在“播放”里修剪音频，只保留开头约 40 秒（00:00—00:40）→"
                     "打开动画窗格，把音乐拖到“标题1”动画之后。")


# ================================================================ 五、视频（6）
def c11_video(ctx):
    """9.（6分）末页视频：18 厘米、水平居中、标题下方、自动播放、弹跳进入。"""
    ppt = ctx.doc
    if ppt is None:
        return no_doc(6)
    n = len(ppt.slides)
    sl = ppt.slide(n)
    root = slide_xml(ppt, n)
    vp = video_pic(sl) if sl is not None else None
    title = sl.title_shape() if sl is not None else None
    has = vp is not None
    ratio = bool(vp is not None and vp.aspect_locked())
    width = bool(vp is not None and close(vp.width, VIDEO_W, 0.5))
    layout = bool(vp is not None and centered_x(vp, 0.6) and
                  (title is None or (title.bottom is not None and vp.top is not None and
                                     vp.top >= title.bottom - 1.0)))
    anims = anims_of(root)
    _, videos, _ = media_of(root)
    auto = False
    for a in anims:
        if a["cls"] == "mediacall" and a["node"] != "clickEffect":
            if vp is None or str(vp.shape_id) in [str(t) for t in a["targets"]]:
                auto = True
    bounce = False
    for a in anims:
        if a["cls"] == "entr" and (vp is None or str(vp.shape_id) in [str(t) for t in a["targets"]]):
            bounce = True
    tr = transition_of(root)
    tests = [
        (has, "最后一页没有插入视频“02-湿地候鸟水鸟活动短片.mp4”"),
        (ratio, "视频没有锁定纵横比（比例被拉伸）"),
        (width, "视频宽度不是 18 厘米" + ("" if vp is None else f"（当前 {cm(vp.width)}）")),
        (layout, "视频没有水平居中，或没有放在大标题下方"),
        (auto, "视频没有设为“自动播放”"),
        (bounce or auto, "视频没有“弹跳”进入动画（在上一动画之后）"),
    ]
    return mk_result(6, [(ok, msg, w) for (ok, msg), w in
                         zip(tests, [1, 1, 1, 1, 1, 1])],
                     advice="；".join(m for ok, m in tests if not ok) +
                     "。正确做法：末页插入 mp4→锁定纵横比把宽度改为 18 厘米→"
                     "“水平居中”并放在大标题下方→播放设置选“自动”→"
                     "添加动画“进入—弹跳”，开始“上一动画之后”。")


# ================================================================ 六、打包（2）
def c12_pack(ctx):
    """10.（2分）pptx 取名为“序号+姓名.pptx”，且音视频已嵌入（不做链接）。"""
    ppt = ctx.doc
    stem = Path(ctx.path).stem
    if any(w in stem for w in ("参考答案", "答案", "参考", "样稿")):
        return mk_result(2, [(True, "参考答案不检查打包")], ok_text="参考答案不检查打包。")
    if ppt is None:
        return no_doc(2)
    ok_name = bool(re.match(r"^\d{1,2}[\u4e00-\u9fa5]{2,4}", stem))
    blobs = [b.lower() for b in ppt.blobs]
    has_audio = any(b.endswith((".mp3", ".wav", ".m4a", ".wma")) for b in blobs)
    has_video = any(b.endswith((".mp4", ".mov", ".wmv", ".avi")) for b in blobs)
    tests = [
        (ok_name, f"文件名不是“序号+姓名”形式（当前：{stem}）"),
        (has_audio and has_video, "音视频没有随演示文稿一起保存（包内找不到音频或视频）"),
    ]
    return mk_result(2, [(ok, msg, w) for (ok, msg), w in zip(tests, [1, 1])],
                     advice="；".join(m for ok, m in tests if not ok) +
                     "。正确做法：把演示文稿另存为 pptx，文件名取“序号+姓名.pptx”"
                     "（如 01张三.pptx）；音频和视频都要用“插入”的方式嵌入到文稿里，"
                     "不要只做链接。")


# ================================================================ 任务配置
TASK = {
    "name": "湿地候鸟家园（上机任务）12.21",
    "dir": DIR,
    "doc_file": DOC,
    "answer_ext": [".pptx"],
    # 手动选择模式：点“打开作答文档”时一律由学生在工作目录里自己选文件，
    # 程序不自动挑文件、不自动新建/复制文件，避免工作目录里有多份作品时评错对象。
    "manual_pick": True,
    "aux": [
        {"label": "任务要求及分值-new.txt", "file": "任务要求及分值-new.txt"},
        {"label": "文字素材.txt", "file": "文字素材.txt"},
        {"label": "参考答案", "file": REF_NAME},
    ],
    "checks": [
        {"key": "c1", "title": "一1·文件格式与命名", "max": 5, "func": c1_name,
         "req": ["1.（5分）把“湿地候鸟家园（半成品）.ppt”另存为 pptx，",
                 "文件名为“2位序号+姓名（湿地候鸟）.pptx”，如 01张三（湿地候鸟）.pptx。"]},
        {"key": "c2", "title": "一2·幻灯片的插入删除移动", "max": 20, "func": c2_basic,
         "req": ["2.（20分）① 交换第1、2张位置（2分）；② 新第1张版式改为“标题幻灯片”（2分）；",
                 "③ 把原第3张的班级姓名学号移入第1张点位框（2分）；④ 删除原第3、6张（2分）；",
                 "⑤ 按占位框替换各页文字与图片（4分）；",
                 "⑥ 第3张两图 12.50×9.50 底部对齐→组合→水平居中；第4张3图锁纵横比、"
                 "高7厘米、底部对齐、左右相邻、整体居中、不组合；第5张图片保持原始大小并与"
                 "左侧文本框顶部对齐（8分）。"]},
        {"key": "c3", "title": "二4①·母版背景纹理填充", "max": 5, "func": c3_master,
         "req": ["4.①（5分）总版式背景：纹理填充——泥土1，透明度 60%。"]},
        {"key": "c4", "title": "二4②·新建“末尾2”版式", "max": 10, "func": c4_layout,
         "req": ["4.②（10分）复制“标题和内容”版式→命名“末尾2”→删除新版式中的内容文本框，标题占位框文字水平居中；",
                 "再插入太阳形（填充红色）放左上角，并加“陀螺旋”强调动画（与上一动画同时、重复到幻灯片末尾）。"]},
        {"key": "c5", "title": "二4③·应用“末尾2”版式", "max": 5, "func": c5_apply_layout,
         "req": ["4.③（5分）把“末尾2”版式应用到末尾页，文字进入新版式点位框，删除原多余文本框。"]},
        {"key": "c6", "title": "三5①·切换“淡出”0.50秒", "max": 5, "func": c6_transition,
         "req": ["5.①（5分）为全部幻灯片设置“淡出”切换，速度 0.50 秒。"]},
        {"key": "c7", "title": "三5②·自动换片3秒", "max": 5, "func": c7_auto_advance,
         "req": ["5.②（5分）自动换片每隔 3 秒，同时保留“单击鼠标时换片”。"]},
        {"key": "c7b", "title": "三5③·末页去掉自动换片", "max": 2, "func": c7b_last_no_advance,
         "req": ["5.③（2分）把最后一页的切换——自动换片，去除。"]},
        {"key": "c8", "title": "三6·对象动画四类", "max": 15, "func": c8_animation,
         "req": ["6.（15分）① 第1、3、4、5张大标题：擦除—自左侧—上一动画之后；",
                 "② 第1张副标题：飞出—到底部—单击时；",
                 "③ 第2张3个副标题：强调—尺寸150%、快速、平稳开始结束、自动翻转；",
                 "④ 第5张图片：动作路径—心形—上一动画之后。"]},
        {"key": "c9", "title": "三7·超链接与动作", "max": 10, "func": c9_links,
         "req": ["7.（10分）① 目录三条文字分别链接第3、4、5张（4分）；",
                 "② 第3、4、5张右下角“返回”动作按钮→回目录页+声音“风铃”（3分）；",
                 "③ 末页右下角2行文字，并给“中国湿地博物馆官网”加官网超链接：https://www.hzxh.gov.cn/zgsdbwgxxyjy/index.html（3分）。"]},
        {"key": "c10", "title": "四8·背景音乐", "max": 10, "func": c10_audio,
         "req": ["8.（10分）① 第1张插入 mp3，设为背景音乐、音量低；",
                 "② 修剪音频，只保留开头约 40 秒（00:00—00:40）；③ 动画顺序中排在“标题1”之后。"]},
        {"key": "c11", "title": "五9·视频", "max": 6, "func": c11_video,
         "req": ["9.（6分）① 末页插入 mp4，锁纵横比、宽18厘米、标题下方、水平居中（4分）；",
                 "② 自动播放+进入动画“弹跳”在上一动画之后（2分）。"]},
        {"key": "c12", "title": "六10·打包上交", "max": 2, "func": c12_pack,
         "req": ["10.（2分）保存为 pptx 上交，文件名“序号+姓名.pptx”，如 01张三.pptx；",
                 "音频、视频须用“插入”方式嵌入（不能只做链接）；文件夹名不作要求。"]},
    ],
}


if __name__ == "__main__":
    if "--selftest" in sys.argv:
        selftest(TASK, REF_NAME)
    else:
        run_student_app(TASK)
