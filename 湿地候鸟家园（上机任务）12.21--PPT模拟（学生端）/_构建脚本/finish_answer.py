# -*- coding: utf-8 -*-
"""阶段B：母版背景/字体、超链接、动作按钮、切换、动画、音频嵌入。"""
import os, json, zipfile, shutil, copy
from lxml import etree
from pptx.util import Inches

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DST = os.path.join(BASE, "湿地候鸟家园（参考答案）.pptx")
IMG = os.path.join(BASE, "素材", "图片")
AUD = os.path.join(BASE, "素材", "音频")
IDS = json.load(open(os.path.join(BASE, "_构建脚本", "shape_ids.json"), encoding="utf-8"))

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
MEDIA = "http://schemas.microsoft.com/office/2007/relationships/media"
NS = {"p": P, "a": A, "r": R}

def el(tag, **attrs):
    e = etree.SubElement  # not used directly
    tag = "{%s}%s" % (P, tag) if tag[0] != "{" else tag
    e = etree.Element(tag, nsmap={"p": P, "a": A, "r": R})
    for k, v in attrs.items():
        e.set(k, str(v))
    return e

# 读取包
zin = zipfile.ZipFile(DST, "r")
parts = {n: zin.read(n) for n in zin.namelist()}
zin.close()

def parse(name):
    return etree.fromstring(parts[name])

def serialize(tree):
    return etree.tostring(tree, xml_declaration=True, encoding="UTF-8", standalone=True)

# ---------------- 1. 母版：背景纯色 + 标题字体 ----------------
master = parse("ppt/slideMasters/slideMaster1.xml")
# 背景替换
bg = master.find(".//p:cSld/p:bg", NS)
if bg is not None:
    cSld = bg.getparent()
    cSld.remove(bg)
bg = el("bg")
bgPr = el("bgPr")
sf = el("solidFill"); clr = el("srgbClr", val="EAF3EC"); sf.append(clr)
bgPr.append(sf); bgPr.append(el("effectLst")); bg.append(bgPr)
cSld.insert(0, bg)
# 标题占位符字体/颜色
for sp in master.findall(".//p:sp", NS):
    ph = sp.find(".//p:ph", NS)
    if ph is not None and ph.get("type") == "title":
        for r in sp.findall(".//a:r", NS):
            rPr = r.find("a:rPr", NS)
            if rPr is None:
                rPr = el("rPr"); r.insert(0, rPr)
            rPr.set("sz", "4000"); rPr.set("b", "1")
            for tag in ("solidFill",):
                old = rPr.find("a:" + tag, NS)
                if old is not None: rPr.remove(old)
            sf = el("solidFill"); c = el("srgbClr", val="1F3A2E"); sf.append(c); rPr.insert(0, sf)
            for tg in ("latin", "ea", "cs"):
                old = rPr.find("a:" + tg, NS)
                if old is not None: rPr.remove(old)
                f = el(tg, typeface="微软雅黑"); rPr.append(f)
parts["ppt/slideMasters/slideMaster1.xml"] = serialize(master)

# ---------------- 工具：rels 操作 ----------------
RELS = "ppt/slides/_rels/slide%d.xml.rels"
def load_rels(n):
    return etree.fromstring(parts[RELS % n])

def next_rid(rtree):
    ids = [int(r.get("Id").replace("rId", "")) for r in rtree.findall("{%s}Relationship" % PKG)]
    return "rId%d" % (max(ids + [0]) + 1)

def add_rel(rtree, rtype, target):
    rid = next_rid(rtree)
    rel = etree.SubElement(rtree, "{%s}Relationship" % PKG, Id=rid, Type=rtype, Target=target)
    return rid

# ---------------- 2. 超链接 / 动作按钮 ----------------
SLIDE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
# 目录页 -> 3/4/5
rt = load_rels(2)
cat_map = {}
for spid, target in IDS["catalog"]:
    rid = add_rel(rt, SLIDE_REL, "../slides/slide%d.xml" % target)
    cat_map[spid] = rid
parts[RELS % 2] = serialize(rt)

# 返回按钮 -> 第2页
back = {3: IDS["back_btns"][0], 4: IDS["back_btns"][1], 5: IDS["back_btns"][2]}
back_rid = {}
for n, spid in back.items():
    rt = load_rels(n)
    rid = add_rel(rt, SLIDE_REL, "../slides/slide2.xml")
    back_rid[n] = rid
    parts[RELS % n] = serialize(rt)

def add_hlink(slide_tree, spid, rid):
    for cNv in slide_tree.iter("{%s}cNvPr" % P):
        if cNv.get("id") == str(spid):
            old = cNv.find("{%s}hlinkClick" % A)
            if old is not None: cNv.remove(old)
            hl = etree.SubElement(cNv, "{%s}hlinkClick" % A)
            hl.set("{%s}id" % R, rid)
            hl.set("action", "ppaction://hlinksldjump")
            return True
    return False

# ---------------- 3 & 4. 切换 + 动画 ----------------
TRANS = {
    1: "<p:fade/>",
    2: '<p:push dir="u"/>',
    3: '<p:wipe dir="l"/>',
    4: "<p:fade/>",
    5: '<p:push dir="l"/>',
    6: '<p:wipe dir="u"/>',
}

def effect_par(cid, spid, cls, preset, node_type, delay, subtype="0"):
    """生成单个动画效果的 p:par 节点。cid 为顶层效果 cTn 起点，返回(节点, 下一个id)。"""
    n = cid
    par = el("par")
    cTn = el("cTn", id=n, fill="hold")
    conds = el("stCondLst")
    cond = el("cond", delay=("indefinite" if node_type == "clickEffect" else str(delay)))
    conds.append(cond); cTn.append(conds)
    child = el("childTnLst")
    # 内层两层 par
    par2 = el("par"); cTn2 = el("cTn", id=n+1, fill="hold")
    c2 = el("stCondLst"); c2.append(el("cond", delay="0")); cTn2.append(c2)
    child2 = el("childTnLst")
    par3 = el("par"); cTn3 = el("cTn", id=n+2, presetID=preset, presetClass=cls,
                                presetSubtype=subtype, fill="hold", grpId="0", nodeType=node_type)
    c3 = el("stCondLst"); c3.append(el("cond", delay="0")); cTn3.append(c3)
    beh = el("childTnLst")
    if cls == "entr":
        beh.append(set_vis(spid, "visible"))
        ae = el("animEffect", transition="in", filter="fade")
        bh = el("bhvr"); tgt = el("tgtEl"); t = el("spTgt", spid=spid); tgt.append(t); bh.append(tgt); ae.append(bh)
        beh.append(ae)
    elif cls == "emph":
        sc = el("animScale")
        bh = el("bhvr"); tgt = el("tgtEl"); t = el("spTgt", spid=spid); tgt.append(t); bh.append(tgt)
        al = el("attrNameLst")
        for nm in ("ppt_w", "ppt_h"):
            an = el("attrName"); an.text = nm; al.append(an)
        bh.append(al)
        sc.append(bh)
        by = el("by"); sp = el("sp", amt="120000", pow="100000"); by.append(sp); sc.append(by)
        beh.append(sc)
    elif cls == "path":
        am = el("animMotion", origin="layout", path="M 0 0 L 1 0 Z", pathEditMode="relative", rCtr="0")
        bh = el("bhvr"); tgt = el("tgtEl"); t = el("spTgt", spid=spid); tgt.append(t); bh.append(tgt); am.append(bh)
        al = el("attrNameLst")
        for nm in ("ppt_x", "ppt_y"):
            an = el("attrName"); an.text = nm; al.append(an)
        bh.append(al)
        beh.append(am)
    elif cls == "exit":
        ae = el("animEffect", transition="out", filter="fade")
        bh = el("bhvr"); tgt = el("tgtEl"); t = el("spTgt", spid=spid); tgt.append(t); bh.append(tgt); ae.append(bh)
        beh.append(ae)
        beh.append(set_vis(spid, "hidden"))
    cTn3.append(beh)
    par3.append(cTn3); child2.append(par3); cTn2.append(child2); par2.append(cTn2)
    child.append(par2); cTn.append(child); par.append(cTn)
    return par, n + 3

def set_vis(spid, val):
    st = el("set")
    bh = el("bhvr"); tgt = el("tgtEl"); t = el("spTgt", spid=spid); tgt.append(t); bh.append(tgt)
    al = el("attrNameLst"); an = el("attrName"); an.text = "style.visibility"; al.append(an); bh.append(al)
    st.append(bh)
    to = el("to"); sv = el("strVal", val=val); to.append(sv); st.append(to)
    return st

# 每页动画配置: (spid, cls, preset, nodeType, delay)
ANIM = {
    1: [(IDS["s1_pic"], "entr", 10, "clickEffect", 0)],
    3: [(IDS["s3_pics"][0], "entr", 10, "clickEffect", 0),
        (IDS["s3_pics"][1], "entr", 10, "afterEffect", 300)],
    4: [(IDS["s4_pics"][0], "emph", 6, "afterEffect", 0),
        (IDS["s4_pics"][1], "path", 1, "afterEffect", 0),
        (IDS["s4_pics"][2], "exit", 10, "afterEffect", 300)],
    5: [(IDS["s5_pic"], "entr", 10, "afterEffect", 0)],
    6: [(IDS["s6_pic"], "entr", 10, "clickEffect", 0)],
}

def build_timing(effects, audio_nodes=None):
    nid = 3
    timing = el("timing")
    tnLst = el("tnLst")
    par_root = el("par")
    root_cTn = el("cTn", id=1, dur="indefinite", restart="never", nodeType="tmRoot")
    root_child = el("childTnLst")
    seq = el("seq", concurrent="1", nextAc="seek")
    seq_cTn = el("cTn", id=2, dur="indefinite", nodeType="mainSeq")
    seq_child = el("childTnLst")
    for spid, cls, preset, nt, delay in effects:
        p, nid = effect_par(nid, spid, cls, preset, nt, delay)
        seq_child.append(p)
    seq_cTn.append(seq_child)
    # prev/next 条件
    prev = el("prevCondLst"); pc = el("cond", evt="onPrev", delay="0"); pt = el("tgtEl"); pt.append(el("spTgt", spid="0")); pc.append(pt); prev.append(pc)
    nxt = el("nextCondLst"); nc = el("cond", evt="onNext", delay="0"); nt2 = el("tgtEl"); nt2.append(el("spTgt", spid="0")); nc.append(nt2); nxt.append(nc)
    seq.append(seq_cTn); seq.append(prev); seq.append(nxt)
    root_child.append(seq)
    if audio_nodes:
        for an in audio_nodes:
            root_child.append(an)
    root_cTn.append(root_child)
    par_root.append(root_cTn); tnLst.append(par_root); timing.append(tnLst)
    return timing

def audio_node(spid, rid_audio, rid_media, autoplay=True, loop=True, icon_rid=None):
    nid = 300
    node = el("audio")
    cm = el("cMediaNode")
    reps = ' repeatCount="indefinite"' if loop else ""
    cTn = etree.fromstring(
        ('<p:cTn xmlns:p="%s" id="%d" fill="hold" display="0"%s>'
         '<p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>') % (P, nid, reps))
    cm.append(cTn)
    tgt = el("tgtEl"); t = el("spTgt", spid=spid); tgt.append(t); cm.append(tgt)
    node.append(cm)
    return node

# ---------------- 处理每张幻灯片 ----------------
for n in range(1, 7):
    tree = parse("ppt/slides/slide%d.xml" % n)
    # 超链接
    if n == 2:
        for spid, rid in cat_map.items(): add_hlink(tree, spid, rid)
    if n in back:
        add_hlink(tree, back[n], back_rid[n])
    # 切换
    cSld = tree.find("p:cSld", NS)
    old_tr = tree.find("p:transition", NS)
    if old_tr is not None: tree.remove(old_tr)
    tr = etree.fromstring(
        ('<p:transition xmlns:p="%s" advClick="1" advTm="3000">%s</p:transition>') % (P, TRANS[n]))
    # 顺序：cSld, clrMapOvr, transition, timing
    clr = tree.find("p:clrMapOvr", NS)
    clr.addnext(tr)
    # 动画
    audio = []
    if n == 1:
        audio.append(audio_node(101, None, None))
    if n == 2:
        audio.append(audio_node(102, None, None, autoplay=False))
    timing = build_timing(ANIM.get(n, []), audio)
    old_tm = tree.find("p:timing", NS)
    if old_tm is not None: tree.remove(old_tm)
    tr.addnext(timing)
    parts["ppt/slides/slide%d.xml" % n] = serialize(tree)

# ---------------- 5. 嵌入音频媒体 + 音频框 ----------------
# 媒体文件
parts["ppt/media/audio1.wav"] = open(os.path.join(AUD, "01-背景音乐.wav"), "rb").read()
parts["ppt/media/audio2.wav"] = open(os.path.join(AUD, "02-点击音效.wav"), "rb").read()

# 内容类型补 wav
ct = parse("[Content_Types].xml")
if not any(d.get("Extension") == "wav" for d in ct.findall("{%s}Default" % CT)):
    etree.SubElement(ct, "{%s}Default" % CT, Extension="wav", ContentType="audio/wav")
parts["[Content_Types].xml"] = serialize(ct)

# s1 rels: audio1 + media + 海报(复用 image1.jpg)
rt1 = load_rels(1)
rid_a1 = add_rel(rt1, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio", "../media/audio1.wav")
rid_m1 = add_rel(rt1, MEDIA, "../media/audio1.wav")
parts[RELS % 1] = serialize(rt1)

# s2 rels: audio2 + media + 海报图(复制 image1.jpg)
parts["ppt/media/image_audio.jpg"] = parts["ppt/media/image1.jpg"]
rt2 = load_rels(2)
rid_a2 = add_rel(rt2, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio", "../media/audio2.wav")
rid_m2 = add_rel(rt2, MEDIA, "../media/audio2.wav")
rid_icon2 = add_rel(rt2, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", "../media/image_audio.jpg")
parts[RELS % 2] = serialize(rt2)

def audio_pic(spid, name, rid_audio, rid_media, rid_icon, x, y, cx, cy):
    xml = (
        '<p:pic xmlns:p="{p}" xmlns:a="{a}" xmlns:r="{r}">'
        '<p:nvPicPr><p:cNvPr id="{spid}" name="{name}">'
        '<p:hlinkClick r:id="" action="ppaction://media"/></p:cNvPr>'
        '<p:cNvPicPr/><p:nvPr>'
        '<a:audioFile r:link="{ra}"/>'
        '<p:extLst><p:ext uri="{{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}}">'
        '<p14:media xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" r:embed="{rm}"/>'
        '</p:ext></p:extLst></p:nvPr></p:nvPicPr>'
        '<p:blipFill><a:blip r:embed="{ri}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        '<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
    ).format(p=P, a=A, r=R, spid=spid, name=name, ra=rid_audio, rm=rid_media, ri=rid_icon,
             x=x, y=y, cx=cx, cy=cy)
    return etree.fromstring(xml)

# 音频图标放右下角，0.6in
ICON_W = Inches(0.6); ICON_H = Inches(0.6)
# s1
t1 = parse("ppt/slides/slide1.xml")
spTree1 = t1.find("p:cSld/p:spTree", NS)
# 海报复用已有封面图 rId3
spTree1.append(audio_pic(101, "背景音乐", rid_a1, rid_m1, "rId3",
                        Inches(12.3), Inches(6.7), ICON_W, ICON_H))
parts["ppt/slides/slide1.xml"] = serialize(t1)
# s2
t2 = parse("ppt/slides/slide2.xml")
spTree2 = t2.find("p:cSld/p:spTree", NS)
spTree2.append(audio_pic(102, "点击音效", rid_a2, rid_m2, rid_icon2,
                        Inches(12.3), Inches(6.7), ICON_W, ICON_H))
parts["ppt/slides/slide2.xml"] = serialize(t2)

# ---------------- 写回新包 ----------------
tmp = DST + ".tmp"
zout = zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED)
for n, data in parts.items():
    zout.writestr(n, data)
zout.close()
shutil.move(tmp, DST)
print("阶段B完成：母版/链接/切换/动画/音频已写入")
print("包内文件数:", len(parts))
