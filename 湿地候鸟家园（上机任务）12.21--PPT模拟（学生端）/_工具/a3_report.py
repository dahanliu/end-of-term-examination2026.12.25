# -*- coding: utf-8 -*-
"""参考答案结构精简报告：每页形状/几何/超链接/切换/动画/音频视频。"""
import re
import zipfile
import xml.etree.ElementTree as ET

P = r"F:\2026.09事物\教学\AI生成期末模拟卷\湿地候鸟家园（上机任务）12.21\湿地候鸟家园（参考答案）1221.pptx"
NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
}
for k, v in NS.items():
    ET.register_namespace(k, v)
Q = lambda t: "{%s}%s" % (NS["p"], t)
A = lambda t: "{%s}%s" % (NS["a"], t)
R = lambda t: "{%s}%s" % (NS["r"], t)
CM = 360000.0


def rels(z, part):
    base = part.rsplit("/", 1)[0]
    name = "%s/_rels/%s.rels" % (base, part.rsplit("/", 1)[1])
    out = {}
    if name in z.namelist():
        for e in ET.fromstring(z.read(name)):
            out[e.get("Id")] = (e.get("Target"), e.get("Type"), e.get("TargetMode"))
    return out


def cm(v):
    try:
        return round(int(v) / CM, 2)
    except Exception:
        return v


def txt(el):
    return "".join(t.text or "" for t in el.iter(A("t")))


def shapes_report(node, out, depth=0):
    for ch in node:
        if ch.tag in (Q("sp"), Q("pic"), Q("graphicFrame"), Q("grpSp"), Q("cxnSp")):
            c = ch.find(".//" + Q("cNvPr"))
            ph = ch.find(".//" + Q("ph"))
            xf = ch.find("./" + Q("spPr") + "/" + A("xfrm")) or ch.find(
                "./" + Q("grpSpPr") + "/" + A("xfrm")) or ch.find(".//" + A("xfrm"))
            geo = ""
            if xf is not None:
                o, e = xf.find(A("off")), xf.find(A("ext"))
                if o is not None and e is not None:
                    geo = "x=%s y=%s w=%s h=%s" % (cm(o.get("x")), cm(o.get("y")),
                                                   cm(e.get("cx")), cm(e.get("cy")))
            prst = ch.find(".//" + A("prstGeom"))
            info = "  " * depth + "[%s] id=%s name=%r kind=%s ph=%s %s prst=%s text=%r" % (
                ch.tag.split("}")[1], c.get("id") if c is not None else "?",
                c.get("name") if c is not None else "", ch.tag.split("}")[1],
                ((ph.get("type") or "obj") + "/" + (ph.get("idx") or "0")) if ph is not None else "-",
                geo, prst.get("prst") if prst is not None else "-", txt(ch)[:70])
            out.append(info)
            hk = ch.find(".//" + A("hlinkClick"))
            if hk is not None:
                out.append("  " * depth + "    hlink: rid=%r action=%r" % (hk.get(R("id")), hk.get("action")))
            for m in ch.iter():
                if m.tag in (A("audioFile"), A("videoFile")):
                    out.append("  " * depth + "    %s link=%s" % (m.tag.split("}")[1], m.get(R("link"))))
                if m.tag.endswith("}media"):
                    trim = m.find("p14:trim", NS)
                    out.append("  " * depth + "    p14:media embed=%s trim=%s" % (
                        m.get(R("embed")),
                        (trim.get("start"), trim.get("end")) if trim is not None else None))
            if ch.tag == Q("grpSp"):
                shapes_report(ch, out, depth + 1)


def anim_report(tree, out):
    timing = tree.find(Q("timing"))
    if timing is None:
        out.append("  (无 timing)")
        return
    for ctn in timing.iter(Q("cTn")):
        pid, pcl, psu = ctn.get("presetID"), ctn.get("presetClass"), ctn.get("presetSubtype")
        if not pid:
            continue
        tgt = ctn.find(".//" + Q("spTgt"))
        filt = ctn.find(".//" + A("animEffect"))
        path = ctn.find(".//" + A("animMotion"))
        tos = [s.get("val") for s in ctn.iter(A("strVal"))]
        out.append("  anim id=%s preset=%s/%s/%s node=%s grp=%s delay=%s tgt=%s filter=%s path=%s "
                   "accel=%s decel=%s autoRev=%s vals=%s" % (
                       ctn.get("id"), pid, pcl, psu, ctn.get("nodeType"), ctn.get("grpId"),
                       (ctn.find(Q("stCondLst")).find(Q("cond")).get("delay")
                        if ctn.find(Q("stCondLst")) is not None else "?"),
                       tgt.get("spid") if tgt is not None else "?",
                       filt.get("filter") if filt is not None else "-",
                       path.get("path") if path is not None else "-",
                       ctn.get("accel"), ctn.get("decel"), ctn.get("autoRev"),
                       tos[:6]))
    for ad in timing.iter(Q("audio")):
        m = ad.find(Q("cMediaNode"))
        ctn = m.find(Q("cTn")) if m is not None else None
        tgt = m.find(".//" + Q("spTgt")) if m is not None else None
        out.append("  audioNode vol=%s numSld=%s repeat=%s delay=%s tgt=%s" % (
            m.get("vol"), m.get("numSld"), ctn.get("repeatCount") if ctn is not None else "-",
            (ctn.find(Q("stCondLst")).find(Q("cond")).get("delay") if ctn is not None else "-"),
            tgt.get("spid") if tgt is not None else "?"))
    for vd in timing.iter(Q("video")):
        m = vd.find(Q("cMediaNode"))
        out.append("  videoNode fullScreen=%s vol=%s" % (
            (m.get("fullScreen") if m is not None else "-"), (m.get("vol") if m is not None else "-")))


with zipfile.ZipFile(P) as z:
    pres = ET.fromstring(z.read("ppt/presentation.xml"))
    rel = rels(z, "ppt/presentation.xml")
    order = []
    for sid in pres.find(Q("sldIdLst")).findall(Q("sldId")):
        order.append("ppt/" + rel[sid.get(R("id"))][0].replace("../", ""))
    print("幻灯片顺序:", order)
    for i, part in enumerate(order, 1):
        tree = ET.fromstring(z.read(part))
        out = ["", "=" * 25 + " 第%d张 %s" % (i, part)]
        lay = rels(z, part)
        for rid, (tg, ty, *_ ) in lay.items():
            if ty.endswith("slideLayout"):
                lname = ET.fromstring(z.read("ppt/slideLayouts/" + tg.split("/")[-1]))
                csld = lname.find(Q("cSld"))
                out.append("  layout=%s  name=%r type=%s" % (tg, csld.get("name"), lname.get("type")))
        tr = tree.find(Q("transition"))
        mc = tree.find("{%s}AlternateContent" % NS["mc"])
        if tr is not None:
            kids = [c.tag.split("}")[1] for c in tr]
            out.append("  transition: %s dur(p14)=%s advTm=%s advClick=%s" % (
                kids, tr.get("{%s}dur" % NS["p14"]), tr.get("advTm"), tr.get("advClick")))
        else:
            out.append("  transition: 无" + ("（在 AlternateContent 里）" if mc is not None else ""))
        body = tree.find(Q("cSld")).find(Q("spTree"))
        shapes_report(body, out)
        anim_report(tree, out)
        print("\n".join(out))
