# -*- coding: utf-8 -*-
"""任务二：中国高铁（图文混排）评分程序（满分 100 分）。

评分条目严格对齐《中国高铁排版要求及分值-2.txt》：
1 纸张与背景 10　2 左侧文本框 10　3 右侧文本框 10　4 主艺术字 10　5 竖排艺术字 8
6 横向标题 10　　7 左侧形状 10　　8 右侧形状 10　　9 高度与对齐 2
10 装饰图片 5　　11 群山高铁 5　　12 卡通图 5　　　13 透明色 5　　= 100 分

说明：WPS 保存的形状/艺术字/图片写法与 Office 有差异（例如“对角圆角矩形”常被写成
自定义几何 custGeom、图片“设置透明色”写成 a14:backgroundRemoval），因此这里按
“效果是否达到”判断，允许不同写法，避免学生做对了却判错。
"""
import re
import sys
import zipfile
from pathlib import Path

DIR = Path(__file__).resolve().parent
for _p in (Path.cwd(), DIR.parent, DIR):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))
try:
    from score_core import (Ctx, Doc, mk_result, safe_check, selftest,  # noqa: E402
                            close, font_hit, size_hit, run_student_app)
except ImportError as exc:
    raise SystemExit("找不到 score_core.py：请把评分核心文件放在本程序同级目录或上一级目录。") from exc

from xml.etree import ElementTree as ET  # noqa: E402

DOC = "中国高铁领跑世界.docx"
REF = "辅助资料/中国高铁（图文混排）（参考答案）-2.docx"

# ---------------------------------------------------------------- 命名空间
NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "v": "urn:schemas-microsoft-com:vml",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "a14": "http://schemas.microsoft.com/office/drawing/2010/main",
}


def q(tag, prefix_map=NS):
    p, name = tag.split(":")
    return "{%s}%s" % (prefix_map[p], name)


W_P, W_R, W_T, W_RPR, W_PPR = q("w:p"), q("w:r"), q("w:t"), q("w:rPr"), q("w:pPr")
A_LUM = q("a:lum")
A14_REMOVAL = q("a14:backgroundRemoval")

# 颜色集合（十六进制大写）
BLUE_LIGHT = {"BDD6EE", "B4C7E7", "BDD7EE", "9DC3E6", "8FAADC", "D6E4F0", "DEEAF6"}
GREEN_TXT = {"00B050", "008000", "00A650", "00A651", "2E7D32", "00FF00", "33CC33"}
BLUE_DEEP = {"0070C0", "0000FF", "002060", "1F4E79", "2E75B6", "0070C0", "0563C1"}
BLUE_LINE = {"00B0F0", "9DC3E6", "B4C6E7", "5B9BD5", "41B0E0", "00B0F0", "8EA9DB"}
GREEN_LINE = {"92D050", "C5E0B4", "A9D08E", "70AD47", "92D050", "A9D18E"}


# ---------------------------------------------------------------- 文档解析
def _attrs(el):
    return dict(el.attrib) if el is not None else {}


def _txt(el):
    return "".join((t.text or "") for t in el.iter(W_T)) if el is not None else ""


class Para:
    """一个 w:p（正文段落或文本框内段落）的格式信息。"""

    def __init__(self, el):
        self.el = el
        self.runs = []
        self.text = ""
        ppr = el.find(W_PPR)
        pr = _attrs(ppr)
        self.jc = None
        self.line = None
        self.line_rule = None
        self.ind = {}
        self.num_id = None
        self.ilvl = 0
        if ppr is not None:
            jc = ppr.find(q("w:jc"))
            self.jc = _attrs(jc).get(q("w:val"))
            sp = ppr.find(q("w:spacing"))
            if sp is not None:
                a = _attrs(sp)
                self.line = a.get(q("w:line"))
                self.line_rule = a.get(q("w:lineRule"))
            ind = ppr.find(q("w:ind"))
            if ind is not None:
                self.ind = {k.split("}")[-1]: v for k, v in _attrs(ind).items()}
            np_ = ppr.find(q("w:numPr"))
            if np_ is not None:
                nid = np_.find(q("w:numId"))
                lv = np_.find(q("w:ilvl"))
                self.num_id = _attrs(nid).get(q("w:val"))
                self.ilvl = int(_attrs(lv).get(q("w:val")) or 0)
        for r in el.findall(W_R):
            self.runs.append(Run(r))
        self.text = "".join(r.text for r in self.runs)

    # 行距（磅）：固定值
    def line_pt(self):
        try:
            return round(int(self.line) / 20.0, 2) if self.line else None
        except (TypeError, ValueError):
            return None

    def fixed_line(self):
        return (str(self.line_rule or "").lower() in ("exact", "exactly")) and self.line_pt() is not None

    def ind_chars(self, key):
        v = self.ind.get(key)
        try:
            return int(v) / 100.0 if v is not None else None
        except (TypeError, ValueError):
            return None


class Run:
    """一个 w:r：字体、字号、加粗、颜色、底纹、发光等。"""

    def __init__(self, el):
        self.el = el
        self.text = "".join((t.text or "") for t in el.findall(W_T))
        rpr = el.find(W_RPR)
        self.fonts = {}
        self.size = None
        self.bold = False
        self.color = None
        self.theme_color = None
        self.shd = None
        self.shd_theme = None      # 底纹用主题色时只有 themeFill，没有 w:fill
        self.glow = False
        self.glow_rad = None
        self.glow_color = None
        if rpr is None:
            return
        rf = rpr.find(q("w:rFonts"))
        if rf is not None:
            self.fonts = {k.split("}")[-1]: v for k, v in _attrs(rf).items()}
        sz = rpr.find(q("w:sz"))
        if sz is not None:
            try:
                self.size = int(_attrs(sz).get(q("w:val"))) / 2.0
            except (TypeError, ValueError):
                self.size = None
        self.bold = rpr.find(q("w:b")) is not None
        c = rpr.find(q("w:color"))
        if c is not None:
            a = _attrs(c)
            self.color = (a.get(q("w:val")) or "").upper() or None
            self.theme_color = a.get(q("w:themeColor"))
        shd = rpr.find(q("w:shd"))
        if shd is not None:
            a = _attrs(shd)
            self.shd = (a.get(q("w:fill")) or "").upper() or None
            # WPS 用主题色做底纹时可能只写 themeFill（fill="auto"），这里一并记下
            self.shd_theme = a.get(q("w:themeFill"))
        glow = rpr.find(q("w14:glow"))
        if glow is not None:
            self.glow = True
            self.glow_rad = _attrs(glow).get(q("w14:rad"))
            sc = glow.find(q("w14:schemeClr"))
            sr = glow.find(q("w14:srgbClr"))
            self.glow_color = (_attrs(sc).get(q("w14:val")) if sc is not None
                               else _attrs(sr).get(q("w14:val")))

    def font(self):
        return (self.fonts.get("eastAsia") or self.fonts.get("ascii")
                or self.fonts.get("hAnsi") or "")

    def color_hit(self, palette, schemes=()):
        if self.color and self.color.lstrip("#").upper() in palette:
            return True
        if self.shd and self.shd.lstrip("#").upper() in palette:
            return True
        if self.theme_color and str(self.theme_color).lower() in schemes:
            return True
        # 底纹用主题色（themeFill="accent5" + themeFillTint）也算设了该颜色
        if self.shd_theme and str(self.shd_theme).lower() in schemes:
            return True
        return False

    def glow_hit(self, schemes=("accent2", "accent6"), rad_range=(25000, 90000)):
        if not self.glow:
            return False
        ok_rad = True
        try:
            if self.glow_rad not in (None, ""):
                ok_rad = rad_range[0] <= float(self.glow_rad) <= rad_range[1]
        except (TypeError, ValueError):
            ok_rad = True
        ok_color = True
        if self.glow_color:
            s = str(self.glow_color)
            ok_color = s.lower() in schemes or s.upper() in ("ED7D31", "FFC000", "F4B183")
        return ok_rad and ok_color


class Shape:
    """一个浮动对象（文本框 / 艺术字 / 图片）。"""

    def __init__(self, drawing, order):
        self.xml = ET.tostring(drawing, encoding="unicode")
        self.order = order
        anchor = drawing.find(q("wp:anchor"))
        self.inline = False
        if anchor is None:
            anchor = drawing.find(q("wp:inline"))
            self.inline = True
        a = _attrs(anchor)
        self.behind = str(a.get("behindDoc", "0")) in ("1", "true")
        try:
            self.z = int(a.get("relativeHeight") or 0)
        except (TypeError, ValueError):
            self.z = 0
        self.wrap = "inline" if self.inline else "none"
        for tag in ("wrapNone", "wrapSquare", "wrapTight", "wrapThrough", "wrapTopAndBottom"):
            if anchor is not None and anchor.find(q("wp:" + tag)) is not None:
                self.wrap = tag.replace("wrap", "").lower()
                break
        ext = anchor.find(q("wp:extent")) if anchor is not None else None
        ea = _attrs(ext)
        self.cx = float(ea.get("cx") or 0)
        self.cy = float(ea.get("cy") or 0)
        self.x = self.y = None
        self.x_rel = self.y_rel = None
        if anchor is not None:
            for tag, attr in (("wp:positionH", "x"), ("wp:positionV", "y")):
                node = anchor.find(q(tag))
                if node is None:
                    continue
                rel = _attrs(node).get("relativeFrom")
                off = node.find(q("wp:posOffset"))
                val = None
                if off is not None and (off.text or "").strip():
                    try:
                        val = float(off.text)
                    except ValueError:
                        val = None
                setattr(self, attr, val)
                setattr(self, attr + "_rel", rel)

        wsp = drawing.find(".//" + q("wps:wsp"))
        sp_pr = wsp.find(q("wps:spPr")) if wsp is not None else None
        self.is_shape = wsp is not None
        self.txbox = wsp.find(q("wps:txbx")) is not None if wsp is not None else False
        body_pr = wsp.find(q("wps:bodyPr")) if wsp is not None else None
        ba = _attrs(body_pr)
        self.vert = ba.get("vert")
        warp = body_pr.find(q("a:prstTxWarp")) if body_pr is not None else None
        self.warp = _attrs(warp).get("prst")
        self.flip_h = False
        self.geom = None
        self.freeform = False
        self.fill = None
        self.line = {}
        self.paras = []
        self.has_pic = False
        self.pic_rid = None
        self.pic_geom = None
        self.lum = None
        self.removal = False
        self.descr = ""
        self.name = ""

        if sp_pr is not None:
            self._read_sppr(sp_pr)
        if wsp is not None:
            content = wsp.find(q("wps:txbx"))
            if content is not None:
                for p in content.iter(W_P):
                    self.paras.append(Para(p))
        pic = drawing.find(".//" + q("pic:pic"))
        if pic is not None:
            self.has_pic = True
            blip = pic.find(".//" + q("a:blip"))
            self.pic_rid = _attrs(blip).get(q("r:embed")) if blip is not None else None
            if blip is not None:
                lum = blip.find(A_LUM)
                self.lum = _attrs(lum) if lum is not None else None
                self.removal = (blip.find(".//" + A14_REMOVAL) is not None or
                                "backgroundRemoval" in ET.tostring(blip, encoding="unicode"))
            sp = pic.find(q("pic:spPr"))
            if sp is not None:
                geom = sp.find(q("a:prstGeom"))
                self.pic_geom = _attrs(geom).get("prst") if geom is not None else None
            self._read_sppr(sp, picture=True)
        doc_pr = drawing.find(".//" + q("wp:docPr"))
        if doc_pr is not None:
            self.name = _attrs(doc_pr).get("name") or ""
            self.descr = _attrs(doc_pr).get("descr") or ""

    def _read_sppr(self, sp_pr, picture=False):
        xfrm = sp_pr.find(q("a:xfrm"))
        if xfrm is not None:
            self.flip_h = str(_attrs(xfrm).get("flipH", "0")) in ("1", "true")
            ext = xfrm.find(q("a:ext"))
            ea = _attrs(ext)
            if ea.get("cx"):
                self.cx = float(ea.get("cx"))
            if ea.get("cy"):
                self.cy = float(ea.get("cy"))
        geom = sp_pr.find(q("a:prstGeom"))
        self.geom = _attrs(geom).get("prst") if geom is not None else None
        self.freeform = sp_pr.find(q("a:custGeom")) is not None
        for child in list(sp_pr):
            tag = child.tag.split("}")[-1]
            if tag in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill"):
                self.fill = tag
                break
        ln = sp_pr.find(q("a:ln"))
        if ln is not None:
            la = _attrs(ln)
            self.line = {"w": la.get("w"), "cmpd": la.get("cmpd")}
            if ln.find(q("a:noFill")) is not None:
                self.line["none"] = True
            dash = ln.find(q("a:prstDash"))
            self.line["dash"] = _attrs(dash).get("val") if dash is not None else None
            color = ln.find(q("a:solidFill"))
            if color is not None:
                sr = color.find(q("a:srgbClr"))
                sc = color.find(q("a:schemeClr"))
                if sr is not None:
                    self.line["color"] = (_attrs(sr).get("val") or "").upper()
                elif sc is not None:
                    self.line["scheme"] = _attrs(sc).get("val")

    # ---- 便捷属性
    def text(self):
        return "".join(p.text for p in self.paras).strip()

    def x_cm(self, page_left=1.27):
        if self.x is None:
            return None
        v = self.x / 360000.0
        return round(v + (page_left if self.x_rel in ("margin", "column") else 0), 2)

    def y_cm(self, page_top=1.27):
        if self.y is None:
            return None
        v = self.y / 360000.0
        return round(v + (page_top if self.y_rel in ("margin", "column") else 0), 2)

    def w_cm(self):
        return round(self.cx / 360000.0, 2)

    def h_cm(self):
        return round(self.cy / 360000.0, 2)

    def line_pt(self):
        try:
            return round(float(self.line.get("w")) / 12700.0, 2)
        except (TypeError, ValueError):
            return None

    def line_color_hit(self, palette, schemes=()):
        c = self.line.get("color")
        if c and c in palette:
            return True
        s = self.line.get("scheme")
        return bool(s and str(s).lower() in schemes)


class RichDoc:
    """在 Doc 之上补充浮动对象、背景渐变、项目符号等解析。"""

    def __init__(self, path):
        self.path = Path(path)
        self.doc = Doc(self.path)
        with zipfile.ZipFile(str(self.path)) as z:
            self.xml = z.read("word/document.xml").decode("utf-8", "ignore")
            try:
                self.num_xml = z.read("word/numbering.xml").decode("utf-8", "ignore")
            except KeyError:
                self.num_xml = ""
        self.root = ET.fromstring(self.xml.encode("utf-8"))
        self.body = self.root.find(q("w:body"))
        self.shapes = []
        # 只认 mc:Choice 里的 drawing（WPS 的 Fallback 是同一对象的 VML 副本，重复计数会判错）
        for i, drawing in enumerate(self.root.iter(q("w:drawing"))):
            try:
                self.shapes.append(Shape(drawing, i))
            except Exception:
                continue
        if not self.shapes:  # 极老的文件只有 VML
            self._shapes_from_vml()
        self.paras = []
        for p in self.body.iter(W_P) if self.body is not None else []:
            self.paras.append(Para(p))

    def _shapes_from_vml(self):
        for i, sh in enumerate(self.root.iter(q("v:shape"))):
            obj = Shape.__new__(Shape)
            obj.xml = ET.tostring(sh, encoding="unicode")
            obj.order, obj.inline, obj.behind, obj.z, obj.wrap = i, False, False, 0, "none"
            obj.cx = obj.cy = 0.0
            obj.x = obj.y = obj.x_rel = obj.y_rel = None
            obj.is_shape = True
            obj.txbox = sh.find(q("v:textbox")) is not None
            obj.vert = None
            obj.warp = None
            obj.flip_h = "flip:x" in (sh.get("style") or "") + str(sh.attrib)
            obj.geom = sh.get("o:spt")
            obj.freeform = False
            obj.fill = None
            obj.line = {}
            obj.paras = [Para(p) for p in sh.iter(W_P)]
            obj.has_pic = False
            obj.pic_rid = obj.pic_geom = obj.lum = obj.descr = obj.name = None
            obj.removal = False
            self.shapes.append(obj)

    # ---- 文档级
    def sect(self):
        node = self.root.find(".//" + q("w:sectPr"))
        return _attrs(node)

    def page(self):
        sect = self.root.find(".//" + q("w:sectPr"))
        sz = _attrs(sect.find(q("w:pgSz")) if sect is not None else None)
        mar = _attrs(sect.find(q("w:pgMar")) if sect is not None else None)
        w = float(sz.get(q("w:w")) or 0) / 567.0
        h = float(sz.get(q("w:h")) or 0) / 567.0
        return {
            "w_cm": round(w, 2), "h_cm": round(h, 2),
            "orient": sz.get(q("w:orient")),
            "top": round(float(mar.get(q("w:top")) or 0) / 567.0, 2),
            "bottom": round(float(mar.get(q("w:bottom")) or 0) / 567.0, 2),
            "left": round(float(mar.get(q("w:left")) or 0) / 567.0, 2),
            "right": round(float(mar.get(q("w:right")) or 0) / 567.0, 2),
        }

    def background_fill(self):
        node = self.root.find(q("w:background") + "/" + q("v:background") + "/" + q("v:fill"))
        return _attrs(node) if node is not None else {}

    # ---- 文本对象
    def text_shapes(self):
        return [s for s in self.shapes if s.paras and not s.has_pic]

    def shape_with(self, *keywords):
        for s in self.text_shapes():
            t = s.text()
            if all(k in t for k in keywords):
                return s
        return None

    def bullets(self):
        """numId → (字符, 颜色, 字体)。"""
        out = {}
        if not self.num_xml.strip():
            return out
        try:
            root = ET.fromstring(self.num_xml.encode("utf-8"))
        except ET.ParseError:
            return out
        abs_map = {}
        for an in root.findall(q("w:abstractNum")):
            aid = _attrs(an).get(q("w:abstractNumId"))
            lvl = an.find(q("w:lvl"))
            if lvl is None:
                continue
            t = _attrs(lvl.find(q("w:lvlText"))).get(q("w:val")) if lvl.find(q("w:lvlText")) is not None else ""
            rpr = lvl.find(q("w:rPr"))
            color = None
            font = None
            if rpr is not None:
                cn = rpr.find(q("w:color"))
                color = (_attrs(cn).get(q("w:val")) or "").upper() if cn is not None else None
                rf = rpr.find(q("w:rFonts"))
                font = _attrs(rf).get(q("w:ascii")) if rf is not None else None
            abs_map[aid] = (t or "", color, font)
        for num in root.findall(q("w:num")):
            nid = _attrs(num).get(q("w:numId"))
            aid = _attrs(num.find(q("w:abstractNumId"))).get(q("w:val"))
            if aid in abs_map:
                out[nid] = abs_map[aid]
        return out


# ---------------------------------------------------------------- 工具
def pick(ctx):
    """把 Ctx 转成 RichDoc（失败时抛异常交给 safe_check 兜底）。"""
    if getattr(ctx, "_rich", None) is None:
        ctx._rich = RichDoc(ctx.path)
    return ctx._rich


def is_bullet_symbol(ch):
    """项目符号字符：WPS/Word 常写成 Wingdings 私有区字符（如 0xF075、0xF0A8）。
    这里只用于判断“项目符号的字符是不是 ◆”，手打的 ◆ 不在此判定范围内。"""
    if not ch:
        return False
    for c in str(ch).strip():
        if c in "◆❖◈♦◇":
            return True
        if 0xE000 <= ord(c) <= 0xF8FF:  # 私有区：符号字体字符
            return True
    return False


def para_of(shape, keyword="", first=False):
    """取文本包含 keyword 的段落；first=True 时取第一段。"""
    if shape is None:
        return None
    for p in shape.paras:
        if first:
            return p
        if keyword and keyword in p.text:
            return p
    return None


def run_of(para, keyword):
    if para is None:
        return None
    for r in para.runs:
        if keyword in r.text and r.text.strip():
            return r
    return None


def all_runs(shape):
    out = []
    for p in (shape.paras if shape else []):
        out.extend(p.runs)
    return out


def key_runs(shape, keys, extra_paras=()):
    """在文本框（或正文段落）里为每个关键词找到对应 run。

    提示语在正文中间也可能出现（如“…踏入快速铁路和高速铁路的开端”），
    所以先找“段落开头就是该关键词”的 run，再退一步按包含匹配，避免认错。
    """
    pools = list(shape.paras) if shape is not None else list(extra_paras)
    found = {}
    for strict in (True, False):
        for p in pools:
            for k in keys:
                if k in found:
                    continue
                for r in p.runs:
                    t = r.text.strip()
                    if not t:
                        continue
                    if (strict and t.startswith(k)) or (not strict and k in t):
                        found[k] = r
                        break
    return found


def body_of(shape):
    """文本框正文段落（跳过“顶部空一行”的空段和标题段）。"""
    if shape is None:
        return []
    return [p for p in shape.paras if p.text.strip()]


# ---------------------------------------------------------------- 1 纸张与背景
def c1_page(ctx):
    d = pick(ctx)
    pg = d.page()
    bg = d.background_fill()
    flat = " ".join("%s=%s" % (k, v) for k, v in bg.items()).upper()
    landscape = pg["w_cm"] > pg["h_cm"] or str(pg.get("orient") or "").lower() == "landscape"
    a4 = close(pg["w_cm"], 29.7, 0.6) and close(pg["h_cm"], 21.0, 0.6)
    margins = all(close(pg[k], 1.27, 0.12) for k in ("top", "bottom", "left", "right"))
    gradient = "TYPE=GRADIENT" in flat
    color2 = re.search(r'COLOR2="?#?([0-9A-F]{6})', flat)
    c2 = color2.group(1) if color2 else ""
    color2_ok = c2 in ("F9F5F6",)
    color1 = re.search(r'COLOR="?#?([0-9A-F]{6})', flat)
    c1v = color1.group(1) if color1 else ""
    color1_ok = (not c1v) or c1v in ("FFFFFF",)  # 缺省即“颜色1-默认（白）”
    angle = re.search(r'\bANGLE="?(-?\d+)', flat)
    horizontal = (not angle) or angle.group(1) in ("0",)
    now = "未设置背景" if not bg else f"type={bg.get('type')}、颜色2={c2 or '默认'}"
    tests = [
        (a4 and landscape,
         f"纸张不是 A4 横向（当前 {pg['w_cm']}×{pg['h_cm']} 厘米，方向 {pg.get('orient') or '纵向'}）", 2.5),
        (margins,
         f"页边距不是上下左右都为 1.27 厘米（当前 上{pg['top']} 下{pg['bottom']} 左{pg['left']} 右{pg['right']}）", 2.5),
        (gradient, f"页面背景不是“渐变”填充（当前 {now}）", 1.5),
        (color2_ok, f"渐变的颜色2不是 RGB(249,245,246)（当前 {c2 or '未取到'}）", 1),
        (horizontal, "渐变方向不是“水平”", 1),
        (color1_ok, f"渐变的颜色1不是默认色（当前 {c1v}）", 1.5),
    ]
    return mk_result(10, tests,
                     advice="；".join(m for ok, m, _ in tests if not ok) +
                     "。正确操作：页面布局→纸张大小 A4、纸张方向 横向；页边距全部改为 1.27 厘米；"
                     "设计→页面背景→渐变→水平、双色，颜色1 用默认，颜色2 自定义 RGB 249、245、246。")


# ---------------------------------------------------------------- 2 左侧文本框
LEFT_KEYS = ("预备阶段", "过渡阶段", "快速铁路", "高速铁路")


def c2_left(ctx):
    d = pick(ctx)
    sh = d.shape_with("预备阶段")
    holder = sh if sh is not None else None
    para = para_of(holder, "预备阶段") if holder else None
    if para is None:
        for p in d.paras:
            if "预备阶段" in p.text:
                para = p
                break
    runs = all_runs(holder) or (para.runs if para else [])
    fonts = [r.font() for r in runs if r.text.strip()]
    fa = fonts[0] if fonts else ""
    font_ok = bool(fonts) and sum(1 for f in fonts if font_hit(f, "楷体") or not f) / len(fonts) >= 0.8
    size_ok = bool(runs) and sum(1 for r in runs if r.text.strip() and
                                 (size_hit(r.size, "四号", 14) or r.size is None)) >= max(1, len([r for r in runs if r.text.strip()]) * 0.8)
    before_ok = after_ok = ind_ok = line_ok = False
    first_empty = False
    if para is not None:
        b = para.ind_chars("leftChars")
        before_ok = b is not None and close(b, 3.37, 0.15)
        a = para.ind_chars("rightChars")
        after_ok = a is not None and close(a, -0.4, 0.15)
        f = para.ind_chars("firstLineChars")
        ind_ok = f is not None and close(f, 2.0, 0.15)
        line_ok = para.fixed_line() and close(para.line_pt(), 24, 0.6)
    if holder is not None and holder.paras:
        first_empty = not holder.paras[0].text.strip()

    bold_n = color_n = 0
    for k, r in key_runs(holder, LEFT_KEYS, d.paras).items():
        if r.bold:
            bold_n += 1
        if r.color_hit(BLUE_LIGHT, ("accent5",)):
            color_n += 1

    tests = [
        (sh is not None, "没有找到左侧文本框（“预备阶段…”那段文字应放在文本框里）", 1.2),
        (font_ok, f"左侧文字不是华文楷体/楷体（当前 {fa or '未设置'}；楷体类都算对：楷体_GB2312、行楷、霞鹜文楷等）", 1.5),
        (size_ok, "左侧文字不是四号（14 磅）", 1),
        (before_ok, "左侧段落“文本之前”不是 3.37 字符", 1),
        (after_ok, "左侧段落“文本之后”不是 -0.4 字符", 1),
        (ind_ok, "左侧段落首行缩进不是 2 字符", 1),
        (line_ok, "左侧段落行距不是固定值 24 磅", 1.5),
        (first_empty, "左侧文本框顶部没有空一行", 0.8),
        (bold_n >= 4, f"“预备阶段：”等 4 处文字没有都加粗（当前 {bold_n}/4）", 0.5),
        (color_n >= 4, f"4 处文字的底纹颜色不是“矢车菊蓝，着色5，浅色60%”（当前 {color_n}/4）", 0.5),
    ]
    return mk_result(10, tests,
                     advice="；".join(m for ok, m, _ in tests if not ok) +
                     "。正确操作：把“预备阶段…”4 段文字放进文本框，字体华文楷体、四号；"
                     "段落→缩进和间距：文本之前 3.37 字符、文本之后 -0.4 字符、首行缩进 2 字符、"
                     "行距固定值 24 磅；文本框顶部先留一个空行；4 处提示语加粗并设底纹颜色"
                     "（开始→底纹→其他颜色→主题色“矢车菊蓝，着色5，浅色60%”；"
                     "用字体颜色设成同一种蓝也算对）。")


# ---------------------------------------------------------------- 3 右侧文本框
RIGHT_KEYS = ("世界最密", "世界建造标准", "荣获多项", "世界首条智能")


def c3_right(ctx):
    d = pick(ctx)
    sh = d.shape_with("世界最密") or d.shape_with("世界建造标准")
    para = para_of(sh, "世界最密") if sh else None
    if para is None:
        for p in d.paras:
            if "世界最密" in p.text:
                para = p
                break
    runs = all_runs(sh) or (para.runs if para else [])
    fonts = [r.font() for r in runs if r.text.strip()]
    fa = fonts[0] if fonts else ""
    font_ok = bool(fonts) and sum(1 for f in fonts if font_hit(f, "仿宋") or not f) / len(fonts) >= 0.8
    size_ok = bool(runs) and sum(1 for r in runs if r.text.strip() and
                                 (size_hit(r.size, "四号", 14) or r.size is None)) >= max(1, len([r for r in runs if r.text.strip()]) * 0.8)
    before_ok = after_ok = line_ok = False
    if para is not None:
        b = para.ind_chars("leftChars")
        before_ok = b is not None and close(b, -0.5, 0.15)
        a = para.ind_chars("rightChars")
        after_ok = a is not None and close(a, -2.0, 0.15)
        line_ok = para.fixed_line() and close(para.line_pt(), 24, 0.6)
    bold_n = color_n = 0
    for k, r in key_runs(sh, RIGHT_KEYS, d.paras).items():
        if r.bold:
            bold_n += 1
        if r.color_hit(GREEN_TXT, ("accent6",)):
            color_n += 1
    # 项目符号：只认“真正的项目符号/编号”（numPr → numbering 里的绿色 ◆）。
    # 手打的 ◆ 不算——本题考察的是项目符号功能的用法。
    bullets = d.bullets()
    bullet_n = typed_n = 0
    for p in (body_of(sh) or []):
        hit = False
        if p.num_id and p.num_id != "0":
            ch, color, font = bullets.get(p.num_id, ("", None, None))
            hit = is_bullet_symbol(ch) and (color in GREEN_TXT if color else True)
            if hit and font and "wingding" not in str(font).lower() and not is_bullet_symbol(ch):
                hit = False
        if hit:
            bullet_n += 1
        elif p.runs and is_bullet_symbol(p.runs[0].text[:2]):
            typed_n += 1  # 手打的符号：不给分，单独提示

    tests = [
        (sh is not None, "没有找到右侧文本框（“世界最密…”那段文字应放在文本框里）", 1.2),
        (font_ok, f"右侧文字不是华文仿宋/仿宋（当前 {fa or '未设置'}；仿宋类都算对：仿宋_GB2312、方正仿宋等）", 1.5),
        (size_ok, "右侧文字不是四号（14 磅）", 1),
        (before_ok, "右侧段落“文本之前”不是 -0.5 字符", 0.75),
        (after_ok, "右侧段落“文本之后”不是 -2 字符", 0.75),
        (line_ok, "右侧段落行距不是固定值 24 磅", 1.5),
        (bold_n >= 4 and color_n >= 4,
         f"4 处提示语没有都设成绿色加粗（加粗 {bold_n}/4，绿色 {color_n}/4）", 1.5),
        (bullet_n >= 4,
         ("有 %d 段是手打的“◆”，不算项目符号（当前真正用项目符号的 %d/4 段）" % (typed_n, bullet_n)
          if typed_n else f"没有给每一段加绿色 ◆ 项目符号（当前 {bullet_n}/4 段）"), 3),
    ]
    return mk_result(10, tests,
                     advice="；".join(m for ok, m, _ in tests if not ok) +
                     "。注意：手打的“◆”不得分，必须用“开始→项目符号”功能设置。正确操作："
                     "先删掉手打的 ◆，再选中这 4 段→开始→项目符号→自定义，"
                     "字符选 Wingdings 的 ◆，颜色设绿色。")


# ---------------------------------------------------------------- 4 主艺术字
def c4_wordart(ctx):
    d = pick(ctx)
    arts = [s for s in d.text_shapes() if s.warp]
    sh = next((s for s in arts if "中国高铁领跑世界" in s.text()), None)
    if sh is None:
        sh = next((s for s in d.text_shapes() if "中国高铁领跑世界" in s.text()), None)
    runs = all_runs(sh)
    main = next((r for r in runs if "中国高铁领跑世界" in r.text), runs[0] if runs else None)
    font_ok = bool(main) and font_hit(main.font(), "黑体")
    size_ok = bool(main) and size_hit(main.size, 48, "初号", tol=1.2)
    style_ok = bool(main) and (main.bold or main.color_hit(("262626", "000000", "404040"),
                                                           ("text1", "tx1", "dk1")))
    ax = (sh.xml if sh else "").lower()
    outline_ok = "textoutline" in ax or "w:outline" in ax
    shadow_ok = "shadow" in ax
    warp_ok = bool(sh and str(sh.warp).lower() in ("textdoublewave1", "textwave1", "textdoublewave2"))
    center_ok = False
    if sh is not None:
        p = para_of(sh, "中国高铁领跑世界") or (sh.paras[0] if sh.paras else None)
        if p is not None and str(p.jc).lower() == "center":
            center_ok = True
        pg = d.page()
        usable = pg["w_cm"] - pg["left"] - pg["right"]
        x = sh.x_cm(pg["left"])
        w = sh.w_cm()
        if x is not None and usable > 0 and abs(x + w / 2 - pg["w_cm"] / 2) <= 1.5:
            center_ok = True

    tests = [
        (sh is not None, "没有找到艺术字“中国高铁领跑世界”（要用艺术字，不是普通文字）", 3),
        (font_ok, f"主艺术字字体不是黑体（当前 {main.font() if main else '未设置'}）", 2),
        (size_ok, f"主艺术字字号不是 48 磅（当前 {main.size if main else '未设置'}）", 2),
        (style_ok, "主艺术字样式不是“填充-黑色，文本1，轮廓-背景1，清晰阴影-着色5”", 0.8),
        (outline_ok and shadow_ok, "主艺术字缺少文字轮廓或阴影效果", 0.7),
        (warp_ok, f"主艺术字“转换”效果不是双波形1（当前 {sh.warp if sh else '无'}）", 1),
        (center_ok, "主艺术字没有在页面上方水平居中", 0.5),
    ]
    return mk_result(10, tests,
                     advice="；".join(m for ok, m, _ in tests if not ok) +
                     "。正确操作：插入→艺术字，输入“中国高铁领跑世界”，字体黑体、48 磅；"
                     "在艺术字样式里选“填充-黑色，文本1，轮廓-背景1，清晰阴影-着色5”；"
                     "文字效果→转换→双波形→双波形1；最后把整行设置为居中（或拖动到页面上方居中）。")


# ---------------------------------------------------------------- 5 竖排艺术字
def c5_vertical(ctx):
    d = pick(ctx)
    sh = d.shape_with("中国高速铁路发展历程")
    runs = all_runs(sh)
    main = next((r for r in runs if "中国高速铁路发展历程" in r.text), runs[0] if runs else None)
    font_ok = bool(main) and font_hit(main.font(), "琥珀")
    color_ok = bool(main) and (main.color_hit(BLUE_DEEP, ("accent1", "accent5", "hyperlink")))
    vert_ok = False
    if sh is not None:
        if str(sh.vert or "").lower() in ("eavert", "vert", "mongolianvert", "vert270"):
            vert_ok = True
        elif sh.h_cm() and sh.w_cm() and sh.h_cm() / max(sh.w_cm(), 0.01) >= 2.5:
            vert_ok = True  # 形状很窄很高 → 竖排
    tests = [
        (sh is not None, "没有找到竖排艺术字“中国高速铁路发展历程”", 2.5),
        (font_ok, f"竖排艺术字字体不是华文琥珀（当前 {main.font() if main else '未设置'}）", 2),
        (color_ok, f"竖排艺术字颜色不是蓝色（当前 {main.color if main else '未设置'}）", 2),
        (vert_ok, "竖排艺术字没有设为竖排（文字→文字方向→垂直）", 1.5),
    ]
    return mk_result(8, tests,
                     advice="；".join(m for ok, m, _ in tests if not ok) +
                     "。正确操作：在左侧文本区域插入艺术字“中国高速铁路发展历程”，"
                     "字体华文琥珀、颜色蓝色，文字方向设为竖排（或插入竖排文本框）。")


# ---------------------------------------------------------------- 6 横向标题
def c6_title(ctx):
    d = pick(ctx)
    right = d.shape_with("世界最密") or d.shape_with("世界建造标准")
    pools = [right] if right is not None else d.text_shapes()
    para = None
    for s in pools:
        p = para_of(s, "中国高速铁路发展成就")
        if p is not None:
            para = p
            break
    if para is None:
        for p in d.paras:
            if "中国高速铁路发展成就" in p.text:
                para = p
                break
    r = run_of(para, "中国高速铁路发展成就")
    font_ok = bool(r) and font_hit(r.font(), "行楷")
    size_ok = bool(r) and size_hit(r.size, 30, tol=1.0)
    color_ok = bool(r) and r.color_hit(GREEN_TXT, ("accent6",))
    glow_ok = bool(r) and r.glow_hit()
    center_ok = bool(para) and str(para.jc).lower() == "center"
    above_ok = False
    if right is not None and para is not None:
        above_ok = right.paras.index(para) <= 1 if para in right.paras else False
    tests = [
        (para is not None and right is not None,
         "没有在右侧文本框上方找到横向标题“中国高速铁路发展成就”", 2.5),
        (above_ok, "标题文字不在右侧文本框的第一段（应放在文本框最上方）", 0.5),
        (font_ok, f"标题字体不是华文行楷（当前 {r.font() if r else '未设置'}）", 2),
        (size_ok, f"标题字号不是 30 磅（当前 {r.size if r else '未设置'}）", 2),
        (color_ok, f"标题颜色不是绿色（当前 {r.color if r else '未设置'}）", 1.5),
        (glow_ok, "标题没有添加“发光-橙色，5 磅发光，着色2”效果", 1),
        (center_ok, "标题没有水平居中", 0.5),
    ]
    return mk_result(10, tests,
                     advice="；".join(m for ok, m, _ in tests if not ok) +
                     "。正确操作：在右侧文本框最上方输入“中国高速铁路发展成就”，"
                     "字体华文行楷、30 磅、绿色、居中；文字效果→发光→橙色，5 磅发光，着色2。")


# ---------------------------------------------------------------- 7/8 形状
def _shape_side(d, keyword):
    return d.shape_with(keyword) if keyword else None


def c7_left_shape(ctx):
    d = pick(ctx)
    sh = d.shape_with("预备阶段")
    if sh is None:
        return mk_result(10, [(False, "没有找到左侧文本框（形状）", 10)],
                         advice="没有找到左侧文本框。正确操作：先做出左侧文本框，再把形状改为“对角圆角矩形”。")
    geom = str(sh.geom or "")
    diag_ok = (geom in ("round2DiagRect", "snip2DiagRect")) or sh.freeform or geom not in ("rect", "")
    fill_ok = sh.fill == "noFill"
    color_ok = sh.line_color_hit(BLUE_LINE, ("accent5", "accent1"))
    dbl_ok = str(sh.line.get("cmpd") or "") in ("dbl", "thickThinSmallGap", "thinThickSmallGap")
    dash_ok = str(sh.line.get("dash") or "") in ("dashDot", "lgDashDot", "sysDashDot", "dashDotDot")
    width_ok = close(sh.line_pt(), 1.0, 0.3)
    tests = [
        (diag_ok, f"左侧文本框形状不是“对角圆角矩形”（当前 {geom or '未改形状'}）", 3),
        (fill_ok, "左侧形状不是“无填充色”", 2),
        (color_ok, f"左侧形状线条颜色不是浅蓝色（当前 {sh.line.get('color') or sh.line.get('scheme') or '未设置'}）", 2),
        (dbl_ok, "左侧形状线条不是双线", 1.5),
        (dash_ok and width_ok,
         f"左侧形状线条不是“划线-点”样式、1 磅（当前 {sh.line.get('dash') or '实线'}、{sh.line_pt() or '默认'} 磅）", 1.5),
    ]
    return mk_result(10, tests,
                     advice="；".join(m for ok, m, _ in tests if not ok) +
                     "。正确操作：选中左侧文本框→绘图工具/形状格式→更改形状→对角圆角矩形；"
                     "形状填充设为“无填充”；形状轮廓：颜色浅蓝色、粗细 1 磅、"
                     "线型选双线、短线类型选“划线-点”。")


def c8_right_shape(ctx):
    d = pick(ctx)
    sh = d.shape_with("世界最密") or d.shape_with("世界建造标准")
    if sh is None:
        return mk_result(10, [(False, "没有找到右侧文本框（形状）", 10)],
                         advice="没有找到右侧文本框。正确操作：先做出右侧文本框，再把形状改为“对角圆角矩形”并水平翻转。")
    geom = str(sh.geom or "")
    # 以“对角圆角矩形”（round2DiagRect）为准；老版本“剪去同侧角的矩形”写法也一并认同，
    # WPS 有时把外形存成自定义几何（freeform），同样给分。
    geom_ok = (geom in ("round2DiagRect", "snip2DiagRect", "snip2SameRect", "round2SameRect")) or sh.freeform
    flip_ok = sh.flip_h
    fill_ok = sh.fill == "noFill"
    color_ok = sh.line_color_hit(GREEN_LINE, ("accent6",))
    dbl_ok = str(sh.line.get("cmpd") or "") in ("dbl", "thickThinSmallGap", "thinThickSmallGap")
    dash_ok = str(sh.line.get("dash") or "") in ("dashDot", "lgDashDot", "sysDashDot", "dashDotDot")
    width_ok = close(sh.line_pt(), 1.0, 0.3)
    tests = [
        (geom_ok, f"右侧文本框形状不是“对角圆角矩形”（当前 {geom or '未改形状'}）", 3),
        (flip_ok, "右侧形状没有设置“水平翻转”", 2),
        (fill_ok, "右侧形状不是“无填充色”", 1.5),
        (color_ok, f"右侧形状线条颜色不是浅绿色（当前 {sh.line.get('color') or sh.line.get('scheme') or '未设置'}）", 1.5),
        (dbl_ok, "右侧形状线条不是双线", 1),
        (dash_ok and width_ok, "右侧形状线条不是“划线-点”样式、1 磅", 1),
    ]
    return mk_result(10, tests,
                     advice="；".join(m for ok, m, _ in tests if not ok) +
                     "。正确操作：选中右侧文本框→更改形状→对角圆角矩形；"
                     "形状格式→排列→旋转→水平翻转；填充“无填充”；轮廓：浅绿色、1 磅、双线、划线-点。")


# ---------------------------------------------------------------- 9 高度与对齐
def c9_align(ctx):
    d = pick(ctx)
    left = d.shape_with("预备阶段")
    right = d.shape_with("世界最密") or d.shape_with("世界建造标准")
    if left is None or right is None:
        return mk_result(2, [(False, "左右文本框没有同时找到，无法比较高度和对齐", 2)],
                         advice="先做出左右两个文本框，再把它们的高度设为一样并且底部对齐。")
    dh = abs(left.h_cm() - right.h_cm())
    lb = (left.y or 0) + left.cy
    rb = (right.y or 0) + right.cy
    db = abs(lb - rb) / 360000.0
    tests = [
        (dh <= 0.5, f"左右文本框高度不一致（差 {round(dh, 2)} 厘米）", 1),
        (db <= 0.5, f"左右文本框底部没有对齐（相差 {round(db, 2)} 厘米）", 1),
    ]
    return mk_result(2, tests,
                     advice="；".join(m for ok, m, _ in tests if not ok) +
                     "。正确操作：同时选中两个文本框→形状格式→大小，把高度改成相同数值；"
                     "再点“对齐→底端对齐”。")


# ---------------------------------------------------------------- 10-13 图片
def _pics(d):
    return [s for s in d.shapes if s.has_pic]


def c10_deco(ctx):
    d = pick(ctx)
    pg = d.page()
    pics = [s for s in _pics(d) if not s.behind and s.pic_geom != "ellipse"]
    pics = sorted(pics, key=lambda s: s.w_cm())[:3]
    floating = [s for s in pics if s.wrap == "none" and not s.behind]
    xs = sorted(x for x in (s.x_cm(pg["left"]) for s in pics) if x is not None)
    left_ok = mid_ok = right_ok = False
    if len(xs) >= 3:
        left_ok = xs[0] <= pg["w_cm"] * 0.35
        mid_ok = pg["w_cm"] * 0.3 <= xs[len(xs) // 2] <= pg["w_cm"] * 0.75
        right_ok = xs[-1] >= pg["w_cm"] * 0.6
    top_ok = all((s.y_cm(pg["top"]) or 0) <= 9 for s in pics) and bool(pics)
    removal = [s for s in pics if s.removal]
    tests = [
        (len(pics) >= 3, f"页面上的装饰图片不足 3 张（梅花、花瓣、礼花，当前 {len(pics)} 张）", 1.5),
        (len(floating) >= 3, "装饰图片不是都设成了“浮于文字上方”", 2),
        (left_ok and mid_ok and right_ok, "三张装饰图片没有分布在左上、中间、右上", 1),
        (top_ok, "装饰图片没有放在页面上部", 0.5),
    ]
    return mk_result(5, tests,
                     advice="；".join(m for ok, m, _ in tests if not ok) +
                     "。正确操作：插入梅花、花瓣、礼花三张图片，分别拖到左上、中间、右上；"
                     "每张图片的“环绕文字”都设为“浮于文字上方”。")


def c11_mountain(ctx):
    d = pick(ctx)
    pg = d.page()
    pics = _pics(d)
    right = d.shape_with("世界最密") or d.shape_with("世界建造标准")
    ellipse = next((s for s in pics if s.pic_geom == "ellipse"), None)
    sh = ellipse or next((s for s in pics if s.lum and float(s.lum.get("bright") or 0) >= 40000), None)
    if sh is None:
        sh = next((s for s in pics if s.w_cm() >= 8 and not s.behind), None)
    geom_ok = bool(sh and sh.pic_geom == "ellipse")
    lum_ok = False
    if sh is not None and sh.lum:
        try:
            lum_ok = float(sh.lum.get("bright") or 0) >= 40000 and float(sh.lum.get("contrast") or 0) <= -20000
        except (TypeError, ValueError):
            lum_ok = False
    pos_ok = False
    if sh is not None and right is not None:
        x = sh.x_cm(pg["left"])
        y = sh.y_cm(pg["top"])
        ry = right.y_cm(pg["top"])
        pos_ok = (x is not None and x >= pg["w_cm"] * 0.42 and
                  y is not None and ry is not None and y <= ry + 1.0)
    below_ok = False
    if sh is not None and right is not None:
        below_ok = (sh.z and right.z and sh.z < right.z) or (sh.order < right.order)
    tests = [
        (sh is not None, "没有找到“群山高铁”图片", 1),
        (geom_ok, "群山高铁没有“剪辑为椭圆形”", 1.5),
        (lum_ok, "群山高铁没有设置“颜色-冲蚀”效果", 1.5),
        (pos_ok, "群山高铁没有放在右侧文本框的上方", 0.5),
        (below_ok, "群山高铁没有“置于文本框下层”（应在文本框下面）", 0.5),
    ]
    return mk_result(5, tests,
                     advice="；".join(m for ok, m, _ in tests if not ok) +
                     "。正确操作：插入“群山高铁.jpg”，图片格式→裁剪→裁剪为形状→椭圆；"
                     "颜色→冲蚀；拖到右侧文本框上方，右键“置于底层/下移一层”，让它垫在文本框下面。")


def c12_cartoon(ctx):
    d = pick(ctx)
    pg = d.page()
    pics = _pics(d)
    sh = next((s for s in pics if s.behind), None)
    behind_ok = sh is not None
    bottom_ok = False
    size_ok = False
    if sh is not None:
        bottom = (sh.y_cm(pg["top"]) or 0) + sh.h_cm()
        bottom_ok = bottom >= pg["h_cm"] * 0.82
        size_ok = 8 <= sh.w_cm() <= 30
    tests = [
        (behind_ok, "没有找到“衬于文字下方”的图片（高铁卡通图）", 2),
        (bottom_ok, "高铁卡通图没有放在页面底部", 2),
        (size_ok, f"高铁卡通图大小不合适（当前宽 {sh.w_cm() if sh else 0} 厘米）", 1),
    ]
    return mk_result(5, tests,
                     advice="；".join(m for ok, m, _ in tests if not ok) +
                     "。正确操作：插入“高铁卡通图.png”，调整到合适大小（占页面下方约一角），"
                     "环绕文字设为“衬于文字下方”，再拖到页面底部对齐。")


def c13_transparent(ctx):
    d = pick(ctx)
    pics = _pics(d)
    n = sum(1 for s in pics if s.removal)
    tests = [
        (n >= 1, "所有图片都没有设置“透明色”（图片颜色→设置透明色）", 2),
        (n >= 3, f"设置透明色的图片不足 3 张（当前 {n} 张）", 3),
    ]
    return mk_result(5, tests,
                     advice="；".join(m for ok, m, _ in tests if not ok) +
                     "。正确操作：单击图片→图片格式→颜色→设置透明色，再点一下图片的白色背景；"
                     "梅花、花瓣、礼花三张图都要设置。")


TASK = {
    "name": "任务二-中国高铁（图文混排）",
    "dir": DIR,
    "doc_file": DOC,
    "answer_ext": [".docx"],
    "aux": [
        {"label": "排版要求及分值", "file": "辅助资料/中国高铁排版要求及分值-2.txt"},
        {"label": "文字素材", "file": "素材/文字素材.txt"},
        {"label": "群山高铁.jpg", "file": "素材/群山高铁.jpg"},
        {"label": "高铁卡通图.png", "file": "素材/高铁卡通图.png"},
        {"label": "一枝梅花.png", "file": "素材/一枝梅花.png"},
        {"label": "花瓣.png", "file": "素材/花瓣.png"},
        {"label": "礼花.png", "file": "素材/礼花.png"},
    ],
    "checks": [
        {"key": "c1", "title": "1·纸张与背景", "max": 10, "func": c1_page,
         "req": ["1、纸张（共10分）",
                 "1）A4，横向，上下左右页边距都为 1.27 厘米。（5分）",
                 "2）背景填充：渐变、水平、双色，颜色1-默认，颜色2-RGB 249,245,246。（5分）"]},
        {"key": "c2", "title": "2·左侧文本框", "max": 10, "func": c2_left,
         "req": ["2、文字与段落（共70分）",
                 "1）左侧文本框：华文楷体（或楷体类：楷体_GB2312、行楷 等），四号；文本之前 3.37 字符、文本之后 -0.4 字符、",
                 "首行缩进 2 字符、行距固定值 24 磅；“预备阶段：”等 4 处文字加粗并设底纹颜色“矢车菊蓝，着色5，浅色60%”；",
                 "顶部空一行。（10分）"]},
        {"key": "c3", "title": "3·右侧文本框", "max": 10, "func": c3_right,
         "req": ["2）右侧文本框：华文仿宋（或仿宋类：国标仿宋、仿宋_GB2312 等），四号；文本之前 -0.5 字符、文本之后 -2 字符；",
                 "行距固定值 24 磅（四号＝14 磅，允许 0.2 磅误差）；“世界最密、最长的高速铁路网：”等 4 处文字为绿色加粗；",
                 "每一段添加绿色项目符号 ◆（必须用“项目符号”功能，手打符号不得分）。（10分）"]},
        {"key": "c4", "title": "4·主艺术字", "max": 10, "func": c4_wordart,
         "req": ["3）正上方添加艺术字“中国高铁领跑世界”：黑体（或黑体类：微软雅黑、国标黑体、等线 等），48 磅，",
                 "样式“填充-黑色，文本1，轮廓-背景1，清晰阴影-着色5”，转换-双波形1，水平居中。（10分）"]},
        {"key": "c5", "title": "5·竖排艺术字", "max": 8, "func": c5_vertical,
         "req": ["4）左侧文本区域添加艺术字“中国高速铁路发展历程”，华文琥珀字体，蓝色，竖排。（8分）"]},
        {"key": "c6", "title": "6·横向标题", "max": 10, "func": c6_title,
         "req": ["5）右侧文本框上方添加横向标题“中国高速铁路发展成就”，华文行楷（楷体类亦可），30 磅，绿色，",
                 "发光-橙色 5pt 发光 着色2，水平居中。（10分）"]},
        {"key": "c7", "title": "7·左侧形状", "max": 10, "func": c7_left_shape,
         "req": ["6）左侧文本框变为“对角圆角矩形”，无填充色，线条浅蓝色、双线、划线-点、1 磅。（10分）"]},
        {"key": "c8", "title": "8·右侧形状", "max": 10, "func": c8_right_shape,
         "req": ["7）右侧文本框变为“对角圆角矩形”，水平翻转，无填充色，线条浅绿色、双线、划线-点、1 磅。（10分）"]},
        {"key": "c9", "title": "9·高度与对齐", "max": 2, "func": c9_align,
         "req": ["8）左右 2 个文本框高度设置一样，底部对齐。（2分）"]},
        {"key": "c10", "title": "10·装饰图片", "max": 5, "func": c10_deco,
         "req": ["3、图片（共20分）",
                 "1）梅花、花瓣、礼花适当分布于页面左上、中间、右上角合适位置，都浮于文字上方。（5分）"]},
        {"key": "c11", "title": "11·群山高铁", "max": 5, "func": c11_mountain,
         "req": ["2）插入图片“群山高铁.jpg”，剪辑为椭圆形，放在右侧文本框上方，置于文本框下层，",
                 "色彩-冲蚀。（5分）"]},
        {"key": "c12", "title": "12·高铁卡通图", "max": 5, "func": c12_cartoon,
         "req": ["3）“高铁卡通图.png”，调整为合适大小，衬于文字下方，放置于页面底部对齐。（5分）"]},
        {"key": "c13", "title": "13·图片透明色", "max": 5, "func": c13_transparent,
         "req": ["4）所有图片都设置背景为透明色。（5分）"]},
    ],
}

if __name__ == "__main__":
    if "--selftest" in sys.argv:
        selftest(TASK, REF)
    elif "--dump" in sys.argv:
        target = Path(sys.argv[sys.argv.index("--dump") + 1]) if len(sys.argv) > sys.argv.index("--dump") + 1 \
            else DIR / REF
        rd = RichDoc(target)
        print("页面:", rd.page())
        print("背景:", rd.background_fill())
        print("项目符号:", rd.bullets())
        for s in rd.shapes:
            print("-" * 70)
            print(f"#{s.order} 图={s.has_pic} 形状={s.is_shape} 文本框={s.txbox} "
                  f"位置=({s.x_cm()},{s.y_cm()}) 大小=({s.w_cm()}x{s.h_cm()}) "
                  f"wrap={s.wrap} behind={s.behind} z={s.z}")
            print(f"    geom={s.geom} freeform={s.freeform} flipH={s.flip_h} fill={s.fill} "
                  f"line={s.line} linept={s.line_pt()}")
            print(f"    warp={s.warp} vert={s.vert} 图片: geom={s.pic_geom} lum={s.lum} 透明={s.removal}")
            for p in s.paras:
                print(f"    P jc={p.jc} line={p.line}/{p.line_rule}({p.line_pt()}pt) ind={p.ind} num={p.num_id}")
                print(f"      文本={p.text[:40]!r}")
                for r in p.runs:
                    if r.text.strip():
                        print(f"      r: {r.text[:16]!r} font={r.font()} sz={r.size} b={r.bold} "
                              f"color={r.color}/{r.theme_color} shd={r.shd} glow={r.glow}/{r.glow_rad}")
    else:
        run_student_app(TASK)
