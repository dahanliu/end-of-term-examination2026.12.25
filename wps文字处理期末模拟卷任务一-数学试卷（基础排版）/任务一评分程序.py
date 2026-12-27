# -*- coding: utf-8 -*-
"""任务一：数学试卷（基础文字排版）评分程序（满分 30 分）。

评分条目严格对齐《WPS文字处理期末模拟卷·任务一要求及分值说明.docx》：
1 页面设置与背景 4　2 页眉与页码 5　3 字符格式 5　4 段落格式 4
5 表格 5　　　　　6 数学公式 3　7 分栏 2　　8 段落边框 2　　= 30 分
"""
import re
import sys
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

DOC = "任务一-数学试卷（学生作答）.docx"

# ---------------------------------------------------------------- 小工具
GREEN = ("00b050", "00ff00", "008000", "92d050", "green")


def twip_cm(v):
    try:
        return round(int(v) * 2.54 / 1440, 2)
    except (TypeError, ValueError):
        return None


def sect_prs(d):
    """文档里所有分节属性块（含节内 sectPr）。"""
    return re.findall(r"<w:sectPr\b.*?</w:sectPr>", d.xml, re.S)


def run_of(para, keyword=""):
    """取段落中文字包含 keyword 的 run（取不到就退回第一个 run）。"""
    if para is None or not para.runs:
        return None
    for r in para.runs:
        if keyword and keyword in r.text:
            return r
    return para.runs[0]


def run_xml(run):
    if run is None:
        return ""
    try:
        return run._r.xml
    except Exception:
        return ""


def para_ex(pred):
    return [p for p in pred]


def body_paras(d, skip=(0, 1)):
    """正文段落（去掉主标题、副标题）。"""
    out = []
    for i, p in enumerate(d.paragraphs):
        if i in skip:
            continue
        if p.text.strip():
            out.append(p)
    return out


# ---------------------------------------------------------------- 1 页面设置
def c1_page(ctx):
    d = ctx.doc
    p = d.page_setup(0)
    sec = (sect_prs(d) or [""])[0]
    mr = re.search(r"<w:pgMar[^>]*>", sec)
    right = None
    if mr:
        rm = re.search(r'w:right="(-?\d+)"', mr.group(0))
        right = twip_cm(rm.group(1)) if rm else None
    txt = d.all_text()
    need = ("二次函数", "解析式", "单项选择题", "填空题", "解答题")
    miss = [k for k in need if k not in txt]
    # 要求：页面背景颜色为 RGB(242,255,220) → F2FFDC。
    # 只判断“有没有设置背景”会把随手设的其它颜色也算通过，这里按色值核对。
    bg = d.background()
    bg_hex = str(bg.get("color") or "").strip().lstrip("#").upper()
    bg_hex = bg_hex[-6:] if len(bg_hex) >= 6 else ""
    bg_ok = bg_hex == "F2FFDC"
    bg_now = ("RGB(%d,%d,%d)" % tuple(int(bg_hex[i:i + 2], 16) for i in (0, 2, 4))
              if bg_hex else "未设置")
    tests = [
        (close(p.get("w_cm"), 21, 0.4) and close(p.get("h_cm"), 29.7, 0.4),
         f"纸张不是 A4（21×29.7 厘米，当前 {p.get('w_cm')}×{p.get('h_cm')}）", 1),
        (close(p.get("top_cm"), 2.0, 0.15) and close(p.get("bottom_cm"), 2.0, 0.15),
         f"上、下页边距不是 2 厘米（当前上 {p.get('top_cm')}、下 {p.get('bottom_cm')}）", 1),
        (close(p.get("left_cm"), 2.5, 0.15),
         f"左页边距不是 2.5 厘米（当前 {p.get('left_cm')}）", 0.5),
        (close(right, 2.0, 0.15),
         f"右页边距不是 2 厘米（当前 {right}）", 0.5),
        (bg_ok, f"页面背景颜色不是 RGB(242,255,220)（当前 {bg_now}）", 0.5),
        (not miss, "素材文字没复制完整，缺少：" + "、".join(miss), 0.5),
    ]
    return mk_result(4, tests,
                     advice="；".join(m for ok, m, _ in tests if not ok) +
                     "。正确操作：页面布局→纸张 A4、页边距上下 2 厘米/左 2.5 厘米/右 2 厘米；"
                     "设计→页面颜色→其他颜色→自定义，输入 RGB 值 242、255、220；"
                     "把素材文字完整复制过来。")


# ---------------------------------------------------------------- 2 页眉页码
def theme_font_names(d):
    """解析 theme1.xml：{'majorEA': '宋体', 'minorEA': '宋体', 'majorLatin': 'Calibri', ...}。"""
    out = {}
    for name, xml in d.parts.items():
        if not re.search(r"word/theme/theme\d+\.xml$", name):
            continue
        for kind, block in re.findall(r"<a:(majorFont|minorFont)>(.*?)</a:\1>", xml, re.S):
            k = "major" if kind.lower().startswith("major") else "minor"
            latin = re.search(r'<a:latin[^>]*typeface="([^"]*)"', block)
            ea = re.search(r'<a:ea[^>]*typeface="([^"]*)"', block)
            hans = re.search(r'<a:font[^>]*script="Hans"[^>]*typeface="([^"]*)"', block)
            out[k + "Latin"] = latin.group(1) if latin else None
            out[k + "EA"] = hans.group(1) if hans else (ea.group(1) if ea else None)
    return out


def resolve_theme(fonts, value):
    """把 majorEastAsia / minorHAnsi 解析成实际字体名（如 宋体）。"""
    if not value:
        return None
    v = str(value).lower()
    kind = "major" if v.startswith("major") else "minor"
    return fonts.get(kind + ("EA" if "eastasia" in v else "Latin"))


def block_fonts(block, fonts):
    """从一段 rPr 型 XML 取字体名（含主题字体）和字号（磅）。"""
    names = re.findall(r'w:(?:eastAsia|ascii|hAnsi)="([^"]+)"', block or "")
    for th in re.findall(r'w:(?:eastAsiaTheme|asciiTheme|hAnsiTheme)="([^"]+)"', block or ""):
        nm = resolve_theme(fonts, th)
        if nm:
            names.append(nm)
    sizes = [int(v) / 2.0 for v in re.findall(r'<w:sz w:val="(\d+)"', block or "")]
    return names, sizes


def style_block_props(d, fonts, ids):
    """按样式 id 到 styles.xml 里取它的字体与字号。"""
    st = d.parts.get("word/styles.xml") or ""
    names, sizes = [], []
    for sid in ids:
        m = re.search(r'<w:style\b[^>]*w:styleId="%s"[^>]*>(.*?)</w:style>'
                      % re.escape(str(sid)), st, re.S)
        if m:
            n, s = block_fonts(m.group(1), fonts)
            names += n
            sizes += s
    return names, sizes


def c2_header_footer(ctx):
    d = ctx.doc
    hx = "\n".join(v for k, v in d.parts.items() if re.search(r"word/header\d+\.xml$", k))
    ht_raw = "".join(re.findall(r"<w:t(?:\s[^>]*)?>(.*?)</w:t>", hx, re.S))
    ht = ht_raw.replace(" ", "")
    # 要求里写明文字必须带“ · ”这个符号（不少学生只写“基础模块数学第一册练习”），
    # 所以这里在“未去空格”的原文上判断中点符号。
    dot_ok = ("·" in ht_raw) or ("•" in ht_raw)
    # 页眉文字要求水平居中：先看页眉段落自身的 <w:jc>，
    # 没有的话再顺着段落样式（pStyle）到 styles.xml 里找，避免样式带出的居中判错。
    hdr_center = bool(re.search(r'<w:jc w:val="center"', hx))
    if not hdr_center:
        st = re.search(r'<w:pStyle w:val="([^"]+)"', hx)
        styles_xml = d.parts.get("word/styles.xml") or ""
        if st:
            sm = re.search(r'<w:style\b[^>]*w:styleId="%s".*?</w:style>' % re.escape(st.group(1)),
                           styles_xml, re.S)
            hdr_center = bool(sm and re.search(r'<w:jc w:val="center"', sm.group(0)))
    # 页眉字体按“风格类”判定（宋体类都算对：宋体 / 宋体（标题）/ 宋体（正文）/ 国标宋体…）。
    # 学生设字体的方式有三种，都要认：
    #   ① 直接选具体字体（eastAsia="宋体（标题）"）；
    #   ② 选字体列表里的“宋体 (标题)/(正文)”，实际写的是主题字体（eastAsiaTheme="majorEastAsia"）；
    #   ③ 字体/字号由段落样式、文档默认值带出来。
    th_fonts = theme_font_names(d)
    h_names, h_sizes = [], []
    for tag in re.findall(r"<w:rFonts\b[^>]*>", hx):
        n, _s = block_fonts(tag, th_fonts)
        h_names += n
    # 字号：整个页眉里写过的 <w:sz>（run 或段落标记上的都算）
    h_sizes += [int(v) / 2.0 for v in re.findall(r'<w:sz w:val="(\d+)"', hx)]
    st_ids = re.findall(r'<w:(?:rStyle|pStyle)\b[^>]*w:val="([^"]+)"', hx)
    s_names, s_sizes = style_block_props(d, th_fonts, st_ids)
    if not h_names:
        h_names += s_names
    if not h_sizes:
        h_sizes += s_sizes
    default = re.search(r"<w:rPrDefault>.*?</w:rPrDefault>",
                        d.parts.get("word/styles.xml") or "", re.S)
    if default:
        d_names, d_sizes = block_fonts(default.group(0), th_fonts)
        if not h_names:
            h_names += d_names
        if not h_sizes:
            h_sizes += d_sizes
    song = any(font_hit(n, "宋体") for n in h_names)
    small5 = any(size_hit(v, "小五", 9) for v in h_sizes)
    hline = bool(re.search(r'<w:pBdr>.*?<w:(?:bottom|top)\b[^>]*w:val="(?!none)\w+"', hx, re.S))
    margins = [twip_cm(v) for v in re.findall(r'w:header="(\d+)"', d.xml)]
    margin_ok = any(close(v, 1.0, 0.12) for v in margins if v is not None)
    ft = d.footer_text()
    # 域代码里通常带开关（如 “PAGE \* MERGEFORMAT”），不能用整串相等去比对，
    # 否则“第 x 页 / 共 y 页”做得完全正确的学生也会被判不合格（少 1 分）。
    codes = "  ".join(str(c).upper() for c in d.field_codes())
    feet_ok = ("第" in ft and "页" in ft and "共" in ft) and \
              (re.search(r"\bPAGE\b", codes) is not None and
               re.search(r"\bNUMPAGES\b", codes) is not None)
    # 提示语写明到底哪一项不符，便于学生自查（字体类别 / 字号各说各的）
    hdr_msg = "页眉文字不是宋体小五（9 磅）"
    if not song:
        now = "、".join(dict.fromkeys(n for n in h_names if n)) or "未设置"
        hdr_msg += f"：字体不是宋体类（当前 {now}）"
    if not small5:
        now = "、".join(f"{v:g}" for v in dict.fromkeys(h_sizes)) or "未设置"
        hdr_msg += f"：字号不是小五（当前 {now} 磅）"
    tests = [
        (("数学第一册练习" in ht) or ("基础模块" in ht),
         "页眉没有试卷标题文字（应为“基础模块 · 数学第一册练习”）", 0.5),
        (dot_ok,
         "页眉文字里缺少“ · ”这个符号（应写成“基础模块 · 数学第一册练习”，中间要有圆点两侧带空格）", 0.5),
        (hdr_center, "页眉文字没有水平居中", 0.5),
        (song and small5, hdr_msg, 1),
        (hline, "页眉没有横线", 1),
        (margin_ok, f"页眉上边距不是 1 厘米（当前 {margins[0] if margins else '无'} 厘米）", 0.75),
        (feet_ok, "页脚不是“第 x 页 / 共 y 页”自动页码（要用 PAGE、NUMPAGES 域）", 0.75),
    ]
    return mk_result(5, tests,
                     advice="；".join(m for ok, m, _ in tests if not ok) +
                     "。正确操作：插入→页眉页脚，输入“基础模块 · 数学第一册练习”（注意中间是“ · ”），"
                     "设宋体小五、水平居中；页面设置里把页眉边距改成 1 厘米；页眉加下框线；"
                     "页脚用“插入域”分别插入 PAGE 与 NUMPAGES，写成“第 x 页 / 共 y 页”。")


# ---------------------------------------------------------------- 3 字符格式
def c3_char(ctx):
    d = ctx.doc
    title = d.para("数学第一册练习")
    trun = run_of(title, "数学第一册练习")
    tfx = run_xml(trun)
    tf = (d.runs_fonts(title) or [{}])
    tf0 = next((f for f, r in zip(tf, title.runs) if "数学第一册练习" in r.text), tf[0]) if title else {}
    sub = d.para("考试时间")
    subf = d.runs_fonts(sub) if sub else []
    sub_pf = Doc.pformat(sub) if sub else {}

    body = body_paras(d)
    total = his = 宋 = 五 = 0
    for p in body:
        # 大题标题、"认真审题"那句不计入正文样例
        if re.match(r"^(一、|二、|三、|四、|五、)", p.text.strip()):
            continue
        for f in d.runs_fonts(p):
            total += 1
            if font_hit(f.get("name"), "宋体") or not f.get("name"):
                宋 += 1
            if size_hit(f.get("size"), "五号", 10.5) or f.get("size") is None:
                五 += 1
    body_song = total >= 5 and 宋 / total >= 0.7
    body_wu = total >= 5 and 五 / total >= 0.7

    em_p = next((p for p in d.paragraphs if "认真审题" in p.text), None)
    em_ok = False
    if em_p is not None:
        for r in em_p.runs:
            if "认真审题" in r.text or "规范书写" in r.text:
                x = run_xml(r)
                if r.font.bold and re.search(r'<w:em w:val="(?:dot|comma|circle|underDot)"', x):
                    em_ok = True
                break

    tests = [
        (title is not None and font_hit(tf0.get("name"), "黑体"),
         "主标题不是黑体（同一风格类都算对：微软雅黑、国标黑体、等线、思源黑体…）", 0.5),
        (size_hit(tf0.get("size"), "三号", 16), "主标题不是三号（16 磅）", 0.5),
        (bool(trun is not None and trun.font.bold), "主标题没有加粗", 0.5),
        (bool(re.search(r'<w:w w:val="150"', tfx)), "主标题没有设置缩放 150%", 0.5),
        (bool(re.search(r'<w:spacing w:val="100"', tfx)), "主标题字间距没有加宽 5 磅", 0.5),
        (("textOutline" in tfx) or ("<w:outline" in tfx) or
         (re.search(r'w:color="FFFFFF"', tfx) is not None and "textFill" in tfx),
         "主标题没有做成空心字（白色填充+黑色边框）", 0.5),
        (bool(subf) and any(font_hit(f.get("name"), "黑体") for f in subf) and
         any(size_hit(f.get("size"), "五号", 10.5) for f in subf) and
         str(sub_pf.get("align")).upper() == "CENTER",
         "副标题不是黑体五号且居中", 0.5),
        (body_song and body_wu,
         "正文不是宋体五号（抽样检查不通过；宋体、新宋体、宋体（正文）、国标宋体 都算对）", 0.75),
        (em_ok, "“认真审题，规范书写”没有同时设置加粗和着重号", 0.75),
    ]
    return mk_result(5, tests,
                     advice="；".join(m for ok, m, _ in tests if not ok) +
                     "。正确操作：主标题黑体三号加粗，字体对话框“高级”里缩放 150%、间距加宽 5 磅，"
                     "文字效果设空心字；副标题黑体五号居中；正文宋体五号；"
                     "选中“认真审题，规范书写”设加粗并在“字体→着重号”里选“.”。")


# ---------------------------------------------------------------- 4 段落格式
def c4_paragraph(ctx):
    d = ctx.doc
    heads = [p for p in d.paragraphs if re.match(r"^(一、|二、|三、|四、|五、)", p.text.strip())]
    hok = bool(heads)
    left_ok = hok and all(str(Doc.pformat(p).get("align") or "LEFT").upper() in ("LEFT", "JUSTIFY") for p in heads)
    bold_ok = hok and all(any(r.font.bold for r in p.runs) for p in heads)
    before_ok = hok and all(close(Doc.pformat(p).get("before_pt"), 10, 1.0) for p in heads)

    # 要求 4 的第一句：主标题和副标题各占一段，都水平居中
    big = d.para("数学第一册练习")
    sub = d.para("考试时间")
    # “各占一段”：主标题、副标题必须是两个不同段落，且互不包含对方的文字。
    # 学生常见的错法是把“数学第一册练习（考试时间：45分钟）”写在同一段里。
    sep_ok = (big is not None and sub is not None and big._p is not sub._p
              and "考试时间" not in big.text and "数学第一册练习" not in sub.text)
    center_ok = (big is not None and sub is not None and all(
        str(Doc.pformat(p).get("align") or "").upper() == "CENTER" for p in (big, sub)))

    paras = [p for p in body_paras(d) if not re.match(r"^(一、|二、|三、|四、|五、)", p.text.strip())]
    ind_ok = bool(paras) and sum(
        1 for p in paras
        if (Doc.pformat(p).get("first_chars") or 0) == 200 or
        close(Doc.pformat(p).get("first_pt"), 21, 1.5)) / len(paras) >= 0.8
    line_ok = sum(1 for p in d.paragraphs if p.text.strip() and
                  close(Doc.pformat(p).get("line"), 1.5, 0.05)) / max(
        1, len([p for p in d.paragraphs if p.text.strip()])) >= 0.8

    tests = [
        (sep_ok, "主标题和副标题没有各占一段（“数学第一册练习”与“（考试时间：45分钟）”要分成两个段落，"
                 "不要挤在同一段里）", 0.5),
        (center_ok, "主标题和副标题没有水平居中", 0.5),
        (left_ok, "题目标题（一、二、三…）不是左对齐", 0.5),
        (bold_ok, "题目标题没有加粗", 0.5),
        (before_ok, "题目标题段前间距不是 10 磅", 0.5),
        (ind_ok, "正文段落没有首行缩进 2 字符", 0.75),
        (line_ok, "全文没有统一设置 1.5 倍行距", 0.75),
    ]
    return mk_result(4, tests,
                     advice="；".join(m for ok, m, _ in tests if not ok) +
                     "。正确操作：主标题“数学第一册练习”单独一段、居中；副标题“（考试时间：45分钟）”"
                     "另起一段、居中；一、二、三大题标题设左对齐、"
                     "加粗、段前 10 磅；其余正文段落首行缩进 2 字符；"
                     "全选文档在段落里把行距设为 1.5 倍。")


# ---------------------------------------------------------------- 5 表格
def c5_table(ctx):
    d = ctx.doc
    tables = list(d.document.tables)
    t = max(tables, key=lambda x: len(x.columns)) if tables else None
    if t is None:
        return mk_result(5, [(False, "文档里没有表格", 5)],
                         advice="没有找到表格。正确操作：插入题号信息表格（题号/第一题/第二题/第三题/总分/阅卷人 + 得分行）。")
    tx = t._tbl.xml
    cols = len(t.columns)
    jc = bool(re.search(r"<w:jc w:val=\"center\"", tx.split("</w:tblPr>")[0])) or \
        str(t.alignment).upper().startswith("CENTER")
    m = re.search(r'<w:tblW w:w="(\d+)" w:type="dxa"', tx)
    grid = [int(x) for x in re.findall(r'<w:gridCol w:w="(\d+)"', tx)]
    width = twip_cm(m.group(1)) if m else (twip_cm(sum(grid)) if grid else None)
    even = bool(grid) and (max(grid) - min(grid)) <= max(grid) * 0.08
    rows_h = [int(x) for x in re.findall(r'<w:trHeight w:val="(\d+)"', tx)]
    height_ok = bool(rows_h) and all(close(twip_cm(v), 0.8, 0.06) for v in rows_h)

    head = tx.split("</w:tblPr>")[0]
    edges = []
    for side in ("top", "left", "bottom", "right"):
        mm = re.search(r"<w:%s\b[^>]*>" % side, head)
        edges.append(mm.group(0) if mm else "")
    outer_ok = all(('w:val="double"' in e) and ('w:sz="12"' in e) for e in edges)
    inner = []
    for side in ("insideH", "insideV"):
        mm = re.search(r"<w:%s\b[^>]*>" % side, head)
        inner.append(mm.group(0) if mm else "")
    inner_ok = all(('w:val="single"' in e) and ('w:sz="4"' in e) for e in inner)

    first_row = tx.split("<w:tr ")[1].split("</w:tr>")[0] if "<w:tr " in tx else ""
    shd = re.search(r'<w:shd[^>]*w:fill="([0-9A-Fa-f]{6})"', first_row)
    shd_ok = bool(shd) and shd.group(1).upper() not in ("FFFFFF", "AUTO")

    cells = [c for row in t.rows for c in row.cells]
    fonts = []
    for c in cells:
        for p in c.paragraphs:
            fonts += d.runs_fonts(p)
    font_ok = bool(fonts) and all((font_hit(f.get("name"), "宋体") or not f.get("name")) and
                                  (size_hit(f.get("size"), "五号", 10.5) or f.get("size") is None)
                                  for f in fonts)
    center_ok = sum(1 for c in cells
                    if ('<w:vAlign w:val="center"' in c._tc.xml) and
                    re.search(r'<w:jc w:val="center"', c._tc.xml)) >= max(1, int(len(cells) * 0.8))
    clean = 0
    for c in cells:
        px = c._tc.xml
        one = bool(re.search(r'<w:spacing[^>]*w:line="240"[^>]*w:lineRule="auto"', px)) or \
            not re.search(r"<w:spacing", px)
        noind = not re.search(r'w:firstLine(Chars)?="[1-9]', px)
        nobefore = not re.search(r'w:before="[1-9]', px) and not re.search(r'w:after="[1-9]', px)
        clean += 1 if (one and noind and nobefore) else 0
    clean_ok = clean >= max(1, int(len(cells) * 0.8))

    tests = [
        (cols >= 4, f"题号信息表格列数不足（当前 {cols} 列，至少 4 列）", 0.5),
        (jc, "整张表格没有在页面中居中", 0.5),
        (close(width, 13, 0.2), f"表格宽度不是 13 厘米（当前 {width} 厘米）", 0.5),
        (even, "各列没有平均分布", 0.5),
        (height_ok, f"行高不是 0.8 厘米（当前 {[twip_cm(v) for v in rows_h][:3]}）", 0.5),
        (outer_ok, "外框线不是 1.5 磅双实线", 0.5),
        (inner_ok, "内部框线不是 0.5 磅细实线", 0.5),
        (shd_ok, "第一行单元格没有填充灰色（白色，背景1，深色15%）", 0.5),
        (font_ok, "表内文字不是宋体五号", 0.5),
        (center_ok, "单元格内容不是水平、垂直都居中", 0.5),
        (clean_ok, "表内文字没有“清除格式”（1 倍行距、无首行缩进、段前段后为 0）", 0.5),
    ]
    return mk_result(5, tests,
                     advice="；".join(m for ok, m, _ in tests if not ok) +
                     "。正确操作：插入表格→选中整表设宽度 13 厘米、表格居中、平均分布各列、行高 0.8 厘米；"
                     "边框和底纹：外框 1.5 磅双实线、内部 0.5 磅单实线、首行填充灰色；"
                     "表内文字全选后“清除格式”，再设宋体五号、水平+垂直居中。")


# ---------------------------------------------------------------- 6 数学公式
def has_pair_bracket(px):
    """段落里是否成对出现圆括号：公式内部的 m:t、公式前后的普通 w:t 都算，
    另外把“括号结构”（m:d + begChr/endChr）也认作圆括号。"""
    text = "".join(re.findall(r"<[wm]:t(?:\s[^>]*)?>(.*?)</[wm]:t>", px, re.S))
    for a, b in (("（", "）"), ("(", ")")):
        if a in text and b in text:
            return True
    for blk in re.findall(r"<m:d\b.*?</m:d>", px, re.S):
        flat = re.sub(r"\s+", "", blk)
        # 括号结构里 begChr/endChr 的写法有两种：<m:begChr m:val="("/> 或 begChr="("
        left = re.search(r'(?:<m:begChr[^>]*m:val|begChr)="[（(]"', flat)
        right = re.search(r'(?:<m:endChr[^>]*m:val|endChr)="[）)]"', flat)
        if left and right:
            return True
    return False


def c6_formula(ctx):
    d = ctx.doc
    # 按段落统计公式：一个公式必须是一个整体（同一段里出现 2 个以上 oMath
    # 说明学生把一个公式拆成了几块，如“顶点坐标”被拆成两截）。
    blocks = []
    for p in re.findall(r"<w:p\b.*?</w:p>", d.xml, re.S):
        c = len(re.findall(r"<m:oMath[ >]", p))
        if c:
            t = "".join(re.findall(r"<[wm]:t(?:\s[^>]*)?>(.*?)</[wm]:t>", p, re.S)).strip()
            blocks.append((c, t, p))
    n = sum(c for c, _, _ in blocks)
    kind = "OMML 公式"
    if n == 0:
        n = len([x for x in d.names if "/media/" in x and x.lower().endswith((".wmf", ".emf"))])
        kind = "公式对象"
        split = []
    else:
        split = [(t[:16] or "（无文字）") for c, t, _ in blocks if c > 1]
    # 无关内容：公式以外的图片/对象（学生常把参考图、公式截图直接贴进正文）
    pics = (len(re.findall(r"<w:drawing\b", d.xml)) +
            len(re.findall(r"<w:pict\b", d.xml)) +
            len(re.findall(r"<w:object\b", d.xml)))
    # 顶点坐标公式必须写成带圆括号的坐标对：（-b/2a，(4ac-b²)/4a）
    vertex = next((p for _, t, p in blocks if "顶点坐标" in t), None)
    bracket_ok = vertex is not None and has_pair_bracket(vertex)
    formulas_ok = (2 <= n <= 3) and not split
    if split:
        msg = ("数学公式被拆成了几块：“" + "、".join(split) +
               f"”这一段里放了多个公式碎片（当前共 {n} 个），一个公式必须是一个整体")
    elif n < 2:
        msg = f"数学公式数量不足：只找到 {n} 个{kind}，要求 2 个（求根公式、顶点坐标/判别式）"
    elif n > 3:
        msg = f"数学公式过多（找到 {n} 个{kind}），本任务只要求 2 个，多余的可删掉"
    else:
        msg = "公式数量与整体性符合要求"
    br_msg = ("第 7 小题“顶点坐标”的公式少了左右圆括号：坐标对要用括号括起来，"
              "写成（-b/2a，(4ac-b²)/4a）这样，括号不能省")
    if vertex is None:
        br_msg = "找不到“顶点坐标”的公式，无法核对圆括号（顶点坐标公式应写成（-b/2a，(4ac-b²)/4a））"
    tests = [
        (formulas_ok, msg, 1.5),
        (bracket_ok, br_msg, 0.5),
        (pics == 0, f"文章里多了 {pics} 个公式以外的图片/对象（如参考图、公式截图），请删除，"
                    "本任务只要求插入 2 个公式，不需要插图", 1),
    ]
    return mk_result(3, tests,
                     advice="；".join(m for ok, m, _ in tests if not ok) +
                     "。正确操作：光标定位后插入→公式（用公式编辑器整体输入，一个公式只插一次，"
                     "不要拆成几段），分别输入求根公式 x=(-b±√(b²-4ac))/(2a) 与顶点坐标"
                     "（-b/2a，(4ac-b²)/4a）——顶点坐标是坐标对，两边的圆括号不要漏；"
                     "文档里不要放公式以外的图片，贴进来的参考图要删掉。")


# ---------------------------------------------------------------- 7 分栏
def c7_columns(ctx):
    d = ctx.doc
    paras = d.paragraphs

    def sect_of(px):
        """段落自带的分节符属性：(栏数, 是否带分隔线)，没有分节符返回 None。"""
        blk = re.search(r"<w:sectPr\b.*?</w:sectPr>", px, re.S)
        if not blk:
            return None
        x = blk.group(0)
        num = re.search(r'<w:cols[^>]*w:num="(\d+)"', x)
        sep = re.search(r'<w:cols[^>]*w:sep="(\d+)"', x)
        return (int(num.group(1)) if num else 1,
                1 if (sep and int(sep.group(1)) > 0) else 0)

    def scan(idx):
        """从第 idx 段（11/12/13 小题）往后找两栏分节，返回 (空段数, 是否有分隔线, 说明)。"""
        body, two = [], None
        j = idx
        while j + 1 < len(paras):
            j += 1
            p = paras[j]
            s = sect_of(p._p.xml)
            if s and s[0] == 2:          # 两栏分节的结束分节符：它前面的段落就是两栏内容
                two = s
                break
            # 还没找到两栏分节就碰到了文字/图片：说明这题下面没有按要求分栏
            if p.text.strip() or re.search(r"<w:drawing\b|<w:pict\b", p._p.xml):
                break
            if s:
                continue                  # 其它分节符所在的空段只是边界标记，不算两栏内容
            body.append(p)
        if two is None:
            # 兜底：两栏分节是文档最后一节时，sectPr 直接挂在 body 末尾，不在段落里。
            tail = re.search(r"<w:sectPr\b.*?</w:sectPr>\s*</w:body>", d.xml, re.S)
            if body and tail:
                x = tail.group(0)
                num = re.search(r'<w:cols[^>]*w:num="(\d+)"', x)
                sep = re.search(r'<w:cols[^>]*w:sep="(\d+)"', x)
                if num and int(num.group(1)) == 2:
                    two = (2, 1 if (sep and int(sep.group(1)) > 0) else 0)
        if two is None:
            return 0, 0, "下方没有两栏分节"
        bad = [p for p in body if p.text.strip() or re.search(r"<w:drawing\b|<w:pict\b", p._p.xml)]
        note = ""
        if len(body) != 6:
            note = f"下方是 {len(body)} 个空段"
        if bad:
            note = (note + "，" if note else "") + "分栏里混进了文字/图片"
        return (len(body) if not bad else -1), two[1], note

    res = {}
    for item in ("11", "12", "13"):
        idx = next((i for i, p in enumerate(paras)
                    if re.match(r"^%s\s*[.．、]" % item, p.text.strip())), None)
        res[item] = scan(idx) if idx is not None else (0, 0, "MISSING")

    tests = []
    for item in ("11", "12", "13"):
        cnt, sep, note = res[item]
        if note == "MISSING":
            # 学生常把某题改成“自动编号”，编号不写进文字，程序就找不到这道题。
            tests.append((False,
                          f"找不到第 {item} 题的编号，请检查是不是用了自动编号，此题不能用自动编号"
                          f"（题号要手动输入“{item}.”，编号是文字的一部分才能参与评分）", 0.5))
            continue
        tests.append((cnt == 6,
                      f"{item} 小题下方不是“6 个空段的两栏排版”"
                      + (f"：{note}" if note else "") +
                      "（应在这道题下面加 6 个空行，再把这 6 个空行设为两栏，左右各 3 段）", 0.5))
    seps = [res[i][1] for i in ("11", "12", "13")]
    sep_msg = "分栏没有添加分隔线（11、12、13 三处都要在“更多分栏”里勾选“分隔线”）"
    miss = [i for i in ("11", "12", "13") if res[i][2] == "MISSING"]
    if miss:
        sep_msg += "；第 " + "、".join(miss) + " 题没找到编号，该处无法核对分隔线"
    tests.append((all(seps), sep_msg, 0.5))
    return mk_result(2, tests,
                     advice="；".join(m for ok, m, _ in tests if not ok) +
                     "。正确操作：在 11、12、13 小题下各插入 6 个空行，选中这 6 个空行→页面布局→分栏→两栏，"
                     "并在“更多分栏”里勾选“分隔线”；分栏要落在这 6 个空行上，不要框住题目文字。")


# ---------------------------------------------------------------- 8 段落边框
def c8_paraborder(ctx):
    d = ctx.doc
    # 要求 8 的边框只加在文档末尾那两段文字上（“解答要求……”和“复习提示……”），
    # 不能按“最后两段”的位置取——学生把边框加到 12、13 小题上也是错的。
    KEYS = ("解答要求", "复习提示")
    got, extra = {}, []
    for p in d.paragraphs:
        t = p.text.strip()
        hit = next((k for k in KEYS if t.startswith(k)), None)
        if hit and hit not in got:
            got[hit] = p
        elif not hit and re.search(r"<w:pBdr\b", p._p.xml):
            extra.append(t[:14] or "（空段）")
    boxes, styles = [], []
    for k in KEYS:
        p = got.get(k)
        mm = re.search(r"<w:pBdr>.*?</w:pBdr>", p._p.xml, re.S) if p is not None else None
        if not mm:
            boxes.append(False)
            styles.append("")
            continue
        x = mm.group(0)
        boxes.append(all(("<w:%s" % side) in x and 'w:val="none"' not in
                         re.search(r"<w:%s\b[^>]*>" % side, x).group(0)
                         for side in ("top", "left", "bottom", "right")))
        styles.append(x)
    box_ok = bool(boxes) and all(boxes)
    style_ok = box_ok and all(
        re.search(r'w:val="(?:wave|doubleWave)"', x) and
        any(('w:color="%s"' % c) in x.lower() for c in GREEN) and
        any(int(sz) in range(5, 10) for sz in re.findall(r'w:sz="(\d+)"', x))
        for x in styles if x)
    tests = [
        (box_ok, "段落边框没有加在指定的两段文字上（“解答要求：……”和“复习提示：……”这两段上"
                 "要有完整方框，四条边都要有边框）", 1),
        (style_ok, "段落边框不是“单波浪线、绿色、0.75 磅”", 1),
    ]
    adv = "；".join(m for ok, m, _ in tests if not ok)
    if extra:
        adv += "；另外这些段落也被加了边框（不是要求的位置，可以取消）：" + "、".join(extra)
    return mk_result(2, tests,
                     advice=adv +
                     "。正确操作：选中“解答要求……”与“复习提示……”这两段→段落→边框和底纹→方框，"
                     "线型选单波浪线、颜色选绿色、宽度 0.75 磅，应用于“段落”。")


TASK = {
    "name": "任务一-数学试卷（基础排版）",
    "dir": DIR,
    "doc_file": DOC,
    "answer_ext": [".docx"],
    "aux": [
        {"label": "数学试卷文字素材", "file": "素材/01-数学试卷文字素材.txt"},
    ],
    "checks": [
        {"key": "c1", "title": "1·页面设置与背景", "max": 4, "func": c1_page,
         "req": ["1. 页面设置：A4 纸张；上下页边距 2 厘米、左 2.5 厘米、右 2 厘米；",
                 "设置页面背景颜色为 RGB(242,255,220)；完整复制素材文字。（4分）"]},
        {"key": "c2", "title": "2·页眉与页码", "max": 5, "func": c2_header_footer,
         "req": ["2. 页眉输入试卷标题文字“基础模块 · 数学第一册练习”（文字中必须有“ · ”这个符号），",
                 "文字水平居中，页眉上边距 1 厘米，",
                 "添加页眉横线，宋体、小五号（宋体类均可，含宋体（标题）/宋体（正文）/国标宋体；小五号＝9 磅）；",
                 "页脚插入“第 x 页 / 共 y 页”自动页码（用 PAGE、NUMPAGES 域）。（5分）"]},
        {"key": "c3", "title": "3·字符格式", "max": 5, "func": c3_char,
         "req": ["3. 主标题“数学第一册练习”黑体、三号、加粗，缩放 150%，字间距加宽 5 磅，",
                 "空心字（填充白色、边框黑色）；",
                 "副标题“（考试时间：45分钟）”黑体、五号、居中；正文都为宋体、五号；",
                 "（字体按风格类判定：黑体类含黑体/微软雅黑/国标黑体/等线，宋体类含宋体/新宋体/国标宋体；"
                 "字号中文字号与磅值等价，差 0.2 磅以内算对）",
                 "“认真审题，规范书写”设置加粗、着重号。（5分）"]},
        {"key": "c4", "title": "4·段落格式", "max": 4, "func": c4_paragraph,
         "req": ["4. 主标题和副标题各占一段，都水平居中；一、二、三这些题目标题左对齐、加粗、段前间距 10 磅；",
                 "其他正文首行缩进 2 字符；全文设置 1.5 倍行距。（4分）"]},
        {"key": "c5", "title": "5·表格", "max": 5, "func": c5_table,
         "req": ["5. 制作题号信息表格：表格整体居中、指定宽度 13 厘米、平均分布各列、每行行高 0.8 厘米；",
                 "外框线 1.5 磅双实线，内部 0.5 磅细实线，第一行单元格填充灰色（白色，背景1，深色15%）；",
                 "表内文字清除格式（行间距 1 倍、无首行缩进、无段前段后间距），宋体五号（同类字体均可），",
                 "单元格内容水平和垂直都居中。（5分）"]},
        {"key": "c6", "title": "6·数学公式", "max": 3, "func": c6_formula,
         "req": ["6. 在求根公式、顶点坐标（含判别式）等处插入 2 个数学公式，每个公式必须是完整的一个整体，",
                 "不能拆成几块；顶点坐标要写成带圆括号的坐标对（-b/2a，(4ac-b²)/4a），括号不能省；",
                 "文档中不要插入公式以外的图片等无关内容。公式内容见下图：（3 分）"],
         "images": [{"file": "公式图片/公式1-求根公式.png", "label": "求根公式"},
                    {"file": "公式图片/公式2-顶点坐标.png", "label": "顶点坐标"}]},
        {"key": "c7", "title": "7·分栏", "max": 2, "func": c7_columns,
         "req": ["7. 将 11、12、13 小题下面各加 6 个空行，并分别把这 6 个空行（左右各 3 段）设为两栏排版，",
                 "添加分隔线；分栏必须落在 11、12、13 三题下方的空行上，不能框住题目文字。（2分）"]},
        {"key": "c8", "title": "8·段落边框", "max": 2, "func": c8_paraborder,
         "req": ["8. 给文档末尾“解答要求：……”和“复习提示：……”这两段文字添加段落边框：",
                 "方框，单波浪线，绿色，0.75 磅。（2分）"]},
    ],
}

if __name__ == "__main__":
    if "--selftest" in sys.argv:
        selftest(TASK, "参考答案/任务一-数学试卷（参考答案）.docx")
    else:
        run_student_app(TASK)
