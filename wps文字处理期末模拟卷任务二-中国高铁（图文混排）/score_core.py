# -*- coding: utf-8 -*-
"""
WPS 文字排版作业评分系统 · 共享核心
------------------------------------------------------------
为各任务评分程序提供：
1. docx 检查工具（段落 / 字体 / 段落格式 / 图片 / 形状 / 页眉页脚 / 背景 / 编号）
2. 局域网教师端自动发现与成绩上报（UDP 发现 + HTTP POST，离线自动排队重传）
3. 学生端本地 Web 界面（一键批改 / 单项批改 / 颜色反馈 / 打开文件 / 满分礼花）
4. 教师端数据大屏（导入名单 / 任务下拉 / 实时统计 / 导出成绩）

环境依赖：Python 3.8+；openpyxl（导出 Excel 用）、Pillow（比对图片原始尺寸用，可选）。
        python-docx 可选：装了就用它解析 DOCX，没装则用内置读取器，评分结果一致。
界面通过浏览器呈现，无需 tkinter / PyQt。
"""
from __future__ import annotations

import base64
import functools
import hmac
import importlib.util
import io
import json
import logging
import os
import posixpath
import re
import secrets
import shutil
import socket
import struct
import subprocess
import sys
import threading
import time
import traceback
import urllib.error
import urllib.parse
import urllib.request
import webbrowser
import xml.etree.ElementTree as ET
import zipfile
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path, PureWindowsPath

try:
    from docx import Document
    from docx.oxml.ns import qn
    DOCX_OK = True
except Exception:      # 纯 PPTX / 图片类任务无需安装 python-docx
    Document = None

    def qn(tag):       # 占位，避免未使用导入报错
        return tag
    DOCX_OK = False


# ---------------------------------------------------------------- DOCX 兜底解析
# 教室机器可能没装 python-docx（或换了别的 Python 解释器），此时用内置的
# 轻量读取器解析 DOCX。它只提供评分需要的段落 / 表格 / 样式 / 页面设置，
# 接口与 python-docx 保持一致，装了 python-docx 时会优先用 python-docx。
_DOCX_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_DOCX_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_W = "{%s}" % _DOCX_W
_R = "{%s}" % _DOCX_R
_ALIGN_NAMES = {"left": "LEFT", "start": "LEFT", "center": "CENTER", "right": "RIGHT",
                "end": "RIGHT", "both": "JUSTIFY", "justify": "JUSTIFY",
                "distribute": "DISTRIBUTE", "thaiDistribute": "THAI_DISTRIBUTE"}


class _Length(int):
    """EMU 长度，用法与 python-docx 的 Length 相同（.pt / .cm）。"""

    @property
    def pt(self):
        return self / 12700.0

    @property
    def cm(self):
        return self / 360000.0


def _emu_twips(value):
    try:
        return _Length(int(round(float(value) * 635)))
    except Exception:
        return None


def _emu_halfpt(value):
    try:
        return _Length(int(round(float(value) * 6350)))
    except Exception:
        return None


def _val(el, name="val"):
    return el.get(_W + name) if el is not None else None


def _register_ns(xml):
    """让 ET 序列化后的片段仍带 w: / r: 前缀，便于现有正则识别。"""
    for prefix, uri in re.findall(r'xmlns:([A-Za-z0-9_]+)="([^"]+)"', xml or ""):
        if prefix and uri:
            try:
                ET.register_namespace(prefix, uri)
            except Exception:
                pass


class _XmlHolder:
    """给 p._p / run._element 用：只提供 .xml。"""

    def __init__(self, el):
        self._el = el

    @property
    def xml(self):
        try:
            return ET.tostring(self._el, encoding="unicode")
        except Exception:
            return ""


class _LiteFont:
    def __init__(self, name=None, size=None, bold=None, color=None):
        self.name = name
        self.size = size
        self.bold = bold
        self.color = color


class _LiteStyle:
    def __init__(self, style_id, name=None, font=None, element=None):
        self.style_id = style_id
        self.name = name
        self.font = font or _LiteFont()
        self.element = element


class _TextHolder:
    """给 styles.element.xml 之类只需要原文的场合。"""

    def __init__(self, xml):
        self.xml = xml or ""


class _LiteStyles:
    def __init__(self, xml):
        self._xml = xml or ""
        self.element = _TextHolder(self._xml)
        self._by_id = {}
        if not self._xml:
            return
        try:
            root = ET.fromstring(self._xml)
        except Exception:
            return
        for st in root.findall(_W + "style"):
            sid = st.get(_W + "styleId")
            name_el = st.find(_W + "name")
            rpr = st.find(_W + "rPr")
            font = _LiteFont()
            if rpr is not None:
                rf = rpr.find(_W + "rFonts")
                if rf is not None:
                    font.name = (rf.get(_W + "eastAsia") or rf.get(_W + "ascii")
                                 or rf.get(_W + "hAnsi"))
                sz = rpr.find(_W + "sz")
                if sz is not None:
                    font.size = _emu_halfpt(sz.get(_W + "val"))
                if rpr.find(_W + "b") is not None:
                    font.bold = True
                color = rpr.find(_W + "color")
                if color is not None:
                    font.color = (color.get(_W + "val") or "").upper() or None
            self._by_id[sid] = _LiteStyle(sid, _val(name_el) if name_el is not None else sid,
                                          font, st)

    def get_by_id(self, style_id):
        return self._by_id.get(style_id)

    def __iter__(self):
        return iter(self._by_id.values())


class _LiteParaFormat:
    def __init__(self, el):
        self._el = el

    def _pPr(self):
        return self._el.find(_W + "pPr")

    def _ind(self, *names):
        ppr = self._pPr()
        ind = ppr.find(_W + "ind") if ppr is not None else None
        if ind is None:
            return None
        for n in names:
            v = ind.get(_W + n)
            if v not in (None, ""):
                return _emu_twips(v)
        return None

    def _spacing(self, name):
        ppr = self._pPr()
        sp = ppr.find(_W + "spacing") if ppr is not None else None
        return sp.get(_W + name) if sp is not None else None

    @property
    def first_line_indent(self):
        return self._ind("firstLine")

    @property
    def left_indent(self):
        return self._ind("left", "start")

    @property
    def right_indent(self):
        return self._ind("right", "end")

    @property
    def space_before(self):
        return _emu_twips(self._spacing("before"))

    @property
    def space_after(self):
        return _emu_twips(self._spacing("after"))

    @property
    def line_spacing(self):
        line = self._spacing("line")
        if line is None:
            return None
        rule = self._spacing("lineRule") or "auto"
        try:
            if rule == "auto":
                return int(line) / 240.0
            return _emu_twips(line)
        except Exception:
            return None


class _LiteRun:
    def __init__(self, el, paragraph=None):
        self._el = el
        self._paragraph = paragraph
        self._element = _XmlHolder(el)
        self._r = self._element      # python-docx 里 run 的元素叫 _r

    @property
    def xml(self):
        return self._element.xml

    @property
    def text(self):
        out = []
        for child in self._el:
            tag = child.tag
            if tag == _W + "t":
                out.append(child.text or "")
            elif tag == _W + "tab":
                out.append("\t")
            elif tag in (_W + "br", _W + "cr"):
                out.append("\n")
            elif tag == _W + "noBreakHyphen":
                out.append("-")
        return "".join(out)

    @property
    def font(self):
        rpr = self._el.find(_W + "rPr")
        font = _LiteFont()
        if rpr is None:
            return font
        rf = rpr.find(_W + "rFonts")
        if rf is not None:
            font.name = (rf.get(_W + "eastAsia") or rf.get(_W + "ascii")
                         or rf.get(_W + "hAnsi"))
        sz = rpr.find(_W + "sz")
        if sz is not None:
            font.size = _emu_halfpt(sz.get(_W + "val"))
        b = rpr.find(_W + "b")
        if b is not None:
            font.bold = _val(b) not in ("0", "false", "off")
        color = rpr.find(_W + "color")
        if color is not None:
            font.color = (color.get(_W + "val") or "").upper() or None
        return font

    @property
    def bold(self):
        return self.font.bold


def _iter_run_elements(el):
    """按文档顺序取 w:r，包含超链接 / 域 / 内容控件里的 run。"""
    for child in el:
        tag = child.tag
        if tag == _W + "r":
            yield child
        elif tag in (_W + "hyperlink", _W + "smartTag", _W + "sdt", _W + "sdtContent",
                     _W + "ins", _W + "fldSimple", _W + "customXml", _W + "moveTo"):
            for r in _iter_run_elements(child):
                yield r


class _LiteParagraph:
    def __init__(self, el, doc):
        self._el = el
        self._doc = doc
        self._p = _XmlHolder(el)

    @property
    def xml(self):
        return ET.tostring(self._el, encoding="unicode")

    @property
    def text(self):
        return "".join(r.text for r in self.runs)

    @property
    def runs(self):
        return [_LiteRun(r, self) for r in _iter_run_elements(self._el)]

    @property
    def style(self):
        ppr = self._el.find(_W + "pPr")
        ps = ppr.find(_W + "pStyle") if ppr is not None else None
        sid = _val(ps) if ps is not None else None
        styles = self._doc.styles
        return styles.get_by_id(sid) if sid else styles.get_by_id("Normal")

    @property
    def paragraph_format(self):
        return _LiteParaFormat(self._el)

    @property
    def alignment(self):
        ppr = self._el.find(_W + "pPr")
        jc = ppr.find(_W + "jc") if ppr is not None else None
        if jc is None:
            return None
        return _ALIGN_NAMES.get(_val(jc) or "", (_val(jc) or "").upper() or None)


class _LiteCell:
    def __init__(self, el, doc):
        self._el = el
        self._doc = doc
        self._tc = _XmlHolder(el)    # python-docx 里单元格元素叫 _tc

    @property
    def xml(self):
        return self._tc.xml

    @property
    def paragraphs(self):
        return [_LiteParagraph(p, self._doc) for p in self._el.findall(_W + "p")]

    @property
    def text(self):
        return "\n".join(p.text for p in self.paragraphs)


class _LiteRow:
    def __init__(self, el, doc):
        self._el = el
        self._doc = doc

    @property
    def cells(self):
        out = []
        for tc in self._el.findall(_W + "tc"):
            cell = _LiteCell(tc, self._doc)
            span = 1
            tcpr = tc.find(_W + "tcPr")
            gs = tcpr.find(_W + "gridSpan") if tcpr is not None else None
            if gs is not None:
                try:
                    span = max(1, int(_val(gs)))
                except Exception:
                    span = 1
            out.extend([cell] * span)
        return out


class _LiteTable:
    def __init__(self, el, doc):
        self._el = el
        self._doc = doc
        self._tbl = _XmlHolder(el)   # python-docx 里表格元素叫 _tbl

    @property
    def xml(self):
        return self._tbl.xml

    @property
    def columns(self):
        cols = self._el.find(_W + "tblGrid")
        if cols is None:
            n = max([len(r.cells) for r in self.rows] or [0])
            return list(range(n))
        return list(range(len(cols.findall(_W + "gridCol"))))

    @property
    def rows(self):
        return [_LiteRow(tr, self._doc) for tr in self._el.findall(_W + "tr")]

    @property
    def alignment(self):
        tblpr = self._el.find(_W + "tblPr")
        jc = tblpr.find(_W + "jc") if tblpr is not None else None
        if jc is None:
            return None
        return _ALIGN_NAMES.get(_val(jc) or "", (_val(jc) or "").upper() or None)


class _LiteHeaderFooter:
    def __init__(self, root, doc=None):
        self._root = root
        self._doc = doc

    @property
    def paragraphs(self):
        if self._root is None:
            return []
        return [_LiteParagraph(p, self._doc) for p in self._root.findall(_W + "p")]


class _LiteSection:
    def __init__(self, el, doc):
        self._el = el
        self._doc = doc

    def _pg(self, tag, attr):
        if self._el is None:
            return None
        node = self._el.find(_W + tag)
        return node.get(_W + attr) if node is not None else None

    @property
    def page_width(self):
        return _emu_twips(self._pg("pgSz", "w"))

    @property
    def page_height(self):
        return _emu_twips(self._pg("pgSz", "h"))

    @property
    def orientation(self):
        orient = self._pg("pgSz", "orient")
        if orient:
            return "LANDSCAPE" if orient.lower() == "landscape" else "PORTRAIT"
        try:
            return "LANDSCAPE" if int(self._pg("pgSz", "w")) > int(self._pg("pgSz", "h")) \
                else "PORTRAIT"
        except Exception:
            return "PORTRAIT"

    def _mar(self, attr):
        return _emu_twips(self._pg("pgMar", attr))

    @property
    def top_margin(self):
        return self._mar("top")

    @property
    def bottom_margin(self):
        return self._mar("bottom")

    @property
    def left_margin(self):
        return self._mar("left")

    @property
    def right_margin(self):
        return self._mar("right")

    @property
    def gutter(self):
        return self._mar("gutter")

    @property
    def header_distance(self):
        return self._mar("header")

    @property
    def footer_distance(self):
        return self._mar("footer")

    def _part(self, kind):
        if self._el is None:
            return None
        for ref in self._el.findall(_W + kind + "Reference"):
            if (_val(ref, "type") or "default") == "default":
                return self._doc.part_by_rid(ref.get(_R + "id"))
        for ref in self._el.findall(_W + kind + "Reference"):
            return self._doc.part_by_rid(ref.get(_R + "id"))
        return None

    @property
    def header(self):
        return _LiteHeaderFooter(self._part("header"), self._doc)

    @property
    def footer(self):
        return _LiteHeaderFooter(self._part("footer"), self._doc)


class _LiteDocx:
    """够评分用的 DOCX 读取器（python-docx 缺失时的兜底）。"""

    def __init__(self, path):
        self.path = Path(path)
        self._parts = {}
        with zipfile.ZipFile(str(self.path)) as z:
            for name in z.namelist():
                if name.endswith(".xml") or name.endswith(".rels"):
                    try:
                        self._parts[name] = z.read(name).decode("utf-8", "ignore")
                    except Exception:
                        pass
        self._doc_xml = self._parts.get("word/document.xml", "")
        _register_ns(self._doc_xml)
        for xml in self._parts.values():
            if "xmlns:w=" in xml:
                _register_ns(xml)
                break
        try:
            self._root = ET.fromstring(self._doc_xml)
        except Exception:
            self._root = ET.Element(_W + "document")
        self._body = self._root.find(_W + "body")
        self.styles = _LiteStyles(self._parts.get("word/styles.xml", ""))

    # ---- 关系与部件
    def part_by_rid(self, rid):
        if not rid:
            return None
        rels = self._parts.get("word/_rels/document.xml.rels", "")
        for rel in re.findall(r"<Relationship\b[^>]*>", rels):
            attrs = dict(re.findall(r'(\w+)="([^"]*)"', rel))
            if attrs.get("Id") == rid:
                target = (attrs.get("Target") or "").lstrip("/")
                name = target if target.startswith("word/") else "word/" + target
                xml = self._parts.get(name)
                if xml is None:
                    return None
                try:
                    return ET.fromstring(xml)
                except Exception:
                    return None
        return None

    @property
    def paragraphs(self):
        if self._body is None:
            return []
        out = []
        for child in self._body:
            if child.tag == _W + "p":
                out.append(_LiteParagraph(child, self))
            elif child.tag == _W + "sdt":
                content = child.find(_W + "sdtContent")
                if content is not None:
                    out.extend(_LiteParagraph(p, self) for p in content.findall(_W + "p"))
        return out

    @property
    def tables(self):
        if self._body is None:
            return []
        return [_LiteTable(t, self) for t in self._body.findall(_W + "tbl")]

    @property
    def sections(self):
        """按文档顺序取分节：第一个 sectPr 就是第 1 节（与 python-docx 一致）。"""
        sects = list(self._body.iter(_W + "sectPr")) if self._body is not None else []
        return [_LiteSection(sects[0] if sects else None, self)]


def _open_docx(path):
    if DOCX_OK:
        return Document(str(path))
    return _LiteDocx(path)


try:
    from PIL import Image
except Exception:
    Image = None

ROOT = Path(__file__).resolve().parent


def _web_candidates():
    """score_web 可能出现的目录，按优先级排列。

    常见部署场景：score_core.py 放在桌面/上级目录，任务文件夹放在旁边，
    但 score_web 文件夹没有被复制到学生机。此时用内置简化界面兜底。
    """
    bases = [ROOT]
    script = Path(sys.argv[0]).resolve() if sys.argv and sys.argv[0] else None
    if script:
        bases += [script.parent, script.parent.parent]
    cwd = Path.cwd().resolve()
    bases += [cwd, cwd.parent]
    seen, out = set(), []
    for b in bases:
        p = b / "score_web"
        if str(p) not in seen:
            seen.add(str(p))
            out.append(p)
    return out


WEB_CANDIDATES = _web_candidates()
WEB_DIR = next((p for p in WEB_CANDIDATES if (p / "学生端.html").is_file()), WEB_CANDIDATES[0])
WEB_FALLBACK = not (WEB_DIR / "学生端.html").is_file()

# 没有 score_web 文件夹时使用的内置简化界面，功能与完整版一致（评分 / 打开资料 / 上报）。
_FALLBACK_WEB = {
    "学生端.html": r"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<title>__TASK_TITLE__</title>
<style>
body{margin:0;background:#eef3fa;color:#233044;font-family:"Microsoft YaHei",sans-serif;font-size:14px}
.wrap{max-width:1100px;margin:0 auto;padding:16px}
header{background:#fff;border:1px solid #dbe3f0;border-radius:10px;padding:14px 18px;display:flex;justify-content:space-between;align-items:center}
h1{font-size:20px;margin:0}
.bar,.score,.panel{background:#fff;border:1px solid #dbe3f0;border-radius:10px;padding:12px 16px;margin-top:12px}
.bar{display:flex;gap:12px;align-items:center;flex-wrap:wrap}
input{padding:6px 8px;border:1px solid #c8d5e8;border-radius:5px;font-size:14px}
button{cursor:pointer;border:0;border-radius:6px;background:#2f6fed;color:#fff;padding:8px 14px;font-weight:700;font-family:inherit}
button.green{background:#22a06b}button.gray{background:#e8eef8;color:#2f6fed}
.score b{font-size:30px;color:#2f6fed}
.item{margin:6px 0}.item button{width:100%;text-align:left;background:#4b84f6}
.item button.ok{background:#22a06b}.item button.bad{background:#e0483c}
#detail{line-height:1.7}.tip{color:#6b7891;font-size:12px}
h2{font-size:16px;margin:0 0 10px}
</style>
</head>
<body>
<div class="wrap">
<header><h1>__TASK_TITLE__</h1><span id="teacher"></span></header>
<div class="bar">
<label>学生序号 <input id="sid" maxlength="20"></label>
<label>姓名 <input id="sname" maxlength="20"></label>
<button id="save">保存信息</button>
<button id="openDoc">打开作答文档...</button>
<span id="sync">数据上报：—</span>
</div>
<div id="notice" style="color:#9a5b00;margin-top:8px"></div>
<div id="docpath" style="margin-top:6px;padding:8px 12px;background:#fff7e6;border:1px solid #ffd591;border-radius:8px;word-break:break-all;font-size:13px">当前批改的文件：—</div>
<div class="score">总得分 <b id="score">0</b> / <span id="full">100</span></div>
<div class="bar"><button id="gradeAll" class="green">一键批改全部</button><span class="tip">批改前请先填写并保存序号、姓名。</span></div>
<div class="panel"><h2>批改项目</h2><div id="checks"></div></div>
<div class="panel"><h2>要求与反馈</h2><div id="detail">点击上方项目开始批改。</div></div>
<div class="panel"><h2>辅助资料</h2><div id="aux"></div></div>
<p class="tip">提示：当前使用内置简化界面（未找到 score_web 文件夹）。评分功能正常；如需完整界面，请把 score_web 文件夹放在 score_core.py 旁边。</p>
</div>
<script>
let S=__TASK_JSON__;
const $=id=>document.getElementById(id);
function esc(s){return String(s==null?'':s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;')}
function draw(){
  $('teacher').textContent='教师端：'+S.teacher;
  // 序号/姓名只在服务器已有时回填，绝不用空值把学生正在输入的内容清掉
  if(S.identity&&S.identity.sid&&$('sid').value!==S.identity.sid&&document.activeElement!==$('sid')){$('sid').value=S.identity.sid}
  if(S.identity&&S.identity.name&&$('sname').value!==S.identity.name&&document.activeElement!==$('sname')){$('sname').value=S.identity.name}
  $('docpath').textContent='当前批改的文件：'+(S.doc_full||S.doc_file||'（未指定）')+(S.doc_exists===false?'  ⚠ 该文件当前不存在':'');
  $('score').textContent=S.total;$('full').textContent=S.full;
  $('sync').textContent=S.submitted===true?'数据上报：成功':(S.submitted===false?'数据上报：待提交（已离线排队）':'数据上报：—');
  $('notice').textContent=S.file_notice||'';
  $('checks').innerHTML=(S.checks||[]).map(function(c){
    var r=S.results&&S.results[c.key],cls=r?(r.ok?'ok':'bad'):'';
    return '<div class="item"><button class="'+cls+'" onclick="grade(\''+c.key+'\')">'+
      (r?(r.ok?'✓ ':'✗ '):'○ ')+esc(c.title)+(r?'  '+r.score+'/'+c.max:'')+'</button></div>';
  }).join('');
  $('aux').innerHTML=(S.aux||[]).map(function(a){
    return '<button class="gray" onclick="openFile(\''+a.file.replace(/'/g,"\\'")+'\')">'+esc(a.label)+'</button> ';
  }).join('')||'（无）';
  var k=S.just_graded;
  if(k&&S.results&&S.results[k]){
    var c=(S.checks||[]).filter(function(x){return x.key===k})[0],r=S.results[k];
    $('detail').innerHTML='<h3>'+esc(c?c.title:k)+'</h3><div>'+(c&&c.req?c.req.map(esc).join('<br>'):'')+
      ((c&&c.images&&c.images.length)?'<div>'+c.images.map(function(im){return '<img src="/api/asset?f='+
        encodeURIComponent(im.file)+'" style="max-width:78%;max-height:120px;margin:8px 4px 0;border:1px solid #e4ecf8;border-radius:6px;background:#fff;padding:4px">'}).join('')+'</div>':'')+
      '</div><p><b>反馈：</b>'+esc(r.feedback)+'</p>';
  }
}
function post(url,body){return fetch(url,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(body||{})}).then(function(r){return r.json()})}
function grade(key){post('/api/grade',{key:key,sid:$('sid').value,name:$('sname').value}).then(function(s){if(s.error){alert(s.error);return}S=s;draw()})}
function save(){post('/api/identity',{sid:$('sid').value,name:$('sname').value}).then(function(s){S=s;draw()})}
function openFile(f,isDoc){post('/api/open',{file:f,choose:!!isDoc,sid:$('sid').value,name:$('sname').value}).then(function(r){alert(r.message||'');if(r.state){S=r.state;draw()}})}
$('save').onclick=save;
$('gradeAll').onclick=function(){grade('all')};
// 按钮名称固定不变：点它总是弹出文件对话框，由学生在工作目录里自己选作答文件
$('openDoc').textContent='打开作答文档...';
$('openDoc').onclick=function(){
  post('/api/pick',{sid:$('sid').value,name:$('sname').value}).then(function(r){
    alert(r.message||'');if(r.state){S=r.state;draw()}
  })
};
draw();
</script>
</body></html>""",
    "教师端.html": r"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<title>教师端数据大屏（简化）</title>
<style>
body{margin:0;background:#eef3fa;color:#233044;font-family:"Microsoft YaHei",sans-serif;font-size:14px}
.wrap{max-width:1200px;margin:0 auto;padding:16px}
h1{font-size:20px;margin:0 0 10px}
.bar{background:#fff;border:1px solid #dbe3f0;border-radius:10px;padding:12px;margin-bottom:12px;display:flex;gap:10px;flex-wrap:wrap;align-items:center}
button{cursor:pointer;border:0;border-radius:6px;background:#2f6fed;color:#fff;padding:8px 14px;font-weight:700;font-family:inherit}
button.gray{background:#e8eef8;color:#2f6fed}
table{border-collapse:collapse;width:100%;background:#fff}
th,td{border:1px solid #dbe3f0;padding:7px 10px;text-align:left}
th{background:#e8eef8}
.tip{color:#6b7891;font-size:12px}
select,input{padding:6px 8px;border:1px solid #c8d5e8;border-radius:5px}
</style>
</head>
<body>
<div class="wrap">
<h1>教师端数据大屏（简化界面）</h1>
<div class="bar"><span id="status">连接中……</span><button id="authBtn" class="gray">教师授权</button></div>
<div class="bar">
<input type="file" id="roster" accept=".txt,.xlsx"><button id="upload">导入名单</button>
<select id="task"></select><button id="refresh">刷新</button>
<button id="batch">评分全班文件...</button><button id="export">导出成绩</button><button id="clear">清空成绩</button>
<input type="file" id="dir" webkitdirectory directory multiple style="display:none">
</div>
<table><thead><tr><th>序号</th><th>姓名</th><th>得分</th><th>用时</th><th>IP</th><th>完成详情</th><th>来源</th><th>时间</th></tr></thead><tbody id="rows"></tbody></table>
<div id="batchPanel" style="display:none;background:#fff;border:1px solid #dbe3f0;border-radius:8px;padding:12px;margin-top:12px;line-height:1.7">
<b id="batchMeta"></b><div id="batchSummary"></div><div id="batchUnmatched"></div><div id="batchSkipped"></div></div>
<p class="tip">提示：当前使用内置简化界面（未找到 score_web 文件夹）。数据收发功能正常。</p>
</div>
<script>
const $=id=>document.getElementById(id);
let teacherToken=sessionStorage.getItem('teacherAdminToken')||'';
function esc(s){return String(s==null?'':s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;')}
function apiFetch(u,o){o=o||{};var h=Object.assign({},o.headers||{}),had=!!teacherToken;if(teacherToken)h['X-Teacher-Token']=teacherToken;
  return fetch(u,Object.assign({},o,{headers:h})).then(function(r){if(r.status===401&&had){teacherToken='';sessionStorage.removeItem('teacherAdminToken');alert('教师授权口令无效或已更改，请重新输入。')}return r})}
function login(){var t=prompt('请输入教师管理口令（在教师端启动窗口查看）');if(!t)return;teacherToken=t.trim();if(!teacherToken)return;sessionStorage.setItem('teacherAdminToken',teacherToken);refresh()}
function get(u){return apiFetch(u).then(function(r){return r.json().then(function(d){if(!r.ok)throw new Error(d.error||('HTTP '+r.status));return d})})}
function post(u,b){return apiFetch(u,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(b||{})}).then(function(r){return r.json()})}
function refresh(){if(!teacherToken){$('status').textContent='请先输入教师管理口令';return}get('/api/state?task='+encodeURIComponent($('task').value||'')).then(function(s){
  $('status').textContent='本机 '+s.ip+':'+s.port+' · 在线 '+s.online+' 人 · 满分 '+s.full+' 人';
  if(!$('task').options.length){$('task').innerHTML=(s.tasks||[]).map(function(t){return '<option>'+esc(t)+'</option>'}).join('')}
  $('task').value=s.task||'';
  $('rows').innerHTML=(s.rows||[]).map(function(r){return '<tr><td>'+esc(r['序号'])+'</td><td>'+esc(r['姓名'])+
    '</td><td>'+esc(r['score'])+'</td><td>'+esc(r['elapsed'])+'</td><td>'+esc(r['ip'])+
    '</td><td>'+esc(r['detail'])+'</td><td>'+esc(r['source']||'')+'</td><td>'+esc(r['time'])+'</td></tr>'}).join('');
  renderBatch(s.batch_report);
})}
function renderBatch(rep){
  if(!rep){$('batchPanel').style.display='none';return}
  $('batchPanel').style.display='block';
  $('batchMeta').textContent='批量批改反馈 · '+rep.task+' · '+rep.time;
  $('batchSummary').innerHTML='共批改 DOCX '+rep.docx_count+' 个：匹配 '+rep.matched_count+' 人，未匹配 '+rep.unmatched_count+' 个，未批改 '+rep.skipped_count+' 个。'+
    (rep.superseded_count?'同人多文件已按最高分取成绩 '+rep.superseded_count+' 个。':'')+'<br>'+esc((rep.summary||{}).text||'')+'<br>'+esc((rep.summary||{}).advice||'');
  $('batchUnmatched').innerHTML=(rep.unmatched||[]).map(function(u){return '<div>'+esc(u.label)+'<span class="tip">'+esc(u.feedback||'')+esc(u.advice||'')+'</span></div>'}).join('')||'未匹配文件：无';
  $('batchSkipped').innerHTML='未批改文件：'+((rep.skipped||[]).map(function(f){return esc(f.file)}).join('、')||'无');
}
function runBatch(url,body){post(url,body).then(function(d){if(!d.ok){alert('批量批改失败：'+d.error);return}refresh()})}
$('batch').onclick=function(){post('/api/batch/pick',{}).then(function(d){
  if(!d.ok){if(String(d.error||'').indexOf('NO_DIALOG')===0){$('dir').click();return}alert(d.error);return}
  runBatch('/api/batch/grade',{folder:d.folder,task:$('task').value});
})};
$('dir').onchange=function(e){var files=Array.from(e.target.files||[]);e.target.value='';if(!files.length)return;
  Promise.all(files.map(function(f){return new Promise(function(res,rej){var rd=new FileReader();rd.onload=function(){res({name:f.webkitRelativePath||f.name,data:String(rd.result).split(',')[1]||''})};rd.onerror=rej;rd.readAsDataURL(f)})}))
  .then(function(list){runBatch('/api/batch/upload',{task:$('task').value,files:list})}).catch(function(){alert('读取班级文件夹失败')});
};
$('refresh').onclick=refresh;
$('task').onchange=refresh;
$('upload').onclick=function(){
  var f=$('roster').files[0];if(!f){alert('请先选择名单文件');return}
  var rd=new FileReader();rd.onload=function(){post('/api/roster',{name:f.name,data:rd.result.split(',')[1]}).then(function(r){alert(r.ok?'已导入 '+r.rows.length+' 人':(r.error||'导入失败'));refresh()})};
  rd.readAsDataURL(f);
};
$('export').onclick=function(){post('/api/export',{task:$('task').value}).then(function(r){
  if(!r.ok){alert(r.error||'导出失败');return}
  var a=document.createElement('a');a.href='data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,'+r.data;a.download=r.name;a.click();
})};
$('clear').onclick=function(){if(confirm('确定清空所有成绩？')){post('/api/clear',{}).then(function(d){if(!d.ok){alert(d.error||'清空失败');return}refresh()})}};
$('authBtn').onclick=login;
if(teacherToken)refresh();else login();
setInterval(refresh,5000);
</script>
</body></html>""",
}


def web_text(name):
    """读取界面文件；学生机漏拷 score_web 时自动改用内置简化界面。"""
    for p in WEB_CANDIDATES:
        f = p / name
        if f.is_file():
            try:
                return f.read_text(encoding="utf-8")
            except Exception:
                pass
    return _FALLBACK_WEB.get(name, "<!doctype html><meta charset='utf-8'><h1>缺少界面文件：" + name + "</h1>")


DATA_DIR = ROOT / "score_data"
DATA_DIR.mkdir(exist_ok=True)
ADDR_FILE = DATA_DIR / "teacher_addr.txt"
IDENTITY_FILE = DATA_DIR / "student_identity.json"
PENDING_FILE = DATA_DIR / "pending_events.json"
STUDENT_TOKEN_FILE = DATA_DIR / "student_submission_token.txt"
TEACHER_TOKEN_FILE = DATA_DIR / "teacher_admin_token.txt"
TEACHER_STATE_FILE = DATA_DIR / "teacher_state.json"
# 任务匹配规则单独存放：导入名单 / 清空成绩都不影响老师设置好的映射
TASK_RULES_FILE = DATA_DIR / "task_rules.json"

MAX_JSON_BODY = 2 * 1024 * 1024
UDP_PORT = 8898
HTTP_PORT = 8899
MAGIC_ASK = b"WPS-SCORE-WHO-IS-TEACHER"
MAGIC_ANS = b"WPS-SCORE-TEACHER-HERE"


def load_or_create_token(path):
    """Return a persistent random bearer token, creating it once when absent."""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        token = path.read_text(encoding="utf-8").strip()
    except FileNotFoundError:
        token = secrets.token_urlsafe(32)
        try:
            fd = os.open(str(path), os.O_CREAT | os.O_EXCL | os.O_WRONLY, 0o600)
        except FileExistsError:
            token = path.read_text(encoding="utf-8").strip()
        else:
            with os.fdopen(fd, "w", encoding="utf-8") as stream:
                stream.write(token + "\n")
    if not token:
        raise RuntimeError(f"认证口令文件为空：{path}")
    return token


def load_student_token():
    token = str(os.environ.get("SCORE_STUDENT_TOKEN", "")).strip()
    if token:
        return token
    try:
        return STUDENT_TOKEN_FILE.read_text(encoding="utf-8").strip()
    except FileNotFoundError:
        return ""
    except OSError:
        logging.exception("无法读取学生成绩上报口令：%s", STUDENT_TOKEN_FILE)
        return ""


def _write_json_atomic(path, value):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    temp = path.with_name(path.name + ".tmp")
    try:
        temp.write_text(json.dumps(value, ensure_ascii=False, indent=1), encoding="utf-8")
        os.replace(str(temp), str(path))
    finally:
        if temp.exists():
            temp.unlink()


def read_json_request(handler):
    """Read one bounded JSON object and send a standard error response on invalid input."""
    raw_length = handler.headers.get("Content-Length")
    if handler.headers.get("Transfer-Encoding"):
        handler._send({"ok": False, "error": "不支持分块 JSON 请求。"}, status=400)
        return None
    if raw_length is None:
        length = 0
    elif not re.fullmatch(r"[0-9]+", raw_length):
        handler._send({"ok": False, "error": "无效的 Content-Length。"}, status=400)
        return None
    else:
        normalized_length = raw_length.lstrip("0") or "0"
        limit_text = str(MAX_JSON_BODY)
        if (len(normalized_length) > len(limit_text)
                or (len(normalized_length) == len(limit_text) and normalized_length > limit_text)):
            handler._send({"ok": False, "error": "请求体超过 2 MiB 限制。"}, status=413)
            return None
        length = int(normalized_length)
    if length > MAX_JSON_BODY:
        handler._send({"ok": False, "error": "请求体超过 2 MiB 限制。"}, status=413)
        return None
    if not length:
        return {}
    data = handler.rfile.read(length)
    if len(data) != length:
        handler._send({"ok": False, "error": "请求体长度不完整。"}, status=400)
        return None
    try:
        body = json.loads(data.decode("utf-8"))
    except (UnicodeDecodeError, json.JSONDecodeError):
        handler._send({"ok": False, "error": "请求体不是有效的 UTF-8 JSON。"}, status=400)
        return None
    if not isinstance(body, dict):
        handler._send({"ok": False, "error": "JSON 请求体必须是对象。"}, status=400)
        return None
    return body


# 中文字号 -> 磅（三号=16 磅、五号=10.5 磅、小五=9 磅……）
CN_SIZES = {
    "初号": 42.0, "小初": 36.0, "一号": 26.0, "小一": 24.0,
    "二号": 22.0, "小二": 18.0, "三号": 16.0, "小三": 15.0,
    "四号": 14.0, "小四": 12.0, "五号": 10.5, "小五": 9.0,
    "六号": 7.5, "小六": 6.5, "七号": 5.5, "八号": 5.0,
}
CN_DIGITS = {"1": "一", "2": "二", "3": "三", "4": "四", "5": "五",
             "6": "六", "7": "七", "8": "八", "9": "九"}
# 字号容差（磅）：各机房字号会有半磅取整差异，差 0.2 磅以内视为一致
SIZE_TOL = 0.2


def size_pt(value):
    """把各种写法的字号统一换算成磅值：
    10.5 / "10.5" / "10.5磅" / "10.5pt" / "五号" / "小五" / "5号"。
    认不出时返回 None。"""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    s = str(value).strip().replace(" ", "").replace("\u3000", "").lower()
    if not s:
        return None
    s = s.replace("磅", "").replace("pt", "")
    if s in CN_SIZES:
        return CN_SIZES[s]
    if s.endswith("号"):
        head = s[:-1]
        if head.startswith("小") and len(head) == 2 and head[1] in CN_DIGITS:
            head = "小" + CN_DIGITS[head[1]]
        elif len(head) == 1 and head in CN_DIGITS:
            head = CN_DIGITS[head]
        return CN_SIZES.get(head + "号")
    try:
        return float(s)
    except ValueError:
        return None


# ---------------------------------------------------------------- 基础工具
def emu_cm(v):
    try:
        return round(float(v) / 360000.0, 3)
    except Exception:
        return None


def emu_pt(v):
    try:
        return round(float(v) / 12700.0, 2)
    except Exception:
        return None


def twip_cm(v):
    try:
        return round(float(v) / 567.0, 3)
    except Exception:
        return None


def twip_pt(v):
    try:
        return round(float(v) / 20.0, 2)
    except Exception:
        return None


def cm_twip(cm):
    return cm * 567.0


def _decimals(v):
    """数值有几位小数（最多算到 3 位）。"""
    s = format(float(v), ".6f").rstrip("0")
    return len(s.split(".")[1]) if "." in s else 0


def close(a, b, tol=0.12):
    """数值比对，容忍各机房/各软件的小差异：
    ① 与要求值之差不超过 tol（评分项可自定容差）；
    ② 按要求值的小数位四舍五入后相同：要求 2.5，学生 2.499 或 2.5004 都算对。"""
    if a is None or b is None:
        return False
    try:
        a, b = float(a), float(b)
    except (TypeError, ValueError):
        return False
    if abs(a - b) <= tol:
        return True
    nd = min(3, max(1, _decimals(b)))
    return round(a, nd) == round(b, nd)


# ---- 字体判定：各机房装的字体不统一，同一“风格类”的字体一律算一致
# 分类依据《常用字体替代建议》：宋体类、黑体类、仿宋类、楷体类、隶书类等。
FONT_FAMILY_RULES = (
    ("隶书", ("隶", "lisu", "liti", "stliti")),
    ("楷体", ("楷", "kaiti", "stkaiti", "wenkai", "xingkai", "klee")),
    ("仿宋", ("仿宋", "fangsong", "fandol")),
    ("黑体", ("黑", "hei", "yahei", "dengxian", "等线", "sans", "pingfang", "苹方",
              "hiragino", "冬青", "misans", "harmonyos", "opposans", "普惠", "兰亭", "旗黑")),
    ("宋体", ("宋", "simsun", "nsimsun", "stsong", "songti", "song", "serif")),
    ("琥珀", ("琥珀", "hupo", "amber")),
    ("幼圆", ("幼圆", "youyuan")),
)
_FONT_PAREN_RE = re.compile(r"[（(][^）)]*[）)]")
_FONT_NOISE = ("_gb2312", "-gb2312", "gb2312", "_gbk", "-gbk", "gbk",
               "简体", "繁体", "regular", "light", "bold", "normal")


def font_key(name):
    """字体名归一化：去掉“（正文）/（标题）”这类后缀说明、去掉字库与字重后缀、去空格、转小写。
    '宋体（正文）' 与 '宋体' 归一成同一个 key。"""
    if not name:
        return ""
    s = _FONT_PAREN_RE.sub("", str(name)).strip()
    s = s.replace(" ", "").replace("\u3000", "").lower()
    for w in _FONT_NOISE:
        s = s.replace(w, "")
    return s


def font_family(name):
    """把字体名归入一个风格类；认不出的字体返回归一化名字本身（只认同名）。"""
    s = font_key(name)
    if not s:
        return ""
    for fam, keys in FONT_FAMILY_RULES:
        if any(k in s for k in keys):
            return fam
    return s


def font_hit(actual, *keywords):
    """字体比对：按“风格类”判断，同类字体视为一致，不区分大小写。
    例：要求微软雅黑，学生用国标黑体 / 等线 / 思源黑体也算对；
        要求宋体，学生用宋体（正文）/ 新宋体 / 国标宋体 / 华文宋体也算对；
        要求华文楷体，学生用楷体_GB2312 / 行楷 / 霞鹜文楷也算对。"""
    if not actual:
        return False
    fam = font_family(actual)
    raw = font_key(actual)
    for k in keywords:
        if not k:
            continue
        kfam = font_family(k)
        if fam and kfam and fam == kfam:
            return True
        kk = font_key(k)
        if kk and kk in raw:       # 关键词是具体字体名时的兜底
            return True
    return False


def size_hit(pt, *expected, tol=SIZE_TOL):
    """字号比对：中文字号（五号 / 小五）与磅值（10.5 / “10.5 磅”）统一换算后比较；
    差 0.2 磅以内、或四舍五入到 0.1 磅后相同，都算一致。"""
    actual = size_pt(pt)
    if actual is None:
        return False
    for e in expected:
        target = size_pt(e)
        if target is None:
            continue
        if abs(actual - target) <= tol or round(actual, 1) == round(target, 1):
            return True
    return False


def mk_result(total, tests, advice=None, ok_text="全部符合要求。"):
    """tests: [(是否通过, 检查说明[, 权重]), ...] -> 评分结果字典"""
    norm, weight_sum, passed_sum = [], 0.0, 0.0
    for t in tests:
        ok, msg = bool(t[0]), str(t[1])
        w = float(t[2]) if len(t) > 2 else 1.0
        norm.append((ok, msg))
        weight_sum += w
        if ok:
            passed_sum += w
    score = round(total * passed_sum / weight_sum, 1) if weight_sum else 0.0
    failed = [m for ok, m in norm if not ok]
    if advice is None:
        advice = "；".join(failed) if failed else ok_text
    return {
        "score": score,
        "max": total,
        "ok": score >= total - 0.05,
        "details": [ok for ok, _ in norm],
        "messages": [m for _, m in norm],
        "failed": [m for ok, m in norm if not ok],
        "feedback": advice if score < total - 0.05 else ok_text,
    }


def safe_check(func, ctx, total, title):
    try:
        r = func(ctx)
        if not isinstance(r, dict):
            raise ValueError("评分函数未返回字典")
        r.setdefault("score", 0.0)
        r.setdefault("max", total)
        r.setdefault("details", [])
        r.setdefault("messages", [])
        r.setdefault("feedback", "")
        r["ok"] = r["score"] >= r["max"] - 0.05
        return r
    except Exception as exc:
        return {
            "score": 0.0, "max": total, "ok": False,
            "details": [False], "messages": [f"评分程序异常：{exc}"],
            "feedback": f"[{title}] 评分时出现异常：{exc}。请确认文件未被占用且可正常打开。",
        }


# ---------------------------------------------------------------- docx 解析
class Doc:
    """DOCX 封装：装了 python-docx 就用它，没装则用内置读取器，评分结果一致。"""

    def __init__(self, path):
        self.path = Path(path)
        self.document = _open_docx(self.path)
        with zipfile.ZipFile(str(self.path)) as z:
            self.names = z.namelist()
            self.parts = {}
            for n in self.names:
                if n.endswith(".xml"):
                    try:
                        self.parts[n] = z.read(n).decode("utf-8", "ignore")
                    except Exception:
                        pass
        self.xml = self.parts.get("word/document.xml", "")
        self.numbering_xml = self.parts.get("word/numbering.xml", "")
        self._drawings = None
        self._vml = None
        self._theme_fonts = None

    # ---- 文本
    def all_text(self, with_parts=True):
        chunks = []
        parts = [self.xml] + ([v for k, v in self.parts.items()
                               if re.search(r"word/(header|footer)\d+\.xml$", k)] if with_parts else [])
        for x in parts:
            chunks.extend(re.findall(r"<w:t(?:\s[^>]*)?>(.*?)</w:t>", x, re.S))
        return "\n".join(chunks)

    @property
    def paragraphs(self):
        return self.document.paragraphs

    def para(self, *keywords):
        for p in self.document.paragraphs:
            if all(k in p.text for k in keywords):
                return p
        return None

    def paras_with(self, keyword):
        return [p for p in self.document.paragraphs if keyword in p.text]

    def table_cells_text(self):
        out = []
        for t in self.document.tables:
            for row in t.rows:
                for c in row.cells:
                    out.append(c.text)
        return out

    def header_paras(self, idx=0):
        if idx < len(self.document.sections):
            return list(self.document.sections[idx].header.paragraphs)
        return []

    def footer_paras(self, idx=0):
        if idx < len(self.document.sections):
            return list(self.document.sections[idx].footer.paragraphs)
        return []

    def header_text(self):
        return "\n".join(p.text for p in self.header_paras() + self.header_paras(1))

    def footer_text(self):
        """页脚全文：兼容页码放在文本框/VML 形状中的情况。"""
        chunks = [p.text for p in self.footer_paras() + self.footer_paras(1)]
        raw = "".join(v for k, v in self.parts.items()
                      if re.search(r"word/footer\d+\.xml$", k))
        chunks += re.findall(r"<w:t(?:\s[^>]*)?>(.*?)</w:t>", raw, re.S)
        return "\n".join(chunks)

    @staticmethod
    def pxml(p):
        return p._p.xml if p is not None else ""

    @staticmethod
    def run_xml(r):
        return r._element.xml if r is not None else ""

    # ---- 字体
    def _theme_font_map(self):
        """解析 theme1.xml 中的 major/minor 字体，供 eastAsiaTheme 等属性回退。"""
        if self._theme_fonts is not None:
            return self._theme_fonts
        fonts = {}
        for name, xml in self.parts.items():
            if not re.search(r"word/theme/theme\d+\.xml$", name):
                continue
            for kind, block in re.findall(r"<a:(majorFont|minorFont)>(.*?)</a:\1>", xml, re.S):
                latin = re.search(r'<a:latin[^>]*typeface="([^"]*)"', block)
                ea = re.search(r'<a:ea[^>]*typeface="([^"]*)"', block)
                hans = re.search(r'<a:font[^>]*script="Hans"[^>]*typeface="([^"]*)"', block)
                fonts[kind + "Latin"] = latin.group(1) if latin else None
                fonts[kind + "EA"] = hans.group(1) if hans else (ea.group(1) if ea else None)
        self._theme_fonts = fonts
        return fonts

    def _theme_font(self, theme_value):
        """把 minorEastAsia / majorHAnsi 等主题字体名解析为实际字体名。"""
        if not theme_value:
            return None
        value = str(theme_value)
        kind = "major" if value.lower().startswith("major") else "minor"
        key = kind + "Font" + ("EA" if "eastasia" in value.lower() else "Latin")
        return self._theme_font_map().get(key)

    def font_of(self, run, para=None):
        """返回 run 的有效字体字典（含 eastAsia / ascii / size / bold / color / spacing / em）。"""
        info = {"name": None, "eastAsia": None, "ascii": None, "size": None,
                "eastAsiaTheme": None, "bold": False, "color": None,
                "spacing": None, "em": None, "underline": False}
        x = self.run_xml(run)
        if not x and para is not None:
            # run 无 rPr 时取段落标记 rPr
            px = self.pxml(para)
            m = re.search(r"<w:rPr>.*?</w:rPr>", px, re.S)
            x = m.group(0) if m else ""
        if not x:
            normal = self.document.styles.get_by_id("Normal")
            try:
                info["name"] = normal.font.name
                info["size"] = normal.font.size.pt if normal.font.size else None
            except Exception:
                pass
            return info
        m = re.search(r"<w:rFonts([^>]*)>", x)
        if m:
            attrs = dict(re.findall(r'w:(\w+)="([^"]*)"', m.group(1)))
            info["eastAsiaTheme"] = attrs.get("eastAsiaTheme")
            info["eastAsia"] = attrs.get("eastAsia")
            if not info["eastAsia"] and info["eastAsiaTheme"]:
                info["eastAsia"] = self._theme_font(info["eastAsiaTheme"])
            info["ascii"] = attrs.get("ascii")
            if not info["ascii"] and attrs.get("asciiTheme"):
                info["ascii"] = self._theme_font(attrs["asciiTheme"])
            hansi = attrs.get("hAnsi")
            if not hansi and attrs.get("hAnsiTheme"):
                hansi = self._theme_font(attrs["hAnsiTheme"])
            info["name"] = info["eastAsia"] or info["ascii"] or hansi
        m = re.search(r'<w:sz w:val="(\d+)"', x)
        if m:
            info["size"] = int(m.group(1)) / 2.0
        # 未在 run 上显式设置时，回退到段落样式 / Normal 样式
        if info["size"] is None and para is not None:
            try:
                st = para.style
                if st is not None and st.font.size is not None:
                    info["size"] = st.font.size.pt
            except Exception:
                pass
        if info["size"] is None:
            m = re.search(r'<w:docDefaults>.*?<w:sz w:val="(\d+)"', self.document.styles.element.xml, re.S)
            if m:
                info["size"] = int(m.group(1)) / 2.0
        if info["name"] is None and para is not None:
            try:
                st = para.style
                if st is not None and st.font.name:
                    info["name"] = st.font.name
                    info["eastAsia"] = info["eastAsia"] or st.font.name
                    info["ascii"] = info["ascii"] or st.font.name
            except Exception:
                pass
        info["bold"] = bool(re.search(r"<w:b(?:\s[^>]*)?/>", x))
        m = re.search(r'<w:color w:val="([0-9A-Fa-f]{6})"', x)
        if m:
            info["color"] = m.group(1).upper()
        m = re.search(r'<w:spacing w:val="(-?\d+)"', x)
        if m:
            info["spacing"] = int(m.group(1))
        m = re.search(r'<w:em w:val="([^"]+)"', x)
        if m:
            info["em"] = m.group(1)
        info["underline"] = bool(re.search(r"<w:u(?:\s[^>]*)?/>", x))
        return info

    def runs_fonts(self, para):
        return [self.font_of(r, para) for r in para.runs] if para is not None else []

    # ---- 段落格式
    @staticmethod
    def pformat(para):
        x = Doc.pxml(para)
        pf = para.paragraph_format if para is not None else None
        d = {
            "align": str(para.alignment).split(" ")[0] if para is not None and para.alignment is not None else None,
            "first_pt": emu_pt(pf.first_line_indent) if pf else None,
            "left_pt": emu_pt(pf.left_indent) if pf else None,
            "right_pt": emu_pt(pf.right_indent) if pf else None,
            "line": pf.line_spacing if pf else None,
            "before_pt": emu_pt(pf.space_before) if pf else None,
            "after_pt": emu_pt(pf.space_after) if pf else None,
        }
        m = re.search(r'<w:ind[^>]*w:firstLineChars="(\d+)"', x)
        d["first_chars"] = int(m.group(1)) if m else None
        m = re.search(r'<w:spacing[^>]*w:line="(\d+)"[^>]*>', x)
        d["line_twip"] = int(m.group(1)) if m else None
        m = re.search(r'<w:spacing[^>]*w:lineRule="(\w+)"', x)
        d["line_rule"] = m.group(1) if m else None
        m = re.search(r'<w:spacing[^>]*w:beforeLines="(\d+)"', x)
        d["before_lines"] = int(m.group(1)) if m else None
        m = re.search(r'<w:spacing[^>]*w:afterLines="(\d+)"', x)
        d["after_lines"] = int(m.group(1)) if m else None
        d["before_twip_raw"] = int(re.search(r'<w:spacing[^>]*w:before="(\d+)"', x).group(1)) if re.search(r'<w:spacing[^>]*w:before="(\d+)"', x) else None
        d["after_twip_raw"] = int(re.search(r'<w:spacing[^>]*w:after="(\d+)"', x).group(1)) if re.search(r'<w:spacing[^>]*w:after="(\d+)"', x) else None
        d["numPr"] = "<w:numPr" in x
        d["pBdr"] = "<w:pBdr" in x
        return d

    # ---- 页面
    def section(self, idx=0):
        if idx < len(self.document.sections):
            return self.document.sections[idx]
        return self.document.sections[0] if self.document.sections else None

    def page_setup(self, idx=0):
        s = self.section(idx)
        if s is None:
            return {}
        return {
            "w_cm": emu_cm(s.page_width), "h_cm": emu_cm(s.page_height),
            "top_cm": emu_cm(s.top_margin), "bottom_cm": emu_cm(s.bottom_margin),
            "left_cm": emu_cm(s.left_margin), "right_cm": emu_cm(s.right_margin),
            "gutter_cm": emu_cm(s.gutter),
            "header_cm": emu_cm(s.header_distance), "footer_cm": emu_cm(s.footer_distance),
            "landscape": "LAND" in str(s.orientation).upper(),
        }

    def background(self):
        m = re.search(r"<w:background\b(.*?)(?:/>|>(.*?)</w:background>)", self.xml, re.S)
        if not m:
            return {}
        flat = {k: v for _, k, v in re.findall(r'(\w+:)?([\w]+)="([^"]*)"', m.group(1))}
        body = m.group(2) or ""
        title = re.search(r'o:title="([^"]*)"', body)
        return {"color": flat.get("color"), "themeShade": flat.get("themeShade"),
                "title": title.group(1) if title else None,
                "has_tile": "v:fill" in body}

    # ---- 图形 / 图片 / 文本框
    @property
    def drawings(self):
        if self._drawings is None:
            self._drawings = []
            for m in re.finditer(r"<wp:(anchor|inline)\b.*?</wp:\1>", self.xml, re.S):
                x = m.group(0)
                ext = re.search(r"<wp:extent cx=\"(\d+)\" cy=\"(\d+)\"", x)
                posh = re.search(r'<wp:positionH relativeFrom="([^"]+)"[^>]*>\s*<wp:posOffset>(-?\d+)</wp:posOffset>', x, re.S)
                posv = re.search(r'<wp:positionV relativeFrom="([^"]+)"[^>]*>\s*<wp:posOffset>(-?\d+)</wp:posOffset>', x, re.S)
                descr = re.search(r'<wp:docPr[^>]*descr="([^"]*)"', x) or re.search(r'<pic:cNvPr[^>]*descr="([^"]*)"', x)
                name = re.search(r'<wp:docPr[^>]*name="([^"]*)"', x)
                geom = re.search(r'<a:prstGeom prst="([^"]+)"', x)
                ln = re.search(r'<a:ln w="(\d+)"', x)
                dash = re.search(r'<a:prstDash val="([^"]+)"', x)
                fill = re.search(r"<a:solidFill><a:schemeClr val=\"([^\"]+)\"", x)
                self._drawings.append({
                    "type": m.group(1), "xml": x,
                    "w_cm": emu_cm(ext.group(1)) if ext else None,
                    "h_cm": emu_cm(ext.group(2)) if ext else None,
                    "posh_rel": posh.group(1) if posh else None,
                    "posh_cm": emu_cm(posh.group(2)) if posh else None,
                    "posv_rel": posv.group(1) if posv else None,
                    "posv_cm": emu_cm(posv.group(2)) if posv else None,
                    "descr": descr.group(1) if descr else "",
                    "name": name.group(1) if name else "",
                    "geom": geom.group(1) if geom else None,
                    "line_pt": emu_pt(ln.group(1)) if ln else None,
                    "dash": dash.group(1) if dash else None,
                    "color": fill.group(1) if fill else None,
                    "wrap": ("tight" if "<wp:wrapTight" in x else
                             "square" if "<wp:wrapSquare" in x else
                             "through" if "<wp:wrapThrough" in x else
                             "topBottom" if "<wp:wrapTopAndBottom" in x else
                             "none" if "<wp:wrapNone" in x else "inline"),
                    "locked_aspect": ("noChangeAspect" in x and "a:picLocks" in x),
                    "behind": 'behindDoc="1"' in x,
                })
        return self._drawings

    @staticmethod
    def _vml_rotation(style):
        """WPS 会把 90 度写成 rotation:-5898240f（1/65536 度），统一换算为度。"""
        m = re.search(r"rotation:(-?\d+)(?:f)?", style or "")
        if not m:
            return 0
        val = int(m.group(1))
        return round(val / 65536) if abs(val) > 360 else val

    @property
    def vml(self):
        if self._vml is None:
            self._vml = []
            pattern = r"<v:shape\b[^>]*>.*?</v:shape>|<v:line\b[^>]*(?:/>|>.*?</v:line>)"
            for m in re.finditer(pattern, self.xml, re.S):
                x = m.group(0)
                style = re.search(r'style="([^"]*)"', x)
                st = style.group(1) if style else ""
                texts = re.findall(r"<w:t(?:\s[^>]*)?>(.*?)</w:t>", x, re.S)
                self._vml.append({
                    "tag": "shape" if x.startswith("<v:shape") else "line",
                    "xml": x, "style": st, "text": "".join(texts),
                    "rotation": self._vml_rotation(st),
                    "filled_f": "filled=\"f\"" in x or "filled='f'" in x,
                    "stroked_f": "stroked=\"f\"" in x or "stroked='f'" in x,
                })
        return self._vml

    def images(self):
        return [d for d in self.drawings if d["geom"] in ("rect", "ellipse", None)
                and ("<a:blip" in d["xml"] or "r:embed" in d["xml"])]

    def original_image_ratio(self, drawing):
        """返回图片原始尺寸(cm)，用于校验按比例缩放。"""
        m = re.search(r'r:embed="(rId\d+)"', drawing["xml"])
        if not m or Image is None:
            return None
        rid = m.group(1)
        rels = self.parts.get("word/_rels/document.xml.rels", "")
        rm = re.search(r'<Relationship[^>]*Id="%s"[^>]*Target="([^"]+)"' % rid, rels)
        if not rm:
            rm = re.search(r'<Relationship[^>]*Target="([^"]+)"[^>]*Id="%s"' % rid, rels)
        if not rm:
            return None
        target = rm.group(1).lstrip("/")
        name = "word/" + target if not target.startswith("word/") else target
        try:
            with zipfile.ZipFile(str(self.path)) as z:
                data = io.BytesIO(z.read(name))
            im = Image.open(data)
            return (round(im.width / 96 * 2.54, 3), round(im.height / 96 * 2.54, 3))
        except Exception:
            return None

    def em_count(self, word, exclude_first_para=False):
        """统计带着重号的 word 出现次数。"""
        total = 0
        paras = self.paragraphs[1:] if exclude_first_para else self.paragraphs
        for p in paras:
            for r in p.runs:
                if word in r.text:
                    info = self.font_of(r, p)
                    if info.get("em") not in (None, "none"):
                        total += r.text.count(word)
        return total

    def word_count(self, word, exclude_first_para=False):
        paras = self.paragraphs[1:] if exclude_first_para else self.paragraphs
        return sum(p.text.count(word) for p in paras)

    def numbering_has_symbol(self, *symbols):
        return any(s in self.numbering_xml for s in symbols)

    def field_codes(self):
        codes = []
        for k, v in self.parts.items():
            if re.search(r"word/(header|footer)\d+\.xml$", k):
                codes += re.findall(r"<w:instrText[^>]*>(.*?)</w:instrText>", v, re.S)
        return [c.strip() for c in codes]


# ---------------------------------------------------------------- pptx 解析
# 只依赖标准库（zipfile + ElementTree）读取 OOXML，学生机无需额外安装 python-pptx。
PP_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
PP_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
PP_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _pt(tag):
    return "{%s}%s" % (PP_P, tag)


def _at(tag):
    return "{%s}%s" % (PP_A, tag)


def _rt(tag):
    return "{%s}%s" % (PP_R, tag)


def _fnum(v, default=None):
    try:
        return float(v)
    except (TypeError, ValueError):
        return default


def image_px(data):
    """图片像素尺寸 (w, h)：优先 Pillow，缺失时按 PNG/JPEG 文件头解析。"""
    if Image is not None and data:
        try:
            return Image.open(io.BytesIO(data)).size
        except Exception:
            pass
    try:
        if data[:8] == b"\x89PNG\r\n\x1a\n":
            return (int.from_bytes(data[16:20], "big"), int.from_bytes(data[20:24], "big"))
        if data[:2] == b"\xff\xd8":
            i = 2
            while i < len(data) - 9:
                if data[i] != 0xFF:
                    i += 1
                    continue
                marker = data[i + 1]
                if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7,
                              0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                    h = int.from_bytes(data[i + 5:i + 7], "big")
                    w = int.from_bytes(data[i + 7:i + 9], "big")
                    return (w, h)
                i += 2 + int.from_bytes(data[i + 2:i + 4], "big")
    except Exception:
        pass
    return None


class PptRun:
    """一段文字（a:r / a:fld）及其字体、颜色、效果。"""

    def __init__(self, el):
        self.el = el
        node = el.find(_at("t"))
        self.text = (node.text or "") if node is not None else ""
        self.size = None
        self.bold = False
        self.italic = False
        self.underline = False
        self.latin = None
        self.ea = None
        self.color = None        # srgb 十六进制
        self.scheme = None       # tx1 / dk1 / accent1 ……
        self.fill = None         # solid / grad / none
        self.shadow = False
        rpr = el.find(_at("rPr"))
        if rpr is None:
            return
        if rpr.get("sz"):
            self.size = (_fnum(rpr.get("sz")) or 0) / 100.0
        self.bold = rpr.get("b") in ("1", "true")
        self.italic = rpr.get("i") in ("1", "true")
        u = rpr.get("u")
        self.underline = bool(u and u != "none")
        lat = rpr.find(_at("latin"))
        ea = rpr.find(_at("ea"))
        if lat is not None:
            self.latin = lat.get("typeface")
        if ea is not None:
            self.ea = ea.get("typeface")
        solid = rpr.find(_at("solidFill"))
        if solid is not None:
            self.fill = "solid"
            sc = solid.find(_at("srgbClr"))
            sch = solid.find(_at("schemeClr"))
            prst = solid.find(_at("prstClr"))
            if sc is not None:
                self.color = sc.get("val")
            elif sch is not None:
                self.scheme = sch.get("val")
            elif prst is not None:
                self.scheme = prst.get("val")
        elif rpr.find(_at("gradFill")) is not None:
            self.fill = "grad"
        elif rpr.find(_at("noFill")) is not None:
            self.fill = "none"
        eff = rpr.find(_at("effectLst"))
        self.shadow = eff is not None and eff.find(_at("outerShdw")) is not None

    def color_hex(self):
        """把主题色名归一成可判定的值：深色/黑返回 000000。"""
        if self.color:
            return self.color.upper()
        if self.scheme in ("tx1", "dk1", "black"):
            return "000000"
        return None


class PptPara:
    """一个段落：对齐、行距、项目符号、字号（含段落级默认）。"""

    def __init__(self, el):
        self.el = el
        self.runs = [PptRun(r) for r in el.findall(_at("r"))]
        self.flds = [PptRun(r) for r in el.findall(_at("fld"))]
        self.text = "".join(x.text for x in self.runs + self.flds)
        self.align = None
        self.level = 0
        self.mar_l = None
        self.indent = None
        self.line_pct = None
        self.line_pt = None
        self.bullet_type = None      # char / auto / none
        self.bullet = None
        self.def_size = None
        self.def_bold = False
        self.def_latin = None
        self.def_ea = None
        ppr = el.find(_at("pPr"))
        if ppr is not None:
            self.align = ppr.get("algn")
            self.level = int(_fnum(ppr.get("lvl"), 0) or 0)
            self.mar_l = emu_cm(ppr.get("marL"))
            self.indent = emu_cm(ppr.get("indent"))
            ln = ppr.find(_at("lnSpc"))
            if ln is not None:
                pct = ln.find(_at("spcPct"))
                pts = ln.find(_at("spcPts"))
                if pct is not None:
                    self.line_pct = (_fnum(pct.get("val"), 0) or 0) / 100000.0
                if pts is not None:
                    self.line_pt = (_fnum(pts.get("val"), 0) or 0) / 100.0
            bu = ppr.find(_at("buChar"))
            num = ppr.find(_at("buAutoNum"))
            if bu is not None:
                self.bullet_type, self.bullet = "char", bu.get("char")
            elif num is not None:
                self.bullet_type, self.bullet = "auto", num.get("type")
            elif ppr.find(_at("buNone")) is not None:
                self.bullet_type = "none"
            d = ppr.find(_at("defRPr"))
            if d is not None:
                if d.get("sz"):
                    self.def_size = (_fnum(d.get("sz")) or 0) / 100.0
                self.def_bold = d.get("b") in ("1", "true")
                lat, ea = d.find(_at("latin")), d.find(_at("ea"))
                if lat is not None:
                    self.def_latin = lat.get("typeface")
                if ea is not None:
                    self.def_ea = ea.get("typeface")
        self.end_size = None
        ep = el.find(_at("endParaRPr"))
        if ep is not None:
            if ep.get("sz"):
                self.end_size = (_fnum(ep.get("sz")) or 0) / 100.0
            if not self.def_size:
                self.def_size = self.end_size

    def sizes(self):
        out = [r.size for r in self.runs + self.flds if r.size]
        if not out and self.def_size:
            out = [self.def_size]
        return out

    def size(self):
        s = self.sizes()
        return max(s) if s else None

    def fonts(self):
        out = []
        for r in self.runs + self.flds:
            if r.latin:
                out.append(r.latin)
            if r.ea:
                out.append(r.ea)
        if not out:
            out = [x for x in (self.def_latin, self.def_ea) if x]
        return out

    def bold(self):
        return any(r.bold for r in self.runs + self.flds) or self.def_bold


class PptShape:
    """幻灯片上的一个形状（文本框 / 图片 / 视频 / 组合）。"""

    def __init__(self, ppt, slide, el, kind, transform=None):
        self.ppt = ppt
        self.slide = slide
        self.el = el
        self.kind = kind
        self.children = []
        c = el.find(".//" + _pt("cNvPr"))
        self.name = c.get("name") if c is not None else ""
        self.shape_id = c.get("id") if c is not None else None
        ph = el.find(".//" + _pt("ph"))
        self.ph_type = (ph.get("type") if ph is not None else None)
        self.ph_idx = (ph.get("idx") if ph is not None else None)
        self.has_ph = ph is not None
        # 位置与尺寸（厘米）
        xf = el.find("./" + _pt("spPr") + "/" + _at("xfrm"))
        if xf is None:
            xf = el.find("./" + _pt("grpSpPr") + "/" + _at("xfrm"))
        self.xml_xfrm = xf is not None
        self.x = self.y = self.w = self.h = None
        if xf is not None:
            off, ext = xf.find(_at("off")), xf.find(_at("ext"))
            if off is not None and ext is not None:
                x, y = emu_cm(off.get("x")), emu_cm(off.get("y"))
                w, h = emu_cm(ext.get("cx")), emu_cm(ext.get("cy"))
                if transform:
                    x, y, w, h = transform(x, y, w, h)
                self.x, self.y, self.w, self.h = x, y, w, h
        # 文本
        body = el.find(_pt("txBody"))
        self.paras = [PptPara(p) for p in body.findall(_at("p"))] if body is not None else []
        self.text = "\n".join(p.text for p in self.paras)
        self.body_pr = body.find(_at("bodyPr")) if body is not None else None
        self.font_scale = 1.0
        if self.body_pr is not None:
            naf = self.body_pr.find(_at("normAutofit"))
            if naf is not None and naf.get("fontScale"):
                self.font_scale = (_fnum(naf.get("fontScale"), 100000) or 100000) / 100000.0
        # 图片 / 视频
        self.media_part = None
        self.img_bytes = None
        self.img_size = None
        self.crop = (0.0, 0.0, 0.0, 0.0)
        self.is_video = False
        if kind == "pic":
            blip = el.find(".//" + _at("blip"))
            rid = blip.get(_rt("embed")) if blip is not None else None
            if rid:
                self.media_part = ppt.rel_target(slide.part, rid)
                self.img_bytes = ppt.part_bytes(self.media_part)
                self.img_size = image_px(self.img_bytes)
            src = el.find(".//" + _at("srcRect"))
            if src is not None:
                self.crop = tuple((_fnum(src.get(k), 0) or 0) / 100000.0
                                  for k in ("l", "t", "r", "b"))
            vid = el.find(".//" + _at("videoFile"))
            if vid is not None and vid.get(_rt("link")):
                self.is_video = True
            if (self.media_part or "").lower().endswith((".mp4", ".wmv", ".avi", ".mov")):
                self.is_video = True
        # 效果
        self.shadow = False
        self.fill = None
        sp_pr = el.find(_pt("spPr"))
        if sp_pr is not None:
            eff = sp_pr.find(_at("effectLst"))
            self.shadow = eff is not None and eff.find(_at("outerShdw")) is not None
            if sp_pr.find(_at("noFill")) is not None:
                self.fill = "none"
            elif sp_pr.find(_at("solidFill")) is not None:
                self.fill = "solid"
            elif sp_pr.find(_at("gradFill")) is not None:
                self.fill = "grad"

    # ---- 几何
    def geom(self):
        """返回 (x, y, w, h) 厘米；占位符未写 xfrm 时按版式/母版继承。"""
        if self.x is not None:
            return (self.x, self.y, self.w, self.h)
        g = self.slide.inherit_geom(self)
        return g if g else (None, None, None, None)

    @property
    def left(self):
        return self.geom()[0]

    @property
    def top(self):
        return self.geom()[1]

    @property
    def width(self):
        return self.geom()[2]

    @property
    def height(self):
        return self.geom()[3]

    @property
    def right(self):
        x, _, w, _ = self.geom()
        return None if x is None or w is None else round(x + w, 3)

    @property
    def bottom(self):
        _, y, _, h = self.geom()
        return None if y is None or h is None else round(y + h, 3)

    @property
    def center_x(self):
        x, _, w, _ = self.geom()
        return None if x is None or w is None else round(x + w / 2.0, 3)

    @property
    def center_y(self):
        _, y, _, h = self.geom()
        return None if y is None or h is None else round(y + h / 2.0, 3)

    @property
    def ratio(self):
        """图片显示宽高比（考虑裁剪）。"""
        w, h = self.width, self.height
        if not w or not h:
            return None
        return w / h

    def img_ratio(self):
        """嵌入图片的原始像素宽高比（考虑裁剪）。"""
        if not self.img_size:
            return None
        l, t, r, b = self.crop
        iw = self.img_size[0] * max(0.0, 1 - l - r)
        ih = self.img_size[1] * max(0.0, 1 - t - b)
        if not iw or not ih:
            return None
        return iw / ih

    def aspect_locked(self, tol=0.03):
        """显示比例与原始图片比例一致，即“锁定纵横比”后缩放。"""
        a, b = self.ratio, self.img_ratio()
        if not a or not b:
            return False
        return abs(a - b) / b <= tol

    # ---- 文本
    def para_sizes(self):
        return [p.size() for p in self.paras if p.size()]

    def all_sizes(self):
        return [s for s in self.para_sizes()]

    def font_names(self):
        out = []
        for p in self.paras:
            out += p.fonts()
        return out

    def bullet_of(self, para):
        """解析段落的实际项目符号：段落 → 版式 → 母版。"""
        if para.bullet_type == "char":
            return para.bullet
        if para.bullet_type == "auto":
            return "auto"
        if para.bullet_type == "none":
            return None
        return self.slide.inherit_bullet(self, para.level)


class PptSlide:
    def __init__(self, ppt, index, part):
        self.ppt = ppt
        self.index = index
        self.part = part
        self.xml = ppt.parts.get(part, "")
        self.tree = ET.fromstring(ppt.read_part(part))
        self.shapes = []
        self._layout_ph = {}
        self._layout_bullets = {}
        self._master_bullets = {}
        tree = self.tree.find(_pt("cSld") + "/" + _pt("spTree"))
        if tree is not None:
            self._walk(tree, None)
        rel = ppt.rel_map(part)
        self.layout_part = next((t for t, ty in rel.values() if ty.endswith("slideLayout")), None)
        self.layout_name, self.layout_type = ppt.layout_info(self.layout_part)

    # ---- 形状遍历（组合按父级变换展开）
    def _walk(self, node, transform):
        for ch in node:
            tag = ch.tag
            if tag == _pt("sp"):
                self.shapes.append(PptShape(self.ppt, self, ch, "sp", transform))
            elif tag == _pt("pic"):
                self.shapes.append(PptShape(self.ppt, self, ch, "pic", transform))
            elif tag == _pt("graphicFrame"):
                self.shapes.append(PptShape(self.ppt, self, ch, "frame", transform))
            elif tag == _pt("grpSp"):
                grp = PptShape(self.ppt, self, ch, "group", transform)
                self.shapes.append(grp)
                inner = None
                xf = ch.find(_pt("grpSpPr") + "/" + _at("xfrm"))
                if xf is not None:
                    off, ext = xf.find(_at("off")), xf.find(_at("ext"))
                    cho, che = xf.find(_at("chOff")), xf.find(_at("chExt"))
                    if None not in (off, ext, cho, che):
                        gx, gy = emu_cm(off.get("x")) or 0, emu_cm(off.get("y")) or 0
                        gw = emu_cm(ext.get("cx")) or 0
                        gh = emu_cm(ext.get("cy")) or 0
                        cx, cy = emu_cm(cho.get("x")) or 0, emu_cm(cho.get("y")) or 0
                        cw = emu_cm(che.get("cx")) or 1
                        chh = emu_cm(che.get("cy")) or 1
                        sx, sy = (gw / cw if cw else 1), (gh / chh if chh else 1)
                        if transform:
                            def inner(x, y, w, h, _gx=gx, _gy=gy, _cx=cx, _cy=cy,
                                      _sx=sx, _sy=sy, _tf=transform):
                                return _tf(_gx + (x - _cx) * _sx, _gy + (y - _cy) * _sy,
                                           w * _sx, h * _sy)
                        else:
                            def inner(x, y, w, h, _gx=gx, _gy=gy, _cx=cx, _cy=cy,
                                      _sx=sx, _sy=sy):
                                return (_gx + (x - _cx) * _sx, _gy + (y - _cy) * _sy,
                                        w * _sx, h * _sy)
                self._walk(ch, inner)
            elif tag == _pt("cxnSp"):
                self.shapes.append(PptShape(self.ppt, self, ch, "connector", transform))

    # ---- 继承
    def _layout_placeholders(self):
        if self._layout_ph:
            return self._layout_ph
        if not self.layout_part:
            return {}
        try:
            tree = ET.fromstring(self.ppt.read_part(self.layout_part))
        except Exception:
            return {}
        body = tree.find(_pt("cSld") + "/" + _pt("spTree"))
        if body is None:
            return {}
        for sp in body.findall(_pt("sp")):
            ph = sp.find(".//" + _pt("ph"))
            if ph is None:
                continue
            key = (ph.get("type") or "obj", ph.get("idx") or "0")
            xf = sp.find(_pt("spPr") + "/" + _at("xfrm"))
            geom = None
            if xf is not None:
                off, ext = xf.find(_at("off")), xf.find(_at("ext"))
                if off is not None and ext is not None:
                    geom = (emu_cm(off.get("x")), emu_cm(off.get("y")),
                            emu_cm(ext.get("cx")), emu_cm(ext.get("cy")))
            lst = sp.find(_pt("txBody") + "/" + _at("lstStyle"))
            self._layout_ph[key] = {"geom": geom, "lst": lst}
        return self._layout_ph

    def inherit_geom(self, shape):
        if not shape.has_ph:
            return None
        ph = self._layout_placeholders()
        for key in ((shape.ph_type or "obj", shape.ph_idx or "0"),
                    (shape.ph_type or "obj", "1"),
                    ("obj", shape.ph_idx or "1")):
            item = ph.get(key)
            if item and item["geom"]:
                return item["geom"]
        return self.ppt.master_placeholder_geom(shape.ph_type, shape.ph_idx)

    def inherit_bullet(self, shape, level):
        if not shape.has_ph:
            return None
        ph = self._layout_placeholders()
        item = ph.get((shape.ph_type or "obj", shape.ph_idx or "1"))
        char = self.ppt.bullet_in_lst(item["lst"] if item else None, level)
        if char is not None:
            return char
        return self.ppt.master_bullet(level)

    # ---- 查询
    def title_shape(self):
        for s in self.shapes:
            if s.has_ph and (s.ph_type in ("title", "ctrTitle")):
                return s
        if self.layout_type == "blank":
            return None
        for s in self.shapes:
            if s.kind == "sp" and s.text.strip():
                return s
        return None

    def title_text(self):
        s = self.title_shape()
        return s.text.strip() if s else ""

    def body_shapes(self):
        """非标题的文字形状（占位符或文本框）。"""
        out = []
        for s in self.shapes:
            if s.kind != "sp" or s is self.title_shape():
                continue
            if s.text.strip() or (s.has_ph and s.ph_type not in ("title", "ctrTitle")):
                out.append(s)
        return out

    def body_text(self):
        return "\n".join(s.text for s in self.body_shapes())

    def shape_text(self, *keywords):
        for s in self.shapes:
            if all(k in s.text for k in keywords):
                return s
        return None

    def pics(self, video=None):
        out = [s for s in self.shapes if s.kind == "pic"]
        if video is True:
            return [s for s in out if s.is_video]
        if video is False:
            return [s for s in out if not s.is_video]
        return out

    def text_all(self):
        return "\n".join(s.text for s in self.shapes if s.text)

    def text_shapes(self):
        return [s for s in self.shapes if s.kind == "sp" and s.text.strip()]


def _grad_info(bg):
    """解析 p:bg 的填充：渐变方向/色标、纯色、图片。"""
    info = {"kind": None, "path": None, "fill_to": None, "lin_ang": None,
            "stops": [], "scheme": None}
    if bg is None:
        return info
    bgpr = bg.find(_pt("bgPr"))
    if bgpr is None:
        ref = bg.find(_pt("bgRef"))
        if ref is not None:
            info["kind"] = "ref"
        return info
    g = bgpr.find(_at("gradFill"))
    if g is not None:
        info["kind"] = "grad"
        path = g.find(_at("path"))
        if path is not None:
            info["path"] = path.get("path")
            ftr = path.find(_at("fillToRect"))
            if ftr is not None:
                info["fill_to"] = tuple(int(_fnum(ftr.get(k), 0) or 0) // 1000
                                        for k in ("l", "t", "r", "b"))
        lin = g.find(_at("lin"))
        if lin is not None:
            info["lin_ang"] = (_fnum(lin.get("ang"), 0) or 0) / 60000.0
        for gs in g.findall(_at("gsLst") + "/" + _at("gs")):
            sc = gs.find(".//" + _at("srgbClr"))
            sch = gs.find(".//" + _at("schemeClr"))
            info["stops"].append({
                "pos": (_fnum(gs.get("pos"), 0) or 0) / 1000.0,
                "color": sc.get("val").upper() if sc is not None else None,
                "scheme": sch.get("val") if sch is not None else None})
    elif bgpr.find(_at("solidFill")) is not None:
        info["kind"] = "solid"
        solid = bgpr.find(_at("solidFill"))
        sc = solid.find(_at("srgbClr"))
        sch = solid.find(_at("schemeClr"))
        info["scheme"] = (sc.get("val").upper() if sc is not None else
                          (sch.get("val") if sch is not None else None))
    elif bgpr.find(_at("blipFill")) is not None:
        info["kind"] = "picture"
    return info


class Ppt:
    """对 pptx（OOXML）的轻量封装：母版、版式、幻灯片、形状、图片。"""

    def __init__(self, path):
        self.path = Path(path)
        with zipfile.ZipFile(str(self.path)) as z:
            self.names = z.namelist()
            self.parts = {}
            self.blobs = {}
            for n in self.names:
                if n.endswith("/"):
                    continue
                try:
                    data = z.read(n)
                except Exception:
                    continue
                if n.endswith(".xml") or n.endswith(".rels"):
                    self.parts[n] = data.decode("utf-8", "ignore")
                else:
                    self.blobs[n] = data
        pres = self.pres = ET.fromstring(self.read_part("ppt/presentation.xml"))
        sz = pres.find(_pt("sldSz"))
        self.slide_w = emu_cm(sz.get("cx")) if sz is not None else 25.4
        self.slide_h = emu_cm(sz.get("cy")) if sz is not None else 19.05
        self._rel_cache = {}
        self._layout_cache = {}
        self._master_bullets = {}
        self.master = None
        self.master_bg = {"kind": None}
        self.master_shapes = []
        prels = self.rel_map("ppt/presentation.xml")
        self.master_part = next((t for t, ty in prels.values() if ty.endswith("slideMaster")), None)
        self._load_master()
        order = []
        lst = pres.find(_pt("sldIdLst"))
        if lst is not None:
            for sid in lst.findall(_pt("sldId")):
                rid = sid.get(_rt("id"))
                tgt = prels.get(rid)
                if tgt:
                    order.append(tgt[0])
        if not order:
            order = sorted(k for k in self.parts
                           if re.match(r"ppt/slides/slide\d+\.xml$", k))
        self.slides = [PptSlide(self, i + 1, part) for i, part in enumerate(order)]

    # ---- 包内访问
    def read_part(self, part):
        if part in self.parts:
            return self.parts[part].encode("utf-8")
        if part in self.blobs:
            return self.blobs[part]
        return b""

    def part_bytes(self, part):
        if not part:
            return None
        return self.blobs.get(part)

    def rel_map(self, part):
        """返回 {rId: (已解析的包内路径, 关系类型)}。"""
        if part in self._rel_cache:
            return self._rel_cache[part]
        out = {}
        base = part.rsplit("/", 1)[0] if "/" in part else ""
        rels_name = "%s/_rels/%s.rels" % (base, part.rsplit("/", 1)[-1])
        if rels_name in self.parts:
            try:
                tree = ET.fromstring(self.parts[rels_name].encode("utf-8"))
                for e in tree:
                    tgt = e.get("Target") or ""
                    if tgt.startswith("/"):
                        resolved = tgt.lstrip("/")
                    elif tgt.startswith("http"):
                        resolved = tgt
                    else:
                        resolved = posixpath.normpath(posixpath.join(base, tgt))
                    out[e.get("Id")] = (resolved, (e.get("Type") or ""))
            except Exception:
                pass
        self._rel_cache[part] = out
        return out

    def rel_target(self, part, rid):
        item = self.rel_map(part).get(rid)
        return item[0] if item else None

    def layout_info(self, part):
        if not part:
            return ("", None)
        if part in self._layout_cache:
            return self._layout_cache[part]
        info = ("", None)
        try:
            tree = ET.fromstring(self.read_part(part))
            c = tree.find(_pt("cSld"))
            info = (c.get("name") if c is not None else "", tree.get("type"))
        except Exception:
            pass
        self._layout_cache[part] = info
        return info

    # ---- 母版
    def _load_master(self):
        if not self.master_part:
            return
        try:
            tree = ET.fromstring(self.read_part(self.master_part))
        except Exception:
            return
        self.master = tree
        bg = tree.find(_pt("cSld") + "/" + _pt("bg"))
        self.master_bg = _grad_info(bg)
        body = tree.find(_pt("cSld") + "/" + _pt("spTree"))
        if body is None:
            return
        fake = PptSlide.__new__(PptSlide)   # 只为复用形状解析，不含版式
        fake.ppt, fake.part, fake.shapes = self, self.master_part, []
        fake._layout_ph, fake._master_bullets = {}, {}
        fake.layout_part, fake.layout_name, fake.layout_type = None, "", None
        for ch in body:
            if ch.tag == _pt("pic"):
                self.master_shapes.append(PptShape(self, fake, ch, "pic"))
            elif ch.tag == _pt("sp"):
                self.master_shapes.append(PptShape(self, fake, ch, "sp"))

    def master_placeholder_geom(self, ph_type, ph_idx):
        """母版占位符几何：先按 idx 精确匹配，再退回同类型占位符。"""
        if self.master is None:
            return None
        body = self.master.find(_pt("cSld") + "/" + _pt("spTree"))
        if body is None:
            return None
        want_type, want_idx = (ph_type or "obj"), str(ph_idx or "0")
        by_idx, by_type = None, None
        for sp in body.findall(_pt("sp")):
            ph = sp.find(".//" + _pt("ph"))
            if ph is None:
                continue
            xf = sp.find(_pt("spPr") + "/" + _at("xfrm"))
            if xf is None:
                continue
            off, ext = xf.find(_at("off")), xf.find(_at("ext"))
            if off is None or ext is None:
                continue
            geom = (emu_cm(off.get("x")), emu_cm(off.get("y")),
                    emu_cm(ext.get("cx")), emu_cm(ext.get("cy")))
            if str(ph.get("idx") or "0") == want_idx and by_idx is None:
                by_idx = geom
            if (ph.get("type") or "obj") == want_type and by_type is None:
                by_type = geom
        return by_idx or by_type

    def bullet_in_lst(self, lst, level):
        """从 lstStyle 取某级项目符号字符；未显式设置返回 None。"""
        if lst is None:
            return None
        node = lst.find(_at("lvl%dpPr" % (level + 1)))
        if node is None:
            return None
        if node.find(_at("buNone")) is not None:
            return None
        bu = node.find(_at("buChar"))
        if bu is not None:
            return bu.get("char")
        if node.find(_at("buAutoNum")) is not None:
            return "auto"
        return None

    def master_bullet(self, level):
        if level in self._master_bullets:
            return self._master_bullets[level]
        char = None
        if self.master is not None:
            styles = self.master.find(_pt("txStyles"))
            body = styles.find(_pt("bodyStyle")) if styles is not None else None
            char = self.bullet_in_lst(body, level)
            if char is None and body is None:
                char = "•" if level == 0 else None
        self._master_bullets[level] = char
        return char

    # ---- 便捷
    def slide(self, idx):
        if 1 <= idx <= len(self.slides):
            return self.slides[idx - 1]
        return None

    def master_bg_picture(self):
        """母版上位于最底层的图片（背景图）。"""
        for s in self.master_shapes:
            if s.kind == "pic":
                return s
        return None

    def theme_fonts(self):
        out = {}
        for name, xml in self.parts.items():
            if re.search(r"theme/theme\d+\.xml$", name):
                for kind, block in re.findall(r"<a:(majorFont|minorFont)>(.*?)</a:\1>", xml, re.S):
                    ea = re.search(r'<a:ea[^>]*typeface="([^"]*)"', block)
                    if ea:
                        out[kind] = ea.group(1)
        return out


class Ctx:
    """评分上下文：.pptx 用内置 Ppt 解析，.docx 用 Doc，其余格式留给任务脚本自理。"""

    PPT_SUFFIX = (".pptx", ".pptm")

    def __init__(self, path, task_dir=None, expected=None):
        self.path = Path(path)
        self.task_dir = Path(task_dir) if task_dir else self.path.parent
        self.expected = expected or self.path.name
        self.doc = None
        self.error = None
        suffix = self.path.suffix.lower()
        self.kind = "pptx" if suffix in self.PPT_SUFFIX else "docx"
        if self.path.exists():
            # 非 DOCX/PPTX 作答文件（图片、视频等）由任务评分程序自行解析，
            # 这里不强行打开，避免把合法的非文档文件误报为损坏。
            if suffix in self.PPT_SUFFIX:
                try:
                    self.doc = Ppt(self.path)
                except Exception as exc:
                    self.error = str(exc)
            elif suffix == ".docx":
                try:
                    self.doc = Doc(self.path)
                except Exception as exc:
                    self.error = str(exc)
        else:
            candidates = []
            try:
                pats = ("*.pptx", "*.pptm") if self.kind == "pptx" else ("*.docx",)
                for pat in pats:
                    candidates += [p.name for p in sorted(Path(task_dir).glob(pat))
                                   if not p.name.startswith("~$")]
            except Exception:
                pass
            listed = "；目录中现有：" + "、".join(candidates[:8]) if candidates else ""
            self.error = f"未在任务目录中找到 {self.expected}{listed}"

    def missing_result(self, total, title):
        ext = "PPTX" if self.kind == "pptx" else "DOCX"
        return {
            "score": 0.0, "max": total, "ok": False, "details": [False],
            "messages": [self.error or "文件不可读"],
            "feedback": (f"找不到或无法打开 {self.expected}。请点“打开作答文档”选中实际作答的 {ext} 文件"
                         f"（放在桌面、U 盘或任意文件夹都行，程序不会移动它）；"
                         f"若文件正被 WPS/Office 编辑，请先保存关闭再批改。{self.error or ''}"),
        }


# ---------------------------------------------------------------- 局域网通信
def local_lan_ip():
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except Exception:
        return "127.0.0.1"


def _ip_int(text):
    parts = [int(p) for p in str(text).split(".")]
    if len(parts) != 4:
        raise ValueError(text)
    return (parts[0] << 24) | (parts[1] << 16) | (parts[2] << 8) | parts[3]


def _int_ip(num):
    num &= 0xFFFFFFFF
    return ".".join(str((num >> s) & 0xFF) for s in (24, 16, 8, 0))


def _win_iface_pairs():
    """Windows 下用 ctypes 直接读网卡 IP/掩码（不启动 ipconfig 子进程）。

   为什么不用 subprocess：部分装了杀毒软件的机器首次创建子进程要等 8 秒以上，
    会把"自动发现教师端"拖慢。GetAdaptersAddresses 只要十几毫秒。
    """
    import ctypes
    from ctypes import wintypes

    class SOCKET_ADDRESS(ctypes.Structure):
        _fields_ = [("lpSockaddr", ctypes.POINTER(ctypes.c_byte)),
                    ("iSockaddrLength", ctypes.c_int)]

    class UNICAST(ctypes.Structure):
        pass

    UNICAST._fields_ = [("Length", wintypes.ULONG), ("Flags", wintypes.DWORD),
                        ("Next", ctypes.POINTER(UNICAST)),
                        ("Address", SOCKET_ADDRESS),
                        ("PrefixOrigin", ctypes.c_int), ("SuffixOrigin", ctypes.c_int),
                        ("DadState", ctypes.c_int),
                        ("ValidLifetime", wintypes.ULONG),
                        ("PreferredLifetime", wintypes.ULONG),
                        ("LeaseLifetime", wintypes.ULONG),
                        ("OnLinkPrefixLength", ctypes.c_ubyte)]

    class ADAPTER(ctypes.Structure):
        pass

    ADAPTER._fields_ = [("Length", wintypes.ULONG), ("IfIndex", wintypes.DWORD),
                        ("Next", ctypes.POINTER(ADAPTER)),
                        ("AdapterName", ctypes.c_char_p),
                        ("FirstUnicastAddress", ctypes.POINTER(UNICAST)),
                        ("FirstAnycastAddress", ctypes.c_void_p),
                        ("FirstMulticastAddress", ctypes.c_void_p),
                        ("FirstDnsServerAddress", ctypes.c_void_p),
                        ("DnsSuffix", ctypes.c_wchar_p),
                        ("Description", ctypes.c_wchar_p),
                        ("FriendlyName", ctypes.c_wchar_p),
                        ("PhysicalAddress", ctypes.c_ubyte * 8),
                        ("PhysicalAddressLength", wintypes.DWORD),
                        ("Flags", wintypes.DWORD), ("Mtu", wintypes.DWORD),
                        ("IfType", wintypes.DWORD), ("OperStatus", ctypes.c_int),
                        ("Ipv6IfIndex", wintypes.DWORD),
                        ("ZoneIndices", wintypes.DWORD * 16),
                        ("FirstPrefix", ctypes.c_void_p)]

    buf = ctypes.create_string_buffer(32 * 1024)
    size = wintypes.ULONG(len(buf))
    flags = 0x0002 | 0x0004 | 0x0008        # 跳过 anycast/multicast/dns，省时间
    fn = ctypes.windll.iphlpapi.GetAdaptersAddresses
    fn.argtypes = [wintypes.ULONG, wintypes.ULONG, ctypes.c_void_p,
                   ctypes.POINTER(ADAPTER), ctypes.POINTER(wintypes.ULONG)]
    fn.restype = wintypes.ULONG
    ptr = ctypes.cast(buf, ctypes.POINTER(ADAPTER))
    rc = fn(socket.AF_INET, flags, None, ptr, ctypes.byref(size))
    if rc == 111:                          # ERROR_BUFFER_OVERFLOW
        buf = ctypes.create_string_buffer(size.value)
        ptr = ctypes.cast(buf, ctypes.POINTER(ADAPTER))
        rc = fn(socket.AF_INET, flags, None, ptr, ctypes.byref(size))
    if rc != 0:
        raise OSError(f"GetAdaptersAddresses={rc}")
    out = []
    p = ptr
    while p:
        ad = p.contents
        u = ad.FirstUnicastAddress
        while u:
            ua = u.contents
            sa = ua.Address
            if sa.lpSockaddr and sa.iSockaddrLength >= 8:
                raw = ctypes.string_at(sa.lpSockaddr, sa.iSockaddrLength)
                ip = socket.inet_ntoa(raw[4:8])
                plen = ua.OnLinkPrefixLength or 24
                mask = _int_ip(0xFFFFFFFF << (32 - plen))
                out.append((ip, mask))
            u = ua.Next
        p = ad.Next
    return out


_LAN_CACHE = {"t": 0.0, "v": []}


def lan_interfaces(use_cache=True):
    """返回本机可用的 (IP, 子网掩码) 列表。

    子网掩码优先 ctypes（Windows）/ psutil，其次解析 ipconfig / ip addr；都拿不到按 /24 估算。
    广播地址必须按真实掩码算：教室网常用 /22、/23，只发 x.x.x.255 的广播会漏掉
    另一个网段的教师机（例如学生在 10.3.25.x、教师在 10.3.24.x）。
    """
    if use_cache and _LAN_CACHE["v"] and time.time() - _LAN_CACHE["t"] < 120:
        return list(_LAN_CACHE["v"])
    pairs = []
    if os.name == "nt":
        try:
            pairs = _win_iface_pairs()
        except Exception:
            pairs = []
    if not pairs:
        try:
            import psutil  # type: ignore
            for _name, addrs in psutil.net_if_addrs().items():
                for a in addrs:
                    if getattr(a, "family", None) == socket.AF_INET and a.address and a.netmask:
                        pairs.append((a.address, a.netmask))
        except Exception:
            pass
    if not pairs:
        try:
            if os.name == "nt":
                txt = subprocess.run(["ipconfig"], capture_output=True, text=True,
                                     encoding="gbk", errors="ignore", timeout=4).stdout
                cur = None
                for line in txt.splitlines():
                    m = re.search(r"IPv4[^:]*:\s*([0-9.]+)", line)
                    if m:
                        cur = m.group(1)
                        continue
                    m = re.search(r"(?:Subnet Mask|子网掩码)[^:]*:\s*([0-9.]+)", line)
                    if m and cur:
                        pairs.append((cur, m.group(1)))
                        cur = None
            else:
                txt = subprocess.run(["ip", "-o", "-4", "addr"], capture_output=True,
                                     text=True, timeout=4).stdout
                for line in txt.splitlines():
                    m = re.search(r"inet ([0-9.]+)/(\d+)", line)
                    if m:
                        prefix = int(m.group(2))
                        mask = _int_ip((0xFFFFFFFF << (32 - prefix)) if prefix else 0)
                        pairs.append((m.group(1), mask))
        except Exception:
            pass
    if not pairs:
        ip = local_lan_ip()
        if ip and ip != "127.0.0.1":
            pairs = [(ip, "255.255.255.0")]
    out = []
    for ip, mask in pairs:
        try:
            _ip_int(ip)
        except Exception:
            continue
        if ip.startswith(("127.", "0.", "169.254.")):
            continue
        if (ip, mask) not in out:
            out.append((ip, mask))
    _LAN_CACHE["t"] = time.time()
    _LAN_CACHE["v"] = list(out)
    return out


def broadcast_addresses():
    """本机所有网段的广播地址（含真实掩码、/24 与 /16 兜底）。"""
    addrs = {"255.255.255.255"}
    for ip, mask in lan_interfaces():
        try:
            addrs.add(_int_ip(_ip_int(ip) | (~_ip_int(mask) & 0xFFFFFFFF)))
        except Exception:
            pass
        base = ".".join(ip.split(".")[:3])
        addrs.add(base + ".255")
        two = ".".join(ip.split(".")[:2])
        addrs.add(two + ".255.255")
    return sorted(addrs)


def _url(url):
    return urllib.parse.quote(url, safe=":/?=&%#~")


# 访问本机/教室局域网时绝不能走系统代理，也不做代理自动探测
# （Windows 首次探测代理可能卡 2 秒以上，会让"自动找教师端"变慢甚至超时）
_OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))


def http_get(url, timeout=2.0):
    with _OPENER.open(_url(url), timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8"))


def http_post(url, payload, timeout=2.5, headers=None):
    data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    request_headers = {"Content-Type": "application/json; charset=utf-8"}
    request_headers.update(headers or {})
    req = urllib.request.Request(_url(url), data=data, headers=request_headers)
    with _OPENER.open(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8"))


class TeacherClient:
    """学生端：发现教师机、上报事件、离线排队。

    发现顺序：已保存地址 → UDP 广播 → 同网段 TCP 扫描。
    UDP 广播在部分路由器/防火墙下会失效，TCP 扫描作为兜底，
    只要两台电脑能互相 ping 通、教师端 8899 端口已监听，就一定能找到教师端。
    """

    def __init__(self):
        self.lock = threading.Lock()
        self.flush_lock = threading.Lock()
        self.addr = None
        self.last_error = ""
        self.submission_token = load_student_token()
        self._discovering = threading.Lock()
        if ADDR_FILE.exists():
            try:
                self.addr = ADDR_FILE.read_text(encoding="utf-8").strip() or None
            except Exception:
                pass

    def _save(self, addr):
        self.addr = addr
        self.last_error = ""
        try:
            ADDR_FILE.write_text(addr, encoding="utf-8")
        except Exception:
            pass

    def set_addr(self, text):
        """手动设置教师端地址（界面输入 192.168.1.80 或 192.168.1.80:8899 均可）。"""
        text = str(text or "").strip()
        if not text:
            return False, "请输入教师端 IP 地址。"
        if ":" not in text:
            text = f"{text}:{HTTP_PORT}"
        host, _, port = text.rpartition(":")
        if not host or not port.isdigit() or not (0 < int(port) < 65536):
            return False, "地址格式应为 IP:端口，例如 192.168.1.80:8899。"
        addr = f"{host}:{port}"
        if self.ping(addr, timeout=1.5):
            self._save(addr)
            return True, f"已连接教师端 {addr}，正在重传排队成绩。"
        # 允许先保存，教师端稍后启动时由后台线程继续重试
        try:
            ADDR_FILE.write_text(addr, encoding="utf-8")
        except Exception:
            pass
        self.addr = addr
        self.last_error = f"已保存 {addr}，但暂时连不上教师端，请确认大屏已启动。"
        return False, self.last_error

    def ping(self, addr, timeout=1.0):
        try:
            http_get(f"http://{addr}/api/ping", timeout=timeout)
            return True
        except Exception as exc:
            self.last_error = f"无法连接 {addr}：{exc}"
            return False

    def _lan_candidates(self):
        """TCP 扫描候选：本机 /24 优先，再覆盖左右相邻网段（教室常用 /22、/23）。"""
        ip = local_lan_ip()
        if not ip or ip == "127.0.0.1" or ip.count(".") != 3:
            return []
        o = [int(x) for x in ip.split(".")]
        thirds = [o[2]]
        for d in (1, -1):
            v = o[2] + d
            if 0 <= v <= 255:
                thirds.append(v)
        out = []
        for t in thirds:
            out.append(f"{o[0]}.{o[1]}.{t}.{o[3]}:{HTTP_PORT}")   # 先试本机序号（教师机常同号）
        for t in thirds:
            for h in range(1, 255):
                if t == o[2] and h == o[3]:
                    continue
                out.append(f"{o[0]}.{o[1]}.{t}.{h}:{HTTP_PORT}")
        return out

    def _broadcast(self, timeout=1.6):
        """UDP 广播发现：按真实子网掩码向所有网段的广播地址发询问。

        广播在部分无线/有线混合网络下会被丢弃，仅作为快速尝试，失败再用 TCP 扫描。
        """
        sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        sock.setsockopt(socket.SOL_SOCKET, socket.SO_BROADCAST, 1)
        sock.settimeout(0.25)
        targets = broadcast_addresses()
        found = None
        end = time.time() + timeout
        next_send = 0.0
        while time.time() < end:
            now = time.time()
            if now >= next_send:          # 反复发几次：首次广播可能被交换机/防火墙丢掉
                for target in targets:
                    try:
                        sock.sendto(MAGIC_ASK, (target, UDP_PORT))
                    except Exception:
                        pass
                next_send = now + 0.45
            try:
                data, peer = sock.recvfrom(1024)
            except socket.timeout:
                continue
            except Exception:
                break
            if data.startswith(MAGIC_ANS):
                candidate = data.decode("utf-8", "ignore").split(" ", 1)[-1].strip()
                if candidate and self.ping(candidate):
                    found = candidate
                    break
        sock.close()
        return found

    def _tcp_scan(self, timeout=0.25, workers=256, budget=9.0):
        """网段 TCP 扫描兜底：教师端只要监听 8899 就能被发现。

        budget 为整轮扫描的总时间上限（秒），超时就带着已找到的结果返回，
        避免学生在“正在找教师端”这里等太久。
        """
        candidates = self._lan_candidates()
        if not candidates:
            return None
        found = None
        deadline = time.time() + budget

        def probe(addr):
            try:
                http_get(f"http://{addr}/api/ping", timeout=timeout)
                return addr
            except Exception:
                return None

        pool = ThreadPoolExecutor(max_workers=workers)
        try:
            futures = [pool.submit(probe, a) for a in candidates]
            for fut in as_completed(futures):
                try:
                    r = fut.result()
                except Exception:
                    r = None
                if r:
                    found = r
                    break
                if time.time() > deadline:
                    break
        finally:
            try:
                pool.shutdown(wait=False, cancel_futures=True)
            except TypeError:      # Python < 3.9
                pool.shutdown(wait=False)
        return found

    def discover(self, timeout=1.6, scan=True):
        """自动找教师端：先 UDP 广播（快，通常 1 秒内），失败再扫网段（兜底）。"""
        if self.addr and self.ping(self.addr):
            return self.addr
        # 防止多个心跳/页面轮询同时触发整网段扫描
        if not self._discovering.acquire(blocking=False):
            return None
        try:
            found = self._broadcast(timeout)
            if not found and scan:
                found = self._tcp_scan()
            if found:
                self._save(found)
            else:
                self.last_error = "未发现教师端：请确认大屏已启动、两台电脑在同一网段，且防火墙放行 8899/8898 端口。"
            return found
        finally:
            self._discovering.release()

    def pending_count(self):
        try:
            if not PENDING_FILE.exists():
                return 0
            return len(json.loads(PENDING_FILE.read_text(encoding="utf-8")))
        except Exception:
            return 0

    def auto_discover_loop(self):
        """后台自动找教师端：学生什么都不用填，打开程序就会自己找到并连上。

        先试已保存的地址 → UDP 广播（按真实掩码发多个网段）→ 同网段/相邻网段 TCP 扫描。
        找到后缓存到 score_data/teacher_addr.txt，并把排队中的成绩补传。
        """
        time.sleep(1.0)
        attempts = 0
        while True:
            try:
                alive = bool(self.addr and self.ping(self.addr, timeout=0.8))
                if not alive:
                    # 前 3 次认真扫一遍；之后降低频率（扫描较费时），但只要没连上就继续试
                    scan = attempts < 3 or attempts % 4 == 0
                    found = self.discover(timeout=1.8, scan=scan)
                    if found:
                        try:
                            self.flush()
                        except Exception:
                            pass
                    attempts += 1
            except Exception:
                pass
            time.sleep(20 if self.addr else 8)

    def post_event(self, payload):
        if not self.submission_token:
            self.last_error = "缺少学生成绩上报口令，请将教师端提供的口令保存到 score_data/student_submission_token.txt。"
            self._queue(payload)
            return False
        addr = self.addr if self.addr and self.ping(self.addr) else self.discover()
        if not addr:
            self._queue(payload)
            return False
        try:
            http_post(f"http://{addr}/api/event", payload,
                      headers={"X-Student-Token": self.submission_token})
            self.flush()
            return True
        except Exception as exc:
            self.last_error = f"上报失败：{exc}"
            self._queue(payload)
            return False

    def _queue(self, payload):
        with self.lock:
            try:
                items = json.loads(PENDING_FILE.read_text(encoding="utf-8")) if PENDING_FILE.exists() else []
            except (OSError, UnicodeError, json.JSONDecodeError):
                logging.exception("无法读取离线上报队列；保留原文件并拒绝覆盖：%s", PENDING_FILE)
                self.last_error = "离线上报队列无法读取，未覆盖原文件。"
                return
            if not isinstance(items, list):
                logging.error("离线上报队列格式无效；保留原文件：%s", PENDING_FILE)
                self.last_error = "离线上报队列格式无效，未覆盖原文件。"
                return
            payload = dict(payload)
            payload.setdefault("queued_at", datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
            payload["_queue_id"] = secrets.token_hex(16)
            items.append(payload)
            items = items[-500:]
            try:
                _write_json_atomic(PENDING_FILE, items)
            except OSError:
                logging.exception("无法保存离线上报队列：%s", PENDING_FILE)
                self.last_error = "无法保存离线上报队列。"

    def flush(self):
        if not self.flush_lock.acquire(blocking=False):
            return
        try:
            self._flush_pending()
        finally:
            self.flush_lock.release()

    def _flush_pending(self):
        with self.lock:
            if not PENDING_FILE.exists():
                return
            try:
                items = json.loads(PENDING_FILE.read_text(encoding="utf-8"))
            except (OSError, UnicodeError, json.JSONDecodeError):
                logging.exception("无法读取离线上报队列：%s", PENDING_FILE)
                return
            if not isinstance(items, list):
                logging.error("离线上报队列格式无效：%s", PENDING_FILE)
                return
            changed = False
            for item in items:
                if not isinstance(item, dict):
                    logging.error("离线上报队列包含无效项目：%s", PENDING_FILE)
                    return
                if not item.get("_queue_id"):
                    item["_queue_id"] = secrets.token_hex(16)
                    changed = True
            if changed:
                _write_json_atomic(PENDING_FILE, items)
            batch = [dict(item) for item in items]
        if not batch:
            return
        if not self.submission_token:
            self.last_error = "缺少学生成绩上报口令，离线队列仍保留。"
            return
        addr = self.addr if self.addr and self.ping(self.addr) else self.discover()
        if not addr:
            return
        sent_ids = set()
        for item in batch:
            payload = {key: value for key, value in item.items() if key != "_queue_id"}
            try:
                http_post(f"http://{addr}/api/event", payload, timeout=2.0,
                          headers={"X-Student-Token": self.submission_token})
                sent_ids.add(item["_queue_id"])
            except Exception:
                continue
        with self.lock:
            try:
                current = json.loads(PENDING_FILE.read_text(encoding="utf-8")) if PENDING_FILE.exists() else []
            except (OSError, UnicodeError, json.JSONDecodeError):
                logging.exception("无法更新离线上报队列；已发送记录可能会在下次重传：%s", PENDING_FILE)
                return
            if not isinstance(current, list):
                logging.error("离线上报队列格式无效；保留原文件：%s", PENDING_FILE)
                return
            remaining = [item for item in current
                         if not isinstance(item, dict) or item.get("_queue_id") not in sent_ids]
            try:
                _write_json_atomic(PENDING_FILE, remaining)
            except OSError:
                logging.exception("无法更新离线上报队列；已发送记录可能会在下次重传：%s", PENDING_FILE)


# ---------------------------------------------------------------- 系统对话框
def _tk_dialog_root():
    """创建临时 tkinter 根窗口；缺少 tkinter 时返回 (None, None, None)。"""
    try:
        import tkinter
        from tkinter import filedialog
        root = tkinter.Tk()
        root.withdraw()
        if sys.platform == "win32":
            try:
                root.attributes("-topmost", True)
            except Exception:
                pass
        return tkinter, filedialog, root
    except Exception:
        return None, None, None


def choose_file_dialog(initial_dir, title="请选择要评分的文件", expected=None, preselect=True,
                       filetypes=None):
    """打开“选择文件”对话框，默认定位到 initial_dir。返回 (Path或None, 错误说明)。

    preselect=False 时不预填文件名，学生必须自己浏览并选中文件
    （工作目录里有多份作品时，预填名字容易让人误以为程序已选好文件）。
    filetypes 不为空时用它作为对话框的文件类型筛选（如 *.docx / *.pptx / *.*）。
    """
    _, filedialog, root = _tk_dialog_root()
    if root is None:
        return None, "当前 Python 没有 tkinter，无法弹出文件对话框。请把文档放到任务目录后再试。"
    try:
        if filetypes:
            types = list(filetypes)
        elif expected and str(expected).lower().endswith((".pptx", ".pptm")):
            types = [("演示文稿 PPTX", "*.pptx"), ("启用宏的演示文稿", "*.pptm"),
                     ("所有文件", "*.*")]
        else:
            types = [("WPS文字文档", "*.docx"), ("Word 97-2003 文档", "*.doc"),
                     ("WPS 文档", "*.wps"), ("所有文件", "*.*")]
        kwargs = {"title": title, "initialdir": str(initial_dir), "filetypes": types}
        if expected and preselect:
            kwargs["initialfile"] = str(expected)
        chosen = filedialog.askopenfilename(**kwargs)
        return (Path(chosen) if chosen else None), ""
    except Exception as exc:
        return None, f"打开文件选择对话框失败：{exc}"
    finally:
        try:
            root.destroy()
        except Exception:
            pass


def choose_directory_dialog(initial_dir=None, title="请选择代表班级的文件夹"):
    """打开“选择文件夹”对话框。返回 (Path或None, 错误说明)。"""
    _, filedialog, root = _tk_dialog_root()
    if root is None:
        return None, "NO_DIALOG：当前 Python 没有 tkinter，请在网页中选择班级文件夹。"
    try:
        kwargs = {"title": title}
        if initial_dir and Path(initial_dir).is_dir():
            kwargs["initialdir"] = str(initial_dir)
        chosen = filedialog.askdirectory(**kwargs)
        return (Path(chosen) if chosen else None), ""
    except Exception as exc:
        return None, f"打开文件夹选择对话框失败：{exc}"
    finally:
        try:
            root.destroy()
        except Exception:
            pass


# ---------------------------------------------------------------- 学生端应用
def _launch_detached(commands, target):
    """按优先级尝试外部打开程序（麒麟/UOS 等 Linux 桌面的命令不统一）。

    返回 (是否成功启动, 错误说明)。所有子进程的 stdout/stderr 都接到 DEVNULL，
    避免浏览器的 GPU/EGL 调试日志混进 Thonny 控制台。
    """
    errors = []
    for cmd in commands:
        if not cmd or not shutil.which(cmd[0]):
            continue
        try:
            subprocess.Popen(list(cmd) + [str(target)], stdin=subprocess.DEVNULL,
                             stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                             close_fds=True)
            return True, ""
        except Exception as exc:
            errors.append("%s: %s" % (cmd[0], exc))
    return False, "；".join(errors) if errors else "未找到 xdg-open / gio / wps 等可用打开程序"


def open_url_quiet(url):
    """打开浏览器页面，并把浏览器的调试日志与 Python 控制台隔离开。

    学生机多为国产系统 + 360 浏览器：浏览器会把 EGL / GPU / DRM / 扩展脚本等
    调试信息写到 stderr。若进程继承 Thonny 的控制台，这些日志就会混进评分
    程序的输出，看起来像程序报错，实际与评分逻辑无关。这里把浏览器进程的
    标准输入输出接到空设备，网页照常显示，控制台只保留本程序自己的提示。
    """
    try:
        if sys.platform == "win32":
            os.startfile(url)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", url], stdin=subprocess.DEVNULL,
                             stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                             close_fds=True)
        else:
            ok, _ = _launch_detached([["xdg-open"], ["gio", "open"], ["kde-open"]], url)
            if ok:
                return True
            # 麒麟/统信精简版可能没有 xdg-utils，最后交给 webbrowser 兜底
            try:
                webbrowser.open(url)
                return True
            except Exception:
                return False
        return True
    except Exception:
        try:
            webbrowser.open(url)
            return True
        except Exception:
            return False


def open_local_file(path):
    """打开文件；若已打开则把已有窗口置于最前。返回 (是否新建, 说明)"""
    path = Path(path)
    if not path.exists():
        return False, f"找不到文件：{path.name}。请把文件放在任务目录中，并保持按钮上显示的文件名。"
    try:
        if sys.platform == "win32":
            import ctypes
            from ctypes import wintypes
            user32 = ctypes.windll.user32
            found = []

            def cb(hwnd, _):
                buf = ctypes.create_unicode_buffer(512)
                user32.GetWindowTextW(hwnd, buf, 512)
                if path.name.lower() in buf.value.lower():
                    found.append(hwnd)
                return True

            WNDENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
            user32.EnumWindows(WNDENUMPROC(cb), 0)
            if found:
                for h in found:
                    user32.ShowWindow(h, 9)
                    user32.SetForegroundWindow(h)
                return False, f"已把已打开的 {path.name} 切换到最前。"
            os.startfile(str(path))
            return True, f"已打开 {path.name}。"
        if sys.platform == "darwin":
            ok, err = _launch_detached([["open"]], path)
        else:
            # 银河麒麟 V10 / 统信 UOS 等 Linux 桌面：优先 xdg-open，其次 gio/kde-open；
            # 精简系统没装 xdg-utils 时，文档可直接交给 wps 命令打开。
            cmds = [["xdg-open"], ["gio", "open"], ["kde-open"]]
            if path.suffix.lower() in (".doc", ".docx", ".wps", ".wpt"):
                cmds.append(["wps"])
            # 有 wmctrl 时，先把已打开的同一文件窗口切到最前（等价 Windows 分支）
            if shutil.which("wmctrl"):
                try:
                    listed = subprocess.run(["wmctrl", "-l"], stdout=subprocess.PIPE,
                                            stderr=subprocess.DEVNULL).stdout.decode("utf-8", "ignore")
                    if path.name.lower() in listed.lower():
                        subprocess.Popen(["wmctrl", "-a", path.name], stdin=subprocess.DEVNULL,
                                         stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                                         close_fds=True)
                        return False, f"已把已打开的 {path.name} 切换到最前。"
                except Exception:
                    pass
            ok, err = _launch_detached(cmds, path)
        if not ok:
            return False, ("打开失败：%s。可在文件管理器中手动打开，"
                           "或安装 xdg-utils / libglib2.0-bin。" % err)
        return True, f"已打开 {path.name}。"
    except Exception as exc:
        return False, f"打开失败：{exc}"


def _path_within(path, root):
    """判断 path 是否位于 root 内：在则返回相对路径，否则返回 None。

    Windows 通过 normcase 忽略盘符/目录大小写；Linux（银河麒麟/统信 UOS）保持
    大小写敏感，并正确处理 "/" 根目录与符号链接别名。
    """
    try:
        p, r = Path(path).resolve(), Path(root).resolve()
    except Exception:
        p, r = Path(path).absolute(), Path(root).absolute()
    np, nr = os.path.normcase(str(p)), os.path.normcase(str(r))
    if np == nr:
        return Path()
    if np.startswith(nr.rstrip(os.sep) + os.sep):
        return Path(str(p)[len(str(r)):].lstrip("\\/"))
    return None


class StudentApp:
    def __init__(self, task):
        self.task = task
        self.name = task["name"]
        self.doc_file = task["doc_file"]
        self.checks = task["checks"]
        # 任务配置里原有的 aux 仅作为“显示名称”参考；实际列表以实时扫描任务目录为准
        self._aux_config = task.get("aux", [])
        self.results = {}
        # 交互式单选题（如 6.1 任务）进度，按“序号|姓名”持久化，刷新页面不丢失
        self.quiz_cfg = self.task.get("quiz") or []
        self.quiz_state = {}
        self._load_quiz_state()
        # 默认文件名找不到时，可由学生在对话框中选择实际作答文件
        self.selected_doc = None
        # 手动选择模式（任务配置 manual_pick=True）：点“打开作答文档”一律由学生
        # 自己在工作目录里选文件，程序不再自动挑选、也不再自动另存/新建文件。
        self.manual_pick = bool(task.get("manual_pick"))
        # 自动识别/切换评分文件后的提示，随状态返回给界面
        self._file_notice = ""
        # 每次启动都要求重新输入序号和姓名，避免沿用上一位学生的身份
        self.identity = {"sid": "", "name": ""}
        self.started = time.time()
        self.client = TeacherClient()
        self.opened = set()
        self.last_login = 0
        threading.Thread(target=self._heartbeat_loop, daemon=True).start()
        threading.Thread(target=self._flush_loop, daemon=True).start()
        threading.Thread(target=self.client.auto_discover_loop, daemon=True).start()

    # ------------------------------------------------------------ 交互单选题
    def _quiz_file(self):
        return ROOT / "score_data" / "quiz_state.json"

    def _quiz_key(self):
        return "%s|%s" % (str(self.identity.get("sid", "")).strip(),
                          str(self.identity.get("name", "")).strip())

    def _load_quiz_state(self):
        if not self.quiz_cfg:
            return
        try:
            data = json.loads(self._quiz_file().read_text(encoding="utf-8"))
            if isinstance(data, dict):
                self.quiz_state = data
        except Exception:
            self.quiz_state = {}

    def _save_quiz_state(self):
        if not self.quiz_cfg:
            return
        try:
            p = self._quiz_file()
            p.parent.mkdir(parents=True, exist_ok=True)
            p.write_text(json.dumps(self.quiz_state, ensure_ascii=False, indent=2),
                         encoding="utf-8")
        except Exception:
            pass

    def quiz_result(self):
        """按已答对的交互题生成 c5 评分结果。"""
        if not self.quiz_cfg:
            return mk_result(0, [(True, "无交互题")])
        rec = self.quiz_state.get(self._quiz_key(), {})
        answers = rec.get("answers", {}) or {}
        tests = []
        for i, q in enumerate(self.quiz_cfg):
            got = str(answers.get(str(i), "")).strip().upper()
            want = str(q.get("answer", "")).strip().upper()
            tests.append((got == want, f"第{i + 1}题未答对" if got != want else f"第{i + 1}题正确",
                          float(q.get("score", 2))))
        max_score = sum(float(q.get("score", 2)) for q in self.quiz_cfg)
        return mk_result(max_score, tests,
                         advice="交互单选题：点击左侧“进入单选题”，随机作答；答错可重试，答对即得分。")

    def quiz_public(self):
        """返回给浏览器的题目（不含答案）与当前作答进度。"""
        if not self.quiz_cfg:
            return {"error": "当前任务没有交互式单选题。"}
        rec = self.quiz_state.get(self._quiz_key(), {})
        answers = rec.get("answers", {}) or {}
        questions = [{"index": i, "question": q.get("q", ""),
                      "options": q.get("options", []),
                      # 仅对已答对的题目回传答案，用于在界面上标出正确选项
                      "answer": q.get("answer", "") if str(i) in answers else None}
                     for i, q in enumerate(self.quiz_cfg)]
        return {"questions": questions,
                "correct": sorted(int(k) for k in answers.keys()),
                "attempts": rec.get("attempts", {}) or {}}

    def answer_quiz(self, index, choice):
        """提交一道交互题；答错允许重试，答对记录并上报累计分。"""
        if not self.quiz_cfg:
            return {"error": "当前任务没有交互式单选题。"}
        if not self.valid_identity():
            return {"error": "请先在右上角填写学生序号和姓名，否则不给予评分。"}
        try:
            i = int(index)
        except Exception:
            return {"error": "题号无效。"}
        if i < 0 or i >= len(self.quiz_cfg):
            return {"error": "题号超出范围。"}
        q = self.quiz_cfg[i]
        choice = str(choice or "").strip().upper()
        correct = choice == str(q.get("answer", "")).strip().upper()
        key = self._quiz_key()
        rec = self.quiz_state.setdefault(key, {"answers": {}, "attempts": {}})
        if correct:
            rec.setdefault("answers", {})[str(i)] = choice
        else:
            att = rec.setdefault("attempts", {})
            att[str(i)] = int(att.get(str(i), 0)) + 1
        self._save_quiz_state()
        qkey = self.task.get("quiz_check_key", "c5")
        result = self.quiz_result()
        if any(c["key"] == qkey for c in self.checks):
            self.results[qkey] = result
        total = round(sum(r["score"] for r in self.results.values()), 1)
        submitted = self._event(
            "score", item=f"交互单选题 第{i + 1}题 " + ("正确" if correct else "错误"),
            score=total, total=self.state()["full"], passed=correct,
            item_passed=correct, item_title="交互单选题", item_score=result["score"],
            item_max=result["max"], graded_count=len(self.results),
            checks_total=len(self.checks), source="学生端交互题")
        st = self.state()
        st.update({"quiz_correct": correct, "quiz_index": i, "submitted": submitted})
        return st

    def _flush_loop(self):
        """教师端稍后启动时，自动重传之前排队失败的成绩。"""
        while True:
            time.sleep(8)
            try:
                if self.client.pending_count():
                    self.client.flush()
            except Exception:
                pass

    @property
    def doc_path(self):
        if self.selected_doc:
            p = Path(self.selected_doc)
            return p if p.is_absolute() else self.task["dir"] / p
        return self.task["dir"] / self.doc_file

    # --------------------------------------------------- 学生文件位置（不限定）
    def _last_dir_file(self):
        return Path(DATA_DIR) / "student_last_dir.txt"

    def remember_dir(self, path):
        """记住学生这次选文件所在的目录，下次“打开作答文档”就默认打开这里。"""
        try:
            d = Path(path)
            d = d if d.is_dir() else d.parent
            if d.is_dir():
                self._last_dir_file().write_text(str(d), encoding="utf-8")
        except Exception:
            pass

    def dialog_dir(self):
        """文件对话框的默认目录：上一次打开的位置；没有就回到评分工作目录。"""
        task_dir = Path(self.task["dir"])
        try:
            saved = self._last_dir_file().read_text(encoding="utf-8").strip()
            if saved and Path(saved).is_dir():
                return Path(saved)
        except Exception:
            pass
        return task_dir

    # 辅助资料统一放在任务目录下的这个子文件夹里；界面只显示这里的文件
    AUX_DIRNAME = "辅助资料"

    @property
    def aux(self):
        """只列出任务目录下“辅助资料”文件夹里的文件。

        规则说明（老师的要求）：学生界面左下角“辅助资料”块只对应
        “<任务目录>\\辅助资料”这一个文件夹，任务说明、得分说明等文件都放在里面；
        任务目录其它位置的文件（素材、程序、参考答案等）一律不在界面上显示，
        避免学生分不清该拿哪一份。

        文件路径以“相对任务目录”的形式返回（如 辅助资料/任务说明.docx），
        这样打开文件时仍按任务目录解析，同时能显示在哪个子文件夹里。
        """
        task_dir = Path(self.task["dir"])
        aux_dir = task_dir / self.AUX_DIRNAME
        labels = {Path(str(a.get("file", ""))).name: str(a.get("label") or a.get("file", ""))
                  for a in self._aux_config if isinstance(a, dict)}
        exclude = {self.doc_file, self.doc_path.name}
        items = []
        if not aux_dir.is_dir():
            return items
        try:
            files = sorted((p for p in aux_dir.rglob("*") if p.is_file()),
                           key=lambda p: str(p.relative_to(aux_dir)).lower())
        except Exception:
            files = []
        for entry in files:
            try:
                rel = entry.relative_to(task_dir).as_posix()
                inner = entry.relative_to(aux_dir).as_posix()
            except Exception:
                continue
            name = entry.name
            if (name in exclude or name.startswith("~$") or name.startswith(".")):
                continue
            if name.lower().endswith((".py", ".pyc", ".pyo")):
                continue
            if any(part.startswith((".", "_", "__")) for part in Path(inner).parts):
                continue
            # 同一文件夹里直接显示文件名；有子文件夹时用“子文件夹/文件名”区分
            label = labels.get(name) or inner
            items.append({"file": rel, "label": label})
        return items

    def set_doc(self, path):
        """把学生选择的文件设为本次评分对象。

        文件放在哪里都可以评（桌面、U 盘、下载、任务目录里都行）：
        学生习惯把作品存在桌面，程序不去移动/复制他的文件，
        只记录这次评分对象的完整路径，避免“以为评的是桌面那份”的歧义。
        任务目录内的文件仍按相对路径记录，便于显示。
        """
        path = Path(os.path.expanduser(str(path)))
        task_dir = Path(self.task["dir"])
        try:
            rp = path.resolve()
        except Exception:
            rp = path.absolute()
        if not rp.is_file():
            return False, f"所选文件不存在：{rp}"
        rel = _path_within(rp, task_dir)
        self.selected_doc = rel.as_posix() if rel is not None else str(rp)
        self.results = {}
        self._file_notice = ""
        self.remember_dir(rp)
        where = "评分工作目录" if rel is not None else "评分工作目录之外的文件夹"
        return True, (f"已选择《{rp.name}》作为评分文件（{where}，不会被移动或复制），"
                      f"之前的批改结果已清空。\n完整路径：{rp}")

    def candidate_docs(self):
        """任务目录内可能是学生作答的文件（默认 DOCX，可用 answer_ext 扩展）。

        任务自带的资料（参考答案、要求说明、素材、半成品等）永远不是学生作答文件，
        必须排除：否则“自动锁定作答文件”会把要求说明.docx 当成学生作品去评分。
        """
        skip = ("参考答案", "答案", "样稿", "样张", "参考", "参考标准",
                "要求及分值", "要求", "说明", "素材", "评分程序", "半成品")
        dir_skip = ("参考答案", "素材", "半成品", "临时用文件")
        exts = self.task.get("answer_ext") or [".docx"]
        if isinstance(exts, str):
            exts = [exts]
        exts = tuple(e.lower() if str(e).startswith(".") else "." + str(e).lower() for e in exts)
        out = []
        try:
            for p in Path(self.task["dir"]).rglob("*"):
                # Linux 文件系统大小写敏感，不能只靠 glob("*.docx")
                if p.suffix.lower() not in exts or not p.is_file():
                    continue
                if p.name.startswith("~$") or any(w in p.stem for w in skip):
                    continue
                try:
                    parent_parts = p.relative_to(Path(self.task["dir"])).parts[:-1]
                except Exception:
                    parent_parts = ()
                if any(w in part for part in parent_parts for w in dir_skip):
                    continue
                # “_工具/_tmp”这类下划线开头的目录是程序自用/测试用的，永远不是学生作品
                if any(part.startswith(("_", ".")) for part in parent_parts):
                    continue
                out.append(p)
        except Exception:
            pass
        return out

    def auto_pick_doc(self):
        """评分/打开前的自愈：默认文件消失时自动锁定真正要评分的文件。

        典型场景：学生用 WPS“另存为”改了文件名、旧文件被删除，或从辅助资料
        里打开了另一个 DOCX。此时若仍按默认文件名评分就会误报“找不到文件”。

        手动选择模式（manual_pick）下不做任何自动切换：目录里有多个作品时，
        自动挑一个可能挑错，必须由学生自己点“打开作答文档”选文件。
        """
        if getattr(self, "manual_pick", False):
            return False, ""
        if self.selected_doc:
            # 学生已经手动选定过文件，就尊重这次选择（老师也可能故意评参考答案），
            # 不再自作聪明切换到目录里的其它文件。
            return False, ""
        cands = self.candidate_docs()
        if self.doc_path.exists():
            # 默认文件若是“参考标准/参考答案”，不应一直拿它当学生作答文件；
            # 只要目录里有其他候选，就按序号姓名自动切换过去。
            if "参考" not in self.doc_path.name:
                return False, ""
            cands = [p for p in cands if p.resolve() != self.doc_path.resolve()]
            if not cands:
                return False, ""
        if not cands:
            return False, ""
        sid = str(self.identity.get("sid") or "").strip()
        name = str(self.identity.get("name") or "").strip()

        def rank(p):
            stem = p.stem
            hit = 0
            if sid:
                hit += 10 * (stem.startswith(sid) or stem.startswith(sid.zfill(2)))
            if name and name in stem:
                hit += 10
            try:
                mtime = p.stat().st_mtime
            except Exception:
                mtime = 0
            return hit, mtime

        best = max(cands, key=rank)
        ok, msg = self.set_doc(best)
        if not ok:
            return False, ""
        self._file_notice = ("原评分文件“%s”已不在任务目录，已自动改用《%s》作为评分对象；"
                             "如不是你的文件，请点击“打开……文件”重新选择。"
                             % (self.doc_file, best.name))
        return True, self._file_notice

    def need_pick(self):
        """手动选择模式下是否还缺“选择作答文件”这一步。

        已选过文件，或默认文件名（如 01张三（湿地候鸟）.pptx）就在工作目录里，
        都算就绪；否则要求学生先点“打开作答文档”自己选，避免评错别人的文件。
        """
        if not getattr(self, "manual_pick", False):
            return False
        if self.selected_doc:
            return False
        return not (Path(self.task["dir"]) / self.doc_file).exists()

    PICK_HINT = ("请先点击“打开作答文档”按钮，选中你要评分的文件；"
                 "文件放在桌面、U 盘或任意文件夹都可以，程序不会复制或移动它。")

    def ctx(self):
        self.auto_pick_doc()
        return Ctx(self.doc_path, self.task["dir"], self.doc_path.name)

    def state(self):
        total = sum(r["score"] for r in self.results.values()) if self.results else 0
        return {
            "task": self.name, "doc_file": self.doc_path.name,
            # 完整路径：界面要明确显示“现在批改的是哪个文件”，避免评错对象
            "doc_full": str(self.doc_path),
            "default_doc": self.doc_file, "doc_exists": self.doc_path.exists(),
            "identity": self.identity,
            "checks": [{"key": c["key"], "title": c["title"], "max": c["max"],
                        "req": c.get("req", []), "images": c.get("images", [])}
                       for c in self.checks],
            "results": self.results, "total": round(total, 1),
            "full": sum(c["max"] for c in self.checks),
            "teacher": self.client.addr or "未发现教师端",
            "aux": self.aux,
            "quiz": bool(self.quiz_cfg),
            "file_notice": self._file_notice,
        }

    def set_identity(self, sid, name):
        self.identity = {"sid": str(sid).strip(), "name": str(name).strip()}
        if self.identity["sid"] and self.identity["name"]:
            self._event("login")
        return self.state()

    def valid_identity(self):
        return bool(self.identity.get("sid") and self.identity.get("name"))

    def _event(self, etype, **extra):
        # 上报的任务名用“任务目录名”：教师端下拉框列的就是目录名，
        # 用评分程序里写的显示名上报，一旦目录改了名就对不上，成绩会丢。
        payload = {"type": etype, "task": Path(self.task["dir"]).name,
                   "sid": self.identity.get("sid", ""), "name": self.identity.get("name", ""),
                   "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                   "elapsed": int(time.time() - self.started)}
        payload.update(extra)
        if not payload["sid"] or not payload["name"]:
            return False
        return self.client.post_event(payload)

    def _heartbeat_loop(self):
        while True:
            time.sleep(25)
            if self.valid_identity():
                self._event("heartbeat")

    def grade_one(self, key):
        if not self.valid_identity():
            return {"error": "请先在右上角填写学生序号和姓名，再开始批改。"}
        if self.need_pick():
            return {"error": self.PICK_HINT}
        ctx = self.ctx()
        check = next((c for c in self.checks if c["key"] == key), None)
        if check is None:
            return {"error": "未知批题目"}
        qkey = self.task.get("quiz_check_key", "c5")
        if self.quiz_cfg and key == qkey:
            r = self.quiz_result()
        else:
            r = ctx.missing_result(check["max"], check["title"]) if ctx.error else \
                safe_check(check["func"], ctx, check["max"], check["title"])
        self.results[key] = r
        total = round(sum(x["score"] for x in self.results.values()), 1)
        # 每次单项批改都立即上报累计总分，教师大屏“任务得分”随每一次评分刷新
        submitted = self._event("score",
                                item=f"{check['title']} {r['score']}/{r['max']}",
                                score=total, total=self.state()["full"],
                                passed=r["ok"], item_passed=r["ok"],
                                item_title=check["title"], item_score=r["score"],
                                item_max=r["max"],
                                graded_count=len(self.results), checks_total=len(self.checks),
                                source="学生端单项")
        st = self.state()
        st["submitted"] = submitted
        st["just_graded"] = key
        return st

    def grade_all(self):
        if not self.valid_identity():
            return {"error": "请先在右上角填写学生序号和姓名，再开始批改。"}
        if self.need_pick():
            return {"error": self.PICK_HINT}
        ctx = self.ctx()
        for c in self.checks:
            self.results[c["key"]] = (ctx.missing_result(c["max"], c["title"]) if ctx.error
                                      else safe_check(c["func"], ctx, c["max"], c["title"]))
        # 交互单选题以学生在答题区实际答对的题目为准，不用文件批改结果覆盖
        if self.quiz_cfg:
            qkey = self.task.get("quiz_check_key", "c5")
            if any(c["key"] == qkey for c in self.checks):
                self.results[qkey] = self.quiz_result()
        total = round(sum(x["score"] for x in self.results.values()), 1)
        submitted = self._event("score", item="一键批改全部", score=total,
                                total=self.state()["full"], passed=total >= 99.95,
                                graded_count=len(self.results), checks_total=len(self.checks),
                                source="学生端一键")
        st = self.state()
        st["submitted"] = submitted
        st["just_graded"] = "all"
        return st


class StudentHandler(BaseHTTPRequestHandler):
    app: StudentApp = None

    def log_message(self, fmt, *args):
        pass

    def _send(self, obj, ctype="application/json; charset=utf-8", status=200):
        data = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(data)

    def _body(self):
        return read_json_request(self)

    def do_GET(self):
        path = urllib.parse.urlparse(self.path).path
        if path == "/api/state":
            return self._send(self.app.state())
        if path == "/api/teacher":
            # 不阻塞页面：先回当前地址，没找到就在后台慢慢找
            addr = self.app.client.addr
            if not (addr and self.app.client.ping(addr, timeout=0.6)):
                threading.Thread(target=self.app.client.discover, kwargs={"timeout": 1.6},
                                 daemon=True).start()
            return self._send({"addr": self.app.client.addr, "error": self.app.client.last_error})
        if path == "/api/network":
            return self._send({"local_ip": local_lan_ip(), "addr": self.app.client.addr,
                               "pending": self.app.client.pending_count(),
                               "error": self.app.client.last_error})
        if path == "/api/quiz/state":
            return self._send(self.app.quiz_public())
        if path == "/api/asset":
            # 学生界面里要“看图”的资料（如数学公式截图）。只允许读任务目录内的文件，
            # 路径以相对任务目录的形式传入，例如 公式图片/公式1-求根公式.png
            qs = urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query)
            rel = str((qs.get("f") or [""])[0]).replace("\\", "/").strip()
            task_dir = Path(self.app.task["dir"]).resolve()
            target = (task_dir / rel).resolve()
            if not rel or _path_within(target, task_dir) is None or not target.is_file():
                return self._send({"error": "not found"})
            ctype = {".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg",
                     ".gif": "image/gif", ".bmp": "image/bmp",
                     ".webp": "image/webp"}.get(target.suffix.lower())
            if not ctype:
                return self._send({"error": "not an image"})
            try:
                return self._send_bytes(target.read_bytes(), ctype)
            except Exception:
                return self._send({"error": "not found"})
        if path in ("/", "/index.html"):
            html = web_text("学生端.html")
            html = html.replace("__TASK_TITLE__", self.app.name + "评分")
            html = html.replace("__TASK_JSON__", json.dumps(self.app.state(), ensure_ascii=False))
            return self._send_bytes(html.encode("utf-8"), "text/html; charset=utf-8")
        self._send({"error": "not found"})

    def _send_bytes(self, data, ctype="application/json; charset=utf-8"):
        self.send_response(200)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(data)

    def do_POST(self):
        path = urllib.parse.urlparse(self.path).path
        body = self._body()
        if body is None:
            return
        if path == "/api/discover":
            # 学生端页面点“自动查找” / 打开页面时调用：先快速广播找一圈，找不到再后台扫网段
            addr = self.app.client.addr
            if not (addr and self.app.client.ping(addr, timeout=0.8)):
                addr = self.app.client.discover(timeout=1.6, scan=False)
                if not addr:
                    threading.Thread(target=self.app.client.discover, kwargs={"timeout": 1.6},
                                     daemon=True).start()
            return self._send({"addr": addr or self.app.client.addr,
                               "error": self.app.client.last_error})
        if path == "/api/teacher/set":
            ok, msg = self.app.client.set_addr(str(body.get("addr", "")))
            return self._send({"ok": ok, "message": msg, "addr": self.app.client.addr,
                               "network": {"local_ip": local_lan_ip(),
                                           "pending": self.app.client.pending_count(),
                                           "error": self.app.client.last_error}})
        if path == "/api/identity":
            return self._send(self.app.set_identity(body.get("sid", ""), body.get("name", "")))
        if path == "/api/grade":
            # 先同步身份，避免“输入姓名后立即点批改”时身份上报与评分上报竞态
            sid = str(body.get("sid", "")).strip()
            name = str(body.get("name", "")).strip()
            if sid and name:
                self.app.set_identity(sid, name)
            key = body.get("key")
            return self._send(self.app.grade_all() if key in (None, "", "all") else self.app.grade_one(key))
        if path == "/api/quiz/answer":
            sid = str(body.get("sid", "")).strip()
            name = str(body.get("name", "")).strip()
            if sid and name:
                self.app.set_identity(sid, name)
            return self._send(self.app.answer_quiz(body.get("index"), body.get("choice")))
        if path == "/api/pick":
            # “打开作答文档...”按钮：永远弹出文件对话框，由学生自己选文件，
            # 不再自动打开任务目录里的某个固定文件（如“要求及分值说明.docx”）。
            sid = str(body.get("sid", "")).strip()
            name = str(body.get("name", "")).strip()
            if sid and name:
                self.app.set_identity(sid, name)
            picked, err = choose_file_dialog(
                self.app.dialog_dir(),
                title="请选择你的作答文件（另存的“序号姓名（数学试卷）.docx”）",
                expected=None, preselect=False,
                filetypes=[("Word 文档 (*.docx)", "*.docx"),
                           ("演示文稿 (*.pptx)", "*.pptx"),
                           ("所有文件 (*.*)", "*.*")])
            if err:
                return self._send({"ok": False, "message": err, "state": self.app.state()})
            if picked is None:
                return self._send({"ok": False, "message": "已取消选择，评分文件未更改。",
                                   "state": self.app.state()})
            ok, msg = self.app.set_doc(picked)
            if not ok:
                return self._send({"ok": False, "message": msg, "state": self.app.state()})
            _new, open_msg = open_local_file(picked)
            extra = "" if picked.suffix.lower() in (".docx", ".doc") else \
                "\n注意：该文件不是 .docx，本任务只能批改 DOCX 文档，评分可能无法进行。"
            return self._send({"ok": True,
                               "message": msg + "\n（批改结果已清空，序号与姓名保留）" +
                                          open_msg + extra,
                               "state": self.app.state()})
        if path == "/api/open":
            # 打开/指定文件时顺带同步序号姓名，返回的状态就不会把输入框清空
            sid = str(body.get("sid", "")).strip()
            name = str(body.get("name", "")).strip()
            if sid and name:
                self.app.set_identity(sid, name)
            fn = str(body.get("file", "")).strip() or self.app.doc_path.name
            is_doc = fn == self.app.doc_path.name or body.get("choose") is True
            if is_doc and getattr(self.app, "manual_pick", False):
                # 手动选择模式：一律由学生在工作目录里自己选，不自动挑选、不自动新建。
                # 目的是支持同一目录里有多份作品（多班/多份试做）时由学生指明评哪一份。
                task_dir = Path(self.app.task["dir"])
                answer_ext = self.app.task.get("answer_ext") or [".pptx"]
                if isinstance(answer_ext, str):
                    answer_ext = [answer_ext]
                answer_ext = tuple(e if str(e).startswith(".") else "." + str(e)
                                   for e in answer_ext)
                picked, err = choose_file_dialog(
                    self.app.dialog_dir(),
                    title="请选择你要评分的文件（文件放在哪里都可以）",
                    expected=None, preselect=False)
                if err:
                    return self._send({"ok": False, "message": err, "state": self.app.state()})
                if picked is None:
                    return self._send({"ok": False, "message": "已取消选择，评分文件未更改。",
                                       "state": self.app.state()})
                if picked.suffix.lower() not in answer_ext:
                    return self._send({"ok": False,
                                       "message": f"《{picked.name}》不是本任务要求的格式"
                                                  f"（{'/'.join(answer_ext)}），无法评分。",
                                       "state": self.app.state()})
                ok, msg = self.app.set_doc(picked)
                if not ok:
                    return self._send({"ok": False, "message": msg, "state": self.app.state()})
                _new, open_msg = open_local_file(picked)
                return self._send({"ok": True,
                                   "message": (msg + "\n（批改结果已清空，序号与姓名保留）" + open_msg),
                                   "state": self.app.state()})
            aux_files = {a["file"] for a in self.app.aux}
            if fn not in aux_files and not is_doc:
                return self._send({"ok": False, "message": "不允许打开该文件。"})
            target = self.app.doc_path if is_doc else self.app.task["dir"] / fn
            messages = []
            if is_doc and body.get("choose") is not False:
                # 先尝试自动识别实际作答文件；识别不到再弹对话框
                changed, notice = self.app.auto_pick_doc()
                if changed:
                    messages.append(notice)
                    target = self.app.doc_path
                    fn = target.name
            if is_doc and not target.exists() and self.app.doc_path.exists():
                # 页面状态可能是旧的（例如刷新前选过文件）：直接回到当前评分对象，
                # 不再弹“找不到文件”对话框，也不改变已选文件。
                messages.append("已改用当前评分文件《%s》。" % self.app.doc_path.name)
                target = self.app.doc_path
            if not target.exists() and is_doc and body.get("choose") is not False:
                messages.append(f"当前目录中没有{fn}，请手动选择你要评分的文件")
                picked, err = choose_file_dialog(
                    self.app.dialog_dir(),
                    title=f"当前目录中没有{fn}，请选择要评分的文件（放在哪里都可以）",
                    expected=None)
                if err:
                    return self._send({"ok": False, "message": err, "state": self.app.state()})
                if picked is None:
                    return self._send({"ok": False, "message": "已取消选择，评分文件未更改。",
                                       "state": self.app.state()})
                ok, msg = self.app.set_doc(picked)
                if not ok:
                    return self._send({"ok": False, "message": msg, "state": self.app.state()})
                messages.append(msg)
                target = picked
            # 关键修复：从“辅助资料”里打开 DOCX 时也要把它设为评分对象。
            # 过去只 open_local_file() 不 set_doc()，学生误以为已在评分程序中打开，
            # 批改时却仍按默认文件名找文件，于是报“找不到文件”。
            answer_ext = self.app.task.get("answer_ext") or [".docx"]
            if isinstance(answer_ext, str):
                answer_ext = [answer_ext]
            answer_ext = tuple(e if str(e).startswith(".") else "." + str(e)
                               for e in answer_ext)
            if (not is_doc and target.exists() and fn.lower().endswith(answer_ext)
                    and not fn.startswith(self.app.AUX_DIRNAME + "/")
                    and target.resolve() != self.app.doc_path.resolve()):
                ok, msg = self.app.set_doc(target)
                if ok:
                    messages.append("已将《%s》设为本次评分文件。" % target.name)
            new, msg = open_local_file(target)
            messages.append(msg)
            if new:
                self.app.opened.add(target.name)
            return self._send({"ok": True, "message": "；".join(messages),
                               "state": self.app.state()})
        if path == "/api/flush":
            self.app.client.flush()
            return self._send({"ok": True, "addr": self.app.client.addr})
        self._send({"error": "not found"})


def find_reference(task, reference_name):
    """定位参考答案文件。

    老师习惯把各任务参考答案集中放在教师端的“各个任务参考答案”目录里
    （学生端目录里不再放答案，避免误发给学生），所以不能只认任务目录下的固定路径：
    依次找 任务目录/参考名、任务目录/文件名、任务目录/参考答案|参考标准|样稿/文件名，
    再找 兄弟目录（含教师端）下的“各个任务参考答案”“参考答案”目录，
    文件名对不上时按与任务名的相似度挑最接近的“……（参考答案）……”文件。
    """
    base = Path(str(reference_name)).name
    task_dir = Path(task["dir"])
    name = str(task.get("name") or task_dir.name)

    direct = [task_dir / str(reference_name), task_dir / base]
    for sub in ("参考答案", "参考标准", "样稿", "样张"):
        direct.append(task_dir / sub / base)
    for p in direct:
        if p.is_file():
            return p

    pools = []
    # 老师可能把答案直接放在任务目录根下（如“湿地候鸟家园（上机任务）12.21--PPT模拟（参考答案）.pptx”）
    try:
        pools.extend([f for f in task_dir.iterdir()
                      if f.is_file() and "参考" in f.stem])
    except OSError:
        pass
    ref_dir_names = ("各个任务参考答案", "参考答案", "参考标准")
    for root in (task_dir, task_dir.parent):
        try:
            subdirs = [d for d in root.iterdir() if d.is_dir()]
        except OSError:
            continue
        for d in subdirs:
            targets = []
            if d.name in ref_dir_names:
                targets.append(d)
            else:
                # 教师端把答案集中放在“各个任务参考答案”里，多下一层就能找到
                try:
                    targets.extend([c for c in d.iterdir()
                                    if c.is_dir() and c.name in ref_dir_names])
                except OSError:
                    pass
            for t in targets:
                try:
                    pools.extend([f for f in t.iterdir() if f.is_file()])
                except OSError:
                    pass

    def bigrams(s):
        return {s[i:i + 2] for i in range(len(s) - 1)} if len(s) > 1 else {s}

    target = bigrams(name)
    best, best_score = None, 0.0
    for f in pools:
        if f.name.startswith(("~$", ".")):
            continue
        stem = f.stem
        score = len(target & bigrams(stem)) / (len(target) or 1)
        if "参考" in stem:
            score += 0.5
        if f.suffix.lower() == Path(base).suffix.lower():
            score += 0.2
        if score > best_score:
            best, best_score = f, score
    return best if best is not None else direct[0]


def selftest(task, reference_name):
    """用参考答案自检各评分项，打印得分明细。用法：python 任务评分程序.py --selftest"""
    ref = find_reference(task, reference_name)
    print("=" * 70)
    print(f"自检：{task['name']}")
    print(f"参考答案：{ref}")
    ctx = Ctx(ref, task["dir"], task["doc_file"])
    total = 0
    skip = set(task.get("selftest_skip", []))
    counted = 0
    for c in task["checks"]:
        if c["key"] in skip:
            print(f"- {c['title']:<24} 自检跳过（需实际作答/交互数据）")
            continue
        r = ctx.missing_result(c["max"], c["title"]) if ctx.error else \
            safe_check(c["func"], ctx, c["max"], c["title"])
        total += r["score"]
        counted += c["max"]
        flag = "√" if r["ok"] else "×"
        print(f"{flag} {c['title']:<24} {r['score']:>5}/{c['max']:<3}  {r['feedback'][:110]}")
    print(f"总分：{round(total,1)} / {counted}（已跳过 {len(skip)} 项）")
    print("=" * 70)
    return total


def bind_handler(cls, **attrs):
    """socketserver 会以 (request, client_address, server) 位置参数构造 Handler，
    因此不能用 functools.partial 传关键字参数，改用子类绑定。"""
    return type("Bound" + cls.__name__, (cls,), dict(attrs))


def run_student_app(task):
    """启动学生端：本地浏览器界面 + 后台自动上报。"""
    app = StudentApp(task)
    handler = bind_handler(StudentHandler, app=app)
    server = ThreadingHTTPServer(("127.0.0.1", 0), handler)
    port = server.server_address[1]
    url = f"http://127.0.0.1:{port}/"
    threading.Thread(target=server.serve_forever, daemon=True).start()
    print("=" * 64)
    print(f"  {task['name']} · 评分程序已启动")
    print(f"  评分界面：{url}")
    print(f"  正在自动查找局域网教师端…… 当前：{app.client.addr or '未发现'}")
    if WEB_FALLBACK:
        print("  [提示] 未找到 score_web 文件夹，已启用内置简化界面（评分功能不受影响）。")
    print("  关闭此黑色窗口即可退出评分程序。")
    print("=" * 64)
    open_url_quiet(url)
    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        server.shutdown()


# ---------------------------------------------------------------- 教师端
def parse_roster(name, raw):
    """解析名单 txt / xlsx，返回 [{序号,姓名}, ...]"""
    rows = []
    ext = Path(name).suffix.lower()
    if ext in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        wb = load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
        ws = wb.active
        allrows = list(ws.iter_rows(values_only=True))
        hdr_i, col_s, col_n = None, None, None
        for i, row in enumerate(allrows[:12]):
            cells = [str(c).strip() if c is not None else "" for c in row]
            if "序号" in cells and "姓名" in cells:
                hdr_i, col_s, col_n = i, cells.index("序号"), cells.index("姓名")
                break
        if hdr_i is None:
            raise ValueError("名单中没有找到“序号”“姓名”两列标题")
        for row in allrows[hdr_i + 1:]:
            sid = str(row[col_s]).strip() if col_s < len(row) and row[col_s] is not None else ""
            nm = str(row[col_n]).strip() if col_n < len(row) and row[col_n] is not None else ""
            if sid or nm:
                rows.append({"序号": sid, "姓名": nm})
    else:
        text = None
        for enc in ("utf-8-sig", "utf-8", "gbk", "gb18030"):
            try:
                text = raw.decode(enc)
                break
            except Exception:
                pass
        if text is None:
            raise ValueError("名单编码无法识别（请另存为 UTF-8 或 GBK 的 txt）")
        lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
        hdr = None
        for i, ln in enumerate(lines[:10]):
            if "序号" in ln and "姓名" in ln:
                parts = re.split(r"[\t,，\s]+", ln.strip())
                hdr = (i, parts.index("序号"), parts.index("姓名"))
                break
        if hdr:
            start, cs, cn = hdr
            for ln in lines[start + 1:]:
                parts = re.split(r"[\t,，\s]+", ln.strip())
                sid = parts[cs] if cs < len(parts) else ""
                nm = parts[cn] if cn < len(parts) else ""
                if sid or nm:
                    rows.append({"序号": sid, "姓名": nm})
        else:
            for ln in lines:
                parts = re.split(r"[\t,，]{1,}|\s{2,}", ln.strip())
                if len(parts) < 2:
                    parts = re.split(r"\s+", ln.strip())
                if len(parts) >= 2:
                    rows.append({"序号": parts[0].strip(), "姓名": parts[1].strip()})
    if not rows:
        raise ValueError("名单为空或格式不正确")
    return rows


class TeacherState:
    def __init__(self):
        self.lock = threading.RLock()
        self.roster_file = ""
        self.roster = []
        self.scores = {}     # task -> key -> record
        self.online = {}     # key -> last_seen timestamp
        self.events = []
        self.batch_reports = {}   # task -> 批量批改反馈
        self.last_score_task = ""
        self._last_backup = 0.0
        self.rules = {}           # 学生端上报的任务名 -> 教师端任务名
        self.extra_tasks = []     # 老师手动新增的任务名（下拉框里也能选）
        self._state_load_error = None
        self._rules_load_error = None
        self.load()
        self.load_rules()

    def load(self):
        try:
            raw_state = TEACHER_STATE_FILE.read_text(encoding="utf-8")
        except FileNotFoundError:
            return
        except Exception as exc:
            self._state_load_error = exc
            logging.exception("无法读取教师成绩数据；禁用覆盖保存：%s", TEACHER_STATE_FILE)
            return
        try:
            d = json.loads(raw_state)
            if not isinstance(d, dict):
                raise ValueError("state JSON 根值必须是对象")
            for key, expected in (("roster", list), ("scores", dict), ("online", dict),
                                  ("events", list), ("batch_reports", dict)):
                if key in d and not isinstance(d[key], expected):
                    raise ValueError(f"state JSON 字段 {key} 类型无效")
            loaded = {
                "roster_file": d.get("roster_file", ""),
                "roster": d.get("roster", []),
                "scores": d.get("scores", {}),
                "online": d.get("online", {}),
                "events": d.get("events", [])[-200:],
                "batch_reports": d.get("batch_reports", {}),
                "last_score_task": d.get("last_score_task", ""),
            }
        except Exception as exc:
            self._state_load_error = exc
            logging.exception("无法载入教师成绩数据；保留原文件并禁用覆盖保存：%s", TEACHER_STATE_FILE)
            return
        for key, value in loaded.items():
            setattr(self, key, value)

    def save(self):
        with self.lock:
            if self._state_load_error is not None:
                raise RuntimeError(
                    "教师成绩数据载入失败，为避免覆盖可恢复文件，保存已禁用。"
                ) from self._state_load_error
            d = {"roster_file": self.roster_file, "roster": self.roster,
                 "scores": self.scores, "online": self.online, "events": self.events[-200:],
                 "batch_reports": self.batch_reports, "last_score_task": self.last_score_task,
                 "saved_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
            # 覆盖前先留一份备份（最多每 60 秒一次），误清空/误覆盖时还能找回上一版
            if TEACHER_STATE_FILE.exists() and time.time() - self._last_backup > 60:
                try:
                    shutil.copy2(TEACHER_STATE_FILE,
                                 TEACHER_STATE_FILE.with_name("teacher_state.bak.json"))
                    self._last_backup = time.time()
                except OSError:
                    logging.exception("无法更新教师成绩数据备份：%s", TEACHER_STATE_FILE)
            _write_json_atomic(TEACHER_STATE_FILE, d)

    # ------------------------------------------------------------ 任务匹配规则
    def load_rules(self):
        """读取老师设置的任务匹配规则（独立文件，清空成绩/换名单都不会丢）。"""
        try:
            raw_rules = TASK_RULES_FILE.read_text(encoding="utf-8")
        except FileNotFoundError:
            return
        except Exception as exc:
            self._rules_load_error = exc
            logging.exception("无法读取任务规则；禁用覆盖保存：%s", TASK_RULES_FILE)
            return
        try:
            d = json.loads(raw_rules)
            if not isinstance(d, dict):
                raise ValueError("rules JSON 根值必须是对象")
            rules = d.get("rules")
            extra = d.get("extra_tasks")
            if "rules" in d and not isinstance(rules, dict):
                raise ValueError("rules JSON 字段 rules 类型无效")
            if "extra_tasks" in d and not isinstance(extra, list):
                raise ValueError("rules JSON 字段 extra_tasks 类型无效")
            loaded_rules = ({str(k): str(v) for k, v in rules.items() if str(k).strip()}
                            if isinstance(rules, dict) else self.rules)
            loaded_extra = ([str(x).strip() for x in extra if str(x).strip()]
                            if isinstance(extra, list) else self.extra_tasks)
        except Exception as exc:
            self._rules_load_error = exc
            logging.exception("无法载入任务规则；保留原文件并禁用覆盖保存：%s", TASK_RULES_FILE)
            return
        self.rules = loaded_rules
        self.extra_tasks = loaded_extra

    def save_rules(self):
        with self.lock:
            if self._rules_load_error is not None:
                raise RuntimeError(
                    "任务规则载入失败，为避免覆盖可恢复文件，保存已禁用。"
                ) from self._rules_load_error
            _write_json_atomic(TASK_RULES_FILE, {
                "rules": self.rules, "extra_tasks": self.extra_tasks,
                "saved_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")})

    def task_list(self):
        """教师端可选任务：自动发现的任务目录 + 老师手动新增的任务名。"""
        tasks = list(_discover_tasks_cached())
        for t in self.extra_tasks:
            if t and t not in tasks:
                tasks.append(t)
        return tasks

    def resolve_task(self, name, tasks=None):
        """把学生端上报的任务名对齐到教师端任务。

        优先级：老师手动规则 > 名称完全一致 > 归一化后完全一致 > 一方包含另一方。
        学生机上的文件夹名常被改短（如“湿地候鸟家园（上机任务）”），而教师端目录名
        是完整的“湿地候鸟家园（上机任务）12.21--PPT模拟（学生端）”，按名字相等判断
        永远对不上，成绩就会落到下拉框里不存在的任务上，名单表格里全是“—”。
        """
        name = str(name or "").strip()
        if not name:
            return name
        if name in self.rules and str(self.rules.get(name) or "").strip():
            return str(self.rules[name]).strip()
        n = norm_task_name(name)
        for raw, tgt in list(self.rules.items()):
            if n and norm_task_name(raw) == n and str(tgt or "").strip():
                return str(tgt).strip()
        tasks = self.task_list() if tasks is None else [str(t) for t in tasks]
        if not tasks or name in tasks:
            return name
        if not n:
            return name
        hits = [t for t in tasks if norm_task_name(t) == n]
        if len(hits) == 1:
            return hits[0]
        # 一方包含另一方（长度太短的名称不参与，避免“01图文排版”这类名字误伤）
        hits = [t for t in tasks
                if len(norm_task_name(t)) >= 6 and len(n) >= 6 and
                (n in norm_task_name(t) or norm_task_name(t) in n)]
        if not hits:
            return name
        return min(hits, key=lambda t: abs(len(norm_task_name(t)) - len(n)))

    def buckets_for(self, task):
        """所有“最终应算到这个任务”的成绩桶（含学生端上报的其他任务名）。"""
        out = [task]
        try:
            for tk in list(self.scores):
                if tk != task and self.resolve_task(tk) == task:
                    out.append(tk)
        except Exception:
            pass
        return out

    def raw_task_overview(self):
        """汇总学生端实际上报过的任务名，供“任务匹配规则”界面展示。"""
        with self.lock:
            tasks = self.task_list()
            raw = {}

            def slot(name):
                return raw.setdefault(name, {"name": name, "events": 0, "scores": 0,
                                             "students": set(), "last": ""})

            for tk, recs in self.scores.items():
                for rec in (recs or {}).values():
                    if not isinstance(rec, dict):
                        continue
                    rn = str(rec.get("raw_task") or tk).strip() or tk
                    d = slot(rn)
                    d["scores"] += 1
                    d["students"].add(self.key(rec.get("sid", ""), rec.get("name", "")))
                    d["last"] = max(d["last"], str(rec.get("time", "")))
            for ev in self.events:
                rn = str(ev.get("raw_task") or "").strip()
                if not rn:
                    continue
                d = slot(rn)
                d["events"] += 1
                d["last"] = max(d["last"], str(ev.get("time", "")))
            # 教师端任务本身也列出来，方便对照（没有任何上报数据时列表不为空）
            for t in tasks:
                slot(t)
            out = []
            for rn, d in raw.items():
                manual = str(self.rules.get(rn) or "").strip()
                if manual:
                    target, source = manual, "rule"
                else:
                    target = self.resolve_task(rn, tasks)
                    source = "self" if target == rn and rn in tasks else \
                        ("auto" if target != rn else "none")
                out.append({"name": rn, "events": d["events"], "scores": d["scores"],
                            "students": len([k for k in d["students"] if k != "::"]),
                            "last": d["last"], "target": target, "source": source,
                            "in_tasks": rn in tasks})
            out.sort(key=lambda x: (x["last"], x["name"]), reverse=True)
            return out, tasks

    def reset_for_new_roster(self, name, rows):
        """导入名单即从零开始：只保留当前名单，其余数据全部清空。

        旧成绩、在线心跳、提交动态、批量批改报告若不清除，会与新班级名单混在一起，
        造成“没有文件的学生却有成绩”“切换班级后旧班级数据仍在”等现象。
        """
        with self.lock:
            self.roster_file = str(name)
            self.roster = list(rows)
            self.scores = {}
            self.online = {}
            self.events = []
            self.batch_reports = {}
            self.last_score_task = ""
            self.save()

    @staticmethod
    def key(sid, name):
        return f"{sid}::{name}"

    @staticmethod
    def norm_sid(v):
        s = re.sub(r"\.0+$", "", str(v if v is not None else "").strip())
        digits = re.sub(r"\D", "", s)
        digits = digits.lstrip("0")
        return digits or ("0" if digits == "" and s else "")

    @staticmethod
    def norm_name(v):
        return re.sub(r"\s+", "", str(v if v is not None else "").strip())

    def _find_key(self, sid, name):
        """按名单匹配成绩：先精确，再兼容 01/1、姓名空格等差异。

        注意：只有“姓名”能单独作为认领依据（姓名在班里唯一）。序号不能单独认领——
        学生只填了序号、姓名写错或写“测试”时，按序号硬套会把分数记到别人头上
        （典型现象：根本没登录的学生突然多了一个 100 分）。
        """
        if not sid and not name:
            return None
        direct = self.key(sid, name)
        if any(self.key(str(r.get("序号", "")), str(r.get("姓名", ""))) == direct for r in self.roster):
            return direct
        ns, nn = self.norm_sid(sid), self.norm_name(name)
        for r in self.roster:
            if self.norm_sid(r.get("序号")) == ns and self.norm_name(r.get("姓名")) == nn and ns and nn:
                return self.key(r.get("序号"), r.get("姓名"))
        if nn:
            hit = [r for r in self.roster if self.norm_name(r.get("姓名")) == nn]
            if len(hit) == 1:
                return self.key(hit[0].get("序号"), hit[0].get("姓名"))
        if ns and not nn:
            # 只有连姓名都没填时才按序号匹配（此时不存在“冒名”风险）
            hit = [r for r in self.roster if self.norm_sid(r.get("序号")) == ns]
            if len(hit) == 1:
                return self.key(hit[0].get("序号"), hit[0].get("姓名"))
        return None

    def event(self, payload, ip):
        with self.lock:
            sid = str(payload.get("sid", "")).strip()
            name = str(payload.get("name", "")).strip()
            if not sid or not name:
                return {"ok": False}
            matched = self._find_key(sid, name)
            key = matched or self.key(sid, name)
            # 上报端可能写错姓名（如把姓名写成别名），匹配到名单后统一换成名单标准值，
            # 避免“实时提交动态”里出现与名单对不上的名字。
            if matched:
                for r in self.roster:
                    if self.key(r.get("序号", ""), r.get("姓名", "")) == matched:
                        sid, name = str(r.get("序号", "")), str(r.get("姓名", ""))
                        break
            typ = payload.get("type", "")
            self.online[key] = time.time()
            # 任务名对齐教师端实际发现的目录名：学生端上报的是学生机上那个任务文件夹的名字，
            # 与教师端目录名/老师设置的匹配规则可能都不一样，不对齐就会出现
            # “动态里有记录、名单表格里却是—”。
            raw_task = str(payload.get("task", "")).strip()
            task_name = self.resolve_task(raw_task)
            item = {"type": typ, "sid": sid, "name": name,
                    "task": task_name or raw_task,
                    "raw_task": raw_task,
                    "time": payload.get("time", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
                    "ip": ip, "elapsed": payload.get("elapsed", 0)}
            if typ == "score":
                # 成绩按“学生端上报名”分桶保存，读取时再按匹配规则解析。
                # 这样老师事后修改规则，已经收到的成绩也会立刻跟着改到新任务下面。
                task = raw_task or task_name or "未知任务"
                score = float(payload.get("score", 0) or 0)
                total = float(payload.get("total", score) or score)
                detail = payload.get("item", "")
                rec = self.scores.setdefault(task, {}).get(key, {})
                had_score = isinstance(rec.get("score"), (int, float))
                rec.update({
                    "sid": sid, "name": name, "score": score, "total": total,
                    "elapsed": payload.get("elapsed", 0), "ip": ip,
                    "detail": detail, "time": item["time"], "full": total > 0 and score >= total - 0.05,
                    "source": payload.get("source", "学生端"),
                    "raw_task": raw_task,
                    "graded_count": payload.get("graded_count", ""),
                    "checks_total": payload.get("checks_total", ""),
                    "item_title": payload.get("item_title", ""),
                    "item_score": payload.get("item_score", ""),
                    "item_max": payload.get("item_max", ""),
                })
                if had_score and rec.get("attempts", 0) == 0:
                    rec["attempts"] = 1
                self.scores[task][key] = rec
                self.last_score_task = task_name or task
                item["score"] = score
                item["item"] = detail
            self.events.append(item)
            self.events = self.events[-200:]
            self.save()
        return {"ok": True}

    def _row(self, rec):
        return {
            "序号": rec.get("sid", ""), "姓名": rec.get("name", ""),
            "score": rec.get("score", ""), "elapsed": rec.get("elapsed", ""),
            "ip": rec.get("ip", ""), "detail": rec.get("detail", ""),
            "time": rec.get("time", ""), "source": rec.get("source", ""),
            "file": rec.get("file", ""), "full": rec.get("full", False),
            "total": rec.get("total", ""), "items": rec.get("items", []),
            "strong": rec.get("strong", []), "weak": rec.get("weak", []),
        }

    def _rec_for(self, task, key):
        """取某任务下某位学生的成绩记录。

        只要是“最终算到这个任务”的成绩桶都认领（老师设置的匹配规则、自动匹配到
        同一个任务的其他上报名都算），避免教师看到“动态里有提交、表格里却是—”。
        """
        best = {}
        for tk in self.buckets_for(task):
            rec = self.scores.get(tk, {}).get(key)
            if isinstance(rec, dict) and rec and str(rec.get("time", "")) >= str(best.get("time", "")):
                best = rec
        return best

    def _unmatched_scores(self, known):
        """名单之外的成绩记录（姓名/序号与名单对不上的学生）。

        典型场景：学生把姓名写错一个字、名单里没有这个人、或导入的不是本班名单。
        这些成绩过去只留在 scores 里、名单表格中永远看不到，老师会以为“没收到”。
        这里单独汇总出来，由老师手动指定到名单中的某个学生。
        """
        best = {}
        for tk, recs in (self.scores or {}).items():
            for key, rec in (recs or {}).items():
                if key in known or not isinstance(rec, dict):
                    continue
                if not isinstance(rec.get("score"), (int, float)):
                    continue
                cur = best.get(key)
                if cur is None or str(rec.get("time", "")) >= str(cur.get("time", "")):
                    best[key] = {
                        "key": key, "sid": rec.get("sid", ""), "name": rec.get("name", ""),
                        "score": rec.get("score"), "total": rec.get("total", ""),
                        "ip": rec.get("ip", ""), "time": rec.get("time", ""),
                        "task": self.resolve_task(tk) or tk,
                        "detail": rec.get("detail", ""),
                    }
        return sorted(best.values(), key=lambda x: str(x.get("time", "")), reverse=True)

    def assign_score(self, src_key, sid, name):
        """把“名单外”的成绩手动指定给名单里的某个学生。"""
        with self.lock:
            target = None
            for r in self.roster:
                if (str(r.get("序号", "")) == str(sid)
                        and str(r.get("姓名", "")) == str(name)):
                    target = self.key(r.get("序号", ""), r.get("姓名", ""))
                    break
            if not target:
                return {"ok": False, "error": "名单中找不到该学生（序号+姓名）。"}
            if not src_key:
                return {"ok": False, "error": "缺少要指定的成绩记录。"}
            moved = 0
            for tk in list(self.scores):
                recs = self.scores.get(tk) or {}
                rec = recs.pop(src_key, None)
                if isinstance(rec, dict):
                    rec["sid"], rec["name"] = str(sid), str(name)
                    old = recs.get(target)
                    # 名单学生自己已有更新的成绩时，保留原成绩，不覆盖
                    if not (isinstance(old, dict)
                            and str(old.get("time", "")) > str(rec.get("time", ""))):
                        recs[target] = rec
                    moved += 1
                if not recs and tk in self.scores:
                    self.scores.pop(tk, None)
            for ev in self.events:
                if self.key(ev.get("sid", ""), ev.get("name", "")) == src_key:
                    ev["sid"], ev["name"] = str(sid), str(name)
            self.save()
            return {"ok": True, "moved": moved, "target": target}

    def snapshot(self, tasks, task):
        with self.lock:
            now = time.time()
            known = {self.key(r.get("序号", ""), r.get("姓名", "")) for r in self.roster}
            # 心跳只统计当前名单里的学生，避免旧班级学生一直占用“在线人数”。
            online = [k for k, t in self.online.items() if now - t < 100 and k in known]
            mine = set(self.buckets_for(task))
            rows = []
            for r in self.roster:
                key = self.key(r.get("序号", ""), r.get("姓名", ""))
                rec = self._rec_for(task, key)
                row = self._row(rec)
                row["序号"] = r.get("序号", "")
                row["姓名"] = r.get("姓名", "")
                # 其他任务的最新得分，避免教师查看错任务时误以为没有收到数据
                others, other_time = {}, {}
                for tk, recs in self.scores.items():
                    if tk in mine:
                        continue
                    alt = recs.get(key)
                    if isinstance(alt, dict) and isinstance(alt.get("score"), (int, float)):
                        label = self.resolve_task(tk) or tk
                        if str(alt.get("time", "")) >= other_time.get(label, ""):
                            others[label] = alt["score"]
                            other_time[label] = str(alt.get("time", ""))
                row["other_scores"] = others
                rows.append(row)
            # 只展示当前名单：名单外残留成绩不得混进大屏（旧班级、误匹配的文件等）。
            full = sum(1 for r in rows if isinstance(r["score"], (int, float)) and r["score"] >= 99.95)
            return {
                "tasks": tasks, "task": task, "roster_file": self.roster_file,
                "roster_count": len(self.roster), "rows": rows,
                "unmatched": self._unmatched_scores(known),
                "online": len(online), "online_names": [k.split("::")[-1] for k in online],
                "full": full, "unfull": max(0, len(self.roster) - full),
                "ip": local_lan_ip(), "port": HTTP_PORT,
                "events": self.events[-12:],
                "last_score_task": self.last_score_task,
                "last_score_raw_task": next(
                    (str(e.get("raw_task") or "") for e in reversed(self.events)
                     if e.get("type") == "score"), ""),
                "batch_report": self.batch_reports.get(task),
                "rules": dict(self.rules),
                "extra_tasks": list(self.extra_tasks),
                "raw_tasks": self.raw_task_overview()[0],
            }


def external_task_dirs():
    """登记在 score_data\\task_dirs.json 里的“任务目录”，可指向教师端文件夹之外。

    JSON 形如 {"dirs": ["..\\\\湿地候鸟家园（上机任务）12.21--PPT模拟（学生端）"]}；
    相对路径按教师端文件夹解析，绝对路径原样使用；不存在的目录自动跳过。
    这样教师端不必复制一份学生端，全机只维护一份任务目录。
    """
    out, seen = [], set()
    # 用 DATA_DIR 实时拼路径：沙箱测试时数据目录会被改走，不应读到真实规则。
    try:
        raw = json.loads((DATA_DIR / "task_dirs.json").read_text("utf-8"))
    except Exception:
        return out
    items = raw.get("dirs") if isinstance(raw, dict) else raw
    if not isinstance(items, list):
        return out
    for item in items:
        if not isinstance(item, str) or not item.strip():
            continue
        p = Path(os.path.expanduser(item.strip()))
        if not p.is_absolute():
            p = ROOT / p
        try:
            p = p.resolve()
        except Exception:
            continue
        key = str(p).lower()
        if key in seen or not p.is_dir():
            continue
        seen.add(key)
        out.append(p)
    return out


def task_dir_of(task_name):
    """任务名 → 任务目录（先找教师端文件夹内的同名子目录，再找登记的外部目录）。"""
    name = str(task_name or "").strip()
    if not name:
        return None
    d = ROOT / name
    if d.is_dir():
        return d
    for ext in external_task_dirs():
        if ext.name == name:
            return ext
    want = re.sub(r"\s+", "", name)
    for ext in external_task_dirs():
        if re.sub(r"\s+", "", ext.name) == want:
            return ext
    return None


def _looks_like_task(d):
    keys = ("制作要求", "制作说明", "排版要求", "要求及分值")
    try:
        if any(p.is_file() and any(k in p.name for k in keys) for p in d.glob("*.txt")):
            return True
        return any(p.is_file() for p in d.glob("*评分程序.py"))
    except OSError:
        return False


def discover_tasks():
    """自动发现任务目录：兼容“制作要求/制作说明/排版要求/要求及分值”等命名。

    只要目录里有评分程序或一个要求说明文件就算任务，新增任务无需改教师端代码。
    除教师端文件夹内的子目录外，还包含 score_data\\task_dirs.json 里登记的外部目录。
    """
    tasks = []
    for d in sorted(ROOT.iterdir()):
        if not d.is_dir() or d.name.startswith(("score_", ".")) or d.name == "score_web":
            continue
        if _looks_like_task(d):
            tasks.append(d.name)
    for d in external_task_dirs():
        if d.name.startswith(("score_", ".")) or d.name == "score_web":
            continue
        if d.name in tasks:
            continue
        if _looks_like_task(d):
            tasks.append(d.name)
    return tasks


_TASK_PREFIX_RE = re.compile(
    r"^[\s0-9０-９]+[\s\-_.、·]*(?:ppt|pptx|doc|docx|wps|word|excel|表格|演示|图文)?[\s\-_.、·]*",
    re.I)

_DISCOVER_CACHE = {"time": 0.0, "tasks": []}


def _discover_tasks_cached(ttl=10.0):
    """discover_tasks 的短缓存：每次心跳都扫目录会拖慢教师端。"""
    now = time.time()
    if now - _DISCOVER_CACHE["time"] > ttl or not _DISCOVER_CACHE["tasks"]:
        try:
            _DISCOVER_CACHE["tasks"] = discover_tasks()
            _DISCOVER_CACHE["time"] = now
        except Exception:
            return _DISCOVER_CACHE["tasks"]
    return _DISCOVER_CACHE["tasks"]


def norm_task_name(name):
    """把任务名归一化，用于容忍“07-PPT”“06-”这类编号/类型前缀与全半角差异。"""
    s = str(name or "").strip().replace("（", "(").replace("）", ")")
    s = re.sub(r"^0+(?=\d)", "", s)
    for _ in range(3):
        t = _TASK_PREFIX_RE.sub("", s)
        if t == s:
            break
        s = t
    return re.sub(r"[\s\-_.、·()]+", "", s).lower()


def resolve_task_name(name, tasks=None):
    """把上报的任务名对齐到教师端下拉框里的真实任务（目录名）。

    学生端上报的是评分程序里写的任务名，教师端列的是任务目录名。目录被改名
    （例如加了“07-PPT”前缀）后两者不再相同，成绩就会写进一个下拉框里根本不
    存在的任务，表现为“动态里有提交、名单表格里却是—”。这里按归一化名称兜底匹配。
    """
    name = str(name or "").strip()
    if not name:
        return name
    tasks = list(tasks) if tasks is not None else _discover_tasks_cached()
    if not tasks or name in tasks:
        return name
    n = norm_task_name(name)
    if not n:
        return name
    hits = [t for t in tasks if norm_task_name(t) == n]
    if len(hits) == 1:
        return hits[0]
    # 再退一步：一方包含另一方（如“湿地候鸟家园（上机任务）12.21” vs “…12.21副本”）
    hits = [t for t in tasks
            if norm_task_name(t).endswith(n) or n.endswith(norm_task_name(t))]
    if len(hits) == 1:
        return hits[0]
    return name


_TASK_CACHE = {}


def load_task_config(task_name):
    """导入任务目录里的评分程序，取出 TASK 配置（不启动学生端服务）。"""
    if task_name in _TASK_CACHE:
        return _TASK_CACHE[task_name]
    d = task_dir_of(task_name)
    if d is None or not d.is_dir():
        raise ValueError(f"找不到任务目录：{task_name}")
    scripts = sorted(d.glob("*评分程序.py"))
    if not scripts:
        raise ValueError(f"{task_name} 中没有找到评分程序")
    errors = []
    for script in scripts:
        try:
            mod_name = "_batch_" + re.sub(r"\W", "_", task_name + script.stem)
            spec = importlib.util.spec_from_file_location(mod_name, str(script))
            if spec is None or spec.loader is None:
                continue
            mod = importlib.util.module_from_spec(spec)
            sys.modules[mod_name] = mod
            spec.loader.exec_module(mod)
            cfg = getattr(mod, "TASK", None)
            if isinstance(cfg, dict) and cfg.get("checks"):
                _TASK_CACHE[task_name] = cfg
                return cfg
            errors.append(f"{script.name} 没有 TASK 配置")
        except Exception as exc:
            errors.append(f"{script.name}: {exc}")
    raise ValueError("载入任务评分程序失败：" + "；".join(errors))


_NAME_STOPWORDS = ("作业", "图文", "数学", "试卷", "样稿", "样张", "答案", "参考",
                   "学生", "班级", "评分", "文档", "定稿", "最终", "复制", "提交")


def extract_identity(path, roster, task_name=""):
    """从学生文件名中提取（序号, 姓名）。

    匹配以“文件名里是否含名单中的姓名”为主要依据；序号只作辅助信息，
    因为座位号（B3-03、E7-31 等）与名单序号常常不一致，不能用来核对身份。
    """
    stem = re.sub(r"^~\$", "", Path(path).stem)
    clean = re.sub(r"[（(\[【]\d{1,3}[）)\]】]", "", stem)
    roster_names = sorted({str(r.get("姓名", "")).strip() for r in roster if str(r.get("姓名", "")).strip()},
                          key=len, reverse=True)
    name = ""
    for rn in roster_names:
        if rn in clean:
            name = rn
            break
    if not name:
        for chunk in re.findall(r"[\u4e00-\u9fa5]{2,4}", clean):
            if chunk not in _NAME_STOPWORDS and not chunk.endswith("制作"):
                name = chunk
                break
    # 序号：优先取“座位号-序号”里的序号（B3-03 → 03），再退回开头的纯数字
    sid = ""
    m = re.search(r"[-_—－]\s*0*(\d{1,3})(?!\d)", clean)
    if m:
        sid = m.group(1)
    else:
        m = re.match(r"^\s*0*(\d{1,3})(?!\d)", clean)
        if m:
            sid = m.group(1)
        else:
            nums = re.findall(r"(?<!\d)(\d{1,3})(?!\d)", clean)
            sid = nums[0] if nums else ""
    return sid, name


def roster_key_for(state, roster, sid, name):
    """按名单认领学生：姓名是主要依据，姓名认不到不硬套序号。

    返回名单里唯一的那个学生 key；认不到返回 None。
    """
    nn = state.norm_name(name)
    if nn:
        hit = [r for r in roster if state.norm_name(r.get("姓名")) == nn]
        if len(hit) == 1:
            return state.key(hit[0].get("序号"), hit[0].get("姓名"))
        return None
    ns = state.norm_sid(sid)
    if ns:
        hit = [r for r in roster if state.norm_sid(r.get("序号")) == ns]
        if len(hit) == 1:
            return state.key(hit[0].get("序号"), hit[0].get("姓名"))
    return None


def save_uploaded_files(files):
    """浏览器选择文件夹时，把上传的文件按相对路径保存到临时目录。"""
    base = DATA_DIR / ("batch_upload_" + datetime.now().strftime("%Y%m%d_%H%M%S_%f"))
    base.mkdir(parents=True, exist_ok=True)
    base = base.resolve()
    for f in files or []:
        if not isinstance(f, dict):
            raise ValueError("上传文件格式无效。")
        raw_name = str(f.get("name", "")).strip()
        name = raw_name.replace("\\", "/")
        windows_name = PureWindowsPath(raw_name)
        if (not name or name.startswith("/") or windows_name.is_absolute() or windows_name.drive
                or re.match(r"^[A-Za-z]:", raw_name)
                or any(part == ".." for part in name.split("/"))):
            raise ValueError(f"上传路径必须是安全的相对路径：{raw_name}")
        parts = [p for p in name.split("/") if p not in ("", ".")]
        if not parts:
            raise ValueError("上传文件名不能为空。")
        target = base.joinpath(*parts)
        try:
            target.resolve().relative_to(base)
        except ValueError:
            raise ValueError(f"上传路径超出暂存目录：{raw_name}")
        target.parent.mkdir(parents=True, exist_ok=True)
        target = target.resolve()
        try:
            target.relative_to(base)
        except ValueError:
            raise ValueError(f"上传路径超出暂存目录：{raw_name}")
        target.write_bytes(base64.b64decode(str(f.get("data", ""))))
    return base


def grade_folder(state, folder, task_name):
    """按当前任务批改文件夹内所有 DOCX，并回写数据大屏成绩与反馈。"""
    folder = Path(folder)
    if not folder.is_dir():
        raise ValueError(f"文件夹不存在：{folder}")
    cfg = load_task_config(task_name)
    checks = cfg["checks"]
    full = round(sum(float(c.get("max", 0)) for c in checks), 1)
    all_files = sorted((p for p in folder.rglob("*") if p.is_file()), key=lambda p: str(p).lower())
    exts = cfg.get("answer_ext") or [".docx"]
    if isinstance(exts, str):
        exts = [exts]
    exts = tuple(e.lower() if str(e).startswith(".") else "." + str(e).lower() for e in exts)
    ext_label = "/".join(e.lstrip(".").upper() for e in exts)
    docx_files = [p for p in all_files if p.suffix.lower() in exts and not p.name.startswith("~$")]
    skipped = [{"file": p.name,
                "why": "临时文件，未批改" if p.name.startswith("~$") else
                       f"{p.suffix.lower() or '无扩展名'} 文件，本程序仅批改 {ext_label}，未批改"}
               for p in all_files if p not in docx_files]
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    matched, unmatched, updated = [], [], {}
    matched_map, superseded = {}, []
    totals = {c["key"]: {"sum": 0.0, "count": 0} for c in checks}
    roster = list(state.roster)

    for path in docx_files:
        ctx = Ctx(path, cfg["dir"], path.name)
        items = []
        for i, c in enumerate(checks):
            r = (ctx.missing_result(c["max"], c["title"]) if ctx.error else
                 safe_check(c["func"], ctx, c["max"], c["title"]))
            items.append({"key": c["key"], "title": c["title"], "index": i + 1,
                          "score": r["score"], "max": c["max"], "ok": r["ok"],
                          "feedback": r.get("feedback", "")})
            totals[c["key"]]["sum"] += r["score"]
            totals[c["key"]]["count"] += 1
        score = round(sum(it["score"] for it in items), 1)
        detail = "；".join(f"{it['title']} {it['score']}/{it['max']}" for it in items)
        strong = [f"第{it['index']}题 {it['title']}" for it in items
                  if it["max"] and it["score"] / it["max"] >= 0.8]
        weak = [f"第{it['index']}题 {it['title']}" for it in items
                if it["max"] and it["score"] / it["max"] < 0.6]
        sid, name = extract_identity(path, roster, task_name)
        key = roster_key_for(state, roster, sid, name) if (sid or name) else None
        if key:
            for r in roster:
                if state.key(r.get("序号", ""), r.get("姓名", "")) == key:
                    sid, name = r.get("序号", sid), r.get("姓名", name)
                    break
        rec = {"sid": sid, "name": name, "score": score, "total": full, "elapsed": "",
               "ip": "批量批改", "detail": detail, "time": now,
               "full": full > 0 and score >= full - 0.05, "source": "批量批改",
               "file": str(path.relative_to(folder)), "items": items,
               "graded_count": len(items), "checks_total": len(items),
               "strong": strong, "weak": weak}
        if key:
            # 同一学生交了多个文件：以最高分作为最终成绩，低分文件只记录说明
            prev = updated.get(key)
            if prev is not None and score <= prev["score"]:
                superseded.append({"file": rec["file"], "score": score,
                                   "keep": prev.get("file", ""), "keep_score": prev["score"]})
            else:
                if prev is not None:
                    superseded.append({"file": prev.get("file", ""), "score": prev["score"],
                                       "keep": rec["file"], "keep_score": score})
                updated[key] = rec
                old = matched_map.get(key)
                matched_map[key] = {"file": rec["file"], "序号": sid, "姓名": name, "score": score,
                                    "files": (old["files"] + 1) if old else 1}
        else:
            if name:
                reason = f"文件名里的“{name}”在名单中找不到"
            elif sid:
                reason = f"文件名里没有学生姓名（只认出序号 {sid}），未认领"
            else:
                reason = "文件名里既没有姓名也没有序号"
            unmatched.append({
                "file": path.name, "score": score, "detail": detail, "reason": reason,
                "label": f"{path.name}，{score} 分。（{reason}）",
                "strong": strong, "weak": weak,
                "feedback": ("完成较好：" + "、".join(strong) + "。") if strong else "",
                "advice": ("需要加强：" + "、".join(weak) + "。") if weak else "",
            })

    strong_titles, weak_titles = [], []
    matched = sorted((dict(v, 序号=str(v.get("序号", ""))) for v in matched_map.values()),
                     key=lambda m: (len(m["序号"]), m["序号"]))
    for i, c in enumerate(checks):
        st = totals[c["key"]]
        if not st["count"] or not c.get("max"):
            continue
        avg = st["sum"] / st["count"] / c["max"]
        label = f"第{i + 1}题 {c['title']}（平均 {round(avg * c['max'], 1)}/{c['max']}）"
        if avg >= 0.8:
            strong_titles.append(label)
        elif avg < 0.6:
            weak_titles.append(label)
    summary = {
        "strong": strong_titles, "weak": weak_titles,
        "text": ("完成较好的题号/知识点：" + "、".join(strong_titles) + "。") if strong_titles else "完成较好的题号/知识点：暂无。",
        "advice": ("完成较差的题号/知识点：" + "、".join(weak_titles) + "。") if weak_titles else "完成较差的题号/知识点：暂无。",
    }
    report = {"time": now, "folder": str(folder), "task": task_name,
              "docx_count": len(docx_files), "matched_count": len(matched),
              "unmatched_count": len(unmatched), "skipped_count": len(skipped),
              "superseded_count": len(superseded), "superseded": superseded,
              "full": full, "matched": matched, "unmatched": unmatched,
              "skipped": skipped, "summary": summary}
    with state.lock:
        task_scores = state.scores.setdefault(task_name, {})
        # 批量批改是“整班本次提交”的快照：清掉上一次批量批改残留的成绩，
        # 否则学生文件被删掉/改名后，旧分数仍会挂在新名单的对应行上。
        # 学生端实时提交的成绩保留，避免误删真实数据。
        for old_key in [k for k, rec in task_scores.items()
                        if rec.get("source") == "批量批改" and k not in updated]:
            del task_scores[old_key]
        for key, rec in updated.items():
            task_scores[key] = rec
        state.batch_reports[task_name] = report
        state.last_score_task = task_name
        state.save()
    return report


def export_xlsx(state, task):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    snap = state.snapshot(state.task_list(), task)
    wb = Workbook()
    ws = wb.active
    ws.title = task[:31] or "成绩"
    headers = ["序号", "姓名", "任务得分", "用时(秒)", "IP", "完成详情"]
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="4472C4")
        c.alignment = Alignment(horizontal="center")
    for r in snap["rows"]:
        ws.append([r["序号"], r["姓名"], r["score"], r["elapsed"], r["ip"], r["detail"]])
    for col, width in zip("ABCDEF", (12, 16, 12, 12, 20, 42)):
        ws.column_dimensions[col].width = width
    # 汇总页
    s2 = wb.create_sheet("班级汇总")
    s2.append(["任务", "序号", "姓名", "任务得分", "用时(秒)", "IP", "完成详情"])
    for c in s2[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="4472C4")
    all_tasks = state.task_list()
    for tk in all_tasks:
        sn = state.snapshot(all_tasks, tk)
        for r in sn["rows"]:
            s2.append([tk, r["序号"], r["姓名"], r["score"], r["elapsed"], r["ip"], r["detail"]])
    for col, width in zip("ABCDEFG", (16, 12, 16, 12, 12, 20, 42)):
        s2.column_dimensions[col].width = width
    bio = io.BytesIO()
    wb.save(bio)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    base = Path(state.roster_file).stem if state.roster_file else "班级名单"
    filename = f"{base}_{stamp}.xlsx"
    return filename, bio.getvalue()


class TeacherHandler(BaseHTTPRequestHandler):
    state: TeacherState = None
    ADMIN_POST_PATHS = {
        "/api/roster", "/api/export", "/api/batch/pick", "/api/batch/grade",
        "/api/batch/upload", "/api/rules/save", "/api/tasks/add",
        "/api/tasks/remove", "/api/assign", "/api/clear",
    }

    def log_message(self, fmt, *args):
        pass

    def _send_bytes(self, data, ctype="application/json; charset=utf-8", extra=None, status=200):
        self.send_response(status)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(data)

    def _send(self, obj, status=200):
        self._send_bytes(json.dumps(obj, ensure_ascii=False).encode("utf-8"), status=status)

    def _body(self):
        return read_json_request(self)

    def _authorized(self, header_name, expected):
        supplied = self.headers.get(header_name, "")
        if expected and supplied and hmac.compare_digest(str(supplied), str(expected)):
            return True
        self._send({"ok": False, "error": "未授权或口令无效。"}, status=401)
        return False

    def do_GET(self):
        u = urllib.parse.urlparse(self.path)
        if u.path in ("/api/state", "/api/rules") and not self._authorized(
                "X-Teacher-Token", getattr(self.state, "admin_token", "")):
            return
        if u.path == "/api/state" and self.state._state_load_error is not None:
            return self._send({"ok": False, "error": "教师成绩数据载入失败，已禁止覆盖保存。"},
                              status=503)
        if u.path == "/api/rules" and self.state._rules_load_error is not None:
            return self._send({"ok": False, "error": "任务规则载入失败，已禁止覆盖保存。"},
                              status=503)
        q = urllib.parse.parse_qs(u.query)
        tasks = self.state.task_list()
        if u.path == "/api/ping":
            return self._send({"ok": True, "time": datetime.now().strftime("%H:%M:%S")})
        if u.path == "/api/rules":
            raws, tlist = self.state.raw_task_overview()
            return self._send({"ok": True, "rules": dict(self.state.rules),
                               "extra_tasks": list(self.state.extra_tasks),
                               "tasks": tlist, "raw_tasks": raws})
        if u.path == "/api/state":
            task = q.get("task", [tasks[0] if tasks else ""])[0]
            return self._send(self.state.snapshot(tasks, task))
        if u.path in ("/", "/index.html"):
            html = web_text("教师端.html")
            return self._send_bytes(html.encode("utf-8"), "text/html; charset=utf-8")
        self._send({"error": "not found"})

    def do_POST(self):
        u = urllib.parse.urlparse(self.path)
        if u.path == "/api/event":
            if not self._authorized("X-Student-Token",
                                    getattr(self.state, "student_token", "")):
                return
        elif u.path in self.ADMIN_POST_PATHS:
            if not self._authorized("X-Teacher-Token",
                                    getattr(self.state, "admin_token", "")):
                return
        else:
            return self._send({"error": "not found"}, status=404)
        body = self._body()
        if body is None:
            return
        if u.path == "/api/event":
            ip = self.client_address[0]
            try:
                return self._send(self.state.event(body, ip))
            except Exception as exc:
                logging.exception("保存学生成绩事件失败")
                return self._send({"ok": False, "error": f"保存成绩失败：{exc}"}, status=500)
        if u.path == "/api/roster":
            try:
                name = Path(str(body.get("name", "名单.txt"))).name
                raw = base64.b64decode(str(body.get("data", "")))
                rows = parse_roster(name, raw)
                # 每次导入名单都从零开始，保证大屏上只出现当前班级的数据。
                self.state.reset_for_new_roster(name, rows)
                return self._send({"ok": True, "rows": rows, "name": name,
                                   "notice": "旧成绩、在线心跳和提交记录已清空。"})
            except Exception as exc:
                return self._send({"ok": False, "error": str(exc)},
                                  status=500 if isinstance(exc, (OSError, RuntimeError)) else 200)
        if u.path == "/api/export":
            try:
                task = str(body.get("task") or (self.state.task_list() or [""])[0])
                filename, data = export_xlsx(self.state, task)
                return self._send({"ok": True, "name": filename,
                                   "data": base64.b64encode(data).decode("ascii")})
            except Exception as exc:
                return self._send({"ok": False, "error": str(exc)},
                                  status=500 if isinstance(exc, (OSError, RuntimeError)) else 200)
        if u.path == "/api/batch/pick":
            folder, err = choose_directory_dialog(None, "请选择代表班级的文件夹（内含学生 DOCX 文件）")
            if err:
                return self._send({"ok": False, "error": err})
            if folder is None:
                return self._send({"ok": False, "error": "已取消选择文件夹。"})
            return self._send({"ok": True, "folder": str(folder)})
        if u.path == "/api/batch/grade":
            try:
                folder = str(body.get("folder", ""))
                task = str(body.get("task") or (self.state.task_list() or [""])[0])
                report = grade_folder(self.state, folder, task)
                return self._send({"ok": True, "report": report})
            except Exception as exc:
                return self._send({"ok": False, "error": str(exc)},
                                  status=500 if isinstance(exc, (OSError, RuntimeError)) else 200)
        if u.path == "/api/batch/upload":
            try:
                task = str(body.get("task") or (self.state.task_list() or [""])[0])
                folder = save_uploaded_files(body.get("files", []))
                report = grade_folder(self.state, folder, task)
                return self._send({"ok": True, "report": report})
            except Exception as exc:
                return self._send({"ok": False, "error": str(exc)},
                                  status=500 if isinstance(exc, (OSError, RuntimeError)) else 200)
        if u.path == "/api/rules/save":
            try:
                rules = body.get("rules")
                with self.state.lock:
                    if isinstance(rules, dict):
                        clean = {}
                        for k, v in rules.items():
                            k = str(k).strip()
                            v = str(v or "").strip()
                            if k and v and k != v:
                                clean[k] = v
                        self.state.rules = clean
                    extra = body.get("extra_tasks")
                    if isinstance(extra, list):
                        seen = []
                        for t in extra:
                            t = str(t).strip()
                            if t and t not in seen:
                                seen.append(t)
                        self.state.extra_tasks = seen
                    self.state.save_rules()
                    # 切换任务名后顺带把“最新评分任务”也对齐，避免大屏跟着旧名字跑
                    if self.state.last_score_task:
                        self.state.last_score_task = self.state.resolve_task(self.state.last_score_task)
                raws, tlist = self.state.raw_task_overview()
                return self._send({"ok": True, "rules": dict(self.state.rules),
                                   "extra_tasks": list(self.state.extra_tasks),
                                   "tasks": tlist, "raw_tasks": raws})
            except Exception as exc:
                return self._send({"ok": False, "error": str(exc)},
                                  status=500 if isinstance(exc, (OSError, RuntimeError)) else 200)
        if u.path == "/api/tasks/add":
            try:
                name = str(body.get("name", "")).strip()
                if not name:
                    return self._send({"ok": False, "error": "任务名称不能为空。"})
                with self.state.lock:
                    if name not in self.state.task_list():
                        self.state.extra_tasks.append(name)
                        self.state.save_rules()
                raws, tlist = self.state.raw_task_overview()
                return self._send({"ok": True, "tasks": tlist, "raw_tasks": raws,
                                   "extra_tasks": list(self.state.extra_tasks)})
            except Exception as exc:
                return self._send({"ok": False, "error": str(exc)},
                                  status=500 if isinstance(exc, (OSError, RuntimeError)) else 200)
        if u.path == "/api/tasks/remove":
            try:
                name = str(body.get("name", "")).strip()
                with self.state.lock:
                    if name in self.state.extra_tasks:
                        self.state.extra_tasks.remove(name)
                    # 指向这个任务名的规则一并清掉
                    self.state.rules = {k: v for k, v in self.state.rules.items() if v != name}
                    self.state.save_rules()
                raws, tlist = self.state.raw_task_overview()
                return self._send({"ok": True, "tasks": tlist, "raw_tasks": raws,
                                   "extra_tasks": list(self.state.extra_tasks)})
            except Exception as exc:
                return self._send({"ok": False, "error": str(exc)},
                                  status=500 if isinstance(exc, (OSError, RuntimeError)) else 200)
        if u.path == "/api/assign":
            # 老师把“名单外”的成绩手动指定给名单里的某个学生
            try:
                res = self.state.assign_score(str(body.get("key", "")),
                                              str(body.get("sid", "")),
                                              str(body.get("name", "")))
                return self._send(res)
            except Exception as exc:
                return self._send({"ok": False, "error": str(exc)},
                                  status=500 if isinstance(exc, (OSError, RuntimeError)) else 200)
        if u.path == "/api/clear":
            try:
                with self.state.lock:
                    self.state.scores = {}
                    self.state.online = {}
                    self.state.events = []          # 同步清掉下方的实时提交动态（含心跳）
                    self.state.batch_reports = {}
                    self.state.last_score_task = ""
                    self.state.save()
            except Exception as exc:
                logging.exception("清空成绩时保存失败")
                return self._send({"ok": False, "error": f"保存成绩失败：{exc}"}, status=500)
            return self._send({"ok": True})
        self._send({"error": "not found"}, status=404)


def udp_announce(stop):
    sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
    try:
        sock.bind(("0.0.0.0", UDP_PORT))
    except Exception as exc:
        print(f"  [提示] UDP 发现端口不可用：{exc}（学生端仍可通过已保存地址连接）")
        return
    sock.settimeout(1.0)
    while not stop.is_set():
        try:
            data, addr = sock.recvfrom(1024)
            if data.startswith(MAGIC_ASK):
                # 用“面向这个学生的那块网卡地址”回包，教师机有多个网卡时才不会回错 IP
                ip = local_lan_ip()
                try:
                    probe = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
                    probe.connect((addr[0], UDP_PORT))
                    ip = probe.getsockname()[0]
                    probe.close()
                except Exception:
                    pass
                ans = MAGIC_ANS + b" " + f"{ip}:{HTTP_PORT}".encode()
                sock.sendto(ans, addr)
        except socket.timeout:
            continue
        except Exception:
            continue
    sock.close()


def run_teacher_app():
    state = TeacherState()
    state.admin_token = load_or_create_token(TEACHER_TOKEN_FILE)
    state.student_token = load_or_create_token(STUDENT_TOKEN_FILE)
    tasks = state.task_list()
    handler = bind_handler(TeacherHandler, state=state)
    server = ThreadingHTTPServer(("0.0.0.0", HTTP_PORT), handler)
    stop = threading.Event()
    threading.Thread(target=udp_announce, args=(stop,), daemon=True).start()
    threading.Thread(target=server.serve_forever, daemon=True).start()
    ip = local_lan_ip()
    print("=" * 64)
    print("  教师端数据大屏已启动")
    print(f"  本机访问：http://127.0.0.1:{HTTP_PORT}/")
    print(f"  学生端访问：http://{ip}:{HTTP_PORT}/  （需在学生评分程序中自动上报，无需手动打开）")
    print(f"  已发现任务：{', '.join(tasks) if tasks else '（暂无任务目录）'}")
    print("  名单文件与成绩保存在 score_data 目录，关闭此窗口即停止服务。")
    print(f"  教师管理口令（勿分享）：{state.admin_token}")
    print(f"  学生上报口令（分发到学生端 score_data/student_submission_token.txt）：{state.student_token}")
    if not (WEB_DIR / "教师端.html").is_file():
        print("  [提示] 未找到 score_web/教师端.html，已启用内置简化界面。")
    print("=" * 64)
    open_url_quiet(f"http://127.0.0.1:{HTTP_PORT}/")
    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        stop.set()
        server.shutdown()

