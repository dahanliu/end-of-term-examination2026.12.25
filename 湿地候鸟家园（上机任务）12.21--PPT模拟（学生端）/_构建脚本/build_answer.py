# -*- coding: utf-8 -*-
"""参考答案成品构建：在半成品副本上补齐文字、图片、超链接、动作按钮、母版、切换、动画、音频。"""
import os, re, copy, shutil, zipfile, io
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(BASE, "湿地候鸟家园（半成品）.pptx")
DST = os.path.join(BASE, "湿地候鸟家园（参考答案）.pptx")
IMG = os.path.join(BASE, "素材", "图片")
AUD = os.path.join(BASE, "素材", "音频")

shutil.copy(SRC, DST)
prs = Presentation(DST)
DARK = RGBColor(0x1F, 0x3A, 0x2E)
GREEN = RGBColor(0x2E, 0x7D, 0x5B)
GRAY = RGBColor(0x59, 0x59, 0x59)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
FONT = "微软雅黑"

slides = list(prs.slides)

def shape_text(sh):
    return sh.text_frame.text if sh.has_text_frame else ""

def find_slide(pred):
    for i, s in enumerate(slides):
        if any(pred(shape_text(sh)) for sh in s.shapes):
            return i, s
    return None, None

def set_run(run, size, color, bold=False, font=FONT):
    run.font.size = Pt(size); run.font.bold = bold
    run.font.color.rgb = color; run.font.name = font
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn('a:ea'))
    if ea is None:
        ea = rPr.makeelement(qn('a:ea'), {}); rPr.append(ea)
    ea.set('typeface', font)

def style_paragraph(p, text, size, color, bold=False, align=PP_ALIGN.LEFT, line=1.5):
    p.text = text
    p.alignment = align
    p.line_spacing = line
    r = p.runs[0]; set_run(r, size, color, bold)

def replace_textbox(shape, paragraphs, size=18, color=DARK, line=1.5, align=PP_ALIGN.LEFT):
    tf = shape.text_frame
    tf.word_wrap = True
    # 清空除第一段外的段落
    for p in list(tf.paragraphs[1:]):
        p._p.getparent().remove(p._p)
    p0 = tf.paragraphs[0]
    style_paragraph(p0, paragraphs[0], size, color, align=align, line=line)
    for text in paragraphs[1:]:
        p = tf.add_paragraph()
        style_paragraph(p, text, size, color, align=align, line=line)

def add_pic(slide, fname, left, top, width_in):
    path = os.path.join(IMG, fname)
    im = Image.open(path); w, h = im.size
    height_in = width_in * h / w
    pic = slide.shapes.add_picture(path, Inches(left), Inches(top),
                                   Inches(width_in), Inches(height_in))
    return pic, height_in

# ---------- 第1张 封面 ----------
i, s1 = find_slide(lambda t: "湿地·候鸟的家园" in t)
for sh in s1.shapes:
    if "班级" in shape_text(sh):
        replace_textbox(sh, ["班级：高一（1）班　　姓名：参考答案　　学号：01"],
                        size=20, color=GRAY, align=PP_ALIGN.CENTER)
# 封面图：左侧
pic1, _ = add_pic(s1, "01-封面-湿地湖畔.jpg", 0.5, 1.5, 6.0)

# ---------- 第2张 目录 ----------
i, s2 = find_slide(lambda t: "目录" in t)
catalog = []
for sh in s2.shapes:
    t = shape_text(sh)
    if "湿地之美" in t: catalog.append((sh, 3))
    elif "候鸟故事" in t: catalog.append((sh, 4))
    elif "守护行动" in t: catalog.append((sh, 5))
    for sh2 in catalog:
        pass

# ---------- 第3张 湿地之美 ----------
i, s3 = find_slide(lambda t: "一、湿地之美" in t)
for sh in s3.shapes:
    if "在此录入" in shape_text(sh):
        replace_textbox(sh, [
            "湿地是陆地与水体之间的天然纽带，水面开阔、芦苇丛生，是水鸟栖息、觅食和繁殖的家园。",
            "它涵养水源、净化水质、调节气候，也为众多动植物提供了不可替代的生存环境。"], size=18)
p3a, h3a = add_pic(s3, "02-芦苇荡水鸟.jpg", 0.7, 2.7, 5.9)
p3b, h3b = add_pic(s3, "05-湿地倒影.jpg", 6.8, 2.7, 5.9)

# ---------- 第4张 候鸟故事 ----------
i, s4 = find_slide(lambda t: "二、候鸟故事" in t)
for sh in s4.shapes:
    if "在此录入" in shape_text(sh):
        replace_textbox(sh, [
            "每年春秋两季，成群的候鸟沿着固定的路线南北迁徙，飞越山川与湖泊，抵达适宜的栖息地。",
            "丹顶鹤、大雁等水鸟在这里停歇、觅食，再继续飞向远方，湿地成了它们旅途中重要的“加油站”。"], size=18)
p4a, _ = add_pic(s4, "03-候鸟群飞.jpg", 0.7, 3.1, 3.9)
p4b, _ = add_pic(s4, "04-丹顶鹤.jpg", 4.72, 3.1, 3.9)
p4c, _ = add_pic(s4, "06-候鸟迁徙.jpg", 8.74, 3.1, 3.9)

# ---------- 第5张 守护行动 ----------
i, s5 = find_slide(lambda t: "三、守护行动" in t)
for sh in s5.shapes:
    if shape_text(sh).startswith("·"):
        replace_textbox(sh, [
            "· 不向湿地与河流丢弃垃圾",
            "· 减少塑料用品，保护栖息地",
            "· 参与志愿护鸟与生态宣传",
            "· 发现受伤候鸟及时联系相关部门"], size=18)
p5a, _ = add_pic(s5, "07-志愿者护鸟.jpg", 6.9, 2.1, 5.4)

# ---------- 第6张 结束 ----------
i, s6 = find_slide(lambda t: "谢谢观看" in t)
for sh in s6.shapes:
    if "插入图片" in shape_text(sh):
        sp = sh._element; sp.getparent().remove(sp)
p6a, _ = add_pic(s6, "08-鹤影原野.jpg", 3.5, 2.6, 6.3)

# ---------- 删除残留的图片占位提示框 ----------
for s in slides:
    for sh in list(s.shapes):
        if sh.has_text_frame and sh.text_frame.text.startswith("【插入图片"):
            sh._element.getparent().remove(sh._element)

# ---------- 动作按钮（返回目录） ----------
def add_back_button(slide):
    btn = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                 Inches(11.5), Inches(6.7), Inches(1.4), Inches(0.5))
    btn.fill.solid(); btn.fill.fore_color.rgb = GREEN
    btn.line.color.rgb = GREEN
    tf = btn.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    style_paragraph(p, "返回目录", 14, WHITE, bold=True)
    return btn

btns = [add_back_button(s) for s in (s3, s4, s5)]

prs.save(DST)
print("阶段A完成：文字/图片/按钮已写入")

# 记录需要动画/链接的形状ID，供阶段B使用
import json
ids = {
    "s1_pic": pic1.shape_id,
    "s3_pics": [p3a.shape_id, p3b.shape_id],
    "s4_pics": [p4a.shape_id, p4b.shape_id, p4c.shape_id],
    "s5_pic": p5a.shape_id,
    "s6_pic": p6a.shape_id,
    "back_btns": [b.shape_id for b in btns],
    "catalog": [(sh.shape_id, target) for sh, target in catalog],
}
with open(os.path.join(BASE, "_构建脚本", "shape_ids.json"), "w", encoding="utf-8") as f:
    json.dump(ids, f, ensure_ascii=False, indent=2)
print("形状ID已保存:", ids)
