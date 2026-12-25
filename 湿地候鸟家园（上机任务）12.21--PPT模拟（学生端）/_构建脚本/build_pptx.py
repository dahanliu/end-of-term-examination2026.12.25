# -*- coding: utf-8 -*-
"""生成半成品 PPTX：保留主题骨架与占位提示，留待学生完成排版、母版、动画、超链接与音频。"""
import os
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

BASE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(BASE, "湿地候鸟家园（半成品）.pptx")

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

BLANK = prs.slide_layouts[6]
DARK = RGBColor(0x1F, 0x3A, 0x2E)
GREEN = RGBColor(0x2E, 0x7D, 0x5B)
GRAY = RGBColor(0x59, 0x59, 0x59)
LIGHT = RGBColor(0x8C, 0x8C, 0x8C)

def add_textbox(slide, left, top, width, height, anchor=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    return tb, tf

def set_paragraph(p, text, size, color, bold=False, align=PP_ALIGN.LEFT, font="微软雅黑"):
    p.text = text
    p.alignment = align
    r = p.runs[0]
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = color
    r.font.name = font
    return p

def add_title(slide, text, top=Inches(0.5)):
    tb, tf = add_textbox(slide, Inches(0.7), top, Inches(12), Inches(1.2))
    set_paragraph(tf.paragraphs[0], text, 34, DARK, bold=True)
    return tb

def add_note(slide, text):
    notes = slide.notes_slide.notes_text_frame
    notes.text = text

# ---------- 第1张 封面 ----------
s = prs.slides.add_slide(BLANK)
tb, tf = add_textbox(s, Inches(5.4), Inches(2.4), Inches(7.2), Inches(1.6))
set_paragraph(tf.paragraphs[0], "湿地·候鸟的家园", 44, DARK, bold=True, align=PP_ALIGN.CENTER)
tb2, tf2 = add_textbox(s, Inches(5.4), Inches(4.4), Inches(7.2), Inches(1.0))
set_paragraph(tf2.paragraphs[0], "班级：________　　姓名：________　　学号：________", 20, GRAY, align=PP_ALIGN.CENTER)
add_note(s, "【任务1】在左侧插入素材图片「01-封面-湿地湖畔.jpg」，锁定纵横比，靠左对齐；将标题与副标题整体右移，不遮挡图片。\n"
            "【任务2】为本页标题设置进入动画（如「淡出」或「飞入」），调整开始方式与持续时间。")

# ---------- 第2张 目录 ----------
s = prs.slides.add_slide(BLANK)
add_title(s, "目录　CONTENTS")
items = ["01　湿地之美", "02　候鸟故事", "03　守护行动"]
top = 1.9
for it in items:
    tb, tf = add_textbox(s, Inches(2.2), Inches(top), Inches(8.9), Inches(1.1))
    set_paragraph(tf.paragraphs[0], it, 26, GREEN, bold=True)
    top += 1.45
add_note(s, "【任务3】为三条目录文字分别插入超链接，依次跳转到第3、4、5张幻灯片。\n"
            "【任务4】在右下角插入一个「动作按钮」（如返回/主页），点击后返回本目录页；设置按钮的动作与提示。")

# ---------- 第3张 湿地之美 ----------
s = prs.slides.add_slide(BLANK)
add_title(s, "一、湿地之美")
tb, tf = add_textbox(s, Inches(0.7), Inches(1.7), Inches(12), Inches(1.2))
set_paragraph(tf.paragraphs[0], "（在此录入湿地简介：2—3 句话，说说湿地的景色与作用。）", 20, LIGHT)
tb, tf = add_textbox(s, Inches(0.7), Inches(3.2), Inches(5.8), Inches(3.4))
set_paragraph(tf.paragraphs[0], "【插入图片：02-芦苇荡水鸟.jpg】", 18, LIGHT)
tb, tf = add_textbox(s, Inches(6.8), Inches(3.2), Inches(5.8), Inches(3.4))
set_paragraph(tf.paragraphs[0], "【插入图片：05-湿地倒影.jpg】", 18, LIGHT)
add_note(s, "【任务5】左右并排插入两张图片，锁定纵横比，底部对齐、间距均匀。\n"
            "【任务6】为两张图片分别添加「进入」与「强调」动画：如先自左飞入，再放大/闪烁强调；调整动画先后顺序与持续时间。")

# ---------- 第4张 候鸟故事 ----------
s = prs.slides.add_slide(BLANK)
add_title(s, "二、候鸟故事")
tb, tf = add_textbox(s, Inches(0.7), Inches(1.7), Inches(12), Inches(1.0))
set_paragraph(tf.paragraphs[0], "（在此录入候鸟迁徙的小故事或介绍。）", 20, LIGHT)
place = ["03-候鸟群飞.jpg", "04-丹顶鹤.jpg", "06-候鸟迁徙.jpg"]
left = 0.7
for p in place:
    tb, tf = add_textbox(s, Inches(left), Inches(3.0), Inches(3.8), Inches(3.4))
    set_paragraph(tf.paragraphs[0], f"【插入图片：{p}】", 16, LIGHT)
    left += 4.05
add_note(s, "【任务7】三张图片横向排列，顶端对齐、横向分布均匀。\n"
            "【任务8】为其中一张图片添加「动作路径」动画（如直线从左向右），并配合一个「退出」动画（如飞出），做出候鸟飞过画面的效果；设置路径终点与重复。")

# ---------- 第5张 守护行动 ----------
s = prs.slides.add_slide(BLANK)
add_title(s, "三、守护行动")
tb, tf = add_textbox(s, Inches(0.7), Inches(1.9), Inches(6.2), Inches(4.0))
lines = ["· 不向湿地与河流丢弃垃圾",
         "· 减少塑料用品，保护栖息地",
         "· 参与志愿护鸟与生态宣传",
         "· 发现受伤候鸟及时联系相关部门"]
set_paragraph(tf.paragraphs[0], lines[0], 20, DARK)
for ln in lines[1:]:
    p = tf.add_paragraph(); set_paragraph(p, ln, 20, DARK)
tb, tf = add_textbox(s, Inches(7.4), Inches(1.9), Inches(5.2), Inches(4.0))
set_paragraph(tf.paragraphs[0], "【插入图片：07-志愿者护鸟.jpg】", 18, LIGHT)
add_note(s, "【任务9】图文左右分栏，对齐整齐；为四条要点设置逐条出现的进入动画（上一动画之后自动开始）。\n"
            "【任务10】检查本页文字行距、项目符号与配色，保持与全稿统一。")

# ---------- 第6张 结束 ----------
s = prs.slides.add_slide(BLANK)
tb, tf = add_textbox(s, Inches(1.5), Inches(1.2), Inches(10.3), Inches(1.4))
set_paragraph(tf.paragraphs[0], "谢谢观看", 40, DARK, bold=True, align=PP_ALIGN.CENTER)
tb, tf = add_textbox(s, Inches(3.5), Inches(3.0), Inches(6.3), Inches(3.4))
set_paragraph(tf.paragraphs[0], "【插入图片：08-鹤影原野.jpg】", 18, LIGHT)
add_note(s, "【任务11】插入素材音频「01-背景音乐.wav」，设置自动播放、循环播放、音量调低；并对音乐进行截取。\n"
            "【任务12】在需要提示的位置插入「02-点击音效.wav」，设置播放方式。")

prs.save(OUT)
print("已生成:", OUT)
print("幻灯片数量:", len(prs.slides._sldIdLst))
