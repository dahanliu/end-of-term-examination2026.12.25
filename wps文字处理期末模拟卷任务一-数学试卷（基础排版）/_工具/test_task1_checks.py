# -*- coding: utf-8 -*-
"""任务一评分程序自测：参考答案应满分，逐项做错时应精确扣分。

用法（在本目录或 _工具 目录下执行）：
    python test_task1_checks.py

做法：以参考答案为底稿，用 zip 级 XML 改动造出“某项做错”的样例，
      再调用对应评分函数，断言 ①分数下降 ②提示语说中了问题。
"""
import re
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
TASK_DIR = HERE.parent if HERE.name == "_工具" else HERE
sys.path.insert(0, str(TASK_DIR))
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))

import importlib.util

spec = importlib.util.spec_from_file_location("task1", TASK_DIR / "任务一评分程序.py")
mod = importlib.util.module_from_spec(spec)
spec.loader.exec_module(mod)
from score_core import Ctx, find_reference  # noqa: E402

# 参考答案可能被老师集中收到教师端的“各个任务参考答案”里，交给核心统一找
REF = find_reference(mod.TASK, "参考答案/任务一-数学试卷（参考答案）.docx")
if not REF.is_file():
    raise SystemExit(f"找不到参考答案：{REF}")
print(f"参考答案：{REF}")
TMP = Path(tempfile.mkdtemp(prefix="task1_test_"))
ok_all = []


def check(cond, msg):
    ok_all.append(bool(cond))
    print(("  [OK]   " if cond else "  [FAIL] ") + msg)


def mutate(edits, name="mutant.docx", docx_fn=None):
    """edits: [(part_name, 正则, 新字符串)]，part_name 为 None 时作用于 document.xml。
    docx_fn：可选的 python-docx 级改动（用于段落对齐、表格对齐这类不便正则的场景）。"""
    dst = TMP / name
    if docx_fn is not None:
        from docx import Document

        doc = Document(str(REF))
        docx_fn(doc)
        doc.save(str(dst))
        return dst
    with zipfile.ZipFile(REF) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            for part, old, new in edits:
                target = part or "word/document.xml"
                if item.filename != target:
                    continue
                text = data.decode("utf-8")
                text2 = re.sub(old, lambda m: new, text)
                if text2 == text:
                    raise SystemExit(f"[测试脚本错误] 正则没有匹配到内容：{old[:60]}")
                data = text2.encode("utf-8")
            zout.writestr(item, data)
    return dst


def run(func, path):
    ctx = Ctx(path, TASK_DIR, path.name)
    assert ctx.doc is not None, f"文档打不开：{ctx.error}"
    return func(ctx)


def expect_fail(title, func, edits, keyword, name, docx_fn=None):
    r = run(func, mutate(edits, name, docx_fn=docx_fn))
    hit = any(keyword in m for m in r["failed"])
    check(r["score"] < r["max"] and hit,
          f"{title}：{r['score']}/{r['max']}，命中提示“{keyword}” {r['failed']}")


def expect_pass(title, func, edits, name):
    r = run(func, mutate(edits, name))
    check(r["ok"], f"{title}（只改无关内容应仍满分）：{r['score']}/{r['max']} {r['failed']}")


def _heads_center(doc):
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    for p in doc.paragraphs:
        if re.match(r"^(一、|二、|三、|四、|五、)", p.text.strip()):
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER


def _table_left(doc):
    from docx.enum.table import WD_TABLE_ALIGNMENT

    for t in doc.tables:
        t.alignment = WD_TABLE_ALIGNMENT.LEFT


print("0) 参考答案满分")
for c in mod.TASK["checks"]:
    r = run(c["func"], REF)
    check(r["ok"], f"{c['title']} {r['score']}/{c['max']}")
check(sum(c["max"] for c in mod.TASK["checks"]) == 30, "8 项分值合计 = 30")

print("\n1) 页面设置与背景")
expect_fail("纸张改 A3", mod.c1_page, [(None, 'w:w="11906" w:h="16838"', 'w:w="16838" w:h="23811"')],
            "纸张不是 A4", "c1_a3.docx")
expect_fail("页边距改 3 厘米", mod.c1_page, [(None, 'w:top="1134" w:right="1134" w:bottom="1134" w:left="1417"',
                                        'w:top="1701" w:right="1701" w:bottom="1701" w:left="1701"')],
            "不是 2 厘米", "c1_margin.docx")
expect_fail("去掉背景色", mod.c1_page, [("word/document.xml", r'<w:background w:color="F2FFDC"/>', "")],
            "页面背景颜色", "c1_bg.docx")

print("\n2) 页眉与页码")
expect_fail("页眉文字不符", mod.c2_header_footer,
            [("word/header1.xml", "基础模块 · 数学第一册练习", "数学练习卷")],
            "页眉没有试卷标题文字", "c2_text.docx")
expect_fail("页眉改黑体", mod.c2_header_footer,
            [("word/header1.xml", 'w:ascii="宋体" w:hAnsi="宋体" w:eastAsia="宋体"',
              'w:ascii="黑体" w:hAnsi="黑体" w:eastAsia="黑体"')],
            "宋体小五", "c2_font.docx")
expect_fail("页眉去掉横线", mod.c2_header_footer,
            [("word/header1.xml", r"<w:pBdr>.*?</w:pBdr>", "")],
            "页眉没有横线", "c2_line.docx")
expect_fail("页眉边距改 1.5 厘米", mod.c2_header_footer,
            [(None, 'w:header="567"', 'w:header="850"')],
            "页眉上边距", "c2_margin.docx")
expect_fail("页脚不要页码域", mod.c2_header_footer,
            [("word/footer1.xml", "PAGE", "NUMPAGES")],
            "自动页码", "c2_field.docx")

print("\n3) 字符格式")
expect_fail("主标题改仿宋", mod.c3_char,
            [(None, 'w:eastAsia="黑体"', 'w:eastAsia="仿宋"')],
            "主标题不是黑体", "c3_font.docx")
expect_fail("主标题改四号", mod.c3_char, [(None, '<w:sz w:val="32"/>', '<w:sz w:val="28"/>')],
            "不是三号", "c3_size.docx")
expect_fail("主标题去掉缩放", mod.c3_char, [(None, '<w:w w:val="150"/>', '<w:w w:val="100"/>')],
            "缩放 150%", "c3_scale.docx")
expect_fail("主标题去掉字间距", mod.c3_char, [(None, '<w:spacing w:val="100"/>', '<w:spacing w:val="0"/>')],
            "字间距", "c3_spacing.docx")
expect_fail("主标题不是空心", mod.c3_char,
            [(None, r"<w14:textOutline.*?</w14:textOutline>", ""),
             (None, r"<w14:textFill>.*?</w14:textFill>", "")],
            "空心字", "c3_hollow.docx")
expect_fail("去掉着重号", mod.c3_char, [(None, '<w:em w:val="dot"/>', "")],
            "着重号", "c3_em.docx")

print("\n4) 段落格式")
expect_fail("大题标题改居中", mod.c4_paragraph, [], "不是左对齐", "c4_align.docx", docx_fn=_heads_center)
expect_fail("大题标题段前改 0", mod.c4_paragraph, [(None, 'w:before="200"', 'w:before="0"')],
            "段前间距", "c4_before.docx")
expect_fail("取消首行缩进", mod.c4_paragraph, [(None, 'w:firstLine="420" w:firstLineChars="200"', 'w:firstLine="0" w:firstLineChars="0"')],
            "首行缩进", "c4_indent.docx")
expect_fail("行距改单倍", mod.c4_paragraph, [(None, 'w:line="360"', 'w:line="240"')],
            "1.5 倍行距", "c4_line.docx")

print("\n5) 表格")
expect_fail("表格宽度改 10 厘米", mod.c5_table, [(None, '<w:tblW w:w="7370" w:type="dxa"/>', '<w:tblW w:w="5670" w:type="dxa"/>')],
            "13 厘米", "c5_width.docx")
expect_fail("表格不居中", mod.c5_table, [], "没有在页面中居中", "c5_jc.docx", docx_fn=_table_left)
expect_fail("外框改单实线", mod.c5_table, [(None, "double", "single")],
            "1.5 磅双实线", "c5_outer.docx")
expect_fail("首行去掉灰底", mod.c5_table, [(None, 'w:fill="D7D7D7"', 'w:fill="auto"')],
            "灰色", "c5_shd.docx")
expect_fail("单元格改顶端对齐", mod.c5_table, [(None, '<w:vAlign w:val="center"/>', '<w:vAlign w:val="top"/>')],
            "垂直", "c5_valign.docx")

print("\n6) 数学公式")
expect_fail("删掉全部公式", mod.c6_formula, [(None, r"<m:oMath>.*?</m:oMath>", "")],
            "公式数量不足", "c6_none.docx")

print("\n7) 分栏")
expect_fail("取消两栏", mod.c7_columns, [(None, 'w:num="2"', 'w:num="1"')],
            "两栏", "c7_num.docx")
expect_fail("去掉分隔线", mod.c7_columns, [(None, 'w:sep="1"', 'w:sep="0"')],
            "分隔线", "c7_sep.docx")

print("\n8) 段落边框")
expect_fail("去掉段落边框", mod.c8_paraborder, [(None, r"<w:pBdr>.*?</w:pBdr>", "")],
            "完整方框", "c8_none.docx")
expect_fail("边框线型改单实线", mod.c8_paraborder, [(None, 'w:val="wave"', 'w:val="single"')],
            "单波浪线", "c8_style.docx")

print("\n9) 只改无关内容（如正文错字）不应误扣分")
expect_pass("正文改一个字", mod.c4_paragraph, [(None, "认真审题", "仔细审题")], "c9_noise.docx")

shutil.rmtree(TMP, ignore_errors=True)
print("\n全部通过。" if all(ok_all) else f"\n有 {ok_all.count(False)} 项未通过！")
sys.exit(0 if all(ok_all) else 1)
