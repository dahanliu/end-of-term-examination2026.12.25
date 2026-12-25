# -*- coding: utf-8 -*-
"""
教师端数据大屏启动程序
------------------------------------------------------------
双击运行（或在命令行执行 python 教师端数据大屏.py），浏览器会自动打开大屏页面。
学生端评分程序会通过局域网自动把登录、评分事件上报到本程序。
任务目录自动发现：凡包含“制作要求*.txt”或“制作说明*.txt”的子目录都会被识别为任务。
也可以不拷副本：在 score_data\\task_dirs.json 里登记外部任务目录（可相对路径），
形如 {"dirs": ["..\\某任务目录（学生端）"]}，相对路径按本文件所在文件夹解析。
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from score_core import run_teacher_app  # noqa: E402

if __name__ == "__main__":
    run_teacher_app()
