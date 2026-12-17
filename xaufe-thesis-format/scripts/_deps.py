# -*- coding: utf-8 -*-
"""让脚本找到 check_env.py 装在工作区里的依赖（<工作区>/.xaufe-deps）。各脚本开头 import 一下即可。

放在搜索路径的最后：只补系统 Python 里没有的包，不会挡住系统里已经能用的包
（工作区里残留的旧包，比如换过 Python 版本后的 lxml，也就不会让本来能跑的环境坏掉）。
"""
import os
import sys

DEPS_DIR = ".xaufe-deps"


def candidates():
    """当前目录及其上级目录里的 .xaufe-deps（在工作区的子目录里运行也能找到）。"""
    d = os.path.abspath(os.getcwd())
    while True:
        yield os.path.join(d, DEPS_DIR)
        parent = os.path.dirname(d)
        if parent == d:
            return
        d = parent


def find():
    return next((p for p in candidates() if os.path.isdir(p)), None)


def busy(path):
    """文件写不进去（正在 Word、PDF 阅读器里打开着）时返回要告诉用户的话，否则返回空。"""
    try:
        if path and os.path.exists(path):
            open(path, "r+b").close()
        return ""
    except OSError:
        return f"{path} 写不进去，多半正在 Word 或 PDF 阅读器里打开着：请先关掉它再运行，或换一个输出文件名"


_found = find()
if _found and _found not in sys.path:
    sys.path.append(_found)
