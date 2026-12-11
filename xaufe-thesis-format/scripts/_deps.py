# -*- coding: utf-8 -*-
"""让脚本找到 check_env.py 装在工作区里的依赖（<工作区>/.xaufe-deps）。各脚本开头 import 一下即可。"""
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


for _p in candidates():
    if os.path.isdir(_p):
        if _p not in sys.path:
            sys.path.insert(0, _p)
        break
