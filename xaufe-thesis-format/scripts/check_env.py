#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""开工前检查运行环境；缺的 Python 依赖装进当前工作区的 .xaufe-deps 文件夹（不动系统 Python）。

用法（在用户的工作区里运行）：
  python <skill 目录>/scripts/check_env.py            # 检查，缺什么就装什么
  python <skill 目录>/scripts/check_env.py --check    # 只检查，不安装

必需：python-docx、lxml。可选：pymupdf（预览图、PDF 自检、奇数页补页）。
Microsoft Word / LibreOffice 只检查不安装：有 Word 效果最好；都没有时目录页码要用户打开 Word/WPS 后更新域。
退出码：0 = 必需依赖齐全；1 = 还缺必需依赖。
"""
import argparse
import importlib
import os
import shutil
import subprocess
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import _deps  # noqa: E402,F401

REQUIRED = [("docx", "python-docx"), ("lxml", "lxml")]
OPTIONAL = [("pymupdf", "pymupdf")]


def has(module):
    try:
        importlib.import_module(module)
        return True
    except Exception:
        return False


def pip_install(pkgs, target):
    os.makedirs(target, exist_ok=True)
    cmd = [sys.executable, "-m", "pip", "install", "--disable-pip-version-check", "--target", target] + pkgs
    print("安装：" + " ".join(pkgs) + f" → {target}")
    if subprocess.call([sys.executable, "-m", "pip", "--version"], stdout=subprocess.DEVNULL,
                       stderr=subprocess.DEVNULL) != 0:
        subprocess.call([sys.executable, "-m", "ensurepip", "--upgrade"])
    return subprocess.call(cmd) == 0


def word_available():
    if os.name != "nt":
        return False
    try:
        import winreg
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Word.Application"))
        return True
    except OSError:
        return False


def libreoffice_available():
    return any(shutil.which(x) for x in ("soffice", "libreoffice")) or (os.name == "nt" and any(
        os.path.exists(os.path.join(os.environ.get(v, ""), "LibreOffice", "program", "soffice.exe"))
        for v in ("ProgramFiles", "ProgramFiles(x86)")))


def main():
    for s in (sys.stdout, sys.stderr):
        if hasattr(s, "reconfigure"):
            s.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--check", action="store_true", help="只检查，不安装")
    a = ap.parse_args()

    if sys.version_info < (3, 8):
        print(f"✗ Python {sys.version.split()[0]} 太旧，需要 3.8 以上：请用户先安装新版 Python（python.org）")
        return 1
    print(f"✓ Python {sys.version.split()[0]}")

    target = os.path.join(os.path.abspath(os.getcwd()), _deps.DEPS_DIR)
    missing_req = [pkg for mod, pkg in REQUIRED if not has(mod)]
    missing_opt = [pkg for mod, pkg in OPTIONAL if not has(mod)]
    if (missing_req or missing_opt) and not a.check:
        if pip_install(missing_req + missing_opt, target):
            importlib.invalidate_caches()
            if target not in sys.path:
                sys.path.insert(0, target)
        elif missing_opt and not missing_req:
            pass
        missing_req = [pkg for mod, pkg in REQUIRED if not has(mod)]
        missing_opt = [pkg for mod, pkg in OPTIONAL if not has(mod)]
    for mod, pkg in REQUIRED + OPTIONAL:
        ok = has(mod)
        opt = (mod, pkg) in OPTIONAL
        print(("✓ " if ok else "✗ ") + pkg + ("（可选：预览图、PDF 自检、奇数页补页）" if opt else ""))

    if word_available():
        print("✓ Microsoft Word：用它更新目录页码、加续表、导出 PDF")
    elif libreoffice_available():
        print("· 没有 Microsoft Word，有 LibreOffice：目录页码由 LibreOffice 估算，不加“续表”字样")
    else:
        print("· 没有 Microsoft Word，也没有 LibreOffice：目录页码要用户用 Word/WPS 打开后“更新域”，也没法导出预览")

    if missing_req:
        print("还缺必需的依赖：" + "、".join(missing_req) + "。" + (
            "去掉 --check 重跑可自动安装。" if a.check else
            "自动安装失败（多半是没联网或 pip 不可用），请让用户手动运行：python -m pip install " + " ".join(missing_req)))
        return 1
    print("环境就绪，可以开始。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
