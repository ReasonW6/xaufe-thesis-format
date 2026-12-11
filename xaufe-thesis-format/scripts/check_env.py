#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""开工前检查运行环境；缺的 Python 依赖装进当前工作区的 .xaufe-deps 文件夹（不动系统 Python）。

用法（在用户的工作区里运行）：
  python <skill 目录>/scripts/check_env.py            # 检查，缺什么就装什么
  python <skill 目录>/scripts/check_env.py --check    # 只检查，不安装

必需：python-docx、lxml。
可选：PDF 库（PyMuPDF 或 pypdfium2，用于预览图、PDF 自检、奇数页补页）和 pillow（预览图）；
缺的时候装 pypdfium2 + pillow（合起来十几 MB；新版 PyMuPDF 会连带装上几百 MB 的依赖）。
必需、可选分两次装：可选的装不上不影响必需的。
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
import _deps  # noqa: E402

REQUIRED = [("docx", "python-docx"), ("lxml", "lxml")]
PDF_LIBS = [("pymupdf", "PyMuPDF"), ("fitz", "PyMuPDF"), ("pypdfium2", "pypdfium2")]


def import_error(module):
    """能导入返回 None；导入失败返回原因（没装，或装了但用不了，比如别的 Python 版本装的二进制包）。"""
    try:
        importlib.import_module(module)
        return None
    except ModuleNotFoundError as e:   # 它自己没装，或它依赖的必需包没装（如装了 python-docx 没装 lxml）
        if e.name and e.name.split(".")[0] in {module.split(".")[0]} | {m for m, _ in REQUIRED}:
            return "没装"
        return f"{type(e).__name__}: {e}"
    except Exception as e:   # noqa: BLE001  装了但导入出错
        return f"{type(e).__name__}: {e}"


def pdf_lib():
    return next((name for mod, name in PDF_LIBS if import_error(mod) is None), None)


def pip_install(pkgs, target):
    """装进 target。加 --upgrade：target 里已有的旧包（或坏包）一并替换，否则 pip 只会提示“已存在”而不替换。"""
    os.makedirs(target, exist_ok=True)
    if subprocess.call([sys.executable, "-m", "pip", "--version"], stdout=subprocess.DEVNULL,
                       stderr=subprocess.DEVNULL) != 0:
        subprocess.call([sys.executable, "-m", "ensurepip", "--upgrade"])
    print("安装：" + " ".join(pkgs) + f" → {target}", flush=True)
    cmd = [sys.executable, "-m", "pip", "install", "--disable-pip-version-check", "--upgrade", "--target", target]
    return subprocess.call(cmd + pkgs) == 0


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


def scan():
    """返回 (缺的必需包 [(pip 名, 原因)], 缺的可选包 [pip 名])。"""
    req = [(pkg, err) for mod, pkg in REQUIRED for err in [import_error(mod)] if err]
    opt = ([] if pdf_lib() else ["pypdfium2"]) + ([] if import_error("PIL") is None else ["pillow"])
    return req, opt


def report(after_install):
    print(f"✓ Python {sys.version.split()[0]}")
    req, opt = scan()
    bad = dict(req)
    for _, pkg in REQUIRED:
        err = bad.get(pkg)
        print(("✓ " if not err else "✗ ") + pkg + ("" if not err or err == "没装" else f"（装了但导入出错：{err}）"))
    lib = pdf_lib()
    print(f"✓ PDF 库：{lib}" if lib else "· 没有 PDF 库（pypdfium2 或 PyMuPDF）：没有预览图、PDF 自检和奇数页补页")
    print("✓ pillow" if "pillow" not in opt else "· 没有 pillow：没有预览图")
    if word_available():
        print("✓ Microsoft Word：用它更新目录页码、加续表、导出 PDF")
    elif libreoffice_available():
        print("· 没有 Microsoft Word，有 LibreOffice：目录页码由 LibreOffice 估算，不加“续表”字样")
    else:
        print("· 没有 Microsoft Word，也没有 LibreOffice：目录页码要用户用 Word/WPS 打开后“更新域”，也没法导出预览")

    if req:
        names = " ".join(pkg for pkg, _ in req)
        deps = _deps.find()
        if any(err != "没装" for _, err in req):
            print("还有必需的依赖导入出错（见上面的原因）。" + (
                f"如果是工作区里 {deps} 的旧包（比如换过 Python 版本），删掉这个文件夹后重跑本脚本；" if deps else "") +
                f"否则请让用户重新安装：python -m pip install --upgrade {names}")
        elif after_install:
            print(f"还缺必需的依赖：{names}。自动安装没成功（见上面 pip 的输出，多半是没联网或 pip 不可用），"
                  f"请让用户手动运行：python -m pip install {names}")
        else:
            print(f"还缺必需的依赖：{names}。去掉 --check 重跑可自动安装。")
        return 1
    print("环境就绪，可以开始。")
    return 0


def main():
    for s in (sys.stdout, sys.stderr):
        if hasattr(s, "reconfigure"):
            s.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--check", action="store_true", help="只检查，不安装")
    ap.add_argument("--after-install", action="store_true", help=argparse.SUPPRESS)
    a = ap.parse_args()

    if sys.version_info < (3, 8):
        print(f"✗ Python {sys.version.split()[0]} 太旧，需要 3.8 以上：请用户先安装新版 Python（python.org）")
        return 1
    req, opt = scan()
    if a.check or a.after_install or not (req or opt):
        return report(a.after_install)

    target = os.path.join(os.path.abspath(os.getcwd()), _deps.DEPS_DIR)
    if req:   # 必需、可选分开装：可选的装不上（比如这台机器没有对应的安装包）不连累必需的
        pip_install([pkg for pkg, _ in req], target)
    if opt and not pip_install(opt, target):
        print("· 可选依赖没装上：不影响修正和生成，只是没有预览图 / PDF 自检。", flush=True)
    # 在新进程里重新检查：刚装的包、替换掉的旧包都按新的算（当前进程里可能还缓存着导入失败的旧模块）
    return subprocess.call([sys.executable, os.path.abspath(__file__), "--after-install"])


if __name__ == "__main__":
    sys.exit(main())
