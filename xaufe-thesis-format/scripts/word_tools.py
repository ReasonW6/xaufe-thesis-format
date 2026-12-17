#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""借助本机 Word（没有则退回 LibreOffice）完成 python-docx 做不了的事。

  python word_tools.py refresh 论文.docx [--pdf 论文.pdf] [--preview 预览目录] [--page 3 --page 7] [--pad-odd]
      更新目录和所有域（页码才会是对的），可选导出 PDF、生成缩略图拼版 / 指定页的大图用于目检。
      找不到 Word 时：在文档里打上“打开时更新域”的标记，用户用 Word 打开时会提示更新；
      有 LibreOffice 时，按它的排版算出目录条目和页码写进 docx（用 python-docx 写，不让 LibreOffice 另存），
      --pad-odd 也按它的排版判断目录/正文是否在奇数页，需要时补空白页。

  python word_tools.py render 原稿.docx --pdf 原稿.pdf [--preview 预览目录]
      只读渲染，不改动文件。想看用户原稿的样子时用它（refresh 会保存文件，只能用在输出文件上）。

  python word_tools.py to-docx 旧文件.doc [-o 新文件.docx]
      把 .doc / .wps / .rtf 转成 .docx。
"""
import argparse
import os
import shutil
import subprocess
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import _deps  # noqa: E402,F401  工作区里 .xaufe-deps 的依赖

PS_REFRESH = r'''
$ErrorActionPreference = "Stop"
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try { $word.AutomationSecurity = 3 } catch {}
try {
  $doc = $word.Documents.Open($env:XUFE_IN, $false, $false, $false)
  foreach ($toc in $doc.TablesOfContents) { $toc.Update() }
  # 只更新编号和引用类的域：先 SEQ/STYLEREF（题注编号），再 REF/PAGEREF/NOTEREF（交叉引用）。
  # 不用 Fields.Update()：它会顺带更新 TITLE/AUTHOR/DATE 等域，把封面上填好的内容换成文档属性或当天日期。
  foreach ($types in @(@(12, 63), @(3, 37, 72))) {
    foreach ($f in $doc.Fields) { if ($types -contains $f.Type) { $null = $f.Update() } }
  }
  # 图题、表格正好排到页尾时，它后面的空行会落到下一页页首，看着像多空了一行。把这种空行换成同样高的段落间距：
  # 间距在页首、页尾不占位置；以后内容增删、图表挪回页中间时，仍然是“与下文留一空行”。
  if ($doc.TablesOfContents.Count -ge 1) {
    $bodySec = $doc.TablesOfContents.Item(1).Range.Sections.Item(1).Index + 1
    if ($bodySec -le $doc.Sections.Count) {
      $r = $doc.Sections.Item($bodySec).Range
      $r.Collapse(1)
      $pg = $r.Information(3) + 1
      $top = 0
      while ($pg -le $doc.ComputeStatistics(2)) {
        $p = $doc.Range().GoTo(1, 1, $pg).Paragraphs.Item(1)
        $prev = $p.Previous(1)
        $next = $p.Next(1)
        if ($p.Range.Text -eq "`r" -and -not $p.PageBreakBefore -and $prev -and $next -and -not $next.PageBreakBefore `
            -and $prev.Range.Text.IndexOf([char]12) -lt 0 -and $prev.Range.Text -ne "`r" `
            -and $prev.Range.Sections.Item(1).Index -eq $p.Range.Sections.Item(1).Index) {
          $afterTable = $prev.Range.Information(12)
          if (-not ($afterTable -and $next.Range.Information(12))) {
            if ($afterTable) { $next.SpaceBefore = $p.LineSpacing } else { $prev.SpaceAfter = $p.LineSpacing }
            $null = $p.Range.Delete()
            $doc.Repaginate()
            $top++
          }
        }
        $pg++
      }
      if ($top) { "TOPBLANK=" + $top }
    }
  }
  # 规范：目录、正文从奇数页起排。Word 的“奇数页分节符”按页码判断，页码重排为 1 后不起作用，
  # 所以这里按物理页判断；XUFE_PAD=1 时在前一节末尾补一个空白页。
  if ($doc.TablesOfContents.Count -ge 1) {
    $tocSec = $doc.TablesOfContents.Item(1).Range.Sections.Item(1).Index
    foreach ($pair in @(@($tocSec, "TOC"), @(($tocSec + 1), "BODY"))) {
      $idx = $pair[0]
      if ($idx -lt 2 -or $idx -gt $doc.Sections.Count) { continue }
      $first = $doc.Sections.Item($idx).Range
      $first.Collapse(1)
      $page = $first.Information(3)
      if ($page % 2 -eq 0 -and $env:XUFE_PAD -eq "1") {
        # 在上一节末尾（分节符之前）垫两个空段落，给倒数第二段设“段前分页”，空白页落在它上面。
        # 两个坑：直接插分页符时，Word 会把分页符和紧跟的段落标记留在同一页，不产生空白页；
        # 只含分节符的那个段落上的“段前分页”会被 Word 忽略，所以要设在它前面一段。
        $r = $doc.Sections.Item($idx - 1).Range
        $null = $r.MoveEnd(1, -1)
        $r.Collapse(0)
        $r.InsertParagraphAfter()
        $r.InsertParagraphAfter()
        $paras = $doc.Sections.Item($idx - 1).Range.Paragraphs
        $paras.Item($paras.Count - 1).Format.PageBreakBefore = $true
        $doc.Repaginate()
        $first = $doc.Sections.Item($idx).Range
        $first.Collapse(1)
        "PADDED=" + $pair[1]
        $page = $first.Information(3)
      }
      "START " + $pair[1] + "=" + $page
    }
  }
  foreach ($toc in $doc.TablesOfContents) { $toc.UpdatePageNumbers() }
  # 跨页的表格：报告“第 i 个表格从第 k 行起到了下一页”，由 Python 拆表并加“续表”（XUFE_CONT=1 时）
  if ($env:XUFE_CONT -eq "1") {
    $bodyStart = 0
    if ($doc.TablesOfContents.Count -ge 1) {
      $bs = $doc.TablesOfContents.Item(1).Range.Sections.Item(1).Index + 1
      if ($bs -le $doc.Sections.Count) { $bodyStart = $doc.Sections.Item($bs).Range.Start }
    }
    $doc.Repaginate()
    $ti = 0
    foreach ($t in $doc.Tables) {
      $ti++
      if ($t.Range.Start -lt $bodyStart -or $t.Title -eq "XufeEquation" -or $t.Rows.Count -lt 3) { continue }
      $firstPage = $t.Range.Cells.Item(1).Range.Information(3)
      $lastPage = $t.Range.Characters.Last.Information(3)
      if ($lastPage -le $firstPage) { continue }
      $split = 0
      foreach ($c in $t.Range.Cells) {   # 第一列纵向合并时，合并区域后面的行在第 1 列没有单元格，所以各列都看
        if ($c.RowIndex -gt 1 -and $c.Range.Information(3) -gt $firstPage) { $split = $c.RowIndex; break }
      }
      if ($split -gt 0) { "TBLSPLIT " + $ti + " " + $split + " " + $t.Rows.Count }
    }
  }
  $doc.Save()
  if ($env:XUFE_OUT) { $doc.ExportAsFixedFormat($env:XUFE_OUT, 17) }
  "PAGES=" + $doc.ComputeStatistics(2)
  $doc.Close($false)
} finally { $word.Quit() }
'''

PS_RENDER = r'''
$ErrorActionPreference = "Stop"
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try { $word.AutomationSecurity = 3 } catch {}
try {
  $doc = $word.Documents.Open($env:XUFE_IN, $false, $true, $false)
  $doc.ExportAsFixedFormat($env:XUFE_OUT, 17)
  "PAGES=" + $doc.ComputeStatistics(2)
  $doc.Close($false)
} finally { $word.Quit() }
'''

PS_CONVERT = r'''
$ErrorActionPreference = "Stop"
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try { $word.AutomationSecurity = 3 } catch {}
try {
  $doc = $word.Documents.Open($env:XUFE_IN, $false, $true, $false)
  # 旧版兼容模式（.doc 等）先“转换”成新格式：新版 Word 存进 .doc 的公式是图片，转换后还原成可编辑的公式
  try { if ($doc.CompatibilityMode -lt 15) { $doc.Convert() } } catch {}
  $doc.SaveAs2($env:XUFE_OUT, 16)
  $doc.Close($false)
} finally { $word.Quit() }
'''

# 没有 Word 时用 LibreOffice（UNO）只读打开、更新目录、导出 PDF，不回写 .docx。
# 用能 import uno 的 Python 以 -c 运行：argv = [src, pdf, soffice]；成功时输出 TOC_UPDATED=n。
LO_EXPORT = r'''
import os, shutil, subprocess, sys, tempfile, time, uuid
import uno
from com.sun.star.beans import PropertyValue
def pv(n, v):
    p = PropertyValue(); p.Name, p.Value = n, v; return p
src, pdf, exe = sys.argv[1:4]
profile = tempfile.mkdtemp(prefix="xufe_lo_")   # 独立配置，不影响用户正开着的 LibreOffice
pipe = "xufe_" + uuid.uuid4().hex[:12]
proc = subprocess.Popen([exe, "--headless", "--invisible", "--norestore", "--nologo", "--nodefault",
                         "-env:UserInstallation=" + uno.systemPathToFileUrl(profile),
                         "--accept=pipe,name=%s;urp;StarOffice.ComponentContext" % pipe],
                        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
desk = None
try:
    local = uno.getComponentContext()
    res = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
    ctx = None
    for _ in range(120):
        try:
            ctx = res.resolve("uno:pipe,name=%s;urp;StarOffice.ComponentContext" % pipe); break
        except Exception:
            if proc.poll() is not None: break
            time.sleep(0.5)
    if ctx is None: sys.exit("无法连接 LibreOffice")
    desk = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
    doc = desk.loadComponentFromURL(uno.systemPathToFileUrl(os.path.abspath(src)), "_blank", 0,
                                    (pv("Hidden", True), pv("ReadOnly", True), pv("MacroExecutionMode", 0),
                                     pv("UpdateDocMode", 0)))
    try:
        idx = doc.getDocumentIndexes()
        for _ in range(2):   # 第二遍：目录变长后页码会移动
            for i in range(idx.getCount()): idx.getByIndex(i).update()
            doc.refresh()
        doc.storeToURL(uno.systemPathToFileUrl(os.path.abspath(pdf)), (pv("FilterName", "writer_pdf_Export"),))
        print("TOC_UPDATED=%d" % idx.getCount())
        toc = [idx.getByIndex(i) for i in range(idx.getCount())
               if idx.getByIndex(i).supportsService("com.sun.star.text.ContentIndex")]
        if toc:
            en = toc[0].getAnchor().createEnumeration()
            while en.hasMoreElements():
                q = en.nextElement()
                if q.supportsService("com.sun.star.text.Paragraph"):
                    print("TOCLINE\t%s\t%s" % (q.ParaStyleName, q.getString().replace("\n", " ")))
    finally:
        doc.close(True)
finally:
    try:
        if desk is not None: desk.terminate()
    except Exception: pass
    try: proc.wait(timeout=30)
    except subprocess.TimeoutExpired: proc.kill()
    shutil.rmtree(profile, ignore_errors=True)
'''


NAMES = {"TOC": "目录", "BODY": "正文"}


def _run_word(script, src, dst=None, timeout=300, pad=False, cont=False):
    """用 PowerShell 驱动 Word。成功返回输出文本，Word 不可用返回 None。"""
    if os.name != "nt":
        return None
    exe = shutil.which("pwsh") or shutil.which("powershell")
    if not exe:
        return None
    env = dict(os.environ, XUFE_IN=os.path.abspath(src), XUFE_OUT=os.path.abspath(dst) if dst else "",
               XUFE_PAD="1" if pad else "0", XUFE_CONT="1" if cont else "0")
    with tempfile.NamedTemporaryFile("w", suffix=".ps1", delete=False, encoding="utf-8-sig") as fh:
        fh.write(script)
    try:
        r = subprocess.run([exe, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", fh.name],
                           env=env, capture_output=True, text=True, encoding="utf-8", errors="replace",
                           timeout=timeout)
    except (subprocess.TimeoutExpired, OSError) as e:
        print(f"调用 Word 失败：{e}", file=sys.stderr)
        return None
    finally:
        os.unlink(fh.name)
    if r.returncode != 0:
        print("调用 Word 失败：" + (r.stderr or r.stdout).strip()[:400], file=sys.stderr)
        return None
    return r.stdout


def _soffice(src, fmt, outdir):
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        return None
    r = subprocess.run([exe, "--headless", "--convert-to", fmt, "--outdir", outdir, src],
                       capture_output=True, text=True, timeout=300)
    out = os.path.join(outdir, os.path.splitext(os.path.basename(src))[0] + "." + fmt.split(":")[0])
    return out if r.returncode == 0 and os.path.exists(out) else None


# ───────── 没有 Word 时：LibreOffice 更新目录后导出 PDF（只读），按 PDF 判断奇数页并补空白页 ─────────

def _soffice_exe():
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if exe:
        return exe
    for c in (r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
              "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if os.path.exists(c):
            return c
    return None


def _uno_python(soffice):
    """找一个能 import uno 的 Python：当前解释器，或 LibreOffice 自带的。"""
    cands = [sys.executable]
    prog = os.path.dirname(os.path.realpath(soffice))
    cands += [os.path.join(prog, "python"), os.path.join(prog, "python.exe"),
              os.path.join(os.path.dirname(prog), "Resources", "python")]   # macOS
    for c in cands:
        if c and os.path.exists(c):
            try:
                if subprocess.run([c, "-c", "import uno"], capture_output=True, timeout=60).returncode == 0:
                    return c
            except (OSError, subprocess.TimeoutExpired):
                pass
    return None


def _lo_pdf(src, pdf):
    """LibreOffice 导出 PDF。能用 UNO 时先更新目录再导出（返回 (pdf, True)），否则直接转换（目录是占位字）。
    两种方式都只读，不改动 src。"""
    exe = _soffice_exe()
    if not exe:
        return None, False
    py = _uno_python(exe)
    if py:
        try:
            r = subprocess.run([py, "-c", LO_EXPORT, src, pdf, exe], capture_output=True, text=True, timeout=300,
                               encoding="utf-8", errors="replace")
            if r.returncode == 0 and os.path.exists(pdf):
                return pdf, ([ln.split("\t", 2)[1:] for ln in r.stdout.splitlines() if ln.startswith("TOCLINE\t")]
                             if "TOC_UPDATED=" in r.stdout else None)
        except subprocess.TimeoutExpired:
            pass
    tmp = _soffice(src, "pdf", tempfile.mkdtemp(prefix="xufe_pdf_"))
    if not tmp:
        return None, False
    shutil.move(tmp, pdf)
    return pdf, False


def _fill_toc(docx_path, entries):
    """把 LibreOffice 算出的目录条目 [(样式名, "标题\t页码")] 写进 docx 目录域的结果。
    域代码保留，Word 打开时仍可更新。返回是否有改动。"""
    import re
    from docx import Document
    from docx.oxml import OxmlElement
    from xufe_format import W, _find_style, reset_ppr
    rows = []
    for style, text in entries:
        m = re.search(r"(\d)\s*$", style)
        title, _, page = text.rpartition("\t")
        if m and title.strip() and page.strip():
            rows.append((min(int(m.group(1)), 3), title.strip(), page.strip()))
    doc = Document(docx_path)
    paras = list(doc.element.body.iter(W("p")))
    start = next((i for i, p in enumerate(paras)
                  if "TOC" in "".join(x.text or "" for x in p.iter(W("instrText")))), None)
    if start is None or not rows:
        return False
    depth, end = 0, None   # 找与目录域 begin 配对的 end（中间可能嵌套 PAGEREF/HYPERLINK）
    for i in range(start, len(paras)):
        for fc in paras[i].iter(W("fldChar")):
            depth += {"begin": 1, "end": -1}.get(fc.get(W("fldCharType")), 0)
            if depth == 0:
                end = i
                break
        if end is not None:
            break
    if end is None:
        return False
    first = paras[start]
    sid = {}
    for lvl in (1, 2, 3):
        st = _find_style(doc.styles.element, f"toc {lvl}")
        sid[lvl] = st.get(W("styleId")) if st is not None else f"TOC{lvl}"
    old = [(p.find(W("pPr") + "/" + W("pStyle")).get(W("val")) if p.find(W("pPr") + "/" + W("pStyle")) is not None
            else "", txt) for p in paras[start:end + 1] if (txt := "".join(t.text or "" for t in p.iter(W("t"))))]
    keep, sep = [], False   # 第一段保留到 separate 为止（begin + 域代码 + separate）
    for ch in list(first):
        if ch.tag == W("pPr") or not sep:
            keep.append(ch)
        sep = sep or any(fc.get(W("fldCharType")) == "separate" for fc in ch.iter(W("fldChar")))
    for ch in list(first):
        if ch not in keep:
            first.remove(ch)
    end_run = OxmlElement("w:r")
    fc = OxmlElement("w:fldChar")
    fc.set(W("fldCharType"), "end")
    end_run.append(fc)
    for p in paras[start + 1:end + 1]:   # 旧的目录条目段落删掉；带分节符的段落只清空内容
        if p.find(W("pPr") + "/" + W("sectPr")) is None:
            p.getparent().remove(p)
        else:
            for ch in list(p):
                if ch.tag != W("pPr"):
                    p.remove(ch)
    cur = first
    for k, (lvl, title, page) in enumerate(rows):
        if k:
            nxt = OxmlElement("w:p")
            cur.addnext(nxt)
            cur = nxt
        reset_ppr(cur, sid[lvl])
        for piece in (title, None, page):
            r = OxmlElement("w:r")
            if piece is None:
                r.append(OxmlElement("w:tab"))
            else:
                t = OxmlElement("w:t")
                t.text = piece
                r.append(t)
            cur.append(r)
    cur.append(end_run)
    new = [(sid[l], f"{t}{p}") for l, t, p in rows]
    if old[:len(new)] == new and len(old) == len(new):
        return False
    doc.save(docx_path)
    return True


_PAD_MARK = "_XufeOddPad"


def _sect_paras(doc):
    """正文里带分节符的段落（按顺序）。第 k 个就是第 k 节的最后一段。"""
    from xufe_format import W
    return [p for p in doc.element.body.iter(W("p")) if p.find(W("pPr") + "/" + W("sectPr")) is not None]


def _unpad(doc):
    """去掉以前用 --pad-odd 补的空白页（内容增删后重新判断）。返回去掉的个数。"""
    from xufe_format import W, PPR_ORDER, _insert_ordered
    n = 0
    for bm in list(doc.element.body.iter(W("bookmarkStart"))):
        if not (bm.get(W("name")) or "").startswith(_PAD_MARK):
            continue
        p1 = bm.getparent()
        p2 = p1.getnext()
        prev = p1.getprevious()
        sp = p2.find(W("pPr") + "/" + W("sectPr")) if p2 is not None else None
        if sp is None or prev is None or prev.tag != W("p"):
            continue
        ppr = prev.find(W("pPr"))
        if ppr is None:
            from docx.oxml import OxmlElement
            ppr = OxmlElement("w:pPr")
            prev.insert(0, ppr)
        _insert_ordered(ppr, sp, PPR_ORDER)
        p1.getparent().remove(p1)
        p2.getparent().remove(p2)
        n += 1
    return n


def _pad_section(doc, sec_idx):
    """在第 sec_idx 节（0 起）之前补一个空白页：上一节末尾加两段空段落，
    前一段“段前分页”，分节符挪到后一段（只含分节符的段落上的“段前分页”Word 会忽略）。"""
    from docx.oxml import OxmlElement
    from xufe_format import W, PPR_ORDER, _insert_ordered
    holder = _sect_paras(doc)[sec_idx - 1]
    sp = holder.find(W("pPr") + "/" + W("sectPr"))
    sp.getparent().remove(sp)
    p1, p2 = OxmlElement("w:p"), OxmlElement("w:p")
    ppr1 = OxmlElement("w:pPr")
    ppr1.append(OxmlElement("w:pageBreakBefore"))
    p1.append(ppr1)
    used = {int(b.get(W("id"))) for b in doc.element.body.iter(W("bookmarkStart")) if (b.get(W("id")) or "").isdigit()}
    bid = str(max(used | {9000}) + 1)
    bs, be = OxmlElement("w:bookmarkStart"), OxmlElement("w:bookmarkEnd")
    bs.set(W("id"), bid)
    bs.set(W("name"), f"{_PAD_MARK}{bid}")
    be.set(W("id"), bid)
    p1.append(bs)
    p1.append(be)
    ppr2 = OxmlElement("w:pPr")
    _insert_ordered(ppr2, sp, PPR_ORDER)
    p2.append(ppr2)
    holder.addnext(p1)
    p1.addnext(p2)


def _section_heads(doc):
    """目录节、正文节各自第一段有文字的段落（用来在 PDF 里找它们落在第几页）。"""
    from xufe_format import W, norm, para_text
    body = doc.element.body
    sec, firsts, toc_sec = 0, {}, None
    for p in body.iter(W("p")):
        t = norm(para_text(p))
        instr = "".join(x.text or "" for x in p.iter(W("instrText")))
        if toc_sec is None and "TOC" in instr:
            toc_sec = sec
        if t and sec not in firsts:
            firsts[sec] = t
        if p.find(W("pPr") + "/" + W("sectPr")) is not None:
            sec += 1
    if toc_sec is None:
        return {}
    return {"TOC": (toc_sec, firsts.get(toc_sec)), "BODY": (toc_sec + 1, firsts.get(toc_sec + 1))}


def _find_page(pdf, head, after=0):
    """head 作为页首（页眉区以下的前几行）出现的第一个物理页（1 起）；目录条目（带点线/末尾页码）不算。"""
    import re
    from check_format import pdf_pages
    from xufe_format import norm
    key = head[:8]
    d = pdf_pages(pdf) or []
    for k in range(after, len(d)):
        ph, bl = d[k]
        bl = sorted((b for b in bl if ph * 0.05 < b[1] < ph * 0.9),
                    key=lambda b: (round(b[1]), b[0]))
        lines = [norm(x) for b in bl for x in b[4].splitlines() if norm(x)][:4]
        for x in lines:
            if x.startswith(key) and not re.search(r"[\.·…]{4,}|\d+$", x[len(key):] if len(x) > len(key) else ""):
                return k + 1
    return None


def _pad_odd_without_word(docx_path):
    """返回 [(名称, 起始物理页, 是否补过页)]；做不了时返回 None。"""
    from docx import Document
    import importlib.util
    if not any(importlib.util.find_spec(m) for m in ("pymupdf", "fitz", "pypdfium2")):
        print("--pad-odd：PyMuPDF、pypdfium2 都没装（pip install pypdfium2），无法判断页码，本次未补页", file=sys.stderr)
        return None
    if not _soffice_exe():
        print("--pad-odd：本机既没有 Word 也没有 LibreOffice，无法判断目录/正文落在第几页，本次未补页。"
              "请提醒用户打印前自己检查目录、正文是否在奇数页（右手页）。", file=sys.stderr)
        return None
    doc = Document(docx_path)
    if _unpad(doc):
        doc.save(docx_path)
    result, after = [], 0
    tmpdir = tempfile.mkdtemp(prefix="xufe_pad_")
    try:
        for name in ("TOC", "BODY"):
            heads = _section_heads(Document(docx_path))
            if name not in heads or not heads[name][1]:
                continue
            sec_idx, head = heads[name]
            pdf, _ = _lo_pdf(docx_path, os.path.join(tmpdir, f"{name}.pdf"))
            page = _find_page(pdf, head, after) if pdf else None
            if page is None:
                print(f"--pad-odd：在 LibreOffice 排出的 PDF 里没找到{NAMES[name]}的起始页，未处理", file=sys.stderr)
                continue
            padded = False
            if page % 2 == 0:
                doc = Document(docx_path)
                _pad_section(doc, sec_idx)
                doc.save(docx_path)
                pdf, _ = _lo_pdf(docx_path, os.path.join(tmpdir, f"{name}_2.pdf"))
                page = _find_page(pdf, head, after) if pdf else page + 1
                padded = True
            result.append((name, page, padded))
            after = page
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)
    return result


_CONT_MARK = "_XufeContTable"


def _body_tables(doc):
    """与 Word 的 Document.Tables 顺序一致：正文里所有不嵌在别的表格、文本框里的表格（含内容控件里的）。"""
    from xufe_format import W
    skip = {W("tbl"), W("txbxContent")}
    return [t for t in doc.element.body.iter(W("tbl")) if not any(a.tag in skip for a in t.iterancestors())]


def _unsplit_tables(doc):
    """撤掉以前加的“续表”：把续表并回原表（内容增删后要按新版面重新判断）。返回撤掉的个数。"""
    from xufe_format import merge_continued_tables
    return merge_continued_tables(doc.element.body)


def _split_tables(doc, splits):
    """splits: [(第几个顶层表格, 从第几行起到了下一页, Word 数到的行数)]（都从 1 起）。在该行前拆开，
    下半部分重复表头、上方加“续表N”（段前分页，紧跟表格）。返回实际拆开的个数和没法拆的说明。"""
    import copy
    from docx.oxml import OxmlElement
    from xufe_format import (W, CAPTION_RE, _find_style, make_run, norm, para_text, reset_ppr, set_ppr, split_merged_cells)
    tables = _body_tables(doc)
    def rest_of(tbl):
        """上一轮已经拆出去的下半部分：(续表题和单位等段落, 表格)；后面不是续表时返回 None。"""
        cap, els = tbl.getnext(), []
        while cap is not None and cap.tag == W("p") and len(els) < 3:
            els.append(cap)
            cap = cap.getnext()
        if els and cap is not None and cap.tag == W("tbl") and any(
                (b.get(W("name")) or "").startswith(_CONT_MARK) for b in els[0].iter(W("bookmarkStart"))):
            return els, cap
        return None
    st = _find_style(doc.styles.element, "caption")
    cap_style = st.get(W("styleId")) if st is not None else "Caption"
    used = {int(b.get(W("id"))) for b in doc.element.body.iter(W("bookmarkStart")) if (b.get(W("id")) or "").isdigit()}
    names = {b.get(W("name")) for b in doc.element.body.iter(W("bookmarkStart"))}
    done, skipped = 0, []
    for ti, row, nrows in sorted(splits, reverse=True):
        if not 1 <= ti <= len(tables):
            continue
        tbl = tables[ti - 1]
        rows = tbl.findall(W("tr"))
        if len(rows) != nrows or not 1 < row <= len(rows):   # 和 Word 数到的不是同一个表：宁可不拆
            skipped.append(f"第 {ti} 个表格（没能和 Word 里的表格对上）")
            continue
        header = []
        for tr in rows:
            if tr.find(W("trPr") + "/" + W("tblHeader")) is None:
                break
            header.append(tr)
        if not header:
            header = rows[:1]
        k = row - 1
        # 不在纵向合并的单元格中间拆：往上退到一个“合并起点”行
        def continues(tr):
            return any(v.get(W("val")) in (None, "continue") for v in tr.iter(W("vMerge")))
        while k > len(header) and continues(rows[k]):
            k -= 1
        if row - 1 - k > 5 or k <= len(header) < row - 1:     # 合并的一组太长（退回去会空出半页，或一行都不剩）：就在这里拆，续表里把合并的文字再写一遍
            k = row - 1
            split_merged_cells(rows, k)
        # 表题：往上找最近的“表N …”
        num, prev, unit = None, tbl.getprevious(), None
        for _ in range(4):
            if prev is None or prev.tag != W("p"):
                break
            m = CAPTION_RE.match(para_text(prev))
            if m and m.group(2) == "表":
                num = para_text(prev)[:m.start(1)].strip() + "续表" + m.group(3)   # 附录里是“附录1续表1”
                break
            if norm(para_text(prev)):
                if unit is not None or len(norm(para_text(prev))) > 20:
                    break
                unit = prev                # 表题和表格之间的单位行（“万元”“%”）：续表上方也写上
            prev = prev.getprevious()
        if k <= len(header) or num is None:
            skipped.append(f"第 {ti} 个表格" + ("（上方没找到“表N”表题）" if num is None else "（第一页只放得下表头，没法拆）"))
            continue
        t2 = OxmlElement("w:tbl")
        for child in tbl:
            if child.tag in (W("tblPr"), W("tblGrid")):
                t2.append(copy.deepcopy(child))
        for tr in header:
            h = copy.deepcopy(tr)
            trPr = h.find(W("trPr"))
            if trPr is None:
                trPr = OxmlElement("w:trPr")
                h.insert(0, trPr)
            if trPr.find(W("tblHeader")) is None:
                trPr.append(OxmlElement("w:tblHeader"))
            t2.append(h)
        for tr in rows[k:]:
            t2.append(tr)
        later = rest_of(tbl)               # 版面变了、上半部分又跨页：剩下几行和原来的续表并起来，不另成一小段
        if later:
            els, t3 = later
            for tr in t3.findall(W("tr"))[len(header):]:
                t2.append(tr)
            for x in els + [t3]:
                x.getparent().remove(x)
        cap = OxmlElement("w:p")
        reset_ppr(cap, cap_style)
        set_ppr(cap, "keepNext")
        set_ppr(cap, "pageBreakBefore")
        bid = max(used | {9500}) + 1
        used.add(bid)
        bs, be = OxmlElement("w:bookmarkStart"), OxmlElement("w:bookmarkEnd")
        bs.set(W("id"), str(bid))
        while f"{_CONT_MARK}{bid}" in names:   # Word 保存时会重排书签 id，名字要另外保证不重复
            bid += 1
        names.add(f"{_CONT_MARK}{bid}")
        bs.set(W("name"), f"{_CONT_MARK}{bid}")
        be.set(W("id"), str(bid))
        cap.append(bs)
        cap.append(make_run(num))
        cap.append(be)
        tbl.addnext(cap)
        cap.addnext(t2)
        if unit is not None:
            cap.addnext(copy.deepcopy(unit))
        done += 1
    return done, skipped


def _render_pdf(pdf, outdir, pages):
    """PDF → PNG：每 8 页一张拼版 sheet_N.png；--page 指定的页另出大图 page_N.png。"""
    try:
        from PIL import Image
    except ImportError:
        print("未安装 pillow，跳过预览图（python -m pip install pillow；可直接打开 PDF 查看）", file=sys.stderr)
        return []
    try:
        try:
            import pymupdf as fitz   # PyMuPDF 1.24.3 起的写法；旧的 fitz 名字新版会提示弃用
        except ImportError:
            import fitz

        def page_images(dpi, only=None):
            d = fitz.open(pdf)
            for i, pg in enumerate(d, 1):
                if only and i not in only:
                    continue
                pm = pg.get_pixmap(dpi=dpi)
                yield i, Image.frombytes("RGB", (pm.width, pm.height), pm.samples)
    except ImportError:
        try:
            import pypdfium2

            def page_images(dpi, only=None):
                d = pypdfium2.PdfDocument(pdf)
                for i in range(1, len(d) + 1):
                    if only and i not in only:
                        continue
                    yield i, d[i - 1].render(scale=dpi / 72).to_pil().convert("RGB")
        except ImportError:
            print("未安装 PyMuPDF / pypdfium2，跳过预览图（可直接打开 PDF 查看）", file=sys.stderr)
            return []
    os.makedirs(outdir, exist_ok=True)
    made, thumbs = [], [im for _, im in page_images(60)]
    cols = 4
    for s in range(0, len(thumbs), cols * 2):
        chunk = thumbs[s:s + cols * 2]
        w, h = chunk[0].size
        rows = (len(chunk) + cols - 1) // cols
        sheet = Image.new("RGB", (cols * (w + 6), rows * (h + 6)), (120, 120, 120))
        for k, im in enumerate(chunk):
            sheet.paste(im, ((k % cols) * (w + 6) + 3, (k // cols) * (h + 6) + 3))
        path = os.path.join(outdir, f"sheet_{s // (cols * 2) + 1}.png")
        sheet.save(path)
        made.append(f"{path}  （第 {s + 1}-{s + len(chunk)} 页）")
    for i, im in (page_images(110, set(pages)) if pages else ()):
        path = os.path.join(outdir, f"page_{i}.png")
        im.save(path)
        made.append(path)
    return made


def refresh(a):
    from docx import Document
    for path in (a.docx, a.pdf):
        if _deps.busy(path):
            sys.exit(_deps.busy(path))
    doc = Document(a.docx)
    if not a.no_continued and _unsplit_tables(doc):
        doc.save(a.docx)
    out = _run_word(PS_REFRESH, a.docx, a.pdf, pad=a.pad_odd, cont=not a.no_continued)
    cont_total, cont_skipped = 0, []
    padded = [ln for ln in (out or "").splitlines() if ln.startswith(("PADDED=", "TOPBLANK="))]
    for _ in range(8):   # 拆一次可能让下半部分又跨页，反复到没有跨页的表为止
        if out is None or a.no_continued:
            break
        splits = [tuple(int(x) for x in ln.split()[1:4]) for ln in out.splitlines() if ln.startswith("TBLSPLIT ")]
        if not splits:
            break
        doc = Document(a.docx)
        n, skipped = _split_tables(doc, splits)
        cont_skipped += [x for x in skipped if x not in cont_skipped]
        if not n:
            break
        doc.save(a.docx)
        cont_total += n
        out = _run_word(PS_REFRESH, a.docx, a.pdf, pad=a.pad_odd, cont=True)
        padded += [ln for ln in (out or "").splitlines() if ln.startswith(("PADDED=", "TOPBLANK="))]
    if cont_total:
        print(f"有表格跨页：拆开了 {cont_total} 处，下一页加了“续表N”并重复表头")
    for x in cont_skipped:
        print(f"{x}跨页了，但没能自动加续表，请人工处理")
    if out is not None:
        print("已用 Word 更新目录与域。")
        out = "\n".join([ln for ln in out.splitlines() if not ln.startswith(("PADDED=", "TOPBLANK="))] + padded)
        for line in out.splitlines():
            if line.startswith("PAGES="):
                print(f"全文共 {line[6:]} 页")
            elif line.startswith("TOPBLANK="):
                print(f"有 {line[9:]} 处图表正好排到页尾，后面的空行落到了下一页页首：改成同样高的段落间距，页首不再多空一行")
            elif line.startswith("PADDED="):
                print(f"已在{NAMES.get(line[7:], line[7:])}之前补入一个空白页")
            elif line.startswith("START "):
                name, page = line[6:].split("=")
                name = NAMES.get(name, name)
                odd = int(page) % 2 == 1
                print(f"{name}起始于第 {page} 物理页（{'奇数页 ✓' if odd else '偶数页 ✗ 规范要求奇数页，可加 --pad-odd 自动补空白页'}）")
        pdf = a.pdf
    else:
        from docx import Document
        import xufe_format as xf
        doc = Document(a.docx)
        xf.set_update_fields(doc, True)
        doc.save(a.docx)
        tmp = tempfile.mkdtemp(prefix="xufe_lo_")
        pdf = os.path.abspath(a.pdf) if a.pdf else os.path.join(tmp, "final.pdf")
        # 有 LibreOffice 时：按它的排版算出目录页码写进 docx（先写目录，再补奇数页，再按最终版面写一遍页码）
        got, toc = _lo_pdf(a.docx, os.path.join(tmp, "toc.pdf"))
        if toc:
            _fill_toc(a.docx, toc)
        res = _pad_odd_without_word(a.docx) if a.pad_odd else None
        for _ in range(3):
            got, toc = _lo_pdf(a.docx, pdf)
            if not toc or not _fill_toc(a.docx, toc):
                break
        if toc:
            print("没有 Word：已用 LibreOffice 排版算出目录页码并写进 docx（目录域保留，"
                  "Word 打开时若提示更新域，选“是”会按 Word 的排版再刷新一次）。")
        else:
            print("没有 Word，也没有可用的 LibreOffice（UNO）：已在文档中标记“打开时更新域”，但 docx 里的目录还是占位文字，"
                  "必须提醒用户：用 Word 打开时选择“是”更新，或在目录上右键 → 更新域 → 更新整个目录（WPS 同理）。")
        for name, page, padded in res or ():
            if padded:
                print(f"已在{NAMES[name]}之前补入一个空白页")
            print(f"{NAMES[name]}起始于第 {page} 物理页（{'奇数页 ✓' if page % 2 else '偶数页 ✗'}）")
        if res:
            print("以上页码按 LibreOffice 的排版判断（中文字符等宽，与 Word 通常一致）；"
                  "提醒用户打印前在 Word 里翻一下，确认目录、正文都在右手页。")
        if not got:
            pdf = None
            if a.pdf or a.preview:
                print("没有 LibreOffice，无法导出预览 PDF：如实告诉用户没能目检，请对方打开后自己看一遍。")
        elif a.pdf:
            print("已用 LibreOffice 导出 PDF（与 docx 现状一致），仅供目检。")
    if pdf and a.preview:
        for line in _render_pdf(pdf, a.preview, a.page):
            print("预览：" + line)
    return 0


def render(a):
    """只读打开并导出 PDF/预览图，不改动文件——用来看用户原稿长什么样。"""
    pdf = a.pdf or os.path.splitext(a.docx)[0] + ".pdf"
    out = _run_word(PS_RENDER, a.docx, pdf)
    if out is None:
        got, _ = _lo_pdf(a.docx, pdf)
        if not got:
            sys.exit("本机没有可用的 Word 或 LibreOffice，无法渲染。")
    print("已导出：" + pdf)
    if a.preview:
        for line in _render_pdf(pdf, a.preview, a.page):
            print("预览：" + line)
    return 0


def to_docx(a):
    out = a.output or os.path.splitext(a.src)[0] + ".docx"
    if _run_word(PS_CONVERT, a.src, out) is None:
        tmp = _soffice(a.src, "docx", os.path.dirname(os.path.abspath(out)))
        if not tmp:
            sys.exit("本机没有可用的 Word 或 LibreOffice，请让用户在 Word/WPS 里“另存为 .docx”后再试。")
        if os.path.abspath(tmp) != os.path.abspath(out):
            shutil.move(tmp, out)
    print("已转换：" + out)
    return 0


def main():
    for s in (sys.stdout, sys.stderr):
        if hasattr(s, "reconfigure"):
            s.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    r = sub.add_parser("refresh", help="更新目录/域，导出 PDF 与预览图")
    r.add_argument("docx")
    r.add_argument("--pdf")
    r.add_argument("--preview", help="预览图输出目录（需同时给 --pdf）")
    r.add_argument("--pad-odd", action="store_true", help="目录/正文若落在偶数页，在其前补一个空白页")
    r.add_argument("--page", type=int, action="append", default=[], help="另外输出该页的大图，可重复")
    r.add_argument("--no-continued", action="store_true", help="不处理跨页表格（默认：用 Word 时自动拆表加“续表”）")
    r.set_defaults(fn=refresh)
    v = sub.add_parser("render", help="只读渲染为 PDF 与预览图（不改文件）")
    v.add_argument("docx")
    v.add_argument("--pdf")
    v.add_argument("--preview")
    v.add_argument("--page", type=int, action="append", default=[])
    v.set_defaults(fn=render)
    c = sub.add_parser("to-docx", help=".doc/.wps/.rtf → .docx")
    c.add_argument("src")
    c.add_argument("-o", "--output")
    c.set_defaults(fn=to_docx)
    a = ap.parse_args()
    if a.cmd == "refresh" and a.preview and not a.pdf:
        a.pdf = os.path.splitext(a.docx)[0] + ".pdf"
    return a.fn(a)


if __name__ == "__main__":
    sys.exit(main())
