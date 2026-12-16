# -*- coding: utf-8 -*-
"""西财本科毕业论文格式自检：按《撰写规范》逐条核对一份 .docx 的实际格式。

用法：python check_format.py 论文.docx [--pdf 论文.pdf] [--orig 原稿.docx]

- 沿样式继承链（docDefaults → 样式 → 直接格式，含主题字体）算出每段的实际字体、字号、行距、缩进、对齐，
  对照规范检查各部分标题、正文、图表题、三线表、参考文献、页边距、页码、页眉、脚注编号、装订顺序。
- 先文后图、先文后表：每个图N、表N、附录N图/表M 在它前面的正文里按编号提到过（“见下表”不算）；
  参考文献实引：每条文献在正文里都引用过，上角标序号不超过文献条数。
- 代码也按“小四宋体、固定值 20 磅”查（规范：正文、附录内容用小四号宋体），只是不查首行缩进；正文和表格里孤立的正体单个字母（像写成正体的变量）列在“提醒”里。
- 公式里的字母、数字和正文同字体（Times New Roman），π 和转置 T 是正体；图、表和上下文之间空一行；表格、脚注的行距。
- 封面有没有“论文题目：”一行，公式编号有没有靠右，有没有代码按正文排、表格列宽分得不合适。
- 给 --pdf（word_tools.py refresh 导出的）时，再检查每个部分是否另起一页、有没有“错误！未找到引用源”之类的域错误。
- 给 --orig（修正前的原稿）时，检查原稿里的段落文字在成品里是否都还在。

它不复用 xufe_format.py 的任何代码，用来给格式引擎的输出做第二道独立核对；
对没修正过的原稿也能用，但分区靠“摘要”“目录”“参考文献”这类标准标题来认，原稿写法不规范时结果只能作参考。
退出码：没有问题为 0，有问题为 1。
"""
import argparse
import re
import sys
import unicodedata
import zipfile
from collections import Counter
import os

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import _deps  # noqa: E402,F401  工作区里 .xaufe-deps 的依赖

from lxml import etree

NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
      "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
      "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
W = "{%s}" % NS["w"]


def q(tag):
    p, t = tag.split(":")
    return "{%s}%s" % (NS[p], t)


def norm(s):
    return re.sub(r"[\s　 ]+", "", s or "")


class Doc:
    def __init__(self, path):
        z = zipfile.ZipFile(path)
        self.z = z
        self.doc = etree.fromstring(z.read("word/document.xml"))
        self.styles = etree.fromstring(z.read("word/styles.xml"))
        self.body = self.doc.find(W + "body")
        self.sty = {s.get(W + "styleId"): s for s in self.styles.findall(W + "style")}
        self.default_p = next((sid for sid, s in self.sty.items()
                               if s.get(W + "type") == "paragraph" and s.get(W + "default") in ("1", "true")), None)
        dd = self.styles.find(W + "docDefaults")
        self.dd_p = dd.find(W + "pPrDefault/" + W + "pPr") if dd is not None else None
        self.dd_r = dd.find(W + "rPrDefault/" + W + "rPr") if dd is not None else None
        self.theme = {}
        try:
            th = etree.fromstring(z.read("word/theme/theme1.xml"))
            for kind in ("minor", "major"):
                f = th.find(".//" + q("a:%sFont" % kind))
                lat = f.find(q("a:latin")).get("typeface")
                ea = f.find(q("a:ea")).get("typeface") or next(
                    (x.get("typeface") for x in f.findall(q("a:font")) if x.get("script") == "Hans"), "")
                self.theme[kind + "HAnsi"] = lat
                self.theme[kind + "Ascii"] = lat
                self.theme[kind + "EastAsia"] = ea
                self.theme[kind + "Bidi"] = lat
        except KeyError:
            pass

    def chain(self, sid):
        out, seen = [], set()
        while sid in self.sty and sid not in seen:
            seen.add(sid)
            out.append(self.sty[sid])
            b = self.sty[sid].find(W + "basedOn")
            sid = b.get(W + "val") if b is not None else None
        return out[::-1]

    def tbl_borders(self, tbl):
        """表格的实际边框：表格样式（含 basedOn）里的 tblBorders，再被表格自己的 tblBorders 逐边覆盖。"""
        ts = tbl.find(W + "tblPr/" + W + "tblStyle")
        sid = ts.get(W + "val") if ts is not None else next(
            (k for k, s in self.sty.items() if s.get(W + "type") == "table" and s.get(W + "default") in ("1", "true")), None)
        out = {}
        for b in [s.find(W + "tblPr/" + W + "tblBorders") for s in self.chain(sid)] + [tbl.find(W + "tblPr/" + W + "tblBorders")]:
            for e in (b if b is not None else []):
                side = {"start": "left", "end": "right"}.get(etree.QName(e).localname, etree.QName(e).localname)
                out[side] = e
        return out

    def pstyle(self, p):
        ps = p.find(W + "pPr/" + W + "pStyle")
        return ps.get(W + "val") if ps is not None else self.default_p

    def style_name(self, sid):
        s = self.sty.get(sid)
        n = s.find(W + "name") if s is not None else None
        return (n.get(W + "val") if n is not None else sid or "").lower()

    def ppr(self, p):
        """合并 spacing / ind / jc / outlineLvl。"""
        levels = [self.dd_p] + [s.find(W + "pPr") for s in self.chain(self.pstyle(p))] + [p.find(W + "pPr")]
        out = {"spacing": {}, "ind": {}, "jc": None, "outline": None}
        for lv in levels:
            if lv is None:
                continue
            sp = lv.find(W + "spacing")
            if sp is not None:
                out["spacing"].update({k.split("}")[1]: v for k, v in sp.attrib.items()})
            ind = lv.find(W + "ind")
            if ind is not None:
                d = {k.split("}")[1]: v for k, v in ind.attrib.items()}
                if "firstLine" in d and "firstLineChars" not in d:
                    out["ind"].pop("firstLineChars", None)
                if "hanging" in d:
                    out["ind"].pop("firstLine", None)
                    out["ind"].pop("firstLineChars", None)
                out["ind"].update(d)
            jc = lv.find(W + "jc")
            if jc is not None:
                out["jc"] = jc.get(W + "val")
            ol = lv.find(W + "outlineLvl")
            if ol is not None:
                out["outline"] = int(ol.get(W + "val"))
        return out

    def rpr(self, p, r):
        levels = [self.dd_r] + [s.find(W + "rPr") for s in self.chain(self.pstyle(p))]
        rs = r.find(W + "rPr/" + W + "rStyle") if r is not None else None
        if rs is not None:
            levels += [s.find(W + "rPr") for s in self.chain(rs.get(W + "val"))]
        if r is not None:
            levels.append(r.find(W + "rPr"))
        fonts, out = {}, {"sz": None, "b": False, "i": False, "vert": None}
        for lv in levels:
            if lv is None:
                continue
            rf = lv.find(W + "rFonts")
            if rf is not None:
                for a in ("ascii", "hAnsi", "eastAsia", "cs"):
                    th = {"ascii": "asciiTheme", "hAnsi": "hAnsiTheme", "eastAsia": "eastAsiaTheme", "cs": "cstheme"}[a]
                    if rf.get(W + a) is not None:
                        fonts[a] = rf.get(W + a)
                    elif rf.get(W + th) is not None:
                        fonts[a] = self.theme.get(rf.get(W + th), "?theme")
            sz = lv.find(W + "sz")
            if sz is not None:
                out["sz"] = int(sz.get(W + "val")) / 2
            b = lv.find(W + "b")
            if b is not None:
                out["b"] = b.get(W + "val") not in ("0", "false")
            it = lv.find(W + "i")
            if it is not None:
                out["i"] = it.get(W + "val") not in ("0", "false")
            va = lv.find(W + "vertAlign")
            if va is not None:
                out["vert"] = va.get(W + "val")
        out["east"], out["latin"] = fonts.get("eastAsia"), fonts.get("ascii")
        return out


def runs_of(p):
    for el in p.iter(W + "r"):
        anc = el.getparent()
        inside_box = False
        while anc is not None and anc is not p:
            if etree.QName(anc).localname in ("txbxContent", "del"):
                inside_box = True
                break
            anc = anc.getparent()
        if not inside_box:
            yield el


def text_of(p):
    return "".join((t.text or "") if t.tag == W + "t" else " "
                   for r in runs_of(p) for t in r if t.tag in (W + "t", W + "tab"))


CJK = re.compile(r"[一-鿿]")
LAT = re.compile(r"[A-Za-z0-9]")


TITLE_NUM = re.compile(r"^(第[0-9一二三四五六七八九十]{1,3}章|\d{1,2}(?:[.．]\d{1,2}){0,2}[.．、]?)\s*")


def toc_entries(d, items, zones):
    """目录条目：[(标题文字, 页码文字)]。页码是最后一个制表符后面的内容。"""
    out = []
    for (kind, el, t), z in zip(items, zones):
        if z != "toc" or kind != "p" or not d.style_name(d.pstyle(el)).startswith("toc"):
            continue
        tx = "".join((x.text or "") if x.tag == W + "t" else "\t"
                     for r in runs_of(el) for x in r if x.tag in (W + "t", W + "tab")).strip()
        if "\t" not in tx or not norm(tx):
            continue
        head, page = tx.rsplit("\t", 1)
        if norm(page).isdigit():
            out.append((norm(head), norm(page)))
    return out


def same_title(a, b):
    """目录条目和标题是否一致。标题用自动编号时文字里没有编号，所以两边都有编号才比编号。"""
    ma, mb = TITLE_NUM.match(a), TITLE_NUM.match(b)
    if norm(TITLE_NUM.sub("", a)) != norm(TITLE_NUM.sub("", b)):
        return False
    return not (ma and mb) or re.sub(r"[.．、]$", "", ma.group(1)) == re.sub(r"[.．、]$", "", mb.group(1))


SONG, HEI, TNR = "宋体", "黑体", "Times New Roman"


class Checker:
    def __init__(self, d):
        self.d = d
        self.issues = []
        self.notes = []    # 不算错、但必须转告用户的事项
        self.counts = Counter()

    def bad(self, where, msg):
        self.issues.append(f"{where}: {msg}")

    def check_font(self, p, where, east, latin, size, bold=None, allow_bold_runs=False):
        """中文字体、西文字体、字号、加粗：每段每类最多报一次，改一轮就能看到这段的全部字体问题。"""
        seen = set()
        for r in runs_of(p):
            t = "".join(x.text or "" for x in r.findall(W + "t"))
            if not t.strip():
                continue
            f = self.d.rpr(p, r)
            if f["vert"] in ("superscript", "subscript"):   # 上下标（引用序号、脚注号）
                continue
            if "east" not in seen and CJK.search(t) and east and f["east"] != east:
                self.bad(where, f"中文字体 {f['east']}，应为 {east}（“{t[:10]}”）")
                seen.add("east")
            if "latin" not in seen and LAT.search(t) and latin and f["latin"] != latin and not re.search(
                    r"symbol|cambria math", str(f["latin"]), re.I):
                self.bad(where, f"西文字体 {f['latin']}，应为 {latin}（“{t[:10]}”）")
                seen.add("latin")
            if "sz" not in seen and size and f["sz"] != size:
                self.bad(where, f"字号 {f['sz']}，应为 {size}（“{t[:10]}”）")
                seen.add("sz")
            if "b" not in seen and bold is not None and f["b"] != bold and not (allow_bold_runs and f["b"]):
                self.bad(where, f"加粗={f['b']}，应为 {bold}（“{t[:10]}”）")
                seen.add("b")

    def check_para(self, p, where, jc=None, line=None, rule=None, first=None, before_lines=None, after_lines=None):
        pp = self.d.ppr(p)
        if jc and (pp["jc"] or "left") not in ([jc] if isinstance(jc, str) else jc):
            self.bad(where, f"对齐 {pp['jc']}，应为 {jc}")
        sp = pp["spacing"]
        if line is not None:
            got = (int(sp.get("line", 240)), sp.get("lineRule", "auto"))
            want = [(line, r) for r in ([rule] if isinstance(rule, str) else rule)]
            if got not in want:
                self.bad(where, f"行距 {got}，应为 {want}")
        if first is not None:
            ind = pp["ind"]
            chars = ind.get("firstLineChars")
            val = int(chars) / 100 if chars is not None else int(ind.get("firstLine", 0)) / 240
            if abs(val - first) > 0.05 or int(ind.get("left", 0) or 0) != 0 and first == 0:
                self.bad(where, f"首行缩进 {val} 字符，应为 {first}")
        if before_lines is not None and int(sp.get("beforeLines", 0)) != before_lines * 100:
            self.bad(where, f"段前 {sp.get('beforeLines')}，应为 {before_lines} 行")
        if after_lines is not None and int(sp.get("afterLines", 0)) != after_lines * 100:
            self.bad(where, f"段后 {sp.get('afterLines')}，应为 {after_lines} 行")


def pdf_pages(pdf):
    """[(页高, [(x0, y0, x1, y1, 文字), …]), …]，y 从页顶算起。PyMuPDF 或 pypdfium2 有一个即可；都没有返回 None。"""
    try:
        try:
            import pymupdf as fitz   # PyMuPDF 1.24.3 起的写法；旧的 fitz 名字新版会提示弃用
        except ImportError:
            import fitz
        return [(pg.rect.height, [b[:5] for b in pg.get_text("blocks")]) for pg in fitz.open(pdf)]
    except ImportError:
        pass
    try:
        import pypdfium2
    except ImportError:
        return None
    out = []
    for pg in pypdfium2.PdfDocument(pdf):
        h, tp, rows = pg.get_height(), pg.get_textpage(), []
        for i in range(tp.count_rects()):
            l, b, r, t = tp.get_rect(i)
            y0, y1, s = h - t, h - b, tp.get_text_bounded(l, b, r, t)
            row = next((x for x in rows if abs(x[1] + x[3] - y0 - y1) < 6), None)   # 同一行的片段并起来
            if row:
                row[:4] = [min(row[0], l), min(row[1], y0), max(row[2], r), max(row[3], y1)]
                row[4].append((l, s))
            else:
                rows.append([l, y0, r, y1, [(l, s)]])
        out.append((h, [(x0, y0, x1, y1, "".join(s for _, s in sorted(ps))) for x0, y0, x1, y1, ps in rows]))
    return out


def blank(p):
    if not norm(text_of(p)) and p.find(".//" + W + "txbxContent") is not None and not has_pic(p):
        return True
    return not norm(text_of(p)) and p.find(".//" + W + "drawing") is None and p.find(".//" + W + "pict") is None \
        and p.find(".//" + q("m:oMath")) is None and p.find(".//" + W + "object") is None


def eq_layout(tbl):
    """排公式用的表格：不超过 3 行，每行最后一格只有编号（n），其余格没有文字、只有公式、对象或图片。"""
    rows = tbl.findall(W + "tr")
    if not rows or len(rows) > 3:
        return False
    for tr in rows:
        tcs = tr.findall(W + "tc")
        if len(tcs) < 2 or not re.match(r"^\s*[（(](附录\d+[-－])?\d+([.\-－—–]\d+)?[)）]\s*$",
                                         "".join(t.text or "" for t in tcs[-1].iter(W + "t"))):
            return False
        if norm("".join(t.text or "" for tc in tcs[:-1] for t in tc.iter(W + "t"))):
            return False
    return any(tbl.find(".//" + x) is not None for x in (q("m:oMath"), W + "object", W + "pict", W + "drawing"))


def has_pic(p):
    return any(etree.QName(e).localname in ("pic", "imagedata", "chart", "wpc", "wgp", "group")
               for e in p.iter() if isinstance(e.tag, str)) or p.find(".//" + W + "object") is not None


def fig_table(tbl):
    """排图用的表格：修正脚本排的并排图（带标记），或原稿自己用表格并排的图（每段要么只有图片，
    要么只有图题“图N …”，至少一张图、一个图题）。"""
    cap = tbl.find(W + "tblPr/" + W + "tblCaption")
    if cap is not None and cap.get(W + "val") == "XufeFigures":
        return True
    if tbl.find(".//" + W + "tc/" + W + "tbl") is not None:
        return False
    pics = caps = 0
    for p in (p for tc in tbl.iter(W + "tc") for p in tc.findall(W + "p")):
        t = norm(text_of(p))
        if has_pic(p):
            if t:
                return False
            pics += 1
        elif t:
            m = CAPTION.match(t)
            if not m or m.group(3) != "图" or m.group(2):
                return False
            caps += 1
    return pics >= 1 and caps >= 1


MONO = re.compile(r"consolas|courier|menlo|monaco|mono\b|source code|fira code|cascadia|lucida console|"
                  r"inconsolata|等宽", re.I)


def is_code(d, p):
    """代码段落：用“程序代码”样式，或六成以上的文字是等宽字体。"""
    if d.style_name(d.pstyle(p)) == "程序代码":
        return True
    mono = total = 0
    for r in runs_of(p):
        n = len("".join(x.text or "" for x in r.findall(W + "t")).strip())
        if not n:
            continue
        total += n
        if MONO.search(str(d.rpr(p, r)["latin"] or "")):
            mono += n
    return total > 0 and mono >= total * 0.6


# —— 先文后图、先文后表：图N、表N、附录N图/表M 在它前面的正文里按编号提到过 ——
CAPTION = re.compile(r"^(?:附录\s*([0-9A-Za-z一二三四五六七八九十]{1,3})\s*[-－]?\s*)?(续?)(图|表)\s*(\d+)(?![\d.．\-－])")
CITE_LABEL = re.compile(r"(?:附录\s*([0-9A-Za-z一二三四五六七八九十]{1,3})\s*[-－—]?\s*)?(图|表)\s*(\d+)(?![\d.．])")
CITE_MORE = re.compile(r"\s*(以及|、|，|,|和|与|及|或|至|到|~|～|—|–|-)\s*(?:(图|表)\s*)?(\d+)(?![\d.．])")


def figure_table_mentions(text):
    """一段正文里按编号提到的图表：{(附录号或"", "图"/"表", 编号)}。
    “图1、2”“图1和图2”“图1～图3”都认；“图12”不会算成“图1”；“附录1表1”不算正文的“表1”。"""
    out = set()
    for m in CITE_LABEL.finditer(text):
        app, kind, n = m.group(1) or "", m.group(2), int(m.group(3))
        out.add((app, kind, n))
        pos = m.end()
        while True:
            more = CITE_MORE.match(text, pos)
            if not more or more.group(2) and more.group(2) != kind:
                break
            k = int(more.group(3))
            if more.group(1) in ("至", "到", "~", "～", "—", "–", "-") and n < k <= n + 50:
                out.update((app, kind, x) for x in range(n + 1, k + 1))
            else:
                out.add((app, kind, k))
            n, pos = k, more.end()
    return out


def is_unit_line(items, i, n):
    """表题和表格之间的短行：表右上方的单位（“万元”“%”）。"""
    if len(n) > 20 or n.endswith("。"):
        return False
    j, k = i - 1, i + 1
    while j >= 0 and items[j][0] == "p" and not norm(items[j][2]):
        j -= 1
    while k < len(items) and items[k][0] == "p" and not norm(items[k][2]):
        k += 1
    return j >= 0 and k < len(items) and items[k][0] == "tbl" and items[j][0] == "p" \
        and re.match(r"^(附录\w{1,3}[\s\-－]*)?续?表\s*\d+", items[j][2].strip()) is not None


def check_unit_word(c, items, i, n, where):
    """表右上方的单位行不用“单位”二字（规范 2（六）2）d）。"""
    if not re.match(r"^[(（]?单位[:：]", n):
        return
    j = i + 1
    while j < len(items) and items[j][0] == "p" and not norm(items[j][2]):
        j += 1
    if j < len(items) and items[j][0] == "tbl":
        c.bad(where, "表右上方的单位写了“单位”二字：规范要求单位标在表的右上方，不用“单位”二字（直接写“万元”“%”）")


def check_note_word(c, items, i, n, where):
    """表注不出现“附注”“注”字样（规范 2（六）2）f）；对整个表的说明前用“说明”。"""
    if not re.match(r"^(附注|注)\s*[:：\d]", n):
        return
    j = i - 1
    while j >= 0 and (items[j][0] == "p" and (not norm(items[j][2]) or re.match(
            r"^(附注|注[:：\d]|资料来源|数据来源|说明[:：])", norm(items[j][2])))):
        j -= 1
    if j >= 0 and items[j][0] == "tbl":
        c.bad(where, "表注里出现了“注”“附注”字样：规范要求表注不出现“附注”或“注”字样，对整个表的说明前用“说明”")


# —— 参考文献实引：正文里的 [n] 上角标 ——
CITE_NUMS = re.compile(r"[\[［]\s*(\d+(?:\s*[-–~,，、]\s*\d+)*)\s*[\]］]")


# 紧挨着这些字样的方括号是数值区间，不是文献引用（与排版脚本的区间判断一致）
INTERVAL_NEAR = re.compile(r"(区间|范围|∈|∉|取值|属于|[=＝≤≥<>＜＞])\s*(为|是|在|于|[:：])?\s*$")


def cited_numbers(s):
    out = set()
    for m in CITE_NUMS.finditer(s):
        for part in re.split(r"\s*[,，、]\s*", m.group(1)):
            rng = re.fullmatch(r"(\d+)\s*[-–~]\s*(\d+)", part)
            if rng and int(rng.group(1)) <= int(rng.group(2)) <= int(rng.group(1)) + 100:
                out.update(range(int(rng.group(1)), int(rng.group(2)) + 1))   # [2-4]
            else:
                out.update(int(x) for x in re.findall(r"\d+", part))
    return out


# —— 变量斜体：孤立的单个拉丁字母、正体、不在 Word 公式里，多半是写成正体的变量 ——
# 不算变量的：前后紧挨字母数字或连接符（Top-K、t/s、C++）、跟在数字后（5 s、10 m，单位）、
# 括号或引号里单独一个字母（“（s）”单位、“（a）”序号）、序号“a）”、
# 前后是英文单词（“Model S”“A Survey”）、规范规定用正体的 d、e、T，以及常见的类别名、简称
_VAR_JOIN = set("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789_-./\\'’&@#*%^")
_VAR_NOUN_AFTER = re.compile(
    r"^\s?(股|语言|端|站|轮|类|级|型|版|盘|恤|光|射线|线|字|世代|位|档|公司|企业|集团|银行|医院|大学|学院|学校|"
    r"城市|省|市|县|区|镇|村|厂|国|方|组|队|班|卡|证|照|计划|方案|项目|产品|品牌|超|店|社区|小区|楼|栋|座|门|号|"
    r"系列|款|调|族|题|点|岗|部|科|局|股份|单元|区域|地块|(?:表示|为|是|代表)?(?:矩阵)?转置)")   # “T 表示转置”：规范用正体
_VAR_NOUN_BEFORE = re.compile(
    r"(附录|样本|方案|组|类|型|版|款|期|批|厂|题|项|选项|情形|情况|模式|阶段|产品|企业|公司|集团|银行|医院|学校|大学|"
    r"城市|地区|省|市|县|区|村|部门|岗位|用户|客户|人员|同学|学生|老师|教师|先生|女士|小姐|某|维生素|字母|代号|"
    r"编号|等级|级别|评级|血型|型号|档次|区域|片区|楼|座|栋|单元|班|队|"
    r"微分号|微分符号|自然底数|底数|转置|转置符号|虚数单位)\s?$")


def char_flags(d, p):
    """段落逐字：[(字符, 斜体, 上下标, 等宽)]。Word 公式（m:oMath）记成一个占位符，不当字母。"""
    out = []
    m_ns = "{%s}" % NS["m"]
    for el in p.iter(W + "r", m_ns + "oMath"):
        if el.tag == m_ns + "oMath":
            if not any(a.tag == m_ns + "oMath" for a in el.iterancestors()):
                out.append(("∎", False, False, False))
            continue
        if any(etree.QName(a).localname in ("txbxContent", "del", "oMath") for a in el.iterancestors()):
            continue
        f = d.rpr(p, el)
        mono = bool(MONO.search(str(f["latin"] or "")))
        vert = f["vert"] in ("superscript", "subscript")
        for x in el:
            if x.tag == W + "t":
                out += [(ch, f["i"], vert, mono) for ch in (x.text or "")]
            elif x.tag in (W + "tab", W + "br"):
                out.append((" ", False, False, False))
    return out


# —— 像程序代码的行：关键字开头、以 ; { } 结尾、函数调用或赋值，且引号和注释以外没有汉字 ——
_CODE_LINE = re.compile(
    r"^(def |class |import |from \w[\w.]* import |return\b|(if|elif|else|for|while|with|try|except)\b.*:$|"
    r"(public|private|protected|static|void|const|let|var|function)\b|#include|//|/\*|</?\w+[^<>]*>$|[{}()\[\];]+$|"
    r"(SELECT|INSERT INTO|UPDATE|DELETE FROM|CREATE TABLE|FROM|WHERE)\s|"
    r"[A-Za-z_][\w.\[\]]*\s*=\s*.*(\w\(|['\"]|\w\.[a-z_]|[\[{(,]$)|[A-Za-z_]\w*\.[\w.]+\(.*\)$)|[{};]$")


def chinese_outside(t):
    """引号和注释以外有没有汉字。"""
    return bool(re.search(r"[\u3400-\u9fff，。；：]", re.sub(r"'[^']*'|\"[^\"]*\"|(#|//|/\*).*$", "", t.strip())))


def code_line(t):
    s = t.strip()
    return bool(_CODE_LINE.search(s)) and not chinese_outside(s) \
        and not re.search(r"^[\[［]\d+[\]］]|\s[（(](附录\d+-)?\d+[)）]$", s)      # 文献条目、带编号的公式


def cell_lines(tc):
    """单元格里各行的文字：按段落和格内换行拆开。"""
    out = []
    for p in tc.findall(W + "p"):
        line = ""
        for x in p.iter(W + "t", W + "br", W + "tab", q("m:t")):
            if x.tag == W + "br":
                out.append(line)
                line = ""
            else:
                line += x.text or ""
        out.append(line)
    return [x.strip() for x in out]


def rough_width(s, size=10.5):
    """估算一行文字的宽度（缇）：汉字、全角符号 1 字宽，西文按窄、宽、大写、其他四档。"""
    return sum(size * 20 * (1 if unicodedata.east_asian_width(ch) in "WF" else 0.3 if ch in "fijlrt.,:;()[]/ -"
                            else 0.8 if ch in "mwMW%" else 0.68 if ch.isupper() else 0.5) for ch in s)


def narrow_columns(tbl):
    """每个单元格都能排成一行（合起来不超过版心宽 8958 缇），却因为列宽分得不合适折了行：返回折行的单元格文字。"""
    rows = [tr.findall(W + "tc") for tr in tbl.findall(W + "tr")]
    n = len(rows[0]) if rows else 0
    if n < 2 or any(len(r) != n for r in rows) or tbl.find(".//" + W + "gridSpan") is not None:
        return []
    pad, want, hits = 216, [0] * n, []
    for r in rows:
        for k, tc in enumerate(r):
            w = max(map(rough_width, cell_lines(tc)), default=0) + pad
            want[k] = max(want[k], w)
            tcw = tc.find(W + "tcPr/" + W + "tcW")
            if tcw is None or tcw.get(W + "type") not in (None, "dxa") or not int(float(tcw.get(W + "w") or 0)):
                return []
            if w > int(float(tcw.get(W + "w"))) + 60:         # 估宽有误差，差一点点的不算
                hits.append("".join(cell_lines(tc)))
    return hits if sum(want) <= 8958 else []


def formula_faults(d):
    """Word 公式里不合规范的地方：(字母数字不是 Times New Roman 的公式, 该用正体却是斜体的写法, 另设了字号的公式)。
    规范：“公式中的字体字号要与正文中的一致”；“圆周率π、自然底数e、矩阵转置T均应为正体”。"""
    fonts, ital, sizes = [], [], []
    for om in d.body.iter(q("m:oMath")):
        whole = "".join(x.text or "" for x in om.iter(q("m:t")))
        para = next(a for a in om.iterancestors() if a.tag == W + "p")
        bad_font = size = False
        for r in om.iter(q("m:r")):
            t = "".join(x.text or "" for x in r.findall(q("m:t")))
            rp, wr = r.find(q("m:rPr")), r.find(W + "rPr")
            plain = rp is not None and rp.find(q("m:nor")) is not None
            sty = rp.find(q("m:sty")) if rp is not None else None
            if wr is not None and wr.find(W + "sz") is not None and wr.find(W + "sz").get(W + "val") != "24":
                size = True
            if not re.search(r"[A-Za-z0-9\u0370-\u03ff]", t) or rp is not None and rp.find(q("m:scr")) is not None:
                continue
            if not plain or d.rpr(para, r)["latin"] != TNR:     # 不是“普通文本”的，Word 一律用数学字体排
                bad_font = True
            if plain:
                i = wr.find(W + "i") if wr is not None else None
                slanted = i is not None and i.get(W + "val") not in ("0", "false")
            else:
                slanted = sty is None or "i" in (sty.get(q("m:val")) or "i")
            box = r.getparent()
            sup = etree.QName(box).localname == "sup" and etree.QName(box.getparent()).localname in ("sSup", "sSubSup")
            if slanted and ("π" in t or t == "T" and sup and len(box.findall(q("m:r"))) == 1):
                ital.append("π" if "π" in t else "转置 T")
        if bad_font:
            fonts.append(whole)
        if size:
            sizes.append(whole)
    return fonts, ital, sizes


def formula_letters(d):
    """全文 Word 公式里出现过的单个字母。"""
    return {t for r in d.body.iter(q("m:r")) for t in re.findall(
        r"(?<![A-Za-z])[A-Za-z](?![A-Za-z])", "".join(x.text or "" for x in r.findall(q("m:t"))))}


def upright_variables(d, p, letters=()):
    """段落里像变量却是正体的单个字母，返回 [上下文片段]。letters：公式里用到的字母。"""
    chars = char_flags(d, p)
    s = "".join(c[0] for c in chars)
    hits = []
    for k, (ch, ital, vert, mono) in enumerate(chars):
        if not ("A" <= ch <= "Z" or "a" <= ch <= "z") or ital or vert or mono:
            continue
        prev = s[k - 1] if k else ""
        nxt = s[k + 1] if k + 1 < len(s) else ""
        before, after = s[:k], s[k + 1:]
        if prev in _VAR_JOIN or nxt in _VAR_JOIN or after.startswith("++"):   # C++、C#
            continue
        if re.search(r"\d\s?$", before):                                # 5 s、10 m：单位
            continue
        b0 = before.rstrip()[-1:] if before.strip() else ""
        a0 = after.lstrip()[:1]
        if (b0, a0) in (("（", "）"), ("(", ")"), ("[", "]"), ("［", "］"), ("“", "”"), ("‘", "’"), ('"', '"'),
                        ("'", "'"), ("〈", "〉")):
            continue                                                    # （s）（a）“A”[J]
        if a0 in ("）", ")") or not before.strip() and a0 in (".", "．", "、"):
            continue                                                    # 序号 a）、段首的 a.
        if re.search(r"[A-Za-z]{2,}\s$", before) or re.match(r"^\s[A-Za-z]{2,}", after):
            continue                                                    # 英文短语、型号
        index = ch in letters and (ch.islower() or b0 == "第")              # 第 k 类、样本 x：下标、变量
        if not index and (_VAR_NOUN_AFTER.match(after) or _VAR_NOUN_BEFORE.search(before)):
            continue                                                    # A 股、C 语言、样本A、附录A
        hits.append(re.sub(r"\s+", " ", s[max(0, k - 6):k + 7]).strip())
    return hits


def check(path, pdf=None, orig=None):
    d = Doc(path)
    c = Checker(d)
    els = list(d.body)
    items = []   # (kind, el, text)
    for el in els:
        tag = etree.QName(el).localname
        if tag == "p":
            items.append(("p", el, text_of(el)))
        elif tag == "tbl":
            items.append(("tbl", el, ""))
    # —— 分区：按标志性标题 ——
    zone, zones = "front", []

    def is_toc_entry(el):
        sn = d.style_name(d.pstyle(el))
        return sn.startswith("toc") or sn.startswith("目录 ") or el.find(".//" + W + "instrText") is not None \
            and "PAGEREF" in "".join(x.text or "" for x in el.iter(W + "instrText"))

    def is_h1(el, t):
        # 正文第一章：“1 绪论”，也认“第1章 绪论”“第一章”“一、绪论”（自己排的稿子常见，后面会按标题编号报出来）
        s = t.strip()
        return (re.match(r"^1\s*\S", s) or re.match(r"^第\s*[1一]\s*[章部分]", s) or re.match(r"^一\s*[、.．]", s)) \
            and d.ppr(el)["outline"] == 0 and not is_toc_entry(el)
    for kind, el, t in items:
        n = norm(t)
        if kind == "p" and (is_toc_entry(el) or is_code(d, el)):
            pass
        elif kind == "p":
            if n == "摘要":
                zone = "zh"
            elif n.lower() == "abstract":
                zone = "en"
            elif n == "目录":
                zone = "toc"
            elif zone in ("zh", "en", "toc", "front") and is_h1(el, t):
                zone = "body"
            elif n == "参考文献":
                zone = "refs"
            elif re.match(r"^附录[0-9A-Za-z一二三四五六七八九十]{0,3}$", n):
                zone = "appendix"
            elif n == "致谢":
                zone = "ack"
            elif "独创性" in n and "声明" in n:
                zone = "decl"
        zones.append(zone)
    # 声明标题常分两行（“西安财经大学”在上）：上面那行属于声明页，不算封面（论文没有封面时它是第一行）
    first_decl = next((i for i, z in enumerate(zones) if z == "decl"), None)
    if first_decl is not None:
        j = first_decl - 1
        while j >= 0 and items[j][0] == "p" and blank(items[j][1]):
            j -= 1
        if j >= 0 and zones[j] == "front" and items[j][0] == "p" and norm(items[j][2]) == "西安财经大学":
            for x in range(j, first_decl):
                zones[x] = "decl"
    if not any(z == "front" and (kind == "tbl" or not blank(el)) for z, (kind, el, t) in zip(zones, items)):
        c.bad("结构", "缺少封面（规范：封面采用学校统一格式，装订在最前面）")
    seen = []
    for z in zones:
        if not seen or seen[-1] != z:
            seen.append(z)
    want_order = ["front", "decl", "zh", "en", "toc", "body", "refs", "appendix", "ack"]
    ranks = [want_order.index(z) for z in seen]
    if ranks != sorted(ranks) or len(set(seen)) != len(seen):
        c.bad("装订顺序", " → ".join(seen))
    for z, name in (("decl", "独创性及知识产权声明"), ("zh", "中文摘要"), ("en", "英文摘要"), ("toc", "目录"),
                    ("refs", "参考文献"), ("ack", "致谢")):
        if z not in seen:
            c.bad("结构", f"缺少{name}（或没有认出它的标准标题）")

    # —— 页面 / 分节 / 页码 ——
    sects = [s for s in d.body.iter(W + "sectPr")]
    for k, s in enumerate(sects):
        sz, mar = s.find(W + "pgSz"), s.find(W + "pgMar")
        if (int(sz.get(W + "w")), int(sz.get(W + "h"))) != (11906, 16838) or sz.get(W + "orient") == "landscape":
            c.bad(f"第{k + 1}节", f"纸张 {sz.get(W + 'w')}x{sz.get(W + 'h')}，应为 A4 纵向")
        got = tuple(int(mar.get(W + a)) for a in ("top", "bottom", "left", "right"))
        if any(abs(g - w) > 10 for g, w in zip(got, (1440, 1440, 1701, 1247))):
            c.bad(f"第{k + 1}节", f"页边距 {got}（twips），应为 上下2.54 左3 右2.2cm")
        for ref in s.findall(W + "headerReference"):
            c.bad(f"第{k + 1}节", "有页眉（规范：无须加页眉）")
        fp = s.find(W + "footnotePr/" + W + "numFmt")
        if fp is None or fp.get(W + "val") != "decimalEnclosedCircleChinese":
            c.bad(f"第{k + 1}节", "脚注编号格式不是 ①②③")
    sec_of, k = [], 0
    for kind, el, t in items:
        sec_of.append(k)
        if kind == "p" and el.find(W + "pPr/" + W + "sectPr") is not None:
            k += 1
    rels = {r.get("Id"): r.get("Target") for r in etree.fromstring(d.z.read("word/_rels/document.xml.rels"))}

    def sec_fmt(zone_name):
        idx = next((i for i, z in enumerate(zones) if z == zone_name), None)
        if idx is None:
            return None
        s = sects[sec_of[idx]]
        pn = s.find(W + "pgNumType")
        foot = s.find(W + "footerReference")
        has_page = False
        if foot is not None:
            fx = d.z.read("word/" + rels[foot.get(q("r:id"))]).decode("utf8")
            has_page = "PAGE" in fx
        return (pn.get(W + "fmt", "decimal") if pn is not None else None,
                pn.get(W + "start") if pn is not None else None, has_page)
    exp = {"zh": ("upperRoman", "lowerRoman"), "toc": ("decimal",), "body": ("decimal",)}
    for z, fmts in exp.items():
        r = sec_fmt(z)
        if r is None:
            continue
        if r[0] not in fmts or (z in ("toc", "body") and r[1] != "1") or not r[2]:
            c.bad(f"页码[{z}]", f"格式={r[0]} 起始={r[1]} 页脚有PAGE={r[2]}")
    r = sec_fmt("en")
    if r and sec_fmt("zh") and sects[sec_of[zones.index("en")]] is not sects[sec_of[zones.index("zh")]] and r[1] == "1":
        c.bad("页码[en]", "英文摘要页码应与中文摘要连续")
    r = sec_fmt("front")
    if r and r[0] is not None and "zh" in zones and sects[sec_of[zones.index("front")]] is not sects[sec_of[zones.index("zh")]]:
        c.bad("页码[封面]", "封面/声明不应有页码")

    # —— 封面：题目三号黑体加粗；副标题四号黑体；姓名、学号、专业、班级、指导教师三号宋体 ——
    want = {"title": (HEI, 16, True), "sub": (HEI, 14, False), "info": (SONG, 16, None)}
    in_title, cover_parts = False, set()
    for i, (kind, el, t) in enumerate(items):
        if zones[i] != "front":
            break
        for tr in (el.findall(W + "tr") if kind == "tbl" else [None]):
            cells = [[el]] if tr is None else [tc.findall(".//" + W + "p") for tc in tr.findall(W + "tc")]
            label = norm("".join(text_of(p) for p in cells[0]))
            last = norm("".join(text_of(p) for p in cells[-1]))
            if not label and not last:
                continue
            if last.startswith("——"):
                part = "sub"
            elif re.match(r"^(论文)?题目[:：]", label) or in_title and not label:
                part = "title"
            elif re.match(r"^(学生姓名|姓名|学号|专业|班级|指导教师)[:：]", label):
                part = "info"
            else:
                in_title = False
                continue
            in_title = part == "title"
            cover_parts.add(part)
            east, size, bold = want[part]
            for ps in cells:
                for p in ps:
                    if norm(text_of(p)):
                        c.check_font(p, f"[封面]“{norm(text_of(p))[:12]}”", east, None, size, bold)

    if "info" in cover_parts and "title" not in cover_parts:
        c.bad("封面", "没有“论文题目：”一行（学校封皮模板有这一项）：封面多半没换成模板版式。"
                    "修正时用 --set 编号=cover_title 指定题目那一行后重跑")

    # —— 逐段 ——
    ref_n = 0
    narrow_tbl = []                  # 列宽分得不合适的表格
    code_like = []                   # 像代码却按正文排的段落：(下标, 文字)
    code_bad = []                    # 字体、字号、行距不对的代码段落：(文字, 问题)
    tbl_line = []                    # 行距不是固定值 20 磅的表格

    def check_code(p):
        c.counts["代码段"] += 1
        s = Checker(d)
        s.check_font(p, "", SONG, SONG, 12)
        s.check_para(p, "", jc=["left", "both"], line=400, rule="exact")
        if s.issues:
            code_bad.append((text_of(p).strip(), s.issues[0].lstrip(": ")))
    pic_eq = []     # 公式是图片的公式表格
    for i, (kind, el, t) in enumerate(items):
        z = zones[i]
        n = norm(t)
        where = f"[{z}]“{n[:14]}”"
        if kind == "tbl":
            cap = el.find(W + "tblPr/" + W + "tblCaption")
            if cap is not None and cap.get(W + "val") == "XufeEquation" or (
                    el.find(".//" + q("m:oMath")) is not None and len(el.findall(W + "tr")) <= 3) or eq_layout(el):
                c.counts["公式"] += len(el.findall(W + "tr"))
                if el.find(".//" + q("m:oMath")) is None and el.find(".//" + W + "object") is None:
                    pic_eq.append("".join(x.text or "" for x in el.findall(W + "tr")[0].findall(W + "tc")[-1].iter(W + "t")).strip())
                if z in ("body", "appendix"):
                    for tr in el.findall(W + "tr"):
                        lt = "".join(t.text or "" for t in tr.iter(W + "t"))
                        if z == "body" and re.search(r"[（(]\d+[.\-－—–]\d+[)）]\s*$", lt):
                            c.bad(where + "公式", f"编号“{lt.strip()[-8:]}”是分章编号：规范要求全文顺序编号（1）（2）…")
                        elif not re.search(r"[（(](附录\d+-)?\d+[)）]", lt):
                            c.bad(where + "公式", "没有编号（规范：公式按全文顺序编号（1）（2）…，放在右边行末）")
                continue
            if fig_table(el):   # 并排的图（各自有图题）
                paras = [p for tc in el.iter(W + "tc") for p in tc.findall(W + "p")]
                c.counts["图片"] += sum(1 for p in paras if has_pic(p))
                wide = max([sum(int(e.get("cx", 0)) for e in tr.iter(q("wp:extent")))
                            for tr in el.findall(W + "tr")] or [0]) / 360000   # 同一行里的图合起来的宽度
                if wide > 15.8 + 0.05:
                    c.bad(where + "并排图", f"并排的图合起来宽 {wide:.1f}cm，超出版心宽 15.8cm")
                for p in paras:
                    if not has_pic(p) and norm(text_of(p)):
                        c.counts["图题"] += 1
                        c.check_font(p, f"[{z}]“{norm(text_of(p))[:14]}”", HEI, TNR, 10.5)
                        c.check_para(p, f"[{z}]“{norm(text_of(p))[:14]}”", jc="center")
                continue
            c.counts["表格"] += 1
            cps = [p for p in el.iter(W + "p") if norm(text_of(p))]
            if z in ("front", "decl"):
                continue
            if cps and sum(is_code(d, p) for p in cps) >= len(cps) * 0.6:     # 排在表格里的代码
                for p in cps:
                    check_code(p)
                continue
            for p in cps:
                sp = d.ppr(p)["spacing"]
                got = (int(sp.get("line", 240)), sp.get("lineRule", "auto"))
                tall = p.find(".//" + q("m:oMath")) is not None or has_pic(p)
                if got != (400, "exact") and not (tall and got[1] != "exact"):
                    tbl_line.append((i, norm(text_of(p))[:10], got))
                    break
            if el.find(".//" + q("m:oMath")) is not None \
                    or el.find(".//" + W + "drawing") is not None:
                continue
            j = i - 1
            while j >= 0 and items[j][0] == "p" and blank(items[j][1]):
                j -= 1
            pt = norm(items[j][2]) if j >= 0 else ""
            narrow = narrow_columns(el)
            if narrow:
                narrow_tbl.append(f"{(re.match(r'^(附录[0-9A-Za-z]{1,3})?续?表[0-9]+', pt) or ['有一个表'])[0]}（“{norm(narrow[0])[:10]}”等 {len(narrow)} 格）")
            tb = d.tbl_borders(el)    # 表格样式里的边框也算（学生常自建“三线表”样式）
            rows = el.findall(W + "tr")
            def cell_side(tr, side):   # 逐格设的边框（第一行的上线、最后一行的下线）
                e = tr.find(W + "tc/" + W + "tcPr/" + W + "tcBorders/" + W + side) if tr is not None else None
                return e if e is not None else tb.get(side)
            top, bot = cell_side(rows[0] if rows else None, "top"), cell_side(rows[-1] if rows else None, "bottom")
            on = lambda e: e is not None and e.get(W + "val") not in ("none", "nil")
            if not on(top) and not on(bot):
                c.bad(where + "表格", "没有上下边线（规范：一律用三线表）")
                continue
            if not on(top) or top.get(W + "sz") != "12" or not on(bot) or bot.get(W + "sz") != "12":
                c.bad(where + "表格", "上下线不是 1.5 磅")
            for side in ("left", "right", "insideV", "insideH"):
                if on(tb.get(side)):
                    c.bad(where + "表格", f"{side} 有线")
            if len(rows) > 1:
                hb = rows[0].find(".//" + W + "tcBorders/" + W + "bottom")
                if hb is None or hb.get(W + "sz") != "2":
                    c.bad(where + "表格", "表头下线不是 0.25 磅")
            if z == "body" and not re.match(r"^续?表\s*\d", pt) and not (j >= 1 and re.match(r"^续?表\d", norm(items[j - 1][2]))):
                c.bad(where + "表格", f"上方不是表题（上一段：“{pt[:12]}”）")
            continue
        if blank(el):
            continue
        sname = d.style_name(d.pstyle(el))
        if is_code(d, el):
            check_code(el)
            continue
        if z in ("body", "appendix") and el.find(".//" + q("m:oMath")) is None and el.find(".//" + W + "object") is None \
                and re.match(r"^[^一-鿿]*[=＝<>≤≥][^一-鿿]*[（(](附录\d+-)?\d+([.\-－]\d+)?[)）]$", t.strip()):
            c.bad(where, "公式是纯文字：应使用 Word 公式（插入 → 公式），居中、编号（n）靠右")
        if z in ("body", "appendix") and not any(r.find(W + "tab") is not None for r in runs_of(el)) \
                and re.fullmatch(r"[（(](附录\d+[-－])?\d+([.\-－]\d+)?[)）]", n) \
                and (el.find(".//" + q("m:oMath")) is not None or el.find(".//" + W + "object") is not None):
            c.bad(where, f"公式的编号 {n} 和公式挤在一起，没有靠右（规范：公式居中，编号放在右边行末）")
        if z in ("body", "appendix") and code_line(t):
            code_like.append((i, t.strip()))
        if re.search(r"code|代码|source|verbatim|公式|equation", sname):
            continue
        if z in ("zh", "en") and re.match(r"^(学生|指导|导师|专业|学院|姓名|班级|学号|author|tutor|student|adviser|"
                                         r"advisor|supervisor|major)", n, re.I):
            c.counts["摘要页附加信息行(跳过)"] += 1
            continue
        if z == "zh" and any(norm(x[2]).lower() == "abstract" for x in items[i + 1:i + 9]) \
                and re.match(r"^[A-Za-z]", n):
            z = "en"   # 英文题目在“Abstract”之上，归英文摘要页
        if z == "zh":
            if n == "摘要":
                if t.strip() != "摘　要":
                    c.bad(where, f"应写作“摘　要”（字间一个全角空格），实际 {t!r}")
                c.check_font(el, where, HEI, None, 16, bold=False)
                c.check_para(el, where, jc="center", line=240, rule="auto")
            elif re.match(r"^关键[词字][:：]", n):
                c.counts["中文关键词"] += 1
                runs = [r for r in runs_of(el) if "".join(x.text or "" for x in r.findall(W + "t")).strip()]
                if not d.rpr(el, runs[0])["b"]:
                    c.bad(where, "“关键词”标签未加粗")
                body = t.split("：", 1)[-1]
                if re.search(r"[,，、]", body) or re.search(r"[；;。.]\s*$", body):
                    c.bad(where, "关键词应以分号分隔、末尾不加标点")
                c.check_font(el, where, SONG, None, 12, allow_bold_runs=True)
            elif c.counts["中文题目"] == 0 and i + 1 < len(items) and any(
                    norm(x[2]) == "摘要" for x in items[i + 1:i + 4]):
                c.counts["中文题目"] += 1
                c.check_font(el, where, HEI, None, 16, bold=True)
                c.check_para(el, where, jc="center", line=400, rule=["exact", "atLeast"])
            elif not n.startswith("——"):
                c.check_font(el, where, SONG, TNR, 12, allow_bold_runs=True)
                c.check_para(el, where, line=400, rule=["exact", "atLeast"])
        elif z == "en":
            if n.lower() == "abstract":
                c.check_font(el, where, None, TNR, 16, bold=False)
                c.check_para(el, where, jc="center")
            elif re.match(r"^keywords?:", n, re.I):
                c.counts["英文关键词"] += 1
                if not t.startswith("Key Words:"):
                    c.bad(where, f"应以“Key Words:”开头，实际 {t[:12]!r}")
                runs = [r for r in runs_of(el) if "".join(x.text or "" for x in r.findall(W + "t")).strip()]
                if not d.rpr(el, runs[0])["b"]:
                    c.bad(where, "“Key Words”未加粗")
                if re.search(r"[;；，]", t) or re.search(r"[,.;]\s*$", t):
                    c.bad(where, "英文关键词应以逗号分隔、末尾不加标点")
            elif i + 1 < len(items) and any(norm(x[2]).lower() == "abstract" for x in items[i + 1:i + 9]):
                if not re.match(r"^(author|tutor|student|adviser)", n, re.I):
                    c.check_font(el, where, None, TNR, 16, bold=True)
                    c.check_para(el, where, jc="center", line=400, rule=["exact", "atLeast"])
            else:
                c.check_font(el, where, None, TNR, 12, allow_bold_runs=True)
                c.check_para(el, where, line=400, rule=["exact", "atLeast"])
        elif z == "toc":
            if n == "目录":
                if t.strip() != "目　　录":
                    c.bad(where, f"应写作“目　　录”（两字间两个全角空格），实际 {t!r}")
                c.check_font(el, where, HEI, None, 16)
                c.check_para(el, where, jc="center", line=400, rule="exact", before_lines=1, after_lines=1)
            elif "TOC" in "".join(x.text or "" for x in el.iter(W + "instrText")):
                c.counts["目录域"] += 1
        elif z == "body":
            if sname.startswith("heading") or re.match(r"^\d{1,2}(\.\d{1,2}){0,2} \S", t) and len(n) <= 50 \
                    and d.ppr(el)["outline"] is not None:
                lv = len(re.match(r"^(\d{1,2}(?:\.\d{1,2}){0,2})", t.strip()).group(1).split(".")) \
                    if re.match(r"^\d", t.strip()) else None
                c.counts[f"h{lv}"] += 1
                if lv == 1:
                    c.check_font(el, where, HEI, HEI, 15, bold=False)   # 规范：一级标题“黑体”，编号数字也是黑体
                    c.check_para(el, where, jc=["left", "both"], line=600, rule="auto", first=0)
                elif lv == 2:
                    c.check_font(el, where, HEI, HEI, 14, bold=False)
                    c.check_para(el, where, jc=["left", "both"], line=480, rule="auto", first=0)
                elif lv == 3:
                    c.check_font(el, where, SONG, TNR, 12, bold=True)
                    c.check_para(el, where, jc=["left", "both"], line=360, rule="auto", first=0)
                else:
                    c.bad(where, "标题编号不是 1 / 1.1 / 1.1.1 形式")
            elif re.match(r"^(附录\w{1,3}[\s\-－]*)?续?图\s*\d+([.\-－]\d+)?", t.strip()) and ("caption" in sname or "题注" in sname or len(n) <= 60 and not n.endswith("。")):
                c.counts["图题"] += 1
                if re.fullmatch(r"(附录\w{1,3}[\s\-－]*)?图\s*\d+([.\-－]\d+)?", t.strip()):
                    c.bad(where, "图题只有编号，没有题目（规范：图题与图序在图下方）")
                if re.match(r"^续?[图表]\s*\d+[.\-－]\d", t.strip()):
                    c.bad(where, "图表应全文顺序编号（图1、表1…），不用分章编号")
                c.check_font(el, where, HEI, TNR, 10.5)
                c.check_para(el, where, jc="center")
                j = i - 1
                while j >= 0 and items[j][0] == "p" and (blank(items[j][1]) or re.match(
                        r"^([(（][a-z]|注[:：]|资料来源|数据来源|说明)", norm(items[j][2]))):
                    j -= 1
                if j >= 0 and items[j][0] == "p" and not has_pic(items[j][1]) and items[j][0] != "tbl":
                    c.bad(where, "图题上方不是图片")
            elif re.match(r"^(附录\w{1,3}[\s\-－]*)?续?表\s*\d+([.\-－]\d+)?", t.strip()) and ("caption" in sname or "题注" in sname or len(n) <= 60 and not n.endswith("。")):
                c.counts["表题"] += 1
                if re.fullmatch(r"(附录\w{1,3}[\s\-－]*)?表\s*\d+([.\-－]\d+)?", t.strip()):
                    c.bad(where, "表题只有编号，没有题目（规范：表题与表序在表上方）")
                if re.match(r"^续?[图表]\s*\d+[.\-－]\d", t.strip()):
                    c.bad(where, "图表应全文顺序编号（图1、表1…），不用分章编号")
                c.check_font(el, where, HEI, TNR, 10.5)
                c.check_para(el, where, jc="center")
            elif has_pic(el) and len(n) <= 6:
                c.counts["图片"] += 1
                pp = d.ppr(el)["spacing"]
                if pp.get("lineRule") == "exact":
                    c.bad(where, "图片段落是固定行距，图片会被裁切")
                wide = max((int(e.get("cx", 0)) for e in el.iter(q("wp:extent"))), default=0) / 360000
                if wide > 15.8 + 0.05:      # 版心宽 = 21 − 3 − 2.2 = 15.8cm
                    c.bad(where, f"图片宽 {wide:.1f}cm，超出版心宽 15.8cm（会伸进页边距）")
            elif el.find(".//" + q("m:oMathPara")) is not None:
                c.counts["公式"] += 1
            elif is_unit_line(items, i, n):
                c.counts["表单位"] += 1        # 规范：单位标注在表的右上方，不用“单位”二字
                c.check_font(el, where, SONG, None, None)
                c.check_para(el, where, jc="right")
                check_unit_word(c, items, i, n, where)
            elif re.match(r"^(附注[:：]|注[:：\d]|资料来源|数据来源|说明[:：]|单位[:：])", n) or re.match(r"^[(（][a-z][)）]", n):
                if not re.match(r"^[(（][a-z][)）]", n):   # 子图题规范未规定字体，跟随图题即可
                    c.check_font(el, where, SONG, None, None)
                check_note_word(c, items, i, n, where)
                check_unit_word(c, items, i, n, where)
            else:
                c.counts["正文段"] += 1
                c.check_font(el, where, SONG, TNR, 12, allow_bold_runs=True)
                has_math = el.find(".//" + q("m:oMath")) is not None or el.find(".//" + W + "object") is not None \
                    or el.find(".//" + W + "pict") is not None
                c.check_para(el, where, jc="both", line=400, rule=["exact", "atLeast"] if has_math else "exact",
                             first=None if el.find(W + "pPr/" + W + "numPr") is not None else 2)
        elif z == "refs":
            if n == "参考文献":
                c.check_font(el, where, HEI, None, 16)
                c.check_para(el, where, jc="center", line=400, rule=["exact", "atLeast"])
            else:
                m = re.match(r"^\[(\d+)\]", t)
                if not m and not re.search(r"\[(M|C|G|N|J|D|R|S|P|A|Z|DB|CP|EB)(/OL)?\]", t):
                    continue   # 夹在文献列表里的说明文字
                ref_n += 1
                if not m or int(m.group(1)) != ref_n:
                    c.bad(where, f"参考文献序号应为 [{ref_n}]，实际 {t[:6]!r}")
                c.check_font(el, where, SONG, TNR, 10.5)
                c.check_para(el, where, line=400, rule="exact")
        elif z == "ack":
            if n == "致谢":
                if t.strip() != "致　谢":
                    c.bad(where, f"应写作“致　谢”，实际 {t!r}")
                c.check_font(el, where, HEI, None, 16)
                c.check_para(el, where, jc="center", line=400, rule=["exact", "atLeast"])
            else:
                c.check_font(el, where, SONG, TNR, 12, allow_bold_runs=True)
                c.check_para(el, where, line=400, rule=["exact", "atLeast"], first=2)
        elif z == "appendix":
            j = i - 1
            while j >= 0 and items[j][0] == "p" and blank(items[j][1]):
                j -= 1
            if re.match(r"^附录[0-9A-Za-z一二三四五六七八九十]{0,3}$", n):
                c.counts["附录"] += 1
                c.check_font(el, where, HEI, None, 16)
                c.check_para(el, where, jc=["left", "both"], line=400, rule=["exact", "atLeast"])
                k = i + 1
                while k < len(items) and items[k][0] == "p" and blank(items[k][1]):
                    k += 1
                nt = norm(items[k][2]) if k < len(items) and items[k][0] == "p" else ""
                if not nt or len(nt) > 40 or nt.endswith(("。", "：", ":")) \
                        or re.match(r"^附录[0-9A-Za-z一二三四五六七八九十]{0,3}$", nt):
                    c.bad(where, "下一行没有附录标题（规范：“附录”二字下一行为附录标题，三号黑体）")
            elif j >= 0 and items[j][0] == "p" and re.match(r"^附录[0-9A-Za-z一二三四五六七八九十]{0,3}$", norm(items[j][2])) \
                    and len(n) <= 40 and not n.endswith(("。", "：", ":")):
                c.counts["附录标题"] += 1      # 规范：附录标题用三号黑体
                c.check_font(el, where, HEI, None, 16)
            elif re.match(r"^附录\w{1,3}[\s\-－]*续?[图表]\s*\d+", t.strip()) and (
                    "caption" in sname or "题注" in sname or len(n) <= 60 and not n.endswith("。")):
                c.counts["附录图题" if re.match(r"^附录\w{1,3}[\s\-－]*续?图", t.strip()) else "附录表题"] += 1
                if re.fullmatch(r"附录[0-9A-Za-z一二三四五六七八九十]{1,3}[\s\-－]*[图表]\s*\d+", t.strip()):
                    c.bad(where, "图表题只有编号，没有题目")
                c.check_font(el, where, HEI, TNR, 10.5)   # 附录图表题同正文：五号黑体居中
                c.check_para(el, where, jc="center")
            elif is_unit_line(items, i, n):
                c.counts["表单位"] += 1
                c.check_font(el, where, SONG, None, None)
                c.check_para(el, where, jc="right")
                check_unit_word(c, items, i, n, where)
            elif re.match(r"^(附注[:：]|注[:：\d]|资料来源|数据来源|说明[:：])", n):
                c.check_font(el, where, SONG, None, None)
                check_note_word(c, items, i, n, where)
        elif z == "decl" and "独创性" in n:
            c.check_font(el, where, SONG, None, 22, bold=True)
            c.check_para(el, where, jc="center")
    if code_bad:
        c.bad("程序代码", f"有 {len(code_bad)} 行格式不对，从“{code_bad[0][0][:24]}”开始：{code_bad[0][1]}"
                      "（规范：正文、附录内容用小四号宋体，行距固定值 20 磅）")
    if tbl_line:
        c.bad("表格行距", f"有 {len(tbl_line)} 个表格的行距不是固定值 20 磅，如“{tbl_line[0][1]}”{tbl_line[0][2]}"
                      "（规范“页面设置”：行距为固定值20磅）")
    fonts, ital, sizes = formula_faults(d)
    if fonts:
        c.bad("公式字体", f"有 {len(fonts)} 个公式的字母、数字不是 Times New Roman，如“{fonts[0][:20]}”"
                      "（规范：公式中的字体字号要与正文中的一致）")
    if sizes:
        c.bad("公式字号", f"有 {len(sizes)} 个公式另设了字号，如“{sizes[0][:20]}”（规范：公式中的字体字号要与正文中的一致）")
    if ital:
        c.bad("公式", f"{'、'.join(dict.fromkeys(ital))}是斜体（规范：微分号d、圆周率π、自然底数e、矩阵转置T均应为正体）")
    # —— 先文后图表、参考文献实引、变量斜体（正文和附录） ——
    mentions, captions = [], []                 # (下标, 这段按编号提到的图表)；(下标, 图表题的编号)
    cited, cited_sup, var_hits, plain_cites = set(), set(), [], []
    letters = formula_letters(d)
    first_order = []      # 上角标引用里各序号第一次出现的先后
    for i, (kind, el, t) in enumerate(items):
        z = zones[i]
        if z not in ("body", "appendix"):
            continue
        if kind == "tbl":
            cap = el.find(W + "tblPr/" + W + "tblCaption")
            if cap is not None and cap.get(W + "val") == "XufeEquation" or (
                    el.find(".//" + q("m:oMath")) is not None and len(el.findall(W + "tr")) <= 3):
                continue
            paras = [p for p in el.iter(W + "p") if not is_code(d, p)]
        else:
            paras = [el] if not blank(el) and not is_code(d, el) else []
        for p in paras:
            pt = text_of(p)
            flags = char_flags(d, p)
            cited |= cited_numbers(pt)
            sup_text = "".join(ch if vert else " " for ch, _, vert, _ in flags)
            cited_sup |= cited_numbers(sup_text)
            for m in CITE_NUMS.finditer(sup_text):
                first_order += [k for k in sorted(cited_numbers(m.group(0))) if k not in first_order]
            fs = "".join(ch for ch, _, _, _ in flags)
            for m in CITE_NUMS.finditer(fs):     # 像引用却不是上角标的 [n]（数值区间除外）
                if not any(flags[k][2] for k in range(m.start(), m.end())) \
                        and not INTERVAL_NEAR.search(fs[max(0, m.start() - 8):m.start()]):
                    plain_cites.append((cited_numbers(m.group(0)), fs[max(0, m.start() - 12):m.end()]))
            sname = d.style_name(d.pstyle(p))
            fig_tbl = kind == "tbl" and fig_table(el)
            cm = CAPTION.match(pt.strip()) if kind == "p" or fig_tbl else None
            if cm and ("caption" in sname or "题注" in sname or len(norm(pt)) <= 60 and not norm(pt).endswith("。")):
                if not cm.group(2):         # 续表沿用原表的编号
                    captions.append((i, (cm.group(1) or "", cm.group(3), int(cm.group(4)))))
                continue                    # 图表题自己不算引用
            mentions.append((i, figure_table_mentions(pt)))
            if kind == "tbl" or (d.ppr(p)["outline"] is None and not sname.startswith("heading")):
                var_hits += upright_variables(d, p, letters)
    for cap_i, (app, kind, num) in captions:
        label = f"附录{app}{kind}{num}" if app else f"{kind}{num}"
        if any((app, kind, num) in got for i, got in mentions if i < cap_i):
            continue
        where = f"[{zones[cap_i]}]“{norm(items[cap_i][2])[:14]}”"
        if any((app, kind, num) in got for i, got in mentions if i > cap_i):
            c.bad(where, f"正文在{kind}后面才提到“{label}”：规范要求先文后{kind}，引{kind}用语（如“×××见{label}”）"
                         f"要在{kind}之前")
        else:
            c.bad(where, f"正文里没有按编号提到“{label}”：规范要求先文后{kind}，{kind}前要有“×××见{label}”"
                         f"这样的引{kind}用语（“见下{kind}”“见附{kind}”不算）")
    # 用图、用表交待：图表之后、下一个标题之前，正文里要再按编号提到它（“从图1可见……”“由表2可见……”）
    heads = [i for i, (kind, el, t) in enumerate(items)
             if kind == "p" and zones[i] in ("body", "appendix") and not blank(el)
             and (d.ppr(el)["outline"] is not None or d.style_name(d.pstyle(el)).startswith("heading"))]
    no_follow = []
    for cap_i, (app, kind, num) in captions:
        end = next((h for h in heads if h > cap_i), len(items))
        if not any((app, kind, num) in got for i, got in mentions if cap_i < i < end):
            no_follow.append(f"附录{app}{kind}{num}" if app else f"{kind}{num}")
    if no_follow:
        c.notes.append(f"有 {len(no_follow)} 个图表后面（到下一个标题之前）没有再按编号提到它：{'、'.join(no_follow[:12])}"
                       f"{'…' if len(no_follow) > 12 else ''}。规范要求图表要有“用图交待”“用表交待”"
                       "（如“从图1可见……”“由表2可见……”，写在图表之后），请在图表后补一两句对它的分析")
    if ref_n:
        missing = [k for k in range(1, ref_n + 1) if k not in cited]
        if missing:
            c.bad("参考文献", f"{'、'.join(f'[{k}]' for k in missing[:12])}{'…' if len(missing) > 12 else ''} "
                          "在正文中没有引用（规范：参考文献采用实引方式，在文中用上角标标注序号）")
        flat = [ctx for nums, ctx in plain_cites if nums and min(nums) >= 1 and max(nums) <= ref_n]
        if flat:
            c.notes.append(f"有 {len(flat)} 处像文献引用的 [n] 不是上角标（规范：正文中引用文献用上角标标注序号），如："
                           f"{'；'.join(f'“{x}”' for x in flat[:6])}{'…' if len(flat) > 6 else ''}。"
                           "是文献引用的改成上角标；数值区间等不是引用的不用改")
        extra = sorted(k for k in cited_sup if k > ref_n)
        if extra:
            c.bad("参考文献", f"正文上角标引用了 {'、'.join(f'[{k}]' for k in extra[:12])}，但参考文献只有 {ref_n} 条")
        over = [ctx for nums, ctx in plain_cites if nums and min(nums) >= 1 and ref_n < max(nums) <= ref_n + 50]
        if over:
            c.bad("参考文献", f"正文里有 {len(over)} 处像文献引用的 [n] 超出了参考文献条数（{ref_n} 条），如“{over[0]}”："
                          "是引用就补上文献或改正序号")
        seq = [k for k in first_order if k <= ref_n]
        brk = next((j for j, k in enumerate(seq) if k != j + 1), None)
        if brk is not None:
            c.bad("参考文献", f"序号没按正文首次引用的先后排：正文里第 {brk + 1} 个首次出现的是 [{seq[brk]}]，"
                          f"按先后应为 [{brk + 1}]（首次出现依次为 …{'、'.join(f'[{k}]' for k in seq[max(0, brk - 2):brk + 3])}…）。"
                          "规范：按正文中出现的先后顺序连续编号，同一文献再次引用沿用第一次的序号")
    if var_hits:
        uniq = list(dict.fromkeys(var_hits))
        c.notes.append(f"有 {len(var_hits)} 处单个英文字母是正体，像是写成正体的变量（规范：文中代表变量的英文字母用斜体，"
                       f"其他用正体），如：{'；'.join(f'“{h}”' for h in uniq[:30])}{'…' if len(uniq) > 30 else ''}。"
                       "是变量的改成斜体（内容 Markdown 里写 $K$ 或 *K*；Word 里设成斜体或插入公式）；"
                       "型号、单位、序号、类别名之类不是变量的不用改")

    # 空行：标题上下各空一行
    def blanks_around(pred):
        for i, (kind, el, t) in enumerate(items):
            if kind == "p" and pred(norm(t), zones[i]):
                b4 = 0
                j = i - 1
                while j >= 0 and items[j][0] == "p" and blank(items[j][1]):
                    b4, j = b4 + 1, j - 1
                af = 0
                j = i + 1
                while j < len(items) and items[j][0] == "p" and blank(items[j][1]):
                    af, j = af + 1, j + 1
                yield norm(t), b4, af
    for name, b4, af in blanks_around(lambda n, z: n in ("摘要", "参考文献", "致谢") or n.lower() == "abstract"):
        if b4 < 1 or af != 1:
            c.bad(f"空行“{name}”", f"标题上方 {b4} 行、下方 {af} 行（规范：上下各空一行）")
    # 图、表和上下文之间空一行（规范：“图与上文应留一行空格。图名与下文留一空行”“表格与上下文应留一行空格”）
    def gap(a, b):
        """第 a 项和第 b 项之间有没有空行，或者高度相当的段落间距（不少于 12 磅）。"""
        if any(items[k][0] == "p" and blank(items[k][1]) for k in range(a + 1, b)):
            return True
        pts = 0
        for k, side in ((a, "after"), (b, "before")):
            if items[k][0] == "p":
                sp = d.ppr(items[k][1])["spacing"]
                pts = max(pts, int(sp.get(side, 0)) / 20, int(sp.get(side + "Lines", 0)) / 100 * 15.6)
        return pts >= 12

    def solid(k, step):
        k += step
        while 0 <= k < len(items) and items[k][0] == "p" and blank(items[k][1]):
            k += step
        return k if 0 <= k < len(items) and zones[k] in ("body", "appendix") else None

    def is_cap(k, word):
        return k is not None and items[k][0] == "p" and bool(re.match(
            rf"^(附录[0-9A-Za-z一二三四五六七八九十]{{1,3}}[-－]?)?续?{word}\d", norm(items[k][2]))) \
            and len(norm(items[k][2])) <= 60 and not norm(items[k][2]).endswith("。")

    tight = []
    for i, (kind, el, t) in enumerate(items):
        if zones[i] not in ("body", "appendix"):
            continue
        pic = kind == "p" and has_pic(el) and len(norm(t)) <= 6 or kind == "tbl" and fig_table(el)
        if pic:
            j, k = solid(i, -1), solid(i, 1)
            if j is not None and not (items[j][0] == "p" and has_pic(items[j][1])) and not gap(j, i):
                tight.append(f"{norm(items[k][2])[:12] if is_cap(k, '图') else '图'}上方")
        if is_cap(i, "图") and not (solid(i, -1) is not None and items[solid(i, -1)][0] == "tbl" and not fig_table(items[solid(i, -1)][1])):
            k = solid(i, 1)
            if k is not None and not gap(i, k) and not re.match(r"^(资料来源|数据来源|说明|注)[:：]", norm(items[k][2])):
                tight.append(f"{norm(t)[:12]}下方")
        if is_cap(i, "表") and not norm(t).startswith("续") and not re.search(r"^附录.{1,4}续", norm(t)):
            j, k = solid(i, -1), solid(i, 1)
            if j is not None and not gap(j, i) and k is not None and (items[k][0] == "tbl" or is_unit_line(items, k, norm(items[k][2]))):
                tight.append(f"{norm(t)[:12]}上方")
        if kind == "tbl" and not pic and not eq_layout(el) and el.find(".//" + q("m:oMath")) is None:
            j, k = solid(i, -1), solid(i, 1)
            if is_unit_line(items, j, norm(items[j][2])) if j is not None and items[j][0] == "p" else False:
                j = solid(j, -1)
            if is_cap(j, "表") and k is not None and not gap(i, k) and items[k][0] == "p" \
                    and d.rpr(items[k][1], next(iter(runs_of(items[k][1])), None))["sz"] != 9 \
                    and not is_cap(k, "续?表") and not re.match(r"^(资料来源|数据来源|说明|注|附注)[:：]", norm(items[k][2])):
                tight.append(f"{norm(items[j][2])[:12]}下方")
    if tight:
        c.bad("图表空行", f"有 {len(tight)} 处没有空一行：{'、'.join(tight[:8])}{'…' if len(tight) > 8 else ''}"
                      "（规范：图与上文、图名与下文、表格与上下文之间各空一行）")
    # 连着三行以上像代码的才算：单独一行多半是正文里举的例子
    groups = []
    for i, t in code_like:
        if groups and all(items[k][0] == "p" and (blank(items[k][1]) or not chinese_outside(items[k][2]))
                          for k in range(groups[-1][-1][0] + 1, i)):
            groups[-1].append((i, t))
        else:
            groups.append([(i, t)])
    groups = [g for g in groups if len(g) >= 3]
    if groups:
        c.notes.append(f"有 {len(groups)} 处像程序代码的段落按正文排了（从“{groups[0][0][1][:24]}”开始）：代码要左对齐、"
                       "不加首行缩进、保留原来的缩进层级。修正时用 --set 编号=code 指定这几段后重跑")
    if narrow_tbl:
        c.notes.append(f"有 {len(narrow_tbl)} 个表格的列宽分得不合适，本来一行放得下的单元格折了行："
                       f"{'、'.join(narrow_tbl[:8])}{'…' if len(narrow_tbl) > 8 else ''}。调整一下列宽")
    if pic_eq:
        c.notes.append(f"有 {len(pic_eq)} 个公式是图片（新版 Word 另存为 .doc 时会这样），如编号“{pic_eq[0]}”："
                       "建议在 Word 里换成公式（插入 → 公式）；从 .doc 转来的，用 word_tools.py to-docx 重新转换可以还原")
    # 全角数字、字母：按西文排的地方会显示成宋体（规范：数字和西文用 Times New Roman）
    fw = [m.group(0) for i, (kind, el, t) in enumerate(items) if zones[i] in ("zh", "en", "body", "refs", "appendix", "ack")
          for m in re.finditer(r"[０-９Ａ-Ｚａ-ｚ]+", t)]
    if fw:
        c.notes.append(f"有 {len(fw)} 处全角数字或字母，如“{fw[0]}”：全角字符排出来是宋体字形，"
                       "规范要求数字和西文用 Times New Roman，改成半角")
    # 修订、批注：定稿里不能留（导出 PDF、打印时会带出修订标记和批注栏）
    n_rev = sum(1 for _ in d.body.iter(W + "ins", W + "del", W + "moveFrom", W + "moveTo"))
    n_com = sum(1 for _ in d.body.iter(W + "commentReference"))
    if n_rev:
        c.notes.append(f"文档里还有 {n_rev} 处修订没处理：在 Word 里“审阅 → 接受/拒绝”处理完再定稿"
                       "（fix_thesis.py 修正时默认全部接受）")
    if n_com:
        c.notes.append(f"文档里还有 {n_com} 条批注：提交、打印前在 Word 里“审阅 → 删除 → 删除文档中的所有批注”")
    # 空行：两段正文之间多按的回车（规范的正文段落之间不空行）
    def plain_para(k):
        kind, el, t = items[k]
        n = norm(t)
        return kind == "p" and len(n) >= 10 and d.ppr(el)["outline"] is None \
            and not re.match(r"^(附录\S{1,3})?续?[图表]\s*\d", n) \
            and el.find(".//" + W + "drawing") is None and el.find(".//" + q("m:oMath")) is None \
            and not re.match(r"^(说明|资料来源|注|附注|关键词|key\s*words|\[\d+\])", n, re.I) and not is_code(d, el)
    gaps = []
    for i, (kind, el, t) in enumerate(items):
        if kind != "p" or not blank(el) or zones[i] not in ("zh", "en", "body", "appendix", "ack") \
                or el.find(".//" + W + "sectPr") is not None or el.find(".//" + W + "br") is not None:
            continue
        j, k = i - 1, i + 1
        while k < len(items) and items[k][0] == "p" and blank(items[k][1]):
            k += 1
        if j >= 0 and k < len(items) and zones[j] == zones[k] == zones[i] and not blank(items[j][1]) \
                and plain_para(j) and plain_para(k) and re.search(r"[。！？；.!?;]$", norm(items[j][2])):
            gaps.append(norm(items[j][2])[-10:])
    if gaps:
        c.notes.append(f"正文里有 {len(gaps)} 处两段之间空了一行（规范的正文段落之间不空行），如“{gaps[0]}”之后。"
                       "是多按的回车就删掉（fix_thesis.py 修正时会自动删）")
    # 目录：条目要和正文标题一致（改了标题、没更新目录是最常见的错），并且有参考文献和附录
    toc = toc_entries(d, items, zones)
    if toc:
        heads = [norm(t) for (kind, el, t), z in zip(items, zones) if z == "body" and kind == "p" and norm(t)
                 and (d.style_name(d.pstyle(el)).startswith("heading") or d.ppr(el)["outline"] is not None)
                 and (d.ppr(el)["outline"] or 0) <= 2]
        listed = [h for h, _ in toc if not re.match(r"^(参考文献|附录|致谢)", h)]
        extra = [h for h in listed if not any(same_title(h, x) for x in heads)]
        lost = [h for h in heads if not any(same_title(h, x) for x in listed)]
        if extra or lost:
            c.bad("目录", "和正文标题不一致（规范：目录中的标题应与正文中的标题一致）"
                  + (f"；目录里有、正文里没有：{'、'.join(f'“{h[:16]}”' for h in extra[:4])}" if extra else "")
                  + (f"；正文里有、目录里没有：{'、'.join(f'“{h[:16]}”' for h in lost[:4])}" if lost else "")
                  + "。在目录上右键 → 更新域 → 更新整个目录")
        for z, name in (("refs", "参考文献"), ("appendix", "附录")):
            if z in zones and not any(h.startswith(name) for h, _ in toc):
                c.bad("目录", f"没有列出{name}（规范：目录应包括一、二、三级标题、参考文献及附录的页码）")
    # 脚注
    marks = [r for r in d.body.iter(W + "r") if r.find(W + "footnoteReference") is not None]
    plain = 0
    for r in marks:
        p = r.getparent()
        while p is not None and p.tag != W + "p":
            p = p.getparent()
        plain += p is not None and d.rpr(p, r)["vert"] != "superscript"
    if plain:
        c.bad("脚注", f"正文里有 {plain} 个脚注号不是上角标（规范：正文中的加注采用右上角标注，形式为“①”）")
    try:
        fn = etree.fromstring(d.z.read("word/footnotes.xml"))
        for f in fn.findall(W + "footnote"):
            if f.get(W + "type"):
                continue
            for p in f.findall(W + "p"):
                c.check_font(p, "[脚注]", SONG, None, 9)
                c.check_para(p, "[脚注]", line=400, rule="exact")
                if p.find(".//" + W + "footnoteRef") is not None:
                    ind = d.ppr(p)["ind"]    # 规范：空两格后写注号；两个小五号字 = 18 磅
                    if ind.get("firstLineChars") != "200" and abs(int(ind.get("firstLine", 0)) - 360) > 20 \
                            and not re.match(r"^[ 　]{2}", text_of(p)):
                        c.bad(f"[脚注]“{norm(text_of(p))[:12]}”", "注号前没有空两格（规范：空两格后写出注号，再写注文）")
                c.counts["脚注"] += 1
        each = [s for s in sects if (x := s.find(W + "footnotePr/" + W + "numRestart")) is not None
                and x.get(W + "val") in ("eachPage", "eachSect")]
        if each and 2 <= c.counts["脚注"] <= 10:
            c.notes.append(f"{c.counts['脚注']} 条脚注的注号每页（节）重新从①开始，不同页上会出现同样的注号。"
                           "规范写的是“注号按①②③④排序”，全文接着排更稳妥（Word：引用 → 脚注 → 编号选“连续”）")
    except KeyError:
        pass
    if any("目录尚未生成" in text_of(p) for p in d.body.iter(W + "p")):
        upd = d.z.read("word/settings.xml").decode("utf8")
        if re.search(r'updateFields w:val="(true|1)"', upd):
            c.notes.append("docx 里的目录还是占位文字（已设“打开时更新域”）：务必告诉用户用 Word 打开时选“是”，"
                           "或在目录上右键 → 更新域 → 更新整个目录，否则交出去的论文没有目录")
        else:
            c.bad("目录", "目录还是占位文字，且没有设置打开时更新：运行 word_tools.py refresh")
    instr = "".join(x.text or "" for x in d.body.iter(W + "instrText"))
    if "STYLEREF" in instr:
        c.bad("域", "残留 STYLEREF 域，更新后可能出错")

    # —— PDF ——
    pdoc = pdf_pages(pdf) if pdf else None
    if pdf and pdoc is None:
        c.bad("PDF", "PyMuPDF、pypdfium2 都没装（pip install pypdfium2），跳过了分页和域错误检查")
    if pdoc:
        pages = ["\n".join(b[4] for b in bl) for _, bl in pdoc]
        c.counts["页数"] = len(pages)
        for k, tx in enumerate(pages):
            for bad_txt in ("错误！", "Error!", "未定义书签", "未找到引用源", "文档中没有指定样式的文字"):
                if bad_txt in tx:
                    c.bad(f"PDF第{k + 1}页", f"出现域错误文字“{bad_txt}”")
        if any("目录尚未生成" in tx for tx in pages):
            c.bad("目录", "PDF 里的目录还是占位文字：这份 PDF 没有更新目录，不能当作成品预览")
        # 每个部分另起一页：它的第一段应是所在页的第一行文字
        starts = {}
        for i, (kind, el, t) in enumerate(items):
            if kind == "p" and not blank(el) and zones[i] not in starts:
                starts[zones[i]] = norm(t)[:8]   # 声明页从“西安财经大学”那行算起（分区时已归入声明）
        prev_page = 1 if "front" in starts else 0   # 封面至少占第 1 页，后面的部分只能从第 2 页往后找
        for z, head in starts.items():
            if z == "front" or not head:
                continue
            found = None
            for k in range(prev_page, len(pages)):
                ph, bl = pdoc[k]
                bl = sorted((b for b in bl if ph * 0.06 < b[1] < ph * 0.9),
                            key=lambda b: (round(b[1]), b[0]))
                lines = [norm(x) for b in bl for x in b[4].splitlines() if norm(x)]
                # 页首几行里出现该部分的第一段（题目可能在“摘要”“Abstract”上方），且不是目录条目（末尾带页码）
                if any(x.startswith(head[:4]) and (x == head or not re.search(r"\d+$", x)) for x in lines[:6]):
                    found = k
                    break
            if found is None:
                c.bad(f"分页[{z}]", f"“{head}”不是某页的第一行（没有另起一页）")
            else:
                c.counts[f"起始页_{z}"] = found + 1
                prev_page = found
                if z in ("toc", "body") and (found + 1) % 2 == 0:
                    c.bad(f"奇数页[{z}]", f"{'目录' if z == 'toc' else '正文'}从第 {found + 1} 页（偶数页）开始，"
                          "规范要求奇数页起排：运行 word_tools.py refresh --pad-odd")
        # 规范：摘要与关键词应在同一页
        for z, name, lab in (("zh", "中文摘要", r"[【\[]?关键词[】\]]?[:：]"), ("en", "英文摘要", r"key-?words?[:：]")):
            k = c.counts.get(f"起始页_{z}")     # 只认行首的“关键词：”，摘要正文里提到“关键词”的不算
            has = [any(re.match(lab, norm(x), re.I) for x in pg.splitlines()) for pg in pages]
            if k and not has[k - 1] and any(has[k:k + 2]):
                c.bad(name, f"和关键词不在同一页（规范：摘要与关键词应在同一页）：把{name}压缩到一页以内")
        # 页脚页码（含页底脚注文字），供人工核对“摘要 I II / 目录 1 2 / 正文 1 2 …”
        labels = []
        for ph, bl in pdoc:
            foot = [b for b in bl if b[1] > ph * 0.9 and len(norm(b[4])) <= 6]
            label = norm(max(foot, key=lambda b: b[1])[4]) if foot else ""   # 页码 = 最底下的短文字，不是脚注
            labels.append(label or "-")
        c.counts["页脚页码"] = ",".join(labels)
        # 目录页码和实际页码对不上：目录没更新
        first_body = c.counts.get("起始页_body")
        if toc and first_body:
            stale = []
            for head, page in toc:
                at = [labels[k] for k in range(first_body - 1, len(pages))
                      if any(norm(x) == head for x in pages[k].splitlines())]
                if at and page not in at:
                    stale.append(f"“{head[:14]}”目录写 {page}、实际 {at[0]}")
            if stale:
                c.bad("目录", f"有 {len(stale)} 条页码和实际不符：{'；'.join(stale[:3])}{'…' if len(stale) > 3 else ''}。"
                              "运行 word_tools.py refresh，或在目录上右键 → 更新域")
    # —— 内容是否丢失 ——
    if orig:
        o = Doc(orig)
        # 编号会被统一（图2-1→图1、（2-1）→（1））、副标题标签换成破折号：比对时都抹掉
        # 文字公式会换成 Word 公式（减号变成 −、文字在 m:t 里、上下标的 ^ _ { } 和括号变成公式结构）
        # 声明签名区统一成模板写法时，“作者签名：”“日期：”这类标签会换掉（填的内容照搬）：比对时抹掉标签
        unify = lambda s: re.sub(r"[\^_{}()（）\[\]|]", "", re.sub(
            r"(?<=[图表])\d+([.\-－—–]\d+)?|[（(]\d+([.\-－—–]\d+)?[)）]$|^副标题|^——|[;；,，、:：。.]|"
            r"(?:毕业论文|论文作者|作者|学生|本人)?签名(?=[:：])|日期(?=[:：])|"
            r"^(?:附注|注|单位)(?=[:：])",   # 表注的“注：”改成了“说明：”，单位行去掉了“单位”二字
            "", s.replace("−", "-").replace("∗", "*").replace("\u200d", "").replace("\u2060", "")))
        math_text = lambda p: "".join(t.text or "" for t in p.iter(q("m:t")))
        out_text = unify(norm("".join(text_of(p) + math_text(p) for p in d.body.iter(W + "p"))).casefold())
        missing = []
        template_note = re.compile(r"字号|号字|黑体|宋体|楷体|仿宋|Times New Roman|磅|行距|居中|顶格|缩进|页边距|样式|"
                                   r"段前|段后|加粗|格式|模板|此处|请在|删除本|替换", re.I)
        # 学校模板封面上的占位文字（换封面时当作没填）
        cover_placeholder = re.compile(r"(题目|姓名|学号|专业|班级|教师)内容|可能存在的次段题目")
        for p in o.body.iter(W + "p"):
            t = norm(text_of(p))
            in_box = any(etree.QName(a).localname == "txbxContent" for a in p.iterancestors())
            if in_box and template_note.search(t):
                continue   # 模板里的格式说明框：修正时按设计删掉
            sn = o.style_name(o.pstyle(p))
            if len(t) < 8 or sn.startswith("toc") or re.search(r"(\.{3,}|…{2,})\d*$", t) or "目录" in sn:
                continue
            core = re.sub(r"^(第[一二三四五六七八九十\d]+章|[一二三四五六七八九十]+、|[（(][一二三四五六七八九十]+[)）]|"
                          r"\d+(\.\d+)*[、.．]?|[\[［【]\d+[\]］】]|[【\[［](摘要|abstract|关键词|主题词|keywords?)[】\]］][:：]?|"
                          r"(摘要|abstract)[:：]|(关键[词字]|主题词|key\s*words?)[:：]?)", "", t, flags=re.I)
            probe = unify(core)[:20].casefold()   # 不用 lower()：希腊字母 Σ 在词尾会变成 ς
            if "更新域" in t or cover_placeholder.search(t):
                continue
            if probe and probe not in out_text:
                missing.append(t[:30])
        c.counts["原文段落缺失"] = len(missing)
        for m in missing[:8]:
            c.bad("内容缺失", m)
    return c


def main():
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description="按西财《撰写规范》核对论文 .docx 的实际格式")
    ap.add_argument("docx", help="要检查的论文 .docx")
    ap.add_argument("--pdf", help="同一文件导出的 PDF（检查分页、域错误）")
    ap.add_argument("--orig", help="修正前的原稿 .docx（检查内容有没有丢）")
    a = ap.parse_args()
    c = check(a.docx, a.pdf, a.orig)
    print(f"== {a.docx}")
    print("统计：" + "；".join(f"{k} {v}" for k, v in c.counts.items()))
    if c.notes:
        print(f"提醒 {len(c.notes)} 条（不算格式错误，但要告诉用户）")
        for x in c.notes:
            print("  *", x)
    print(f"问题 {len(c.issues)} 条")
    for x in c.issues[:80]:
        print("  -", x)
    if len(c.issues) > 80:
        print(f"  …… 另有 {len(c.issues) - 80} 条未列出")
    return 1 if c.issues else 0


if __name__ == "__main__":
    sys.exit(main())
