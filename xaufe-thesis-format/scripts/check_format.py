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


_UNITS = {"pt": 20, "in": 1440, "cm": 1440 / 2.54, "mm": 144 / 2.54, "pi": 240, "pc": 240}


def tw(v, default=0):
    """长度换成缇：“400”或带单位的“20pt”“1cm”（Word 两种写法都认）。"""
    m = re.fullmatch(r"\s*(-?[\d.]+)\s*(pt|in|cm|mm|pi|pc)?\s*", str(v)) if v is not None else None
    return round(float(m.group(1)) * _UNITS.get(m.group(2), 1)) if m else default


_LEN = {"before", "after", "line", "left", "right", "start", "end", "firstLine", "hanging"}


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
                out["spacing"].update({k.split("}")[1]: str(tw(v)) if k.split("}")[1] in _LEN else v for k, v in sp.attrib.items()})
            ind = lv.find(W + "ind")
            if ind is not None:
                d = {{"start": "left", "end": "right"}.get(k.split("}")[1], k.split("}")[1]):
                     str(tw(v)) if k.split("}")[1] in _LEN else v for k, v in ind.attrib.items()}
                if "firstLine" in d and "firstLineChars" not in d:
                    out["ind"].pop("firstLineChars", None)
                if "hanging" in d:
                    out["ind"].pop("firstLine", None)
                    out["ind"].pop("firstLineChars", None)
                out["ind"].update(d)
            jc = lv.find(W + "jc")
            if jc is not None:
                out["jc"] = {"start": "left", "end": "right"}.get(jc.get(W + "val"), jc.get(W + "val"))
            ol = lv.find(W + "outlineLvl")
            if ol is not None:
                out["outline"] = int(ol.get(W + "val"))
        return out

    def first_row_line(self, tbl):
        """表格样式里“首行”条件格式画的表头下线（Word 自带、学生自建的三线表样式常这样画）。"""
        ts = tbl.find(W + "tblPr/" + W + "tblStyle")
        look = tbl.find(W + "tblPr/" + W + "tblLook")
        if ts is None or look is not None and (look.get(W + "firstRow") in ("0", "false") or look.get(W + "firstRow") is None
                                               and look.get(W + "val") and not int(look.get(W + "val"), 16) & 0x20):
            return None
        out = None
        for s in self.chain(ts.get(W + "val")):
            for c in s.findall(W + "tblStylePr"):
                if c.get(W + "type") == "firstRow":
                    e = c.find(W + "tcPr/" + W + "tcBorders/" + W + "bottom")
                    out = e if e is not None else out
        return out

    def numbered(self, p):
        """段落有没有自动编号（直接设的或样式带的）。"""
        for pr in [p.find(W + "pPr")] + [s.find(W + "pPr") for s in self.chain(self.pstyle(p))[::-1]]:
            n = pr.find(W + "numPr/" + W + "numId") if pr is not None else None
            if n is not None:
                return n.get(W + "val") != "0"
        return False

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
        out["east"], out["latin"] = (FONT_ALIAS.get(str(fonts.get(a)).lower(), fonts.get(a)) for a in ("eastAsia", "ascii"))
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
# 英文版 Word、别的软件写的字体名：同一个字体
FONT_ALIAS = {"simsun": "宋体", "nsimsun": "宋体", "simhei": "黑体", "kaiti": "楷体", "fangsong": "仿宋", "dengxian": "等线", "times new roman": "Times New Roman"}
# 中文句子里夹的半角标点：“，”“。”写成 , .
HALF_PUNCT = re.compile(r"[\u4e00-\u9fff”）][,;?!](?=[\u4e00-\u9fff“])|[\u4e00-\u9fff]\.(?=[\u4e00-\u9fff]|$)|"
                        r"[\u4e00-\u9fff]{2}:(?=[\u4e00-\u9fff])|[\u4e00-\u9fff]:(?=[\u4e00-\u9fff]{2})")           # “男:女”是比例，不算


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
            want_latin = (latin, TNR) if f.get("i") else (latin,)        # 变量的斜体：宋体、黑体没有斜体字形，用 Times New Roman
            if "east" not in seen and CJK.search(t) and east and f["east"] != east:
                self.bad(where, f"中文字体 {f['east']}，应为 {east}（“{t[:10]}”）")
                seen.add("east")
            if "latin" not in seen and LAT.search(t) and latin and f["latin"] not in want_latin and not re.search(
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
            if got[0] and any(abs(got[0] - line) <= 1 and got[1] == r for r in ([rule] if isinstance(rule, str) else rule)):
                got = (line, got[1])
            want = [(line, r) for r in ([rule] if isinstance(rule, str) else rule)]
            if got not in want:
                self.bad(where, f"行距 {got}，应为 {want}")
        if first is not None:
            ind = pp["ind"]
            chars = ind.get("firstLineChars")
            val = int(chars) / 100 if chars is not None else int(ind.get("firstLine", 0)) / 240
            left = int(ind.get("left", 0) or 0)
            if abs(val - first) > 0.05:
                self.bad(where, f"首行缩进 {val} 字符，应为 {first}")
            elif left > 100:
                self.bad(where, f"整段左缩进了 {left / 567:.1f} 厘米" + ("（规范：标题左顶格）" if first == 0 else "，正文不加左缩进"))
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


def page_gaps(pdf):
    """每页版心里最大的一段空白占版心高度的比例。图片、线条、文字都算有内容；底部有脚注时，量的是正文到脚注之间。"""
    def widest(h, spans):
        top, bottom = h * 72 / 842, h * 770 / 842
        at, gap = top, 0
        for y0, y1 in sorted(spans):
            if y1 - y0 > h * 0.95 or y0 >= bottom:      # 整页的底色、页码
                continue
            gap, at = max(gap, min(y0, bottom) - at), max(at, y1)
        return max(gap, bottom - at) / (bottom - top)
    try:
        try:
            import pymupdf as fitz
        except ImportError:
            import fitz
        return [widest(pg.rect.height, [(b[1], b[3]) for b in pg.get_text("blocks") if b[4].strip()]
                       + [(b[1], b[3]) for kind, b in pg.get_bboxlog() if "text" not in kind]) for pg in fitz.open(pdf)]
    except ImportError:
        pass
    try:
        import pypdfium2
    except ImportError:
        return []
    out = []
    for pg in pypdfium2.PdfDocument(pdf):
        h, tp = pg.get_height(), pg.get_textpage()
        spans = [(h - t, h - b) for l, b, r, t in (tp.get_rect(i) for i in range(tp.count_rects()))]
        for x in pg.get_objects(max_depth=1):
            if x.type != 1:                              # 1 是文字，上面量过了
                l, b, r, t = (x.get_bounds if hasattr(x, "get_bounds") else x.get_pos)()
                spans.append((h - t, h - b))
        out.append(widest(h, spans))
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


def is_eq_table(tbl):
    """是不是排公式用的表格（本工具排的带标记，别人排的看内容）。"""
    cap = tbl.find(W + "tblPr/" + W + "tblCaption")
    return cap is not None and cap.get(W + "val") == "XufeEquation" or formula_layout(tbl) or eq_layout(tbl)


def formula_layout(tbl):
    """排公式用的表格（不是数据表）：不超过 3 行，每格要么只有公式，要么只有编号（n），要么空着。"""
    rows = tbl.findall(W + "tr")
    if not rows or len(rows) > 3 or tbl.find(".//" + q("m:oMath")) is None and tbl.find(".//" + W + "object") is None:
        return False
    for tr in rows:
        n_eq = 0
        for tc in tr.findall(W + "tc"):
            t = norm("".join(x.text or "" for x in tc.iter(W + "t")))
            eq = tc.find(".//" + q("m:oMath")) is not None or tc.find(".//" + W + "object") is not None
            n_eq += eq
            if eq and t and not re.fullmatch(r"[,，。.;；]", t) \
                    or not eq and t and not re.fullmatch(r"[（(](附录\d+[-－]|[A-Z][-－.]?)?\d+([.\-－—–]\d+)?[)）]", t):
                return False
        if n_eq != 1:
            return False
    return True


def has_pic(p):
    formula = {x for ob in p.iter(W + "object") if any(re.match(r"Equation|MathType", e.get("ProgID", "")) for e in ob.iter() if isinstance(e.tag, str))
               for x in ob.iter()}                                 # MathType 公式带着预览图，不是插图
    return any(etree.QName(e).localname in ("pic", "imagedata", "chart", "wpc", "wgp", "group", "relIds")
               for e in p.iter() if isinstance(e.tag, str) and e not in formula) or any(ob not in formula for ob in p.iter(W + "object")) \
        or any(e.find(".//" + W + "txbxContent") is not None for e in p.iter(
            "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}inline"))      # 当图用的文本框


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
_NO = r"(\d+(?:[.．\-－—–]\d+)?|[A-Z][.．\-－—–]?\d+)"         # 12；分章编号 3-1、3.1；附录里的 B-1
CAPTION = re.compile(r"^(?:附录\s*([0-9A-Za-z一二三四五六七八九十]{1,3})\s*[-－]?\s*|附)?(续?)(图|表)\s*" + _NO + r"(?![\d.．\-－])")
CITE_LABEL = re.compile(r"(?:附录\s*([0-9A-Za-z一二三四五六七八九十]{1,3})\s*[-－—]?\s*)?(图|表)\s*" + _NO + r"(?![\d.．])")
CITE_MORE = re.compile(r"\s*(以及|、|，|,|和|与|及|或|至|到|~|～|—|–|-)\s*(?:(图|表)\s*)?" + _NO + r"(?![\d.．年月%％])")


def label_no(s):
    """编号：顺序编号是整数，分章编号、字母编号统一成“3-1”“B-1”。"""
    return int(s) if s.isdigit() else re.sub(r"^([A-Z])(?=\d)", r"\1-", re.sub(r"[.．－—–]", "-", s))


# 英语专业论文的英文正文写“As Table 1 shows”“see Figures 2 and 3”：图题已改成“图1”“表1”，正文里的英文说法也算引用
EN_CITE = re.compile(r"(?<![A-Za-z])(Figures?|Figs?\.?|Tables?|Tabs?\.?)\s*(\d+(?:[.\-－—–]\d+)?)(?![\d.])"
                     r"((?:\s*(?:,|，|and|&|to|-|–)\s*\d+(?![\d.]))*)")


def figure_table_mentions(text):
    """一段正文里按编号提到的图表：{(附录号或"", "图"/"表", 编号)}。
    “图1、2”“图1和图2”“图1～图3”都认；“图12”不会算成“图1”；“附录1表1”不算正文的“表1”。
    英文写的“Table 1”“Figures 2 and 3”“Tables 1-3”也认。"""
    out = set()
    for m in EN_CITE.finditer(text):
        kind = "图" if m.group(1)[0] in "Ff" else "表"
        rng = re.fullmatch(r"(\d+)[\-－—–](\d+)", m.group(2))
        if m.group(1).rstrip(".").endswith("s") and rng and int(rng.group(1)) < int(rng.group(2)) <= int(rng.group(1)) + 50:
            out.update(("", kind, x) for x in range(int(rng.group(1)), int(rng.group(2)) + 1))   # “Tables 1-3”是范围
            n = int(rng.group(2))
        else:
            n = label_no(m.group(2))
            out.add(("", kind, n))
        for sep, k in re.findall(r"(,|，|and|&|to|-|–)\s*(\d+)", m.group(3)):
            k = int(k)
            if sep in ("to", "-", "–") and isinstance(n, int) and n < k <= n + 50:
                out.update(("", kind, x) for x in range(n + 1, k + 1))
            else:
                out.add(("", kind, k))
            n = k
    for m in CITE_LABEL.finditer(text):
        app, kind, n = m.group(1) or "", m.group(2), label_no(m.group(3))
        out.add((app, kind, n))
        pos = m.end()
        while True:
            more = CITE_MORE.match(text, pos)
            if not more or more.group(2) and more.group(2) != kind:
                break
            k = label_no(more.group(3))
            if more.group(1) in ("至", "到", "~", "～", "—", "–", "-") and isinstance(n, int) and isinstance(k, int) \
                    and n < k <= n + 50:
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
        and (re.match(r"^(附录\w{1,3}[\s\-－]*)?续?表\s*\d+", items[j][2].strip()) is not None
             or re.fullmatch(r"(?:单位[:：])?[(（]?(?:%|％|‰|[万亿千百]*元|[万亿千]*人|[万千]*[吨个件户次]|天|年|小时|分钟|秒)[)）]?", n) is not None)


def beside(items, i):
    """第 i 段的上一项或下一项（跳过空段）是不是表格或图片。"""
    for step in (-1, 1):
        k = i + step
        while 0 <= k < len(items) and items[k][0] == "p" and blank(items[k][1]):
            k += step
        if 0 <= k < len(items) and (items[k][0] == "tbl" or has_pic(items[k][1])):
            return True
    return False


def check_unit_word(c, items, i, n, where):
    """表右上方的单位行不用“单位”二字（规范 2（六）2）d）。"""
    if not re.match(r"^[(（]?单位[:：]", n):
        return
    j = i + 1
    while j < len(items) and items[j][0] == "p" and not norm(items[j][2]):
        j += 1
    if j < len(items) and items[j][0] == "tbl":
        c.bad(where, "表右上方的单位写了“单位”二字：规范要求单位标在表的右上方，不用“单位”二字（直接写“万元”“%”）")


_FIG_CAP = re.compile(r"^(附录\s*[\w]{1,3}[\s\-－—]*|附)?续?图\s*[A-Z]?[.\-－—]?\d")
_TBL_CAP = re.compile(r"^(附录\s*[\w]{1,3}[\s\-－—]*|附)?续?表\s*[A-Z]?[.\-－—]?\d")


def is_caption_below(items, i):
    """第 i 段（图片）下面有没有图题：中间可以隔着空行、别的图片、子图题和图下的说明。"""
    for kind, el, t in items[i + 1:i + 14]:
        n = norm(t)
        if kind == "tbl":
            return False
        if not n or re.match(r"^([(（][a-z\d][)）]|注[:：\d]|资料来源|数据来源|来源[:：]|说明)", n, re.I):
            continue
        return bool(_FIG_CAP.match(t.strip()))
    return False


def is_caption_above(items, i):
    """第 i 个（表格）上面有没有表题：中间可以隔着空行和单位行。"""
    for kind, el, t in reversed(items[max(0, i - 5):i]):
        n = norm(t)
        if kind == "p" and _TBL_CAP.match(t.strip()):
            return True
        if n and not (len(n) <= 16 and re.search(r"单位|[:：]|[元人%％吨个件户次]$", n)):
            return False
    return False


def content_notes(c, d, items, zones):
    """规范对内容本身的数量要求：题目、摘要、参考文献、附录的字数和篇数，封面与摘要页的题目是否一致。"""
    size = lambda z: sum(len(norm(t)) for (kind, el, t), x in zip(items, zones) if kind == "p" and x == z and not is_code(d, el))
    zh = [(k, norm(t)) for k, ((kind, el, t), x) in enumerate(zip(items, zones)) if kind == "p" and x == "zh" and norm(t)]
    at = next((j for j, (k, n) in enumerate(zh) if n == "摘要"), None)
    if at is not None:
        title = "".join(n for _, n in zh[:at] if not n.startswith("——"))
        size_t = len(re.sub(r"[A-Za-z0-9.+#-]+", "x", title))   # 题目里的英文词、数字（Spring Boot、5G）和 Word 的字数一样，一个词算一个
        if 24 < size_t <= 80:
            c.notes.append(f"论文题目 {size_t} 字（规范：一般不超过 24 个汉字）")
        cover = norm("".join(t if kind == "p" else "".join(x.text or "" for x in el.iter(W + "t"))
                             for (kind, el, t), x in zip(items, zones) if x in ("front", "cover")))
        bare = lambda s: re.sub(r"[“”\"'《》：:，,、\-—–()（）\u200d]", "", s)
        if 4 <= len(title) <= 80 and len(cover) > 20 and re.search(r"论文题目(?!学生姓名|$)", bare(cover)) and bare(title) not in bare(cover):
            c.notes.append(f"封面上的论文题目和摘要页的题目“{title[:20]}{'…' if len(title) > 20 else ''}”不一样，核对一下")
        body = 0
        for _, n in zh[at + 1:]:
            if re.match(r"^关键[词字]|^abstract$", n, re.I):
                break
            body += len(n)
        if body and not 200 <= body <= 450:
            c.notes.append(f"中文摘要约 {body} 字（规范：300 字左右）")
    refs = [t.strip() for (kind, el, t), x in zip(items, zones) if kind == "p" and x == "refs" and len(norm(t)) > 12]
    if refs and len(refs) < 10:
        c.notes.append(f"参考文献 {len(refs)} 篇（规范：一般不少于 10 篇）")
    foreign = sum(1 for t in refs if not re.search(r"[\u4e00-\u9fff]", t))
    if refs and foreign < 2:
        c.notes.append(f"外文参考文献 {foreign} 篇（规范：不少于 2 篇）")
    if size("body") and size("appendix") > size("body"):
        c.notes.append(f"附录约 {size('appendix')} 字，比正文还长（规范：附录的篇幅不宜超过正文）")


NOTE_NO = re.compile(r"(?:前注|前引|同注|[见参]注|脚注|后注|上注|\bnotes?|\bn\.)[\s\u200d\u2060]*$", re.I)       # 后面的 [n] 是脚注序号


def check_note_word(c, items, i, n, where):
    """表注不出现“附注”“注”字样（规范 2（六）2）f）；对整个表的说明前用“说明”。"""
    if not re.match(r"^(附注|注)\s*[:：\d]", n) and not re.search(r"[。；;](附注|注)[:：]", n):
        return
    j = i - 1
    while j >= 0 and (items[j][0] == "p" and (not norm(items[j][2]) or re.match(
            r"^(附注|注[:：\d]|资料来源|数据来源|说明[:：])", norm(items[j][2])))):
        j -= 1
    if j >= 0 and items[j][0] == "tbl" and not is_eq_table(items[j][1]):      # 公式下面的“注：”是正文
        c.bad(where, "表注里出现了“注”“附注”字样：规范要求表注不出现“附注”或“注”字样，对整个表的说明前用“说明”")


# —— 参考文献实引：正文里的 [n] 上角标 ——
CITE_NUMS = re.compile(r"[\[［【〔]\s*(\d+(?:\s*[-–~～,，、]\s*\d+)*)(?:\s*[,，:：]\s*(?:pp?\.\s*[\d\s\-–~～]+|第[\d\s\-–~～]+页))?\s*[\]］】〕](?!\s*号)")


# 紧挨着这些字样的方括号是数值区间，不是文献引用（与排版脚本的区间判断一致）
INTERVAL_NEAR = re.compile(r"(区间|范围|∈|∉|取值|属于|介于|位于|评分|得分|分值|打分|赋值|量表|归一化|标准化|缩放|映射|压缩|限制|控制|[=＝≤≥<>＜＞])\s*(为|是|在|于|到|至|[:：])?\s*$"
                           r"|(?<![A-Za-z0-9])[A-Za-z]$")          # 后一种是数组、矩阵的下标 a[2]、A[3,5]


def cited_numbers(s):
    out = set()
    for m in CITE_NUMS.finditer(s):
        for part in re.split(r"\s*[,，、]\s*", m.group(1)):
            rng = re.fullmatch(r"(\d+)\s*[-–~～]\s*(\d+)", part)
            if rng and int(rng.group(1)) <= int(rng.group(2)) <= int(rng.group(1)) + 100:
                out.update(range(int(rng.group(1)), int(rng.group(2)) + 1))   # [2-4]
            else:
                out.update(int(x) for x in re.findall(r"\d+", part))
    return out


# —— 变量斜体：孤立的单个拉丁字母、正体、不在 Word 公式里，多半是写成正体的变量 ——
# 不算变量的：前后紧挨字母数字或连接符（Top-K、t/s、C++）、跟在数字后（5 s、10 m，单位）、
# 括号或引号里单独一个字母（“（s）”单位、“（a）”序号）、序号“a）”、
# 前后是英文单词（“Model S”“A Survey”）、规范规定用正体的 d、e、T，以及常见的类别名、简称
_VAR_JOIN = set("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789_-./\\'’&@#*%^") | {
    chr(c) for c in range(0xC0, 0x250) if c not in (0xD7, 0xF7)}      # Müller、Lægreid 里的字母
_VAR_NOUN_AFTER = re.compile(
    r"^\s?(股|语言|代码|脚本|程序|软件|包|端|站|轮|类|级|型|版|盘|恤|光|射线|线|字|世代|位|档|公司|企业|集团|银行|医院|大学|学院|学校|"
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
    """估算一行文字的宽度（缇）：汉字、全角符号 1 字宽，西文按窄、宽、大写、其他四档；汉字和西文、数字之间 Word 自动空 1/4 字。"""
    gaps = len(re.findall(r"(?<=[\u3400-\u9fff])(?=[A-Za-z0-9])|(?<=[A-Za-z0-9])(?=[\u3400-\u9fff])", s))
    return gaps * size * 5 + sum(size * 20 * (1 if unicodedata.east_asian_width(ch) in "WF" else 0.3 if ch in "fijlrt.,:;()[]/ -"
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
    fonts, ital, sizes, black = [], [], [], []
    for om in d.body.iter(q("m:oMath")):
        heavy, ops = [], []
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
                if t.strip() and not re.search(r"[A-Za-z0-9\u0370-\u03ff]", t):    # 运算符没加粗、只有字母加粗的，是向量、矩阵的粗体（\mathbf），不是整个加黑
                    b = wr.find(W + "b") if wr is not None else None
                    ops.append(b is not None and b.get(W + "val") not in ("0", "false") or sty is not None and (sty.get(q("m:val")) or "") in ("b", "bi"))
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
            if t == "π" and etree.QName(box).localname == "e" and etree.QName(box.getparent()).localname in ("sSub", "sSubSup"):
                continue                # 带下标的 π（通胀率 π_t）是变量，不是圆周率
            b = wr.find(W + "b") if wr is not None else None
            heavy.append(b is not None and b.get(W + "val") not in ("0", "false") or sty is not None and not plain and (sty.get(q("m:val")) or "") in ("b", "bi"))
            parent = etree.QName(box).localname
            if slanted and t == "e" and parent == "e" and etree.QName(box.getparent()).localname == "sSup" and len(box.findall(q("m:r"))) == 1 \
                    and not re.fullmatch(r"[\d\s*′']*", "".join(x.text or "" for x in box.getparent().find(q("m:sup")).iter(q("m:t")))):
                ital.append("自然底数 e")         # e 的平方等多半是残差平方，不算
            if slanted and t == "d" and ("∫" in whole + "".join(x.get(q("m:val")) or "" for x in om.iter(q("m:chr"))) or any(
                    x.find(q("m:naryPr") + "/" + q("m:chr")) is None for x in om.iter(q("m:nary")))) and parent not in ("sub", "sup"):
                ital.append("微分号 d")
            if slanted and ("π" in t or t == "T" and sup and len(box.findall(q("m:r"))) == 1):
                ital.append("π" if "π" in t else "转置 T")
        if bad_font:
            fonts.append(whole)
        if size:
            sizes.append(whole)
        if len(heavy) >= 3 and all(heavy) and all(ops):
            black.append(whole)
    return fonts, ital, sizes, black


def formula_letters(d):
    """全文 Word 公式里出现过的单个字母。"""
    return {t for r in d.body.iter(q("m:r")) for t in re.findall(
        r"(?<![A-Za-z])[A-Za-z](?![A-Za-z])", "".join(x.text or "" for x in r.findall(q("m:t"))))}


def class_names(texts):
    """“风电场A、风电场B”：同一个名词后面既有 A 又有别的大写字母，是类别名，不是变量。返回 {(名词末两字, 字母)}。"""
    got = {}
    for t in texts:
        for m in re.finditer(r"([\u4e00-\u9fff]{2})\s?([A-Z](?:\s?(?:[、和与及或/]|以及)\s?[A-Z])*)(?![A-Za-z0-9_=])", t):
            got.setdefault(m.group(1), set()).update(c for c in m.group(2) if c.isalpha() and c.isascii())
    return {(w, c) for w, cs in got.items() if "A" in cs and len(cs) > 1
            and not re.search(r"矩阵|向量|变量|系数|参数|集合|常数|事件|函数|其中|分别|以及", w) for c in cs}


def class_cells(tbl):
    """整格只有一个字母、又是类别名或单位的单元格：一列（行）里既有 A 又有 B，或列名是“单位”。"""
    rows = [[(tc, norm("".join(text_of(p) for p in tc.findall(W + "p")))) for tc in tr.findall(W + "tc")] for tr in tbl.findall(W + "tr")]
    out = set()
    for line in [[r[k] for r in rows if k < len(r)] for k in range(max(map(len, rows), default=0))] + rows:
        words = {t for _, t in line}
        if line and (line[0][1].endswith("单位") or {"A", "B"} <= words and not re.search(r"符号|变量|参数|记号", line[0][1])):
            out |= {tc for tc, t in line if len(t) == 1}
    return out


def upright_variables(d, p, letters=(), classes=()):
    """段落里像变量却是正体的单个字母，返回 [上下文片段]。letters：公式里用到的字母；classes：类别名（见 class_names）。"""
    chars = char_flags(d, p)
    s = "".join(c[0] for c in chars)
    hits = []
    for k, (ch, ital, vert, mono) in enumerate(chars):
        if not ("A" <= ch <= "Z" or "a" <= ch <= "z") or ital or vert or mono:
            continue
        noun = re.search(r"([\u4e00-\u9fff]{2})\s?(?:[A-Z]\s?(?:[、和与及或/]|以及)\s?)*$", s[:k])
        if noun and (noun.group(1), ch) in classes:
            continue
        if re.search(r"[A-Za-zΩ℃][·⋅•*/]$", s[:k]):                       # kW·h
            continue
        prev = s[k - 1] if k else ""
        nxt = s[k + 1] if k + 1 < len(s) else ""
        before, after = s[:k], s[k + 1:]
        if prev in _VAR_JOIN and not (prev in "*＊" and ch in "pP" and re.match(r"\s?[<＜=＝>＞≤≥]", after)) or nxt in _VAR_JOIN or after.startswith("++"):   # C++、C#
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
        if ch in "deT" and (re.search(r"(微分|积分|自然底数|底数|转置|上标|正体)\S{0,4}\s?$", before)
                            or re.match(r"^\s?(表示|为|是|代表)?(矩阵|向量)?(的)?(微分|自然底数|自然对数|自然常数|转置)", after)):
            continue                                                    # 规范点名用正体的微分号 d、自然底数 e、转置 T
        index = ch in letters and (ch.islower() or b0 == "第")              # 第 k 类、样本 x：下标、变量
        if not index and (_VAR_NOUN_AFTER.match(after) or _VAR_NOUN_BEFORE.search(before)):
            continue                                                    # A 股、C 语言、样本A、附录A
        hits.append(re.sub(r"\s+", " ", s[max(0, k - 6):k + 7]).strip())
    return hits


APPX = re.compile(r"^附录[0-9A-Za-z一二三四五六七八九十]{0,3}$")
NOTE = re.compile(r"^(附?注[:：]|注\d|资料来源|数据来源|来源[:：]|说明[:：])")


def flat_body(el):
    """正文里的段落、表格，按顺序；内容控件（Word 自带的“自动目录”就放在里面）里的也算。"""
    for x in el:
        if x.tag == W + "sdt":
            inner = x.find(W + "sdtContent")
            if inner is not None:
                yield from flat_body(inner)
        else:
            yield x


def ends_page(p):
    """这一段后面是不是换页（分节符、手动分页符）。"""
    return p.find(W + "pPr/" + W + "sectPr") is not None or any(b.get(W + "type") == "page" for b in p.iter(W + "br"))


def starts_page(p):
    b = p.find(W + "pPr/" + W + "pageBreakBefore")
    return b is not None and b.get(W + "val") not in ("0", "false")


def smartart_sizes(path):
    """每个 SmartArt 图里用到的、不是五号的字号（磅）。"""
    out = []
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if re.match(r"word/diagrams/drawing\d*\.xml$", name):
                got = {f"{int(x) / 100:g}" for x in re.findall(r'<a:rPr[^>]*\bsz="(\d+)"', z.read(name).decode("utf-8", "replace"))}
                if got - {"10.5"}:
                    out.append(got)
    return out


def chart_faults(path):
    """Word 图表（插入 → 图表）里不是五号，或不是宋体、Times New Roman 的字：每个图返回说明。"""
    out = []
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if re.match(r"word/charts/chart\d*\.xml$", name):
                x = z.read(name).decode("utf-8", "replace")
                sizes = {f"{int(s) / 100:g} 磅" for s in re.findall(r'<a:(?:rPr|defRPr)\b[^>]*\bsz="(\d+)"', x)} - {"10.5 磅"}
                faces = {FONT_ALIAS.get(s.lower(), s) for s in re.findall(r'<a:(?:latin|ea)\b[^>]*\btypeface="([^"+]+)"', x)} - {SONG, TNR}
                if sizes or faces or "<a:latin" not in x:
                    out.append("、".join(sorted(sizes) + sorted(faces)) or "默认字体")
    return out


def picture_data_table(tbl):
    """有的格子放了图片的数据表（也要三线表）：首行各格都是文字，其余格子有图的不到一半。"""
    rows = [tr.findall(W + "tc") for tr in tbl.findall(W + "tr")]
    words = lambda tc: norm("".join(t.text or "" for t in tc.iter(W + "t", q("m:t"))))
    pic = lambda tc: tc.find(".//" + W + "drawing") is not None
    rest = [tc for tr in rows[1:] for tc in tr]
    return len(rows) >= 3 and len(rows[0]) >= 2 and all(0 < len(words(tc)) <= 20 and not pic(tc) for tc in rows[0]) \
        and 2 * sum(map(pic, rest)) < len(rest) and 2 * sum(1 for tc in rest if words(tc)) >= len(rest)


def check(path, pdf=None, orig=None):
    d = Doc(path)
    c = Checker(d)
    els = list(flat_body(d.body))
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
        return (re.match(r"^1\s*\S", s) or re.match(r"^第\s*[1一]\s*[章部分]", s) or re.match(r"^一\s*[、.．]", s)
                or d.numbered(el)) and d.ppr(el)["outline"] == 0 and not is_toc_entry(el)
    for kind, el, t in items:
        n = norm(t)
        if kind == "p" and (is_toc_entry(el) or is_code(d, el)):
            pass
        elif kind == "p":
            if re.fullmatch(r"摘要[:：]?", n):
                zone = "zh"
            elif re.fullmatch(r"abstract[:：]?", n, re.I):
                zone = "en"
            elif n == "目录":
                zone = "toc"
            elif zone in ("zh", "en", "toc", "front") and is_h1(el, t):
                zone = "body"
            elif n == "参考文献" or zone in ("body", "appendix") and n.lower() in ("references", "bibliography", "workscited"):
                zone = "refs"
            elif APPX.match(n):
                zone = "appendix"
            elif n == "致谢" or zone in ("body", "refs", "appendix") and re.fullmatch(r"acknowledge?ments?", n.lower()):
                zone = "ack"   # 英语专业论文的“Acknowledgements”也是致谢（按规范应写“致　谢”，下面会报）
            elif "独创性" in n and "声明" in n:
                zone = "decl"
        zones.append(zone)
    # 摘要、Abstract 上方同一页的论文题目、副标题归摘要页
    for key, z, long in (("摘要", "zh", 60), ("abstract", "en", 250)):
        k = next((i for i, (kind, el, t) in enumerate(items) if kind == "p" and norm(t).lower().rstrip(":：") == key), None)
        j, top = (k or 0) - 1, k
        while k and j >= 0 and items[j][0] == "p" and not ends_page(items[j][1]):
            el, n = items[j][1], norm(items[j][2])
            if not blank(el):
                if d.ppr(el)["jc"] != "center" or len(n) > long or "独创性" in n or n.endswith("。") \
                        or z == "en" and CJK.search(n) or re.match(r"^(关键[词字]|key)", n, re.I):
                    break
                top = j
            if starts_page(el):
                break
            j -= 1
        for x in range(top or 0, k or 0):
            zones[x] = z
    # 标题没用标题样式的稿子：正文没有认出来，按“1 绪论”这样的短行找
    loose = None
    if "body" not in zones:
        loose = next((i for i, (kind, el, t) in enumerate(items) if kind == "p" and zones[i] in ("toc", "en", "zh") and not is_toc_entry(el)
                      and re.match(r"^\s*(1[\s　.．、]*[一-鿿]|第[1一]章|一、)", t) and len(norm(t)) <= 30 and not re.search(r"\d$|[。；，]$", norm(t))), None)
        if loose is not None:
            for x in range(loose, next((x for x in range(loose, len(items)) if zones[x] not in ("toc", "en", "zh")), len(items))):
                zones[x] = "body"
            c.bad(f"[body]“{norm(items[loose][2])[:14]}”", "标题没有用标题样式（大纲级别 1～3）：自动目录收不到它")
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
    rels = {r.get("Id"): r.get("Target") for r in etree.fromstring(d.z.read("word/_rels/document.xml.rels"))}

    def part_xml(ref):
        try:
            return etree.fromstring(d.z.read("word/" + rels[ref.get(q("r:id"))].lstrip("/").removeprefix("word/")))
        except KeyError:
            return None
    for k, s in enumerate(sects):
        sz, mar = s.find(W + "pgSz"), s.find(W + "pgMar")
        if abs(tw(sz.get(W + "w")) - 11906) > 15 or abs(tw(sz.get(W + "h")) - 16838) > 15 or sz.get(W + "orient") == "landscape":
            c.bad(f"第{k + 1}节", f"纸张 {sz.get(W + 'w')}x{sz.get(W + 'h')}，应为 A4 纵向")
        got = tuple(tw(mar.get(W + a)) for a in ("top", "bottom", "left", "right"))
        if any(abs(g - w) > 10 for g, w in zip(got, (1440, 1440, 1701, 1247))):
            c.bad(f"第{k + 1}节", f"页边距 {got}（twips），应为 上下2.54 左3 右2.2cm")
        elif tw(mar.get(W + "gutter") or "0") > 10:
            c.bad(f"第{k + 1}节", f"设了 {tw(mar.get(W + 'gutter')) / 567:.2f} 厘米的装订线，左边实际空得比 3 厘米多（规范：左 3cm）")
        for ref in s.findall(W + "headerReference"):
            hx = part_xml(ref)
            if hx is not None and (norm("".join(x.text or "" for x in hx.iter(W + "t"))) or has_pic(hx) or hx.find(".//" + W + "pBdr") is not None):
                c.bad(f"第{k + 1}节", "有页眉（规范：无须加页眉）")
        for ref in s.findall(W + "footerReference"):
            fx = part_xml(ref)
            for p in (fx.iter(W + "p") if fx is not None else []):
                if "PAGE" not in "".join([x.text or "" for x in p.iter(W + "instrText")] + [x.get(W + "instr") or "" for x in p.iter(W + "fldSimple")]):
                    continue
                in_box = any(etree.QName(a).localname in ("txbxContent",) for a in p.iterancestors()) or p.find(W + "pPr/" + W + "framePr") is not None
                if d.ppr(p)["jc"] != "center" and not in_box and not any(r.find(W + "tab") is not None for r in p.iter(W + "r")):
                    c.bad(f"第{k + 1}节", "页码没有居中（规范：页码位置：页脚居中）")
                if re.search(r"[-—–第页共/]", "".join(x.text or "" for x in p.iter(W + "t"))):
                    c.bad(f"第{k + 1}节", "页码带了“-”“第…页”等字样（规范：用阿拉伯数字标注，摘要用罗马数字）")
        fp = s.find(W + "footnotePr/" + W + "numFmt")
        if fp is None or fp.get(W + "val") not in ("decimalEnclosedCircleChinese", "decimalEnclosedCircle"):
            c.bad(f"第{k + 1}节", "脚注编号格式不是 ①②③")
    sec_of, k = [], 0
    for kind, el, t in items:
        sec_of.append(k)
        if kind == "p" and el.find(W + "pPr/" + W + "sectPr") is not None:
            k += 1

    def sec_fmt(zone_name):
        idx = next((i for i, z in enumerate(zones) if z == zone_name), None)
        if idx is None:
            return None
        s = sects[sec_of[idx]]
        pn = s.find(W + "pgNumType")
        foot = s.find(W + "footerReference")
        has_page = False
        if foot is not None:
            fx = part_xml(foot)
            has_page = fx is not None and "PAGE" in etree.tostring(fx, encoding="unicode")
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
    # 规范“从奇数页起排”按页码算，目录、正文的页码从 1 编起（上面查了）就是，不用在前面补空白页
    pads = [i for i in range(len(items) - 1) if items[i][0] == items[i + 1][0] == "p" and blank(items[i][1]) and starts_page(items[i][1])
            and blank(items[i + 1][1]) and items[i + 1][1].find(W + "pPr/" + W + "sectPr") is not None]
    if pads:
        c.notes.append(f"有 {len(pads)} 个空白页（v1.0.2 及以前的版本会在目录、正文前补）：页码从 1 编起就是奇数页起排，不用补。运行 word_tools.py refresh 会去掉")
    for z, name in (("refs", "参考文献"), ("appendix", "附录")):
        r = sec_fmt(z)
        if r and "body" in zones and sects[sec_of[zones.index(z)]] is not sects[sec_of[zones.index("body")]] and r[1] is not None:
            c.bad(f"页码[{z}]", f"{name}的页码重新从 {r[1]} 编起（规范：页码从正文（含参考文献和附录）页开始标注，应接着正文排）")
    r = sec_fmt("front")
    if r and (r[0] is not None or r[2]) and "zh" in zones and sects[sec_of[zones.index("front")]] is not sects[sec_of[zones.index("zh")]]:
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
            if part == "title" and not label:
                p0 = next((p for p in cells[-1] if norm(text_of(p))), None)
                r0 = next((r for r in runs_of(p0) if norm("".join(x.text or "" for x in r.findall(W + "t")))), None)
                if r0 is not None and d.rpr(p0, r0)["sz"] == 14:
                    c.bad(f"[封面]“{last[:12]}”", "副标题前没有破折号（规范：论文副标题用四号黑体，正标题下居中，文字前加破折号）")
                    part = "sub"
            east, size, bold = want[part]
            for ps in cells:
                for p in ps:
                    if norm(text_of(p)):
                        c.check_font(p, f"[封面]“{norm(text_of(p))[:12]}”", east, None, size, bold)
                        if part == "sub" and d.ppr(p)["jc"] != "center":
                            c.bad(f"[封面]“{norm(text_of(p))[:12]}”", "副标题没有居中（规范：论文副标题在正标题下居中）")

    if "info" in cover_parts and "title" not in cover_parts:
        c.bad("封面", "没有“论文题目：”一行（学校封皮模板有这一项）：封面多半没换成模板版式。"
                    "修正时用 --set 编号=cover_title 指定题目那一行后重跑")

    # —— 逐段 ——
    first_text = {}
    for i, (kind, el, t) in enumerate(items):
        if kind == "p" and not blank(el):
            first_text.setdefault(zones[i], i)
    ref_n = 0
    cap_nums = {"图": [], "表": []}  # 正文图题、表题，按先后
    pic_off, pic_float = [], []      # 没有居中的图片、浮动的图片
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
    eq_loose = []   # 行距加大的公式
    eq_nums = []    # 公式编号：(分区, 编号所在的文字)
    cell_off, note_no = [], []       # 表内文字不是五号宋体的表格；没有写“说明：”的表注
    n_toc = 0
    chap_top = []                    # 另起一页的各章：(标题, 标题上方在同一页里的空行数)
    kw_count = {}

    def prev_solid(i):
        j = i - 1
        while j >= 0 and items[j][0] == "p" and blank(items[j][1]):
            j -= 1
        return j if j >= 0 else None

    def below_object(i):
        """第 i 段是不是接在表格、图片或图题下面（中间只隔着别的注）：是的才是表注、图注，别处以“说明：”开头的是正文。"""
        j = prev_solid(i)
        while j is not None and items[j][0] == "p" and not has_pic(items[j][1]) and not re.match(r"^(附录.{1,3})?续?图\s*\d", items[j][2].strip()) \
                and (d.ppr(items[j][1])["jc"] != "center" or not items[j][2].strip()) and (
                    re.match(r"^(附注|注[:：\d]|资料来源|数据来源|说明[:：]|[*＊])", norm(items[j][2])) or (d.style_name(d.pstyle(items[j][1])) or "") in ("表注", "xufe note")):
            j = prev_solid(j)
        return j is not None and (items[j][0] == "tbl" and not is_eq_table(items[j][1]) or has_pic(items[j][1]) or bool(re.match(r"^(附录.{1,3})?续?图\s*\d", items[j][2].strip())))

    def blanks_before(i):
        """第 i 段上方的空行数；段前、段后间距够一行的也算一行。"""
        n, j = 0, i - 1
        while j >= 0 and items[j][0] == "p" and blank(items[j][1]) and not ends_page(items[j][1]):
            n += 1
            if starts_page(items[j][1]):
                break
            j -= 1
        return n or int(spaced(i, "before") or j >= 0 and items[j][0] == "p" and spaced(j, "after"))

    def spaced(i, side):
        sp = d.ppr(items[i][1])["spacing"]
        return max(int(sp.get(side, 0)) / 20, int(sp.get(side + "Lines", 0) or 0) / 100 * 15.6) >= 12

    def check_note(p, where):
        """表注：小五号宋体。"""
        c.check_font(p, where, SONG, TNR, 9, allow_bold_runs=True)
        c.check_para(p, where, line=400, rule=["exact", "atLeast"])
    bare_pic, bare_tbl = [], []        # 没有图题的图片、附录里没有表题的表格
    for i, (kind, el, t) in enumerate(items):
        if kind == "p" and zones[i] in ("body", "appendix") and has_pic(el) and not norm(t) and not is_caption_below(items, i):
            bare_pic.append("在“…" + next((norm(items[k][2])[-10:] for k in range(i - 1, -1, -1) if norm(items[k][2])), "") + "”之后")
    for i, (kind, el, t) in enumerate(items):
        z = zones[i]
        n = norm(t)
        where = f"[{z}]“{n[:14]}”"
        if kind == "tbl":
            if any(has_pic(p) and d.ppr(p)["spacing"].get("lineRule") == "exact" for p in el.iter(W + "p")):
                c.bad(where, "表格里的图片段落是固定行距，图片会被裁切")
            if is_eq_table(el):
                c.counts["公式"] += len(el.findall(W + "tr"))
                if el.find(".//" + q("m:oMath")) is None and el.find(".//" + W + "object") is None:
                    pic_eq.append("".join(x.text or "" for x in el.findall(W + "tr")[0].findall(W + "tc")[-1].iter(W + "t")).strip())
                if z in ("body", "appendix"):
                    if any(e.get(W + "val") not in ("none", "nil", None) for b in el.iter(W + "tblBorders", W + "tcBorders") for e in b):
                        c.bad(where + "公式", "排公式的表格有框线（规范：公式和编号之间不加虚线）")
                    for tr in el.findall(W + "tr"):
                        tcs = tr.findall(W + "tc")
                        lt = "".join(t.text or "" for t in tr.iter(W + "t"))
                        at = next((k for k, tc in enumerate(tcs) if re.search(r"[（(](附录\d+[-－])?\d+([.\-－—–]\d+)?[)）]\s*$", "".join(
                            x.text or "" for x in tc.iter(W + "t")))), None)
                        mp = next((p for p in tr.iter(W + "p") if p.find(".//" + q("m:oMath")) is not None), None)
                        if at is not None and (at != len(tcs) - 1 or tcs[at].find(".//" + q("m:oMath")) is not None):
                            c.bad(where + "公式", f"编号“{lt.strip()[-8:]}”不在公式右边行末（规范：公式的编号加圆括号，放在公式右边行末）")
                        sp = d.ppr(mp)["spacing"] if mp is not None else {}
                        if sp.get("lineRule", "auto") == "auto" and int(sp.get("line", 240)) >= 330 or sp.get("lineRule") in ("exact", "atLeast") \
                                and int(sp.get("line", 240)) > 480:
                            eq_loose.append(lt.strip()[-8:])
                        if mp is not None:
                            mj = mp.find(".//" + q("m:oMathPara") + "/" + q("m:oMathParaPr") + "/" + q("m:jc"))
                            mj = mj.get(q("m:val")) if mj is not None else "centerGroup" if mp.find(".//" + q("m:oMathPara")) is not None \
                                else d.ppr(mp)["jc"]
                            if mj not in ("center", "centerGroup"):
                                c.bad(where + "公式", f"公式“{lt.strip()[-8:]}”没有居中（规范：公式另起一行，居中书写）")
                        if at is not None:
                            eq_nums.append((z, norm(lt)))
                        if mp is not None and sp.get("lineRule") == "exact" and any(mp.find(".//" + q(x)) is not None for x in ("m:f", "m:nary", "m:m", "m:eqArr")):
                            c.bad(where + "公式", f"公式“{lt.strip()[-8:]}”的行距是固定值，分式、求和号会被裁掉：改成最小值")
                        if z == "appendix" and re.search(r"[（(]\d+[)）]\s*$", lt):
                            c.bad(where + "公式", f"编号“{lt.strip()[-6:]}”前没有“附录1”字样（规范：附录中的图表公式另行编排序号，编号前加“附录1”字样）")
                        if z == "body" and re.search(r"[（(]\d+[.\-－—–]\d+[)）]\s*$", lt):
                            c.bad(where + "公式", f"编号“{lt.strip()[-8:]}”是分章编号：规范要求全文顺序编号（1）（2）…")
                        elif not re.search(r"[（(](附录\d+-)?\d+[)）]", lt):
                            mt = norm("".join(x.text or "" for x in mp.iter(q("m:t")))) if mp is not None else ""
                            c.bad(f"[{z}]公式“{mt[:14]}”" if mt else where + "公式", "没有编号（规范：公式按全文顺序编号（1）（2）…，放在右边行末）")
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
                        if z == "body" and re.match(r"^图", norm(text_of(p))):
                            cap_nums["图"].append(text_of(p).strip())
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
            for p in cps:
                r = next((r for r in runs_of(p) if norm("".join(x.text or "" for x in r.findall(W + "t")))), None)
                f = d.rpr(p, r) if r is not None else None
                tx = "".join(x.text or "" for x in r.findall(W + "t")) if r is not None else ""
                if f and f["sz"] in (9, 7.5) and len(rows_of_tbl := el.findall(W + "tr")) and max(
                        len(tr.findall(W + "tc")) for tr in rows_of_tbl) >= 8:
                    f["sz"] = 10.5               # 列太多的表，五号放不下时缩小字号
                if f and f["vert"] is None and (f["sz"] != 10.5 or CJK.search(tx) and f["east"] != SONG or LAT.search(tx) and not CJK.search(tx)
                                                and f["latin"] not in (TNR, SONG)):
                    cell_off.append(f"“{norm(text_of(p))[:10]}”{f['east'] if CJK.search(tx) else f['latin']} {f['sz']} 磅")
                    break
            if el.find(".//" + W + "drawing") is not None and not picture_data_table(el):
                continue
            j = i - 1
            while j >= 0 and items[j][0] == "p" and blank(items[j][1]):
                j -= 1
            pt = norm(items[j][2]) if j >= 0 else ""
            narrow = narrow_columns(el) if el.find(".//" + q("m:oMath")) is None else []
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
            first = [x for x in (norm("".join(x.text or "" for x in tc.iter(W + "t"))) for tc in rows[0].findall(W + "tc")) if x] if len(rows) > 2 else []
            if len(first) == 1 and re.match(r"^[（(]?单位[:：]", first[0]):
                c.bad(where + "表格", f"“{first[0][:12]}”写在表格第一行里：规范要求单位标注在表的右上方（表格外面），不用“单位”二字")
            if len(rows) > 1:
                # 表头可能不止一行（合并单元格、列号行）：前几行里恰好有一行下面是 0.25 磅线，且列号行在线的上面
                lined = [(k, {b.get(W + "sz") for b in tr.iterfind(W + "tc/" + W + "tcPr/" + W + "tcBorders/" + W + "bottom")
                              if on(b)}) for k, tr in enumerate(rows[:-1][:6])]
                under = [{b.get(W + "sz") for b in tr.iterfind(W + "tc/" + W + "tcPr/" + W + "tcBorders/" + W + "top") if on(b)} for tr in rows[1:7]]
                lined = [(k, s or up) for (k, s), up in zip(lined, under) if s or up]        # 画在下一行的上边，看起来一样
                styled = d.first_row_line(el)
                if not lined and on(styled) and styled.get(W + "sz") == "2":
                    pass                         # 表头线画在表格样式里
                elif not lined or lined[0][1] != {"2"}:
                    c.bad(where + "表格", "表头下线不是 0.25 磅")
                elif len(lined) > 1:
                    c.bad(where + "表格", f"表头下线以外还有横线（第 {lined[1][0] + 1} 行下面）：规范的三线表只有三条线")
                elif lined[0][0] + 1 < len(rows) - 1:
                    nxt = [norm("".join(x.text or "" for x in tc.iter(W + "t")))
                           for tc in rows[lined[0][0] + 1].findall(W + "tc")][1:]
                    if any(nxt) and all(re.fullmatch(r"[（(]\d{1,2}[)）]", x) for x in nxt if x):
                        c.bad(where + "表格", "列号行“(1) (2) …”在表头线下面：它是表头的一部分，0.25 磅线应在它下面")
            if z == "appendix" and len(rows) > 1 and len(rows[0].findall(W + "tc")) > 1 and not is_caption_above(items, i):
                bare_tbl.append(" / ".join(norm("".join(x.text or "" for x in tc.iter(W + "t"))) for tc in rows[0].findall(W + "tc")[:3])[:24])
            if z == "body" and not (re.match(r"^续?表\s*\d", pt) and not pt.endswith(("。", "；"))) and not (j >= 1 and re.match(r"^续?表\d", norm(items[j - 1][2]))):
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
        eq_para = z in ("body", "appendix") and (el.find(".//" + q("m:oMath")) is not None or el.find(".//" + W + "object") is not None) \
            and (not n or re.fullmatch(r"[（(](附录\d+[-－])?\d+([.\-－—–]\d+)?[)）]", n))
        if eq_para and n:                  # 用制表位排的公式：居中制表位 + 右对齐制表位
            eq_nums.append((z, n))
            c.counts["公式"] += 1
            continue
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
            if re.fullmatch(r"摘要[:：]?", n):
                if re.fullmatch(r"摘[ \u00a0]{1,2}要", t.strip()):
                    c.notes.append("“摘 要”两字之间是半角空格（学校模板也是这样）：规范写的是“字间空一格”，按一个汉字宽的全角空格更准")
                elif t.strip() != "摘　要":
                    c.bad(where, f"应写作“摘　要”（字间一个全角空格），实际 {t!r}")
                c.check_font(el, where, HEI, HEI, 16, bold=False)
                c.check_para(el, where, jc="center", line=240, rule="auto")
            elif re.match(r"^关键[词字][:：]", n):
                c.counts["中文关键词"] += 1
                if not n.startswith("关键词："):
                    c.bad(where, f"应写作“关键词：”（全角冒号），实际“{n[:4]}”")
                if blanks_before(i) != 1:
                    c.bad(where, f"上方空了 {blanks_before(i)} 行（规范：中文摘要内容下空一行左起打印中文关键词）")
                runs = [r for r in runs_of(el) if "".join(x.text or "" for x in r.findall(W + "t")).strip()]
                if not d.rpr(el, runs[0])["b"]:
                    c.bad(where, "“关键词”标签未加粗")
                body = re.split(r"[:：]", t, maxsplit=1)[-1]
                if re.search(r"[,，、;]", body) or re.search(r"[；;。.]\s*$", body) or re.search(r"[一-鿿][ 　]+[一-鿿]", body):
                    c.bad(where, "关键词应以分号“；”分隔、末尾不加标点")
                if len(runs) > 1 and any(d.rpr(el, r)["b"] and CJK.search("".join(x.text or "" for x in r.findall(W + "t"))) for r in runs[1:]
                                         if not re.match(r"^\s*(关|键|词|字|[:：])", "".join(x.text or "" for x in r.findall(W + "t")))):
                    c.bad(where, "关键词的内容加粗了（规范：“关键词”三字加粗，内容用小四号宋体）")
                c.check_font(el, where, SONG, SONG, 12, allow_bold_runs=True)      # 规范：内容用小四号宋体
                c.check_para(el, where, line=400, rule=["exact", "atLeast"])
                got = len([x for x in re.split(r"[；;，,、]", body) if norm(x)])
                kw_count["zh"] = got
                if not 3 <= got <= 5:
                    c.notes.append(f"中文关键词 {got} 个（规范：一般为 3～5 个）")
            elif c.counts["中文题目"] == 0 and i + 1 < len(items) and any(
                    norm(x[2]) == "摘要" for x in items[i + 1:i + 4]):
                c.counts["中文题目"] += 1
                c.check_font(el, where, HEI, HEI, 16, bold=True)       # 规范：论文标题用三号黑体加粗
                c.check_para(el, where, jc="center", line=400, rule=["exact", "atLeast"])
                if blanks_before(i) < 1:
                    c.bad(where, "论文题目上方没有空行（规范：论文标题上下各空一行）")
            elif n.startswith("——"):
                c.check_font(el, where, HEI, HEI, 14, bold=False)
                c.check_para(el, where, jc="center")
            else:
                c.check_font(el, where, SONG, SONG, 12, allow_bold_runs=True)      # 规范：摘要内容用小四号宋体
                c.check_para(el, where, line=400, rule=["exact", "atLeast"], first=2)
        elif z == "en":
            if re.fullmatch(r"abstract[:：]?", n, re.I):
                if t.strip() != "Abstract":
                    c.bad(where, f"应写作“Abstract”，实际 {t.strip()!r}")
                c.check_font(el, where, None, TNR, 16, bold=False)
                c.check_para(el, where, jc="center", line=400, rule=["exact", "atLeast"])
            elif re.match(r"^key-?words?[:：]", n, re.I):
                c.counts["英文关键词"] += 1
                if blanks_before(i) != 1:
                    c.bad(where, f"上方空了 {blanks_before(i)} 行（规范：英文摘要内容下空一行左起打印英文关键词）")
                c.check_font(el, where, None, TNR, 12, allow_bold_runs=True)
                if not t.startswith("Key Words:"):
                    c.bad(where, f"应以“Key Words:”开头，实际 {t[:12]!r}")
                runs = [r for r in runs_of(el) if "".join(x.text or "" for x in r.findall(W + "t")).strip()]
                if not d.rpr(el, runs[0])["b"]:
                    c.bad(where, "“Key Words”未加粗")
                kw_count["en"] = len([x for x in re.split(r"[;；，,]", re.split(r"[:：]", t, maxsplit=1)[-1]) if norm(x)])
                if kw_count["en"] != kw_count.get("zh", kw_count["en"]):
                    c.notes.append(f"中文关键词 {kw_count['zh']} 个、英文关键词 {kw_count['en']} 个（规范：英文摘要和关键词按照中文摘要和关键词完全翻译）")
                if re.search(r"[;；，]", t) or re.search(r"[,.;]\s*$", t):
                    c.bad(where, "英文关键词应以逗号分隔、末尾不加标点")
            elif i + 1 < len(items) and any(norm(x[2]).lower() == "abstract" for x in items[i + 1:i + 9]):
                if not re.match(r"^(author|tutor|student|adviser)", n, re.I):
                    c.check_font(el, where, None, TNR, 16, bold=True)
                    c.check_para(el, where, jc="center", line=400, rule=["exact", "atLeast"])
                    c.counts["英文题目"] += 1
                    if c.counts["英文题目"] == 1 and blanks_before(i) < 1:
                        c.bad(where, "英文题目上方没有空行（规范：英文题目上下各空一行）")
            else:
                c.check_font(el, where, None, TNR, 12, allow_bold_runs=True)
                c.check_para(el, where, line=400, rule=["exact", "atLeast"])      # 首行缩不缩进，规范没有规定
                if re.search(r"[，。；：、（）“”]", t) and not CJK.search(t):
                    c.notes.append(f"英文摘要里有中文标点，如“{re.search(r'.{0,8}[，。；：、（）“”]', t).group(0)}”（规范：英文内容摘要的标点符号用英文形式）")
        elif z == "toc":
            if n == "目录":
                if re.fullmatch(r"目[ \u00a0]{2,4}录", t.strip()):
                    c.notes.append("“目录”两字之间是半角空格（学校模板也是这样）：规范写的是“两字间距两个字符”，按汉字宽的全角空格更准")
                elif t.strip() != "目　　录":
                    c.bad(where, f"应写作“目　　录”（两字间两个全角空格），实际 {t!r}")
                c.check_font(el, where, HEI, None, 16)
                c.check_para(el, where, jc="center", line=400, rule="exact", before_lines=1, after_lines=1)
            elif re.fullmatch(r"(插?图|表|图表|附?表格)(目录|清单|索引)", n):
                c.bad(where, "出现了图、表目录（规范：目录不需出现图、表目录）")
            elif is_toc_entry(el) or re.search(r"\d$", n):
                n_toc += 1
                if n_toc == 1 or not any(x.startswith("[toc]") for x in c.issues):
                    c.check_font(el, where, SONG, SONG, 12)        # 规范：目录小四号宋体
                    c.check_para(el, where, line=400, rule="exact")
        elif z == "body":
            out_lv = d.ppr(el)["outline"]
            num = re.match(r"^(\d{1,2}(?:([.．\-－—–])\d{1,2})*)([.．、]?)", t.strip())
            if (sname.startswith("heading") or num and out_lv is not None) and (out_lv or 0) <= 8 and len(n) <= 60:
                if (out_lv if out_lv is not None else 0) >= 3 or num and len(re.split(r"[.．\-－—–]", num.group(1))) > 3:
                    c.counts["四级标题"] += 1
                    if num and num.group(2) and len(re.split(r"[.．\-－—–]", num.group(1))) > 3:
                        c.bad(where, f"四级标题用了“{num.group(1)}”编号（规范：编号到 1.1.1 为止，四级以后可用 1）、（1）、a、a）、（a）等格式）")
                    c.check_font(el, where, SONG, TNR, 12, bold=False)     # 规范：四级以后的标题应用常规小四号宋体
                    c.check_para(el, where, line=400, rule=["exact", "atLeast"])
                    continue
                if num and num.group(2) and num.group(2) != ".":
                    c.bad(where, f"标题编号写成了“{num.group(1)}”（规范：编号统一为 1、1.1、1.1.1）")
                elif num and num.group(3):
                    c.bad(where, f"标题编号“{num.group(0)}”后面多了标点（规范：编号统一为 1、1.1、1.1.1）")
                lv = len(re.split(r"[.．\-－—–]", num.group(1))) if num else out_lv + 1 if d.numbered(el) and out_lv is not None else None
                c.counts[f"h{lv}"] += 1
                if lv == 1:
                    c.check_font(el, where, HEI, HEI, 15, bold=False)   # 规范：一级标题“黑体”，编号数字也是黑体
                    c.check_para(el, where, jc=["left", "both"], line=600, rule="auto", first=0)
                    j = i - 1
                    while j >= 0 and items[j][0] == "p" and blank(items[j][1]) and not ends_page(items[j][1]) and not starts_page(items[j + 1][1]):
                        j -= 1
                    if j < 0 or starts_page(items[j + 1][1]) or items[j][0] == "p" and ends_page(items[j][1]):
                        chap_top.append((n, i - 1 - j))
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
                more = [x.strip() for x in re.split(r"(?:\t|[\s　]{2,}|　)(?=图\s*\d)", t.strip())]          # 一行里写着几个图题
                if any(re.match(r"^续?[图表]\s*\d+[.\-－]\d", x) for x in more):
                    c.bad(where, "图表应全文顺序编号（图1、表1…），不用分章编号")
                c.check_font(el, where, HEI, TNR, 10.5)
                c.check_para(el, where, jc="center", line=400, rule=["exact", "atLeast"])
                cap_nums["图"] += more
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
                c.check_para(el, where, jc="center", line=400, rule=["exact", "atLeast"])
                if not t.strip().startswith("续"):
                    cap_nums["表"].append(t.strip())
                if re.search(r"[（(](单位[:：].*|%|％|‰|[万亿千百]?元|[万亿千]?人|[万千]?[吨个件户次]|天|年|小时|分钟|秒|m?s)[)）]$", n):
                    c.notes.append(f"“{n[:12]}…”把单位写进了表题：规范要求所有栏目单位相同时，单位标注在表的右上方")
            elif has_pic(el) and len(n) <= 6:
                c.counts["图片"] += 1
                high = max((int(e.get("cy", 0)) for e in el.iter(q("wp:extent"))), default=0) / 360000
                if high > 24.62 + 0.05:     # 版心高 = 29.7 − 2.54 × 2
                    c.bad(where, f"图片高 {high:.1f}cm，超出版心高 24.6cm（会伸进下边距、压住页码）")
                if d.ppr(el)["jc"] != "center" or abs(int(d.ppr(el)["ind"].get("firstLine", 0) or 0)) > 60 \
                        or int(d.ppr(el)["ind"].get("firstLineChars", 0) or 0):
                    pic_off.append(where)
                if any(etree.QName(e).localname == "anchor" for e in el.iter() if isinstance(e.tag, str)):
                    pic_float.append(where)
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
            elif re.match(r"^(附注[:：]|注[:：\d]|资料来源|数据来源|说明[:：]|单位[:：])", n) and below_object(i) or re.match(r"^[(（][a-z][)）]", n):
                if not re.match(r"^[(（][a-z][)）]", n):   # 子图题规范未规定字体，跟随图题即可
                    check_note(el, where)
                check_note_word(c, items, i, n, where)
                check_unit_word(c, items, i, n, where)
            elif (j := prev_solid(i)) is not None and items[j][0] == "tbl" and not formula_layout(items[j][1]) and not eq_layout(items[j][1]) \
                    and (f0 := next((d.rpr(el, r) for r in runs_of(el) if norm("".join(x.text or "" for x in r.findall(W + "t")))), None)) \
                    and f0["sz"] == 9:
                if re.match(r"^(?:[*＊†‡]|[(（]?[Nn]\s*[=＝]\s*\d)", n):   # 解释表里符号（***）、样本量的注，不是对整个表的说明
                    check_note(el, where)
                else:
                    c.bad(where, "像是表注，开头没有“说明：”或“资料来源：”（规范：若对整个表的说明，说明文字前用“说明”字样）")
            elif i + 1 < len(items) and len(n) <= 20 and not n.endswith("。") and next((x[0] for x in items[i + 1:] if x[0] == "tbl" or not blank(x[1])),
                                                                                      None) == "tbl" and d.ppr(el)["jc"] == "right":
                c.counts["表单位"] += 1          # 表题缺失时，表格上方只剩单位行：表格那一条会报没有表题
            else:
                c.counts["正文段"] += 1
                c.check_font(el, where, SONG, TNR, 12, allow_bold_runs=True)
                has_math = el.find(".//" + q("m:oMath")) is not None or el.find(".//" + W + "object") is not None \
                    or el.find(".//" + W + "pict") is not None
                c.check_para(el, where, jc="both", line=400, rule=["exact", "atLeast"] if has_math else "exact",
                             first=None if el.find(W + "pPr/" + W + "numPr") is not None else 2)
        elif z == "refs":
            if n.lower() in ("references", "bibliography", "workscited"):
                c.bad(where, f"参考文献的标题应写作“参考文献”（三号黑体居中），实际 {t.strip()!r}")
            elif n == "参考文献":
                if t.strip() != n:
                    c.bad(where, f"“参考文献”四个字之间不加空格，实际 {t.strip()!r}")
                c.check_font(el, where, HEI, None, 16)
                c.check_para(el, where, jc="center", line=400, rule=["exact", "atLeast"])
            else:
                m = re.match(r"^\[(\d+)\]", t)
                auto = not m and d.numbered(el)          # 序号是 Word 自动编号
                if not m and not auto and not re.search(r"\[(M|C|G|N|J|D|R|S|P|A|Z|DB|CP|EB)(/OL)?\]", t):
                    continue   # 夹在文献列表里的说明文字
                ref_n += 1
                if auto:
                    pass
                elif not m or int(m.group(1)) != ref_n:
                    c.bad(where, f"参考文献序号应为 [{ref_n}]，实际 {t[:6]!r}")
                c.check_font(el, where, SONG, TNR, 10.5)
                c.check_para(el, where, line=400, rule="exact")
        elif z == "ack":
            if re.fullmatch(r"acknowledge?ments?", n.lower()):
                c.bad(where, f"致谢的标题应写作“致　谢”（三号黑体居中，字间空一格），实际 {t.strip()!r}")
            elif n == "致谢":
                if re.fullmatch(r"致[ \u00a0]{1,2}谢", t.strip()):
                    c.notes.append("“致谢”两字之间是半角空格（学校模板也是这样）：规范写的是“字间空一格”，按一个汉字宽的全角空格更准")
                elif t.strip() != "致　谢":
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
            if APPX.match(n):
                c.counts["附录"] += 1
                if not re.fullmatch(r"附录\d*", n):
                    c.bad(where, f"附录编号写成了“{n}”（规范：依次编号为附录1，附录2……）")
                c.check_font(el, where, HEI, HEI, 16)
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
                c.counts["附录标题"] += 1      # 规范：附录标题用三号黑体，上下各空一行
                c.check_font(el, where, HEI, HEI, 16)
                k = i + 1
                while k < len(items) and items[k][0] == "p" and blank(items[k][1]):
                    k += 1
                if blanks_before(i) != 1 or k < len(items) and zones[k] == z and not (k - i == 2 or k - i == 1 and (
                        spaced(i, "after") or items[k][0] == "p" and spaced(k, "before"))):
                    c.bad(where, f"附录标题上方 {blanks_before(i)} 行、下方 {k - i - 1} 行空行（规范：上下各空一行）")
            elif re.match(r"^附录\w{1,3}[\s\-－]*续?[图表]\s*\d+", t.strip()) and (
                    "caption" in sname or "题注" in sname or len(n) <= 60 and not n.endswith("。")):
                c.counts["附录图题" if re.match(r"^附录\w{1,3}[\s\-－]*续?图", t.strip()) else "附录表题"] += 1
                if re.fullmatch(r"附录[0-9A-Za-z一二三四五六七八九十]{1,3}[\s\-－]*[图表]\s*\d+", t.strip()):
                    c.bad(where, "图表题只有编号，没有题目")
                if not re.match(r"^附录\d", t.strip()):
                    c.bad(where, "附录的图表编号前要加“附录1”字样（规范：依次编号为附录1，附录2），如“附录1表1”")
                c.check_font(el, where, HEI, TNR, 10.5)   # 附录图表题同正文：五号黑体居中
                c.check_para(el, where, jc="center", line=400, rule=["exact", "atLeast"])
            elif is_unit_line(items, i, n):
                c.counts["表单位"] += 1
                c.check_font(el, where, SONG, None, None)
                c.check_para(el, where, jc="right")
                check_unit_word(c, items, i, n, where)
            elif re.match(r"^(附注[:：]|注[:：\d]|资料来源|数据来源|说明[:：])", n) and below_object(i):
                check_note(el, where)
                check_note_word(c, items, i, n, where)
            elif CAPTION.match(t.strip()) and len(n) <= 60 and not n.endswith(("。", "；")) and (
                    "caption" in sname or "题注" in sname or beside(items, i)):
                c.bad(where, "附录里的图表编号前没有“附录1”字样（规范：附录中的图表公式另行编排序号，与正文分开，"
                             "编号前加“附录1”字样），应写成“附录1表1”这样")
            elif d.ppr(el)["outline"] is None and not has_pic(el) and not sname.startswith("heading") and not code_line(t) \
                    and not re.match(r"^[(（][a-z][)）]", n):
                bold_line = all(d.rpr(el, r)["b"] for r in runs_of(el) if norm("".join(x.text or "" for x in r.findall(W + "t"))))
                if not (bold_line and len(n) <= 40):           # 整行加粗的短行是附录里的小标题，规范没有规定
                    c.check_font(el, where, SONG, TNR, 12, allow_bold_runs=True)
                    tall = el.find(".//" + q("m:oMath")) is not None
                    c.check_para(el, where, line=400, rule=["exact", "atLeast"] if tall else "exact")
        elif z == "decl" and ("独创性" in n or n == "西安财经大学"):
            c.check_font(el, where, SONG, None, 22, bold=True)
            c.check_para(el, where, jc="center")
            if i == first_text["decl"] and blanks_before(i) != 3:
                c.bad(where, f"声明标题上方空了 {blanks_before(i)} 行（规范：题前空三行）")
            if "独创性" in n:
                k = next((k for k in range(i + 1, len(items)) if items[k][0] != "p" or not blank(items[k][1])), None)
                if k is not None and k - i - 1 != 2:
                    c.bad(where, f"声明标题下方空了 {k - i - 1} 行（规范：题后空二行打印内容）")
        elif z == "decl":
            signs = re.search(r"签名|专业[:：]|学号[:：]|年.{0,6}月.{0,6}日|日期", n) and len(n) <= 40
            c.check_font(el, where, SONG, None, 12, allow_bold_runs=True)
            if not signs:
                c.check_para(el, where, line=400, rule="exact")
    if "decl" in zones:
        dt = "".join(norm(t) for (kind, el, t), z in zip(items, zones) if z == "decl")
        lack = [x for x, rx in (("签名", r"签名"), ("日期", r"日期|年.{0,4}月.{0,4}日")) if not re.search(rx, dt)]
        if lack:
            c.bad("声明页", f"没有{'、'.join(lack)}一栏（规范：声明后要有作者签名和日期，样式见学校模板）")
    for z, key, rx in (("zh", "中文关键词", r"^[【\[［]?(关键[词字]|主题词)"), ("en", "英文关键词", r"^[【\[［]?key-?words?")):
        if z in zones and not c.counts[key] and not any(re.match(rx, norm(t), re.I) for (kind, el, t), x in zip(items, zones) if x == z):
            c.bad("结构", f"没有{key}（规范：摘要后要有关键词）")
    if "toc" in zones:
        instr_all = "".join([x.text or "" for x in d.body.iter(W + "instrText")] + [x.get(W + "instr") or "" for x in d.body.iter(W + "fldSimple")])
        if re.search(r"\bTOC\b", instr_all):
            c.counts["目录域"] += 1
            if not n_toc and not any("目录尚未生成" in text_of(p) for p in d.body.iter(W + "p")):
                c.bad("目录", "目录是空的：在目录上右键 → 更新域 → 更新整个目录")
        elif n_toc:
            c.bad("目录", "目录是手打的，不是 Word 自动生成的（规范：采用 Word 软件的目录自动生成功能生成目录）")
    # 编号：图、表、公式按出现先后连续
    runs_no = {k: [re.match(r"^[图表]\s*(\d+)(?![\d.．\-－])", x) for x in v] for k, v in cap_nums.items()}
    runs_no["公式"] = [re.search(r"[（(](\d+)[)）]$", x) for z, x in eq_nums if z == "body"]
    for k, ms in runs_no.items():
        got = [int(m.group(1)) for m in ms if m]
        if got and len(got) == len(ms) and got != list(range(1, len(got) + 1)):
            at = next(a for a, x in enumerate(got) if x != a + 1)
            c.bad(f"{k}编号", f"不是按出现先后连续编号：第 {at + 1} 个是 {got[at]}（依次为 {'、'.join(map(str, got[:12]))}{'…' if len(got) > 12 else ''}）")
    if pic_off:
        c.notes.append(f"有 {len(pic_off)} 张图片没有居中（或带了首行缩进，偏离正中），和居中的图题对不齐")
    if pic_float:
        c.notes.append(f"有 {len(pic_float)} 张图片是浮动的（四周环绕等）：容易和图题、正文错位，改成“嵌入型”")
    if cell_off:
        c.notes.append(f"有 {len(cell_off)} 个表格的文字不是五号宋体（西文 Times New Roman），如{cell_off[0]}")
    pad = [t for i, (kind, el, t) in enumerate(items) if kind == "p" and zones[i] in ("decl", "zh", "en", "body", "appendix", "ack")
           and re.match(r"^[ \t\u3000]{2,}\S", t) and len(norm(t)) > 15 and not is_code(d, el)
           and (int(d.ppr(el)["ind"].get("firstLineChars", 0) or 0) >= 100 or int(d.ppr(el)["ind"].get("firstLine", 0) or 0) >= 240)]
    if pad:
        c.bad("段首缩进", f"有 {len(pad)} 段既设了首行缩进、段首又手打了空格，缩进叠加成三四个字，如“{pad[0].strip()[:14]}”：删掉空格")
    for z, name, key in (("zh", "中文", "摘要"), ("en", "英文", "abstract")):
        k = next((i for i, (kind, el, t) in enumerate(items) if kind == "p" and norm(t).lower() == key), None)
        if k is None:
            continue
        j = k - 1
        while j >= 0 and items[j][0] == "p" and blank(items[j][1]) and items[j][1].find(".//" + W + "sectPr") is None \
                and items[j][1].find(".//" + W + "br") is None:
            j -= 1
        t = norm(items[j][2]) if j >= 0 and items[j][0] == "p" else ""
        own = t and items[j][1].find(W + "pPr/" + W + "sectPr") is None and d.ppr(items[j][1])["jc"] == "center"
        if not own or re.match(r"^(关键[词字]|key)", t, re.I):
            c.bad(f"{name}摘要页", f"“{items[k][2].strip()}”上方没有论文题目（规范：论文题目下居中打印“摘要”，题目三号黑体加粗居中）"
                  if z == "zh" else f"“{items[k][2].strip()}”上方没有英文题目（规范：英文摘要页要有英文题目）")
    listy = [(re.search(r"①[^②]{0,11}", norm(t)) or re.match(r".{0,12}", norm(t))).group(0) for (kind, el, t), z in zip(items, zones) if z == "body" and kind == "p" and re.match(
        r"^\s*(?:[①-⑳]|[\[［]\d+[\]］])|.*(?<![注见])①[^①②]{2,}②", t) and d.ppr(el)["outline"] is None and not is_code(d, el)]
    if listy:
        c.notes.append(f"正文里有 {len(listy)} 段用 [1] 或 ① 作内容的序号，如“{listy[0]}”（规范：不宜用[1][2]和①②等作为正文中内容的序号，以免与注释号混淆）")
    entries = [(norm(t), t) for (kind, el, t), z in zip(items, zones) if z == "refs" and kind == "p" and norm(t) not in ("", "参考文献")]
    cn_punct = [x for x, t in entries if not CJK.search(x) and re.search(r"[，。；：（）［］]", x)]
    if cn_punct:
        c.notes.append(f"有 {len(cn_punct)} 条外文参考文献用了中文标点，如“{cn_punct[0][:24]}…”（规范：英文文献用英文半角标点）")
    undated = [x for x, t in entries if re.search(r"https?://|/OL\]", x) and not re.search(r"[\[［]\d{4}[-－/.年]\d{1,2}[^\]］]*[\]］]", x)]
    if undated:
        c.notes.append(f"有 {len(undated)} 条联机文献没有引用日期，如“{undated[0][:24]}…”（规范：引用日期是联机文献必备项，写成 [2026-04-15]）")
    ack_n = sum(len(norm(t)) for (kind, el, t), z in zip(items, zones) if z == "ack" and norm(t) != "致谢")
    if ack_n > 500:
        c.notes.append(f"致谢约 {ack_n} 字（规范：一般不应超过 500 字）")
    if code_bad:
        c.bad("程序代码", f"有 {len(code_bad)} 行格式不对，从“{code_bad[0][0][:24]}”开始：{code_bad[0][1]}"
                      "（规范：正文、附录内容用小四号宋体，行距固定值 20 磅）")
    if tbl_line:
        c.bad("表格行距", f"有 {len(tbl_line)} 个表格的行距不是固定值 20 磅，如“{tbl_line[0][1]}”{tbl_line[0][2]}"
                      "（规范“页面设置”：行距为固定值20磅）")
    fonts, ital, sizes, black = formula_faults(d)
    if black:
        c.bad("公式", f"有 {len(black)} 个公式整个加粗了，如“{black[0][:20]}”（规范：不得任意加大加黑公式中的符号和数字）")
    if eq_loose:
        c.bad("公式行距", f"有 {len(eq_loose)} 个公式的行距加大了，如编号“{eq_loose[0]}”（规范：不得随意加大行间距）")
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
    classes = class_names(text_of(p) for kind, el, _ in items for p in ([el] if kind == "p" else el.iter(W + "p")))
    skip_cells = {tc for kind, el, _ in items if kind == "tbl" for tc in class_cells(el)}
    first_order = []      # 上角标引用里各序号第一次出现的先后
    for i, (kind, el, t) in enumerate(items):
        z = zones[i]
        if z not in ("body", "appendix"):
            continue
        if kind == "tbl":
            cap = el.find(W + "tblPr/" + W + "tblCaption")
            if cap is not None and cap.get(W + "val") == "XufeEquation" or formula_layout(el):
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
            fs = "".join(ch for ch, _, _, _ in flags)
            for m in CITE_NUMS.finditer(fs):
                if NOTE_NO.search(fs[:m.start()]):
                    continue                     # “同前注[2]”指的是脚注
                sup = all(flags[k][2] for k in range(m.start(), m.end()))
                like = CJK.search(fs[:m.start()][-1:]) and not INTERVAL_NEAR.search(fs[max(0, m.start() - 8):m.start()]) \
                    and len(cited_numbers(m.group(0))) == 1
                if sup or like and 1 <= min(cited_numbers(m.group(0))) and max(cited_numbers(m.group(0))) <= ref_n:
                    first_order += [k for k in sorted(cited_numbers(m.group(0))) if k not in first_order]
            for m in CITE_NUMS.finditer(fs):     # 像引用却不是上角标的 [n]（数值区间除外）
                if not any(flags[k][2] for k in range(m.start(), m.end())) and not NOTE_NO.search(fs[:m.start()]) \
                        and not INTERVAL_NEAR.search(fs[max(0, m.start() - 8):m.start()]):
                    plain_cites.append((cited_numbers(m.group(0)), fs[max(0, m.start() - 12):m.end()]))
            sname = d.style_name(d.pstyle(p))
            fig_tbl = kind == "tbl" and fig_table(el)
            cm = CAPTION.match(pt.strip()) if kind == "p" or fig_tbl else None
            if cm and ("caption" in sname or "题注" in sname or len(norm(pt)) <= 60 and not norm(pt).endswith("。")):
                if not cm.group(2):         # 续表沿用原表的编号
                    captions.append((i, (cm.group(1) or "", cm.group(3), label_no(cm.group(4)))))
                var_hits += [x for x in upright_variables(d, p, letters, classes) if re.search(r"[pNnt]\s?[<＜=＝>＞≤≥]", x)]
                continue                    # 图表题自己不算引用
            mentions.append((i, figure_table_mentions(pt)))
            if kind == "tbl" or (d.ppr(p)["outline"] is None and not sname.startswith("heading")):
                if p.getparent() in skip_cells:
                    continue
                var_hits += upright_variables(d, p, letters, classes)
    for cap_i, (app, kind, num) in captions:
        label = f"附录{app}{kind}{num}" if app else f"{kind}{num}"
        if any((app, kind, num) in got for i, got in mentions if i < cap_i):
            continue
        name = norm(items[cap_i][2])[:14] or next((norm(text_of(p))[:14] for p in items[cap_i][1].iter(W + "p") if norm(text_of(p)).startswith(label)), label)
        where = f"[{zones[cap_i]}]“{name}”"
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
    for (kind, el, t), z in zip(items, zones):           # 摘要里只看“p<0.01”“N=312”这种写法（英文的 a、I 是单词）
        if kind == "p" and z in ("zh", "en"):
            var_hits += [x for x in upright_variables(d, el, (), classes) if re.search(r"(?<![A-Za-z])[A-Za-z]\s?[<＜=＝>＞≤≥]", x)]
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
                b4 = b4 or blanks_before(i)                       # 段前、段后间距够一行的也算空一行
                if not af and (spaced(i, "after") or j < len(items) and items[j][0] == "p" and spaced(j, "before")):
                    af = 1
                yield norm(t), b4, af
    for name, b4, af in blanks_around(lambda n, z: n in ("摘要", "参考文献", "致谢") or n.lower() == "abstract"):
        if b4 < 1 or af != 1:
            c.bad(f"空行“{name}”", f"标题上方 {b4} 行、下方 {af} 行（规范：上下各空一行）")
    # 图、表和上下文之间空一行（规范：“图与上文应留一行空格。图名与下文留一空行”“表格与上下文应留一行空格”）
    def gap(a, b):
        """第 a 项和第 b 项之间有没有空行，或者高度相当的段落间距（不少于 12 磅）。"""
        if any(items[k][0] == "p" and blank(items[k][1]) for k in range(a + 1, b)):
            return True
        if items[a][0] == "p" and ends_page(items[a][1]) or items[b][0] == "p" and starts_page(items[b][1]):
            return True                   # 在新一页开头，上方不用空行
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
            elif is_cap(j, "表") and k is not None and items[k][0] == "p" and NOTE.match(norm(items[k][2])):
                e = k                       # 越过表注，看它下面
                while (x := solid(e, 1)) is not None and items[x][0] == "p" and NOTE.match(norm(items[x][2])):
                    e = x
                x = solid(e, 1)
                if x is not None and not gap(e, x):
                    tight.append(f"{norm(items[j][2])[:12]}的表注下方")
    if len({k for _, k in chap_top}) > 1:
        usual = Counter(k for _, k in chap_top).most_common(1)[0][0]
        odd = [f"“{t[:12]}”{k} 行" for t, k in chap_top if k != usual]
        c.bad("标题间距", f"各章标题离页顶的距离不一样：多数章标题上方空 {usual} 行，{'、'.join(odd[:6])}（页首的空行删掉，章标题才会在同一高度）")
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
    straight = [norm(t)[max(0, m.start() - 8):m.end() + 8] for kind, el, t in items if kind == "p" and not code_line(t)
                for m in [re.search(r"(?<=[\u4e00-\u9fff，。；：、])[\"'](?=[\u4e00-\u9fffA-Za-z0-9])|(?<=[\u4e00-\u9fff])[\"'](?=[\u4e00-\u9fff，。；：、]|$)",
                                    norm(t))] if m and d.style_name(d.pstyle(el)) != "程序代码"]
    if straight:
        c.notes.append(f"有 {len(straight)} 段中文用了英文的直引号（如“{straight[0]}”）：中文引号写成“”‘’（规范：标点符号按统一规定正确使用）")
    half = [norm(t)[max(0, m.start() - 6):m.end() + 6] for i, (kind, el, t) in enumerate(items)
            if kind == "p" and zones[i] in ("zh", "body", "appendix", "ack") and not is_code(d, el) and not code_line(t)
            for m in [HALF_PUNCT.search(norm(t))] if m]
    if half:
        c.notes.append(f"有 {len(half)} 段中文里夹着半角标点（如“{half[0]}”）：中文用全角的，。；：（规范：标点符号按统一规定正确使用）")
    if bare_pic:
        c.bad("图题", f"有 {len(bare_pic)} 张图片下面没有图题（{'、'.join(bare_pic[:4])}{'…' if len(bare_pic) > 4 else ''}）："
                    "规范要求图应有图题，并与图序一起在图片的下方")
    if bare_tbl:
        c.notes.append(f"附录里有 {len(bare_tbl)} 个表格上方没有表题（如表头是“{bare_tbl[0]}”的）：规范要求表应有表题，附录里的编号写成“附录1表1”；"
                       "只用来排版的表格不用管")
    content_notes(c, d, items, zones)
    art = smartart_sizes(path)
    if art:
        c.notes.append(f"有 {len(art)} 个 SmartArt 图，里面的文字是 {'、'.join(sorted({s for x in art for s in x}, key=float)[:4])} 磅："
                       "规范要求图中文字五号，中文宋体、西文 Times New Roman；脚本改不了 SmartArt 里的字，请在 Word 里选中图改")
    charts = chart_faults(path)
    if charts:
        c.notes.append(f"有 {len(charts)} 个 Word 图表里的文字不是五号宋体 / Times New Roman（{'；'.join(charts[:3])}）：规范要求图中字体均为五号，"
                       "中文宋体，数字、字母 Times New Roman。fix_thesis.py 修正时会统一")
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
                and plain_para(j) and plain_para(k) and not below_object(j) and re.search(r"[。！？；.!?;]$", norm(items[j][2])):
            gaps.append(norm(items[j][2])[-10:])
    if gaps:
        c.notes.append(f"正文里有 {len(gaps)} 处两段之间空了一行（规范的正文段落之间不空行），如“{gaps[0]}”之后。"
                       "是多按的回车就删掉（fix_thesis.py 修正时会自动删）")
    many = 0
    for i, (kind, el, t) in enumerate(items):
        if kind == "p" and zones[i] in ("body", "appendix") and blank(el) and not ends_page(el) and i + 1 < len(items) and items[i + 1][0] == "p" \
                and blank(items[i + 1][1]) and not ends_page(items[i + 1][1]) and zones[i + 1] == zones[i] and not starts_page(items[i + 1][1]) \
                and not (i and items[i - 1][0] == "p" and (blank(items[i - 1][1]) or is_code(d, items[i - 1][1]))):
            many += 1
    if many:
        c.notes.append(f"正文、附录里有 {many} 处连着空了两行以上（规范只要求图表、标题等上下空一行）")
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
    if any(True for _ in d.body.iter(W + "endnoteReference")):
        c.bad("注释", "用了尾注（规范：注释采用脚注形式，在本页留出适当行数）")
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
        if marks and not any(f.get(W + "type") == "separator" and f.find(".//" + W + "separator") is not None for f in fn.findall(W + "footnote")):
            c.bad("脚注", "没有脚注分隔线（规范：在本页留出适当行数，用横线与正文分开）")
        small = []
        for f in fn.findall(W + "footnote"):
            if f.get(W + "type"):
                continue
            for p in f.findall(W + "p"):
                c.check_font(p, "[脚注]", SONG, None, 9)
                c.check_para(p, "[脚注]", line=400, rule="exact")
                if p.find(".//" + W + "footnoteRef") is not None:
                    ref = next(r for r in p.iter(W + "r") if r.find(W + "footnoteRef") is not None)
                    if d.rpr(p, ref)["vert"] == "superscript":
                        small.append(norm(text_of(p))[:12])
                    ind = d.ppr(p)["ind"]    # 规范：空两格后写注号；两个小五号字 = 18 磅
                    if ind.get("firstLineChars") != "200" and abs(int(ind.get("firstLine", 0)) - 360) > 20 \
                            and not re.match(r"^[ 　]{2}", text_of(p)):
                        c.bad(f"[脚注]“{norm(text_of(p))[:12]}”", "注号前没有空两格（规范：空两格后写出注号，再写注文）")
                c.counts["脚注"] += 1
        if small:
            c.bad("脚注", f"页底的注号有 {len(small)} 个是上角标（如“{small[0]}”前面的），只有 4.6 磅，看不清（规范：注释用小五号宋体，上角标的是正文里的注号）。"
                        "Word“插入脚注”默认就是这样：选中页底的注号，按 Ctrl+Shift+= 取消上标，或用 fix_thesis.py 修正")
        each = [s for s in sects if (x := s.find(W + "footnotePr/" + W + "numRestart")) is not None
                and x.get(W + "val") in ("eachPage", "eachSect")]
        if c.counts["脚注"] > 10 and not each:
            c.bad("脚注", f"有 {c.counts['脚注']} 条脚注、全文接着排：Word 的带圈数字只到⑩，后面的注号会变成普通数字 11、12……"
                        "（规范：注号按①②③④排序，形式为“①”）。改成每页重新编号（Word：引用 → 脚注 → 编号选“每页重新编号”）")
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
    if not pdoc:                 # 没有 PDF 时，按文档结构看各部分前面有没有换页
        names = {"decl": "声明", "zh": "中文摘要", "en": "英文摘要", "toc": "目录", "body": "正文", "refs": "参考文献", "appendix": "附录", "ack": "致谢"}
        for z, i in first_text.items():
            if z == "front" or i == 0 or not any(kind == "tbl" or not blank(el) for kind, el, t in items[:i]):
                continue
            el, j, ok = items[i][1], i - 1, starts_page(items[i][1]) or any(b.get(W + "type") == "page" for r in runs_of(items[i][1]) for b in r.iter(W + "br"))
            while not ok and j >= 0:
                if items[j][0] != "p" or ends_page(items[j][1]):
                    ok = items[j][0] == "p"
                    break
                ok = starts_page(items[j][1]) and blank(items[j][1])
                if not blank(items[j][1]):
                    break
                j -= 1
            if not ok:
                c.bad(f"分页[{z}]", f"{names[z]}没有另起一页（规范：{names[z]}另起一页）" if z not in ("toc", "body")
                      else f"{names[z]}没有另起一页（规范：{names[z]}从奇数页起排）")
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
        starts, auto_no = {}, {}
        for i, (kind, el, t) in enumerate(items):
            if kind == "p" and not blank(el) and zones[i] not in starts:
                auto_no[zones[i]] = zones[i] == "body" and d.numbered(el)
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
                if auto_no.get(z) and lines:          # 编号是 Word 自动生成的：文字里没有，PDF 里有
                    lines = [x for x in [re.sub(r"^(第.{1,3}[章节]|[\d.．]+)", "", x) for x in lines[:3]] if x]
                # 页首就是该部分的第一段，且不是目录条目（末尾带页码）；“1”和“绪论”可能拆成两段，拼起来比。
                # 摘要页的题目没居中时没有归进摘要页，放宽到前几行
                tops = range(min(6, len(lines))) if head in ("摘要", "abstract") else range(min(1, len(lines)))
                if any("".join(lines[a:a + 3]).startswith(head[:4]) and (lines[a] == head or not re.search(r"\d+$", lines[a])
                                                                        or len(lines[a]) <= 2) for a in tops):
                    found = k
                    break
            if found is None:
                c.bad(f"分页[{z}]", f"“{head}”不是某页的第一行（没有另起一页）")
            else:
                c.counts[f"起始页_{z}"] = found + 1
                prev_page = found
        opens = {c.counts[f"起始页_{z}"] - 1 for z in starts if f"起始页_{z}" in c.counts}     # 按规定另起一页的页，前一页留白是正常的
        chaps = [norm(t) for (kind, el, t), z in zip(items, zones) if z == "body" and kind == "p" and norm(t) and d.ppr(el)["outline"] == 0]
        inner = []
        for h in chaps:
            for k in range((c.counts.get("起始页_body") or 1) - 1, len(pages)):
                ph, bl = pdoc[k]
                rows = [norm(b[4]) for b in sorted((b for b in bl if ph * 0.06 < b[1] < ph * 0.9), key=lambda b: (round(b[1]), b[0])) if norm(b[4])]
                at = next((a for a in range(len(rows)) if "".join(rows[a:a + 2]).startswith(h) and len("".join(rows[a:a + 1])) <= len(h) + 2), None)
                if at is not None:
                    inner += [h] if at else []
                    opens |= set() if at else {k}
                    break
        if inner:
            c.notes.append(f"一级标题“{inner[0][:14]}”等 {len(inner)} 章没有另起一页（规范没有写，通行做法是每章另起一页）")
        # 规范：摘要与关键词应在同一页
        for z, name, lab in (("zh", "中文摘要", r"[【\[]?关键词[】\]]?[:：]"), ("en", "英文摘要", r"key-?words?[:：]")):
            k = c.counts.get(f"起始页_{z}")     # 只认行首的“关键词：”，摘要正文里提到“关键词”的不算
            has = [any(re.match(lab, norm(x), re.I) for x in pg.splitlines()) for pg in pages]
            if k and not has[k - 1] and any(has[k:k + 2]):
                c.bad(name, f"和关键词不在同一页（规范：摘要与关键词应在同一页）：把{name}压缩到一页以内")
        # 图题、表题要和图表在同一页；跨页的长表，下一页要有“续表N”
        first_body = c.counts.get("起始页_body") or 1
        rows_of = [None] * len(pdoc)        # 每页版心里的各行：[(顶, 底, 文字)]，同一行的几格并在一起

        def page_rows(k):
            if rows_of[k] is None:
                ph, bl = pdoc[k]
                out = []
                for b in sorted((b for b in bl if ph * 0.06 < b[1] < ph * 0.92), key=lambda b: (round(b[1]), b[0])):
                    tx = norm(b[4])
                    if not tx:
                        continue
                    if out and abs(out[-1][0] - b[1]) < 4:
                        out[-1] = (out[-1][0], max(out[-1][1], b[3]), out[-1][2] + tx)
                    else:
                        out.append((b[1], b[3], tx))
                rows_of[k] = out
            return rows_of[k]
        # 目录最后一页只剩一两行；正文里有大片空白（后面的图、表放不下，整个挪到了下一页）
        t0 = c.counts.get("起始页_toc")
        tail = [r for r in ([x for x in page_rows(k) if not re.fullmatch(r"\d{1,2}|[IVXivx]+", x[2])] for k in range(t0 - 1, first_body - 1)) if r] if t0 else []
        if len(tail) > 1 and len(tail[-1]) <= 2:
            c.notes.append(f"目录最后一页只有 {len(tail[-1])} 行：不违反规范，介意的话把目录里折成两行的标题改短，或少设几个三级标题，再运行 word_tools.py refresh")
        hollow = []
        for k, gap in enumerate(page_gaps(pdf)[:-1]):
            if gap < 0.45 or k < first_body - 1 or k + 1 in opens or not page_rows(k):
                continue
            nxt = page_rows(k + 1)
            if nxt and re.match(r"附录\d", nxt[0][2]):
                continue
            moved = next((m.group(0) for m in (re.match(r"(?:附录\d+)?[图表]\d+", x[2]) for x in nxt) if m), None)
            hollow.append(f"第 {k + 1} 页空了约 {gap:.0%}" + (f"（{moved}在下一页）" if moved else ""))
        if hollow:
            c.notes.append(f"正文有 {len(hollow)} 页留了大片空白：{'；'.join(hollow[:6])}{'…' if len(hollow) > 6 else ''}（页数从封面算起）。"
                           "看一下预览：是图、表放不下挪走的，把后面的文字提到图表前面，或缩小图、调整表格列宽")
        apart, uncont = [], []
        for i, (kind, el, t) in enumerate(items):
            if zones[i] not in ("body", "appendix"):
                continue
            if kind == "tbl":
                tr = el.findall(W + "tr")
                head = norm("".join(x.text or "" for x in tr[0].iter(W + "t"))) if len(tr) > 2 else ""
                if not is_caption_above(items, i):
                    continue                     # 没有表题的（问卷里的打勾表）没法写“续表N”，另有提醒
                if len(head) < 6 or el.find(".//" + q("m:oMath")) is not None or fig_table(el) or formula_layout(el):
                    continue
                for k in range(first_body, len(pdoc)):
                    r = page_rows(k)
                    if r and r[0][2].startswith(head[:12]) and any(head[:12] in x[2] for x in page_rows(k - 1)):
                        uncont.append(f"第 {k + 1} 页“{head[:10]}…”")
                continue
            m = CAPTION.match(t.strip())
            n = norm(t)
            if not m or len(n) > 60 or n.endswith("。") or not beside(items, i):
                continue
            for k in range(first_body - 1, len(pdoc)):
                r = page_rows(k)
                at = next((j for j, x in enumerate(r) if x[2].startswith(n[:24])), None)
                if at is None:
                    continue
                below = [x for x in r[at + 1:] if not re.match(r"^[①-⑳]", x[2])]
                below = below[1:] if below and len(below[0][2]) <= 6 and not re.search(r"\d", below[0][2]) else below
                if m.group(3) == "表" and not below and r[at][0] > pdoc[k][0] * 0.5:
                    apart.append(f"“{n[:12]}”在第 {k + 1} 页页尾，表格在下一页")
                if m.group(3) == "图" and r[at][0] < pdoc[k][0] * 0.11:
                    apart.append(f"“{n[:12]}”在第 {k + 1} 页页首，图在上一页")
                break
        if apart:
            c.bad("图表题", f"有 {len(apart)} 个和图表不在同一页：{'；'.join(apart[:4])}（规范：表题在表上方、图题在图下方）")
        uncont = list(dict.fromkeys(uncont))
        if uncont:
            c.bad("续表", f"有 {len(uncont)} 处表格跨页，下一页没有“续表N”：{'、'.join(uncont[:4])}。"
                        "用 Word 运行 word_tools.py refresh 会自动拆开并加上；只有 LibreOffice 时不会加"
                        "（表头已设成重复标题行，Word / WPS 会在下一页重复表头），请告诉用户在 Word 里跑一遍或自己补上“续表N”")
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
        # 图表、公式、附录的编号会改（图2-1→图1、（2-1）→（1）、附录A→附录1、表B-1→附录2表1）：趁编号和题名之间
        # 还有空白时抹掉，免得把题名开头的年份（“图3-1 2014—2020年……”）也当成编号
        no = r"(?:[A-Z][.\-－—–]?)?\d+(?:[.\-－—–]\d+)?"
        numbers = re.compile(rf"附\s*录\s*(?:\d{{1,2}}|[A-Z](?![A-Za-z])|[一二三四五六七八九十]+(?![般些样个种]))?\s*[-－]?\s*(?=续?[图表]\s*{no})|"
                             rf"(?<=[图表])\s*{no}(?:\s*(?:[、,，和与及至到~～&]|以及|and|to)\s*{no}(?![\d年月%％个]))*|"
                             rf"(?<=附录)\s*(?:\d{{1,2}}|[A-Z](?![A-Za-z])|[一二三四五六七八九十](?![般些样个种]))|"
                             rf"[（(]\s*(?:附录\d+[-－])?{no}\s*[)）]|(?<=式)\s*{no}|"
                             r"(?<=\S第)\s*(?:\d{1,2}|[一二三四五六七八九十]{1,3})(?:\s*[、，,和与及至到~～\-—–]\s*(?:第\s*)?(?:\d{1,2}|[一二三四五六七八九十]{1,3}))*\s*(?=章)|"
                             r"(?<![\d.])\d{1,2}(?:\.\d{1,2}){1,2}(?=\s*小?节)")     # 标题重新编号后，“第3章”“3.2节”跟着改
        en_label = lambda m: "图" if m.group(1).lower().startswith("f") else "表"       # “Figure 1”改成了“图1”
        cn_no = re.compile(r"(?<=[图表格])\s*[一二三四五六七八九十]{1,3}\s*[-－–—.．]\s*(?=\d)")           # “图 一-1”改成了“图1”
        label = re.compile(rf"(?:图表|表格|图|表)(?=\s*{no})")                        # Word 题注的默认标签“图表 1”“表格 1”改成了“图1”“表1”
        cites = re.compile(r"[\[［【〔]\s*\d+(?:\s*[,，、\-–~～]\s*\d+)*\s*[\]］】〕](?:\s*[-–—~～至到]\s*[\[［]\s*\d+\s*[\]］])?")

        def clean(s):
            s = re.sub(r"(?<!附录)附(?=[图表]\s*[A-Z]?[\-－.．]?\d)", "", s)                   # “附表1”改成了“附录2表1”
            s = re.sub(r"(?<=[。；;])\s*(?:附注|注)\s*[:：]", "说明：", s)                       # 表注中间的“注：”
            s = cites.sub("", s)      # 文献可能按引用先后重排，序号不比（引用还指不指原来那一条，下面另查）
            s = re.sub(r"(?<![A-Za-z])(Figures?|Figs?\.?|Tables?|Tabs?\.?)\s*(?=\d)", en_label, s, flags=re.I)
            return norm(numbers.sub("", label.sub("图", cn_no.sub("", s))))
        plain = lambda s: re.sub(r"[\u0302-\u0304\u0307\u0308Σσ∑∏∫√]", "", unicodedata.normalize("NFD", s))   # 求和号、帽子在公式里是结构，不是文字
        unify = lambda s: re.sub(r"[\^_{}()（）\[\]|]", "", re.sub(
            r"^副标题|^——|[;；,，、:：。.．]|"
            r"(?:毕业论文|论文作者|作者|学生|本人)?签名(?=[:：])|日期(?=[:：])|"
            r"^(?:附注|注|[（(]?单位)(?=[:：])",   # 表注的“注：”改成了“说明：”，单位行去掉了“单位”二字
            "", plain(s).replace("指导老师", "指导教师").replace("−", "-").replace("∗", "*").replace("\u200d", "").replace("\u2060", "")))
        math_text = lambda p: "".join(t.text or "" for t in p.iter(q("m:t")))
        out_text = unify("".join(clean(text_of(p)) + norm(math_text(p)) for p in d.body.iter(W + "p")).casefold())
        own_decl = "独创性" in out_text
        in_toc = False               # 手打的目录：修正时换成自动目录，不算丢
        in_decl = False              # 原稿里别处的“诚信承诺书”：修正时整页换成学校的声明，文字不同不算丢
        missing = []
        spec = re.compile(r"[初小一二三四五六七]号|\d+(?:\.\d+)?\s*(?:磅|倍行距)|黑体|宋体|楷体|仿宋|TimesNewRoman|行距|居中|顶格|首行缩进|页边距|段前|段后|加粗|字体|字号", re.I)
        ask = re.compile(r"此处(?:填写|输入|插入|键入|写)|请(?:删除|替换|在此|填写)|删除(?:本|此|该)|(?:本|此)(?:文本框|批注框|说明).{0,12}删")
        template_note = lambda s: ask.search(s) or len({m.group(0) for m in spec.finditer(s)}) >= 2     # 讲字体字号的说明框
        # 学校模板封面上的占位文字（换封面时当作没填）
        cover_placeholder = re.compile(r"(题目|姓名|学号|专业|班级|教师)内容|可能存在的次段题目")
        for p in o.body.iter(W + "p"):
            t = norm(text_of(p))
            if own_decl and re.fullmatch(r"[一-鿿]{0,12}(声明|承诺书?)", t) and "独创性" not in t:
                in_decl = True
            elif t in ("摘要", "中文摘要", "内容摘要", "目录") or t.lower() == "abstract" or len(t) > 5 and t in out_text:
                in_decl = False
            if in_decl:
                continue
            if re.fullmatch(r"目录|目次", t):
                in_toc = True
            elif t and in_toc and not re.search(r"(\d|[IVXivx])$", t):
                in_toc = False
            if in_toc:
                continue
            in_box = any(etree.QName(a).localname == "txbxContent" for a in p.iterancestors())
            if in_box and template_note("".join(norm(text_of(x)) for x in next(
                    a for a in p.iterancestors() if etree.QName(a).localname == "txbxContent").iter(W + "p"))):
                continue   # 模板里的格式说明框：修正时按设计删掉
            sn = o.style_name(o.pstyle(p))
            if len(t) < 8 or sn.startswith("toc") or re.search(r"(\.{3,}|…{2,})\d*$", t) or "目录" in sn:
                continue
            # 英文的章、附录编号（“Chapter One”“Appendix A”）换成了“1”“附录1”：先去掉，再比
            en_head = re.sub(r"^\s*(?:(?:Chapter|CHAPTER)\s*(?:\d{1,2}|(?i:one|two|three|four|five|six|seven|eight|nine|ten|eleven|twelve)|[IVX]{1,4})"
                             r"|(?:Appendix|APPENDIX)(?:\s*(?:\d{1,2}|[A-Z]))?)(?![A-Za-z])[\s:：.．]*", "", text_of(p))
            core = re.sub(r"^(第[一二三四五六七八九十\d]+[章节]|[一二三四五六七八九十]+、|[（(][一二三四五六七八九十]+[)）]|"
                          r"(?!\d{1,2}(?:[A-Z+](?![A-Za-z])|[型后岁代维]))\d+([.\-－—–]\d+)*[、.．]?|[\[［【]\d+[\]］】]|[【\[［](摘要|abstract|关键词|主题词|keywords?)[】\]］][:：]?|"
                          r"(摘要|abstract)[:：]|(关键[词字]|主题词|key\s*words?)[:：]?)", "", clean(en_head), flags=re.I)
            probe = unify(core)[:20].casefold()   # 不用 lower()：希腊字母 Σ 在词尾会变成 ς
            if re.search(r"[〇○零一二三四五六七八九]{4}年", t) and len(t) <= 20 or re.fullmatch(
                    r"[（(【]?(?:[一二三四五六\d]{1,2}[)）、.．])?(?:[中英外]文|国内|国外|著作|专著|期刊|论文|网络|电子|其他|主要)+(?:参考)?(?:文献|资料|类|部分)+[)）】]?[:：]?", t):
                continue   # 封面的汉字日期改成阿拉伯数字；参考文献里“中文文献”这类分组小标题，按引用先后重排后去掉
            if "更新域" in t or cover_placeholder.search(t) or re.sub(r"\s+", "", t.lower()) in ("references", "bibliography", "workscited", "worksconsulted") \
                    or re.fullmatch(r"acknowledge?ments?", t.strip().lower()):   # 换成了“参考文献”“致　谢”
                continue
            if probe and probe not in out_text:
                missing.append(t[:30])
        moved = cite_targets_moved(o, d)
        if moved:
            c.bad("引用错位", f"有 {len(moved)} 处引用指向的文献和原稿不一样：{'；'.join(moved[:4])}")
        c.counts["原文段落缺失"] = len(missing)
        for m in missing[:8]:
            c.bad("内容缺失", m)
    return c


def cite_targets_moved(old, new):
    """同一处引用，原稿指的是哪条文献、成品指的是哪条文献，不一样的列出来（重排文献时序号没有改对）。"""
    def raised(p):
        """每个字是不是上角标（和 text_of 的字一一对应）。"""
        out = []
        for r in runs_of(p):
            va = r.find(W + "rPr/" + W + "vertAlign")
            up = va is not None and va.get(W + "val") == "superscript"
            for t in r:
                if t.tag in (W + "t", W + "tab"):
                    out += [up] * (len(t.text or "") if t.tag == W + "t" else 1)
        return out

    def read(doc, only_raised=False):
        """({序号: 文献开头的文字}, {引用前面的文字: 序号集合})"""
        ps = list(doc.body.iter(W + "p"))
        ts = [text_of(p) for p in ps]
        heads = [k for k, t in enumerate(ts) if re.fullmatch(r"(?:主要)?参考文献|references|bibliography", norm(t).strip("：:").lower())]
        if not heads:
            return {}, {}
        a = heads[-1]
        z = next((k for k in range(a + 1, len(ts)) if re.match(r"附录[0-9A-Z一二三四五六七八九十]{0,2}(?![0-9A-Z]).{0,30}$|致谢$|谢辞$", norm(ts[k]))),
                 len(ts))
        refs, auto, order = {}, 0, []
        numbered = any(re.match(r"\s*[\[［【〔（(]?\d+\s*[\]］】〕）).．、]", t) for t in ts[a + 1:z])
        for k in range(a + 1, z):
            m = re.match(r"\s*[\[［【〔（(]?(\d+)\s*[\]］】〕）).．、]\s*(.*)", ts[k])
            if numbered and m:
                order.append(norm(m.group(2))[:24].lower())
                refs.setdefault(int(m.group(1)), order[-1])
            elif not numbered and len(norm(ts[k])) > 12:
                auto += 1
                refs[auto] = norm(ts[k])[:24].lower()
        where, seen = {}, set()
        for k, t in enumerate(ts):
            if a <= k < z:
                continue
            up = raised(ps[k])
            if not only_raised:
                t = re.sub(r"[\[［]\s*(\d+)\s*[\]］]\s*[-–—~～至到]\s*[\[［]\s*(\d+)\s*[\]］]", r"[\1-\2]", t)     # “[2]-[4]”并成“[2-4]”
            for m in CITE_NUMS.finditer(t):
                if only_raised and not all(up[m.start():m.end()]):
                    continue                             # “[1]提出……；[2]设计……”这种内容序号不是引用
                ctx = norm(re.sub(r"[\d\u200d\u2060]|" + CITE_NUMS.pattern, "", t[:m.start()]))[-14:]
                if len(ctx) < 6 or ctx in seen:
                    where.pop(ctx, None)                 # 太短、重复的上下文对不准，不比
                    seen.add(ctx)
                    continue
                seen.add(ctx)
                where[ctx] = cited_numbers(m.group(0))
        if len(refs) < len(order) and any(max(refs) < x <= len(order) for v in where.values() for x in v):
            refs = dict(enumerate(order, 1))     # 分组各自从 [1] 编号，正文按总次序引用
        return refs, where
    (r1, w1), (r2, w2) = read(old), read(new, True)
    out = []
    for ctx, nums in w1.items():
        got = w2.get(ctx)
        if not got or not all(x in r1 for x in nums) or not all(x in r2 for x in got):
            continue
        if {r1[x] for x in nums} != {r2[x] for x in got}:
            out.append(f"“{ctx[-8:]}”后面原来引的是“{r1[min(nums)][:14]}”，现在是“{r2[min(got)][:14]}”")
    return out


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
