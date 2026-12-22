# -*- coding: utf-8 -*-
"""西安财经大学本科毕业论文（设计）格式引擎。

fix_thesis.py（修正已有论文）与 build_thesis.py（从内容生成论文）共用本模块：
两者都先得到一个按文档顺序排列的 Block 列表（每个段落/表格带一个 role），
再调用 format_document() 套用《撰写规范》要求的全部格式。

所有数值均出自《西安财经大学本科毕业论文（设计）撰写规范》，见 references/format-spec.md。
"""
import copy
import datetime
import re
import unicodedata

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from lxml import etree


def W(tag):
    return qn("w:" + tag)


SONG, HEI, TNR = "宋体", "黑体", "Times New Roman"

# 页面：A4 纵向；上下 2.54cm，左 3cm，右 2.2cm（单位 twips，1cm = 567）
# 页脚距边界 1.75cm；页码下面再留一点（见 STYLE_DEFS 的 footer），页码基线离纸底约 2.3cm，和参考论文一致
PAGE = dict(w=11906, h=16838, top=1440, bottom=1440, left=1701, right=1247, header=851, footer=992)
TEXT_WIDTH = PAGE["w"] - PAGE["left"] - PAGE["right"]

# 元素在 pPr / rPr / tcPr / tblPr 中的合法顺序（顺序错了 Word 可能报文件损坏）
PPR_ORDER = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
             "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
             "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
             "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
             "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
             "sectPr", "pPrChange"]
RPR_ORDER = ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline",
             "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing",
             "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText",
             "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath"]
TCPR_ORDER = ["cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar",
              "textDirection", "tcFitText", "vAlign", "hideMark"]
TBLPR_ORDER = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize",
               "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar",
               "tblLook", "tblCaption", "tblDescription"]

ROLES_HELP = """\
blank            空行
cover            封面内容（保持原样）
cover_title      封面“论文题目”行（三号黑体加粗）
cover_info       封面姓名/学号/专业/班级/指导教师行（三号宋体）
decl_title       声明页标题（二号宋体加粗居中）
decl_body        声明正文（小四宋体）
decl_sign        声明签名/专业/学号/日期行（仅统一字体）
zh_title         中文摘要页上的论文题目（三号黑体加粗居中）
zh_subtitle      副标题（四号黑体居中，前加破折号）
zh_abs_heading   “摘 要”二字
zh_keywords      中文关键词行
en_title         英文题目
en_abs_heading   “Abstract”
en_keywords      英文关键词行
toc_heading      “目录”标题（会被重新生成）
toc              旧目录内容（会被删除并重新生成）
h1 / h2 / h3     一、二、三级标题
body             正文段落（摘要内容、致谢内容、附录内容也用它）
figure           图片所在段
fig_caption      图题（图下方）
tbl_caption      表题（表上方）
tbl_unit         表右上方的单位说明
tbl_note         表注 / 资料来源
tbl              表格
equation         独立成行的公式
code             程序代码（小四宋体、固定值 20 磅、左对齐，保留缩进）
ref_heading      “参考文献”标题
ref_item         参考文献条目
appendix_heading “附录”“附录1”
appendix_title   附录的标题
app_sub          附录内部的小标题（如 A.1）
ack_heading      “致谢”标题
other            其他（保持原样）
"""
ROLES = [ln.split()[0] for ln in ROLES_HELP.splitlines() if ln.strip()] + ["h2", "h3", "toc_field"]


# ───────────────────────── 基础 XML 工具 ─────────────────────────

def _insert_ordered(parent, el, order):
    name = etree.QName(el).localname
    idx = order.index(name) if name in order else len(order)
    for child in parent:
        cname = etree.QName(child).localname
        cidx = order.index(cname) if cname in order else len(order)
        if cidx > idx:
            child.addprevious(el)
            return el
    parent.append(el)
    return el


def _set_child(parent, tag, order, **attrs):
    """替换（或新建）parent 下的 w:tag 子元素，属性值为 None 的忽略。"""
    old = parent.find(W(tag))
    if old is not None:
        parent.remove(old)
    el = OxmlElement("w:" + tag)
    for k, v in attrs.items():
        if v is not None:
            el.set(W(k), str(v))
    return _insert_ordered(parent, el, order)


def _drop(parent, *tags):
    for tag in tags:
        for el in parent.findall(W(tag)):
            parent.remove(el)


_RUN_CONTAINERS = {W(t) for t in ("hyperlink", "ins", "smartTag", "fldSimple", "sdt", "sdtContent",
                                  "customXml", "dir", "bdo")}


def iter_runs(el):
    """段落自身的 run（含超链接、修订插入内的），不进入文本框，避免动到图形里的文字。"""
    for c in el:
        if c.tag == W("r"):
            yield c
        elif c.tag in _RUN_CONTAINERS:
            yield from iter_runs(c)


def text_nodes(p):
    for r in iter_runs(p):
        for c in r:
            if c.tag in (W("t"), W("tab"), W("noBreakHyphen")):
                yield c


def para_text(p):
    # 不间断连字符（Word 题注“图 2-1”里章号后的“-”就是它）按“-”算
    return "".join("\t" if c.tag == W("tab") else "-" if c.tag == W("noBreakHyphen") else (c.text or "")
                   for c in text_nodes(p))


def norm(s):
    """去掉所有空白（含全角空格），用于匹配“摘 要”“致  谢”这类写法。"""
    return re.sub(r"[\s　 ]+", "", s or "")


def has_field(p):
    return p.find(".//" + W("fldChar")) is not None or p.find(".//" + W("fldSimple")) is not None


def strip_leading(p, n):
    """从段首删掉 n 个字符（跨 run）。"""
    for c in list(text_nodes(p)):
        if n <= 0:
            break
        if c.tag in (W("tab"), W("noBreakHyphen")):
            c.getparent().remove(c)
            n -= 1
        else:
            t = c.text or ""
            take = min(n, len(t))
            c.text = t[take:]
            n -= take


def prepend_text(p, s):
    lead = next((c for c in p if c.tag != W("pPr")), None)
    for c in text_nodes(p) if lead is None or lead.tag != qn("m:oMath") else ():    # 段首是公式：插到公式前面
        if c.tag == W("t"):
            c.text = s + (c.text or "")
            c.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            return
    r = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = s
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    r.append(t)
    if lead is not None and lead.tag == qn("m:oMath"):
        lead.addprevious(r)
    else:
        p.append(r)


_LEAD_SPACE = re.compile(r"^[ \t\u00a0\u2000-\u200a\u3000]+")


def strip_indent_spaces(p):
    """去掉段首手打的空格、制表符（当缩进用的；首行缩进由样式管，两样叠在一起会缩成四个字）。返回有没有改。"""
    for c in p.iter(W("t"), W("drawing"), W("pict"), W("object"), W("fldChar"), qn("m:oMath")):
        if c.tag != W("t"):
            return False               # 段首是图片、公式、域：后面的空格不是缩进
        if c.text:
            break
    m = _LEAD_SPACE.match(para_text(p))
    if not m:
        return False
    strip_leading(p, m.end())
    return True


EQ_NUM = re.compile(r"^(?P<f>[^一-鿿]*?(?:[=＝≤≥<>≈≠∝∈≡]|[A-Za-zα-ωΑ-Ω\d)\]}]\s*[~∼→]\s*[A-Za-zα-ωΑ-Ω(])[^一-鿿]*?)[\s　]+(?P<n>[（(](?:附录\d+-|[A-Z][-.]?)?\d+(?:[-.]\d+)?[)）])$")


def tab_equation(p):
    """纯文字公式“y = ax + b    (1)”改成“⇥公式⇥(1)”，由公式样式的制表位居中公式、编号靠右。"""
    t = para_text(p)
    strip_leading(p, len(t) - len(t.lstrip()))
    t = para_text(p)
    m = EQ_NUM.match(t.rstrip())
    if not m or "\t" in t:
        return False
    a, b, off = m.end("f"), m.start("n"), 0
    for c in list(text_nodes(p)):
        s, n = c.text or "", len(c.text or "")
        if off <= a <= off + n:            # 在这里断开，删掉空白并插入制表符
            c.text = s[:a - off]
            tab, rest = OxmlElement("w:tab"), OxmlElement("w:t")
            rest.text = s[min(n, b - off):]
            rest.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            c.addnext(tab)
            tab.addnext(rest)
            b, a = b - off - n, -1
        elif a < 0 and b > 0:              # 跨 run 的空白
            c.text = s[min(n, b):]
            b -= n
        off += n
    first = next(text_nodes(p))
    first.addprevious(OxmlElement("w:tab"))
    return True


_APP_EQ = r"(?:附录\d+[-－]|[A-Z][-－–—.．]?)?"        # 附录里的公式编号：附录1-1；原稿里也有写成 A-1、A1 的
EQ_LABEL = re.compile(r"[（(](%s\d+(?:[-.－]\d+)?)[)）]\s*$" % _APP_EQ)
EQ_TABLE_TAG = "XufeEquation"   # 公式表格的标记（w:tblCaption），自检和重跑时据此认出


def is_equation_table(tbl):
    cap = tbl.find(W("tblPr") + "/" + W("tblCaption"))
    return cap is not None and cap.get(W("val")) == EQ_TABLE_TAG


FIG_TABLE_TAG = "XufeFigures"   # 并排的图（各自有图题）用的无框线表格的标记


def is_figure_table(tbl):
    cap = tbl.find(W("tblPr") + "/" + W("tblCaption"))
    return cap is not None and cap.get(W("val")) == FIG_TABLE_TAG


def figure_table_paras(tbl):
    """并排图表格里的（图片段落, 图题段落）。本脚本排的是第一行放图、第二行放图题；
    原稿自己排的可能是别的行列组合，所以按内容分：有图片的是图片段落，有文字的是图题段落。"""
    paras = [p for tc in tbl.iter(W("tc")) for p in tc.findall(W("p"))]
    return [p for p in paras if has_image(p)], [p for p in paras if not has_image(p) and norm(para_text(p))]


def figure_layout(tbl):
    """排图用的表格（原稿自己用表格并排的图，或另存为 .doc 后丢了标记的并排图表格）：
    每段要么只有图片，要么只有图题“图N …”或子图题“(a) …”，至少一张图、一个图题，没有别的文字，也没有嵌套表格。"""
    if is_figure_table(tbl) or tbl.find(".//" + W("tc") + "/" + W("tbl")) is not None:
        return False
    pics = caps = 0
    for tc in tbl.iter(W("tc")):
        for p in tc.findall(W("p")):
            t = norm(para_text(p))
            if has_image(p):
                if t:
                    return False
                pics += 1
            elif t:
                m = CAPTION_RE.match(t)
                if not (_SUB_CAPTION.match(t) and len(t) <= 40) and (not m or m.group(2) != "图" or m.group(1)):
                    return False
                caps += 1
    return pics >= 1 and caps >= 1


def is_figure_block(tbl):
    return is_figure_table(tbl) or figure_layout(tbl)


def figure_table(n):
    """并排的 n 张图、各自有图题：无框线表格，版心等分成 n 栏，第一行放图（底端对齐），第二行放图题。
    返回 (表格, [图片段落], [图题段落])，段落格式由格式引擎套样式。"""
    w = TEXT_WIDTH // n
    tbl = OxmlElement("w:tbl")
    tblPr = OxmlElement("w:tblPr")
    tbl.append(tblPr)
    _set_child(tblPr, "tblW", TBLPR_ORDER, w=w * n, type="dxa")
    _set_child(tblPr, "jc", TBLPR_ORDER, val="center")
    borders = OxmlElement("w:tblBorders")
    for side_name in ("top", "left", "bottom", "right", "insideH", "insideV"):
        borders.append(_border(side_name, "none"))
    _insert_ordered(tblPr, borders, TBLPR_ORDER)
    _set_child(tblPr, "tblLayout", TBLPR_ORDER, type="fixed")
    _set_child(tblPr, "tblLook", TBLPR_ORDER, val="0000", firstRow="0", lastRow="0", firstColumn="0",
               lastColumn="0", noHBand="1", noVBand="1")
    _set_child(tblPr, "tblCaption", TBLPR_ORDER, val=FIG_TABLE_TAG)
    grid = OxmlElement("w:tblGrid")
    for _ in range(n):
        gc = OxmlElement("w:gridCol")
        gc.set(W("w"), str(w))
        grid.append(gc)
    tbl.append(grid)
    out = ([], [])
    for r in range(2):
        tr = OxmlElement("w:tr")
        trPr = OxmlElement("w:trPr")
        trPr.append(OxmlElement("w:cantSplit"))
        tr.append(trPr)
        tbl.append(tr)
        for _ in range(n):
            tc = OxmlElement("w:tc")
            tcPr = OxmlElement("w:tcPr")
            _set_child(tcPr, "tcW", TCPR_ORDER, w=w, type="dxa")
            _set_child(tcPr, "vAlign", TCPR_ORDER, val="bottom" if r == 0 else "top")
            tc.append(tcPr)
            p = OxmlElement("w:p")
            tc.append(p)
            tr.append(tc)
            out[r].append(p)
    return tbl, out[0], out[1]


def format_figure_table(tbl, S, keep_rstyles, rep):
    """并排图表格：图片段落、图题段落套样式；图片按栏宽缩放。
    原稿自己排的（没有标记）：去掉框线、表格居中，并加上标记，以后再修正、自检都按并排图处理。"""
    if not is_figure_table(tbl):
        tblPr = tbl.find(W("tblPr"))
        if tblPr is None:
            tblPr = OxmlElement("w:tblPr")
            tbl.insert(0, tblPr)
        old = tblPr.find(W("tblBorders"))
        if old is not None:
            tblPr.remove(old)
        borders = OxmlElement("w:tblBorders")
        for side_name in ("top", "left", "bottom", "right", "insideH", "insideV"):
            borders.append(_border(side_name, "none"))
        _insert_ordered(tblPr, borders, TBLPR_ORDER)
        _set_child(tblPr, "jc", TBLPR_ORDER, val="center")
        _set_child(tblPr, "tblCaption", TBLPR_ORDER, val=FIG_TABLE_TAG)
        for tcb in list(tbl.iter(W("tcBorders"))):
            tcb.getparent().remove(tcb)
        rep.count("原稿用表格并排的图：去掉框线，图题在各自的图下方居中")
    pics, caps = figure_table_paras(tbl)
    for p in pics:
        tc = p.getparent()
        tcw = tc.find(W("tcPr") + "/" + W("tcW"))
        reset_ppr(p, S["figure"])
        set_ppr(p, "keepNext")        # 图与下一行的图题不分页
        if tcw is not None and tcw.get(W("w"), "").isdigit():
            fit_images(p, rep, limit=int(tcw.get(W("w"))) - CELL_MARGIN)
    for p in caps:
        reset_ppr(p, S["caption"])
        clean_runs(p, keep_rstyles, bold="drop")
    rep.count("并排的图（各自有图题）：无框线表格，图在上、图题在各自的图下方居中")


_SUB_CAPTION = re.compile(r"[（(][a-zA-Z\d][)）]")


def _unnumbered_where(blocks):
    """没有编号的公式在哪儿：前面一段的开头几个字。"""
    out = []
    for i, b in enumerate(blocks):
        if b.role == "equation" and b.kind == "p" and "\t" not in para_text(b.el):
            prev = next((norm(x.text) for x in reversed(blocks[:i]) if x.kind == "p" and norm(x.text)), "")
            out.append(f"“…{prev[-12:]}”之后")
    return f"（{'、'.join(out[:5])}{'等 %d 处' % len(out) if len(out) > 5 else ''}）" if out else ""


_M_EDGE = (qn("m:r"), qn("m:d"))


def hash_labels(blocks, rep):
    """Word 365 的公式编号写法“公式#(1)”（回车后编号自动靠右，存成只有一行的 eqArr）：编号拿到公式外面，按普通编号排。
    编号单独写成下一段（右对齐的一行“(4-3)”）的，接到公式后面。"""
    for b in blocks:
        for pr in b.el.iter(qn("m:eqArrPr")):        # 分段函数里的“最大分布”会把各行撑到整行宽，等号前的部分被挤到上一行
            if pr.getparent().getparent().tag != qn("m:oMath"):
                for x in pr.findall(qn("m:maxDist")):
                    pr.remove(x)
        if b.kind != "p" or b.role != "equation":
            continue
        for arr in list(b.el.iter(qn("m:eqArr"))):
            rows = arr.findall(qn("m:e"))
            if len(rows) != 1 or arr.getparent().tag != qn("m:oMath"):
                continue
            kids = [c for c in rows[0] if c.tag != qn("m:argPr")]
            at = next((k for k, c in enumerate(kids) if c.tag == qn("m:r") and "#" in "".join(
                t.text or "" for t in c.findall(qn("m:t")))), None)
            if at is None:
                continue
            t = next(t for t in kids[at].findall(qn("m:t")) if "#" in (t.text or ""))
            head, tail = t.text.split("#", 1)
            label = tail + "".join("(" + "".join(x.text or "" for x in c.iter(qn("m:t"))) + ")" if c.tag == qn("m:d")
                                   else "".join(x.text or "" for x in c.iter(qn("m:t"))) for c in kids[at + 1:])
            if not re.fullmatch(r"\s*" + EQ_LABEL.pattern, label):
                continue
            t.text = head
            for c in kids[at + 1:] + ([kids[at]] if not head else []):
                rows[0].remove(c)
            for c in [c for c in rows[0] if c.tag != qn("m:argPr")]:
                arr.addprevious(c)
            arr.getparent().remove(arr)
            b.el.append(make_run(" " + label.strip()))
            rep.count("Word 自带的公式编号（公式#(1)）换成和其他公式一样的编号")
    out, i = [], 0
    while i < len(blocks):
        b = blocks[i]
        out.append(b)
        i += 1
        if b.kind != "p" or b.role != "equation" or EQ_LABEL.search(para_text(b.el)) or has_field(b.el):
            continue
        j = next((k for k in range(i, len(blocks)) if blocks[k].role != "blank"), None)
        if j is None or blocks[j].kind != "p" or blocks[j].zone != b.zone or has_field(blocks[j].el) \
                or not re.fullmatch(EQ_LABEL.pattern, blocks[j].text.strip()):
            continue
        b.el.append(make_run(" " + blocks[j].text.strip()))
        for x in blocks[i:j + 1]:
            x.el.getparent().remove(x.el)
        i = j + 1
        rep.count("单独写成一行的公式编号接到公式后面")
    return out


# 同一行里的下一个图题：“图2-1 登录页面　　图2-2 注册页面”，中间隔着制表符或两个以上空格
_NEXT_CAPTION = re.compile(r"(?:(?<=\t)|(?<=[\s　]{2})|(?<=　))(续?)(图|表)[\s　]*(\d+(?:[.\-－—–]\d+)?)(?![\d.\-－—–])(?=[\s　:：.．]*[^\s　:：.．])"
                           r"(?![\s　]*(?:[中是为的和与及、，,]|所示|显示|表示|说明|可见|可知|给出|反映))")      # “　图7中的箭头……”是说明，不是另一个图题


def caption_marks(t):
    """图题行里每个图题的编号：[(整段的起点, 匹配)]。"""
    first = CAPTION_RE.match(t)
    if not first:
        return []
    return [(first.start(), first)] + [(m.start(), m) for m in _NEXT_CAPTION.finditer(t, first.end())
                                       if m.group(2) == first.group(2)]


def subfigure_rows(blocks, rep):
    """一段里并排几张图、下一段用空格或制表位写着“(a)……(b)……”或“图1 ……图2 ……”：换成并排图表格，图题落在各自的图下方。"""
    out, i = [], 0
    while i < len(blocks):
        b = blocks[i]
        out.append(b)
        i += 1
        if b.kind != "p" or b.role != "figure" or b.zone not in ("body", "appendix"):
            continue
        j = i
        while j < len(blocks) and blocks[j].kind == "p" and blocks[j].role == "blank":
            j += 1
        pics = [r for r in b.el.findall(W("r")) if r.find(W("drawing")) is not None and r.find(".//" + W("txbxContent")) is None]
        if j >= len(blocks) or len(pics) < 2 or norm(b.text) or blocks[j].kind != "p" or has_field(blocks[j].el):
            continue
        t = para_text(blocks[j].el)
        sub = bool(_SUB_CAPTION.match(t.strip()))
        cuts = ([m.start() for m in _SUB_CAPTION.finditer(t)] if sub else [a for a, _ in caption_marks(t)]) + [len(t)]
        if len(cuts) - 1 != len(pics):
            continue
        tbl, ps, caps = figure_table(len(pics))
        for r, p, cap, a, z in zip(pics, ps, caps, cuts, cuts[1:]):
            for br in r.findall(W("tab")):
                r.remove(br)
            p.append(r)
            cap.append(make_run(t[a:z].strip(" \t　；;，,")))
        b.el.addprevious(tbl)
        for x in [b] + blocks[i:j + 1]:
            x.el.getparent().remove(x.el)
        nb = Block(tbl, "tbl", "fig_tbl")
        nb.zone, nb.brk = b.zone, b.brk
        out[-1] = nb
        i = j + 1
        rep.count("并排的图：(a)(b) 子图题放到各自的图下方居中" if sub else "并排的图：写在同一行的几个图题放到各自的图下方居中")
    return out


def equation_table(math, label, style_id):
    """独立公式：无边框三栏表格，中栏是 Word 公式（显示模式、居中），右栏是编号（n）。
    math 是一个元素或元素列表；label 是编号文字，或原稿里编号部分的元素列表（含域、书签时原样搬过来）。
    比“制表位 + 行内公式”好：公式独占一个段落，Word / WPS / LibreOffice 都按显示模式排（分式、求和号不缩小）。"""
    label_text = label if isinstance(label, str) else "".join(t.text or "" for el in label for t in el.iter(W("t")))
    side = max(1100, text_width(label_text, 12) + 120)   # 编号栏放得下“（附录1-12）”，两侧等宽让公式居中
    import omml
    flat = "".join(omml.flat_text(om) for x in (math if isinstance(math, (list, tuple)) else [math])
                   for om in ([x] if x.tag == qn("m:oMath") else x.iter(qn("m:oMath"))))
    # Word 排显示公式时两边还要留出约 2 厘米，不够就折行：公式长时编号栏收到刚好放得下编号，再不够就不留左栏
    need = 1.04 * text_width(flat, 12) + 110 * len(re.findall(r"[=+−<>≤≥≈×±]", flat)) + 1100
    left = side
    if need > TEXT_WIDTH - 2 * side:
        left = side = text_width(label_text, 12) + 60
    if need > TEXT_WIDTH - 2 * side:
        left = 60
    widths = (left, TEXT_WIDTH - left - side, side)
    tbl = OxmlElement("w:tbl")
    tblPr = OxmlElement("w:tblPr")
    tbl.append(tblPr)
    _set_child(tblPr, "tblW", TBLPR_ORDER, w=TEXT_WIDTH, type="dxa")
    _set_child(tblPr, "jc", TBLPR_ORDER, val="center")
    borders = OxmlElement("w:tblBorders")
    for side_name in ("top", "left", "bottom", "right", "insideH", "insideV"):
        borders.append(_border(side_name, "none"))
    _insert_ordered(tblPr, borders, TBLPR_ORDER)
    _set_child(tblPr, "tblLayout", TBLPR_ORDER, type="fixed")
    mar = OxmlElement("w:tblCellMar")
    for side_name in ("left", "right"):
        e = OxmlElement("w:" + side_name)
        e.set(W("w"), "0")
        e.set(W("type"), "dxa")
        mar.append(e)
    _insert_ordered(tblPr, mar, TBLPR_ORDER)
    _set_child(tblPr, "tblLook", TBLPR_ORDER, val="0000", firstRow="0", lastRow="0", firstColumn="0",
               lastColumn="0", noHBand="1", noVBand="1")
    _set_child(tblPr, "tblCaption", TBLPR_ORDER, val=EQ_TABLE_TAG)
    grid = OxmlElement("w:tblGrid")
    for w in widths:
        gc = OxmlElement("w:gridCol")
        gc.set(W("w"), str(w))
        grid.append(gc)
    tbl.append(grid)
    tr = OxmlElement("w:tr")
    trPr = OxmlElement("w:trPr")
    trPr.append(OxmlElement("w:cantSplit"))
    tr.append(trPr)
    tbl.append(tr)
    for k, w in enumerate(widths):
        tc = OxmlElement("w:tc")
        tcPr = OxmlElement("w:tcPr")
        _set_child(tcPr, "tcW", TCPR_ORDER, w=w, type="dxa")
        _set_child(tcPr, "vAlign", TCPR_ORDER, val="center")
        tc.append(tcPr)
        p = OxmlElement("w:p")
        reset_ppr(p, style_id)
        set_ppr(p, "jc", val=("left", "center", "right")[k])
        if k == 1:
            for el in math if isinstance(math, list) else [math]:
                p.append(el)
        elif k == 2 and label:
            for el in [make_run(label)] if isinstance(label, str) else label:
                p.append(el)
        tc.append(p)
        tr.append(tc)
    return tbl


def equation_label(num):
    return f"（{num}）" if num else ""


def para_segments(p, stop=None):
    """段落文字按 run 切成 [(文字, 上下标)]，最多取前 stop 个字符（制表符当空格）。"""
    out, n = [], 0
    for r in iter_runs(p):
        va = r.find(W("rPr") + "/" + W("vertAlign"))
        va = va.get(W("val")) if va is not None else None
        text = "".join(" " if c.tag == W("tab") else "-" if c.tag == W("noBreakHyphen") else (c.text or "")
                       for c in r if c.tag in (W("t"), W("tab"), W("noBreakHyphen")))
        if stop is not None:
            text = text[:max(0, stop - n)]
        n += len(text)
        if text:
            out.append((text, va))
    return out


def _segment_lines(p, stop):
    """同 para_segments，按段内的软回车分行；空行不算。"""
    out, n = [[]], 0
    for r in iter_runs(p):
        va = r.find(W("rPr") + "/" + W("vertAlign"))
        va = va.get(W("val")) if va is not None else None
        for c in r:
            if c.tag == W("br"):
                out.append([])
            elif c.tag in (W("t"), W("tab"), W("noBreakHyphen")):
                text = " " if c.tag == W("tab") else "-" if c.tag == W("noBreakHyphen") else (c.text or "")
                text = text[:max(0, stop - n)]
                n += len(text)
                if text:
                    out[-1].append((text, va))
    return [x for x in out if norm("".join(t for t, _ in x))]


def _align_mark(src):
    """在第一个不在花括号里的等号前面加对齐标记 &。"""
    depth = 0
    for k, ch in enumerate(src):
        depth += (ch == "{") - (ch == "}")
        if ch in "=＝" and not depth:
            return src[:k] + "&" + src[k:]
    return "&" + src


def text_equation_to_table(p, style_id):
    """把 Word 里打成文字的公式（如“y = ax + b    (1)”）换成 Word 公式表格。返回新表格；不是文字公式返回 None。"""
    import omml
    if p.find(".//" + qn("m:oMath")) is not None or any(
            c.tag == W("object") for r in iter_runs(p) for c in r) or has_image(p):
        return None
    t = para_text(p)
    m = EQ_LABEL.search(t)
    body_len = len(t[:m.start() if m else len(t)].rstrip())    # 公式和编号之间的空格（含全角空格“　”）不进公式
    segs = para_segments(p, body_len)
    if not norm("".join(x for x, _ in segs)):
        return None
    lines = _segment_lines(p, body_len)
    if len(lines) > 1:                # 软回车分成几行的：一行一个式子，按等号对齐
        src = "\\begin{aligned}" + " \\\\ ".join(_align_mark(omml.text_to_latex(x)) for x in lines) + "\\end{aligned}"
    else:
        src = omml.text_to_latex(segs)
    try:
        math = omml.latex_to_omath_para(src)
    except omml.LatexError:
        para = omml._el("oMathPara")
        para.append(omml.fallback_omath("".join(x for x, _ in segs).strip()))
        math = para
    return equation_table(math, equation_label(m.group(1).replace("－", "-")) if m else "", style_id)


def math_equation_to_table(p, style_id):
    """原稿里 Word 公式（或 MathType 公式）后面手打编号“（1）”、排在同一段的，换成公式表格：
    公式居中、按显示模式排（同段有别的文字时 Word 按行内公式排，分式会缩小），编号靠右。
    返回新表格；段落里还有别的文字、或不止一个独立公式时返回 None。"""
    if not EQ_ONLY_LABEL.match(para_text(p)) or p.find(".//" + W("footnoteReference")) is not None:
        return None
    objs = [r for r in iter_runs(p) if any(c.tag == W("object") and _is_equation_object(c) for c in r)]
    maths = [c for c in p if c.tag in (qn("m:oMath"), qn("m:oMathPara"))]
    if len(list(p.iter(qn("m:oMath")))) != sum(1 if c.tag == qn("m:oMath") else len(c.findall(qn("m:oMath")))
                                               for c in maths) \
            or sum(1 for c in maths if c.tag == qn("m:oMathPara")) > 1 or not (objs or maths):
        return None
    if objs:
        content = [c for c in p.iter() if c in objs or c in maths]
    else:
        import omml
        para = omml._el("oMathPara")
        omml._el("jc", omml._el("oMathParaPr", para), val="center")
        for c in maths:
            for om in [c] if c.tag == qn("m:oMath") else c.findall(qn("m:oMath")):
                para.append(om)
        content = para
    if has_field(p) or p.find(".//" + W("bookmarkStart")) is not None:   # 编号是域、或有交叉引用指着它：原样搬
        for c in maths:
            if not objs and c.getparent() is p:       # 公式已经挪走，去掉剩下的空壳
                p.remove(c)
        t = para_text(p)
        strip_leading(p, len(t) - len(t.lstrip()))
        clean_runs(p)
        label = [c for c in p if c.tag != W("pPr") and not (isinstance(content, list) and c in content)]
    else:
        label = equation_label(EQ_LABEL.search(para_text(p)).group(1).replace("－", "-"))
    return equation_table(content, label, style_id)


def replace_span(p, a, b, new):
    """把段落文字的 [a, b) 换成 new（可跨 run），new 放进第一个被换掉的字所在的 run；a == b 时是插入，接在 a 前面那个字后面。"""
    off, done = 0, False
    for c in list(text_nodes(p)):
        s = (c.text or "") if c.tag == W("t") else "x"
        lo, hi = max(a - off, 0), min(b - off, len(s))
        if lo < hi or (a == b and not done and lo == hi == a - off):
            if c.tag == W("t"):
                c.text = s[:lo] + ("" if done else new) + s[hi:]
                c.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            elif done:
                c.getparent().remove(c)
            else:
                t = OxmlElement("w:t")
                t.text = new
                c.getparent().replace(c, t)
            done = True
        off += len(s)


def set_para_text(p, s):
    """把段落文字整体换成 s，保留第一个 run 的属性。"""
    first = True
    for c in list(text_nodes(p)):
        if first and c.tag == W("t"):
            c.text = s
            c.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            first = False
        else:
            c.getparent().remove(c)
    if first:
        prepend_text(p, s)


def make_run(text, bold=None, italic=None, vert=None, cjk_hint=True):
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    if cjk_hint and re.search(r"[⺀-鿿＀-￯“”‘’…—]", text):
        rf = OxmlElement("w:rFonts")
        rf.set(W("hint"), "eastAsia")
        rPr.append(rf)
    if bold:
        rPr.append(OxmlElement("w:b"))
        rPr.append(OxmlElement("w:bCs"))
    if italic:
        rPr.append(OxmlElement("w:i"))
        rPr.append(OxmlElement("w:iCs"))
    if vert:
        va = OxmlElement("w:vertAlign")
        va.set(W("val"), vert)
        rPr.append(va)
    if len(rPr):
        r.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    r.append(t)
    return r


def new_para(*runs):
    p = OxmlElement("w:p")
    for r in runs:
        p.append(r)
    return p


# ───────────────────────── 段落特征 ─────────────────────────

def _is_equation_object(obj):
    for el in obj.iter():
        if etree.QName(el).localname == "OLEObject":
            prog = el.get("ProgID", "")
            return prog.startswith("Equation") or "MathType" in prog
    return False


def has_image(p):
    for r in iter_runs(p):
        for c in r:
            name = etree.QName(c).localname
            if name in ("drawing", "pict", "AlternateContent"):
                return True
            if name == "object" and not _is_equation_object(c):
                return True
    return False


def has_picture(p):
    """真正的插图：嵌入型图形，或浮动的图片 / 图表 / 绘图画布 / 组合图形 / SmartArt / 嵌入对象。
    单独的浮动文本框、线条不算——模板里常见的“格式说明框”就是这种，不能把所在段落当成图。"""
    for r in iter_runs(p):
        for c in r:
            name = etree.QName(c).localname
            if name == "object" and not _is_equation_object(c):
                return True
            if name not in ("drawing", "pict", "AlternateContent"):
                continue
            names = {etree.QName(e).localname for e in c.iter() if isinstance(e.tag, str)}
            if names & {"pic", "chart", "wpc", "wgp", "imagedata", "group", "relIds"}:
                return True
            if "inline" in names and not names & {"txbx", "txbxContent"}:
                return True
    return False


def has_math(p):
    if p.find(".//" + qn("m:oMath")) is not None:
        return True
    return any(c.tag == W("object") and _is_equation_object(c) for r in iter_runs(p) for c in r)


_TALL_MATH = {"f", "nary", "m", "eqArr", "rad", "limLow", "limUpp", "groupChr", "borderBox", "sPre"}


def has_tall_math(p):
    """段落里嵌着比一行高的公式（分式、求和、矩阵、根式……或 MathType 对象）。"""
    for om in p.iter(qn("m:oMath")):
        if any(etree.QName(e).localname in _TALL_MATH for e in om.iter() if isinstance(e.tag, str)):
            return True
    return any(c.tag == W("object") and _is_equation_object(c) for r in iter_runs(p) for c in r)


def page_breaks(p):
    return [br for r in iter_runs(p) for br in r.findall(W("br")) if br.get(W("type")) == "page"]


def is_blank(p):
    if norm(para_text(p)) or has_image(p) or has_math(p):
        return False
    return all(p.find(".//" + W(t)) is None
               for t in ("object", "fldChar", "fldSimple", "footnoteReference", "endnoteReference"))


class Block:
    """文档主体里的一个顶层元素：段落(p)、表格(tbl) 或其他(other)。"""
    __slots__ = ("el", "kind", "role", "zone", "why", "brk")

    def __init__(self, el, kind, role="body", why=""):
        self.el, self.kind, self.role, self.why = el, kind, role, why
        self.zone, self.brk = "cover", False

    @property
    def text(self):
        if self.kind == "p":
            return para_text(self.el)
        if self.kind == "tbl":
            return "".join(t.text or "" for t in self.el.iter(W("t")))
        return ""


# ───────────────────────── 分区 ─────────────────────────
# zone 决定分节与页码：cover/decl 无页码；zh_abs/en_abs 罗马数字；toc 独立阿拉伯数字；其余从 1 起。

_ZONE_START = {"decl_title": "decl", "zh_title": "zh_abs", "zh_abs_heading": "zh_abs", "en_title": "en_abs",
               "en_abs_heading": "en_abs", "toc_heading": "toc", "toc": "toc", "toc_field": "toc",
               "ref_heading": "refs", "appendix_heading": "appendix", "ack_heading": "ack"}
_PRE_BODY = ("cover", "decl", "zh_abs", "en_abs", "toc")
_FRONT_ROLES = {"blank", "toc", "toc_heading", "toc_field", "zh_title", "zh_subtitle", "zh_abs_heading",
                "zh_keywords", "en_title", "en_abs_heading", "en_keywords"}
_NEUTRAL = {"figure", "other", "code", "blank"}


class ZoneTracker:
    """按文档顺序逐个喂入 role，返回该块所在的分区。"""

    def __init__(self):
        self.zone, self.seen_kw = "cover", False

    def feed(self, r):
        if r in _NEUTRAL:   # 图片、文本框、空段不说明“到了哪个部分”
            return self.zone
        if r in _ZONE_START:
            self.zone = _ZONE_START[r]
        elif r == "h1" and self.zone in _PRE_BODY:
            self.zone = "body"
        elif self.zone == "toc" and r not in _FRONT_ROLES:
            self.zone = "body"
        elif self.zone in ("zh_abs", "en_abs") and self.seen_kw and r not in _FRONT_ROLES:
            self.zone = "body"
        if r in ("zh_keywords", "en_keywords"):
            self.seen_kw = True
        elif r in ("zh_title", "zh_abs_heading", "en_title", "en_abs_heading"):
            self.seen_kw = False
        return self.zone


def compute_zones(blocks):
    zt = ZoneTracker()
    for b in blocks:
        b.zone = zt.feed(b.role)
    # 摘要和目录之间夹着的说明文字（没有一级标题）仍属于摘要，不算正文
    i = 0
    while i < len(blocks):
        if blocks[i].zone != "body":
            i += 1
            continue
        j = i
        while j < len(blocks) and blocks[j].zone == "body":
            j += 1
        prev = blocks[i - 1].zone if i else None
        if prev in ("zh_abs", "en_abs") and j < len(blocks) and blocks[j].zone == "toc" \
                and not any(b.role == "h1" for b in blocks[i:j]):
            for b in blocks[i:j]:
                b.zone = prev
        i = j
    # 空行归属于它后面的内容块：页首的空行要跟着标题一起换页
    nxt = None
    for b in reversed(blocks):
        if b.role == "blank":
            if nxt is not None:
                b.zone = nxt
        else:
            nxt = b.zone
    return blocks


# ───────────────────────── 样式 ─────────────────────────

def _rpr_xml(east=None, latin=None, size=None, bold=None):
    rPr = OxmlElement("w:rPr")
    if east or latin:
        rf = OxmlElement("w:rFonts")
        if latin:
            rf.set(W("ascii"), latin)
            rf.set(W("hAnsi"), latin)
            rf.set(W("cs"), latin)
        if east:
            rf.set(W("eastAsia"), east)
        rPr.append(rf)
    if bold is not None:
        for tag in ("b", "bCs"):
            el = OxmlElement("w:" + tag)
            if not bold:
                el.set(W("val"), "0")
            rPr.append(el)
    if size:
        for tag in ("sz", "szCs"):
            el = OxmlElement("w:" + tag)
            el.set(W("val"), str(int(size * 2)))
            rPr.append(el)
    return rPr


def _ppr_xml(jc=None, line=None, rule=None, before=None, after=None, before_lines=None, after_lines=None,
             first_chars=None, left_chars=None, keep_next=False, outline=None, tabs=None, snap=None,
             left=None, hanging=None, overflow=None, auto_gap=None):
    pPr = OxmlElement("w:pPr")
    if keep_next:
        pPr.append(OxmlElement("w:keepNext"))
        pPr.append(OxmlElement("w:keepLines"))
    if tabs:
        tb = OxmlElement("w:tabs")
        for val, pos, leader in tabs:
            t = OxmlElement("w:tab")
            t.set(W("val"), val)
            if leader:
                t.set(W("leader"), leader)
            t.set(W("pos"), str(pos))
            tb.append(t)
        pPr.append(tb)
    if overflow is not None:
        el = OxmlElement("w:overflowPunct")
        el.set(W("val"), "1" if overflow else "0")
        pPr.append(el)
    if auto_gap is not None:                 # 汉字和西文、数字之间自动空 1/4 字
        for tag in ("autoSpaceDE", "autoSpaceDN"):
            el = OxmlElement("w:" + tag)
            el.set(W("val"), "1" if auto_gap else "0")
            pPr.append(el)
    if snap is not None:
        el = OxmlElement("w:snapToGrid")
        el.set(W("val"), "1" if snap else "0")
        pPr.append(el)
    sp = OxmlElement("w:spacing")
    sp.set(W("before"), str(before or 0))
    sp.set(W("after"), str(after or 0))
    if before_lines is not None:
        sp.set(W("beforeLines"), str(before_lines))
    if after_lines is not None:
        sp.set(W("afterLines"), str(after_lines))
    if line:
        sp.set(W("line"), str(line))
        sp.set(W("lineRule"), rule or "auto")
    pPr.append(sp)
    ind = OxmlElement("w:ind")
    ind.set(W("left"), str(left if left is not None else int((left_chars or 0) * 2.4)))
    ind.set(W("leftChars"), str(left_chars or 0))
    if hanging:
        ind.set(W("hanging"), str(hanging))
        ind.set(W("hangingChars"), "0")
    else:
        ind.set(W("firstLine"), str(int((first_chars or 0) * 2.4)))
        ind.set(W("firstLineChars"), str(first_chars or 0))
    pPr.append(ind)
    el = OxmlElement("w:jc")
    el.set(W("val"), jc or "both")
    pPr.append(el)
    if outline is not None:
        el = OxmlElement("w:outlineLvl")
        el.set(W("val"), str(outline))
        pPr.append(el)
    return pPr


FOOTER_LIFT = 256                        # 页码下面留的高度（缇）：参考论文的页脚里页码下面还有一个空行
# 固定值 20 磅：规范“页面设置”写明全文“行距为固定值20磅”，没有另行规定行距的地方（含表格、脚注）都按它
EXACT20 = dict(line=400, rule="exact")
SINGLE = dict(line=240, rule="auto")     # 单倍行距
REF_HANG = 420                           # 参考文献悬挂缩进：两个五号字，“[n]”后接制表符
TOC_STEP = 420                           # 目录每级缩进：两个五号字（Word / WPS 目录的默认缩进）
CALIBRI = "Calibri"                      # 页码字体：规范只说用阿拉伯数字标注，字体字号照参考论文（Calibri 五号）

# key: (样式名, 新建时的 styleId, 段落属性, 字符属性)。全部基于 Normal。
STYLE_DEFS = {
    # 文档网格（每行 15.6 磅，见 _sect_xml）只让标题对齐：Normal 不对齐网格，其余样式继承它
    "normal":   ("Normal", "Normal", dict(jc="both", snap=False, **EXACT20), dict(east=SONG, latin=TNR, size=12)),
    "body":     ("论文正文", "XufeBody", dict(jc="both", first_chars=200, **EXACT20), {}),
    # 规范：中文摘要、关键词的“内容用小四号宋体”，字母、数字也用宋体（参考论文、学校模板都是这样）
    "abs":      ("摘要内容", "XufeAbstract", dict(jc="both", first_chars=200, **EXACT20), dict(latin=SONG)),
    "kw":       ("关键词内容", "XufeKeywords", dict(jc="left", **EXACT20), dict(latin=SONG)),
    # 英文摘要：规范没有要求首行缩进，照参考论文各段顶格
    "abs_en":   ("英文摘要内容", "XufeAbstractEn", dict(jc="both", **EXACT20), {}),
    # 标题的 2.5 / 2 / 1.5 倍行距对齐文档网格：行高 = 倍数 × 15.6 磅、文字在行内居中，标题上下空白大致相等
    # （不对齐网格时 Word 把多出的行距全放在文字下方，标题贴着上一段）。一、二级标题规范写“黑体”，编号数字也用黑体
    "h1":       ("heading 1", "Heading1", dict(jc="left", line=600, keep_next=True, outline=0, snap=True),
                 dict(east=HEI, latin=HEI, size=15, bold=False)),
    "h2":       ("heading 2", "Heading2", dict(jc="left", line=480, keep_next=True, outline=1, snap=True),
                 dict(east=HEI, latin=HEI, size=14, bold=False)),
    "h3":       ("heading 3", "Heading3", dict(jc="left", line=360, keep_next=True, outline=2, snap=True),
                 dict(east=SONG, latin=TNR, size=12, bold=True)),
    # 规范写“黑体”的题目、标题，里面的字母、数字也用黑体
    "title":    ("论文题目", "XufeTitle", dict(jc="center", **EXACT20),
                 dict(east=HEI, latin=HEI, size=16, bold=True)),
    "title_en": ("英文题目", "XufeTitleEn", dict(jc="center", **EXACT20),
                 dict(east=HEI, latin=TNR, size=16, bold=True)),
    "subtitle": ("论文副标题", "XufeSubtitle", dict(jc="center", **EXACT20), dict(east=HEI, latin=HEI, size=14)),
    # “摘要”规范写明单倍行距，对齐文档网格后占两格（31.2 磅）、文字居中；“Abstract”没有另外规定，按全文的固定值 20 磅
    "front":    ("摘要标题", "XufeFrontHeading", dict(jc="center", snap=True, **SINGLE), dict(east=HEI, latin=HEI, size=16)),
    "front_en": ("英文摘要标题", "XufeFrontHeadingEn", dict(jc="center", **EXACT20), dict(east=HEI, latin=TNR, size=16)),
    "plain":    ("无缩进正文", "XufePlain", dict(jc="left", **EXACT20), {}),
    "toc_head": ("目录标题", "XufeTocHeading",
                 dict(jc="center", before=400, after=400, before_lines=100, after_lines=100, **EXACT20),
                 dict(east=HEI, latin=HEI, size=16)),
    # 规范：目录“小四号宋体”，编号、西文、页码也用宋体（参考论文同）
    "toc1":     ("toc 1", "TOC1", dict(jc="both", tabs=[("right", TEXT_WIDTH, "dot")], **EXACT20), dict(latin=SONG)),
    "toc2":     ("toc 2", "TOC2", dict(jc="both", left=TOC_STEP, tabs=[("right", TEXT_WIDTH, "dot")], **EXACT20),
                 dict(latin=SONG)),
    "toc3":     ("toc 3", "TOC3", dict(jc="both", left=2 * TOC_STEP, tabs=[("right", TEXT_WIDTH, "dot")], **EXACT20),
                 dict(latin=SONG)),
    "figure":   ("图片", "XufeFigure", dict(jc="center", keep_next=True, **SINGLE), {}),
    "caption":  ("caption", "Caption", dict(jc="center", **EXACT20), dict(east=HEI, latin=TNR, size=10.5)),
    "tbl_text": ("表格文字", "XufeTableText", dict(jc="center", **EXACT20), dict(size=10.5)),
    "tbl_note": ("表注", "XufeTableNote", dict(jc="left", **EXACT20), dict(size=9)),
    "equation": ("公式", "XufeEquation",
                 # 公式不止一行高时固定行距会裁掉上下部分，用“最小值 20 磅”：单行公式仍是 20 磅，高的按实际高度
                 dict(jc="left", tabs=[("center", TEXT_WIDTH // 2, None), ("right", TEXT_WIDTH, None)],
                      line=400, rule="atLeast"), {}),
    # 代码也是正文、附录的内容：规范“正文小四号宋体”“附录……打印内容，用小四号宋体”。宋体的西文等宽，代码照样对得齐
    "code":     ("程序代码", "XufeCode", dict(jc="left", **EXACT20), dict(east=SONG, latin=SONG, size=12)),
    "back":     ("后置标题", "XufeBackHeading", dict(jc="center", outline=0, **EXACT20),
                 dict(east=HEI, latin=HEI, size=16)),
    "appendix": ("附录标题", "XufeAppendixHeading", dict(jc="left", outline=0, **EXACT20),
                 dict(east=HEI, latin=HEI, size=16)),
    "app_title": ("附录题目", "XufeAppendixTitle", dict(jc="center", **EXACT20), dict(east=HEI, latin=HEI, size=16)),
    # 附录内的小标题：规范未规定，按正文字号加粗、不进目录
    "app_sub":  ("附录小标题", "XufeAppendixSub", dict(jc="left", line=360, keep_next=True, snap=True),
                 dict(east=SONG, latin=TNR, size=12, bold=True)),
    "ref":      ("参考文献条目", "XufeReference",
                 # 不让标点溢出右边界：一行正好靠行末标点溢出才排得下时，Word 会把“[4]”后面的制表位压没，序号和作者贴在一起
                 # 规范的著录格式里标点、字母都紧接着排，不要 Word 自动加的中西文间距（参考论文同）
                 dict(jc="both", left=REF_HANG, hanging=REF_HANG, tabs=[("left", REF_HANG, None)], overflow=False,
                      auto_gap=False, **EXACT20),
                 dict(size=10.5)),
    # 二号字放不进 20 磅，单倍行距对齐文档网格占两格：两行标题相距 31.2 磅（参考论文同）
    "decl":     ("声明标题", "XufeDeclTitle", dict(jc="center", snap=True, **SINGLE),
                 dict(east=SONG, latin=TNR, size=22, bold=True)),
    # 声明正文：小四宋体；行距按规范“页面设置”的全文要求用固定值 20 磅（2027 届封皮模板是 1.4 倍，以规范为准）
    "decl_body": ("声明正文", "XufeDeclBody", dict(jc="both", first_chars=200, **EXACT20), {}),
    "footnote": ("footnote text", "FootnoteText", dict(jc="left", first_chars=200, snap=False, **EXACT20), dict(size=9)),
    "footer":   ("footer", "Footer", dict(jc="center", snap=False, after=FOOTER_LIFT, **SINGLE),
                 dict(east=SONG, latin=CALIBRI, size=10.5)),
    "header":   ("header", "Header", dict(jc="center", snap=False, **SINGLE), dict(size=9)),
}


def _find_style(styles_el, name):
    for st in styles_el.findall(W("style")):
        nm = st.find(W("name"))
        if st.get(W("type")) == "paragraph" and nm is not None and nm.get(W("val"), "").lower() == name.lower():
            return st
    return None


def ensure_styles(doc):
    """把规范要求写进样式表（已有同名样式则覆盖其定义），返回 key → styleId。"""
    styles_el = doc.styles.element
    ids = {st.get(W("styleId")) for st in styles_el.findall(W("style"))}
    out = {}

    normal = next((st for st in styles_el.findall(W("style"))
                   if st.get(W("type")) == "paragraph" and st.get(W("default")) in ("1", "true")), None)
    if normal is None:
        normal = _find_style(styles_el, "Normal")

    for key, (name, sid, ppr, rpr) in STYLE_DEFS.items():
        st = normal if key == "normal" else _find_style(styles_el, name)
        if st is None:
            while sid in ids:
                sid += "X"
            ids.add(sid)
            st = OxmlElement("w:style")
            st.set(W("type"), "paragraph")
            st.set(W("styleId"), sid)
            if sid.startswith("Xufe"):
                st.set(W("customStyle"), "1")
            nm = OxmlElement("w:name")
            nm.set(W("val"), name)
            st.append(nm)
            st.append(OxmlElement("w:qFormat"))
            styles_el.append(st)
        _drop(st, "pPr", "rPr", "basedOn", "next", "semiHidden", "unhideWhenUsed")
        out[key] = st.get(W("styleId"))
        anchor = st.find(W("aliases"))
        if anchor is None:
            anchor = st.find(W("name"))
        if key != "normal":
            based = OxmlElement("w:basedOn")
            based.set(W("val"), out["normal"])
            anchor.addnext(based)
            anchor = based
        st.append(_ppr_xml(**ppr))
        if rpr:
            st.append(_rpr_xml(**rpr))
        st.set("_next", "body" if key in ("h1", "h2", "h3", "body", "front", "back", "appendix", "app_title") else "")

    # 标题、正文回车后接“论文正文”，在空白模板里直接写就是对的格式
    for st in styles_el.findall(W("style")):
        nxt = st.attrib.pop("_next", None)
        if nxt:
            el = OxmlElement("w:next")
            el.set(W("val"), out[nxt])
            anchor = st.find(W("basedOn"))
            if anchor is None:
                anchor = st.find(W("name"))
            anchor.addnext(el)

    # 文档默认字体：避免主题字体（等线/Calibri）漏出来
    dd = styles_el.find(W("docDefaults"))
    if dd is None:
        dd = OxmlElement("w:docDefaults")
        styles_el.insert(0, dd)
    rpd = dd.find(W("rPrDefault"))
    if rpd is None:
        rpd = OxmlElement("w:rPrDefault")
        dd.insert(0, rpd)
    _drop(rpd, "rPr")
    rPr = _rpr_xml(east=SONG, latin=TNR)
    lang = OxmlElement("w:lang")
    lang.set(W("val"), "en-US")
    lang.set(W("eastAsia"), "zh-CN")
    rPr.append(lang)
    rpd.append(rPr)
    return out


def _keep_rstyles(doc):
    keep = set()
    for st in doc.styles.element.findall(W("style")):
        nm = st.find(W("name"))
        if st.get(W("type")) == "character" and nm is not None and nm.get(W("val"), "").lower() in (
                "hyperlink", "followedhyperlink", "footnote reference", "endnote reference",
                "annotation reference", "placeholder text"):
            keep.add(st.get(W("styleId")))
            # 只保留颜色、下划线、上标等，字体字号跟随所在段落（有的模板把超链接样式写死成宋体小四）
            rPr = st.find(W("rPr"))
            if rPr is not None:
                _drop(rPr, "rFonts", "sz", "szCs")
                if "hyperlink" in nm.get(W("val"), "").lower():      # 打印稿里的网址、链接和正文一样是黑字，不留蓝色下划线
                    _drop(rPr, "color", "u")
    return keep


def pin_hidden(doc):
    """靠字符样式隐藏的文字（MathType 的分节标记“公式章 2 节 1”就是这样藏起来的）直接标上隐藏：
    字符样式稍后会清掉，不标的话这些字会露出来，打印在标题和公式旁边。"""
    styles = {st.get(W("styleId")): st for st in doc.styles.element.findall(W("style"))}

    def hidden(sid):
        seen = set()
        while sid in styles and sid not in seen:
            seen.add(sid)
            v = styles[sid].find(W("rPr") + "/" + W("vanish"))
            if v is not None:
                return v.get(W("val")) not in ("0", "false")
            based = styles[sid].find(W("basedOn"))
            sid = based.get(W("val")) if based is not None else None
        return False

    ids = {sid for sid, st in styles.items() if st.get(W("type")) == "character" and hidden(sid)}
    for rs in list(doc.element.body.iter(W("rStyle"))) if ids else []:
        rPr = rs.getparent()
        if rs.get(W("val")) in ids and rPr.getparent().tag == W("r") and rPr.find(W("vanish")) is None:
            _set_child(rPr, "vanish", RPR_ORDER)


# ───────────────────────── 段落 / run 格式 ─────────────────────────

def reset_ppr(p, style_id, keep=()):
    """清掉段落的直接格式，只留样式引用（和 keep 中列出的属性），让样式说了算。"""
    old = p.find(W("pPr"))
    kept = []
    if old is not None:
        kept = [el for tag in keep for el in old.findall(W(tag))]
        p.remove(old)
    pPr = OxmlElement("w:pPr")
    p.insert(0, pPr)
    ps = OxmlElement("w:pStyle")
    ps.set(W("val"), style_id)
    pPr.append(ps)
    for el in kept:
        _insert_ordered(pPr, el, PPR_ORDER)
    return pPr


_SPECIAL_FONTS = re.compile(r"symbol|wingdings|webdings|mt extra|cambria math|euclid|marlett", re.I)
# 等宽字体：据此认出代码。排版时不保留（规范：正文、附录内容用宋体；宋体的西文也是等宽的，缩进照样对得齐）
MONO_FONTS = re.compile(r"consolas|courier|menlo|monaco|mono\b|source code|fira code|cascadia|lucida console|"
                        r"inconsolata|等宽", re.I)


def format_code(p, k, n, S, left=0, tab=720):
    """把段落排成代码块（共 n 行）的第 k 行：小四宋体、固定值 20 磅、左对齐、不缩进。
    left 是原稿用段落缩进表示的代码层级（缇）；行首的空格本来就在文字里，不用管。"""
    clean_runs(p, bold="drop")
    reset_ppr(p, S["code"])
    if n <= 25 and k < n - 1:              # 短代码不跨页断开（长的允许跨页）
        set_ppr(p, "keepNext")
    lines = para_lines(p)
    raw = para_text(p)
    tabs = len(re.match(r"[\t ]*", raw).group()) and raw[:len(raw) - len(raw.lstrip("\t "))].count("\t")
    if len(lines) == 1 and "\t" not in raw.lstrip("\t ") and tabs <= 8 \
            and left + tabs * (tab - 120) + sum(240 if ord(c) > 0x2e7f else 120 for c in lines[0].rstrip()) > TEXT_WIDTH:
        # 一行放不下：折下去的部分比本行多缩进两格（悬挂缩进），不顶到左边界，层级看得清
        hang = min(len(lines[0]) - len(lines[0].lstrip(" ")) - tabs, 40) * 120 + tabs * tab + 240
        set_ppr(p, "ind", left=left + hang, leftChars=0, hanging=hang, hangingChars=0)
        if tabs:                        # 悬挂缩进以内的默认制表位不起作用，行首的制表符会直接跳到悬挂处，比同级的行多缩进
            tb = OxmlElement("w:tabs")
            for x in range(1, tabs + 1):
                t = OxmlElement("w:tab")
                t.set(W("val"), "left")
                t.set(W("pos"), str(left + x * tab))
                tb.append(t)
            _insert_ordered(p.find(W("pPr")), tb, PPR_ORDER)
    elif left:
        set_ppr(p, "ind", left=left, leftChars=0, firstLine=0, firstLineChars=0)


def para_lines(p):
    """段落文字按格内 / 段内换行（Shift+Enter）拆成几行，Word 公式里的文字也算上（估宽度用）。"""
    out = [""]
    for c in p.iter(W("t"), W("tab"), W("br"), W("noBreakHyphen"), qn("m:t")):
        if c.tag == W("br"):
            out.append("")
        elif c.tag != W("tab") or c.getparent().tag == W("r"):      # pPr 里制表位的 w:tab 不算
            out[-1] += " " if c.tag == W("tab") else "-" if c.tag == W("noBreakHyphen") else (c.text or "")
    return out


# —— 用正文字体贴进来的代码 ——
# 每行归为：2 明显是代码，1 像代码，0 夹在代码中间可以接受，None 不是代码（含汉字的句子、标题、文献条目等）
_CODE_HARD = re.compile(
    r"^(?:(?:async\s+)?def\s+\w+\s*\(|class\s+\w+.*[:{]$|(?:from\s+[\w.]+\s+)?import\s+[\w.*{'\"]|"
    r"(?:if|elif|for|while|with|try|except|else|finally)\b.*:$|(?:if|for|while|switch|catch)\s*\(.*[){;]$|"
    r"(?:public|private|protected|static|final|void|int|long|float|double|char|bool|boolean|String|var|let|const|"
    r"function|package|using|namespace|struct)\s.*[;{(]$|#include\b|#define\b|//|/\*|\*/|<!--|"
    r"</?[A-Za-z][\w:-]*(?:\s[^<>]*)?/?>|@\w+(?:\(.*\))?$|[{}()\[\];,]+$|"
    r"(?:SELECT|FROM|WHERE|GROUP BY|ORDER BY|HAVING|VALUES|(?:LEFT |RIGHT |INNER )?JOIN|INSERT INTO|UPDATE|DELETE FROM|"
    r"CREATE (?:TABLE|INDEX|VIEW|DATABASE)|ALTER TABLE|DROP TABLE|UNION|LIMIT|AND|OR|ON)\b|--\s|"
    r"\$\s+[\w./]|(?:mvn|scp|ssh|systemctl|docker|docker-compose|sudo|apt-get|yum|npm|npx|yarn|pip3?|git|nohup|chmod|mkdir)\s+[\w./~\-]\S*(?:\s|$)(?!.*[.]$)|"
    r"[a-z][\w\-]*(?:\.[\w\-]+)+\s*=\s*\S*$)")
_CODE_HARD_LOWER = re.compile(r"^(?:select\s.+\sfrom\s|insert\s+into\s+\w+|create\s+table\s|delete\s+from\s+\w+\s)")
_CODE_SOFT = re.compile(
    r"^(?:#\s*\S|(?:return|yield|raise)\b|(?:break|continue|pass)$|(?:pip|npm|conda|python|java|git)\s+[\w./-]+)|"
    r"^[`\"\w]+\s+(?:INTEGER|INT|BIGINT|VARCHAR|CHAR|TEXT|REAL|FLOAT|DOUBLE|DECIMAL|DATE|DATETIME|TIMESTAMP|BOOLEAN|BLOB|"
    r"int|bigint|varchar|text|decimal|datetime|timestamp)\b|"
    r"^[A-Za-z_][\w.]*(?:\[[^\]]*\])*(?:\s*,\s*[A-Za-z_]\w*)*\s*(?:[-+*/]?=|:=)(?!=)\s*"
    r"(?:.*[A-Za-z_]\w*[(\[]|.*['\"]|.*[A-Za-z_]\w*\.[A-Za-z_]|(?:None|True|False|null|true|false)\b|.*,$|[\[{(])|"
    r"^[A-Za-z_][\w.]*\(.*\)[;:]?$|^\"[\w.$\-]+\"\s*:\s*\S|^[a-z_]+(?:\s+[^\s;]+)+;$|^[\w.\-]+/$")
_CODE_STRING = re.compile(r"'[^']*'|\"[^\"]*\"|(?:#|//|/\*|<!--|--\s).*$")
_CODE_TREE = re.compile(r"^[│┃|\s]*[├└┣┗][─━\-]|^[│┃](?:\s*[│┃])*$")           # 项目目录树
_CODE_NOT = re.compile(r"^(?:\d+(?:[.．]\d+)*[\s　、.．]|[\[［]\d+[\]］]|(?:[A-Z][a-z]+\s+)?(?:[a-z]+[\s,]+){6,}.*[.]$)")


def code_score(line):
    s = line.strip()
    if not s:
        return 0
    if _CODE_TREE.match(s):
        return 2
    if _CODE_NOT.match(s) or EQ_NUM.match(s) or re.search(r"[\u3400-\u9fff，。；：“”]", _CODE_STRING.sub("", s)):
        return None
    if _CODE_HARD.match(s) or _CODE_HARD_LOWER.match(s) or s[-1] == ";" and re.search(r"[=(]", s):
        return 2
    if _CODE_SOFT.match(s) or any(s.count(a) != s.count(b) for a, b in ("()", "[]", "{}")):
        return 1
    return 0


# —— 伪代码、配置文件 ——
_PSEUDO_FLOW = re.compile(r"^(?:\d{1,2}\s*[:：.]?\s*)?(?:for|while|if|else|elif|repeat|until|end\s?(?:for|while|if|function|procedure)?|return|"
                          r"function|procedure)\b(?!.*[。.]$)", re.I)
_PSEUDO_HEAD = re.compile(r"^(?:Input|Output|Require|Ensure|Initialize|输入|输出|初始化)\s*[:：]", re.I)
_PSEUDO_STEP = re.compile(r"^\d{1,2}\s*[:：]|←|:=")
_CONFIG_LINE = re.compile(r"^\s*(?:-\s+)?[A-Za-z_][\w.\-]*\s*:(?:\s+\S.{0,60})?$|^\s*-\s+[^\s。].{0,40}$", re.A)


def looks_pseudo(lines):
    """连续几行合起来像不像伪代码（输入、输出，for … do、end for、return，← 赋值）。"""
    body = [x.strip() for x in lines if x.strip()]
    flow = sum(1 for x in body if _PSEUDO_FLOW.match(x))
    ends = any(re.match(r"^(?:\d{1,2}\s*[:：.]?\s*)?(?:end\b|return\b|until\b)", x, re.I) for x in body)
    return len(body) >= 4 and flow >= 2 and ends


def pseudo_line(line):
    s = line.strip()
    return len(s) <= 90 and not s.endswith("。") and bool(_PSEUDO_HEAD.match(s) or _PSEUDO_FLOW.match(s) or _PSEUDO_STEP.search(s))


def pseudo_depth(line):
    """伪代码的一行让层数加几：for、while、if 开一层，end for、until 关一层。"""
    s = re.sub(r"^\d{1,2}\s*[:：.]?\s*", "", line.strip()).lower()
    if re.match(r"(?:end\b|end(?:for|while|if)\b|until\b)", s):
        return -1
    return 1 if re.match(r"(?:for|while|repeat|function|procedure)\b|if\b.*\bthen$", s) else 0


def looks_config(lines):
    """连续几行像 YAML 配置：全是“键: 值”，并且有一行只有键、下一行往里缩进。"""
    body = [x for x in lines if x.strip()]
    pad = lambda s: len(s) - len(s.lstrip())
    return len(body) >= 3 and any(a.rstrip().endswith(":") and pad(b) > pad(a) for a, b in zip(body, body[1:]))


def config_line(line):
    return bool(_CONFIG_LINE.match(line)) and not re.search(r"[\u3400-\u9fff]", line.split("#")[0])


def looks_code(scores):
    """连续几行（不含空行）合起来像不像代码：像的占一半以上，并且有三行像、其中一行明显是代码，或两行明显是代码。"""
    like = sum(1 for x in scores if x)
    return None not in scores and 2 in scores and like * 2 >= len(scores) and (like >= 3 or scores.count(2) >= 2)


def _direct_indent(p):
    """段落直接设的首行位置（左缩进 + 首行缩进 − 悬挂缩进，缇）。"""
    ind = p.find(W("pPr") + "/" + W("ind"))
    if ind is None:
        return 0
    def v(name, *alt):
        chars = ind.get(W(name + "Chars"))
        if chars and chars != "0":
            return int(int(chars) * 2.1)
        return int(float(next((ind.get(W(x)) for x in (name, *alt) if ind.get(W(x))), 0)))
    return v("left", "start") + v("firstLine") - v("hanging")


def format_code_blocks(blocks, S, rep, tab=720):
    """role 为 code 的连续段落（含中间的空行）排成代码块。tab：文档的默认制表位（缇）。"""
    i = 0
    while i < len(blocks):
        j = i
        while j < len(blocks) and blocks[j].role == "code" and blocks[j].kind == "p":
            j += 1
        if j == i:
            i += 1
            continue
        ps = [b.el for b in blocks[i:j]]
        indents = [_direct_indent(p) for p in ps]
        base = min((x for x, p in zip(indents, ps) if not is_blank(p)), default=0)
        for k, (p, x) in enumerate(zip(ps, indents)):
            format_code(p, k, len(ps), S, max(0, x - base), tab)
        rep.count("程序代码：小四宋体、固定值 20 磅、左对齐，缩进照原样，不套首行缩进")
        k = i - 1
        while k >= 0 and blocks[k].role == "blank" and blocks[k].kind == "p":
            k -= 1
        if k >= 0 and blocks[k].kind == "p" and blocks[k].role == "body" and len(norm(blocks[k].text)) <= 60 and re.search(
                r"^(?:算法|程序|代码|伪代码|清单)|[:：]$", norm(blocks[k].text)):       # “算法1 ……”“关键代码如下：”不孤零零留在页底
            for x in blocks[k:i]:
                set_ppr(x.el, "keepNext")
        i = j


def latin_fonts(rf):
    """run 的西文字体（ascii / hAnsi）：判断是不是等宽的代码字体只看它，复杂文种字体 cs 不影响显示。"""
    return " ".join(rf.get(W(k), "") for k in ("ascii", "hAnsi")) if rf is not None else ""


def clean_runs(p, keep_rstyles=(), bold="keep"):
    """去掉 run 上手工刷的字体/字号/颜色，交给段落样式。保留斜体、上下标、下划线。
    bold='keep' 保留加粗（正文里的强调），'drop' 去掉（标题/图表题是否加粗由规范决定）。"""
    for r in iter_runs(p):
        rPr = r.find(W("rPr"))
        if rPr is None:
            continue
        rf = rPr.find(W("rFonts"))
        fonts = " ".join(rf.attrib.values()) if rf is not None else ""
        if rf is not None and not _SPECIAL_FONTS.search(fonts):
            hint = rf.get(W("hint"))
            rPr.remove(rf)
            if hint == "eastAsia":
                _set_child(rPr, "rFonts", RPR_ORDER, hint="eastAsia")
        _drop(rPr, "sz", "szCs", "color", "highlight", "shd", "spacing", "w", "kern", "fitText")
        if r.getparent().tag == W("hyperlink"):
            _drop(rPr, "u")
        if bold == "drop":
            _drop(rPr, "b", "bCs")
        rs = rPr.find(W("rStyle"))
        if rs is not None and rs.get(W("val")) not in keep_rstyles:
            rPr.remove(rs)
        if not len(rPr):
            r.remove(rPr)


# 负数的负号：前面不是字母、数字、右括号（排除“2019-05”“A-1”“f(x)-1”这类连字符和减号），也不是单位、年份后的范围号
# （“2015年-2020年”“3级-5级”“3%-5%”），后面紧跟数字。改成减号“−”，后面加 Word 的“无宽度不间断”字符（U+200D），
# Word 就不会在负号后面断行（“−”留在行尾、数字跑到下一行）。紧跟汉字的多半是标签、范围里的连字符（“方案-2”“3台-5台”），
# 汉字是“为、到、降至”这类字样，或后面是小数、百分数、温度（“系数-0.35”“较上年-3%”）才算负号
NEG_NUMBER = re.compile(r"(?<![A-Za-z0-9_.)\]）}\u2212%％‰℃°-])(?<![\d一二三四五六七八九十百千][年月日时分秒岁元万亿千百级号章节页条款图表式度人次个天周季届台类组])"
                        r"(?:(?<![\u4e00-\u9fff])|(?<=[为是到至在于从与和或约达即取得比低过由及])|(?=.\d+(?:\.\d|\s*(?:[%％℃°度]|个百分点))))[-\u2212](?=\d)")
NO_BREAK = "\u200d"


def minus_signs(blocks, rep):
    """正文、表格里负数的负号统一成减号“−”，并和数字连排。"""
    n = 0
    for b in blocks:
        if b.kind not in ("p", "tbl") or b.zone not in ("zh_abs", "en_abs", "body", "appendix", "ack") or b.role == "code" \
                or b.kind == "tbl" and (_is_code_table(b.el) or is_equation_table(b.el)):
            continue
        for t in b.el.iter(W("t")):
            got, k = NEG_NUMBER.subn("\u2212" + NO_BREAK, t.text or "")
            if k:
                t.text = got
                n += k
    if n:
        rep.count("负数的负号改为减号“−”并与数字连排（避免在负号后断行）", n)


def place_units(blocks):
    """表比版心窄时，右上方的单位和表的右边线对齐，不伸到表外面。"""
    for i, b in enumerate(blocks):
        if b.role != "tbl_unit":
            continue
        t = next((x for x in blocks[i + 1:i + 3] if x.kind == "tbl"), None)
        tw = t.el.find(W("tblPr") + "/" + W("tblW")) if t is not None else None
        w = int(float(tw.get(W("w"), 0) or 0)) if tw is not None and tw.get(W("type")) == "dxa" else 0
        if not w and t is not None:                  # Word 新建的表不写总宽（auto），按各列宽合计
            cols = [int(g.get(W("w"), 0) or 0) for g in t.el.iter(W("gridCol"))]
            w = sum(cols) if cols and all(cols) else 0
        if 0 < w < TEXT_WIDTH - 100:
            set_ppr(b.el, "ind", right=(TEXT_WIDTH - w) // 2)


# 宋体里有、Times New Roman 里没有的符号：Word 会拿数学字体之类的来顶替，要注明按中文排（宋体）
_SONG_SYMBOLS = "∶∷∵∴∽≌≮≯⊙⊥∥∠⌒∝∧∨∪∈∮①-⑩⑴-⒇⒈-⒛☆★◆◇◎△"


def song_symbols(blocks, rep):
    """正文里的 ∶（比号）、∵、∠ 等符号用宋体，和两边的文字一致。"""
    n = 0
    for b in blocks:
        if b.zone not in ("zh_abs", "body", "appendix", "ack") or b.el is None or b.kind not in ("p", "tbl"):
            continue
        for t in list(b.el.iter(W("t"))):
            r = t.getparent()
            if r.tag != W("r") or not re.search(f"[{_SONG_SYMBOLS}]", t.text or ""):
                continue
            rPr = r.find(W("rPr"))
            rf = rPr.find(W("rFonts")) if rPr is not None else None
            if rf is not None and rf.get(W("hint")) == "eastAsia" or len([x for x in r if x.tag != W("rPr")]) != 1:
                continue
            for piece in re.findall(f"[{_SONG_SYMBOLS}]+|[^{_SONG_SYMBOLS}]+", t.text):
                nr = copy.deepcopy(r)
                nt = nr.find(W("t"))
                nt.text = piece
                nt.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                if re.match(f"[{_SONG_SYMBOLS}]", piece):
                    pr = nr.find(W("rPr"))
                    if pr is None:
                        pr = OxmlElement("w:rPr")
                        nr.insert(0, pr)
                    _set_child(pr, "rFonts", RPR_ORDER, hint="eastAsia")
                    n += 1
                r.addprevious(nr)
            r.getparent().remove(r)
    if n:
        rep.count("正文里的 ∶、∵、∠、① 等符号按中文用宋体（Times New Roman 里没有，Word 会用别的字体顶替）", n)


def force_font(p, east, latin, size, bold=None):
    """只改字体字号（不动段落布局），用于封面和声明签名行。"""
    for r in iter_runs(p):
        rPr = r.find(W("rPr"))
        if rPr is None:
            rPr = OxmlElement("w:rPr")
            r.insert(0, rPr)
        _set_child(rPr, "rFonts", RPR_ORDER, ascii=latin, hAnsi=latin, eastAsia=east, cs=latin)
        _set_child(rPr, "sz", RPR_ORDER, val=int(size * 2))
        _set_child(rPr, "szCs", RPR_ORDER, val=int(size * 2))
        if bold is not None:
            _drop(rPr, "b", "bCs")
            if bold:
                _insert_ordered(rPr, OxmlElement("w:b"), RPR_ORDER)
                _insert_ordered(rPr, OxmlElement("w:bCs"), RPR_ORDER)


def set_ppr(p, tag, **attrs):
    pPr = p.find(W("pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p.insert(0, pPr)
    return _set_child(pPr, tag, PPR_ORDER, **attrs)


# ───────────────────────── 标题编号 ─────────────────────────

_CN = "一二三四五六七八九十百零〇"
# 英语专业论文的章标题“Chapter One Introduction”“CHAPTER 2 Literature Review”：“Chapter One”是旧编号，换成“1”
EN_CHAP_NUM = r"(?i:one|two|three|four|five|six|seven|eight|nine|ten|eleven|twelve)|(?=[IVX])X?(?:IX|IV|V?I{0,3})"
HEADING_NUM = re.compile(
    r"^\s*(?:\d{1,2}[\.．、](?=(?:1[89]|20)\d\d年|\d{1,2}世纪)|\d{1,2}(?:[\.．]\d{1,2}){1,2}(?=[种类项])|第[%s\d]+[章节部分篇]|\d{1,2}(?:[-－—–]\d{1,2}){1,2}(?=[\s　]|[一-鿿])(?![年月日%%％个种类项岁人次天周倍至到])"
    r"|\d{1,2}(?:[\.．]\d{1,2})*[\.．、]?(?![\d年月日%%％个种类项])"
    r"|[%s]+[、\.．]|[（(][%s\d]+[)）]|%s)[\s　]*" % (_CN, _CN, _CN, r"(?:Chapter|CHAPTER)\s*(?:\d{1,2}|%s)(?![A-Za-z])[\s　]*[:：.．]?" % EN_CHAP_NUM))


# 紧跟在数字后面时，数字多半是题名的一部分（“2型糖尿病”“90后”“3维重建”“1+X证书”“10-K报表”）
_NUM_WORD = re.compile(r"[A-Za-z](?![A-Za-z])|[后型代维大次级元倍点期线号步阶座岁折流好强星轮度]")
_NUM_IDIOM = re.compile(r"(?:[2-5]D|[2-6]G|[47]P|[4-9]S|[34]C|4R|5W|[48]K)(?![A-Za-z])(?!公司|企业|集团|银行|语言)|[345]A(?=级|景区|广告)|\d{1,2}[型岁倍]")


_HAN_START = re.compile(r"[一-鿿“‘《（【「]")


def heading_gap(title):
    """编号和标题之间打不打空格：标题以汉字开头的不打（Word 自动留 1/4 字，参考论文、学校模板都是这样），
    以字母、数字开头的打一个（“2.3.1 Spark”，不打就连成一串了）。"""
    return "" if _HAN_START.match(title) else " "


def _numbered_run(items, k):
    """第 k 个标题所在的级别，别的标题是不是都按 1、2、3… 的顺序编了号（至少还有一个）。"""
    lv, n, seen = items[k][0], 0, 0
    for j, (l2, t2) in enumerate(items):
        if l2 < lv:
            n = 0
        elif l2 == lv:
            n += 1
            if j != k:
                if not re.match(r"\s*(?:\d{1,2}[.．])*%d(?!\d)" % n, t2):
                    return False
                seen += 1
    return seen > 0


def heading_numbers(items):
    """items：[(级别, 标题原文)]。返回每个标题开头的旧编号占几个字（0 表示没有编号）。
    “5G 时代”“3D打印”“2型糖尿病”“2.0版本”开头的数字是题名，不是编号：只写了数字、没有顿号句点的，
    要看同级的其他标题是不是也有编号、数字和它排第几对不对得上。"""
    ms = [None if _NUM_IDIOM.match(t.strip()) else HEADING_NUM.match(t) for _, t in items]

    def sure(t, m):
        """光看这一个标题就像是有编号的。"""
        return m is not None and not re.match(r"\s*(?:\d+[.．])*0+(?!\d)", m.group(0)) and (
            m.group(0)[-1:].isspace() or not m.group(0).strip().isdigit() or not _NUM_WORD.match(t[m.end():]))
    c, out = [0, 0, 0], []
    for k, ((lv, t), m) in enumerate(zip(items, ms)):
        c[lv - 1] += 1
        c[lv:] = [0] * (3 - lv)
        # 编号正好是这里该有的号，后面紧跟汉字：“3.1项目概况”“3个案研究”（本脚本排的标题编号后不打空格）。
        # 一级标题只有一个数字，要同级的标题都像有编号才算（“3种方法的比较”）
        pre = re.match(r"\s*" + r"[.．]".join(str(x) for x in c[:lv]) + r"(?=[一-鿿“‘《（【「])", t)
        if pre and (lv > 1 or _numbered_run(items, k)):
            out.append(pre.end())
            continue
        num = m.group(0).strip() if m else ""
        if not num or not re.fullmatch(r"\d{1,2}(?:[.．]\d{1,2})*", num):
            out.append(m.end() if m else 0)         # “第一章”“一、”“1.”“1-1”：写法本身就是编号
            continue
        others = [sure(t2, x) for j, ((l2, t2), x) in enumerate(zip(items, ms)) if l2 == lv and j != k]
        alike = sum(others) * 2 >= len(others) if others else None     # 同级的标题多半有编号
        rest, spaced = t[m.end():], m.group(0)[-1:].isspace()
        want = [str(x) for x in c[:lv]]
        got = re.split("[.．]", num)
        exact = [str(int(x)) for x in got] == want or len(got) == 1 and int(got[0]) == c[lv - 1]
        if "0" in [x.lstrip("0") or "0" for x in got] or not spaced and re.match(r"[+＋/\-－—]", rest):
            ok = False
        elif not spaced and _NUM_WORD.match(rest):
            ok = bool(alike) and exact
        elif len(got) > 1:
            ok = alike is not False or exact or len(got) == 3
        elif spaced:
            ok = bool(alike) or exact
        else:
            ok = exact or bool(alike) and abs(int(got[0]) - c[lv - 1]) <= 3
        out.append(m.end() if ok else 0)
    return out


def cn_int(s):
    """“十二”→12、“3”→3；认不出返回 None。"""
    if s.isdigit():
        return int(s)
    d = {x: i for i, x in enumerate("零一二三四五六七八九")}
    m = re.fullmatch(r"([一二三四五六七八九]?)(十?)([一二三四五六七八九]?)", s)
    if not s or not m or m.group(1) and m.group(3) and not m.group(2):
        return None
    return (d.get(m.group(1), 1) * 10 if m.group(2) else d.get(m.group(1), 0)) + d.get(m.group(3), 0)


def int_cn(n):
    d = "零一二三四五六七八九"
    return d[n] if n < 10 else ("" if n < 20 else d[n // 10]) + "十" + (d[n % 10] if n % 10 else "")


# “文献[3]中的图3”“《××》第2章”“Smith 等人的表1”：指的是别人的论文，不是本文的图表、章节
_OTHERS = re.compile(r"(?:[\]］】〕》]|et\s+al\.?|等人|等(?=\s*[（(]\d{4}|的|中的)|该[文书]|[原译]著?[文书]|文献)\s*(?:[（(]\d{4}[)）])?\s*"
                     r"(?:中|里|[文书]中|一[书文]|附录中)?\s*[的之]?\s*$", re.I)


def others_label(text, a, z, rep):
    """text[a:z] 是“图3”“第2章”这样的编号，前面的字样说明它指的是别人的论文：返回 True 并提示，编号不动。"""
    if not _OTHERS.search(text[:a].replace(NO_BREAK, "")):
        return False
    rep.warn(f"“{norm(text[max(0, a - 12):z])}”像是指别人的论文或著作，编号没有改；如果指的是本文，请按新编号改正")
    return True


def _sync_chapter_refs(doc, blocks, changes, rep):
    """标题改了编号以后，正文里的“第3章”“3.2节”跟着改。changes：[(级别, 旧编号文字, 新编号)]。"""
    chap, sect, named = {}, {}, False
    for lv, old, new in changes:
        num = re.sub(r"[\s　第章节部分篇、（）()]|[.．]$", "", old)
        if lv == 1 and re.fullmatch(r"\d+|[一二三四五六七八九十]+", num):
            chap.setdefault(cn_int(num), set()).add(int(new))
        elif lv > 1 and re.fullmatch(r"\d+(?:[.．\-－—–]\d+)+", num):
            sect.setdefault(re.sub(r"[．\-－—–]", ".", num), set()).add(new)
        elif lv > 1 and num:
            named = True                                  # “第一节”“（二）”：各章都有，光看正文分不清指哪一个
    chap = {k: v.copy().pop() for k, v in chap.items() if len(v) == 1 and k}
    sect = {k: v.copy().pop() for k, v in sect.items() if len(v) == 1}
    one = r"(?:\d{1,2}|[一二三四五六七八九十]{1,3})"
    rx = re.compile(r"第\s*(?P<c>%s(?:\s*[、，,和与及至到~～\-—–]\s*(?:第\s*)?%s)*)\s*章|(?<![\d.])(?P<s>\d{1,2}(?:\.\d{1,2}){1,2})(?=\s*小?节)" % (one, one))
    skip = {b.el for b in blocks if b.zone == "body" and b.role in ("h1", "h2", "h3")}
    paras, save = _text_paras(doc, [b for b in blocks if b.role not in ("ref_item", "code")], skip)
    n, vague = 0, []
    for p in paras:
        t, hits = para_text(p), []
        for m in rx.finditer(t):
            g = "c" if m.group("c") else "s"
            if g == "s":
                new = sect.get(m.group("s"), m.group("s"))
            else:
                def one_of(x):
                    v = cn_int(x.group(0))
                    w = chap.get(v, v)
                    return x.group(0) if w == v or w is None else str(w) if x.group(0).isdigit() else int_cn(w)
                new = re.sub(one, one_of, m.group("c"))
            if new != m.group(g) and not others_label(t, m.start(), m.end(), rep):
                hits.append((m.start(g), m.end(g), new))
        for a, z, new in reversed(hits):
            replace_span(p, a, z, new)
            n += 1
        if named:
            vague += [x.group(0) for x in re.finditer(r"第[一二三四五六七八九十]{1,3}(?:节|部分)|(?:上文|前文|本章|详?见)第?[（(][一二三四五六七八九十]{1,3}[)）]|"
                                                           r"(?:本文|上文|前文|见|[在如])第?[一二三四五六七八九十]{1,2}[（(][一二三四五六七八九十]{1,3}[)）]", t)]
    if n:
        save()
        rep.count("标题改了编号，正文里的“第N章”“N.N节”同步改了", n)
    if vague:
        rep.warn(f"标题编号已统一成 1 / 1.1 / 1.1.1，正文里还有按旧编号写的提法（{'、'.join(dict.fromkeys(vague[:8]))}），请改成新编号，如“1.2节”")


def renumber_headings(doc, blocks, rep):
    """把正文各级标题统一成 1 / 1.1 / 1.1.1（编号为普通文字，和标题的间隔见 heading_gap），正文里的“第3章”“3.2节”跟着改。"""
    c, changes = [0, 0, 0], []
    heads = [b for b in blocks if b.zone == "body" and b.role in ("h1", "h2", "h3")]
    ends = heading_numbers([(int(b.role[1]), para_text(b.el)) for b in heads])
    for b, end in zip(heads, ends):
        lv = int(b.role[1])
        c[lv - 1] += 1
        for k in range(lv, 3):
            c[k] = 0
        if lv > 1 and c[0] == 0:
            rep.warn(f"标题“{norm(b.text)[:20]}”出现在第一个一级标题之前，编号可能不对，请检查标题层级")
        number = ".".join(str(x) for x in c[:lv])
        old = para_text(b.el)
        title = old[end:] if end else old.lstrip()
        gap = heading_gap(title.strip())
        new = number + gap + title.strip()
        if end:
            changes.append((lv, old[:end], number))
        had_auto = b.el.find(W("pPr") + "/" + W("numPr")) is not None
        if has_field(b.el):
            rep.warn(f"标题“{norm(old)[:20]}”含域代码，未改动编号，请手动核对")
            continue
        if new != old or had_auto:
            strip_leading(b.el, end or len(old) - len(old.lstrip()))
            prepend_text(b.el, number + gap)
            if norm(new) != norm(old):
                rep.renumbered.append((old.strip()[:40], new[:40]))
            elif not gap and re.match(r"\s*[\d.]+[\s　]", old):
                rep.count("标题编号后面不打空格（Word 会自动留出 1/4 字的间隔）")
    _sync_chapter_refs(doc, blocks, changes, rep)


# ───────────────────────── 图表题 / 关键词 / 参考文献 ─────────────────────────

# 附录里的图表题前面带“附录1”（规范：附录中的图表另行编号，编号前加“附录1”字样）
CAPTION_RE = re.compile(r"^\s*(?:附录[0-9A-Za-z一二三四五六七八九十]{1,3}[\s　\-－]*|附)?(续?)(图|表)格?[\s　]*"
                        r"((?:[A-Z][\-－–—.．]?\d+(?![0-9A-Za-z])|\d+)(?:[\.\-－—–]\d+)*)[\s　:：\.．、]*")


SUBTITLE = re.compile(r"^\s*(?:论文)?副\s*标\s*题\s*[:：]\s*|^\s*(?:——|─{2}|－{2})\s*")
CHAP = r"\d+[\.\-－—–]\d+"


EQ_ONLY_LABEL = re.compile(r"^\s*[（(]%s\d+(?:[.\-－—–]\d+)?[)）]\s*$" % _APP_EQ)


def equation_layout(tbl):
    """排公式用的表格：不超过 3 行，每行最后一格只有编号（n），其余格没有文字、只有公式（Word 公式、公式对象或图片）。
    公式是图片的情况：新版 Word 另存为 .doc 时会把公式存成图片。"""
    rows = tbl.findall(W("tr"))
    if not rows or len(rows) > 3:
        return False
    for tr in rows:
        tcs = tr.findall(W("tc"))
        if len(tcs) < 2 or not EQ_ONLY_LABEL.match("".join(t.text or "" for t in tcs[-1].iter(W("t")))):
            return False
        if norm("".join(t.text or "" for tc in tcs[:-1] for t in tc.iter(W("t")))):
            return False
    return any(tbl.find(".//" + x) is not None for x in (qn("m:oMath"), W("object"), W("pict"), W("drawing")))


def equation_cells(tbl):
    """原稿自己用表格排的公式：不超过 3 行，每行恰好一格是公式（没有别的文字），最多一格是编号（n），其余格是空的。
    返回 [(公式所在格, 编号所在格或 None)]；有别的文字（是数据表）时返回 None。"""
    rows, out = tbl.findall(W("tr")), []
    if not rows or len(rows) > 3 or tbl.find(".//" + W("tc") + "//" + W("tbl")) is not None:
        return None
    for tr in rows:
        maths, label = [], []
        for tc in tr.findall(W("tc")):
            t = norm("".join(x.text or "" for x in tc.iter(W("t"))))
            eq = tc.find(".//" + qn("m:oMath")) is not None or any(_is_equation_object(o) for o in tc.iter(W("object")))
            if eq and (not t or re.fullmatch(r"[,，。.;；]", t)):
                maths.append(tc)
            elif eq and EQ_ONLY_LABEL.match(t) and not any(has_field(p) for p in tc.findall(W("p"))):
                maths.append(tc)
                label.append(tc)
            elif not eq and EQ_ONLY_LABEL.match(t):
                label.append(tc)
            elif t or eq:
                return None
        if len(maths) != 1 or len(label) > 1:
            return None
        out.append((maths[0], label[0] if label else None))
    return out


def _is_equation_block(b):
    """公式表格：本脚本排的（带标记），原稿里自己用表格排的公式，或公式是图片的排版表格。"""
    return b.kind == "tbl" and (is_equation_table(b.el) or equation_cells(b.el) is not None or equation_layout(b.el))


def convert_equation_tables(blocks, style_id, rep):
    """原稿自己用表格排的公式，换成和其他公式一样的公式表格（居中、编号靠右、编号用全角括号）。"""
    out = []
    for b in blocks:
        rows = equation_cells(b.el) if b.kind == "tbl" and b.zone in ("body", "appendix") else None
        if rows and is_equation_table(b.el) and all(
                len(tr.findall(W("tc"))) == 3 and m is tr.findall(W("tc"))[1] and lab in (None, tr.findall(W("tc"))[2])
                for tr, (m, lab) in zip(b.el.findall(W("tr")), rows)):
            rows = None          # 已经是本脚本排好的
        if not rows:
            out.append(b)
            continue
        import omml
        for mtc, ltc in rows:
            if mtc.find(".//" + qn("m:oMath")) is not None:
                content = omml._el("oMathPara")
                omml._el("jc", omml._el("oMathParaPr", content), val="center")
                for om in list(mtc.iter(qn("m:oMath"))):
                    content.append(om)
            else:
                content = [r for p in mtc.findall(W("p")) for r in iter_runs(p) if r.find(W("object")) is not None]
            label = ""
            if ltc is not None:
                lp = next(p for p in ltc.findall(W("p")) if norm(para_text(p)))
                m = EQ_LABEL.search(para_text(lp))
                label = equation_label(m.group(1).replace("－", "-")) if m and (ltc is mtc or not has_field(lp)
                                                                               and lp.find(".//" + W("bookmarkStart")) is None) else [c for c in lp if c.tag != W("pPr")]
            nb = Block(equation_table(content, label, style_id), "tbl", "eq_tbl")
            nb.zone, nb.brk = b.zone, b.brk
            b.brk = False
            b.el.addprevious(nb.el)
            out.append(nb)
        b.el.getparent().remove(b.el)
        rep.count("原稿用表格排的公式：统一成居中、编号（n）靠右", len(rows))
    return out


def _equation_label_paras(tbl):
    """公式表格每行最后一格里写着编号（n）的段落。"""
    out = []
    for tr in tbl.findall(W("tr")):
        for tc in reversed(tr.findall(W("tc"))):        # 一般在最后一格；也有写在左边、和公式同一格的
            got = [p for p in tc.findall(W("p")) if EQ_LABEL.search(para_text(p))]
            if got:
                out += got
                break
    return out


def _footnote_paras(doc):
    """(脚注部件, 根元素, [脚注里的段落])；没有脚注时返回 (None, None, [])。"""
    part = _footnotes_part(doc)
    if part is None:
        return None, None, []
    root = etree.fromstring(part.blob)
    return part, root, [p for f in root.findall(W("footnote")) if not f.get(W("type")) for p in f.findall(W("p"))]


def _text_paras(doc, blocks, skip):
    """可能写着“见表2”的段落：正文段落、表格单元格、脚注（skip 里的图表题、公式编号除外）。最后一项是存回脚注的函数。"""
    ps = [p for b in blocks if b.kind in ("p", "tbl") and b.zone not in ("cover", "decl")
          for p in ([b.el] if b.kind == "p" else b.el.iter(W("p"))) if p not in skip]
    part, root, notes = _footnote_paras(doc)
    def save():
        if part is not None:
            part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    return ps + notes, save


_SEQ_FIELD = re.compile(r"^\s*SEQ\b", re.I)
_LIST_SEP = r"\s*(?:[、,，和与及或至到~～—–]|以及)\s*"
_LIST_SEP_EN = r"\s*(?:,|and|or|&|to|-|–)\s*"
# 英语专业论文的英文正文：“Table 2”“Figures 3 and 4”“Fig. 5”。图题已改成“图N”“表N”，这些引用跟着改编号
EN_FIG_TBL = r"(?<![A-Za-z])(?:Figures?|Figs?\.?|Tables?|Tabs?\.?)(?=[\s　]*\d)"


def _en_others(label, text, end):
    """“Table 1 of Chen (2019)”“Figure 2 in Smith”：英文写的别人论文里的图表，编号不改。"""
    return label not in ("图", "表") and re.match(r"\s*(?:of|in|from)\s+(?:[A-Z][a-z]|the\s+(?:original|cited))", text[end:]) is not None


def en_kind(label):
    """图表引用的标签 → “图”/“表”：“图”“Figure”“Fig.”是图，“表”“Table”是表。"""
    return "图" if label[0] in "图Ff" else "表"


def _field_codes(p):
    """段落里各个域的指令。"""
    for fs in p.iter(W("fldSimple")):
        yield fs.get(W("instr"), "")
    stack = []
    for r in iter_runs(p):
        fc, it = r.find(W("fldChar")), r.find(W("instrText"))
        if fc is not None and fc.get(W("fldCharType")) == "begin":
            stack.append("")
        elif fc is not None and stack:
            if fc.get(W("fldCharType")) == "end":
                yield stack.pop()
        elif it is not None and stack:
            stack[-1] += it.text or ""


def unit_rows(blocks, rep):
    """表格第一行整行合并、写着“单位：万元”：单位拿到表格外面，标在右上方。"""
    out = []
    for b in blocks:
        if b.kind == "tbl" and b.zone in ("body", "appendix") and b.role not in ("eq_tbl", "fig_tbl"):
            rows = b.el.findall(W("tr"))
            got = [x for x in (norm("".join(t.text or "" for t in tc.iter(W("t")))) for tc in rows[0].findall(W("tc"))) if x] if len(rows) > 2 else []
            if len(got) == 1 and re.fullmatch(r"[（(]?(?:金额|计量|货币)?单位[:：].{1,16}", got[0]) and rows[0].find(".//" + W("vMerge")) is None:
                b.el.remove(rows[0])
                if not (out and out[-1].role == "tbl_unit"):
                    p = new_para(make_run(got[0]))
                    b.el.addprevious(p)
                    nb = Block(p, "p", "tbl_unit")
                    nb.zone, nb.brk, b.brk = b.zone, b.brk, False
                    out.append(nb)
                rep.count("写在表格第一行里的“单位：……”挪到表的右上方")
        out.append(b)
    return out


def chart_fonts(doc, rep):
    """Word 图表（插入 → 图表）里的文字：五号，中文宋体、西文 Times New Roman（规范对图中文字的要求）。"""
    A, C = ("{http://schemas.openxmlformats.org/drawingml/2006/%s}" % x for x in ("main", "chart"))
    n = 0
    for rel in doc.part.rels.values():
        if rel.is_external or not rel.reltype.endswith("/chart"):
            continue
        part = rel.target_part
        root = etree.fromstring(part.blob)
        before = etree.tostring(root, method="c14n")

        def dress(rp):
            rp.set("sz", "1050")
            for k in ("latin", "ea", "cs"):
                for x in rp.findall(A + k):
                    rp.remove(x)
            at = next((i for i, x in enumerate(rp) if x.tag in (A + "sym", A + "hlinkClick", A + "hlinkMouseOver", A + "rtl", A + "extLst")), len(rp))
            for k, face in reversed((("latin", "Times New Roman"), ("ea", "宋体"), ("cs", "Times New Roman"))):
                x = etree.Element(A + k)
                x.set("typeface", face)
                rp.insert(at, x)

        def tx_pr(tag_parent, after):
            """没有写字体的地方补一个 txPr，放在 after 列出的那些元素后面。"""
            t = etree.Element(C + "txPr")
            etree.SubElement(t, A + "bodyPr")
            etree.SubElement(t, A + "lstStyle")
            etree.SubElement(etree.SubElement(etree.SubElement(t, A + "p"), A + "pPr"), A + "defRPr")
            i = max((i for i, x in enumerate(tag_parent) if x.tag in {C + k for k in after}), default=-1)
            tag_parent.insert(i + 1, t)
        if root.find(C + "txPr") is None:
            tx_pr(root, ("date1904", "lang", "roundedCorners", "style", "clrMapOvr", "pivotSource", "protection", "chart", "spPr"))
        for title in root.iter(C + "title"):
            if title.find(C + "tx") is None and title.find(C + "txPr") is None:
                tx_pr(title, ("layout", "overlay", "spPr"))
        for r in root.iter(A + "r"):
            if r.find(A + "rPr") is None:
                r.insert(0, etree.Element(A + "rPr"))
        for p in root.iter(A + "p"):
            for tag in (A + "rPr", A + "defRPr", A + "endParaRPr"):
                for rp in p.iter(tag):
                    dress(rp)
        if etree.tostring(root, method="c14n") != before:
            part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            n += 1
    if n:
        rep.count("Word 图表里的文字统一成五号，中文宋体、西文 Times New Roman（规范：图中字体均为五号）", n)


def sequential_numbers(doc, blocks, rep):
    """规范要求图、表、公式全文顺序编号：把“图2-1”“（2-1）”改成“图1”“（1）”，正文、表格、脚注里的引用一起改。
    公式可能是段落，也可能排在表格里（编号在最后一格），按在文中出现的顺序一起编。
    题注编号是 SEQ 域（Word“插入题注”）的，先转成固定文字：分章编号的域一更新又会变回去。"""
    caps, items = [], []     # items：(段落元素, 角色)
    for b in blocks:
        if b.zone == "appendix":
            continue
        if b.role in ("fig_caption", "tbl_caption", "equation"):
            caps.append(b)
            items.append((b.el, b.role))
        elif _is_equation_block(b):
            items += [(p, "equation") for p in _equation_label_paras(b.el)]
        elif b.kind == "tbl" and is_figure_block(b.el):     # 并排图表格里的图题
            items += [(p, "fig_caption") for p in figure_table_paras(b.el)[1]]
    def labels(el, role):
        t = para_text(el)
        if role == "equation":
            m = re.search(r"[（(](\d+(?:[\.\-－—–]\d+)?)[)）]\s*$", t)
            return [(m, "式" if m else None)]
        return [(m, m.group(2)) for _, m in caption_marks(t)] or [(None, None)]         # 一行里可能写着两个图题
    found = [(el, role, *x) for el, role in items for x in labels(el, role)]
    for kind, name in (("图", "图题"), ("表", "表题"), ("式", "公式编号")):     # 一部分是域、一部分是手打的：更新域时只数域，编号会乱
        els = list(dict.fromkeys(el for el, _, m, k in found if m and k == kind))
        auto = [el for el in els if any(_SEQ_FIELD.match("".join(x)) for x in _field_codes(el))]
        if auto and len(auto) < len(els):
            for el in auto:
                unlink_in(el, _SEQ_FIELD)
            rep.count(f"{name}有的是“插入题注”的自动编号、有的是手打的，自动编号转成固定文字（Word 更新域时不数手打的，编号会乱）", len(auto))
    found = [(el, role, *x) for el, role in items for x in labels(el, role)]
    plain = _renumber_skips(doc, blocks, found, rep)
    if not any(m and re.fullmatch(CHAP, m.group(m.lastindex)) for _, _, m, _ in found) or plain:
        return
    if sum(unlink_in(el, _SEQ_FIELD) for el, _ in items):
        rep.count("题注、公式编号里的 SEQ 域转成固定文字（分章编号改成全文顺序编号后，域一更新又会变回去）")
    seq, new, put = {}, {}, []
    for el, role, m, kind in found:
        if not m:
            continue
        g = m.lastindex
        if not (role != "equation" and m.group(1)):      # “续表”沿用上一个编号
            seq[kind] = seq.get(kind, 0) + 1
        new[(kind, m.group(g))] = str(seq.get(kind, 1))
        put.append((el, m.start(g), m.end(g), new[(kind, m.group(g))]))
    for x in reversed(put):
        replace_span(*x)
    # “图2-1”“图2-1、2-2”“图2-1～图2-3”；公式的引用“式（2-1）”“模型（2-1）”“（2-1）”“式2-1”：括号里的编号对得上才改
    ref = re.compile(r"(图|表|%s)[\s　]*(%s)(?![\d\.\-－])|[（(]\s*(%s)(?=\s*[)）])|(?<=式)\s*(%s)(?![\d\.\-－])"
                     % (EN_FIG_TBL, CHAP, CHAP, CHAP))
    more = re.compile(_LIST_SEP + r"(%s)(?![\d\.\-－])" % CHAP)
    more_en = re.compile(_LIST_SEP_EN + r"(%s)(?![\d\.\-－])" % CHAP)
    paras, save = _text_paras(doc, blocks, {el for el, _ in items})
    n = 0
    for p in paras:
        t, hits = para_text(p), []
        for m in ref.finditer(t):
            g = m.lastindex
            if m.group(1) and _en_others(m.group(1), t, m.end()):
                continue
            kind = en_kind(m.group(1)) if m.group(1) else "式"     # 英文正文里的“Table 2-1”“Figure 3-2”也跟着改
            hits.append((m.start(g), m.end(g), (kind, m.group(g)), m.start()))
            nxt = (more if m.group(1) in ("图", "表") else more_en) if m.group(1) else None
            x = nxt.match(t, m.end()) if nxt else None
            while x:
                hits.append((x.start(1), x.end(1), (kind, x.group(1)), m.start()))
                x = nxt.match(t, x.end())
        for a, z, key, at in sorted(set(hits), reverse=True):
            if key in new and not (key[0] != "式" and others_label(t, at, z, rep)):
                replace_span(p, a, z, new[key])
                n += 1
    save()
    rep.count(f"图、表、公式的分章编号改为全文顺序编号（图1、表1、（1）…），正文、表格、脚注里的引用同步改了 {n} 处")


def _renumber_skips(doc, blocks, found, rep):
    """已经是全文顺序编号、但跳了号或先后颠倒的（图1、图2、图4），按出现的先后重新编号，引用一起改；有重号时分不清引用指哪个，
    只提示。返回 False（分章编号另行处理）。"""
    maps = {}
    for kind, name in (("图", "图"), ("表", "表"), ("式", "公式")):
        got = [(el, m) for el, role, m, k in found if m and k == kind and (kind == "式" or not m.group(1))]
        nums = [m.group(m.lastindex) for _, m in got]
        if not nums or not all(x.isdigit() for x in nums) or [int(x) for x in nums] == list(range(1, len(nums) + 1)) \
                or any(has_field(el) for el, _ in got):
            continue
        if len(set(nums)) != len(nums):
            rep.warn(f"正文里{name}的编号依次是 {'、'.join(nums[:12])}{'…' if len(nums) > 12 else ''}，有重复的："
                     f"规范要求按出现先后连续编号，重号分不清正文引用的是哪一个，请改好编号和引用后再跑一遍")
            continue
        maps[kind] = {x: str(k + 1) for k, x in enumerate(nums)}
    if not maps:
        return False
    rx = re.compile(r"(?<!录\d)(?<!录)(图|表|%s)[\s　]*(\d{1,3})(?![\d.．\-－年月%%％])|(?<=[式程型])[\s　]*[（(]\s*(\d{1,3})(?=\s*[)）])"
                    % EN_FIG_TBL)
    more = re.compile(_LIST_SEP + r"(\d{1,3})(?![\d.．\-－年月%％个张幅])")
    more_en = re.compile(_LIST_SEP_EN + r"(\d{1,3})(?![\d.．\-－])")
    paras, save = _text_paras(doc, [b for b in blocks if b.zone != "appendix"], {el for el, _, _, _ in found})
    cites = []
    for p in paras:
        t, hits = para_text(p), []
        for m in rx.finditer(t):
            g = m.lastindex
            if m.group(1) and (others_label(t, m.start(), m.end(), rep) or _en_others(m.group(1), t, m.end())):
                continue
            kind = en_kind(m.group(1)) if m.group(1) else "式"      # 英文正文里的“Table 2”“Figures 3 and 4”也跟着改
            hits.append((m.start(g), m.end(g), kind, m.group(g)))
            nxt = (more if m.group(1) in ("图", "表") else more_en) if m.group(1) else None
            x = nxt.match(t, m.end()) if nxt else None
            while x:
                hits.append((x.start(1), x.end(1), kind, x.group(1)))
                x = nxt.match(t, x.end())
        cites.append((p, sorted(set(hits), reverse=True)))
    for kind in list(maps):              # 正文提到了题注里没有的编号：可能有题注没认出来，贸然重排会对错号
        lost = sorted({int(old) for _, hits in cites for _, _, k, old in hits if k == kind and old not in maps[kind]})
        if lost:
            name = "公式" if kind == "式" else kind
            rep.warn(f"正文里{name}的编号依次是 {'、'.join(list(maps[kind])[:12])}{'…' if len(maps[kind]) > 12 else ''}，不连续，"
                     f"而正文又提到了没有找到的{name} {'、'.join(map(str, lost[:8]))}：请核对是漏了{name}还是写错了编号，改好后再跑一遍"
                     "（规范要求按出现先后连续编号），未自动处理")
            del maps[kind]
    for el, role, m, kind in reversed(found):
        if m and kind in maps and m.group(m.lastindex) in maps[kind]:
            replace_span(el, m.start(m.lastindex), m.end(m.lastindex), maps[kind][m.group(m.lastindex)])
    n = 0
    for p, hits in cites:
        for a, z, kind, old in hits:
            new = maps.get(kind, {}).get(old)
            if new and new != old:
                replace_span(p, a, z, new)
                n += 1
    save()
    for kind, mp in maps.items():
        moved = [f"{a}→{b}" for a, b in mp.items() if a != b]
        rep.count(f"{'公式' if kind == '式' else kind}的编号按出现先后改成连续编号（{'、'.join(moved[:8])}{'…' if len(moved) > 8 else ''}）")
    if maps:
        rep.count("重新编号后，正文、表格、脚注里的引用同步改了", n)
    return False


_APP_CN = "一二三四五六七八九十"
_APP_CAPTION = re.compile(r"^\s*(?:附录[\s　]*[0-9A-Za-z%s]{1,3}[\s　\-－—]*|附[\s　]*)?(续?)(图|表)格?[\s　]*"
                          r"((?:[A-Z][\-－–—.．]?\d+(?![0-9A-Za-z])|\d+)(?:[.\-－—–]\d+)*)" % _APP_CN)


def appendix_numbers(doc, blocks, rep):
    """规范：“如果有多个附录，依次编号为附录1，附录2”“附录中的图表公式另行编排序号，与正文分开，编号前加‘附录1’字样”。
    “附录A”“附录一”改成“附录1”，附录里的“表A-1”“表1”“（A-1）”改成“附录1表1”“（附录1-1）”，引用一起改。"""
    heads = [b for b in blocks if b.role == "appendix_heading"]
    if not heads or any(has_field(b.el) for b in heads):
        return
    items = []                # (元素, 角色, 第几个附录)
    names = {}                # 原来的标号（A、一、2）→ 第几个附录
    changed_heads = []
    k = 0
    for b in blocks:
        if b.zone != "appendix":
            continue
        if b.role == "appendix_heading":
            k += 1
            m = re.match(r"^附录(.{0,3}?)[:：、.．]*$", norm(para_text(b.el)))
            old = m.group(1) if m else ""
            new = f"附录{k}" if len(heads) > 1 or old else "附录"
            if old:
                names[old] = k
            if m and norm(para_text(b.el)) != new:
                changed_heads.append((para_text(b.el).strip(), new))
                set_para_text(b.el, new)
        elif b.role in ("fig_caption", "tbl_caption", "equation"):
            items.append((b.el, b.role, k))
        elif _is_equation_block(b):
            items += [(p, "equation", k) for p in _equation_label_paras(b.el)]
        elif b.kind == "tbl" and is_figure_block(b.el):
            items += [(p, "fig_caption", k) for p in figure_table_paras(b.el)[1]]
    seq, new, n_cap = {}, {}, 0      # new：(第几个附录, 类别, 原编号) → 新编号
    for el, role, k in items:
        t = para_text(el)
        m = EQ_LABEL.search(t) if role == "equation" else _APP_CAPTION.match(t)
        if not m:
            continue
        kind, old = ("式", m.group(1)) if role == "equation" else (m.group(2), m.group(3))
        if role == "equation" or not m.group(1):
            seq[(k, kind)] = seq.get((k, kind), 0) + 1
        num = str(seq.get((k, kind), 1))
        label = f"附录{k}-{num}" if kind == "式" else f"附录{k}{m.group(1)}{kind}{num}"
        new[(k, kind, old)] = num
        a, z = (m.start(1), m.end(1)) if kind == "式" else (m.start(), m.end())
        if norm(t[a:z]) != label:
            unlink_in(el, _SEQ_FIELD)
            replace_span(el, a, z, label)
            n_cap += 1
    if not changed_heads and not n_cap:
        return
    lab = "|".join(sorted(map(re.escape, names), key=len, reverse=True))
    letters = {str(x): v for x, v in names.items() if re.fullmatch(r"[A-Z]", x)}
    paras, save = _text_paras(doc, blocks, {el for el, _, _ in items} | {b.el for b in heads})
    zone_of, k = {}, 0
    for b in blocks:
        k += b.role == "appendix_heading"
        if b.zone == "appendix":
            for p in [b.el] if b.kind == "p" else b.el.iter(W("p")):
                zone_of[p] = k
    rx = re.compile((r"附录[\s　]*(?P<app>%s)(?![0-9A-Za-z%s般些样个种])(?:[\s　\-－—]*(?P<k1>图|表)[\s　]*(?P<n1>(?:[A-Z][\-－–—.．]?)?\d+(?:[.\-－]\d+)?))?|"
                     % (lab, _APP_CN) if lab else "")
                    + r"(?<!录)(?:附)?(?P<k2>图|表)[\s　]*(?P<n2>(?:[A-Z][\-－–—.．]?)?\d+(?:[.\-－]\d+)?)(?![\d.\-－])"
                      r"|[（(](?P<n3>(?:附录\d+[-－]|[A-Z][\-－–—.．]?)?\d+)(?=[)）])")
    n_ref = 0
    for p in paras:
        here, hits = zone_of.get(p), []
        for m in rx.finditer(para_text(p)):
            g = m.groupdict()
            if (g.get("app") or g["k2"]) and others_label(para_text(p), m.start(), m.end(), rep):
                continue
            if g.get("app"):
                a = names[g["app"]]
                text = f"附录{a}"
                if g["k1"]:
                    text += g["k1"] + new.get((a, g["k1"], g["n1"]), g["n1"])
                hits.append((m.start(), m.end(), text))
            elif g["k2"]:
                if re.search(r"附录[\s　]*\d{1,2}[\s　\-－—]*$", para_text(p)[:m.start()]):
                    continue                               # 已经写着“附录1表1”
                a = letters.get(g["n2"][0], here)          # “表B-1”按字母找附录；附录里写的“表1”是本附录的
                if m.group(0).startswith("附"):            # “见附表1”：明指附录里的表，只有一个附录有它时就是它
                    own = [x for x, kind, old in new if kind == g["k2"] and old == g["n2"]]
                    if len(own) > 1 and a not in own:
                        rep.warn(f"正文里的“{m.group(0)}”：有 {len(own)} 个附录都有编号 {g['n2']} 的{g['k2']}，分不清指哪一个，请改成“附录1{g['k2']}1”这样的写法")
                    a = a if a in own else own[0] if len(own) == 1 else None
                num = new.get((a, g["k2"], g["n2"])) if a else None
                if num:
                    hits.append((m.start(), m.end(), f"附录{a}{g['k2']}{num}"))
            elif g["n3"]:
                a = letters.get(g["n3"][0], here)
                num = new.get((a, "式", g["n3"])) if a else None
                if num and (g["n3"][0] in letters or re.search(r"[式程型由]$", para_text(p)[:m.start()])):
                    hits.append((m.start("n3"), m.end("n3"), f"附录{a}-{num}"))
        for a, z, text in reversed(hits):
            if para_text(p)[a:z] != text:
                replace_span(p, a, z, text)
                n_ref += 1
    save()
    if changed_heads:
        rep.count("附录按规范编号为附录1、附录2：" + "、".join(f"“{o}”→“{n}”" for o, n in changed_heads[:8]))
    if n_cap:
        rep.count("附录里的图、表、公式另行编号，编号前加“附录1”字样（规范）", n_cap)
    if n_ref:
        rep.count("“附录A”“表A-1”这类引用同步改成新的附录编号", n_ref)


CONT_CAPTION = re.compile(r"^\s*(?:附录[0-9A-Za-z一二三四五六七八九十]{1,3}[\s　\-－]*)?续\s*表\s*\d+")


def _row_text(tr):
    return norm("".join(t.text or "" for t in tr.iter(W("t"))))


def _cells_at(tr):
    """{起始列: 单元格}。"""
    out, at = {}, 0
    for tc in tr.findall(W("tc")):
        out[at] = tc
        gs = tc.find(W("tcPr") + "/" + W("gridSpan"))
        at += int(gs.get(W("val"))) if gs is not None else 1
    return out


def _merge_of(tc):
    v = tc.find(W("tcPr") + "/" + W("vMerge"))
    return None if v is None else v.get(W("val")) or "continue"


def split_merged_cells(rows, k):
    """在第 k 行前拆表，而这一行的单元格接着上面的纵向合并：从这一行重新起一个合并，文字照写一遍。"""
    for at, tc in _cells_at(rows[k]).items():
        if _merge_of(tc) != "continue":
            continue
        src = next((c for c in (_cells_at(tr).get(at) for tr in reversed(rows[:k])) if c is not None and _merge_of(c) == "restart"), None)
        if src is None:
            continue
        for p in tc.findall(W("p")):
            tc.remove(p)
        for p in src.findall(W("p")):
            tc.append(copy.deepcopy(p))
        tc.find(W("tcPr") + "/" + W("vMerge")).set(W("val"), "restart")


def _rejoin_merge(tbl, tr):
    """split_merged_cells 拆开的纵向合并，续表并回原表时接上。"""
    rows = tbl.findall(W("tr"))
    for at, tc in _cells_at(tr).items():
        last = _cells_at(rows[-1]).get(at)
        if _merge_of(tc) != "restart" or last is None or _merge_of(last) is None:
            continue
        src = next((c for c in (_cells_at(x).get(at) for x in reversed(rows)) if c is not None and _merge_of(c) == "restart"), None)
        words = lambda c: norm("".join(t.text or "" for t in c.iter(W("t"))))
        if src is not None and words(src) and words(src) == words(tc):
            tc.find(W("tcPr") + "/" + W("vMerge")).set(W("val"), "continue")
            for p in tc.findall(W("p"))[1:]:
                tc.remove(p)
            for r in [c for c in tc.find(W("p")) if c.tag != W("pPr")]:
                tc.find(W("p")).remove(r)


def merge_continued_tables(body):
    """“续表N”并回原表：表格 → [空段] → “续表N” → [空段] → 表格，把后一个表去掉重复的表头后接到前一个表上。
    修正已有论文前、以及 refresh 重新判断跨页前调用（版面变了，续表要重新加）。返回合并的个数。"""
    n = 0
    for cap in list(body.iter(W("p"))):
        if cap.getparent() is not body or not CONT_CAPTION.match(para_text(cap)):
            continue
        prev, nxt = cap.getprevious(), cap.getnext()
        gap_before, gap_after = [], []
        while prev is not None and prev.tag == W("p") and not norm(para_text(prev)) and not has_image(prev) \
                and prev.find(W("pPr") + "/" + W("sectPr")) is None:
            gap_before.append(prev)
            prev = prev.getprevious()
        while nxt is not None and nxt.tag == W("p") and not norm(para_text(nxt)) and not has_image(nxt) \
                and nxt.find(W("pPr") + "/" + W("sectPr")) is None:
            gap_after.append(nxt)
            nxt = nxt.getnext()
        if nxt is not None and nxt.tag == W("p") and len(norm(para_text(nxt))) <= 20 and nxt.getnext() is not None \
                and nxt.getnext().tag == W("tbl"):          # 续表题下面重复的单位行
            gap_after.append(nxt)
            nxt = nxt.getnext()
        if prev is None or nxt is None or prev.tag != W("tbl") or nxt.tag != W("tbl"):
            continue
        r1, r2 = prev.findall(W("tr")), nxt.findall(W("tr"))
        k = 0   # 续表开头重复的表头
        while k < len(r2) and k < len(r1) - 1 and _row_text(r2[k]) == _row_text(r1[k]):
            k += 1
        if k < len(r2):
            _rejoin_merge(prev, r2[k])
        for tr in r2[k:]:
            prev.append(tr)
        for el in gap_before + [cap] + gap_after + [nxt]:
            el.getparent().remove(el)
        n += 1
    return n


def normalize_caption(b, rep):
    old = para_text(b.el)
    m = CAPTION_RE.match(old)
    if not m:
        return
    if re.search(r"[\.\-－—–]", m.group(3)):
        rep.chapter_style_captions += 1
    if has_field(b.el):
        # 题注编号是域（自动编号），不改文字，只在编号域后面紧贴题名时补一个空格
        depth, seq_done = 0, False
        instr = ""
        head = []                          # 域前面的“图 ”（Word 把“图”和空格写成两个 run）：去掉空格，和手打的题注一样写成“图1”
        for r in iter_runs(b.el):
            if r.find(W("fldChar")) is not None:
                break
            head += r.findall(W("t"))
        if re.search(r"[图表][\s　]+$", "".join(t.text or "" for t in head)):
            for t in reversed(head):
                t.text = (t.text or "").rstrip()
                if t.text:
                    break
            rep.count("图表题的“图 1”写成“图1”")
        for r in iter_runs(b.el):
            fc = r.find(W("fldChar"))
            if fc is not None:
                kind = fc.get(W("fldCharType"))
                depth += {"begin": 1, "end": -1}.get(kind, 0)
                if kind == "end" and depth == 0 and "SEQ" in instr:
                    seq_done = True
                continue
            it = r.find(W("instrText"))
            if it is not None:
                instr += it.text or ""
                continue
            t = r.find(W("t"))
            if seq_done and depth == 0 and t is not None and t.text:
                title = t.text.lstrip(" \t\u3000:：.．、")
                if t.text != " " + title and title:
                    t.text = " " + title
                    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    rep.count("图表题编号与题名之间统一为一个空格")
                break
        return
    # 只改空白和标点，不整段重写：编号上可能有交叉引用的书签，空格写进书签里，更新域后引用会多出一个空格
    n, spans = m.end(3), []
    title = para_text(b.el)[m.end():].strip() or has_math(b.el)
    if old[n:m.end()] != (" " if title else ""):
        spans.append((n, m.end(), " " if title else ""))
    spans += [(a, z, "") for a, z in ((m.end(2), m.start(3)), (m.end(1), m.start(2)), (0, len(old) - len(old.lstrip())))
              if old[a:z]]
    for a, z, new in spans:
        if a == z:                         # 编号后面紧贴题名：空格加在题名开头
            off = 0
            for c in text_nodes(b.el):
                if off >= a and c.tag == W("t") and c.text:
                    c.text = new + c.text
                    c.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    break
                if off < a < off + len(c.text or "x"):
                    replace_span(b.el, a, a, new)
                    break
                off += len(c.text or "") if c.tag == W("t") else 1
        else:
            replace_span(b.el, a, z, new)
    if spans:
        rep.count("图表题编号与题名之间统一为一个空格")


def rebuild_keywords(b, english, rep):
    """关键词行：标签加粗；中文用分号分隔，英文用逗号分隔；末尾不加标点。"""
    p = b.el
    if has_field(p) or has_picture(p) or p.find(".//" + W("footnoteReference")) is not None:
        return
    old = para_text(p).strip()
    m = re.match(r"^[【\[［〔]?\s*(key\s*-?\s*words?|关键[词字]|主题词)\s*[】\]］〕]?\s*[:：]?\s*", old, re.I)
    if not m:
        return
    body = old[m.end():].strip().rstrip("。.;；,，、")
    parts = [x.strip() for x in re.split(r"[;；,，、]" if not english else r"[;；,，]", body) if x.strip()]
    if not english and len(parts) == 1:   # 中文关键词只用空格隔开的写法（“Random Forest”中间的空格不算）
        parts = [x for x in re.split(r"(?<=[\u4e00-\u9fff])[\s　]+|[\s　]+(?=[\u4e00-\u9fff])|　+", body) if x]
    marks = []                            # 每个字的上下标、斜体：CO₂、R² 重写后要留着
    for r in iter_runs(p):
        va, it = r.find(W("rPr") + "/" + W("vertAlign")), _is_on(r.find(W("rPr")), "i")
        for c in r:
            s = (c.text or "") if c.tag == W("t") else " " if c.tag in (W("tab"), W("br"), W("noBreakHyphen")) else ""
            marks += [(ch, va.get(W("val")) if va is not None else None, it) for ch in s]
    src, at, styled = "".join(x[0] for x in marks), 0, []
    for x in parts:
        k = src.find(x, at)
        styled.append([(v, i) for _, v, i in marks[k:k + len(x)]] if k >= 0 else [(None, False)] * len(x))
        at = k + len(x) if k >= 0 else at
    if english:
        cased = [cap_first(x) for x in parts]
        if cased != parts:
            rep.count("英文关键词的第一个字母改成大写，其余照原样（规范没有规定大小写）")
        parts = cased
    label = "Key Words:" if english else "关键词："
    sep = ", " if english else "；"
    content = sep.join(parts)
    looks = []
    for k, (x, st) in enumerate(zip(parts, styled)):
        looks += ([(None, False)] * len(sep) if k else []) + (st if len(st) == len(x) else [(None, False)] * len(x))
    for child in list(p):
        # 锚定在这段上的文本框（模板批注之类）保留，只重写文字
        if child.tag != W("pPr") and not (child.tag == W("r") and any(
                etree.QName(c).localname in ("drawing", "pict", "AlternateContent") for c in child)):
            p.remove(child)
    p.append(make_run(label, bold=True))
    if english:     # 标签后用制表符：悬挂缩进处就是第一个关键词的起点
        p.append(tab_run())
    a = 0
    for z in range(1, len(content) + 1):
        if z == len(content) or looks[z] != looks[a]:
            p.append(make_run(content[a:z], vert=looks[a][0], italic=looks[a][1]))
            a = z
    if (label + " " if english else label) + content != old:
        rep.count("英文关键词行规范化（Key Words 加粗、逗号分隔、末尾无标点）" if english
                  else "中文关键词行规范化（“关键词”加粗、分号分隔、末尾无标点）")
    rep.keywords["en" if english else "zh"] = len(parts)
    if not 3 <= len(parts) <= 5:
        rep.warn(f"{'英文' if english else '中文'}关键词有 {len(parts)} 个，规范要求 3—5 个")


# 英文虚词：数英文题目的实词时不算
_SMALL_WORDS = {"a", "an", "the", "and", "or", "nor", "but", "of", "in", "on", "at", "to", "for", "by", "with",
                "from", "as", "via", "vs", "per"}


def cap_first(kw):
    """英文关键词第一个字母大写（“Collaborative filtering”），后面的词照原样。"""
    w = kw.split(" ")[0]
    return kw[0].upper() + kw[1:] if w[:1].islower() and w == w.lower() else kw      # iPhone、mRNA、pH 的大小写不动


def tab_run():
    r = OxmlElement("w:r")
    r.append(OxmlElement("w:tab"))
    return r


KW_HANG = {False: 960, True: 1300}   # 关键词行悬挂缩进：“关键词：”4 个小四字；“Key Words:”约 65 磅


def keyword_layout(p, english):
    """关键词行悬挂缩进：转行与第一个关键词对齐。"""
    w = KW_HANG[english]
    set_ppr(p, "tabs")
    tabs = p.find(W("pPr") + "/" + W("tabs"))
    t = OxmlElement("w:tab")
    t.set(W("val"), "left")
    t.set(W("pos"), str(w))
    tabs.append(t)
    set_ppr(p, "ind", left=w, leftChars=0, hanging=w, hangingChars=0)


URL_RE = re.compile(r"https?[:：]|www\.|doi\.org", re.I)
REF_NUM = re.compile(r"^\s*(?:[\[［【〔]\s*\d+\s*[\]］】〕]|[（(]\s*\d+\s*[)）]|\d{1,3}\s*[\.、．)）](?!\d)|[①-⑳]|第\s*\d{1,3}\s*条(?=[\s　:：])|"
                     r"\d{1,3}(?=[\s　]+[A-Z\u4e00-\u9fff]))[\s　]*")


def _all_cites(p, top, cell_head=None):
    """段落里的文献引用，上角标的和还没设成上角标的都算：[(起, 止, 序号列表, 页码部分)]。判断和 superscript_citations 一致。"""
    text = para_text(p)
    if cell_head is not None and re.fullmatch(r"(?:%s[\s、，,]*)+" % CITE_RE.pattern, text.strip()) \
            and not re.search(r"文献|来源|出处|引用|作者|参考|依据", cell_head):
        return []
    quiet, marked = Report(), []                     # marked：标了“不是上角标”的字（Markdown 里转义的方括号）
    for r in iter_runs(p):
        va = r.find(W("rPr") + "/" + W("vertAlign"))
        n = sum(len(c.text or "") if c.tag == W("t") else 1 for c in r if c.tag in (W("t"), W("tab"), W("noBreakHyphen")))
        marked += [va is not None and va.get(W("val")) != "superscript"] * n
    lead = re.match(r"^[\s　]*[\[［【〔]\d+[\]］】〕](?=[\s　]*[^\s　，。、；：，.;:)）])", text)
    skip, up = _not_citations(text, top, quiet), {a for a, _, _, _ in _sup_cites(p)}
    out = []
    for m in CITE_RE.finditer(text):
        nums, a = _cite_numbers(m.group(0)), m.start()
        if a in up or a not in skip and not (lead and a < lead.end()) and nums and 1 <= min(nums) and max(nums) <= top \
                and not any(marked[a:m.end()]):
            out.append((a, m.end(), nums, (re.search(_CITE_PAGE + r"(?=\s*\S$)", m.group(0)) or [""])[0]))
    return out


def follow_ref_labels(doc, blocks, rep):
    """文献列表原来的序号跳号（删过一条）、重号或先后颠倒时，重新连续编号之前，先把正文的引用改成条目所在的位置，
    不然 [4] 会悄悄指到另一篇。返回 False：正文引用了列表里没有的序号，改了反而会指错，列表保持原来的序号。"""
    refs = [b for b in blocks if b.role == "ref_item"]
    labels = []
    for b in refs:
        m = None if b.el.find(W("pPr") + "/" + W("numPr")) is not None else REF_NUM.match(para_text(b.el))
        d = re.search(r"\d+", m.group(0)) if m else None
        labels.append(int(d.group(0)) if d else None)
    typed = [x for x in labels if x is not None]
    if not typed or all(x in (None, k) for k, x in enumerate(labels, 1)):
        return True
    top, spots = max(typed), {}
    where = {}                                       # 序号 → 条目的位置（重号取第一条）
    for k, x in enumerate(labels, 1):
        if x is not None:
            where.setdefault(x, k)
    twice = sorted({x for x in typed if typed.count(x) > 1})
    paras = []
    for b in blocks:
        if b.zone not in ("body", "appendix") or b.kind not in ("p", "tbl") or b.role == "code":
            continue
        if b.kind == "p":
            paras.append((b.el, None))
            continue
        rows = b.el.findall(W("tr"))
        heads = [_row_text(tc) for tc in rows[0].findall(W("tc"))] if rows else []
        paras += [(p, heads[k] if k < len(heads) else "") for tr in rows for k, tc in enumerate(tr.findall(W("tc"))) for p in tc.iter(W("p"))]
    part, root, notes = _footnote_paras(doc)
    paras += [(p, None) for p in notes]
    if any(re.search(r"ADDIN", "".join(x.text or "" for x in p.iter(W("instrText")))) for p, _ in paras if CITE_RE.search(para_text(p))):
        return True                                  # 文献管理软件插入的引用：序号由软件管
    bound = max(top, len(refs))
    for p, head in paras:
        for m in reversed(list(_CITE_RANGE.finditer(para_text(p)))):
            if 1 <= int(m.group(1)) < int(m.group(2)) <= bound:
                replace_span(p, m.start(), m.end(), f"[{m.group(1)}-{m.group(2)}]")
        got = _all_cites(p, bound, head)
        if got:
            spots[p] = got
    cited = sorted({x for got in spots.values() for _, _, nums, _ in got for x in nums})
    if twice and cited and top < cited[-1] <= len(refs):
        rep.warn(f"参考文献分组各自从 [1] 起编号，而正文引用到了 [{cited[-1]}]：按整个列表从上到下数的次序理解，请核对几处引用有没有指对")
        return True
    lost = [x for x in cited if x not in where]
    if lost:
        rep.warn(f"正文引用了 {'、'.join(f'[{x}]' for x in lost[:8])}，参考文献列表里却没有这个序号（列表的序号是 "
                 f"{'、'.join(map(str, typed[:12]))}{'…' if len(typed) > 12 else ''}）：补上漏掉的文献或改正引用后再跑一遍。这次没有动参考文献的序号和次序，免得引用指错")
        return False
    vague = [x for x in cited if x in twice]
    if vague:
        rep.warn(f"参考文献列表里 {'、'.join(f'[{x}]' for x in vague[:8])} 出现了不止一次，分不清正文引用的是哪一条：先按第一条处理，请核对")
    moved = [f"[{x}]→[{where[x]}]" for x in cited if where[x] != x]
    if moved:
        for p, got in spots.items():
            for a, z, nums, page in reversed(got):
                if any(where[x] != x for x in nums):
                    replace_span(p, a, z, _cite_text([where[x] for x in nums], page))
        if part is not None:
            part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        rep.count(f"参考文献列表的序号跳号、重号或颠倒，改成连续编号，正文里的引用跟着改（{'、'.join(moved[:8])}{'…' if len(moved) > 8 else ''}）")
    return True


def renumber_references(blocks, rep, keep=False):
    """参考文献统一成“[n]＋制表符”，连续编号。keep：保留原来的序号，只统一写法（见 follow_ref_labels）。"""
    n = foreign = 0
    for b in blocks:
        if b.role != "ref_item":
            continue
        n += 1
        old = para_text(b.el)
        m = REF_NUM.match(old)
        rest = old[m.end():] if m else old.lstrip()
        if re.match(r"[A-Za-z]", rest):
            foreign += 1
        no = n
        if keep:
            d = re.search(r"\d+", m.group(0)) if m else None
            if d is None:
                continue
            no = int(d.group(0))
            rep.ref_top = max(rep.ref_top, no)
        new_prefix = f"[{no}]\t"   # 序号后接制表符，对齐悬挂缩进
        pPr = b.el.find(W("pPr"))
        auto = pPr is not None and pPr.find(W("numPr")) is not None
        if has_field(b.el) and not auto:
            continue
        if auto or old[:len(old) - len(rest)] != new_prefix:
            strip_leading(b.el, len(old) - len(rest))
            prepend_text(b.el, new_prefix[:-1])
            _tab_after_prefix(b.el, new_prefix[:-1])
            rep.count("参考文献序号统一写成 [n]" if keep else "参考文献序号统一为 [1] [2] … 连续编号")
    rep.ref_count, rep.ref_foreign = n, foreign
    rep.ref_top = max(rep.ref_top, n)


def _tab_after_prefix(p, prefix):
    """在段首的“[n]”后插入制表符（同一个 run 里：<w:t>[n]</w:t><w:tab/><w:t>正文</w:t>）。"""
    for t in p.iter(W("t")):
        if (t.text or "").startswith(prefix):
            rest = t.text[len(prefix):]
            t.text = prefix
            tab = OxmlElement("w:tab")
            t.addnext(tab)
            if rest:
                t2 = OxmlElement("w:t")
                t2.text = rest
                t2.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                tab.addnext(t2)
            return


# Times New Roman 里明显比一般字母宽或窄的字符（以字号为 1）
_WIDE_LATIN = {"%": 0.83, "@": 0.92, "&": 0.78, "m": 0.78, "w": 0.72, "M": 0.89, "W": 0.94, "I": 0.33, "J": 0.39,
               **{c: 0.56 for c in "+=<>±×÷−~"}, "*": 0.5, "#": 0.5, "$": 0.5, **{c: 0.28 for c in "ijlt.,:;/"}, **{c: 0.33 for c in "fr()[]-"}}


_IDEO = r"[\u3400-\u9fff]"
_AUTO_GAP = re.compile(rf"(?<={_IDEO})(?=[A-Za-z0-9])|(?<=[A-Za-z0-9])(?={_IDEO})")


def text_width(s, size=10.5):
    """估算一段文字排成一行的宽度（缇，默认五号字）：汉字 1 字宽，西文按 Times New Roman 的大致字宽。"""
    if isinstance(s, _Pic):
        return s.w
    em = size * 20
    w = 0.0
    w += 0.25 * em * len(_AUTO_GAP.findall(s))     # Word 在汉字和西文、数字之间自动空 1/4 字：“10月”“2025年同比”
    for ch in s:
        if unicodedata.east_asian_width(ch) in ("W", "F"):
            w += em
        elif ch in "\u200b\u200c\u200d\u2060":
            continue
        elif ch.isspace():
            w += em * 0.25
        elif ch in _WIDE_LATIN:
            w += em * _WIDE_LATIN[ch]
        elif ch.isdigit() or ch.islower():
            w += em * 0.5
        elif ch.isupper():
            w += em * 0.67
        elif ch.isascii():
            w += em * 0.33
        else:
            w += em * 0.6
    return int(w)


CELL_MARGIN = 216   # Word 默认单元格左右边距各 0.19 厘米


# ── 表格列宽 ──
# 长短不一的列用等宽（python-docx、Word 新建表格的默认）容易把短列撑空、长列和表头挤成好几行。
# 这里按内容估列宽（五号字，字宽见 text_width；单元格左右边距共 216 缇），表格占满版心：
# 放得下时各列按单行所需宽度比例分配；放不下时找最少的折行数 k，使每列都能折成 k 行以内，剩下的宽度按需要分配。
CELL_PAD = CELL_MARGIN + 40
SLIM_MARGIN = 120   # 差一点点就能每格排成一行时用：左右边距各 0.1 厘米
TIGHT_MARGIN = 60   # 列太多、放不下时把单元格左右边距收到各 0.05 厘米
HEAD_MAX = 12 * 210                  # 表头不超过 12 个字时，列宽尽量够它排成一行
HEAD_WRAP_GAIN = 2                   # 让表头折行能省下超过 2 行时，才折表头
_CJK_CH = "\u2e80-\u9fff\u3000-\u303f\uff00-\uffef"
_PIECE = re.compile(rf"[（《【〔［「〈“‘]*(?:[{_CJK_CH}]|[^\s\u200b{_CJK_CH}]+)[），。、；：？！》】〕］」〉”’]*|[\s\u200b]+")
# 汉字逐字可断，空格（含零宽空格）处可断，连续的西文不断开；前括号不落在行尾，后括号、标点不落在行首


class _Head(str):
    """表头里的文字：列太多、放不下时可以在斜杠后面折行。"""


class _Pic(str):
    """单元格里的图片：w 是宽度（缇），不能折行。"""


def _pieces(text):
    if isinstance(text, _Pic):
        return [text]
    return [type(text)(x) for x in _PIECE.findall(text)]


def wrapped_lines(text, width):
    """文字在宽 width（缇）的单元格里折成几行。"""
    n, cur, last = 1, 0, ""
    for piece in _pieces(text):
        w = text_width(piece)
        if cur and not isinstance(piece, _Pic) and _AUTO_GAP.search(last + piece[:1]):
            cur += 0.25 * 210
        last = piece[-1:] if not isinstance(piece, _Pic) else ""
        if cur and cur + w > width and not piece.isspace():
            n, cur = n + 1, w
        else:
            cur += w
        if w > width > 0 and not piece.isspace():      # 一个词比整格还宽：从中间断开
            more = int((w - 1) // width)
            n, cur = n + more, w - more * width
    return n


def _room(text, k):
    """占位：宽度是 text 折成不超过 k 行所需的最小宽度。"""
    out = _Pic("　")
    out.w = _fit([text], k, max([text_width(p) for p in _pieces(text) if not p.isspace()], default=0), text_width(text) + 20) if text else 0
    return out


def _fit(texts, k, lo, hi):
    """让 texts 里每段文字都折成不超过 k 行所需的最小宽度（hi 一定够用）。"""
    while hi - lo > 20:
        mid = (lo + hi) // 2
        if all(wrapped_lines(t, mid) <= k for t in texts):
            hi = mid
        else:
            lo = mid
    return hi


def _content_widths(cols, pad=CELL_PAD):
    """每列一行放得下所需的宽度，和不把数字、单词从中间断开所需的最小宽度。"""
    want = [max([text_width(t) for t in c], default=0) + pad for c in cols]
    need = [max([text_width(p) for t in c for p in _pieces(t) if not p.isspace()], default=0) + pad for c in cols]
    return want, need


def column_widths(cols, heads=None, total=None, pad=CELL_PAD):
    """各列宽度（缇）。cols：每列里各单元格的文字（格内换行的每行算一条）；heads：每列表头的文字。
    内容短的列尽量排成一行（“受教育年限”不折成“受教育年 / 限”），余下的宽度给文字长的列。"""
    total = total or TEXT_WIDTH
    want, need = _content_widths(cols, pad)
    if sum(want) <= total:
        return [int(w * total / sum(want)) for w in want]
    n = max([len(c) for c in cols], default=0)
    even = all(len(c) == n for c in cols)               # 每列的格数一样（没有合并单元格）才能逐行算表高
    best = None
    # 先按表头排成一行分；文字长的列因此被压窄、表格高出好几行时，再试表头也可以折行的分法
    for keep, whole in [(k, True) for k in range(len(cols))] + [(k, False) for k in range(len(cols)) if heads and even]:
        short = sorted(range(len(cols)), key=lambda j: want[j])[:keep]     # 最短的 keep 列保证一行放得下，其余的分剩下的宽度
        rest = [j for j in range(len(cols)) if j not in short]
        left = total - sum(want[j] for j in short)
        if left < sum(need[j] for j in rest) and keep:
            continue
        sub = _spread([cols[j] for j in rest], [heads[j] for j in rest] if heads and whole else None, left,
                      [want[j] for j in rest], [need[j] for j in rest], pad)
        ws = list(want)
        for j, w in zip(rest, sub):
            ws[j] = w
        lines = [[wrapped_lines(t, w - pad + 40) for t in c] for c, w in zip(cols, ws)]
        cost = sum(max(row) for row in zip(*lines)) if even else sum(map(sum, lines))
        cost += (0.5 if even else 2) * sum(1 for c, w, ln in zip(cols, ws, lines) for t, k in zip(c, ln)
                          if k > 1 and len(norm(t)) <= 8)          # 短词折行难看：同样高时选不折短词的
        if best is None or (cost <= best[0] if whole else cost < best[0] - HEAD_WRAP_GAIN):
            best = (cost, ws)
            if not whole:
                best = (cost + HEAD_WRAP_GAIN, ws)      # 折表头的几种分法之间直接比高低
    return best[1]


def _spread(cols, heads, total, want, need, pad):
    if sum(want) <= total:
        return [int(w * total / sum(want)) for w in want]
    if heads:
        one = [max([text_width(t) for t in h], default=0) for h in heads]
        kept = [max(n, w + pad) if w <= HEAD_MAX else n for n, w in zip(need, one)]
        if sum(kept) < total:
            need = kept
    if sum(need) >= total:
        return [int(w * total / sum(need)) for w in need]
    width = need
    for k in range(2, 10):
        trial = [_fit(c, k, n - pad, w - pad) + pad for c, n, w in zip(cols, need, want)]
        if sum(trial) <= total:
            width = trial
            break
    width = list(width)
    # 余下的宽度先给差得最少的列，补到一行放得下；剩下的再按差额分给还要折行的列
    for j in sorted(range(len(cols)), key=lambda j: want[j] - width[j]):
        if want[j] - width[j] <= total - sum(width):
            width[j] = want[j]
    spare, extra = total - sum(width), [w - x for w, x in zip(want, width)]
    return [int(x + spare * e / sum(extra)) for x, e in zip(width, extra)]


def table_grid(tbl):
    """表格的列结构：([每行 [(起始列, 跨列数, tc)]], [各列现在的宽度])。
    行列对不齐、有嵌套表格或没有写明列宽（由 Word 按内容自动定）时返回 (None, None)。"""
    grid = tbl.find(W("tblGrid"))
    cols = [int(gc.get(W("w"), 0) or 0) for gc in grid.findall(W("gridCol"))] if grid is not None else []
    if not cols or tbl.find(".//" + W("tc") + "//" + W("tbl")) is not None:
        return None, None
    rows, width, auto = [], list(cols), True
    for tr in tbl.findall(W("tr")):
        if tr.find(W("trPr") + "/" + W("gridBefore")) is not None or tr.find(W("trPr") + "/" + W("gridAfter")) is not None:
            return None, None
        row, at = [], 0
        for tc in tr.findall(W("tc")):
            gs = tc.find(W("tcPr") + "/" + W("gridSpan"))
            span = int(gs.get(W("val"))) if gs is not None else 1
            row.append((at, span, tc))
            tcw = tc.find(W("tcPr") + "/" + W("tcW"))
            kind, w = (tcw.get(W("type")) or "dxa", tcw.get(W("w"), "0")) if tcw is not None else ("auto", "0")
            if kind in ("dxa", "pct") and w.rstrip("%") not in ("", "0"):
                auto = False
                if kind == "dxa" and span == 1 and at < len(width):
                    width[at] = int(float(w))
            at += span
        if at != len(cols):
            return None, None
        rows.append(row)
    return (None, None) if auto or 0 in width else (rows, width)


def _cell_lines(tc):
    """单元格里的各行文字；公式按排出来的样子估（分式取长的一边），不按源文字数。"""
    import omml
    out = []
    for p in tc.findall(W("p")):
        if p.find(".//" + qn("m:oMath")) is None:
            out += para_lines(p)
            continue
        line = ""
        for c in p:
            if c.tag == qn("m:oMath") or c.tag == qn("m:oMathPara"):
                line += "".join(omml.flat_text(om) for om in ([c] if c.tag == qn("m:oMath") else c.iter(qn("m:oMath"))))
            elif c.tag != W("pPr"):
                got = para_lines(c)
                line += got[0]
                for x in got[1:]:
                    out.append(line)
                    line = x
        out.append(line)
    return [ln.strip() for ln in out]


_COL_NO = re.compile(r"[（(]\d{1,2}[)）]|模型\s*[（(]?\d{1,2}[)）]?")


# 数据格：数字开头的（3.5±0.2、12/30、(−2.5)），“是/否”“√”；“2021年”“2SLS”“3阶”是名称
_DATA_CELL = re.compile(r"^(?!(?:19|20)\d\d年?(?:前|后|以前|以后)?$|[23]SLS|\d{1,2}(?:期|阶|步|层|折|分类|级)$)[（(\[<>≤≥≈~]?\s*[+\-−]?\.?\d|^(?:[是否√×✓—\-]|Yes|No)$", re.I)
_HEAD_FIRST = re.compile(r"(?:(?:(?:被|核心)?解释|因|自|控制|结果)?变量(?:名|名称)?|variables?|模型|项目|指标|样本|方法|(?:回归|估计|检验)(?:方法|方式|项目)|分组)?", re.I)


def header_rows(tbl):
    """表头占几行：标了“标题行”的、纵向合并连着的，以及第一行下面跟着的列号行“(1) (2) (3)”、
    第一行有横向合并时下面的分项名称行（回归表常见：“被解释变量：…”下面是各列的变量名或列号）。"""
    rows = tbl.findall(W("tr"))
    n = 0
    for tr in rows:
        if tr.find(W("trPr") + "/" + W("tblHeader")) is None:
            break
        n += 1
    n = max(n, 1)

    def merged(tr):
        return any(v.get(W("val")) != "restart" for v in tr.iter(W("vMerge")))

    def span(tc):
        gs = tc.find(W("tcPr") + "/" + W("gridSpan"))
        return int(gs.get(W("val"))) if gs is not None else 1

    def cells(tr):
        return [norm("".join(t.text or "" for t in tc.iter(W("t"), qn("m:t")))) for tc in tr.findall(W("tc"))]

    def numbers(tr):
        c = [x for x in cells(tr)[1:] if x]
        return bool(c) and all(_COL_NO.fullmatch(x) for x in c)

    while n < len(rows) - 1 and n < 5:
        tr, up = rows[n], rows[n - 1]
        data = [x for x in cells(tr)[1:] if x]
        # 列的名称：不是数据（数字、括号里的 t 值、“是/否”）；“2SLS”“滞后1期”“剔除2020年”“2021”这样带数字的也是名称
        named = data and max(map(len, data)) <= 16 and not any(
            _DATA_CELL.match(x) for x in data)
        split = any(span(tc) > 1 and norm("".join(t.text or "" for t in tc.iter(W("t")))) for tc in up.findall(W("tc"))) \
            and len(tr.findall(W("tc"))) > len(up.findall(W("tc")))
        if merged(tr) and (n == 1 or merged(up) or split) or numbers(tr) or split and named \
                or numbers(up) and named and _HEAD_FIRST.fullmatch(cells(tr)[0]):
            n += 1
        else:
            break
    return n if n < len(rows) else 1


def _cell_pictures(tc):
    out = []
    for e in tc.iter("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent"):
        pic = _Pic("▇")
        pic.w = int(e.get("cx", 0)) / 635
        out.append(pic)
    return out


def fit_columns(tbl, header, rep):
    """原稿的列宽让表头或单元格折了不必要的行时，按内容重新分配列宽（表格占满版心）。重排后行数不减少的保持原比例，
    只把略窄于版心的（如 python-docx 默认的 6 英寸）撑到版心宽，免得和别的表格宽窄不一。
    返回 (单元格左右边距合计, 表内字号)：一般是 Word 默认边距、五号字；列太多放不下时收窄边距，再不行缩小字号。"""
    rows, width = table_grid(tbl)
    if rows is None or len(width) < 2:
        return CELL_MARGIN, 10.5
    cols, heads = [[] for _ in width], [[] for _ in width]
    texts = {tc: [_Head(x) if ri < header else x for x in (x.replace("\u200b", "") for x in _cell_lines(tc))] + _cell_pictures(tc)
             for ri, row in enumerate(rows) for _, _, tc in row}
    for ri, row in enumerate(rows):
        for at, span, tc in row:
            if span == 1:
                cols[at] += texts[tc]
                if ri < header:
                    heads[at] += texts[tc]

    margin, pad, size = CELL_MARGIN, CELL_PAD, 10.5
    if sum(_content_widths(cols)[0]) > TEXT_WIDTH >= sum(_content_widths(cols, SLIM_MARGIN + 40)[0]):
        margin, pad = SLIM_MARGIN, SLIM_MARGIN + 40        # 差一点点就能每格排成一行：边距收窄一些
    elif sum(_content_widths(cols)[1]) > TEXT_WIDTH:      # 列太多：收窄单元格左右边距，尽量不把数字从中间断开
        margin, pad = TIGHT_MARGIN, TIGHT_MARGIN + 20
    if margin != CELL_MARGIN:
        mar = OxmlElement("w:tblCellMar")
        for side in ("left", "right"):
            e = OxmlElement("w:" + side)
            e.set(W("w"), str(margin // 2))
            e.set(W("type"), "dxa")
            mar.append(e)
        _drop(tbl.find(W("tblPr")), "tblCellMar")
        _insert_ordered(tbl.find(W("tblPr")), mar, TBLPR_ORDER)
        for x in list(tbl.iter(W("tcMar"))):
            x.getparent().remove(x)
        over = wide = sum(_content_widths(cols, pad)[1])
        if over > TEXT_WIDTH:            # 还放不下：表内字号缩到小五、六号（规范没有规定表内字号），不把数字从中间断开
            fits = lambda z, m: (over - pad * len(width)) * z / 10.5 + (m + 6) * len(width) <= TEXT_WIDTH
            size, m = next(((z, m) for z, m in ((9, margin), (7.5, margin), (7.5, 30)) if fits(z, m)), (7.5, 30))
            clear = fits(size, m)
            if not clear:                # 表头“RMSE/MW”可以在斜杠后面折行，把宽度让给数字
                for c in (c for part in (cols, heads) for c in part):
                    c[:] = [_Head(x.replace("/", "/\u200b")) if isinstance(x, _Head) else x for x in c]
                for row in rows[:header]:
                    for at, span, tc in row:
                        texts[tc] = [_Head(x.replace("/", "/\u200b")) for x in texts[tc]]
                        for t in tc.iter(W("t")):
                            t.text = (t.text or "").replace("\u200b", "").replace("/", "/\u200b")
                over = sum(_content_widths(cols, pad)[1])
                clear = fits(size, m)
            for e in mar:
                e.set(W("w"), str(m // 2))
            margin, pad = m, m + 6
            rep.warn(f"有一个 {len(width)} 列的表格（“{next((norm(x) for c in cols for x in c if norm(x)), '')[:10]}…”）列太多："
                     f"五号字至少要 {wide / 567:.1f}cm 宽，版心只有 {TEXT_WIDTH / 567:.1f}cm，表内文字缩到了{'小五号' if size == 9 else '六号'}"
                     + ("" if clear else "，仍有数字会从中间折行") + "。想保持五号，就拆成两个表、转置，或减少小数位数")
    scale = size / 10.5                  # 字缩小多少，等于同样的字排在宽出多少的地方

    tall = {}                            # 纵向合并的单元格：{起点: 占哪几行}
    for ri, row in enumerate(rows):
        for at, span, tc in row:
            if _merge_of(tc) == "restart":
                more = [x for x in range(ri + 1, len(rows)) if any(a == at and _merge_of(c) == "continue" for a, _, c in rows[x])]
                n = next((i for i, x in enumerate(more) if x != ri + 1 + i), len(more))
                if n:
                    tall[tc] = range(ri, ri + 1 + n)

    def height(ws):
        lines = lambda at, span, tc: sum(wrapped_lines(t, (sum(ws[at:at + span]) - margin) / scale) for t in texts[tc])
        each = [max([lines(*c) for c in row if c[2] not in tall], default=1) for row in rows]
        for row in rows:                 # 合并的单元格字多、几行合起来还不够高时才撑高表格
            for c in row:
                if c[2] in tall:
                    each[tall[c[2]][-1]] += max(0, lines(*c) - sum(each[i] for i in tall[c[2]]))
        return sum(each)

    def short_wraps(ws):
        """短词（不超过 8 个字）多折出来的行数。"""
        return sum(wrapped_lines(t, (sum(ws[at:at + span]) - margin) / scale) - 1 for row in rows for at, span, tc in row
                   for t in texts[tc] if len(norm(t)) <= 8)

    def allot(k):
        """各列宽度；纵向合并的单元格按折成 k 行以内算（它占着好几行，折行不增加表高）。"""
        part = cols if k == 1 else [[] for _ in width]
        if k > 1:
            for at, span, tc in (c for row in rows for c in row):
                if span == 1:
                    part[at] += texts[tc] if tc not in tall or len(texts[tc]) > 1 else [
                        _room(t, min(k, len(tall[tc]))) for t in texts[tc]]
        return [int(w * scale) for w in column_widths(part, heads, total=int(TEXT_WIDTH / scale), pad=pad / scale)]
    new = min([allot(k) for k in ((1, 2, 3) if tall else (1,))], key=lambda ws: height(ws) + 0.6 * short_wraps(ws))
    better = (height(new), short_wraps(new)) < (height(width), short_wraps(width)) or margin != CELL_MARGIN
    if not better:
        total = sum(width)
        if not 0.9 * TEXT_WIDTH <= total < TEXT_WIDTH - 30:
            return margin, size
        new = [int(w * TEXT_WIDTH / total) for w in width]
    for gc, w in zip(tbl.find(W("tblGrid")).findall(W("gridCol")), new):
        gc.set(W("w"), str(w))
    for row in rows:
        for at, span, tc in row:
            if tc.find(W("tcPr")) is None:
                tc.insert(0, OxmlElement("w:tcPr"))
            _set_child(tc.find(W("tcPr")), "tcW", TCPR_ORDER, w=sum(new[at:at + span]), type="dxa")
    _set_child(tbl.find(W("tblPr")), "tblW", TBLPR_ORDER, w=sum(new), type="dxa")
    _set_child(tbl.find(W("tblPr")), "tblLayout", TBLPR_ORDER, type="fixed")
    rep.count("表格列宽按内容重新分配（原来的列宽让表头或单元格多折了行）" if better else "略窄于版心的表格撑到版心宽")
    return margin, size


NOTE_WORD = re.compile(r"^\s*(?:附注|注)\s*[:：]\s*")   # 表注开头的“注：”“附注：”
# 表右上方的单位行：规范要求“当表中所有栏目中单位都相同时，应将单位标注在表的右上方，不用‘单位’二字”
UNIT_WORD = re.compile(r"^\s*([（(])?\s*单\s*位\s*[:：]\s*")


def strip_unit_word(p):
    """去掉单位行里的“单位：”（以及成对的括号），返回是否改动。"""
    text = para_text(p)
    m = UNIT_WORD.match(text)
    if not m or not text[m.end():].strip():
        return False
    strip_leading(p, m.end())
    if m.group(1):
        nodes = [c for c in text_nodes(p) if c.tag == W("t") and (c.text or "").strip()]
        if nodes and nodes[-1].text.rstrip()[-1:] in ")）":
            nodes[-1].text = nodes[-1].text.rstrip()[:-1]
    return True
# 文献引用：[1]、[2,3]、[4-6]，全角括号的 ［1］【1】〔1〕，带页码的 [3, p.12]、[3: 第12页]
_CITE_PAGE = r"\s*[,，:：]\s*(?:pp?\.\s*\d+(?:\s*[-–~～]\s*\d+)?|第\s*\d+(?:\s*[-–~～]\s*\d+)?\s*页)"
CITE_RE = re.compile(r"[\[［【〔]\s*\d+(?:\s*[-–~～,，、]\s*\d+)*(?:%s)?\s*[\]］】〕]" % _CITE_PAGE)
# 带逗号的方括号紧挨着这些字样时是数值区间（“取值区间[1,2]”“x∈[1,2]”“[1,2]之间”），不当文献引用
_INTERVAL_BEFORE = re.compile(r"(区间|范围|∈|∉|取值|属于|介于|位于|评分|得分|分值|打分|赋值|量表|归一化|标准化|缩放|映射|压缩|限制|控制|[=＝≤≥<>＜＞])"
                              r"\s*(为|是|在|于|到|至|[:：])?\s*$")
# 前面是单个字母或程序里的变量名：a[2]、A[3,5]、data_list[1] 是下标
_INDEXED = re.compile(r"(?<![A-Za-z0-9])(?:[A-Za-z]|[A-Za-z]\w*_\w*|arr|array|list|data|row|col|idx|index|buf|vec|dict|args?|argv|parts?|matrix|items?|nums?|results?|scores?|values?|"
                      r"tokens?|lines?|fields?|params?|queue|stack|nodes?|edges?|keys?|ids|dp|memo|res|ans|tmp|temp|str)$", re.A)
_NAME_INDEXED = re.compile(r"(?<![A-Za-z0-9])([A-Za-z_]\w*)\[(?:0|[a-z]|[a-z]\s?[+\-]\s?1)\]", re.A)       # args[0]、nums[i]：这个名字是数组
_INTERVAL_AFTER = re.compile(r"^\s*(区间|之间|范围)")
_HALF_CITE = str.maketrans("［］【】〔〕，、～", "[][][],,~")


def join_runs(p):
    """把格式完全相同、紧挨着的文字 run 合成一个：Word 常把“[3]”这样的文字切成几段，切碎了就认不出来。"""
    def key(r):
        rPr = r.find(W("rPr"))
        if rPr is None:
            return b""
        rPr = copy.deepcopy(rPr)
        _drop(rPr, "lang", "noProof")
        rf = rPr.find(W("rFonts"))
        if rf is not None:
            rf.attrib.pop(W("hint"), None)
            if not rf.attrib:
                rPr.remove(rf)
        return etree.tostring(rPr, method="c14n") if len(rPr) else b""
    def plain(r):
        return all(c.tag in (W("rPr"), W("t")) for c in r) and r.find(W("t")) is not None
    for a in [r for r in iter_runs(p) if plain(r)]:
        if a.getparent() is None:
            continue
        ts = a.findall(W("t"))
        for t in ts[1:]:
            ts[0].text = (ts[0].text or "") + (t.text or "")
            a.remove(t)
        while (n := a.getnext()) is not None and n.tag == W("r") and plain(n) and key(n) == key(a):
            ts[0].text = (ts[0].text or "") + "".join(t.text or "" for t in n.findall(W("t")))
            n.getparent().remove(n)
        ts[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


# “同前注[2]”“前引[11]”“参见注[3]”“supra note [5]”：指的是第几条脚注，不是参考文献（“受到关注[3]”是引用）
_NOTE_BEFORE = re.compile(r"(?:前注|前引|同注|[见参]注|脚注|后注|上注|(?<![a-z])notes?|(?<![a-z])n\.)[\s\u200d\u2060]*$", re.I)


def _sup_cites(p):
    """段落里已经是上角标的文献引用：[(起, 止, 序号列表, 页码部分)]，位置按 para_text 计。"""
    sup = ""
    for r in iter_runs(p):
        va = r.find(W("rPr") + "/" + W("vertAlign"))
        on = va is not None and va.get(W("val")) == "superscript"
        for c in r:
            if c.tag in (W("t"), W("tab"), W("noBreakHyphen")):
                s = (c.text or "") if c.tag == W("t") else " "
                sup += s if on else " " * len(s)
    return [(m.start(), m.end(), _cite_numbers(m.group(0)), (re.search(_CITE_PAGE + r"(?=\s*\S$)", m.group(0)) or [""])[0])
            for m in CITE_RE.finditer(sup) if not _NOTE_BEFORE.search(para_text(p)[:m.start()])]


def _cite_text(nums, page=""):
    """[1,2,3,5] → “[1-3,5]”；page 是带着的页码，如“, p.12”。"""
    nums, parts = sorted(set(nums)), []
    for n in nums:
        if parts and n == parts[-1][1] + 1:
            parts[-1][1] = n
        else:
            parts.append([n, n])
    return "[" + ",".join(str(a) if a == b else f"{a}-{b}" if b > a + 1 else f"{a},{b}" for a, b in parts) + page + "]"


def reorder_references(doc, blocks, rep):
    """规范：参考文献“按正文中出现的先后顺序连续编号”。次序不对时按首次引用的先后重排条目，正文、表格、脚注里的引用一起改；
    没有引用过的排在最后。引用是文献管理软件（EndNote、Zotero 等）的域时不动，只提示。"""
    refs = [b for b in blocks if b.role == "ref_item"]
    if len(refs) < 2 or len(refs) != rep.ref_count or any(
            not para_text(b.el).startswith(f"[{k}]") or has_field(b.el) and b.el.find(".//" + W("instrText")) is not None
            and not re.search(r"HYPERLINK", "".join(x.text or "" for x in b.el.iter(W("instrText")))) for k, b in enumerate(refs, 1)):
        return
    paras = [p for b in blocks if b.zone in ("body", "appendix") and b.kind in ("p", "tbl")
             for p in ([b.el] if b.kind == "p" else b.el.iter(W("p")))]
    part, root, notes = _footnote_paras(doc)
    note_of = {}
    for p in notes:
        note_of.setdefault(p.getparent().get(W("id")), []).append(p)
    first, hits = [], []
    for p in paras:
        seq = _sup_cites(p)
        hits.append((p, seq))
        order = [n for x in seq for n in x[2]]
        for fr in p.iter(W("footnoteReference")):      # 脚注里的引用，算在脚注所在的段落
            for q in note_of.get(fr.get(W("id")), []):
                got = _sup_cites(q)
                hits.append((q, got))
                order += [n for x in got for n in x[2]]
        first += [n for n in dict.fromkeys(order) if n not in first]
    first = [n for n in first if 1 <= n <= len(refs)]
    if not first or first == list(range(1, len(first) + 1)):
        return
    if any("ADDIN" in (x.text or "") for p, seq in hits if seq for x in p.iter(W("instrText"))):
        return                       # 由 citation_checks 提示
    order = first + [n for n in range(1, len(refs) + 1) if n not in first]
    new = {old: k for k, old in enumerate(order, 1)}
    for p, seq in hits:
        for a, z, nums, page in reversed(seq):
            if all(n in new for n in nums):
                replace_span(p, a, z, _cite_text([new[n] for n in nums], page))
    if part is not None:
        part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    # 条目后面跟着的说明行随条目走；“中文文献”“英文文献”这类分组小标题，按引用先后排了就没有意义了
    heads = [b for b in blocks if b.why == "⚠REFHEAD"]
    for b in heads:
        b.el.getparent().remove(b.el)
        blocks.remove(b)
    if heads:
        rep.count(f"参考文献里的分组小标题（{'、'.join(norm(b.text)[:12] for b in heads[:4])}）去掉了：规范要求按引用的先后连续编号，不按语种、类型分组")
    tail, cur = {}, None
    for b in blocks:
        if b.role == "ref_item":
            cur = b.el
        elif cur is not None and b.zone == "refs" and b.role == "other":
            tail.setdefault(cur, []).append(b.el)
        elif b.role != "blank":
            cur = None
    els = [b.el for b in refs]
    slots = []
    for el in els:
        mark = OxmlElement("w:p")
        el.addprevious(mark)
        el.getparent().remove(el)
        slots.append(mark)
    for k, old in enumerate(order, 1):
        el = els[old - 1]
        replace_span(el, 0, len(f"[{old}]"), f"[{k}]")
        slots[k - 1].getparent().replace(slots[k - 1], el)
        for x in reversed(tail.get(el, [])):
            el.addnext(x)
        refs[k - 1].el = el
    moved = [f"[{old}]→[{k}]" for k, old in enumerate(order, 1) if k != old]
    rep.count(f"参考文献按正文首次引用的先后重新排序、编号，正文里的引用同步改了（{'、'.join(moved[:8])}{'…' if len(moved) > 8 else ''}）")


_CITE_RANGE = re.compile(r"[\[［]\s*(\d+)\s*[\]］]\s*[-–—~～至到]\s*[\[［]\s*(\d+)\s*[\]］]")


def _not_citations(text, count, rep):
    """正文里写着 [n]、但不是文献引用的：数值区间、数组下标、句子里的内容序号。返回它们的起始位置；除了一眼能认出的，都提示。"""
    out, seq = set(), []
    arrays, near = set(_NAME_INDEXED.findall(text)), set()
    for m in CITE_RE.finditer(text):
        raw, before, after = m.group(0), text[:m.start()], text[m.end():]
        nums = _cite_numbers(raw)
        if not nums or min(nums) < 1 or max(nums) > count:
            continue                                     # [0,1]、[1,100] 一看就不是文献引用
        ctx = norm(text[max(0, m.start() - 8):m.end() + 4])
        pair = re.fullmatch(r"[\[［]\s*(\d+)\s*[,，]\s*(\d+)\s*[\]］]", raw)
        if raw[0] in "【〔" and re.match(r"\s*[号条]", after) or _NOTE_BEFORE.search(before):
            out.add(m.start())                           # “国发〔3〕号”；“同前注[2]”指的是脚注
        elif re.search(r"[,，]", raw) and (_INTERVAL_BEFORE.search(before) or _INTERVAL_AFTER.match(after)) \
                or pair and int(pair.group(1)) < int(pair.group(2)) and re.search(r"[为是]\s*$", before):
            out.add(m.start())
            rep.warn(f"正文里的“{ctx}”中，{raw} 前后像数值区间，按区间处理、没有改成引用上角标；"
                     r"若其实是文献引用，请调整上下文；内容 Markdown 里区间可以写成 \[1,2\] 明确表示")
        elif (_INDEXED.search(before) or re.search(r"[A-Za-z_]\w*\s?=\s?$", before, re.A)
              or re.search(r"(?<![A-Za-z0-9_])(\w+)$", before, re.A) and re.search(r"(?<![A-Za-z0-9_])(\w+)$", before, re.A).group(1) in arrays
              or before.endswith("]") and m.start() in near) and not re.search(r"(?:算法|模型|方法|方案|系统|文献|定理|学者)\s?[A-Z]$", before):
            out.add(m.start())
            near.add(m.end())                            # matrix[2][3]：后面紧跟着的也是下标
            rep.warn(f"正文里的“{ctx}”像数组、矩阵的下标，没有当成文献引用；若其实是引用，请在 {raw} 前面加上作者或“文献”二字")
        elif len(nums) == 1:
            first = not before.strip() or re.search(r"[:：]\s*$", before)
            if nums[0] == 1 and first or seq and nums[0] == seq[-1][1] + 1 and re.search(r"[；;，,。]\s*$", before):
                if re.match(r"\s*[^\s，。、；：,.;:)）\]]", after):
                    seq.append((m.start(), nums[0]))
    if len(seq) > 1:                                     # “：[1]提出……；[2]设计……”
        out |= {a for a, _ in seq}
        rep.warn(f"正文里“{norm(text[seq[0][0]:seq[0][0] + 12])}…”用 [1][2] 当内容序号，没有当成文献引用。规范要求避免这种写法，"
                 "以免与参考文献序号混淆，可改用 1）、（1）等")
    return out


def superscript_citations(p, rep, cell_head=None):
    """正文、图表题、表格、脚注里的 [1]、[2-4] 引用标注改为上角标（规范：参考文献采用实引方式，用上角标标注）。
    数字超出参考文献条数的（如 [0,1]）、像数值区间、下标、内容序号的不改；带 vertAlign 的 run 不动
    （build_thesis 把转义的 \\[ \\] 单独放进标了 vertAlign=baseline 的 run，用来明确写区间）。
    cell_head：表格单元格所在列的表头；整格只有一个 [n] 时，表头是“文献”“来源”之类才算引用。"""
    if not CITE_RE.search(para_text(p)) or not rep.ref_count:
        return
    join_runs(p)
    if cell_head is not None and re.fullmatch(r"(?:%s[\s、，,]*)+" % CITE_RE.pattern, para_text(p).strip()) \
            and not re.search(r"文献|来源|出处|引用|作者|参考|依据", cell_head):
        return
    for m in reversed(list(_CITE_RANGE.finditer(para_text(p)))):
        a, z = int(m.group(1)), int(m.group(2))
        if 1 <= a < z <= rep.ref_top:                    # “[1]-[3]”：合成一个，重排序号时才能整体换
            replace_span(p, m.start(), m.end(), f"[{a}-{z}]")
            rep.count("“[1]-[3]”合并写成“[1-3]”")
    for a, _, _, _ in reversed(_sup_cites(p)):       # 本来就是上角标的，也不让它单独挤到下一行行首
        if a and para_text(p)[a - 1] not in "\u200d\u2060 \t":
            replace_span(p, a, a, "\u200d")
    whole = para_text(p)
    lead = re.match(r"^[\s　]*[\[［【〔]\d+[\]］】〕](?=[\s　]*[^\s　，。、；：，.;:)）])", whole)     # 段首的“[1] 数据清洗”是内容序号
    skip = _not_citations(whole, rep.ref_top, rep)
    off, starts = 0, {}
    for r in iter_runs(p):
        starts[r] = off
        off += sum(len(c.text or "") if c.tag == W("t") else 1 for c in r if c.tag in (W("t"), W("tab"), W("noBreakHyphen")))
    for r in list(iter_runs(p)):
        ts = r.findall(W("t"))
        if len(ts) != 1 or len(r) > 2 or r.find(W("rPr") + "/" + W("vertAlign")) is not None:
            continue
        text = ts[0].text or ""
        pieces, pos = [], 0
        for m in CITE_RE.finditer(text):
            at = starts[r] + m.start()
            if not all(1 <= x <= rep.ref_top for x in _cite_numbers(m.group(0))) or at in skip:
                continue  # 像区间 [0,1] 这种不是文献引用
            if lead and at < lead.end():
                continue
            before = text[pos:m.start()]
            if not (before or text[:m.start()]).endswith(("\u200d", "\u2060")):
                before += "\u200d"   # Word 的“无宽度不间断”字符：上角标不会被单独挤到下一行行首
            cite = m.group(0).translate(_HALF_CITE)
            if cite != m.group(0):
                rep.count("文献引用里的全角方括号、逗号改为半角，如 ［1］→[1]")
            pieces += [(before, False), (cite, True)]
            pos = m.end()
        if not pieces:
            continue
        pieces.append((text[pos:], False))
        rPr = r.find(W("rPr"))
        anchor = r
        for seg, sup in pieces:
            if not seg:
                continue
            nr = OxmlElement("w:r")
            if rPr is not None:
                nr.append(copy.deepcopy(rPr))
            if sup:
                npr = nr.find(W("rPr"))
                if npr is None:
                    npr = OxmlElement("w:rPr")
                    nr.insert(0, npr)
                _set_child(npr, "vertAlign", RPR_ORDER, val="superscript")
                rep.count("正文中的文献引用序号改为上角标")
            t = OxmlElement("w:t")
            t.text = seg
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            nr.append(t)
            anchor.addnext(nr)
            anchor = nr
        r.getparent().remove(r)


def _is_quote(p):
    """独立成段的引文：左右都缩进，或整段是楷体、仿宋。"""
    ind = p.find(W("pPr") + "/" + W("ind"))
    side = lambda *ks: max((int(ind.get(W(k), 0) or 0) for k in ks if re.fullmatch(r"-?\d+", ind.get(W(k), "0") or "0")), default=0) if ind is not None else 0
    if side("left", "start") >= 200 and side("right", "end") >= 200:
        return True
    total = kai = 0
    for r in iter_runs(p):
        n = len(norm("".join(t.text or "" for t in r.findall(W("t")))))
        rf = r.find(W("rPr") + "/" + W("rFonts"))
        total += n
        kai += n if rf is not None and re.search(r"楷|仿宋|KaiTi|FangSong", rf.get(W("eastAsia"), "")) else 0
    return total > 30 and kai >= 0.9 * total


def superscript_elsewhere(doc, blocks, rep):
    """正文段落以外的引用：表格单元格、脚注。"""
    for b in blocks:
        if b.kind != "tbl" or b.zone not in ("body", "appendix") or is_equation_table(b.el) or _is_code_table(b.el):
            continue
        rows = b.el.findall(W("tr"))
        heads = [norm("".join(t.text or "" for t in tc.iter(W("t")))) for tc in rows[0].findall(W("tc"))] if rows else []
        for tr in rows:
            for k, tc in enumerate(tr.findall(W("tc"))):
                for p in tc.iter(W("p")):
                    superscript_citations(p, rep, cell_head=heads[k] if k < len(heads) else "")
    part, root, notes = _footnote_paras(doc)
    if any(CITE_RE.search(para_text(p)) for p in notes):
        for p in notes:
            superscript_citations(p, rep)
        part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


# ───────────────────────── 变量斜体 ─────────────────────────
# 规范：代表变量的英文字母用斜体，其他用正体。只改有把握的孤立单个字母：公式里用到它、后面跟着等号或不等号、
# 或是“p 值”“t 检验”这类写法。其余像变量的由自检列在“提醒”里，请人看。微分号 d、自然底数 e 规定用正体，不改。

_VAR_NEAR = set("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789_-./\\'’&@#*%^") | {
    chr(c) for c in range(0xC0, 0x250) if c not in (0xD7, 0xF7)}      # Müller、Lægreid 里的字母
_VAR_OP = re.compile(r"^\s?[=＝<>＜＞≤≥≈≠∈∉]")
_VAR_STAT = re.compile(r"^\s?(?:值|检验|统计量|统计值)")
_VAR_DF = re.compile(r"^\s?[(（]\s?\d+(?:\s?[,，]\s?\d+)*\s?[)）]\s?[=＝<>＜＞≈]")        # F(2,309)=3.12、t(311)=2.31
_VAR_LIST_AFTER = re.compile(r"^(?:\s?(?:[、和与及或]|以及)\s?[A-Z](?![A-Za-z]))+")
_VAR_LIST_BEFORE = re.compile(r"(?:(?<![A-Za-z])[A-Z]\s?(?:[、和与及或]|以及)\s?)+$")
# 前后是这些字样时，字母是名称、代号而不是变量（A 股、C 语言、甲方 A、样本 A）
_NAME_AFTER = re.compile(
    r"^\s?(?:(?:[一二两三四五六七八九十几各]|\d+)\s?)?(?:[股端站轮类级型版盘恤光线字位档省市县区镇村厂国方组队班卡证照超店楼栋座门号款调族题点岗部科局项]|语言|射线|世代|"
    r"公司|企业|集团|银行|医院|大学|学院|学校|城市|计划|方案|产品|品牌|社区|小区|系列|单元|地块|代码|脚本|程序|软件|包|函数库|"
    r"编程|文件|(?:表示|为|是|代表)?(?:矩阵)?转置)")
_NAME_BEFORE = re.compile(
    r"(?:附录|样本|方案|产品|企业|公司|集团|银行|医院|学校|大学|城市|地区|部门|岗位|用户|客户|人员|同学|学生|老师|教师|先生|"
    r"女士|小姐|维生素|字母|代号|编号|选项|情形|情况|模式|阶段|[组类型版款期批厂题项省市县区村某级座栋楼班队]|单元|"
    r"微分号|底数|转置|转置符号|转置的上标|上标|虚数单位)\s?$")


def _formula_letters(blocks):
    """全文公式里当变量用的单个字母（公式里设成正体的、上标里的转置 T、d 和 e 不算）。"""
    out = set()
    for b in blocks:
        for r in b.el.iter(qn("m:r")):
            rPr = r.find(qn("m:rPr"))
            if rPr is not None and rPr.find(qn("m:nor")) is not None and _is_on(r.find(W("rPr")), "i"):
                for w in re.findall(r"(?<![A-Za-z])[a-z]{2}(?![A-Za-z])", "".join(t.text or "" for t in r.findall(qn("m:t")))):
                    out |= set(w)              # ax + b、下标 it：两个变量连着写
            if _upright(r):
                continue
            text = unicodedata.normalize("NFKC", "".join(t.text or "" for t in r.findall(qn("m:t"))))
            found = set(re.findall(r"(?<![A-Za-z])[A-Za-z](?![A-Za-z])", text))
            if any(etree.QName(a).localname == "sup" for a in r.iterancestors()):
                found.discard("T")
            out |= found
    return out - {"d", "e"}


def _abbreviations(tokens, near, singles):
    """tokens：公式里连着的字母。返回其中哪些是缩写、名称（TP、Gini），不是几个变量相乘（PR）：
    上下文（前后两段）里当一个词单独出现过，或者里面有的字母全文从没单独当变量用过。"""
    out = set()
    for token in tokens:
        word = re.search(rf"(?<![A-Za-z0-9_\-]){token}(?![A-Za-z0-9_\-])", near)
        unknown = any(c not in singles for c in token)
        if word or unknown and (len(token) >= 3 or token.isupper()):
            out.add(token)
    return out


_INDEX = re.compile(r"(?:[ijktnmscprqhgl]{1,3}(?:[,，]\s?[ijktnmscprqhgl]{1,3}){0,2})?(?:[-−+]?\d)?")


_SUB_WORDS = {"min", "lim", "ln", "lg", "in", "sim", "knn", "int", "tri", "lin", "hit", "mic", "pin", "tip", "sig", "crit", "init"}  # 这几个下标是词，不是 i、n 这样的序号


def is_index(sub):
    """下标是个体、时期之类的序号（i、it、i,t−1），不是说明性的词（min、sim）。"""
    return bool(re.fullmatch(_INDEX, sub)) and sub not in _SUB_WORDS


def _upright(r):
    """公式里设成正体的一段：m:sty p，或普通文本（m:nor）没设斜体。"""
    rPr = r.find(qn("m:rPr"))
    return rPr is not None and (rPr.find(qn("m:nor")) is not None and not _is_on(r.find(W("rPr")), "i") or any(
        x.get(qn("m:val")) == "p" for x in rPr.findall(qn("m:sty"))))


def _has_slanted(om):
    """公式里有没有斜体的字母：没有，就是整条公式都没设斜体。"""
    return any(re.search(r"[A-Za-z\u03b1-\u03c9]", "".join(t.text or "" for t in r.findall(qn("m:t")))) and not _upright(r) for r in om.iter(qn("m:r")))


def _indexed_names(om, upright=False):
    """公式里带着下标 i、t、it、t−1 的多字母名称（计量论文的 Entre_it、lnGDP_it）：按个体、时期取值，是变量。
    作者在公式里特意设成正体的（正体的 VaR_t，别的字母是斜体）是缩写，不算；upright=True 时只返回这一种。
    整条公式都是正体的，是没顾上设斜体，照样算变量。"""
    out = set()
    chosen = _has_slanted(om)
    for s in (x for tag in ("m:sSub", "m:sSubSup") for x in om.iter(qn(tag))):
        e, sub = ("".join(t.text or "" for t in s.find(qn(k)).iter(qn("m:t"))).strip() for k in ("m:e", "m:sub"))
        rs = list(s.find(qn("m:e")).iter(qn("m:r")))
        if upright != bool(chosen and rs and all(_upright(r) for r in rs)):
            continue
        if re.fullmatch(r"[A-Za-z]{2,}", e) and re.search(r"[a-z]", sub) and is_index(sub):
            out.add(re.sub(r"^(?:ln|log|lg)(?=[A-Z])", "", e))
            out.add(e)
    return out


def slant_variables(blocks):
    """规范：“代表变量的英文字母必须用斜体”。计量公式里明明是变量、却设成正体的，去掉正体设置（随后由 omml.conform 排成斜体）：
    变量定义表里列了的（Roa）；整条公式都没设斜体的，连同单个字母和下标 i、t。返回改过的公式。"""
    names, changed = variable_names(blocks), []
    for b in blocks:
        for om in b.el.iter(qn("m:oMath")) if b.el is not None else ():
            loose = not _has_slanted(om) and bool(_indexed_names(om))
            hit = False
            for r in (r for r in om.iter(qn("m:r")) if _upright(r)):
                t = "".join(x.text or "" for x in r.findall(qn("m:t"))).strip()
                if re.sub(r"^(?:ln|log|lg)(?=[A-Z])", "", t) in names or loose and (
                        re.fullmatch(r"[A-Za-z\u03b1-\u03c9]", t) or t and r.getparent().tag == qn("m:sub") and is_index(t)):
                    for x in r.find(qn("m:rPr")).findall(qn("m:nor")) + r.find(qn("m:rPr")).findall(qn("m:sty")):
                        x.getparent().remove(x)
                    hit = True
            if hit:
                changed.append(om)
    return changed


# 说法本身就是通用缩写的，正文里照常用正体（公式里带下标时仍是变量）
_GENERAL_ABBR = {"GDP", "GNP", "CPI", "PPI", "FDI", "ICT", "ESG", "AI", "IT", "PMI", "CEO", "IPO", "ID", "OLS", "FE", "RE", "VIF"}


_STAT_WORDS = {"Min", "Max", "Mean", "Std", "SD", "SE", "Obs", "Median", "YES", "NO", "Yes", "No", "Adj", "Wald", "Sobel", "Variables", "Variable",
               "Controls", "Constant", "Cons", "Year", "Firm", "Industry", "Province", "City", "GMM", "PSM", "DID", "IV", "SLS", "Logit", "Probit", "Tobit"}


def variable_names(blocks):
    """多字母的变量名（Lev、Size、DIF）：公式里带下标 i、t 的；变量定义表“变量符号”那一列里的；等式右边用到它们时，左边那个也是。"""
    indexed, tokens, sides, abbrs = set(), set(), [], set()
    word = r"(?<![A-Za-z])[A-Za-z]{2,}(?![A-Za-z])"
    for b in blocks:
        for om in b.el.iter(qn("m:oMath")) if b.el is not None else ():
            indexed |= _indexed_names(om)
            abbrs |= _indexed_names(om, True)
            t = "".join(x.text or "" for x in om.iter(qn("m:t")))
            got = set(re.findall(word, t))
            tokens |= got
            m = re.match(r"\s*([A-Za-z]{2,})\s*=", t)
            if m:
                sides.append((m.group(1), got - {m.group(1)}))
    listed = set()
    for b in blocks:
        if b.kind != "tbl" or b.zone not in ("body", "appendix"):
            continue
        rows = [[norm("".join(t.text or "" for t in tc.iter(W("t")))) for tc in tr.findall(W("tc"))] for tr in b.el.findall(W("tr"))]
        bare = rows and any("变量" in x for x in rows[0])         # 单写“缩写”“代码”的可能是缩略语表、行业代码表
        at = [k for k, x in enumerate(rows[0]) if re.fullmatch(
            r"(?:变量|指标)?符号|(?:变量|指标)(?:代码|缩写|简称|代号)|变量名" + (r"|代码|缩写|简称|代号" if bare else ""), x)] if rows else []
        for r in rows[1:]:
            for tc in (r[k + len(r) - len(rows[0])] for k in at if 0 <= k + len(r) - len(rows[0]) < len(r)):
                m = re.fullmatch(r"(?:ln|log|lg|Ln)?([A-Z][A-Za-z]*\d?)", tc)         # lnIncome：ln 是函数，变量是 Income
                if m and len(m.group(1)) > 1:
                    listed.add(m.group(1))
    names = indexed | (listed if (indexed | tokens | abbrs) & listed else set())
    names |= {a for a, rest in sides if rest & names}
    # 回归表的列名、行名里和已知变量排在一起的（FC、KZ、WW）：也是变量
    known = {re.sub(r"\d$", "", x) for x in names}
    for b in blocks if known else ():
        if b.kind != "tbl" or b.zone not in ("body", "appendix") or is_figure_block(b.el) or is_equation_table(b.el):
            continue
        rows = [[norm("".join(t.text or "" for t in tc.iter(W("t")))) for tc in tr.findall(W("tc"))] for tr in b.el.findall(W("tr"))]
        for line in [r[1:] for r in rows[:header_rows(b.el)]] + [[r[0] for r in rows if r]]:
            got = {re.sub(r"^(?:ln|log|lg)(?=[A-Z])|\d$", "", x) for x in line if re.fullmatch(r"(?:ln|log|lg)?[A-Z][A-Za-z]+\d?", x)} \
                - _GENERAL_ABBR - _STAT_WORDS
            if got & known and len(got & known) * 3 >= len(got):
                names |= got
    return {x for x in names if len(x) > 1 and not re.match(r"(?:ln|log|lg)(?=[A-Z])", x)}


def conform_formulas(doc, blocks, rep):
    """规范：“公式中的字体字号要与正文中的一致”“代表变量的英文字母必须用斜体，其它用正体”。"""
    import omml
    slant_variables(blocks)
    text = lambda b: "".join(t.text or "" for t in b.el.iter(W("t"))) if b.kind in ("p", "tbl") else ""
    singles, indexed, index_subs = set(), set(), set()
    for b in blocks:
        if b.el is not None:
            for om in b.el.iter(qn("m:oMath")):
                omml.merge_runs(om)
                indexed |= _indexed_names(om)
                for s in (x for tag in ("m:sSub", "m:sSubSup") for x in om.iter(qn(tag))):     # 下标 it、ijt 是变量，不是缩写
                    t = "".join(x.text or "" for x in s.find(qn("m:sub")).iter(qn("m:t"))).strip()
                    if re.fullmatch(r"[ijktnmscprqhgl]{2,3}", t) and t not in omml.FUNCTIONS and is_index(t):
                        index_subs.add(t)
        if b.zone in ("body", "appendix"):
            singles |= set(re.findall(r"(?<![A-Za-z0-9_\-./])[A-Za-z](?![A-Za-z0-9_\-./])", text(b)))
            for om in b.el.iter(qn("m:oMath")):
                for r in om.iter(qn("m:r")):
                    singles |= set(re.findall(r"(?<![A-Za-z])[A-Za-z](?![A-Za-z])",
                                              "".join(t.text or "" for t in r.findall(qn("m:t")))))
    indexed |= variable_names(blocks)
    n, found = 0, []
    for k, b in enumerate(blocks):
        oms = list(b.el.iter(qn("m:oMath"))) if b.el is not None else []
        if not oms:
            continue
        near = " ".join(text(x) for x in blocks[max(0, k - 3):k + 4])
        tokens = set()
        for om in oms:
            for r in om.iter(qn("m:r")):
                tokens |= set(re.findall(r"[A-Za-z]{2,}", "".join(t.text or "" for t in r.findall(qn("m:t")))))
        tokens |= {re.sub(r"^(?:ln|log|lg|exp)(?=[A-Z])", "", t) for t in tokens}
        names = _abbreviations({t for t in tokens if len(t) > 1 and not re.match(r"(?:ln|log|lg|exp)(?=[A-Z])", t)},
                               near, singles) - indexed
        own = {x for om in oms for r in om.iter(qn("m:r")) for x in re.findall(
            r"(?<![A-Za-z])[A-Za-z](?![A-Za-z])", "".join(t.text or "" for t in r.findall(qn("m:t"))))}
        found.append((oms, names, own))
    # 同一个缩写全文写法一致：一处认出是缩写（TP），别处也是；但同一个公式里又单独用到它的每个字母时是相乘（2PR/(P+R)）
    every = set().union(*(names for _, names, _ in found)) - index_subs
    for oms, _, own in found:
        n += sum(omml.conform(om, {x for x in every if not all(c in own for c in x)}) for om in oms)
        for om in oms:
            omml.merge_runs(om)          # 统一格式以后相邻的又一样了：并起来，再修一遍时不变
    part, root, notes = _footnote_paras(doc)
    oms = [om for p in notes for om in p.iter(qn("m:oMath"))]
    if oms:
        for om in oms:
            omml.merge_runs(om)
            omml.conform(om, {t for t in re.findall(r"[A-Za-z]{2,}", omml.flat_text(om))} - indexed)
        part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    if n:
        rep.count("公式的字母、数字用 Times New Roman，和正文一致；变量斜体，π、微分号 d、自然底数 e、转置 T、函数名和缩写正体", n)


def _walk_runs(el):
    for c in el:
        if c.tag == W("r") or c.tag in (qn("m:oMath"), qn("m:oMathPara")):
            yield c
        elif c.tag in _RUN_CONTAINERS:
            yield from _walk_runs(c)


def _is_on(rPr, tag):
    e = rPr.find(W(tag)) if rPr is not None else None
    return e is not None and e.get(W("val")) not in ("0", "false")


_CLASS_NOT = re.compile(r"(?:矩阵|向量|变量|系数|参数|集合|常数|事件|函数|算子|分量|其中|分别|以及|假设|指标)$")


def _class_prefixes(blocks):
    """“风电场 A、风电场 B”：同一个名词后面跟着 A 和别的大写字母，字母是类别名，不是变量。返回这些名词的末两个字。"""
    seen = {}
    for b in blocks:
        if b.zone in ("body", "appendix"):
            for p in [b.el] if b.kind == "p" else b.el.iter(W("p")):
                for m in re.finditer(r"([一-鿿]{2})\s?((?:[A-Z]\s?(?:[、和与及或/]|以及)\s?)*[A-Z])(?![A-Za-z0-9_=])", para_text(p)):
                    seen.setdefault(m.group(1), set()).update(re.findall(r"[A-Z]", m.group(2)))
    return {k for k, v in seen.items() if "A" in v and len(v) > 1 and not _CLASS_NOT.search(k)}


def _class_cells(tbl):
    """表格里整格只有一个字母、却不是变量的格子：一列（行）里是 A、B、C 这样的类别名，或在“单位”那一列。"""
    rows = [tr.findall(W("tc")) for tr in tbl.findall(W("tr"))]
    text = lambda tc: norm("".join(t.text or "" for t in tc.iter(W("t"))))
    out = set()
    lines = [[r[k] for r in rows if k < len(r)] for k in range(max(map(len, rows), default=0))] + rows
    for line in lines:
        if not line:
            continue
        ones = [tc for tc in line if re.fullmatch(r"[A-Za-z]", text(tc))]
        if re.search(r"单位$", text(line[0])) or {"A", "B"} <= {text(tc) for tc in ones} and not re.search(
                r"符号|变量|参数|记号", text(line[0])):
            out |= set(ones)
    return out


def _symbol_cells(tbl):
    """“符号”“变量”那一列里整格只有一个字母的格子：是变量。"""
    rows = [tr.findall(W("tc")) for tr in tbl.findall(W("tr"))]
    text = lambda tc: norm("".join(t.text or "" for t in tc.iter(W("t"))))
    if not rows:
        return set()
    at = [k for k, tc in enumerate(rows[0]) if re.fullmatch(r"(?:数学|变量|参数)?(?:符号|记号)|变量|参数", text(tc))]
    out = {r[k] for r in rows[1:] for k in at if k < len(r) and re.fullmatch(r"[A-Za-z]", text(r[k]))}
    first = [r[0] for r in rows if r]
    if any(re.search(r"R(?:²|2)$", text(tc)) for tc in first):           # 回归表底部的样本量 N
        out |= {tc for tc in first if text(tc) in ("N", "n")}
    return out


_VAR_DEF_BEFORE = re.compile(r"(?:记为|记作|设为|设|令|取|表示为|当)\s?$")
_VAR_DEF_AFTER = re.compile(r"^\s?(?:表示|代表|为(?!了|什么|何))")




def _italic_in_para(p, letters, classes=(), after_eq=False, names=None):
    """把段落里写成正体的变量改成斜体，返回改了的字母列表。classes：后面跟类别名的名词（见 _class_prefixes）；
    after_eq：紧跟在公式后面，“其中，A 为……”说的是公式里的量（别处的“A 为优秀，B 为良好”是等级）；
    names：多字母变量名的正则（见 variable_names）。"""
    chars, sup, low = [], set(), set()  # (字符, w:t, 在 w:t 里的位置)；改不了的位置 w:t 为 None；上、下角标所在的位置
    subs, slant = {}, set()             # 下标里的字 → (w:t, 位置)；本来就是斜体的位置
    for r in _walk_runs(p):
        if r.tag != W("r"):
            chars.append(("∎", None, 0))
            continue
        rPr = r.find(W("rPr"))
        fixed = _is_on(rPr, "i") or rPr is not None and (
            rPr.find(W("vertAlign")) is not None or MONO_FONTS.search(latin_fonts(rPr.find(W("rFonts")))))
        va = rPr.find(W("vertAlign")) if rPr is not None else None
        for c in r:
            if c.tag == W("t"):
                if va is not None and va.get(W("val")) in ("superscript", "subscript"):
                    (sup if va.get(W("val")) == "superscript" else low).update(range(len(chars), len(chars) + len(c.text or "")))
                    if va.get(W("val")) == "subscript" and not _is_on(rPr, "i"):
                        subs.update((len(chars) + k, (c, k)) for k in range(len(c.text or "")))
                if _is_on(rPr, "i"):
                    slant.update(range(len(chars), len(chars) + len(c.text or "")))
                chars += [(ch, None if fixed else c, k) for k, ch in enumerate(c.text or "")]
            elif c.tag != W("rPr"):
                chars.append(("-" if c.tag == W("noBreakHyphen") else " " if c.tag in (W("tab"), W("br")) else "∎", None, 0))
    s = "".join(ch for ch, _, _ in chars)
    hits, found = {}, []            # w:t → 要改的位置；改了的字母
    for m in names.finditer(s) if names is not None else ():
        a, z = m.start(1), m.end()
        if z < len(s) and re.match(r"[A-Za-z0-9_\-]", s[z]) and z not in low and z not in sup or a in low or a in sup:
            continue
        near = re.search(r"([A-Za-z]{2,})[\s-]$", s[:m.start()]), re.match(r"[\s-]([A-Za-z]{2,})", s[z:])
        if any(x and not names.fullmatch(x.group(1)) for x in near):
            continue                # “Social Capital”“Health Economics”：英文词组里的普通词
        spots = [(chars[k][1], chars[k][2], k) for k in range(a, z) if chars[k][1] is not None and chars[k][0].isalpha()]      # 名称里的数字用正体
        for t, at, k in spots:
            hits.setdefault(t, []).append(at)
            slant.add(k)
        if spots:
            found.append(m.group(1))
    for k, (ch, t, at) in enumerate(chars):
        if t is None or not re.match(r"[A-Za-z]", ch) or k in slant:
            continue
        before, after = s[:k], s[k + 1:]
        if k + 1 in low and not re.search(r"[A-Za-z0-9_\-./]$", before):     # 带下标的单个字母：P_r、x_min、s_1
            z = next((x for x in range(k + 1, len(s) + 1) if x not in low), len(s))
            if ch.islower() and ch != "p" or ch in letters or re.fullmatch(r"[a-z]{1,4}", s[k + 1:z]):   # pH、H₂O 之类不算
                if not re.match(r"[A-Za-z]", s[z:z + 1]):
                    hits.setdefault(t, []).append(at)
                    found.append(ch)
            continue
        if ch == "e" or ch == "d" and not _VAR_OP.match(after):
            continue                # 自然底数 e、微分号 d 用正体；“d = 5”是变量
        if re.search(r"[A-Za-zΩ℃][·⋅•*/]$", before):
            continue                # 单位：kW·h
        if ch == "R" and not re.search(r"[A-Za-z0-9]$", before) and (after[:1] == "²" or after[:1] == "2" and k + 1 in sup):
            hits.setdefault(t, []).append(at)       # 拟合优度 R²
            found.append(ch)
            continue
        if before[-1:] in _VAR_NEAR and not (before[-1:] in "*＊" and ch in "pP" and _VAR_OP.match(after)) or after[:1] in _VAR_NEAR or after.startswith("++") \
                or re.search(r"\d\s?$|[A-Za-z]{2,}\s$", before) or re.match(r"^\s[A-Za-z]{2,}|^\s?[)）]", after):
            continue                # 缩写、单位（5 s）、英文短语、序号 a）
        named = _NAME_AFTER.match(_VAR_LIST_AFTER.sub("", after)) or _NAME_BEFORE.search(_VAR_LIST_BEFORE.sub("", before)) \
            or _VAR_LIST_BEFORE.sub("", before).rstrip()[-2:] in classes
        if ch.islower() or re.search(r"第\s?$", before):      # “第 k 类”“样本 x”：代号一般用大写，小写的是下标、变量
            named = re.match(r"^\s?(?:型|射线)", after)
        told = (after_eq or "式中" in s[:k]) and _VAR_DEF_AFTER.match(after) \
            or _VAR_DEF_BEFORE.search(before) and re.match(r"^\s?(?:[，,。；;]|$|[较越]|为|表示|取)", after)      # “其中，A 为面积”“维度记为 H”
        told = told or re.search(r"(?:…|\.{3}|⋯)\s?[,，、]\s?$", before) and ch.islower()         # i=1,2,…,n
        if _VAR_OP.match(after) or ch in "tFzZ" and _VAR_DF.match(after) or ch in "pPtTFrRzZ" and _VAR_STAT.match(after) or (ch in letters or told) and not named:
            hits.setdefault(t, []).append(at)
            found.append(ch)
    spot = {(id(t), at) for t, ats in hits.items() for at in ats}
    for k in sorted(low):                       # μ_i、FC_it 的下标：个体、时期的序号，是变量
        if k - 1 in low:
            continue
        z = next((x for x in range(k, len(s) + 1) if x not in low), len(s))
        sub = s[k:z].replace("\u200d", "")
        base = k and (re.match(r"[α-ωΑ-Ω]", s[k - 1]) or k - 1 in slant or (id(chars[k - 1][1]), chars[k - 1][2]) in spot)
        if base and re.search(r"[a-z]", sub) and is_index(sub):
            for x in range(k, z):
                if x in subs and s[x].isalpha():
                    hits.setdefault(subs[x][0], []).append(subs[x][1])
                    found.append(s[x])
    for t, ats in hits.items():
        r, text = t.getparent(), t.text
        rPr = r.find(W("rPr"))
        pieces, pos = [], 0
        ats = sorted(set(ats))
        for at in ats:
            if pieces and pos == at and pieces[-1][1]:
                pieces[-1] = (pieces[-1][0] + text[at], True)         # 连着的几个字母放在一起
            else:
                pieces += [(text[pos:at], False), (text[at], True)]
            pos = at + 1
        pieces.append((text[pos:], False))
        tail = list(t.itersiblings())
        anchor = r
        for seg, ital in [x for x in pieces if x[0]] + ([(None, False)] if tail else []):
            nr = OxmlElement("w:r")
            if rPr is not None:
                nr.append(copy.deepcopy(rPr))
            if ital:
                if nr.find(W("rPr")) is None:
                    nr.insert(0, OxmlElement("w:rPr"))
                _set_child(nr.find(W("rPr")), "i", RPR_ORDER)
            if seg is None:         # 原 run 里排在这段文字后面的内容（制表符、换行、别的文字）
                for c in tail:
                    nr.append(c)
            else:
                nt = OxmlElement("w:t")
                nt.text = seg
                nt.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                nr.append(nt)
            anchor.addnext(nr)
            anchor = nr
        r.remove(t)
        if all(c.tag == W("rPr") for c in r):
            r.getparent().remove(r)
    return found


_SCRIPT = r"(?:\{[^{}]{1,12}\}|(?!(?:id|no|to|is|db)\b)[A-Za-z0-9+*]{1,2}(?![A-Za-z0-9])|(?!int(?![A-Za-z0-9]))[ijklmnt]{3}(?![A-Za-z0-9])|[\u03b1-\u03c9](?![A-Za-z0-9\u03b1-\u03c9])|(?:min|max|avg|mean|std|in|out|total|real|true|pred|rated|train|test|val|param|model)(?![A-Za-z0-9]))"
_PLAIN_SCRIPT = re.compile(rf"(?<![A-Za-z0-9_\\/.\-^])(?P<v>[A-Za-z\u03b1-\u03c9\u0391-\u03a9])(?P<s>(?:[_^]{_SCRIPT}){{1,2}})(?![_^(\[]|\.[A-Za-z])")


def plain_scripts(paras, letters, rep, names=(), upright=()):
    """正文、表格里写成 x_t、h_{t-1}、R^d 的变量：换成真正的上下标（公式里用到的字母、希腊字母，或写了花括号的）。
    names：公式里带下标的多字母变量名（EX、GDP）：正文里写成“EX_jt”“lnGDP_jt”的同样换成上下标，名称用斜体（和公式里一致）。
    upright：公式里特意设成正体的缩写（VaR）：下标照样换，名称保持正体。"""
    rx = _PLAIN_SCRIPT
    if names or upright:
        alts = "|".join(sorted(map(re.escape, {*names, *upright}), key=len, reverse=True))
        rx = re.compile(rf"(?<![A-Za-z0-9_\\/.\-^])(?:(?:ln|log|lg)(?=(?:{alts})[_^]))?(?P<v>{alts}|[A-Za-z\u03b1-\u03c9\u0391-\u03a9])"
                        rf"(?P<s>(?:[_^]{_SCRIPT}){{1,2}})(?![_^(\[]|\.[A-Za-z])")
    n = 0
    for p in paras:
        for r in list(iter_runs(p)):
            rPr = r.find(W("rPr"))
            if rPr is not None and (rPr.find(W("vertAlign")) is not None or MONO_FONTS.search(latin_fonts(rPr.find(W("rFonts"))))) \
                    or r.getparent().tag == W("hyperlink"):
                continue
            for t in r.findall(W("t")):
                text, pos, parts = t.text or "", 0, []
                for m in rx.finditer(text):
                    v = m.group("v")
                    if not (v in letters or len(v) > 1 or not v.isascii() or re.search(r"[{^]", m.group("s"))
                            or re.fullmatch(_INDEX, m.group("s")[1:])):
                        continue
                    parts += [(text[pos:m.start("v")], None, False), (v, None, v not in upright or v in names)]
                    for mark, s in re.findall(rf"([_^])({_SCRIPT})", m.group("s")):
                        s = re.sub(r"(?<![A-Za-z0-9])-|(?<=[a-z])-(?=\d)", "−", s.strip("{}"))
                        s = re.sub(r"−(?=\d)", "−\u200d", s)              # 和别处的负号一样，不在后面断行
                        index = re.fullmatch(_INDEX, s.replace("\u200d", "")) and s != "T" and s not in _SUB_WORDS          # 下标里的 i、t 是变量，用斜体；数字、min 之类用正体
                        parts += [(x, "subscript" if mark == "_" else "superscript", bool(index) and x.isalpha())
                                  for x in re.findall(r"[A-Za-z]+|[^A-Za-z]+", s)]
                    pos = m.end()
                    n += 1
                if not parts:
                    continue
                parts.append((text[pos:], None, False))
                anchor, tail = r, list(t.itersiblings())
                for s, va, ital in [x for x in parts if x[0]] + ([(None, None, False)] if tail else []):
                    nr = OxmlElement("w:r")
                    if rPr is not None:
                        nr.append(copy.deepcopy(rPr))
                    if va or ital:
                        if nr.find(W("rPr")) is None:
                            nr.insert(0, OxmlElement("w:rPr"))
                        if ital:
                            _set_child(nr.find(W("rPr")), "i", RPR_ORDER)
                        if va:
                            _set_child(nr.find(W("rPr")), "vertAlign", RPR_ORDER, val=va)
                    if s is None:
                        for c in tail:
                            nr.append(c)
                    else:
                        nt = OxmlElement("w:t")
                        nt.text = s
                        nt.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                        nr.append(nt)
                    anchor.addnext(nr)
                    anchor = nr
                r.remove(t)
                if all(c.tag == W("rPr") for c in r):
                    r.getparent().remove(r)
                break
    if n:
        rep.count("正文、表格里写成 x_t、h_{t-1} 的变量换成真正的上下标", n)


def italic_variables(blocks, rep):
    plain_scripts([p for b in blocks if b.zone in ("body", "appendix") and (
        b.kind == "p" and b.role in ("body", "tbl_note") or b.kind == "tbl" and b.role != "eq_tbl" and not is_equation_table(b.el))
        for p in ([b.el] if b.kind == "p" else b.el.iter(W("p")))], _formula_letters(blocks), rep,
        *({x for b in blocks for om in (b.el.iter(qn("m:oMath")) if b.el is not None else ()) for x in _indexed_names(om, up)} for up in (False, True)))
    letters, classes, done = _formula_letters(blocks), _class_prefixes(blocks), []
    every = sorted(variable_names(blocks), key=len, reverse=True)
    # GDP、FDI 这类说法在正文里照常用正体，只有明说是变量的（“FDI 的系数”“lnGDP”）和表格里单独占一格的才用斜体
    abbr = "|".join(x for x in every if x in _GENERAL_ABBR)
    words = [x for x in every if x not in _GENERAL_ABBR] + ([rf"(?:{abbr})(?=(?:\s?[、，和与及]\s?[A-Za-z]+)*\s?的?(?:估计|回归)?系数)|(?:(?<=ln)|(?<=lg)|(?<=log))(?:{abbr})"] if abbr else [])
    made = lambda xs: re.compile(rf"(?<![A-Za-z0-9_\-])(?:ln|log|lg)?({'|'.join(xs)})(?:(?<!\d)\d)?") if xs else None
    names, whole = made(words), made(every)
    prev = None
    for b in blocks:
        after_eq = prev is not None and (prev.role in ("equation", "eq_tbl") or prev.kind == "tbl" and is_equation_table(prev.el))
        prev = b if b.role != "blank" else prev
        if b.zone in ("zh_abs", "en_abs") and b.kind == "p" and b.role == "body":        # 英文里 a、I 是单词，只认“p<0.01”这类写法
            done += _italic_in_para(b.el, letters if b.zone == "zh_abs" else set(), classes, names=names if b.zone == "zh_abs" else None)
        if b.zone not in ("body", "appendix"):
            continue
        if b.kind == "p" and b.role in ("fig_caption", "tbl_caption"):
            done += _italic_in_para(b.el, letters, classes, names=names)
        if b.kind == "p" and b.role in ("body", "tbl_note"):
            done += _italic_in_para(b.el, letters | {"N"} if b.role == "tbl_note" else letters, classes, after_eq, names)
        elif b.kind == "tbl" and b.role != "eq_tbl" and not is_equation_table(b.el) and not is_figure_block(b.el):
            skip, sym = _class_cells(b.el), _symbol_cells(b.el)
            for tc in (tc for tc in b.el.iter(W("tc")) if tc not in skip):
                for p in tc.findall(W("p")):
                    done += _italic_in_para(p, letters | set("ABCDEFGHIJKLMNOPQRSTUVWXYZabcfghijklmnopqrstuvwxyz") if tc in sym else letters, classes,
                                            names=whole if whole and whole.fullmatch(para_text(p).strip()) else names)
    if done:
        rep.count(f"写成正体的变量改成斜体：{'、'.join(sorted(set(done), key=lambda x: (x.lower(), x)))}"
                  "（规范：代表变量的英文字母用斜体。只改了公式里用到的、后面跟着等号或不等号的字母、“p 值”“t 检验”这类写法，"
                  "以及公式里带下标 i、t 的或变量定义表里列出的变量名，"
                  "请扫一眼有没有不是变量的）", len(done))


# ───────────────────────── 表格：三线表 ─────────────────────────

def _border(tag, val, sz=0):
    el = OxmlElement("w:" + tag)
    el.set(W("val"), val)
    el.set(W("sz"), str(sz))
    el.set(W("space"), "0")
    el.set(W("color"), "auto")
    return el


def _style_is(p, style_id):
    ps = p.find(W("pPr") + "/" + W("pStyle"))
    return ps is not None and ps.get(W("val")) == style_id


def _is_code_table(tbl):
    """一半以上的文字是等宽字体：代码块（很多代码高亮工具把代码贴成表格）；或本脚本已经按代码排过。"""
    ps = [p for tc in tbl.iter(W("tc")) for p in tc.findall(W("p")) if norm(para_text(p))]
    if ps and all(_style_is(p, "XufeCode") for p in ps):
        return True
    mono = total = 0
    for r in tbl.iter(W("r")):
        n = len("".join(t.text or "" for t in r.findall(W("t"))).strip())
        if not n:
            continue
        rf = r.find(W("rPr") + "/" + W("rFonts"))
        total += n
        if MONO_FONTS.search(latin_fonts(rf)):
            mono += n
    return total > 0 and mono * 2 >= total


EMU_PER_TWIP = 635
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def fit_table_width(tbl, rep):
    """比版心宽的表格（多半来自横向页）按比例缩到版心宽度。返回缩放比例（没缩返回 1）。"""
    grid = tbl.find(W("tblGrid"))
    cols = [gc for gc in grid.findall(W("gridCol"))] if grid is not None else []
    total = sum(int(gc.get(W("w"), 0) or 0) for gc in cols)
    tblW = tbl.find(W("tblPr") + "/" + W("tblW"))
    if tblW is not None and tblW.get(W("type")) == "dxa":
        total = max(total, int(tblW.get(W("w"), 0) or 0))
    if total <= TEXT_WIDTH + 30:
        return 1
    f = TEXT_WIDTH / total
    for gc in cols:
        gc.set(W("w"), str(int(int(gc.get(W("w"), 0) or 0) * f)))
    for tcw in tbl.iter(W("tcW")):
        if tcw.get(W("type")) in (None, "dxa"):
            tcw.set(W("w"), str(int(int(tcw.get(W("w"), 0) or 0) * f)))
    if tblW is not None and tblW.get(W("type")) in (None, "dxa"):
        tblW.set(W("w"), str(TEXT_WIDTH))
    rep.count("超出版心的宽表格按比例缩到版心宽度（规范要求纵向排版，不再用横向页）")
    return f


SIDE_GAP = 480          # 并排的图之间空两个小四字（缇）


def _scale_extent(ext, f):
    cx, cy = int(ext.get("cx", 0)), int(ext.get("cy", 0))
    ext.set("cx", str(int(cx * f)))
    ext.set("cy", str(int(cy * f)))
    for a in ext.getparent().iter("{%s}ext" % A_NS):
        if a.get("cx") is not None and int(a.get("cx")) == cx:
            a.set("cx", str(int(cx * f)))
            a.set("cy", str(int(int(a.get("cy", 0)) * f)))


MAX_FIG_H = PAGE["h"] - PAGE["top"] - PAGE["bottom"] - 3 * 400      # 版心高减去图题和上下空行


def set_run_font(r, size):
    """中文宋体、西文 Times New Roman，字号 size 磅。"""
    if r.find(W("rPr")) is None:
        r.insert(0, OxmlElement("w:rPr"))
    rPr = r.find(W("rPr"))
    _set_child(rPr, "rFonts", RPR_ORDER, ascii="Times New Roman", hAnsi="Times New Roman", eastAsia="宋体", cs="Times New Roman")
    for tag in ("sz", "szCs"):
        _set_child(rPr, tag, RPR_ORDER, val=str(int(size * 2)))


def inline_pictures(p, rep):
    """单独占一段的浮动图片改成嵌入型：居中、图题紧跟在图下方；浮动图片会和图题、正文错位。"""
    n = 0
    for anchor in list(p.iter("{%s}anchor" % WP_NS)):
        inline = etree.Element("{%s}inline" % WP_NS, nsmap=anchor.nsmap)
        for k in ("distT", "distB", "distL", "distR"):
            inline.set(k, "0")
        for tag in ("extent", "effectExtent", "docPr", "cNvGraphicFramePr"):
            e = anchor.find("{%s}%s" % (WP_NS, tag))
            if e is not None:
                inline.append(e)
        g = anchor.find("{%s}graphic" % A_NS)
        if g is None:
            continue
        inline.append(g)
        anchor.getparent().replace(anchor, inline)
        n += 1
    if n:
        rep.count("浮动的图片改成嵌入型（居中，图题紧跟在图下方）", n)


def fit_images(p, rep, limit=None):
    """段落里比版心宽的图片（嵌入型或浮动型、DrawingML 或 VML）按比例缩到版心宽度。
    一段里并排的几张嵌入型图片合起来比版心宽时，按同一比例一起缩小。"""
    limit_emu = (limit or TEXT_WIDTH) * EMU_PER_TWIP
    n = tall = 0
    inline = [e for e in p.iter("{%s}extent" % WP_NS) if etree.QName(e.getparent()).localname == "inline"]
    if len(inline) > 1:
        gaps = SIDE_GAP * EMU_PER_TWIP * (len(inline) - 1)
        total = sum(int(e.get("cx", 0)) for e in inline)
        if total + gaps > limit_emu * 1.01:
            for e in inline:
                _scale_extent(e, (limit_emu - gaps) / total)
            n += len(inline)
    for ext in p.iter("{%s}extent" % WP_NS):
        cx = int(ext.get("cx", 0))
        if cx <= limit_emu * 1.01:
            continue
        _scale_extent(ext, limit_emu / cx)
        n += 1
    for ext in p.iter("{%s}extent" % WP_NS):      # 太高的图连同图题要放得进一页，否则会伸进下边距
        cy = int(ext.get("cy", 0))
        if cy > MAX_FIG_H * EMU_PER_TWIP * 1.01:
            _scale_extent(ext, MAX_FIG_H * EMU_PER_TWIP / cy)
            tall += 1
    if tall:
        rep.count("比一页还高的图片按比例缩小，和图题一起放进一页", tall)
    for shape in p.iter("{urn:schemas-microsoft-com:vml}shape"):
        st = shape.get("style") or ""
        mw = re.search(r"width:([\d.]+)pt", st)
        mh = re.search(r"height:([\d.]+)pt", st)
        if not mw or float(mw.group(1)) * 20 <= (limit or TEXT_WIDTH) * 1.01:
            continue
        f = (limit or TEXT_WIDTH) / 20 / float(mw.group(1))
        st = st.replace(mw.group(0), "width:%.1fpt" % (float(mw.group(1)) * f))
        if mh:
            st = st.replace(mh.group(0), "height:%.1fpt" % (float(mh.group(1)) * f))
        shape.set("style", st)
        n += 1
    if n:
        rep.count("超出版心的图片按比例缩到版心宽度", n)
    return n


def plain_math(rows):
    """表头原来整行加粗时（以前的版本这样排），里面的公式跟着文字一起取消加粗。只有个别符号加粗的是作者写的矩阵、向量，不动。"""
    ps = [p for tr in rows for p in tr.iter(W("p"))]
    runs = [r for p in ps for r in iter_runs(p) if norm("".join(t.text or "" for t in r.findall(W("t"))))]
    sty = [s for p in ps for s in p.iter(qn("m:sty"))]
    if not runs or not all(_is_on(r.find(W("rPr")), "b") for r in runs) or any(s.get(qn("m:val")) not in ("b", "bi") for s in sty):
        return
    for s in sty:
        s.set(qn("m:val"), "p" if s.get(qn("m:val")) == "b" else "i")
    for p in ps:
        for r in p.iter(qn("m:r")):
            if r.find(W("rPr")) is not None:
                _drop(r.find(W("rPr")), "b", "bCs")


def bold_math(p):
    """和文字一起加粗的公式（Markdown 里写成 **$x$** 的）。"""
    for r in p.iter(qn("m:r")):
        rPr = r.find(qn("m:rPr"))
        if rPr is not None and rPr.find(qn("m:nor")) is not None:
            wr = r.find(W("rPr"))
            if wr is None:
                wr = OxmlElement("w:rPr")
                rPr.addnext(wr)
            _set_child(wr, "b", RPR_ORDER)
            continue
        if rPr is None:
            rPr = OxmlElement("m:rPr")
            r.insert(0, rPr)
        sty = rPr.find(qn("m:sty"))
        if sty is None:
            sty = OxmlElement("m:sty")
            scr = rPr.find(qn("m:scr"))
            scr.addnext(sty) if scr is not None else rPr.insert(0, sty)
            sty.set(qn("m:val"), "i")
        sty.set(qn("m:val"), "b" if sty.get(qn("m:val")) in ("p", "b") else "bi")


def _paired_rows(rows, header):
    """回归表里系数行的序号：下一行第一格空着、别的格是括号里的 t 值或标准误，两行不能分在两页。"""
    text = lambda tc: norm("".join(t.text or "" for t in tc.iter(W("t"), qn("m:t"))))
    out = set()
    for k in range(header, len(rows) - 1):
        a, b = ([text(tc) for tc in r.findall(W("tc"))] for r in (rows[k], rows[k + 1]))
        data = [x for x in b[1:] if x]
        if a and a[0] and b and not b[0] and data and all(re.match(r"^[（(\[]", x) for x in data):
            out.add(k)
    return out


SHORT_TABLE = 16        # 行数不超过它的表整表不跨页（约半页高；更高的整张挪到下一页，会在上一页留下大片空白）
SHORT_LINES = 20        # 行数不多、但单元格折行多的表：文字总行数（每行取最高的一格）超过它也算长表


def _data_table_with_pictures(tbl):
    """有的格子里放了图片的数据表（“损失曲线”一列是缩略图）：第一行每格都是文字表头，下面的格子多半也是文字。"""
    rows = [tr.findall(W("tc")) for tr in tbl.findall(W("tr"))]
    text = lambda tc: norm("".join(t.text or "" for t in tc.iter(W("t"), qn("m:t"))))
    if len(rows) < 3 or len(rows[0]) < 2 or any(not text(tc) or len(text(tc)) > 20 or has_image(tc) for tc in rows[0]):
        return False
    rest = [tc for tr in rows[1:] for tc in tr]
    return sum(1 for tc in rest if has_image(tc)) * 2 < len(rest) and sum(1 for tc in rest if text(tc)) * 2 >= len(rest)


def format_table(tbl, S, keep_rstyles, rep, note_follows=False):
    """三线表：上下线 1.5 磅，表头下线 0.25 磅，无竖线；表内文字五号。
    note_follows：表下紧跟表注时，末行设“与下段同页”，表注不会单独落到下一页（规范：表注附注于表下）。"""
    if equation_layout(tbl):
        rep.count("公式排版用的表格（公式居中、编号靠右）保持原样")
        if tbl.find(".//" + qn("m:oMath")) is None and tbl.find(".//" + W("object")) is None:
            rep.warn("有公式是图片（新版 Word 另存为 .doc 时会这样）：建议在 Word 里换成公式（插入 → 公式）；"
                     "从 .doc 转来的，用 word_tools.py to-docx 重新转换可以还原成可编辑的公式")
        return
    if (tbl.find(".//" + W("drawing")) is not None or tbl.find(".//" + W("pict")) is not None) and not _data_table_with_pictures(tbl):
        rep.warn("有表格里含图片（可能是排版用的表格），未改成三线表，请人工确认")
        for p in (p for tc in tbl.iter(W("tc")) for p in tc.findall(W("p")) if has_image(p)):
            set_ppr(p, "spacing", line="240", lineRule="auto")   # 全文固定值 20 磅会把格子里的图裁成一条
        return
    fit_table_width(tbl, rep)
    ps = [p for tc in tbl.iter(W("tc")) for p in tc.findall(W("p"))]
    if _is_code_table(tbl) or all(len(tr.findall(W("tc"))) == 1 for tr in tbl.findall(W("tr"))) \
            and looks_code([code_score(ln) for p in ps for ln in para_lines(p) if ln.strip()]):      # 单列表格里贴的代码
        for p in ps:
            format_code(p, 1, 99, S, _direct_indent(p))
        rep.count("排在表格里的程序代码：小四宋体、固定值 20 磅，表格框线保持原样（不改成三线表）")
        return
    if equation_cells(tbl) is not None:
        rep.count("公式排版用的表格（公式居中、编号靠右）保持原样")
        return
    tblPr = tbl.find(W("tblPr"))
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.insert(0, tblPr)
    _drop(tblPr, "tblStyle", "tblLook", "tblInd", "tblBorders", "shd", "tblpPr")
    _set_child(tblPr, "jc", TBLPR_ORDER, val="center")
    borders = OxmlElement("w:tblBorders")
    borders.append(_border("top", "single", 12))
    borders.append(_border("left", "none"))
    borders.append(_border("bottom", "single", 12))
    borders.append(_border("right", "none"))
    borders.append(_border("insideH", "none"))
    borders.append(_border("insideV", "none"))
    _insert_ordered(tblPr, borders, TBLPR_ORDER)

    rows = tbl.findall(W("tr"))
    header = header_rows(tbl)
    margin, size = fit_columns(tbl, header if len(rows) > header else 0, rep)
    grid_rows, col_w = table_grid(tbl)
    wraps = {}                # 单元格 → 一行放不放得下；一列里有放不下的，整列都算，免得同一列有的靠左有的居中
    if grid_rows is not None:
        cells = [(at, span, tc) for row in grid_rows[header:] for at, span, tc in row]
        long = {tc: any(len(_pieces(t.strip())) > 1 and text_width(t, size) > sum(col_w[at:at + span]) - margin for t in _cell_lines(tc))
                for at, span, tc in cells}
        long_cols = {at for at, span, tc in cells if span == 1 and long[tc]}
        wraps = {tc: at in long_cols if span == 1 else long[tc] for at, span, tc in cells}
    paired = _paired_rows(rows, header)
    short = len(rows) <= SHORT_TABLE
    if short and grid_rows is not None:
        short = sum(max(sum(wrapped_lines(t, (sum(col_w[at:at + span]) - margin) * 10.5 / size) for t in _cell_lines(tc)) if _merge_of(tc) is None else 1
                        for at, span, tc in row) for row in grid_rows) <= SHORT_LINES
    plain_head = len(rows) > header          # 表头不加粗：规范没有规定，照参考论文
    if plain_head:
        plain_math(rows[:header])
    for ri, tr in enumerate(rows):
        _drop(tr, "tblPrEx")
        # 行不跨页断开；表头行标成“标题行”，跨页时 Word / WPS 会在下一页重复表头
        trPr = tr.find(W("trPr"))
        if trPr is None:
            trPr = OxmlElement("w:trPr")
            tr.insert(0, trPr)
        if trPr.find(W("cantSplit")) is None:
            trPr.insert(0, OxmlElement("w:cantSplit"))
        if ri < header and len(rows) > header and trPr.find(W("tblHeader")) is None:
            trPr.append(OxmlElement("w:tblHeader"))
        for tc in tr.findall(W("tc")):
            tcPr = tc.find(W("tcPr"))
            if tcPr is None:
                tcPr = OxmlElement("w:tcPr")
                tc.insert(0, tcPr)
            _drop(tcPr, "tcBorders", "shd")
            if ri == header - 1 and len(rows) > header:
                tb = OxmlElement("w:tcBorders")
                tb.append(_border("bottom", "single", 2))
                _insert_ordered(tcPr, tb, TCPR_ORDER)
            if tcPr.find(W("vAlign")) is None:
                _set_child(tcPr, "vAlign", TCPR_ORDER, val="center")
            long_text = wraps[tc] if tc in wraps else len(norm("".join(t.text or "" for t in tc.iter(W("t"))))) > 20
            for p in tc.findall(W("p")):
                reset_ppr(p, S["tbl_text"], keep=() if ri < header else ("jc",))
                if ri < len(rows) - 1 and (short or ri <= header or ri in paired):   # 短表整表不跨页；长表允许跨页，但表头至少带两行数据
                    set_ppr(p, "keepNext")
                if note_follows and (ri == len(rows) - 1 or ri >= len(rows) - 3 and ri >= header):     # 表注和最后三行在一起：续表不只剩一行“合计”
                    set_ppr(p, "keepNext")
                jc = p.find(W("pPr") + "/" + W("jc"))
                if ri >= header and long_text and (jc is None or jc.get(W("val")) == "center"):
                    # 有一行放不下的单元格时整列左对齐（居中的几行字参差不齐；Word 存盘时也会把和样式相同的“居中”去掉，
                    # 分不出是不是作者设的）
                    set_ppr(p, "jc", val="left")
                clean_runs(p, keep_rstyles, bold="drop" if plain_head and ri < header else "keep")
                for r in iter_runs(p) if size != 10.5 else ():
                    if r.find(W("rPr")) is None:
                        r.insert(0, OxmlElement("w:rPr"))
                    for tag in ("sz", "szCs"):
                        _set_child(r.find(W("rPr")), tag, RPR_ORDER, val=str(int(size * 2)))
                if has_tall_math(p) or has_image(p):      # 固定行距会把分式之类裁掉；上下各留 3 磅，免得分母、下限贴着框线和邻行
                    set_ppr(p, "spacing", before=60, after=60, line=400, lineRule="atLeast")
    rep.count("表格改为三线表（上下线 1.5 磅、表头线 0.25 磅、无竖线），表头不加粗，表内文字五号")


# ───────────────────────── 目录 ─────────────────────────

def make_toc_blocks(S):
    head = new_para(make_run("目　　录"))   # 规范：两字间距两个字符
    reset_ppr(head, S["toc_head"])
    field = OxmlElement("w:p")
    reset_ppr(field, S["toc1"])

    def fld(kind):
        r = OxmlElement("w:r")
        fc = OxmlElement("w:fldChar")
        fc.set(W("fldCharType"), kind)
        r.append(fc)
        return r

    instr = OxmlElement("w:r")
    it = OxmlElement("w:instrText")
    it.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    it.text = ' TOC \\o "1-3" \\h \\z \\u '
    instr.append(it)
    for r in (fld("begin"), instr, fld("separate"),
              make_run("（目录尚未生成：在 Word 中右键此处 → 更新域 → 更新整个目录）"), fld("end")):
        field.append(r)
    return Block(head, "p", "toc_heading"), Block(field, "p", "toc_field")


# ───────────────────────── 独创性声明（学校模板原文） ─────────────────────────

DECLARATION = [
    "本人郑重声明：所呈交的毕业论文是本人在导师的指导下取得的成果，论文写作严格遵循学术规范。"
    "对本论文的研究做出重要贡献的个人和集体，均已在文中以明确方式标明。因本毕业论文引起的法律结果完全由本人承担。",
    "本毕业论文成果归西安财经大学所有。",
    "特此声明",
]


def decl_sign_lines(major="", sid="", sign="", date=""):
    """签名区照 2027 届封皮模板的文字：签名、专业、学号三行加一行日期（不写“日期：”）。
    生成论文、补声明页时都留空由本人填写；修正时只照搬原稿里本人已经填好的。"""
    return ("毕业论文签名：" + sign, "专业：" + major, "学号：" + sid, date or "　　年　　月　　日")


def decl_sign_layout(p):
    """签名区在页面右侧，签名、专业、学号三行的标签左端对齐，从离版心左边 24 个字处起，右边留约 6 个字给本人手写；
    空白日期行的“年”再往右 3 个字，前面留出写年份的地方（参考论文的排法）。行距固定值 20 磅（规范的全文行距）。"""
    blank_date = re.match(r"^[\s　]*年", para_text(p))
    set_ppr(p, "spacing", before=0, after=0, line=400, lineRule="exact")
    set_ppr(p, "ind", left=6000 if blank_date else 5760, firstLine=0, firstLineChars=0)
    set_ppr(p, "jc", val="left")


# ───────────────────────── 空行规则 ─────────────────────────
# 规范里的“上下各空一行”“图与上文留一行空格”等，用空段落实现（与学校模板做法一致）。

GAP_BEFORE = {"fig_tbl": 1, "decl_title": 3, "zh_title": 1, "zh_abs_heading": 1, "zh_keywords": 1, "en_title": 1,
              "en_abs_heading": 1, "en_keywords": 1, "toc_heading": 0, "toc_field": 0, "h1": 0, "h2": 0,
              "h3": 0, "figure": 1, "tbl_caption": 1, "ref_heading": 1, "appendix_heading": 0,
              "appendix_title": 1, "ack_heading": 1}
GAP_AFTER = {"fig_tbl": 1, "decl_title": 2, "zh_title": 1, "zh_subtitle": 1, "zh_abs_heading": 1, "en_title": 1,
             "en_abs_heading": 1, "toc_heading": 0, "toc_field": 0, "h1": 0, "h2": 0, "h3": 0,
             "fig_caption": 1, "tbl": 1, "tbl_note": 1, "ref_heading": 1, "appendix_heading": 0,
             "appendix_title": 1, "ack_heading": 1}
GAP_ZERO = {("decl_title", "decl_title"), ("zh_title", "zh_subtitle"), ("figure", "fig_caption"), ("fig_tbl", "fig_caption"),
            ("tbl_caption", "tbl"), ("tbl_caption", "tbl_unit"), ("tbl_unit", "tbl"), ("tbl", "tbl_note"),
            ("tbl_note", "tbl_note")}


def _gap(a, b):
    ra, rb = (a.role if a else None), b.role
    if a is not None and a.zone == "cover" and b.zone == "cover":
        return None
    if (ra, rb) in GAP_ZERO:
        return 0
    if rb == "h1" and b.zone == "body":
        return 0   # 每章另起一页：上一章以图表结尾时，图表后面的空行不留，免得落到新一页页首、把章标题往下顶一行
    if ra == rb == "decl_body" and para_text(b.el).strip().startswith("特此声明"):
        return 1   # 照封皮模板：“特此声明”与上文空一行
    if ra == rb and ra in ("body", "ref_item") and a.zone == b.zone:
        return 0   # 正文段落之间、参考文献条目之间不空行（多按的回车）
    eq = lambda x: x is not None and (x.role in ("equation", "eq_tbl") or _is_equation_block(x))
    if a is not None and a.kind == "tbl" and a.zone in ("cover", "decl"):
        ga = None   # 封面、声明里的表格不按“表后空一行”
    else:
        ga = 0 if eq(a) else GAP_AFTER.get(ra)       # 公式和上下文之间不空行（规范：公式不得随意加大行间距）
    gb = 0 if eq(b) else GAP_BEFORE.get(rb)
    if ga is None and gb is None:
        return None
    return max(ga or 0, gb or 0)


_LEVEL4 = re.compile(r"^\s*(?:[（(][一二三四五六七八九十\d]{1,3}[)）]|\d{1,2}[)）]|[①-⑳]|\d+(?:[.．]\d+){3,})")   # 四级以后的标题编号
_SENT_END = re.compile(r"[。！？；：!?;:][”’）)》]*$")
_ITEM_START = re.compile(r"^\s*(?:[（(]?\d{1,2}[)）.、．](?!\d)|[①-⑳]|[（(]?[一二三四五六七八九十]+[)）、]|[A-Z][.．、]|"
                         r"第[一二三四五六七八九十]+[，,、]|(?:假设|H)\s?\d)")


def split_soft_returns(blocks, rep):
    """正文段落里的软回车（Shift+Enter）：句末的、后面是分项的，拆成两段（段落要首行缩进 2 字符）；
    从别处粘贴来、断在句子中间的去掉。两端对齐时，软回车前面那一行会被拉开字距铺满整行，很难看。"""
    out, n = [], 0
    for b in blocks:
        out.append(b)
        if b.kind != "p" or b.role != "body" or b.zone not in ("zh_abs", "en_abs", "body", "appendix", "ack") \
                or has_field(b.el):
            continue
        start = 0                              # 已经看过、决定保留的软回车个数
        while True:
            p = out[-1].el
            brs = [br for r in p.findall(W("r")) for br in r.findall(W("br"))
                   if br.get(W("type")) in (None, "textWrapping")]
            if len(brs) <= start:
                break
            br = brs[start]
            r = br.getparent()
            before, after, seen = "", "", False
            for x in p.iter(W("t"), W("br"), qn("m:t")):
                if x is br:
                    seen = True
                elif x.tag != W("br"):
                    before, after = (before, after + (x.text or "")) if seen else (before + (x.text or ""), after)
                elif x in brs:
                    before, after = (before, after + "\n") if seen else ("", after)      # 只看上一个软回车之后的
            before, after = before.strip(" \u3000"), after.split("\n")[0].strip(" \u3000")
            if not before or not after:                 # 多按的软回车
                r.remove(br)
            elif _SENT_END.search(before) or before.endswith(".") and b.zone == "en_abs" or _ITEM_START.match(after) \
                    or len(norm(before)) < 20 and (len(norm(after)) < 20 or re.search(r"[，,、—]$", before)):      # 诗句、短行
                p2 = OxmlElement("w:p")
                pPr = p.find(W("pPr"))
                if pPr is not None:
                    pPr2 = copy.deepcopy(pPr)
                    _drop(pPr2, "numPr", "sectPr", "pageBreakBefore")
                    p2.append(pPr2)
                r2 = OxmlElement("w:r")
                if r.find(W("rPr")) is not None:
                    r2.append(copy.deepcopy(r.find(W("rPr"))))
                for x in list(br.itersiblings()):
                    r2.append(x)
                p2.append(r2)
                for x in list(r.itersiblings()):
                    p2.append(x)
                r.remove(br)
                p.addnext(p2)
                nb = Block(p2, "p", b.role)
                nb.zone = b.zone
                out.append(nb)
                start = 0
            elif len(norm(before)) >= 20:               # 断在句子中间
                if re.search(r"[A-Za-z0-9,.]$", before) and re.match(r"[A-Za-z0-9]", after):
                    t = OxmlElement("w:t")
                    t.text = " "
                    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    br.addprevious(t)
                r.remove(br)
            else:
                start += 1
                continue
            n += 1
    if n:
        rep.count("正文段落里的软回车（Shift+Enter）：句末的拆成两段，断在句子中间的去掉", n)
    return out


def normalize_blanks(blocks, rep):
    out, prev, pending = [], None, []
    changed = 0
    for b in blocks:
        if b.role == "blank":
            pending.append(b)
            continue
        g = _gap(prev, b)
        if g is not None:
            while len(pending) > g:
                x = pending.pop()
                x.el.getparent().remove(x.el)
                changed += 1
            while len(pending) < g:
                p = OxmlElement("w:p")
                b.el.addprevious(p)
                nb = Block(p, "p", "blank")
                nb.zone = b.zone
                pending.append(nb)
                changed += 1
        out += pending + [b]
        pending, prev = [], b
    out += pending
    if changed:
        rep.count("按规范增删标题、图表上下的空行", changed)
    return out


# ───────────────────────── 分节 / 页码 ─────────────────────────

def _sect_xml(kind):
    sp = OxmlElement("w:sectPr")
    # 脚注注号 ①②③，全文接着排（规范：“注号按①②③④排序”；多于 10 条时改成每页重排，见 format_footnotes）。
    # 必须写在节属性里，写在文档设置里 Word 不认。
    fp = OxmlElement("w:footnotePr")
    nf = OxmlElement("w:numFmt")
    nf.set(W("val"), "decimalEnclosedCircleChinese")
    fp.append(nf)
    nr = OxmlElement("w:numRestart")
    nr.set(W("val"), "continuous")
    fp.append(nr)
    sp.append(fp)
    sz = OxmlElement("w:pgSz")
    sz.set(W("w"), str(PAGE["w"]))
    sz.set(W("h"), str(PAGE["h"]))
    sp.append(sz)
    mar = OxmlElement("w:pgMar")
    for k in ("top", "right", "bottom", "left", "header", "footer"):
        mar.set(W(k), str(PAGE[k]))
    mar.set(W("gutter"), "0")
    sp.append(mar)
    if kind != "none":
        pn = OxmlElement("w:pgNumType")
        pn.set(W("fmt"), "upperRoman" if kind == "roman" else "decimal")
        pn.set(W("start"), "1")
        sp.append(pn)
    cols = OxmlElement("w:cols")
    cols.set(W("space"), "425")
    sp.append(cols)
    # 行网格 15.6 磅（Word / WPS 中文文档的默认值）。只有标题样式对齐网格（其余段落 snapToGrid=0，行距仍由
    # “固定值 / 倍数”决定）：标题的倍数行距按网格行算，文字在行内居中
    grid = OxmlElement("w:docGrid")
    grid.set(W("type"), "lines")
    grid.set(W("linePitch"), "312")
    sp.append(grid)
    return sp


def _page_field_runs():
    def fld(kind):
        r = OxmlElement("w:r")
        fc = OxmlElement("w:fldChar")
        fc.set(W("fldCharType"), kind)
        r.append(fc)
        return r
    instr = OxmlElement("w:r")
    it = OxmlElement("w:instrText")
    it.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    it.text = " PAGE "
    instr.append(it)
    return [fld("begin"), instr, fld("separate"), make_run("1"), fld("end")]


def _first_blank_before(blocks, i):
    """返回 i 之前紧挨着的连续空行中最靠前的一个的下标（没有就是 i 自己）。"""
    j = i
    while j > 0 and blocks[j - 1].role == "blank" and blocks[j - 1].zone != "cover":
        j -= 1
    return j


def _set_page_break_before(block):
    el = block.el
    if block.kind == "tbl":
        el = el.find(".//" + W("p"))
        if el is None:
            return
    set_ppr(el, "pageBreakBefore")


ZONE_GROUP = {"cover": 0, "decl": 0, "zh_abs": 1, "en_abs": 1, "toc": 2, "body": 3, "refs": 3, "appendix": 3,
              "ack": 3}
GROUP_KIND = {0: "none", 1: "roman", 2: "arabic", 3: "arabic"}


def layout_sections(doc, blocks, S, rep):
    body = doc.element.body
    # 1) 每个页码分组的第一个内容块
    starts, seen = [], set()
    for i, b in enumerate(blocks):
        if b.role == "blank":
            continue
        g = ZONE_GROUP[b.zone]
        if g not in seen:
            seen.add(g)
            starts.append((i, g))
    start_blocks = [(blocks[i], g) for i, g in starts]
    # 2) 需要另起一页的块：声明、英文摘要、参考文献、附录、致谢，以及用户原有的分页
    once, en_done, prev_role = set(), False, None
    for b in blocks:
        if b.role == "blank":
            continue
        last, prev_role = prev_role, b.role
        if b.role in ("decl_title", "ref_heading", "ack_heading"):
            if b.role not in once:
                once.add(b.role)
                b.brk = True
        elif b.role == "appendix_heading":
            # 规范：附录另起一页；多个较短的附录可接排——前一个附录只有标题、没有内容时不分页
            b.brk = last not in ("appendix_heading", "appendix_title")
        elif b.role == "appendix_title" and last == "appendix_heading":
            b.brk = False   # 附录题名紧跟“附录X”（从“附录X 标题”拆出来的段落可能带着原段的分页）
        elif b.zone == "en_abs" and not en_done:
            en_done = b.brk = True
        elif b.role == "h1" and b.zone == "body":
            b.brk = True    # 每章另起一页（第一章是正文节的开头，已经另起）
    section_starts = {i for i, _ in starts}
    first_content = next((i for i, b in enumerate(blocks) if b.role != "blank"), None)
    for i, b in enumerate(blocks):
        if not b.brk or i in section_starts or i == first_content:
            continue
        k = _first_blank_before(blocks, i)
        if b.role in ("figure", "fig_tbl", "tbl_caption", "tbl_unit", "tbl") and b.zone in ("body", "appendix"):
            for x in blocks[k:i]:            # 图表正好在新一页开头：页首不空行
                if x.el.getparent() is not None:
                    x.el.getparent().remove(x.el)
                    x.role = "gone"
            _set_page_break_before(b)
            continue
        _set_page_break_before(blocks[k] if b.zone != "cover" else b)
    blocks[:] = [b for b in blocks if b.role != "gone"]
    starts = [(next(i for i, b in enumerate(blocks) if b is x), g) for x, g in start_blocks]

    # 3) 分节符：放在上一节最后一个段落里
    kinds = []
    for n, (i, g) in enumerate(starts):
        kinds.append(GROUP_KIND[g])
        if n == 0:
            continue
        j = _first_blank_before(blocks, i)
        prev = blocks[j - 1] if j > 0 else None
        if prev is None:
            continue
        if prev.kind == "p" and prev.role != "toc_field":
            holder = prev.el
        else:
            holder = OxmlElement("w:p")
            blocks[j].el.addprevious(holder)
        pPr = holder.find(W("pPr"))
        if pPr is None:
            pPr = OxmlElement("w:pPr")
            holder.insert(0, pPr)
        _insert_ordered(pPr, _sect_xml(GROUP_KIND[starts[n - 1][1]]), PPR_ORDER)
    last_g = starts[-1][1] if starts else 3
    final = body.find(W("sectPr"))
    if final is not None:
        body.remove(final)
    body.append(_sect_xml(GROUP_KIND[last_g]))
    if not kinds:
        kinds = ["arabic"]

    # 4) 页眉页脚：无页眉；页码在页脚居中
    for sec, kind in zip(doc.sections, kinds):
        ftr = sec.footer
        ftr.is_linked_to_previous = False
        paras = ftr.paragraphs
        for extra in paras[1:]:
            extra._p.getparent().remove(extra._p)
        for tbl in ftr.tables:
            tbl._tbl.getparent().remove(tbl._tbl)
        p = paras[0]._p if paras else ftr.add_paragraph()._p
        for child in list(p):
            if child.tag != W("pPr"):
                p.remove(child)
        reset_ppr(p, S["footer"])
        if kind != "none":
            for r in _page_field_runs():
                p.append(r)
    rep.count("页面统一为 A4 纵向，页边距上下 2.54cm / 左 3cm / 右 2.2cm")
    rep.count("重设分节与页码：封面、声明无页码；摘要用罗马数字；目录独立编页；正文从 1 起，页脚居中，无页眉")
    rep.count("正文每章另起一页")


def _text_before_break(p):
    for r in iter_runs(p):
        for c in r:
            if c.tag == W("br") and c.get(W("type")) == "page":
                return False
            if c.tag == W("t") and norm(c.text):
                return True
    return False


def strip_sections_and_breaks(doc, blocks):
    """去掉原有分节符和手动分页符，把“此处另起一页”的意图记到后面第一个内容块上（brk）。"""
    pending = False
    old_rids = []
    sects = list(doc.element.body.iter(W("sectPr")))
    def wide(k):
        sz = sects[k].find(W("pgSz")) if 0 <= k < len(sects) else None
        return sz is not None and (sz.get(W("orient")) == "landscape" or int(sz.get(W("w"), 0) or 0) > int(sz.get(W("h"), 0) or 0))
    beside_wide = {s for k, s in enumerate(sects) if wide(k) or wide(k + 1)}     # 为放宽表、宽图单独设的横向节
    for b in blocks:
        if b.kind != "p":
            if pending and b.kind == "tbl":
                b.brk, pending = True, False
            continue
        p = b.el
        # 空段，以及只锚着文本框（模板批注）的空段：分页意图交给后面第一个真正的内容块
        blank = b.role == "blank" or b.role == "other" and not para_text(p).strip() and not has_picture(p)
        if pending and not blank:
            b.brk, pending = True, False
        pPr = p.find(W("pPr"))
        if pPr is not None:
            sect = pPr.find(W("sectPr"))
            if sect is not None:
                t = sect.find(W("type"))
                if (t is None or t.get(W("val")) != "continuous") and not (b.zone in ("body", "appendix") and sect in beside_wide):
                    pending = True
                old_rids += [ref.get(qn("r:id")) for ref in sect if ref.tag in (W("headerReference"), W("footerReference"))]
                pPr.remove(sect)
            if b.zone != "cover":
                pbb = pPr.find(W("pageBreakBefore"))
                if pbb is not None and pbb.get(W("val")) not in ("0", "false"):
                    if blank:
                        pending = True
                    else:
                        b.brk = True
        if b.zone != "cover":
            brs = page_breaks(p)
            if brs:
                text_before = _text_before_break(p)
                for br in brs:
                    br.getparent().remove(br)
                if blank or text_before:
                    pending = True
                else:
                    b.brk = True
    final = doc.element.body.find(W("sectPr"))
    if final is not None:
        old_rids += [ref.get(qn("r:id")) for ref in final if ref.tag in (W("headerReference"), W("footerReference"))]
        for ref in list(final):
            if ref.tag in (W("headerReference"), W("footerReference")):
                final.remove(ref)
    for rid in set(old_rids) - {None}:
        try:
            doc.part.drop_rel(rid)
        except KeyError:
            pass


# ───────────────────────── 脚注 / 设置 ─────────────────────────

FOOTNOTE_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"


def _footnotes_part(doc, create=False):
    for rel in doc.part.rels.values():
        if rel.reltype == RT.FOOTNOTES:
            return rel.target_part
    if not create:
        return None
    xml = ('<w:footnotes %s>'
           '<w:footnote w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
           '<w:r><w:separator/></w:r></w:p></w:footnote>'
           '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
           '<w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
           '</w:footnotes>') % nsdecls("w")
    part = Part(PackURI("/word/footnotes.xml"), FOOTNOTE_CT, xml.encode("utf-8"), doc.part.package)
    doc.part.relate_to(part, RT.FOOTNOTES)
    return part


def add_footnote(doc, p, content):
    """在段落 p 末尾插入一个脚注引用，并写入脚注内容（build 用）。content：脚注里的 run、公式等元素。"""
    part = _footnotes_part(doc, create=True)
    root = etree.fromstring(part.blob)
    fid = max([int(f.get(W("id"))) for f in root.findall(W("footnote"))] + [0]) + 1
    fn = parse_xml(
        '<w:footnote %s w:id="%d"><w:p><w:r><w:footnoteRef/></w:r>'
        '<w:r><w:t xml:space="preserve"> </w:t></w:r></w:p></w:footnote>' % (nsdecls("w"), fid))
    for el in content:
        fn.find(W("p")).append(el)
    root.append(fn)
    part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    va = OxmlElement("w:vertAlign")
    va.set(W("val"), "superscript")
    rPr.append(va)
    r.append(rPr)
    ref = OxmlElement("w:footnoteReference")
    ref.set(W("id"), str(fid))
    r.append(ref)
    p.append(r)


def _footnote_mark(p):
    """脚注区的注号：去掉上角标，和注文之间空一个半角空格。"""
    ref = p.find(".//" + W("footnoteRef"))
    if ref is None:
        return
    r = ref.getparent()
    rPr = r.find(W("rPr"))
    if rPr is not None:
        _drop(rPr, "rStyle", "vertAlign", "position")
        if not len(rPr):
            r.remove(rPr)
    if ref.getnext() is not None:      # 注号和文字在同一个 run 里
        return
    nxt = next((x for x in r.itersiblings() if x.tag == W("r") and x.find(W("footnoteRef")) is None), None)
    if nxt is not None and not re.match(r"[\s　]", "".join(
            (c.text or "") if c.tag == W("t") else "\t" if c.tag == W("tab") else "" for c in nxt) or " "):
        r.addnext(make_run(" "))


def format_footnotes(doc, S, keep_rstyles, rep):
    """脚注：小五宋体，注号 ①②③ 全文接着排。Word 的带圈数字只到 ⑩，多于 10 条时每页重新从 ① 开始。正文里的注号用右上角标；
    脚注区里的注号照规范“空两格后写出相应的注号，再写注文，用小五宋体”，和注文同样大小、不设上角标
    （设了上角标只有 4.6 磅，看不清）。"""
    marks = 0
    for ref in doc.element.body.iter(W("footnoteReference")):
        r = ref.getparent()
        rPr = r.find(W("rPr"))
        if rPr is None:
            rPr = OxmlElement("w:rPr")
            r.insert(0, rPr)
        va = rPr.find(W("vertAlign"))
        if (va is None or va.get(W("val")) != "superscript") and rPr.find(W("rStyle")) is None:
            marks += 1
        _set_child(rPr, "vertAlign", RPR_ORDER, val="superscript")
    if marks:
        rep.count("正文里的脚注号改为右上角标", marks)
    part = _footnotes_part(doc)
    if part is None:
        return 0
    root = etree.fromstring(part.blob)
    n = 0
    for fn in root.findall(W("footnote")):
        if fn.get(W("type")) in ("separator", "continuationSeparator", "continuationNotice"):
            continue
        n += 1
        for p in fn.findall(W("p")):
            reset_ppr(p, S["footnote"])
            clean_runs(p, keep_rstyles)
            _footnote_mark(p)
    if not n:
        return 0
    for kind, mark in (("separator", "separator"), ("continuationSeparator", "continuationSeparator")):
        for fn in root.findall(W("footnote")):           # 规范：“用横线与正文分开”，横线被删掉的补回来
            if fn.get(W("type")) == kind and fn.find(".//" + W(mark)) is None and fn.find(W("p")) is not None:
                r = fn.find(W("p")).find(W("r"))
                if r is None:
                    r = etree.SubElement(fn.find(W("p")), W("r"))
                etree.SubElement(r, W(mark))
                if kind == "separator":
                    rep.count("补上脚注和正文之间的横线")
    part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    rep.count("脚注统一为小五宋体，注号 ①②③" + ("（共 %d 条，Word 的带圈数字只到 ⑩，所以每页重新编号）" % n if n > 10
                                         else "，全文接着排"), n)
    return n


_COMPAT_BEFORE = ("useSingleBorderforContiguousCells", "wpJustification", "noTabHangInd", "noLeading", "spaceForUL",
                  "noColumnBalance", "balanceSingleByteDoubleByteWidth", "noExtraLineSpacing",
                  "doNotLeaveBackslashAlone", "ulTrailSpace")       # 按格式规定排在 doNotExpandShiftReturn 前面的


def clean_settings(doc):
    settings = doc.settings.element
    _drop(settings, "evenAndOddHeaders", "mirrorMargins", "gutterAtTop", "bookFoldPrinting", "updateFields")
    # 留下的软回车：两端对齐时不把它前面那一行的字距拉开（Word 选项“不扩展以 Shift+Enter 结尾的行的字符间距”）
    compat = settings.find(W("compat"))
    if compat is not None and compat.find(W("doNotExpandShiftReturn")) is None:
        at = max([k + 1 for k, c in enumerate(compat) if etree.QName(c).localname in _COMPAT_BEFORE], default=0)
        compat.insert(at, OxmlElement("w:doNotExpandShiftReturn"))


def set_update_fields(doc, on=True):
    settings = doc.settings.element
    _drop(settings, "updateFields")
    if on:
        el = OxmlElement("w:updateFields")
        el.set(W("val"), "true")
        settings.insert(0, el)


# ───────────────────────── 报告 ─────────────────────────

class Report:
    def __init__(self):
        self.changes = {}
        self.warnings = []
        self.renumbered = []
        self.chapter_style_captions = 0
        self.ref_count = self.ref_foreign = self.ref_top = 0      # ref_top：最大的序号（列表保留原序号时可能比条数大）
        self.parts = {}
        self.keywords = {}     # zh / en 关键词个数

    def count(self, what, n=1):
        self.changes[what] = self.changes.get(what, 0) + n

    def warn(self, msg):
        if msg not in self.warnings:
            self.warnings.append(msg)

    def to_markdown(self, title="格式处理报告"):
        out = [f"# {title}", "", "依据：《西安财经大学本科毕业论文（设计）撰写规范》", "", "## 论文结构", ""]
        for name, ok in self.parts.items():
            mark = "✅" if ok else ("➖ 未包含" if "可选" in name else "❌ 缺少")
            out.append(f"- {mark} {name}")
        out += ["", "## 已自动处理", ""]
        for what, n in self.changes.items():
            out.append(f"- {what}" + (f"（{n} 处）" if n > 1 else ""))
        if self.renumbered:
            out += ["", "## 标题编号调整", "", "| 原标题 | 调整后 |", "| --- | --- |"]
            out += [f"| {a} | {b} |" for a, b in self.renumbered]
        out += ["", "## 需要人工确认", ""]
        out += [f"- {w}" for w in self.warnings] or ["- 无"]
        return "\n".join(out) + "\n"


def _cite_numbers(s):
    """[2,3] [4-6] 里的各个序号，按写的先后（不含页码）。"""
    out = []
    for part in re.split(r"\s*[,，、]\s*", re.sub(_CITE_PAGE + r"(?=\s*\S$)", "", s.strip()).strip("[]［］【】〔〕 ")):
        rng = re.fullmatch(r"(\d+)\s*[-–~～]\s*(\d+)", part)
        if rng and int(rng.group(1)) <= int(rng.group(2)) <= int(rng.group(1)) + 100:
            out += range(int(rng.group(1)), int(rng.group(2)) + 1)
        else:
            out += [int(x) for x in re.findall(r"\d+", part)]
    return out


def reference_checks(blocks, rep):
    """参考文献条目本身：近 5 年文献的比例、联机文献的引用日期和网址、外文条目里的中文标点。只提示不改。"""
    items = [(k, para_text(b.el)) for k, b in enumerate((b for b in blocks if b.role == "ref_item"), 1)]
    this_year = datetime.date.today().year
    years = []
    for _, t in items:
        t = re.split(r"https?[:：]|www\.", t)[0]
        t = re.sub(r"[\[［]\s*\d{4}[-－/.年][^\]］]*[\]］]", "", t)      # 引用日期不算出版年
        t = re.sub(r"[:：]\s*[A-Za-z]?\d+\s*[-－—–+]\s*[A-Za-z]?\d+", "", t)   # 页码
        ys = [int(y) for y in re.findall(r"(?<!\d)(?:19|20)\d{2}(?!\d)", t) if int(y) <= this_year]
        if ys:
            years.append(max(ys))
    recent = sum(1 for y in years if y >= this_year - 5)
    if len(years) >= 5 and recent * 2 < len(years):
        rep.warn(f"参考文献里 {this_year - 5} 年以来的只有 {recent} 篇（共 {len(years)} 篇能认出年份），"
                 "规范要求以近 5 年的文献为主")

    def listed(ns):
        return "、".join(f"[{k}]" for k in ns[:10]) + ("…" if len(ns) > 10 else "")
    online = [(k, t) for k, t in items if URL_RE.search(t) or re.search(r"/\s*OL\s*[\]］]", t, re.I)]
    no_date = [k for k, t in online if not re.search(r"[\[［]\s*\d{4}\s*[-－/.年]\s*\d{1,2}[^\]］]*[\]］]", t)]
    no_url = [k for k, t in online if not URL_RE.search(t)]
    no_mark = [k for k, t in online if not re.search(r"[\[［]\s*[A-Z]{1,2}\s*/\s*(?:OL|CD|DK|MT)\s*[\]］]", t)]
    if no_date:
        rep.warn(f"参考文献 {listed(no_date)} 是联机文献，缺引用日期（规范：联机文献必须写 [引用日期]，如 [2026-04-15]）")
    if no_url:
        rep.warn(f"参考文献 {listed(no_url)} 标了 /OL，缺网址（规范：要写获取和访问路径）")
    if no_mark:
        rep.warn(f"参考文献 {listed(no_mark)} 有网址，类型标志没写载体（规范：电子文献写成 [EB/OL]、[J/OL] 等）")
    punct = [k for k, t in items if not re.search(r"[\u4e00-\u9fff]", t) and re.search(r"[，。；：（）［］]", t)]
    if punct:
        rep.warn(f"外文参考文献 {listed(punct)} 里有中文标点，规范要求英文文献用英文半角标点，标点后空一格")


def citation_checks(doc, blocks, rep):
    """规范：参考文献按正文中出现的先后顺序连续编号。看上角标引用里各序号第一次出现的先后，
    以及像引用、却超出参考文献条数的 [n]（没改成上角标，留在正文里）。只提示不改。"""
    if not rep.ref_count:
        return
    first, over, note_of = [], [], {}
    for p in _footnote_paras(doc)[2]:
        note_of.setdefault(p.getparent().get(W("id")), []).append(p)
    for p in [p for b in blocks if b.zone in ("body", "appendix") and b.kind in ("p", "tbl") and b.role != "code"
              for p in ([b.el] if b.kind == "p" else b.el.iter(W("p")))]:
        for q in [p] + [q for fr in p.iter(W("footnoteReference")) for q in note_of.get(fr.get(W("id")), [])]:
            for x in _sup_cites(q):
                first += [k for k in x[2] if k not in first]
        text = para_text(p)
        for m in CITE_RE.finditer(text):
            nums = _cite_numbers(m.group(0))
            if nums and min(nums) >= 1 and rep.ref_top < max(nums) <= rep.ref_top + 50 \
                    and not _INTERVAL_BEFORE.search(text[:m.start()]) and not _INTERVAL_AFTER.match(text[m.end():]):
                over.append(m.group(0))
    if over:
        rep.warn(f"正文里的 {'、'.join(dict.fromkeys(over))} 像文献引用，但参考文献只有 {rep.ref_count} 条，没有改成上角标："
                 "是引用就补上文献或改正序号")
    if rep.ref_top > rep.ref_count:          # 列表保留了原来的序号，已经提示过
        return
    seq = [k for k in first if k <= rep.ref_count]
    brk = next((j for j, k in enumerate(seq) if k != j + 1), None)
    if brk is not None:
        rep.warn(f"参考文献没按正文首次引用的先后编号：正文里第 {brk + 1} 个首次出现的是 [{seq[brk]}]，按先后应为 [{brk + 1}]"
                 f"（首次出现依次为 …{'、'.join(f'[{k}]' for k in seq[max(0, brk - 2):brk + 3])}…）。"
                 "规范要求按正文中出现的先后顺序连续编号，请调整参考文献的顺序并同步改正文里的序号")
    missing = [k for k in range(1, rep.ref_count + 1) if k not in first]
    if missing and first:
        rep.warn(f"参考文献 {'、'.join(f'[{k}]' for k in missing[:12])}{'…' if len(missing) > 12 else ''} 在正文中没有引用"
                 "（规范：参考文献采用实引方式）")


def content_checks(doc, blocks, rep):
    """规范里对内容本身的要求（字数、数量），只提示不修改。"""
    def chars(pred):
        return sum(len(norm(b.text)) for b in blocks if b.kind == "p" and pred(b))

    present = {b.role for b in blocks} | {"zone:" + b.zone for b in blocks}
    rep.parts = {
        "封面": any(b.zone == "cover" and b.role != "blank" for b in blocks),
        "独创性及知识产权声明": "decl_title" in present,
        "中文摘要及关键词": "zh_abs_heading" in present,
        "英文摘要及关键词": "en_abs_heading" in present,
        "目录（自动生成）": "toc_field" in present,
        "正文": "zone:body" in present,
        "参考文献": "ref_heading" in present,
        "附录（可选）": "appendix_heading" in present,
        "致谢": "ack_heading" in present,
    }
    if "zh_abs_heading" in present and "zh_keywords" not in present:
        rep.warn("没有识别到中文关键词行（应以“关键词：”开头，位于摘要内容下空一行）")
    if "en_abs_heading" in present and "en_keywords" not in present:
        rep.warn("没有识别到英文关键词行（应以“Key Words:”开头）")
    for b in blocks:
        size_t = len(re.sub(r"[A-Za-z0-9.+#-]+", "x", norm(b.text)))   # 英文词、数字（Spring Boot、5G）一个词算一个字，和 Word 的字数一样
        if b.role == "zh_title" and size_t > 24:
            rep.warn(f"论文题目 {size_t} 字，规范建议不超过 24 个汉字")
    strip = lambda s: re.sub(r"[“”\"'《》：:，,、\-—–()（）\u200d]", "", norm(s))
    if any(b.zone == "cover" and re.search(r"\d{4}年\d{1,2}月[\s　]+日", "".join(t.text or "" for t in b.el.iter(W("t")))) for b in blocks):
        rep.warn("封面的完成日期只写到了月，“日”前面按学校模板留了空，请补上是哪一天")
    on_cover = "".join(strip("".join(t.text or "" for t in b.el.iter(W("t")))) for b in blocks if b.zone == "cover")
    zh_title = "".join(strip(para_text(b.el)) for b in blocks if b.kind == "p" and b.role == "zh_title")
    if len(zh_title) >= 4 and re.search(r"论文题目(?!学生姓名)", on_cover) and zh_title not in on_cover:
        rep.warn(f"封面的论文题目“{on_cover.split('论文题目', 1)[1].split('学生姓名')[0][:24]}”和摘要页的题目“{zh_title[:24]}”不一样，请核对")
    bare = []
    for k, b in enumerate(blocks):
        if b.kind == "p" and b.role == "figure" and b.zone in ("body", "appendix") and not norm(b.text):
            nxt = next((x for x in blocks[k + 1:] if x.role not in ("blank", "figure", "tbl_note") and not _SUB_CAPTION.match(x.text.strip())), None)
            if nxt is None or nxt.role != "fig_caption":
                prev = next((norm(x.text) for x in reversed(blocks[:k]) if norm(x.text)), "")
                bare.append(f"“…{prev[-10:]}”之后")
    if bare:
        rep.warn(f"有 {len(bare)} 张图片下面没有图题（{'、'.join(bare[:4])}{'…' if len(bare) > 4 else ''}）：规范要求图应有图题，和图序一起放在图片下方，请补上")
    half = [m.group(0) for b in blocks if b.kind == "p" and b.zone in ("zh_abs", "body", "appendix", "ack") and b.role == "body"
            for m in re.finditer(r".{0,6}(?:[\u4e00-\u9fff”）][,;?!](?=[\u4e00-\u9fff“])|[\u4e00-\u9fff]\.(?=[\u4e00-\u9fff]|$)|(?:[\u4e00-\u9fff]{2}:(?=[\u4e00-\u9fff])|[\u4e00-\u9fff]:(?=[\u4e00-\u9fff]{2}))).{0,6}", norm(b.text))]
    if half:
        rep.warn(f"中文句子里有 {len(half)} 处半角标点（如“{half[0]}”）：规范要求正确使用标点符号，中文用全角的，。；：，没有自动改")
    en_title = " ".join(para_text(b.el) for b in blocks if b.role == "en_title")
    words = [w for w in re.findall(r"[A-Za-z][A-Za-z0-9'’/\-]*", en_title) if w.lower() not in _SMALL_WORDS]
    if len(words) > 12:
        rep.warn(f"英文题目有 {len(words)} 个实词，规范要求外文题目一般不超过 12 个实词")
    kw = rep.keywords
    if len(kw) == 2 and kw["zh"] != kw["en"]:
        rep.warn(f"中文关键词 {kw['zh']} 个、英文关键词 {kw['en']} 个，数量不一致：规范要求英文关键词与中文对应")
    n = chars(lambda b: b.zone == "zh_abs" and b.role == "body")
    if n and not 200 <= n <= 400:
        rep.warn(f"中文摘要约 {n} 字，规范要求 300 字左右")
    n = chars(lambda b: b.zone == "body" and b.role in ("body", "h1", "h2", "h3"))
    if n and n < 8000:
        rep.warn(f"正文约 {n} 字，规范要求一般不少于 8000 字")
    n = chars(lambda b: b.zone == "ack" and b.role == "body")
    if n > 500:
        rep.warn(f"致谢约 {n} 字，规范要求一般不超过 500 字")
    if "ref_heading" in present:
        if rep.ref_count < 10:
            rep.warn(f"参考文献 {rep.ref_count} 篇，规范要求一般不少于 10 篇")
        if rep.ref_foreign < 2:
            rep.warn(f"外文参考文献 {rep.ref_foreign} 篇，规范要求不少于 2 篇")
        reference_checks(blocks, rep)
    body_n, app_n = (chars(lambda b, z=z: b.zone == z) for z in ("body", "appendix"))
    if body_n and app_n > body_n:
        rep.warn(f"附录约 {app_n} 字，比正文（约 {body_n} 字）还长：规范要求附录篇幅一般不超过正文")
    if rep.chapter_style_captions:
        rep.warn(f"有 {rep.chapter_style_captions} 个图/表题用了分章编号（如 图2-1），规范要求全文顺序编号（图1、图2…）；"
                 "改编号需同步改正文里的引用，未自动处理")
    order = [b.zone for b in blocks if b.role in ("ref_heading", "appendix_heading", "ack_heading")]
    want = [z for z in ("refs", "appendix", "ack") if z in order]
    dedup = [z for i, z in enumerate(order) if z not in order[:i]]
    if dedup != want:
        rep.warn("后置部分顺序应为：参考文献 → 附录 → 致谢，当前顺序不符，未自动调整")
    for kind in ("图", "表"):   # 规范：图、表按出现先后全文顺序编号
        nums = []
        for b in blocks:
            if b.zone != "body":
                continue
            if b.role in ("fig_caption", "tbl_caption"):
                els = [b.el]
            elif b.kind == "tbl" and is_figure_block(b.el):
                els = figure_table_paras(b.el)[1]
            else:
                continue
            for el in els:
                for _, m in caption_marks(para_text(el)):
                    if m.group(2) == kind and not m.group(1) and m.group(3).isdigit():
                        nums.append(int(m.group(3)))
        if nums and nums != list(range(1, len(nums) + 1)):
            if not any(w.startswith(f"正文里{kind}的编号依次是") for w in rep.warnings):
                rep.warn(f"正文里{kind}的编号依次是 {'、'.join(map(str, nums[:12]))}{'…' if len(nums) > 12 else ''}，"
                         f"规范要求按出现先后连续编号（{kind}1、{kind}2…）。改编号要同步改正文里的引用，未自动处理")
    if any(b.role == "equation" and "\t" not in para_text(b.el) for b in blocks):
        rep.warn("有公式只做了居中（没认出行末编号）" + _unnumbered_where(blocks) + "：编号（1）（2）…应靠右，请人工核对")
    unnumbered = sum(1 for b in blocks if b.kind == "tbl" and is_equation_table(b.el)
                     and not norm("".join(t.text or "" for t in b.el.iter(W("t")))))
    if unnumbered:
        rep.warn(f"有 {unnumbered} 个公式没有编号。规范要求公式按全文顺序编号（1）（2）…，请补上")
    citation_checks(doc, blocks, rep)
    for i, b in enumerate(blocks):
        if b.role == "appendix_heading":
            nxt = next((x for x in blocks[i + 1:] if x.role != "blank"), None)
            if nxt is None or nxt.role != "appendix_title":
                rep.warn(f"{norm(b.text)} 下一行没有附录标题（规范：“附录”二字下一行为附录标题）")
    cjk_punct = sum(len(re.findall(r"[，。；：（）“”、！？]", b.text)) for b in blocks
                    if b.zone == "en_abs" and b.role in ("body", "en_title", "en_keywords"))
    if cjk_punct:
        rep.warn(f"英文摘要里有 {cjk_punct} 个中文标点，规范要求英文摘要的标点用英文形式")
    seq_like = [norm(b.text)[m.start():m.start() + 12] for b in blocks if b.zone == "body" and b.role == "body"
                for m in [re.match(r"(?:[①-⑳]|[\[［]\d+[\]］])", norm(b.text)) or re.search(r"(?<![注见])①(?=[^①②]{2,}②)", norm(b.text))] if m]
    if seq_like:
        rep.warn(f"有 {len(seq_like)} 个正文段落用 [1] 或 ① 当序号（如“{seq_like[0]}…”），规范要求避免，"
                 "以免与参考文献序号、注释号混淆，可改用 1）、（1）等")


# ───────────────────────── 结构性提醒 / 域 ─────────────────────────

def structure_warnings(doc, blocks, rep):
    body = doc.element.body
    for sp in body.iter(W("sectPr")):
        sz = sp.find(W("pgSz"))
        if sz is not None and (sz.get(W("orient")) == "landscape"
                               or int(sz.get(W("w"), 0) or 0) > int(sz.get(W("h"), 0) or 0)):
            rep.count("原文的横向页统一为纵向（规范：纵向打印），其上的宽表格、宽图按比例缩到版心宽度")
            break
    if any(True for _ in body.iter(W("ins"), W("del"), W("moveFrom"), W("moveTo"))):
        rep.warn("文档里有未处理的修订痕迹（用了 --keep-revisions），请先在 Word 中“审阅 → 接受/拒绝所有修订”再定稿")
    import prepare
    boxes = sum(len(prepare.standalone_textbox_runs(b.el)) for b in blocks
                if b.kind == "p" and b.zone not in ("cover", "decl") and b.role != "figure")
    if boxes:
        rep.warn(f"正文部分还有 {boxes} 个浮动文本框，格式未改动，请确认")
    for rel in doc.part.rels.values():
        if rel.reltype.endswith("/endnotes"):
            root = etree.fromstring(rel.target_part.blob)
            if any(int(e.get(W("id"), 0)) > 0 for e in root.findall(W("endnote"))) \
                    and any(True for _ in body.iter(W("endnoteReference"))):
                rep.warn("文档使用了尾注。规范要求注释采用脚注（页下注），请改为脚注")


# 依赖标题“自动编号”的域：标题编号改成普通文字后，这些域一更新就会出错
_UNLINK = re.compile(r"^\s*(STYLEREF\b|REF\b.*\\[rnw]\b)", re.I)


def unlink_fields(doc, rep):
    """把 STYLEREF（如“图2-1”里的章号）和引用段落编号的 REF \\r 转成当前显示的文字。SEQ 等其余域保留。"""
    n = sum(unlink_in(p, _UNLINK) for p in doc.element.body.iter(W("p")))
    if n:
        rep.count("题注、交叉引用里依赖标题自动编号的域（STYLEREF / REF \\r）转为固定文字，避免更新后出错", n)


def unlink_in(p, rx):
    """把段落里指令符合 rx 的域换成当前显示的文字，返回换了几个。"""
    n = 0
    for fs in list(p.iter(W("fldSimple"))):
        if rx.match(fs.get(W("instr"), "")):
            for child in list(fs):
                fs.addprevious(child)
            fs.getparent().remove(fs)
            n += 1
    stack = []   # 每个域：[begin 所在 run, 指令 run 列表, separate run, 指令文本, 是否已到结果部分]
    for r in list(iter_runs(p)):
        fc = r.find(W("fldChar"))
        if fc is not None:
            kind = fc.get(W("fldCharType"))
            if kind == "begin":
                stack.append({"runs": [r], "instr": "", "result": False})
            elif kind == "separate" and stack:
                stack[-1]["runs"].append(r)
                stack[-1]["result"] = True
            elif kind == "end" and stack:
                f = stack.pop()
                if rx.match(f["instr"]):
                    for x in f["runs"] + [r]:
                        if x.getparent() is not None:
                            x.getparent().remove(x)
                    n += 1
                elif re.match(r"^\s*(REF|PAGEREF|NOTEREF)\b", f["instr"], re.I) and "\\*" not in f["instr"]:
                    # 没有格式开关时，Word 更新域会把书签源的字体字号带过来（如代码表里的小字）
                    it = [x.find(W("instrText")) for x in f["runs"] if x.find(W("instrText")) is not None]
                    if it:
                        it[-1].text = (it[-1].text or "").rstrip() + " \\* MERGEFORMAT "
                if stack and not rx.match(f["instr"]):   # 嵌套在外层域的指令部分里
                    stack[-1]["runs"].extend(f["runs"] + [r]) if not stack[-1]["result"] else None
            continue
        if stack and not stack[-1]["result"]:
            it = r.find(W("instrText"))
            if it is not None:
                stack[-1]["instr"] += it.text or ""
                stack[-1]["runs"].append(r)
    return n


# ───────────────────────── 固化“保持原样”的内容 ─────────────────────────

_THEME_PAIRS = [("ascii", "asciiTheme"), ("hAnsi", "hAnsiTheme"), ("eastAsia", "eastAsiaTheme"), ("cs", "cstheme")]


def _merge_attrs(levels, tag):
    """levels: 从低优先级到高优先级的一组 pPr/rPr；合并其中 w:tag 的属性。没有任何一级定义则返回 None。"""
    out, found = {}, False
    for el in levels:
        c = el.find(W(tag)) if el is not None else None
        if c is None:
            continue
        found = True
        if tag == "rFonts":   # 高优先级的显式字体要压过低优先级的主题字体，反之亦然
            for a, b in _THEME_PAIRS:
                if c.get(W(a)) is not None:
                    out.pop(W(b), None)
                if c.get(W(b)) is not None:
                    out.pop(W(a), None)
        out.update(c.attrib)
    return out if found else None


def freeze_originals(doc, blocks):
    """封面等“保持原样”的段落，很多格式其实是从 Normal 样式继承来的。
    接下来 Normal 会被改成小四宋体、固定值 20 磅，所以先把它们当前的实际行距、缩进、对齐、
    字体字号写成直接格式，否则封面上的大字会被固定行距压扁、叠在一起。"""
    styles_el = doc.styles.element
    by_id = {st.get(W("styleId")): st for st in styles_el.findall(W("style"))}
    default = next((sid for sid, st in by_id.items()
                    if st.get(W("type")) == "paragraph" and st.get(W("default")) in ("1", "true")), None)
    dd = styles_el.find(W("docDefaults"))
    dd_p = dd.find(W("pPrDefault") + "/" + W("pPr")) if dd is not None else None
    dd_r = dd.find(W("rPrDefault") + "/" + W("rPr")) if dd is not None else None

    def chain(sid):
        out, seen = [], set()
        while sid in by_id and sid not in seen:
            seen.add(sid)
            out.append(by_id[sid])
            based = by_id[sid].find(W("basedOn"))
            sid = based.get(W("val")) if based is not None else None
        return out[::-1]

    def freeze_p(p):
        pPr = p.find(W("pPr"))
        ps = pPr.find(W("pStyle")) if pPr is not None else None
        sts = chain(ps.get(W("val")) if ps is not None else default)
        for tag in ("spacing", "ind", "jc"):
            attrs = _merge_attrs([dd_p] + [s.find(W("pPr")) for s in sts] + [pPr], tag)
            if attrs:
                el = set_ppr(p, tag)
                for k, v in attrs.items():
                    el.set(k, v)
        base = [dd_r] + [s.find(W("rPr")) for s in sts]
        for r in iter_runs(p):
            rPr = r.find(W("rPr"))
            for tag in ("rFonts", "b", "bCs", "i", "color", "sz", "szCs"):
                attrs = _merge_attrs(base + [rPr], tag)
                if attrs is None:
                    continue
                if rPr is None:
                    rPr = OxmlElement("w:rPr")
                    r.insert(0, rPr)
                el = _set_child(rPr, tag, RPR_ORDER)
                for k, v in attrs.items():
                    el.set(k, v)

    for b in blocks:
        if b.kind == "p" and b.role in ("cover", "cover_title", "cover_info", "other", "decl_sign"):
            freeze_p(b.el)
        elif b.kind == "other" or (b.kind == "tbl" and b.zone in ("cover", "decl")):
            for p in b.el.iter(W("p")):
                freeze_p(p)


def _note_refs(blocks):
    """正文里引用脚注序号的域（NOTEREF）：序号 ① 按中文用宋体。返回个数。"""
    n = 0
    for b in blocks:
        depth, inside = 0, False
        for r in b.el.iter(W("r")):
            fc, it = r.find(W("fldChar")), r.find(W("instrText"))
            if fc is not None:
                depth += {"begin": 1, "end": -1}.get(fc.get(W("fldCharType")), 0)
                inside = inside and depth > 0
            elif it is not None and re.match(r"\s*NOTEREF\b", it.text or ""):
                inside = True
                n += 1
            elif inside and r.find(W("t")) is not None:
                if r.find(W("rPr")) is None:
                    r.insert(0, OxmlElement("w:rPr"))
                _set_child(r.find(W("rPr")), "rFonts", RPR_ORDER, ascii="宋体", hAnsi="宋体", eastAsia="宋体", hint="eastAsia")
    return n


def _lost_marks(blocks, rep):
    """字色、突出显示会统一去掉（规范的正文是黑字）：在报告里说一声。"""
    n = 0
    for b in blocks:
        for rPr in b.el.iter(W("rPr")) if b.zone in ("zh_abs", "en_abs", "body", "appendix", "ack") and b.role != "other" else ():
            c, h = rPr.find(W("color")), rPr.find(W("highlight"))
            if rPr.getparent().tag == W("r") and (h is not None and h.get(W("val")) != "none" or c is not None and c.get(
                    W("val"), "auto").lower() not in ("auto", "000000", "0d0d0d", "1a1a1a", "262626", "333333")):
                n += 1
    if n:
        rep.count("彩色字、突出显示的底色去掉，统一成黑字（加粗、下划线、着重号保留）", n)


def _drop_outline(doc, p):
    """原样保留的段落不进目录：它若用着标题样式（或带大纲级别），换成默认段落样式。
    外观已由 freeze_originals 写成直接格式，换样式不影响显示。"""
    by_id = {st.get(W("styleId")): st for st in doc.styles.element.findall(W("style"))}
    ps = p.find(W("pPr") + "/" + W("pStyle"))
    sid, seen, lvl = (ps.get(W("val")) if ps is not None else None), set(), None
    while sid in by_id and sid not in seen and lvl is None:
        seen.add(sid)
        ol = by_id[sid].find(W("pPr") + "/" + W("outlineLvl"))
        lvl = int(ol.get(W("val"))) if ol is not None else None
        nm = by_id[sid].find(W("name"))
        if lvl is None and nm is not None and re.match(r"heading \d", nm.get(W("val"), ""), re.I):
            lvl = 0
        based = by_id[sid].find(W("basedOn"))
        sid = based.get(W("val")) if based is not None else None
    if lvl is not None and lvl < 9 and ps is not None:
        ps.getparent().remove(ps)
    direct = p.find(W("pPr") + "/" + W("outlineLvl"))
    if lvl is not None and lvl < 9 or direct is not None and direct.get(W("val")) != "9":
        set_ppr(p, "outlineLvl", val=9)


# ───────────────────────── 自动编号 ─────────────────────────

def _num_text(fmt, n):
    """自动编号的一个数字显示成什么；项目符号返回 None。"""
    if fmt == "bullet":
        return None
    if fmt in ("chineseCounting", "chineseCountingThousand", "taiwaneseCounting", "taiwaneseCountingThousand", "japaneseCounting"):
        return int_cn(n) if n < 100 else str(n)
    if fmt in ("upperLetter", "lowerLetter"):
        s = chr(65 + (n - 1) % 26) * ((n - 1) // 26 + 1)
        return s if fmt == "upperLetter" else s.lower()
    if fmt in ("upperRoman", "lowerRoman"):
        s = ""
        for v, r in ((100, "C"), (90, "XC"), (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")):
            s, n = s + r * (n // v), n % v
        return s if fmt == "upperRoman" else s.lower()
    if fmt.startswith("decimalEnclosedCircle") and 1 <= n <= 20:
        return chr(0x245F + n)
    return "%02d" % n if fmt == "decimalZero" else "" if fmt == "none" else str(n)


def auto_numbers(doc):
    """Word 自动编号显示出来的文字：{段落: (编号文字，项目符号为 None, 所属的多级列表)}。编号写在样式里的也算。"""
    try:
        root = doc.part.numbering_part.element
    except (KeyError, NotImplementedError, AttributeError):
        return {}
    val = lambda el, tag, d=None: el.find(W(tag)).get(W("val")) if el is not None and el.find(W(tag)) is not None else d
    levels, nums = {}, {}
    for a in root.findall(W("abstractNum")):
        levels[a.get(W("abstractNumId"))] = {int(x.get(W("ilvl"))): x for x in a.findall(W("lvl"))}
    for x in root.findall(W("num")):
        over = {int(o.get(W("ilvl"))): o for o in x.findall(W("lvlOverride"))}
        nums[x.get(W("numId"))] = (val(x, "abstractNumId"), over)
    styles = {st.get(W("styleId")): st for st in doc.styles.element.findall(W("style"))}
    by_style = {val(lv, "pStyle"): (a, k) for a, lvs in levels.items() for k, lv in lvs.items() if val(lv, "pStyle")}
    out, count, started = {}, {}, set()
    for p in doc.element.body.iter(W("p")):
        pPr = p.find(W("pPr"))
        sid, seen, num, lvl = val(pPr, "pStyle"), set(), None, None
        for src in [pPr]:
            np = src.find(W("numPr")) if src is not None else None
            if np is not None:
                num, lvl = val(np, "numId"), val(np, "ilvl")
        while num is None and sid in styles and sid not in seen:
            seen.add(sid)
            np = styles[sid].find(W("pPr") + "/" + W("numPr"))
            if np is not None and val(np, "numId") is not None:
                num, lvl = val(np, "numId"), val(np, "ilvl")
                if lvl is None and sid in by_style and nums.get(num, (None,))[0] == by_style[sid][0]:
                    lvl = by_style[sid][1]
            sid = val(styles[sid], "basedOn")
        if num not in nums or num == "0":
            continue
        a, over = nums[num]
        k, lvs = int(lvl or 0), levels.get(a, {})
        if k not in lvs:
            continue
        cur = count.setdefault(a, {})

        def first(j):
            o = over.get(j)
            return int(val(o, "startOverride") or val(lvs.get(j), "start", "1")) if o is not None else int(val(lvs.get(j), "start", "1"))
        if over and (num, k) not in started and k in over and over[k].find(W("startOverride")) is not None:
            cur.pop(k, None)                      # “重新开始编号”
        started.add((num, k))
        cur[k] = cur[k] + 1 if k in cur else first(k)
        for j in [j for j in cur if j > k]:
            del cur[j]
        legal = lvs[k].find(W("isLgl")) is not None

        def shown(m):
            j = int(m.group(1)) - 1
            fmt = val(lvs.get(j), "numFmt", "decimal")
            return _num_text("decimal" if legal and fmt != "none" else fmt, cur.get(j, first(j))) or ""
        if val(lvs[k], "numFmt", "decimal") == "bullet":
            out[p] = (None, a)
        else:
            out[p] = (re.sub(r"%([1-9])", shown, val(lvs[k], "lvlText", "") or ""), a)
    return out


def _write_number(p, text):
    """把自动编号写成文字，去掉自动编号。"""
    if para_text(p) or has_math(p):
        prepend_text(p, text)
    else:
        p.append(make_run(text.strip()))
    if p.find(W("pPr")) is not None:
        _drop(p.find(W("pPr")), "numPr")


def write_label_numbers(doc, rep):
    """有的模板把“图1”“表1”“附录1”也做成自动编号（段落文字里没有）：写成文字，后面才认得出是图表题、附录标题。"""
    n = 0
    for p, (text, _) in auto_numbers(doc).items():
        if text and re.match(r"^\s*(?:附录|图|表)\s*[\dA-Z一二三四五六七八九十]", text):
            _write_number(p, text.rstrip() + " ")
            if p.find(W("pPr")) is not None:
                set_ppr(p, "numPr").append(OxmlElement("w:numId"))
                p.find(W("pPr") + "/" + W("numPr") + "/" + W("numId")).set(W("val"), "0")
            n += 1
    if n:
        rep.count("自动编号生成的“图1”“表1”“附录1”写成文字", n)


def keep_auto_numbers(doc, blocks, rep):
    """标题以外的自动编号：四级以后标题的（1）①写成文字；表格里的序号写成文字；列表的编号写在样式里的，换样式前抄到段落上。
    必须在改样式之前。"""
    nums = auto_numbers(doc)
    main = {nums[b.el][1] for b in blocks if b.role in ("h1", "h2", "h3") and b.el in nums}
    texts = cells = 0
    lists = set()
    for b in blocks:
        if b.zone not in ("body", "appendix", "ack", "zh_abs", "en_abs"):
            continue
        if b.kind == "tbl" and b.role == "tbl":
            for p in b.el.iter(W("p")):
                if p in nums:
                    _write_number(p, (nums[p][0] if nums[p][0] is not None else "•") + (" " if para_text(p).strip() else ""))
                    cells += 1
        elif b.kind == "p" and b.role in ("body", "app_sub") and b.el in nums:
            text, a = nums[b.el]
            if b.role == "app_sub" or a in main and text:
                if text and not (b.role == "app_sub" and a in main):
                    if re.fullmatch(r"[①-⑳]", text):       # 规范：不宜用 ①② 作正文内容的序号
                        text = f"{ord(text) - 0x245F}）"
                    _write_number(b.el, text if text[-1:] in ")）、．①②③④⑤⑥⑦⑧⑨⑩" else text + " ")
                    texts += 1
            elif b.el.find(W("pPr") + "/" + W("numPr")) is None:
                sid, st = b.el.find(W("pPr") + "/" + W("pStyle")).get(W("val")), None
                by_id = {s.get(W("styleId")): s for s in doc.styles.element.findall(W("style"))}
                while sid in by_id and st is None:
                    st = by_id[sid].find(W("pPr") + "/" + W("numPr"))
                    base = by_id[sid].find(W("basedOn"))
                    sid = base.get(W("val")) if base is not None else None
                _insert_ordered(b.el.find(W("pPr")), copy.deepcopy(st), PPR_ORDER)
            if b.role == "body" and a not in main:
                lists.add(a)
    for a in doc.part.numbering_part.element.findall(W("abstractNum")) if lists else ():
        for lvl in a.findall(W("lvl")) if a.get(W("abstractNumId")) in lists else ():        # 编号后面空一格，不跳到很远的制表位
            old = lvl.find(W("suff"))
            if old is not None:
                lvl.remove(old)
            suff = OxmlElement("w:suff")
            suff.set(W("val"), "space")
            at = next((x for x in lvl if x.tag in (W("lvlText"), W("lvlPicBulletId"), W("lvlJc"), W("pPr"), W("rPr"))), None)
            if at is not None:
                at.addprevious(suff)
    if texts:
        rep.count("四级以后标题、附录小标题的自动编号写成文字（规范：四级以后的标题用常规小四号宋体）", texts)
    if cells:
        rep.count("表格里的自动编号写成文字", cells)


# ───────────────────────── 主流程 ─────────────────────────

def format_document(doc, blocks, rep, renumber=True, reorder_refs=True):
    """对已标好 role 的 blocks 套用全部格式。返回处理后的 blocks。"""
    compute_zones(blocks)
    structure_warnings(doc, blocks, rep)   # 必须在去掉分节符之前（要看原来的横向页）
    freeze_originals(doc, blocks)      # 必须在改样式之前
    keep_auto_numbers(doc, blocks, rep)
    _lost_marks(blocks, rep)
    S = ensure_styles(doc)
    keep_rs = _keep_rstyles(doc)
    pin_hidden(doc)
    strip_sections_and_breaks(doc, blocks)
    unlink_fields(doc, rep)

    # 旧目录删掉，稍后在正文前重新生成
    kept, boxes, toc_at = [], 0, None
    for b in blocks:
        if b.role in ("toc", "toc_heading", "toc_field"):
            if toc_at is None:
                toc_at = len(kept)
            boxes += len([x for x in b.el.iter(W("txbxContent"))
                          if not any(a.tag == W("txbxContent") or etree.QName(a).localname == "Fallback"
                                     for a in x.iterancestors())])
            b.el.getparent().remove(b.el)
        else:
            kept.append(b)
    blocks = kept
    if boxes:
        rep.warn(f"旧目录里锚定着 {boxes} 个文本框（多为模板上的批注说明），随旧目录一起删除了；如需保留请从原稿复制")
    first_body = next((i for i, b in enumerate(blocks) if b.zone == "body" and b.role != "blank"), None)
    if first_body is not None and toc_at is not None and toc_at < first_body:
        first_body = toc_at   # 放回旧目录的位置（目录区里留下的批注框等跟着目录走）
    if first_body is not None:
        head, field = make_toc_blocks(S)
        blocks[first_body].el.addprevious(head.el)
        blocks[first_body].el.addprevious(field.el)
        blocks[first_body:first_body] = [head, field]
        rep.count("目录改为 Word 自动目录（含一至三级标题、参考文献、附录、致谢）")
    else:
        rep.warn("没有识别到正文一级标题，未生成目录")
    compute_zones(blocks)

    if renumber:
        renumber_headings(doc, blocks, rep)
    blocks = split_soft_returns(blocks, rep)
    blocks = hash_labels(blocks, rep)
    renumber_references(blocks, rep, keep=not follow_ref_labels(doc, blocks, rep))
    blocks = convert_equation_tables(blocks, S["equation"], rep)
    blocks = subfigure_rows(blocks, rep)
    blocks = unit_rows(blocks, rep)
    chart_fonts(doc, rep)
    appendix_numbers(doc, blocks, rep)
    sequential_numbers(doc, blocks, rep)
    blocks = normalize_blanks(blocks, rep)

    # 规范：“摘要”“致谢”字间空一格（一个汉字宽，即一个全角空格）
    fixed_text = {"zh_abs_heading": "摘　要", "en_abs_heading": "Abstract", "ref_heading": "参考文献",
                  "ack_heading": "致　谢"}
    style_of = {"h1": "h1", "h2": "h2", "h3": "h3", "zh_title": "title", "en_title": "title_en", "app_sub": "app_sub",
                "zh_subtitle": "subtitle", "zh_abs_heading": "front", "en_abs_heading": "front_en",
                "zh_keywords": "kw", "en_keywords": "plain", "fig_caption": "caption",
                "tbl_caption": "caption", "tbl_note": "tbl_note", "tbl_unit": "tbl_note", "ref_heading": "back",
                "ack_heading": "back", "appendix_heading": "appendix", "appendix_title": "app_title",
                "ref_item": "ref", "decl_title": "decl", "decl_body": "decl_body", "body": "body",
                "figure": "figure", "equation": "equation", "blank": "normal"}
    label = {"body": "正文段落统一为小四宋体（西文 Times New Roman）、固定值 20 磅、首行缩进 2 字符、两端对齐",
             "h1": "一级标题：小三黑体、左顶格、2.5 倍行距", "h2": "二级标题：四号黑体、左顶格、2 倍行距",
             "h3": "三级标题：小四宋体加粗、左顶格、1.5 倍行距",
             "fig_caption": "图题：五号黑体居中，位于图下方", "tbl_caption": "表题：五号黑体居中，位于表上方",
             "ref_item": "参考文献条目：五号宋体（西文 Times New Roman）",
             "figure": "图片段落居中、单倍行距（避免固定行距把图片裁掉）"}

    minus_signs(blocks, rep)          # 在估表格列宽之前：减号比连字符宽

    def after_table(k):
        """blocks[k] 前面（跳过空行和其他表注）是不是一个普通表格。"""
        j = k - 1
        while j >= 0 and blocks[j].kind == "p" and (blocks[j].role in ("blank", "tbl_note")
                                                    or not para_text(blocks[j].el).strip()):
            j -= 1
        return j >= 0 and blocks[j].kind == "tbl" and not is_equation_table(blocks[j].el)

    for bi, b in enumerate(blocks):
        role = b.role
        if b.kind == "tbl":
            if is_equation_table(b.el):
                for tcb in list(b.el.iter(W("tcBorders"))):      # 公式和编号之间不加线
                    tcb.getparent().remove(tcb)
                for tb in b.el.iter(W("tblBorders")):
                    for e in tb:
                        e.set(W("val"), "none")
                for tr in b.el.findall(W("tr")):
                    tcs = tr.findall(W("tc"))
                    for k, tc in enumerate(tcs):
                        for cp in tc.findall(W("p")):
                            reset_ppr(cp, S["equation"])
                            set_ppr(cp, "jc", val="right" if k == len(tcs) - 1 else "left" if k == 0 and len(tcs) > 2 else "center")
                rep.count("公式为 Word 公式（显示模式居中），编号（n）靠右")
            elif is_figure_block(b.el):
                format_figure_table(b.el, S, keep_rs, rep)
                nxt = next((x for x in blocks[bi + 1:] if x.role != "blank"), None)
                if nxt is not None and nxt.role == "fig_caption":          # 下面还有总图题：不分页
                    for fp in figure_table_paras(b.el)[1]:
                        set_ppr(fp, "keepNext")
            elif b.zone not in ("cover", "decl"):
                nxt = next((x for x in blocks[bi + 1:] if not (x.kind == "p" and (x.role == "blank" or not
                                                                                   para_text(x.el).strip()))), None)
                format_table(b.el, S, keep_rs, rep, note_follows=nxt is not None and nxt.role == "tbl_note")
            continue
        if b.kind == "p" and role == "tbl_unit" and strip_unit_word(b.el):
            rep.count("表格单位标在表的右上方，去掉“单位”二字（规范：不用“单位”二字）")
        if b.kind == "p" and role == "tbl_note" and after_table(bi):
            m = NOTE_WORD.match(para_text(b.el))
            if m:
                strip_leading(b.el, m.end())
                prepend_text(b.el, "说明：")
                rep.count("表注去掉“注”“附注”字样，改以“说明：”开头（规范：表注不出现“附注”或“注”字样）")
            m = re.search(r"(?<=[。；;])\s*(?:附注|注)\s*[:：]\s*", para_text(b.el))
            if m:                                    # “资料来源：……。注：……”
                replace_span(b.el, m.start(), m.end(), "说明：")
                rep.count("表注去掉“注”“附注”字样，改以“说明：”开头（规范：表注不出现“附注”或“注”字样）")
            if b.why == "表格下方的小号字" and not NOTE_WORD.match(para_text(b.el)) and not re.match(r"^\s*(说明|资料来源|数据来源|来源|Notes?\b|Sources?\b|[*＊†‡])", para_text(b.el), re.I):
                prepend_text(b.el, "说明：")
                rep.count("表注前补“说明：”（规范：对整个表的说明，文字前用“说明”字样）")
        if b.kind == "p" and role == "other" and b.zone not in ("cover", "decl") and para_text(b.el).strip():
            _drop_outline(doc, b.el)
        if b.kind == "p" and role == "cover" and SUBTITLE.match(para_text(b.el)):
            strip_leading(b.el, SUBTITLE.match(para_text(b.el)).end())
            prepend_text(b.el, "——")
            force_font(b.el, HEI, HEI, 14, bold=False)
            set_ppr(b.el, "jc", val="center")
            rep.count("封面副标题：四号黑体，前加破折号，居中")
            continue
        if b.kind != "p" or role in ("cover", "other", "code", "toc_heading", "toc_field"):
            continue
        p = b.el
        if role == "blank":
            if b.zone != "cover":
                reset_ppr(p, S["normal"])
                for child in list(p):
                    if child.tag == W("r"):
                        p.remove(child)
            continue
        if role == "cover_title":
            force_font(p, HEI, HEI, 16, bold=True)
            rep.count("封面论文题目：三号黑体加粗")
            continue
        if role == "cover_info":
            force_font(p, SONG, SONG, 16, bold=False)
            rep.count("封面姓名、学号、专业、班级、指导教师：三号宋体")
            continue
        if role == "decl_sign":
            force_font(p, SONG, TNR, 12)
            continue
        if role == "other" and b.why == "⚠REFNOTE" and para_text(p).strip():     # 文献列表里的说明文字：字体字号、行距也和条目一样
            reset_ppr(p, S["ref"])
            set_ppr(p, "ind", left=0, leftChars=0, firstLine=0, firstLineChars=0)
            clean_runs(p, keep_rs)
            continue
        if role not in style_of:
            continue
        if role not in ("equation", "figure", "blank") and strip_indent_spaces(p) and role in (
                "body", "decl_body", "zh_title", "en_title", "tbl_note", "ref_item"):
            rep.count("去掉段首当缩进用的空格（首行缩进由样式设置，两样叠加会多缩）")
        if role in fixed_text and not has_field(p):
            if para_text(p) != fixed_text[role]:
                set_para_text(p, fixed_text[role])
        if role == "appendix_heading" and not has_field(p):
            t = para_text(p)
            if re.search(r"[\s　:：、.．]+$", t):   # “附录1：”→“附录1”
                set_para_text(p, re.sub(r"[\s　:：、.．]+$", "", t).strip())
                rep.count("附录标题去掉末尾的冒号等标点（规范写法：附录1、附录2）")
        if role in ("fig_caption", "tbl_caption"):
            normalize_caption(b, rep)
        if role == "zh_subtitle":
            t = para_text(p).lstrip()
            if not t.startswith("—"):
                prepend_text(p, "——")
        if role in ("zh_keywords", "en_keywords"):
            rebuild_keywords(b, role == "en_keywords", rep)
        if role == "h1" and b.zone == "body" and not has_field(p):
            m = re.fullmatch(r"(\d{1,2}[ 　]*[一-鿿])[ 　]+([一-鿿])", para_text(p).strip())
            if m and p.find(".//" + W("footnoteReference")) is None:
                set_para_text(p, m.group(1) + m.group(2))    # “1绪　论”→“1绪论”
                rep.count("两个字的一级标题去掉字间的空格（规范只要求“摘要”“目录”“致谢”字间空格）")

        if role == "figure":
            inline_pictures(p, rep)
        if role == "figure" or (b.zone not in ("cover", "decl") and has_image(p)):
            fit_images(p, rep)
        if role == "equation":
            for convert, done in (
                    (math_equation_to_table, "公式和行末的编号（n）分开排：公式居中（显示模式），编号靠右"),
                    (text_equation_to_table, "文字公式改为 Word 公式（可在 Word 里直接编辑），居中、编号（n）靠右")):
                tbl = convert(p, S["equation"])
                if tbl is not None:
                    p.addprevious(tbl)
                    p.getparent().remove(p)
                    b.el, b.kind, b.role = tbl, "tbl", "eq_tbl"
                    rep.count(done)
                    break
            if b.role == "eq_tbl":
                continue

        keep, centered = (), False
        if role == "body":
            keep = ("numPr",)
            if b.zone == "appendix":                # 问卷的标题、结束语：作者居中的短行照样居中（规范没有规定附录内部的版式）
                jc = p.find(W("pPr") + "/" + W("jc"))
                centered = jc is not None and jc.get(W("val")) == "center" and len(norm(para_text(p))) <= 40
            elif b.zone == "body" and _is_quote(p):
                rep.count("独立成段的引文（楷体、左右缩进）统一成正文格式：规范没有给引文另定格式，正文一律小四号宋体、首行缩进 2 字符")
        elif role == "equation" and "\t" in para_text(p):
            keep = ("tabs", "jc")
        elif role == "equation" and tab_equation(p):
            rep.count("文字公式：居中、编号（n）靠右")
        key = {"zh_abs": "abs", "en_abs": "abs_en"}.get(b.zone, "body") if role == "body" else style_of[role]
        reset_ppr(p, S[key], keep=keep)
        if keep == ("numPr",) and p.find(W("pPr") + "/" + W("numPr")) is not None:      # 列表项：和正文一样首行缩进两字、回行顶格
            set_ppr(p, "ind", left=0, leftChars=0, firstLine=480, firstLineChars=200)
        if centered:
            set_ppr(p, "jc", val="center")
            set_ppr(p, "ind", firstLine=0, firstLineChars=0)
        if role in ("tbl_caption", "tbl_unit") or role == "fig_caption" and _SUB_CAPTION.match(para_text(p).strip()) and any(
                x.role == "fig_caption" for x in blocks[bi + 1:bi + 3]):
            set_ppr(p, "keepNext")   # 表题、单位和表不分页；(a)(b) 子图题和总图题不分页
        if role in ("zh_keywords", "en_keywords") and not has_field(p):
            keyword_layout(p, role == "en_keywords")
        if role == "equation" and "\t" not in para_text(p):
            set_ppr(p, "jc", val="center")
        if role == "tbl_unit":
            set_ppr(p, "jc", val="right")
        if role == "ref_item" and URL_RE.search(para_text(p)):
            set_ppr(p, "jc", val="left")   # 网址不能断行，两端对齐会把它上一行的字距拉得很开
        if role == "body" and b.zone in ("body", "appendix") and _LEVEL4.match(para_text(p)) \
                and len(norm(para_text(p))) <= 40 and not re.search(r"[。；;，：:！？!?]$", norm(para_text(p))) \
                and all(_is_on(r.find(W("rPr")), "b") for r in iter_runs(p) if norm("".join(
                    t.text or "" for t in r.findall(W("t"))))) and not has_math(p):
            for r in iter_runs(p):
                if r.find(W("rPr")) is not None:
                    _drop(r.find(W("rPr")), "b", "bCs")
            rep.count("四级及以下标题去掉加粗（规范：四级以后的标题用常规小四号宋体）")
        clean_runs(p, keep_rs, bold="keep" if role in ("body", "ref_item", "equation", "figure", "zh_keywords",
                                                       "en_keywords", "tbl_note", "tbl_unit") else "drop")
        if b.zone in ("body", "appendix") and role in (          # 表注里的“资料来源：……[3]”、图表题里的也是引用
                "body", "tbl_note", "fig_caption", "tbl_caption", "h1", "h2", "h3", "app_sub"):
            superscript_citations(p, rep)
        if role == "body" and has_tall_math(p):
            # 固定值 20 磅会把分式、求和号等高公式裁掉，改成“最小值 20 磅”：普通行仍是 20 磅
            set_ppr(p, "spacing", before=0, after=0, line=400, lineRule="atLeast")
            rep.count("含分式等高公式的段落行距改为“最小值 20 磅”，避免公式被裁切")
        if role in label:
            rep.count(label[role])

    superscript_elsewhere(doc, blocks, rep)
    if reorder_refs:
        reorder_references(doc, blocks, rep)
    stop = doc.settings.element.find(W("defaultTabStop"))
    stop = stop.get(W("val"), "") if stop is not None else ""
    format_code_blocks(blocks, S, rep, int(stop) if stop.isdigit() and int(stop) >= 120 else 720)
    conform_formulas(doc, blocks, rep)
    for b in blocks:              # 中文摘要的西文是宋体，宋体没有斜体字形：斜体的变量用 Times New Roman，和正文里的一样
        for r in iter_runs(b.el) if b.kind == "p" and b.zone == "zh_abs" and b.role in ("body", "zh_keywords") else ():
            if _is_on(r.find(W("rPr")), "i"):
                _set_child(r.find(W("rPr")), "rFonts", RPR_ORDER, ascii=TNR, hAnsi=TNR)
    song_symbols(blocks, rep)
    place_units(blocks)
    heads = {"h1", "h2", "h3", "app_sub", "appendix_heading", "appendix_title"}
    for prev, b in zip(blocks, blocks[1:]):          # 标题后面直接是图表时，中间的空行也要“与下段同页”，标题才不会孤零零留在页底
        if b.role == "blank" and b.kind == "p" and (prev.role in heads or prev.role == "blank" and prev.el.find(
                W("pPr") + "/" + W("keepNext")) is not None):
            set_ppr(b.el, "keepNext")
    # 两个表格紧挨着时 Word 会把它们并成一个表，中间垫一个空段（连续的公式表格并在一起无妨，不垫）
    sep = []
    for b in blocks:
        prev = sep[-1] if sep else None
        if prev is not None and prev.kind == "tbl" and b.kind == "tbl" and prev.el.getnext() is b.el \
                and not (is_equation_table(prev.el) and is_equation_table(b.el)):
            p = OxmlElement("w:p")
            reset_ppr(p, S["normal"])
            b.el.addprevious(p)
            nb = Block(p, "p", "blank")
            nb.zone = b.zone
            sep.append(nb)
        sep.append(b)
    blocks = sep

    notes = format_footnotes(doc, S, keep_rs, rep)
    layout_sections(doc, blocks, S, rep)
    if notes > 10:                 # 分节重建之后再设，先设会被覆盖
        for nr in doc.element.body.iter(W("numRestart")):
            nr.set(W("val"), "eachPage")
    refs = _note_refs(blocks)
    typed = [m.group(0) for p in [b.el for b in blocks if b.kind == "p" and b.zone in ("body", "appendix")] + list(_footnote_paras(doc)[2])
             for m in re.finditer(r"(?:同?前注|前引|[见参]注|脚注)\s*(?:[①-⑳]|[\[［【〔（(]?\s*\d{1,3}(?!\d|年)\s*[\]］】〕)）]?)", para_text(p))]
    if typed and notes > 10:
        rep.warn(f"有 {len(typed)} 处“{typed[0]}”这样按序号指脚注的写法：脚注多于 10 条，已改成每页重新编号（Word 的带圈数字只到⑩），"
                 "这些序号对不上了，请改成“见第×页脚注①”，或直接把注的内容写在这里")
    if refs and notes > 10:
        rep.warn(f"正文里有 {refs} 处“见脚注①”这样的交叉引用：脚注改成每页重新编号后，光看序号分不清是哪一页的，"
                 "请改成“见第×页脚注①”，或直接把注的内容写在这里")
    clean_settings(doc)
    content_checks(doc, blocks, rep)
    return blocks
