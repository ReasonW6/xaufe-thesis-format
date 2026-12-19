# -*- coding: utf-8 -*-
"""封面：按学校 2027 届《论文封皮模板》的版式生成；修正已有论文时，能把旧封面换成这个版式。

位置是把模板在 Word 里导出 PDF 后量出来的（A4，上边距 2.54cm、左边距 3cm）：
  校徽图片 291×72 磅，左缩进 21 磅，紧贴上边距；
  “本科毕业论文(设计)”小初黑体居中（模板里是半角括号、右缩进 -31.6 磅，照搬）；
  “论文题目：”首行缩进 31.5 磅，题目下划线 288 磅宽；
  学生姓名、学号、专业、班级、指导教师左起 112 磅，下划线 128 磅宽（内容长时加宽）；
  从“论文题目”起每行固定 36 磅：题目 3 行 → 空 1 行 → 五项信息 → 空 1 行 → 完成日期（小二）。
字体字号以规范为准：题目三号黑体加粗，副标题四号黑体，其余项目三号宋体（模板里题目没加粗，规范要求加粗）。
"""
import os
import re

from docx.oxml import OxmlElement
from docx.shared import Pt
from docx.text.paragraph import Paragraph

import xufe_format as xf
from xufe_format import HEI, SONG, W, norm

LOGO = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "assets", "xufe-logo.png")

HEADING = "本科毕业论文(设计)"     # 模板原样（半角括号）
BLANK_DATE = "　　年　　月　　日"
ROW = 720                          # 从“论文题目”起每行 36 磅
TITLE_ROWS = 3                     # 题目区固定 3 行（两行题目 + 副标题也放得下）
TITLE_IND, TITLE_LABEL_W, TITLE_W = 630, 1660, 5700   # 标签格略宽于 5 个字，加粗后不折行
INFO_IND, INFO_LABEL_W, INFO_W = 2240, 1760, 2560
LOGO_IND = 420
# 纵向位置（在 Word 里量过：与模板的偏差在 1 磅以内）
HEADING_BEFORE = 1420              # 校徽下到“本科毕业论文(设计)”
TITLE_GAP = 1250                   # “本科毕业论文(设计)”下到题目区
DATE_BEFORE = 60                   # 完成日期比 36 磅的行格再往下 3 磅

COVER_LINE = 17                    # 题目下划线一行能放下的三号字数（288 磅，留一个字的余量）
# 题目里常见的“收尾词”，可以在它们前面断行
_BREAK_BEFORE = ("研究", "设计", "分析", "探讨", "探析", "路径", "方法", "系统", "策略", "对策", "影响", "机制",
                 "模型", "平台", "实现", "应用", "评价", "预测", "优化", "现状", "问题")
_BREAK_AFTER = ("背景下", "视角下", "视域下", "环境下", "条件下", "框架下", "时代", "为例")

INFO_FIELDS = (("author", "学生姓名："), ("student_id", "学　　号："), ("major", "专　　业："),
               ("class", "班　　级："), ("advisor", "指导教师："))


INLINE_SUB = re.compile(r"^(.{4,}?)\s*((?:——|—|－－|--)\s*(?:以|基于|来自).{3,})$")      # “××研究——以××为例”写在一行


def split_title(title, width=COVER_LINE):
    """封面题目太长时分成两行：优先在“的、与、和、及、——、标点”之后断开，不拆开词语和英文单词。"""
    if len(title) <= width:
        return [title]
    best = None
    for k in range(1, len(title)):
        a, b = title[:k], title[k:]
        if len(a) > width or len(b) > width:
            continue
        natural = a[-1] in "的与和及、，,：:" or b.startswith("——") or a.endswith("——") \
            or b.startswith(_BREAK_BEFORE) or a.endswith(_BREAK_AFTER)
        if not natural or re.match(r"[A-Za-z0-9]", a[-1]) and re.match(r"[A-Za-z0-9]", b[0]):
            continue
        score = abs(len(a) - len(b))
        if best is None or score < best[0]:
            best = (score, k)
    if best is None:   # 没有自然断点：靠中间断，但不拆开英文单词/数字
        k = (len(title) + 1) // 2
        while 0 < k < len(title) and re.match(r"[A-Za-z0-9]", title[k - 1]) and re.match(r"[A-Za-z0-9]", title[k]):
            k += 1
        best = (0, k)
    k = best[1]
    return [title[:k], title[k:]]


def _width_twips(text, size):
    """估算一行文字的宽度：汉字、全角符号一个字宽，其余半个字宽。"""
    return int(sum(size if ord(c) > 0x2E7F else size * 0.55 for c in text) * 20)


def _font_run(r, east, latin, size, bold):
    rPr = r.find(W("rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        r.insert(0, rPr)
    xf._set_child(rPr, "rFonts", xf.RPR_ORDER, ascii=latin, hAnsi=latin, eastAsia=east, cs=latin)
    xf._drop(rPr, "b", "bCs")
    if bold:
        xf._insert_ordered(rPr, OxmlElement("w:b"), xf.RPR_ORDER)
        xf._insert_ordered(rPr, OxmlElement("w:bCs"), xf.RPR_ORDER)
    xf._set_child(rPr, "sz", xf.RPR_ORDER, val=int(size * 2))
    xf._set_child(rPr, "szCs", xf.RPR_ORDER, val=int(size * 2))
    return r


def _para(jc="center", line=240, rule="auto", before=0, **ind):
    p = OxmlElement("w:p")
    xf.set_ppr(p, "spacing", before=before, after=0, line=line, lineRule=rule)
    xf.set_ppr(p, "ind", firstLine=0, firstLineChars=0, **ind)
    xf.set_ppr(p, "jc", val=jc)
    return p


def _table(rows, ind, widths):
    """两列无边框表格：左列标签（左对齐），右列内容（居中，下边框当下划线）。
    rows: [(标签, 标签字体, 内容, 内容字体, 是否画下划线)]，字体是 (中文, 西文, 字号, 加粗)。"""
    tbl = OxmlElement("w:tbl")
    tblPr = OxmlElement("w:tblPr")
    tbl.append(tblPr)
    xf._set_child(tblPr, "tblW", xf.TBLPR_ORDER, w=sum(widths), type="dxa")
    xf._set_child(tblPr, "tblInd", xf.TBLPR_ORDER, w=ind, type="dxa")
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        borders.append(xf._border(side, "none"))
    xf._insert_ordered(tblPr, borders, xf.TBLPR_ORDER)
    xf._set_child(tblPr, "tblLayout", xf.TBLPR_ORDER, type="fixed")
    mar = OxmlElement("w:tblCellMar")
    for side in ("left", "right"):
        e = OxmlElement("w:" + side)
        e.set(W("w"), "0")
        e.set(W("type"), "dxa")
        mar.append(e)
    xf._insert_ordered(tblPr, mar, xf.TBLPR_ORDER)
    xf._set_child(tblPr, "tblLook", xf.TBLPR_ORDER, val="0000", firstRow="0", lastRow="0", firstColumn="0",
                  lastColumn="0", noHBand="1", noVBand="1")
    grid = OxmlElement("w:tblGrid")
    for w in widths:
        gc = OxmlElement("w:gridCol")
        gc.set(W("w"), str(w))
        grid.append(gc)
    tbl.append(grid)
    for label, lfont, value, vfont, line in rows:
        tr = OxmlElement("w:tr")
        trPr = OxmlElement("w:trPr")
        trPr.append(OxmlElement("w:cantSplit"))
        h = OxmlElement("w:trHeight")
        h.set(W("val"), str(ROW))
        # 内容一行放不下时行高改成“至少”，让它折行而不是被裁掉
        h.set(W("hRule"), "atLeast" if value and _width_twips(value, vfont[2]) > widths[1] else "exact")
        trPr.append(h)
        tr.append(trPr)
        for ci, (text, font) in enumerate(((label, lfont), (value, vfont))):
            tc = OxmlElement("w:tc")
            tcPr = OxmlElement("w:tcPr")
            xf._set_child(tcPr, "tcW", xf.TCPR_ORDER, w=widths[ci], type="dxa")
            if ci == 1 and line:
                tb = OxmlElement("w:tcBorders")
                tb.append(xf._border("bottom", "single", 6))
                xf._insert_ordered(tcPr, tb, xf.TCPR_ORDER)
            xf._set_child(tcPr, "vAlign", xf.TCPR_ORDER, val="bottom")
            tc.append(tcPr)
            p = _para("left" if ci == 0 else "center")
            if text:
                p.append(_font_run(xf.make_run(text), *font))
            elif ci:                          # 空格子也写好字体字号，学生直接在模板里填就是对的
                mark = _font_run(xf.make_run(""), *font).find(W("rPr"))
                pPr = p.find(W("pPr"))
                if mark is not None and pPr is not None:
                    pPr.append(mark)
            tc.append(p)
            tr.append(tc)
        tbl.append(tr)
    return tbl


def build(doc, meta):
    """按模板版式生成封面，返回 [(元素, kind, role)]，由调用方依次插入正文。"""
    out = []
    logo = _para("left", left=LOGO_IND)
    if os.path.exists(LOGO):
        Paragraph(logo, doc._body).add_run().add_picture(LOGO, width=Pt(291), height=Pt(72))
    out.append((logo, "p", "cover"))

    head = _para("center", before=HEADING_BEFORE, right=-632)
    head.append(_font_run(xf.make_run(HEADING), HEI, HEI, 36, False))
    out.append((head, "p", "cover"))
    out.append((_para(line=TITLE_GAP, rule="exact"), "p", "cover"))

    title_font, sub_font = (HEI, HEI, 16, True), (HEI, HEI, 14, False)
    title = (meta.get("title") or "").strip()
    rows = [("论文题目：" if k == 0 else "", title_font, line, title_font, True)
            for k, line in enumerate(split_title(title) if title else [""])]
    if meta.get("subtitle"):   # 规范：副标题四号黑体（不加粗），正标题下居中，前加破折号
        rows.append(("", title_font, "——" + meta["subtitle"].strip().lstrip("—"), sub_font, True))
    while len(rows) < TITLE_ROWS:
        rows.append(("", title_font, "", sub_font if len(rows) == TITLE_ROWS - 1 else title_font, False))
    out.append((_table(rows, TITLE_IND, (TITLE_LABEL_W, TITLE_W)), "tbl", "tbl"))
    out.append((_para(line=ROW, rule="exact"), "p", "cover"))

    info_font = (SONG, SONG, 16, False)    # 规范：“三号宋体”，学号、班级里的数字也用宋体
    values = [(meta.get(k) or "").strip() for k, _ in INFO_FIELDS]
    # 两个字的姓名中间空一格，和三个字的姓名一样宽
    values = [v[0] + "　" + v[-1] if k in ("author", "advisor") and re.fullmatch(r"[一-鿿][ 　]*[一-鿿]", v) else v
              for (k, _), v in zip(INFO_FIELDS, values)]
    room = xf.TEXT_WIDTH - INFO_IND - INFO_LABEL_W
    width = min(room, max([INFO_W] + [_width_twips(v, 16) + 160 for v in values]))
    rows = [(label, info_font, v, info_font, True) for (_, label), v in zip(INFO_FIELDS, values)]
    out.append((_table(rows, INFO_IND, (INFO_LABEL_W, width)), "tbl", "tbl"))
    out.append((_para(line=ROW, rule="exact"), "p", "cover"))

    date = _para("center", line=ROW, rule="exact", before=DATE_BEFORE)
    date.append(_font_run(xf.make_run("完成日期"), HEI, HEI, 18, False))
    date.append(_font_run(xf.make_run("：" + ((meta.get("date") or "").strip() or BLANK_DATE)), SONG, SONG, 18, True))
    out.append((date, "p", "cover"))
    return out


def missing_fields(meta):
    names = dict([("title", "论文题目")] + [(k, norm(lab).rstrip("：")) for k, lab in INFO_FIELDS]
                 + [("date", "完成日期")])
    return [names[k] for k in names if not (meta.get(k) or "").strip()]


# ───────────────────────── 修正已有论文：读出旧封面的内容 ─────────────────────────

def _label(*names):
    return "|".join("[\\s　]*".join(n) for n in names)


_FIELD_RE = [(key, re.compile(r"^[\s　]*(?:%s)[\s　]*[:：](.*)$" % _label(*names)))
             for key, names in (("title", ("论文题目", "题目")), ("author", ("学生姓名", "姓名")),
                                ("student_id", ("学号",)), ("major", ("专业",)), ("class", ("班级",)),
                                ("advisor", ("指导教师", "指导老师")), ("date", ("完成日期", "日期")))]
_FIXED = {"本科毕业论文(设计)", "本科毕业论文（设计）", "本科毕业论文", "本科毕业设计", "本科毕业论文设计",
          "本科毕业论文(设计)模板", "本科毕业论文（设计）模板", "西安财经大学", "毕业论文(设计)", "毕业论文（设计）"}
# 学校模板里的占位文字：当作没填
_PLACEHOLDER = re.compile(r"^(?:题目内容|可能存在的次段题目|姓名内容|学号内容|专业内容|班级内容|教师内容|"
                          r"论文题目.{0,12}|姓名|学号|专业|班级|指导教师|X+|x+)$")


def _lines(b):
    """封面上一个块的文字行：段落是一行；表格每行把各格连起来（如“论文题目：”|“题目”）。
    题目和副标题写在同一格、同一段里（分两段或用软回车隔开）的，副标题单独算一行。"""
    out = []
    for ps in ([list(tr.iter(W("p"))) for tr in b.el.findall(W("tr"))] if b.kind == "tbl" else [[b.el]]):
        cur = ""
        for p in ps:
            for ln in xf.para_lines(p) if p.find(".//" + W("br")) is not None else [xf.para_text(p)]:
                if xf.SUBTITLE.match(ln) and norm(cur):
                    out.append(cur)
                    cur = ""
                cur += ln
        out.append(cur)
    return out


def arabic_date(s):
    """“二〇二七年五月八日”→“2027年5月8日”（规范：数字用阿拉伯数字）；别的写法原样返回。"""
    m = re.fullmatch(r"([〇○ΟO零一二三四五六七八九]{4})年(?:([一二三四五六七八九十]{1,3})月)?(?:([一二三四五六七八九十]{1,3})日)?", s)
    if not m:
        return s
    year = "".join(str("零一二三四五六七八九".find(c)) if c in "零一二三四五六七八九" else "0" for c in m.group(1))
    return f"{year}年" + "".join(f"{xf.cn_int(v)}{u}" for v, u in ((m.group(2), "月"), (m.group(3), "日")) if v)


# 封面顶上的校名、论文类别写在一行里：“西安财经大学本科毕业论文（设计）”。模板里是校徽加“本科毕业论文(设计)”，重排时换成模板的
_HEADER = re.compile(r"^(?:西安财经大学)?(?:本科)?毕业(?:论文|设计)(?:[（(]?设计[)）]?)?(?:模板)?$")
# 没写“完成日期：”、单独一行的日期（“2027年5月”“二〇二七年五月”“2027.5”）
_BARE_DATE = re.compile(r"^(?:\d{4}|[〇○ΟO零一二三四五六七八九]{4})\s*年\s*(?:[\d一二三四五六七八九十]{1,3}\s*月\s*(?:[\d一二三四五六七八九十]{1,3}\s*日)?)?$"
                        r"|^\d{4}[./-]\d{1,2}(?:[./-]\d{1,2})?$")


def parse(blocks):
    """从封面块里读出题目、姓名等。读不准（有认不出的文字、文本框里有字等）时返回 (None, 原因)。"""
    meta, in_title, title_parts = {}, False, []
    has_title = any(b.role == "cover_title" or any(_FIELD_RE[0][1].match(x.replace("　", " ").strip()) for x in _lines(b))
                    for b in blocks if b.kind in ("p", "tbl"))
    for b in blocks:
        if b.kind not in ("p", "tbl"):
            return None, "封面上有认不出的对象"
        if norm("".join(t.text or "" for box in b.el.iter(W("txbxContent")) for t in box.iter(W("t")))):
            return None, "封面上有带文字的文本框"
        for raw in _lines(b):
            t = raw.replace("　", " ").strip()
            n = norm(t)
            if not n:
                continue
            if b.role == "cover_title" and not _FIELD_RE[0][1].match(t):   # 题目行没写“论文题目：”
                title_parts.append(t)
                in_title = False
                continue
            if n in _FIXED or _HEADER.match(n):
                in_title = False
                continue
            if _BARE_DATE.match(n) and "date" not in meta:
                meta["date"] = n
                in_title = False
                continue
            sub = xf.SUBTITLE.match(t)
            if sub and (in_title or title_parts):
                meta["subtitle"] = t[sub.end():].strip().lstrip("—").strip()
                in_title = False
                continue
            for key, rx in _FIELD_RE:
                m = rx.match(t)
                if m:
                    v = m.group(1).strip()
                    if key == "title":
                        in_title = True
                        if v and not _PLACEHOLDER.match(norm(v)):
                            title_parts.append(v)
                    else:
                        in_title = False
                        if key in meta:
                            return None, f"封面上“{norm(t)[:10]}”出现了两次"
                        meta[key] = "" if _PLACEHOLDER.match(norm(v)) else v
                    break
            else:
                if re.match(r"^[\u4e00-\u9fff][\u4e00-\u9fff\s　]{0,8}[:：]", t):
                    return None, f"封面上有模板里没有的一项“{n[:16]}”"   # 学院、专业班级……
                if in_title:
                    cjk = re.compile(r"[\u4e00-\u9fff]")
                    if title_parts and cjk.search(title_parts[0]) and not cjk.search(t):
                        return None, f"封面题目下面有一行英文“{n[:16]}”"   # 多半是英文题目，模板封面上没有这一项
                    if not _PLACEHOLDER.match(n):
                        title_parts.append(t)
                    continue
                hint = "" if title_parts or "title" in meta or has_title else \
                    "；封面上没写“论文题目：”，这一行要是题目，用 --set 编号=cover_title 指定后重跑"
                return None, f"封面上有认不出的一行“{n[:16]}”{hint}"
    if not title_parts and "title" not in meta and not any(k in meta for k, _ in INFO_FIELDS):
        return None, "封面上没找到“论文题目”和姓名等信息"
    meta["title"] = "".join(title_parts).strip()
    m = INLINE_SUB.match(meta["title"])
    if m and not meta.get("subtitle"):
        meta["title"], meta["subtitle"] = m.group(1), m.group(2).lstrip("—－- ").strip()
    date = meta["date"] = arabic_date(norm(meta["date"])) if re.search(r"[〇○ΟO零一二三四五六七八九]{4}年", norm(meta.get("date", ""))) else meta.get("date", "")
    date = norm(date)
    m = re.fullmatch(r"(\d{4})年(\d{0,2})月(\d{0,2})日?", date)
    if not re.search(r"\d", date):
        meta["date"] = ""
    elif m:   # 只填了年份时，月、日留出空位
        meta["date"] = f"{m.group(1)}年{m.group(2) or '　　'}月{m.group(3) or '　　'}日"
    else:
        meta["date"] = re.sub(r"[\s　]+", "　", meta["date"].strip())
    return meta, ""


def add(doc, blocks, k, rep):
    """原稿没有封面（最前面只有空段落）时按模板补一个：题目、副标题取自中文摘要页，其余留给本人填写。"""
    text = lambda role: next((xf.para_text(b.el).strip() for b in blocks if b.role == role), "")
    meta = {"title": text("zh_title"), "subtitle": text("zh_subtitle").lstrip("—").strip()}
    anchor = blocks[k].el if k < len(blocks) else doc.element.body.find(W("sectPr"))
    new = []
    for el, kind, role in build(doc, meta):
        anchor.addprevious(el)
        nb = xf.Block(el, kind, role)
        nb.zone = "cover"
        new.append(nb)
    for b in blocks[:k]:   # 原来最前面的空段落
        b.el.getparent().remove(b.el)
    rep.warn(f"原稿没有封面，已按学校 2027 届《论文封皮模板》补上（题目取自中文摘要页）："
             f"封面上的“{'、'.join(missing_fields(meta))}”请补上")
    return new + blocks[k:]


def replace(doc, blocks, rep):
    """修正时把旧封面换成模板版式：内容照搬，读不准就保留原封面并提醒。返回新的 blocks。"""
    k = next((i for i, b in enumerate(blocks) if b.zone != "cover"), len(blocks))
    old = blocks[:k]
    if blocks and not any(b.kind != "p" or xf.para_text(b.el).strip() or b.el.find(".//" + W("drawing")) is not None
                          for b in old):
        return add(doc, blocks, k, rep)
    if not any(b.role in ("cover_title", "cover_info") or b.kind == "tbl" for b in old):
        return blocks
    meta, why = parse(old)
    if meta is None:
        rep.warn(f"封面没有换成学校 2027 届封皮模板的版式（{why}），原样保留了。"
                 "请对照 assets/xufe-thesis-template.docx 的封面自己核对一遍")
        return blocks
    # 旧封面最后一段可能带着分节符：留给后面的排版重新安排，这里只挪走内容
    anchor = blocks[k].el if k < len(blocks) else doc.element.body.find(W("sectPr"))
    new = []
    for el, kind, role in build(doc, meta):
        anchor.addprevious(el)
        nb = xf.Block(el, kind, role)
        nb.zone = "cover"
        new.append(nb)
    for b in old:
        sp = b.el.find(W("pPr") + "/" + W("sectPr")) if b.kind == "p" else None
        if sp is not None:
            new[-1].el.find(W("pPr")).append(sp)
        b.el.getparent().remove(b.el)
    rep.count("封面换成学校 2027 届《论文封皮模板》的版式（题目、姓名等内容照原样搬过去）")
    miss = missing_fields(meta)
    if miss:
        rep.warn(f"封面上的“{'、'.join(miss)}”是空的，请补上")
    return new + blocks[k:]
