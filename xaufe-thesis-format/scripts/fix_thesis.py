#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""按《西安财经大学本科毕业论文（设计）撰写规范》修正已有论文 .docx 的格式。

用法：
  python fix_thesis.py 论文.docx --outline                  只看结构识别结果，不写文件
  python fix_thesis.py 论文.docx -o 论文_格式修正.docx        修正格式，另存为新文件并输出报告
  python fix_thesis.py 论文.docx -o out.docx --set 57=h2 --set 80=body   纠正个别段落的识别结果

原文件不会被改动。--set 的编号就是 --outline 第一列的编号；可用的 role 见 --list-roles。
"""
import argparse
import copy
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import _deps  # noqa: E402,F401  工作区里 .xaufe-deps 的依赖

from docx import Document  # noqa: E402
from docx.oxml import OxmlElement  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402

import cover  # noqa: E402
import prepare  # noqa: E402
import xufe_format as xf  # noqa: E402
from xufe_format import W, norm  # noqa: E402

CN_NUM = "一二三四五六七八九十"
END_PUNCT = "。；;，,：:！？!?"

CAPTION_STYLE = re.compile(r"caption|题注|图题|表题|图名|表名|图标题|表标题", re.I)
CODE_STYLE = re.compile(r"code|代码|源码|程序清单|listing|verbatim|preformatted", re.I)
ZH_ABS = re.compile(r"^(?:内容|中文|论文)?摘要$")
EN_ABS = re.compile(r"^abstract$", re.I)
# 写在段首的摘要标签：“摘要：……”“【摘要】……”“[Abstract] ……”（必须带冒号或括号，免得误伤正文）
INLINE_ZH = re.compile(r"^\s*(?:[【\[［〔]\s*(?:内容|中文)?摘\s*要\s*[】\]］〕]\s*[:：]?|(?:内容|中文)?摘\s*要\s*[:：])\s*")
INLINE_EN = re.compile(r"^\s*(?:[【\[［〔]\s*abstract\s*[】\]］〕]\s*[:：]?|abstract\s*[:：])\s*", re.I)
# 关键词行：标签后面要跟冒号、括号或空格（“主题词是表达……”这种说明文字不算）
ZH_KW = re.compile(r"^\s*(?:[【\[［〔]\s*(?:关键[词字]|主题词)\s*[】\]］〕]|(?:关键[词字]|主题词)\s*[:：\s])")
EN_KW = re.compile(r"^\s*(?:[【\[［〔]\s*key\s*-?\s*words?\s*[】\]］〕]|key\s*-?\s*words?\s*[:：])", re.I)
_APPX_CN = re.compile(r"^\s*附\s*录\s*([0-9A-Za-z%s]{0,3})\s*[:：、.．]?\s*(.*?)\s*$" % CN_NUM)
# 英语专业论文的“Appendix A Translation Samples”“APPENDIX 1”：和“附录A 标题”一样处理，标号再改成“附录1”
_APPX_EN = re.compile(r"^\s*(?:Appendix|APPENDIX)(?:\s*(\d{1,2}|[A-Z])(?![A-Za-z]))?\s*[:：.．]?\s*(.*?)\s*$")


class _Appx:
    """附录行的匹配：中文“附录A 标题”或英文“Appendix A Title”。group(1) 是标号（没有时为空串），group(2) 是标题。"""
    @staticmethod
    def match(text):
        m = _APPX_CN.match(text) or _APPX_EN.match(text)
        return m and _AppxMatch(m)


class _AppxMatch:
    def __init__(self, m):
        self.m, self.en = m, m.re is _APPX_EN

    def group(self, k):
        return self.m.group(k) or ""

    def start(self, k):
        return self.m.start(k)


APPX = _Appx()
EN_META = re.compile(r"^\s*(?:author|tutor|student|adviser|advisor|supervisor|name|major|specialty|college|school|"
                     r"department|class)\s*[:：]", re.I)
ZH_META = re.compile(r"学生|指导|导师|专业|学院|姓名|班级|学号")
DATE_LIKE = re.compile(r"\d{4}\s*年|[〇○ΟO零一二三四五六七八九]{4}\s*年|^\d{4}[-./]\d{1,2}")
REF_TYPE = re.compile(r"\[(?:M|C|G|N|J|D|R|S|P|A|Z|DB|CP|EB)(?:/(?:OL|MT|DK|CD))?\]")
NOTE_RE = re.compile(r"^(?:附?注[:：]|注[\d一二三四五]|说明[:：]|资料来源|数据来源|来源[:：]|(?:Notes?|Sources?)[:：.])", re.I)
# 表注的续行、没写“注：”的表注：“***、**、*分别表示……”“括号内为 t 值”
NOTE_MORE = re.compile(r"^(?:[*＊†‡]|(?:圆|方|小|中)?括号(?:内|中|里)|(?:显著性|稳健|聚类)?标准误|显著性水平|上标|Robust|t-?stat|Standarderror)", re.I)


# 参考文献里按语种、类型分组的小标题（“中文文献”“二、外文参考文献”“期刊类：”）
REF_GROUP = re.compile(r"^[（(【\[]?(?:[%s\d]{1,2}[)）、.．])?(?:(?:中|英|外|日|俄|德|法|汉|西)文|国内|国外|中国|外国|著作|专著|图书|书籍|期刊|论文|学位论文|报纸|"
                       r"法律法规|规范性文件|标准|网络|网站|电子|其他|主要)+(?:的)?(?:参考)?(?:文献|资料|著作|书目|期刊|论文|部分|类|资源)?(?:部分|类)?[)）】\]]?[:：]?$" % CN_NUM)


def core(n):
    """去掉括号和冒号：“【摘要】”“摘要：”→“摘要”。"""
    return re.sub(r"[【】\[\]［］〔〕:：]", "", n)


class StyleInfo:
    """改样式之前先把原文档的样式信息记下来，用于判断哪些段落是标题、目录、题注。"""

    def __init__(self, doc):
        self.by_id, self.default = {}, None
        for st in doc.styles.element.findall(W("style")):
            if st.get(W("type")) != "paragraph":
                continue
            nm, based = st.find(W("name")), st.find(W("basedOn"))
            ol = st.find(W("pPr") + "/" + W("outlineLvl"))
            jc = st.find(W("pPr") + "/" + W("jc"))
            sz = st.find(W("rPr") + "/" + W("sz"))
            sid = st.get(W("styleId"))
            self.by_id[sid] = ((nm.get(W("val")) or "").lower() if nm is not None else "",
                               based.get(W("val")) if based is not None else None,
                               int(ol.get(W("val"))) if ol is not None else None,
                               jc.get(W("val")) if jc is not None else None,
                               int(sz.get(W("val"))) / 2 if sz is not None and (sz.get(W("val")) or "").isdigit() else None)
            if st.get(W("default")) in ("1", "true"):
                self.default = sid

    def name(self, sid):
        return self.by_id.get(sid, ("", None, None, None, None))[0]

    def _chain(self, sid, k):
        seen = set()
        while sid in self.by_id and sid not in seen:
            seen.add(sid)
            if self.by_id[sid][k] is not None:
                return self.by_id[sid][k]
            sid = self.by_id[sid][1]
        return None

    def outline(self, sid):
        return self._chain(sid, 2)

    def jc(self, sid):
        return self._chain(sid, 3)

    def size(self, sid):
        return self._chain(sid, 4)


def _mono_ratio(p):
    mono = total = 0
    for r in xf.iter_runs(p):
        n = len("".join(t.text or "" for t in r.findall(W("t"))).strip())
        if not n:
            continue
        total += n
        rf = r.find(W("rPr") + "/" + W("rFonts"))
        if rf is not None and xf.MONO_FONTS.search(xf.latin_fonts(rf)):
            mono += n
    return mono / total if total else 0


class Feat:
    def __init__(self, b, st):
        self.text = b.text
        self.n = norm(self.text)
        self.blank = self.img = self.math = self.tocish = self.capstyle = self.center = self.code = False
        self.brk_before = self.brk_after = False
        self.level = self.size = None
        self.heading_look = False
        self.style = ""
        self.listed = False         # “……如下：”后面的短列项（mark_colon_lists 判定）
        self.sub_head = False       # “一、/（一）/1.”稿子里没加粗的三级标题（mark_plain_sub_heads 判定）
        self.plain_code = False     # 用正文字体贴进来的代码（mark_plain_code 判定）
        if b.kind != "p":
            return
        p = b.el
        self.blank = xf.is_blank(p)
        self.img, self.math = xf.has_picture(p), xf.has_math(p)
        pPr = p.find(W("pPr"))
        sid = st.default
        direct_ol = jc = None
        if pPr is not None:
            ps = pPr.find(W("pStyle"))
            if ps is not None:
                sid = ps.get(W("val"))
            ol = pPr.find(W("outlineLvl"))
            if ol is not None:
                direct_ol = int(ol.get(W("val")))
            jc_el = pPr.find(W("jc"))
            jc = jc_el.get(W("val")) if jc_el is not None else None
            pbb = pPr.find(W("pageBreakBefore"))
            self.brk_before = pbb is not None and pbb.get(W("val")) not in ("0", "false")
            self.brk_after = pPr.find(W("sectPr")) is not None
        if xf.page_breaks(p):
            if xf._text_before_break(p):
                self.brk_after = True
            else:
                self.brk_before = True
        self.center = (jc or st.jc(sid)) == "center"
        sizes = {int(x.get(W("val"))) / 2 for r in xf.iter_runs(p) if norm("".join(t.text or "" for t in r.findall(W("t"))))
                 for x in [r.find(W("rPr") + "/" + W("sz"))] if x is not None and (x.get(W("val")) or "").isdigit()}
        self.size = sizes.pop() if len(sizes) == 1 else st.size(sid) if not sizes else None     # 整段统一的字号
        name = self.style = st.name(sid)
        m = re.match(r"^(?:heading|标题)\s*([1-9])$", name)
        ol = direct_ol if direct_ol is not None else st.outline(sid)
        if m:
            self.level = int(m.group(1))
        elif ol is not None and ol <= 8:
            self.level = ol + 1
        self.tocish = (name.startswith("toc") or name.startswith("目录")) and "heading" not in name and "标题" not in name
        instr = "".join(t.text or "" for t in p.iter(W("instrText")))
        if "_Toc" in instr or "PAGEREF" in instr:
            self.tocish = True
        if re.search(r"(?:[\.…·]{3,}|\t)\s*(?:\d+|[ivxlIVXL]+)$", self.text.strip()):
            self.tocish = True
        self.capstyle = bool(CAPTION_STYLE.search(name))
        mono = _mono_ratio(p)
        # 句子里夹着一长串等宽字体的函数名（“调用 model.predict_proba(X) 即可。”）仍是正文
        # 从网页粘贴来的整段中文有时带着“HTML 预设格式”样式，也是正文
        pasted = "preformatted" in name and len(re.findall(r"[一-鿿]", self.n)) >= max(20, 0.6 * len(self.n)) and re.search(r"[，。；]", self.n) \
            and all(xf.code_score(ln) is None for ln in xf.para_lines(p))
        self.code = bool(self.n) and (bool(CODE_STYLE.search(name)) and not pasted or mono >= 0.95 or mono >= 0.6 and not any(
            xf.code_score(ln) is None for ln in xf.para_lines(p)))
        self.heading_look = self.center or _looks_heading(p)


def _looks_heading(p):
    pPr = p.find(W("pPr"))
    if pPr is not None:
        ind = pPr.find(W("ind"))
        if ind is not None and (ind.get(W("firstLine")) == "0" or ind.get(W("firstLineChars")) == "0"):
            return True
    runs = [r for r in xf.iter_runs(p) if norm("".join(t.text or "" for t in r.findall(W("t"))))]
    if not runs:
        return False

    def prop(r, tag):
        rPr = r.find(W("rPr"))
        return rPr.find(W(tag)) if rPr is not None else None

    if all(prop(r, "b") is not None and prop(r, "b").get(W("val")) not in ("0", "false") for r in runs):
        return True
    sz = prop(runs[0], "sz")
    if sz is not None and int(float(sz.get(W("val")))) >= 28:
        return True
    rf = prop(runs[0], "rFonts")
    return rf is not None and bool(re.search("黑体|hei", " ".join(rf.attrib.values()), re.I))


def mark_plain_code(blocks, feats):
    """找出用正文字体贴进来的代码：连续几段都像代码（见 xufe_format.code_score），中间可以有空行，
    也可以夹着几行已经是等宽字体的；整段都是等宽字体的前面已经标成 code，不归这里管。"""
    run = []        # [(下标, 各行得分)]

    def close():
        while run and not any(run[0][1]):
            run.pop(0)
        while run and not any(run[-1][1]):
            run.pop()
        if any(not feats[i].code for i, _ in run) and xf.looks_code([x for _, sc in run for x in sc]):
            for i, _ in run:
                feats[i].plain_code = True
        run.clear()

    for i, (b, f) in enumerate(zip(blocks, feats)):
        if f.blank and not f.brk_before and not f.brk_after:
            continue
        ok = b.kind == "p" and f.n and not (f.img or f.math or f.tocish or f.capstyle or f.level)
        scores = [xf.code_score(ln) for ln in xf.para_lines(b.el) if ln.strip()] if ok else [None]
        if ok and f.code:
            scores = [x or 0 for x in scores]
        if None in scores:
            close()
        else:
            run.append((i, scores))
    close()


_LAW_ITEM = re.compile(r"^(?:\S{0,24}(?<![\]］]))?《[^》]{2,60}(?:法|法典|条例|规定|办法|解释|通知|意见|决定|准则|细则|标准|规则|公约|协定|纲要|公告|批复)"
                       r"(?:[（(][^）)]{1,20}[)）])?》|^\S{2,30}(?:法院|法庭)\S{0,20}[（(〔]\d{4}[)）〕]\S{2,20}号")


def _next_chapter(feats, start, i, no):
    """代码后面的“4 实验与分析”是不是章标题：前面的章节正好排到 3，而且它的格式像标题、代码里别的行不像，
    或者后面（有 4.1 时只看到 4.1 为止）没有别的第 4 章。"""
    chap = re.compile(r"(\d{1,2})(?:[.．]\d{1,2}){0,2}[\s　、.．]*[一-鿿]")
    before = next((int(m.group(1)) for x in reversed(feats[:start]) for m in [chap.match(x.n) if len(x.n) <= 40 and not x.tocish else None] if m), 0)
    if before != no - 1:
        return False
    if (feats[i].heading_look or feats[i].brk_before) and not any(x.heading_look for x in feats[start:i]):
        return True
    rest = [x for x in feats[i + 1:] if x is not None]
    rest = rest[:next((k for k, x in enumerate(rest) if re.match(rf"{no}[.．]1(?!\d)", x.n)), len(rest))]
    return not any(re.match(rf"{no}[\s　、.．]*[一-鿿]", x.n) and len(x.n) <= 40 for x in rest)


def mark_pseudo_code(blocks, feats):
    """伪代码（输入、输出、for … do、end for）和 YAML 配置：缩进是内容的一部分，按代码排。"""
    for like, whole in ((xf.pseudo_line, xf.looks_pseudo), (xf.config_line, xf.looks_config)):
        run, depth, last, pseudo = [], 0, None, whole is xf.looks_pseudo
        for i, (b, f) in enumerate(zip(blocks + [None], feats + [None])):
            if f is not None and f.blank and run and not f.brk_before and not f.brk_after:
                continue
            if f is not None and b.kind == "p" and f.n and not (f.img or f.math or f.tocish or f.capstyle or f.level or f.plain_code):
                pad = " " * (xf._direct_indent(b.el) // 120)
                lines = [pad + x for x in xf.para_lines(b.el) if x.strip()]
                no = re.match(r"\s*(\d{1,2})[\s:：.]", lines[0]) if lines else None
                ok = all(like(x) for x in lines)
                # 伪代码里夹着的文字步骤“3 计算 sim(i, j)”：行号接着上一行，或在 for … end for 里面
                if not ok and no and depth == 0 and run and _next_chapter(feats, run[0][0], i, int(no.group(1))):
                    no, last = None, 0               # 恰好接着行号的下一章标题“4 实验与分析”
                if ok or pseudo and run and len(f.n) <= 60 and f.n[-1] not in "。；" and (
                        last is not None and no and int(no.group(1)) == last + 1 or depth > 0 and last is None and len(lines) == 1):
                    run.append((i, lines, ok or bool(no)))
                    depth = max(0, depth + sum(map(xf.pseudo_depth, lines))) if pseudo else 0
                    last = int(no.group(1)) if no else None
                    continue
            while run and not run[-1][2]:
                run.pop()
            if run and whole([x for _, ls, _ in run for x in ls]):
                for k, _, _ in run:
                    feats[k].plain_code = True
            run, depth, last = [], 0, None


def cover_title_without_label(blocks, forced):
    """封面题目行没写“论文题目：”时认出题目：和摘要页的题目一致；摘要页没有题目时，看是不是姓名等信息上方
    唯一的一两行短文字（排除校名、届别、“毕业论文”等）。"""
    n = next((i for i, b in enumerate(blocks) if b.zone != "cover"), len(blocks))
    front = [(i, b) for i, b in enumerate(blocks[:n]) if b.kind == "p" and b.role != "blank"]
    if any(b.role == "cover_title" for _, b in front) or not any(b.role == "cover_info" for _, b in front):
        return
    runs, cur = [], []
    for i, b in front:
        t = b.text.strip()
        if b.role == "cover" and i not in forced and norm(t) and norm(t) not in cover._FIXED \
                and not xf.SUBTITLE.match(t) and re.search(r"[\u4e00-\u9fff]", t):
            cur.append(b)
        elif cur:
            runs.append(cur)
            cur = []
        if b.role == "cover_info":
            break
    strip = lambda x: re.sub(r"[“”\"'《》：:，,、\-—–]", "", norm(x))
    known = next((strip(b.text) for b in blocks if b.role == "zh_title"), "")
    if known:
        hit = next((r[a:z] for r in runs for a in range(len(r)) for z in range(a + 1, len(r) + 1)
                    if strip("".join(b.text for b in r[a:z])) == known), None)
        why = "和摘要页的题目一致（原稿没写“论文题目：”）"
    else:
        hit = runs[0] if len(runs) == 1 and len(runs[0]) <= 2 and 6 <= len(norm("".join(b.text for b in runs[0]))) <= 60 \
            and not any(re.search(r"(?:大学|学院|系|专业)$|毕业(?:论文|设计)|学位|届|[:：。；;]|日期", norm(b.text))
                        or DATE_LIKE.search(norm(b.text)) for b in runs[0]) else None
        why = "⚠ 原稿没写“论文题目：”，按位置认作题目"
    for b in hit or []:
        b.role, b.why = "cover_title", why


def extract_blocks(doc):
    blocks = []
    for el in doc.element.body:
        if el.tag == W("p"):
            blocks.append(xf.Block(el, "p"))
        elif el.tag == W("tbl"):
            blocks.append(xf.Block(el, "tbl", "fig_tbl" if xf.is_figure_block(el) else "tbl"))
        elif el.tag == W("sdt"):
            instr = "".join(t.text or "" for t in el.iter(W("instrText")))
            gallery = el.find(".//" + W("docPartGallery"))
            is_toc = bool(re.match(r"\s*TOC\b", instr)) or (
                gallery is not None and "table of contents" in gallery.get(W("val"), "").lower())
            blocks.append(xf.Block(el, "other", "toc" if is_toc else "other", "目录内容控件" if is_toc else ""))
    return blocks


def _toc_field_span(blocks, feats):
    """目录域可能跨很多段（起始在“目录”标题里，结束在最后一条之后），整段范围都要删。"""
    span, depth, toc_depth, start = set(), 0, None, None
    for i, b in enumerate(blocks):
        if b.kind != "p":
            if toc_depth is not None:
                span.add(i)
            continue
        closed_here = None
        for el in b.el.iter(W("fldChar"), W("instrText")):
            if el.tag == W("instrText"):
                if toc_depth is None and depth >= 1 and re.match(r"\s*TOC\b", el.text or ""):
                    toc_depth, start = depth, i
            else:
                kind = el.get(W("fldCharType"))
                if kind == "begin":
                    depth += 1
                elif kind == "end":
                    if toc_depth is not None and depth == toc_depth:
                        toc_depth, closed_here = None, el
                    depth = max(depth - 1, 0)
        if toc_depth is not None or (closed_here is not None and i == start):
            span.add(i)       # 目录域在这一段开始（或整个落在这一段里）
        elif closed_here is not None:
            if feats[i].n and not feats[i].tocish:
                run = closed_here.getparent()   # 域的结束标记落在了正文段落里：只去掉标记，保留段落
                run.getparent().remove(run)
            else:
                span.add(i)
    return span


def _typed_toc(blocks, feats):
    """手打的目录，页码前面只有空格、甚至没写页码：“目录”下面的短行，去掉末尾的页码后和后文某一段一样的，就是目录条目。"""
    span = set()
    k = next((i for i, f in enumerate(feats) if core(f.n) in ("目录", "目次")), None)
    if k is None:
        return span
    bare = lambda n: re.sub(r"[.…·\s]*(?:\d{1,3}|[ivxlIVXL]{1,5})$", "", n)
    last = {}
    for i, f in enumerate(feats):
        if f.n and len(f.n) <= 60 and blocks[i].kind == "p":
            last[f.n] = i
            last[re.sub(r"[（(【\[]?|[)）】\]]", "", f.n)] = i
    miss, got, seen = 0, set(), set()
    for i in range(k + 1, len(feats)):
        f = feats[i]
        if blocks[i].kind != "p" or f.img or f.math or f.n and f.n in seen:     # 目录里写过的标题又出现了：正文开始
            break
        if f.blank or not f.n:               # 只有分页符、分节符的段落也没有文字
            continue
        if f.tocish or len(f.n) <= 60 and f.n[-1] not in "。；;！!？?" and any(last.get(x, -1) > i for x in (f.n, bare(f.n))):
            got.add(i)
            seen |= {f.n, bare(f.n)}
            miss = 0
        else:
            miss += 1
            if miss > 2 or not re.search(r"\s\d{1,3}$", f.text.rstrip()) and f.n[-1] in END_PUNCT:
                break
            if re.search(r"[\s　]\d{1,3}$", f.text.rstrip()) and len(f.n) <= 60:
                got.add(i)                          # 目录没更新，和正文标题对不上，但末尾有页码
    if len(got) < 3:
        return span
    return set(range(k + 1, max(got) + 1))


def date_line(n):
    """整行就是日期（“2026年5月”“日期：2026.5.20”）。题目、副标题里带年份（“以2019—2023年月度数据为例”）的不算。"""
    return bool(DATE_LIKE.search(n)) and len(re.sub(r"[\d年月日.\-/—–:：\sXx×_＿]|日期|完成|时间|签名|签字", "", n)) <= 3


# “附录A给出了问卷”“附录1中的表2”“附录B是……”：句子，不是“附录A 调查问卷”这样的标题
_APPX_SENTENCE = re.compile(r"^(?:给出|列出|列举|提供|展示|呈现|包括|包含|收录|记录|汇总|介绍|说明了|描述了|报告了|是|为|即|中|里|内|的|所|见|和|与|及|以及|则|还|也|主要|详细|[、，,）)])")


_LIST_FORM = [re.compile(x) for x in (r"^[（(]([一二三四五六七八九十]{1,3})[)）]", r"^([一二三四五六七八九十]{1,3})、", r"^(\d{1,2})[\.．、](?!\d)",
                                      r"^[（(](\d{1,2})[)）]", r"^(\d{1,2})[)）]")]


def mark_colon_lists(blocks, feats):
    """“主要考虑以下因素：”下面一连几行“（一）……（二）……”，中间没有别的内容：是列项，不是标题。"""
    rows = [(b, f) for b, f in zip(blocks, feats) if not (b.kind == "p" and f.blank)]
    for k, (b, f) in enumerate(rows[:-2]):
        if b.kind != "p" or not f.n or f.n[-1] not in ":：" or f.level or len(f.n) < 8:
            continue
        for rx in _LIST_FORM:
            run = []
            for b2, f2 in rows[k + 1:]:
                m = rx.match(f2.n or "") if b2.kind == "p" else None
                if not m or f2.level or f2.heading_look or len(f2.n) > 40 or xf.cn_int(m.group(1)) != len(run) + 1:
                    break
                run.append(f2)
            if len(run) >= 2:
                for x in run:
                    x.listed = True
                break


def mark_plain_sub_heads(blocks, feats):
    """“一、/（一）/1.”编号的稿子，三级标题“1.国外研究现状”常常没加粗、和正文一样。紧跟在“（一）”下面、从 1 编起，
    每条都是不带句末标点的短行、下面各有一段以上的正文，两条以上：是三级标题，不是列项。"""
    rows = [(b, f) for b, f in zip(blocks, feats) if b.kind == "p" and not f.blank]
    item = re.compile(r"^(\d{1,2})[\.．、](?!\d)")
    is_item = lambda f: bool(f.n) and item.match(f.n) and len(f.n) <= 30 and f.n[-1] not in END_PUNCT and not f.img and not f.math
    for k, (b, f) in enumerate(rows):
        if not (f.n and re.match(r"^[（(][%s]+[)）]" % CN_NUM, f.n) and len(f.n) <= 40 and f.n[-1] not in END_PUNCT):
            continue
        run, j = [], k + 1
        while j < len(rows) and is_item(rows[j][1]) and int(item.match(rows[j][1].n).group(1)) == len(run) + 1:
            body = 0
            j += 1
            while j < len(rows) and not is_item(rows[j][1]) and (len(rows[j][1].n) > 30 or rows[j][1].n[-1:] in ("。", "！", "？")) and not re.match(
                    r"^[（(]?[%s]+[、)）]" % CN_NUM, rows[j][1].n):
                body += 1
                j += 1
            if not body:
                break
            run.append(rows[j - body - 1][1])
        if len(run) >= 2:
            for x in run:
                x.sub_head = True


def _pattern_level(f, scheme, h1_count):
    n = f.n
    if f.listed:
        return None
    if xf._NUM_IDIOM.match(n) or re.match(r"^\d{1,2}[+＋/]", n):      # “5G技术的发展”“1+X证书”：数字是名称的一部分
        return None
    if not n or len(n) > 40 or n[-1] in END_PUNCT or f.img or f.math or re.match(r"\s*\d", f.text) and xf._PSEUDO_FLOW.match(f.text.strip()):
        return None
    if re.match(r"^\s*(?:Chapter|CHAPTER)\s*(?:\d{1,2}|%s)(?![A-Za-z])" % xf.EN_CHAP_NUM, f.text) and (f.heading_look or f.center):
        return 1                        # 英语专业论文没套标题样式的“Chapter One Introduction”
    if scheme in ("cn_sec", "cn_sec_paren"):
        # “第一章 / 第一节 / 一、/（一）”：第三级是“一、”，“（一）”是第四级，按规范就是正文。
        # 全文没有“一、”的（“第一章 / 第一节 /（一）”，cn_sec_paren），第三级是“（一）”
        if re.match(r"^第[%s\d]+章" % CN_NUM, n):
            return 1
        if re.match(r"^第[%s\d]+节" % CN_NUM, n) and (f.heading_look or len(n) <= 25):
            return 2
        if re.match(r"^[%s]+、" % CN_NUM, n):
            return 3
        if scheme == "cn_sec_paren" and re.match(r"^[（(][%s]+[)）]" % CN_NUM, n) and (f.heading_look or len(n) <= 25):
            return 3
        return None
    if scheme == "cn_chap":
        # “第一章 / 一、/（一）”：章是一级，“一、”是二级，“（一）”是三级，再往下（1、 1）…）按规范是正文
        if re.match(r"^第[%s\d]+章" % CN_NUM, n):
            return 1
        if re.match(r"^[%s]+、" % CN_NUM, n):
            return 2
        if re.match(r"^[（(][%s]+[)）]" % CN_NUM, n) and (f.heading_look or len(n) <= 25):
            return 3
        return None
    if scheme == "cn":
        if re.match(r"^[%s]+、" % CN_NUM, n):
            return 1
        if re.match(r"^[（(][%s]+[)）]" % CN_NUM, n) and (f.heading_look or len(n) <= 25):
            return 2
        if re.match(r"^\d{1,2}[\.．、](?!\d(?!\d{3}年|\d?世纪))", n) and (f.heading_look or f.sub_head):   # “1.1994年《劳动法》的出台”
            return 3
        return None
    if re.match(r"^第[%s\d]+章" % CN_NUM, n):
        return 1
    if re.match(r"^\d{1,2}[\.．]\d{1,2}[\.．]\d{1,2}[\.．]?(?![\.．\d])", n):
        return 3
    m = re.match(r"^(\d{1,2})[\.．]\d{1,2}[\.．]?(?![\.．\d%％]|世纪)", n)
    if m and (h1_count == 0 or int(m.group(1)) == h1_count):
        return 2
    m = re.match(r"^(\d{1,2})[-－—–]\d{1,2}([-－—–]\d{1,2})?(?=[一-鿿A-Za-z])(?![年月日个种类项岁人次天周倍至到])", n)   # “1-1 研究背景”
    if m and f.heading_look and int(m.group(1)) == h1_count:
        return 3 if m.group(2) else 2
    m = re.match(r"^(\d{1,2})([、\.．]?)(?=[一-鿿A-Za-z])(?![年月日个种类项%％])", n)
    if scheme == "chap" and not f.heading_look:
        return None                     # 各章写成“第一章”的稿子，正文里的“6 ……”不是章
    if m and int(m.group(1)) == h1_count + 1 and len(n) <= 30 and (not m.group(2) or f.heading_look):
        return 1
    return None


_ASCII_LINE = re.compile(r"^[\x20-\x7e‐-‟ ]+$")


def detect(doc, blocks, forced=None):
    """给每个 block 判定 role。forced: {下标: role}，人工指定的优先。"""
    forced = forced or {}
    st = StyleInfo(doc)
    feats = [Feat(b, st) for b in blocks]
    mark_plain_code(blocks, feats)
    mark_pseudo_code(blocks, feats)
    mark_colon_lists(blocks, feats)
    mark_plain_sub_heads(blocks, feats)
    toc_span = _toc_field_span(blocks, feats)

    toc_span |= _typed_toc(blocks, feats)

    short = [f for k, f in enumerate(feats) if k not in toc_span and f.n and len(f.n) <= 40 and f.n[-1] not in END_PUNCT]
    cn = sum(1 for f in short if re.match(r"^[%s]+、" % CN_NUM, f.n))
    arabic = sum(1 for f in short if re.match(r"^\d{1,2}[\.．]\d{1,2}(?!\d|世纪)", f.n))
    chap = sum(1 for f in short if re.match(r"^第[%s\d]+章" % CN_NUM, f.n))
    # “第一节”：手打的，或套了二级标题样式、编号由 Word 自动生成（文字里没有“一、”）的
    sec = any(re.match(r"^第[%s\d]+节" % CN_NUM, f.n) and f.heading_look for f in short) or chap + sum(
        1 for f in feats if f.level == 1) >= 1 and any(f.level == 2 and not re.match(r"^[（(]?[%s]+[、)）]" % CN_NUM, f.n)
                                                       for f in short)
    if arabic == 0 and sec and (cn >= 1 or chap >= 1):     # 只有“第一章 / 第一节”两级、没有“一、”的也是
        scheme = "cn_sec" if cn or any(f.level == 3 for f in short) else "cn_sec_paren"
    elif arabic == 0 and chap >= 1 and cn >= 1:
        scheme = "cn_chap"
    elif cn >= 2 and arabic == 0:
        scheme = "cn"
    else:
        scheme = "chap" if sum(1 for f in short if re.match(r"^第[%s\d]+章" % CN_NUM, f.n) and (f.level == 1 or f.heading_look)) >= 2 else "arabic"
    has_front = any(("独创性" in f.n and "声明" in f.n and len(f.n) <= 40) or core(f.n) in ("摘要", "目录")
                    or core(f.n).lower() == "abstract"
                    or re.match(r"^[【\[［]?(?:内容)?摘要[】\]］]?[:：]|^[【\[［]?abstract[】\]］]?[:：]", f.n, re.I)
                    for f in feats)   # “摘要：正文……”写在同一段也算有摘要（封面题目/信息行才认得出）

    dotted, ended = {}, {}             # 手打编号的标题（1.1、2.3.1）→ 在第几段；ended：末尾带句号的短句
    for k, f in enumerate(feats):
        if k not in toc_span and f.n and len(f.n) <= 40 and (m := re.match(r"^(\d{1,2}(?:[\.．]\d{1,2}){1,2})(?![\.．\d%％倍亿]|万元)", f.n)):
            (ended if f.n[-1] in END_PUNCT else dotted).setdefault(tuple(int(x) for x in re.split(r"[\.．]", m.group(1))), k)

    def number_fits(i, num, look):
        """末尾带句号的“1.1……。”是不是标题：别处没有同号的标题；不像标题（没加粗）的，还要前后编号都接得上。
        “2.3倍的增长来自线上渠道。”“1.1版本上线后运行平稳。”是正文。"""
        before, after = num[:-1] + (num[-1] - 1,), num[:-1] + (num[-1] + 1,)
        return num not in dotted and (look or ended.get(num) == i and (num[-1] == 1 or min(dotted.get(before, i), ended.get(before, i)) < i)
                                      and max(dotted.get(after, -1), ended.get(after, -1)) > i)

    def prev_content(i):
        j = i - 1
        while j >= 0 and blocks[j].role == "blank":
            j -= 1
        return j if j >= 0 else None

    def next_content(i):
        j = i + 1
        while j < len(blocks) and (blocks[j].kind == "p" and feats[j].blank):
            j += 1
        return j if j < len(blocks) else None

    def crosses_break(j, i):
        """j 与 i 之间（j 之后、i 之前）是否换过页。"""
        if feats[j].brk_after or feats[i].brk_before:
            return True
        return any(feats[k].brk_before or feats[k].brk_after for k in range(j + 1, i))

    def title_above(i, english):
        """摘要/Abstract 标题上方的论文题目（英文题目可能折成多行，中间还可能夹着 Author、Tutor 行）。"""
        j, found = prev_content(i), []
        while j is not None and len(found) < (3 if english else 1):
            b2, f2 = blocks[j], feats[j]
            if b2.kind != "p" or b2.role not in ("cover", "cover_info", "body", "decl_body", "other") \
                    or crosses_break(j, i):
                break
            if english and EN_META.match(f2.text) or not english and ZH_META.match(f2.n) \
                    and re.search(r"[:：]", f2.n) and len(f2.n) <= 40:
                # 同一页上、题目和“摘要”之间的“学生：×× 指导教师：××”行
                b2.role, b2.why = "other", "⚠META"
                j = prev_content(j)
                continue
            ok = bool(f2.n) and f2.n[-1] not in "。；;，,：:" and not date_line(f2.n)
            if english:
                ok = ok and len(f2.n) <= 250 and bool(_ASCII_LINE.match(f2.text.strip())) and not EN_KW.match(f2.n)
            else:
                ok = ok and len(f2.n) <= 60 and not re.search(r"[:：]|日期|签名", f2.n)
            if not ok:
                break
            found.append(j)
            j = prev_content(j)
        if english:
            for j in found:
                blocks[j].role, blocks[j].why = "en_title", "“Abstract”上方的英文段落"
            return
        if found:
            j = found[0]
            if feats[j].n.startswith("—"):
                blocks[j].role, blocks[j].why = "zh_subtitle", "“摘要”前以破折号开头"
                pk = prev_content(j)
                if pk is not None and blocks[pk].kind == "p" and len(feats[pk].n) <= 60 and not crosses_break(pk, j):
                    blocks[pk].role, blocks[pk].why = "zh_title", "副标题上一行"
            else:
                blocks[j].role, blocks[j].why = "zh_title", "“摘要”上方的短段落"

    zt = xf.ZoneTracker()
    zone, h1_count = "cover", 0
    titled = set()   # 已经找到题目的摘要标题下标

    def last_heading(kind):
        """往回找到本摘要的标题（中间只允许题目、元信息行）。"""
        j = prev_content(i_cur)
        while j is not None and blocks[j].role in ("zh_title", "en_title", "other"):
            j = prev_content(j)
        if j is not None and blocks[j].role == kind:
            return j
        return None

    def classify(i, b, f):
        nonlocal h1_count
        n = f.n
        c = core(n)
        pj, nj = prev_content(i), next_content(i)

        if zone == "toc" and f.tocish:
            return "toc", "目录条目"
        if f.plain_code and zone in ("body", "appendix"):
            return "code", "像程序代码（原稿用的是正文字体）"
        if f.code:
            return "code", "代码段落"
        # —— 各部分的标志性标题 ——
        if zone in ("cover", "decl") and "独创性" in n and "声明" in n and len(n) <= 40:
            if pj is not None and re.fullmatch(r"西安财经大学(?:本科)?(?:毕业(?:论文|设计)(?:[（(]设计[)）])?)?", feats[pj].n) \
                    and not (feats[i].brk_before or feats[pj].brk_after) and not n.startswith("西安财经大学"):
                blocks[pj].role, blocks[pj].why = "decl_title", "声明标题首行"
            return "decl_title", "含“独创性…声明”"
        # 别的学校的声明页（“声明”“原创性声明”等）可能放在参考文献后面，认出来以便挪到封面之后
        if re.fullmatch(r"[一-鿿]{0,12}(?:声明|承诺书?)", c) and (f.center or f.heading_look or f.level) \
                and nj is not None and "本人" in feats[nj].n and zone != "decl":
            return "decl_title", "声明页标题"
        heading_like = h1_count == 0 or f.level or f.heading_look
        if ZH_ABS.match(c) and len(n) <= 8 and heading_like:
            title_above(i, english=False)
            return "zh_abs_heading", "“摘要”"
        if INLINE_ZH.match(f.text) and len(n) > 8:
            if zone == "zh_abs" and last_heading("zh_abs_heading") is not None:
                return "body", "STRIP_ZH"
            if h1_count == 0:
                title_above(i, english=False)
                return "zh_abs_heading", "SPLIT_ZH"
        if EN_ABS.match(c) and heading_like:
            title_above(i, english=True)
            return "en_abs_heading", "“Abstract”"
        if INLINE_EN.match(f.text) and len(n) > 10:
            if zone == "en_abs" and last_heading("en_abs_heading") is not None:
                return "body", "STRIP_EN"
            if h1_count == 0 or zone in ("zh_abs", "refs", "ack", "appendix"):
                title_above(i, english=True)
                return "en_abs_heading", "SPLIT_EN"
        if c in ("目录", "目次") and (zone in _PRE_BODY_ZONES or h1_count == 0):
            return "toc_heading", "“目录”"
        if c in ("参考文献", "主要参考文献", "参考资料", "参考书目", "文献") and (c == "参考文献" or f.center or f.level or f.heading_look) \
                or c.lower() in ("references", "reference", "bibliography", "workscited", "worksconsulted") and h1_count \
                and (f.center or f.level or f.heading_look):
            return "ref_heading", "“参考文献”"
        m = APPX.match(f.text)
        if m and (zone not in ("cover", "decl", "toc") or zone == "decl" and h1_count):
            label, rest = m.group(1), m.group(2)
            if not rest and (len(n) <= 8 or m.en and len(n) <= 10):
                return "appendix_heading", "“附录”"
            # “附录1”下一行不带编号的“附录××”（如模板占位字“附录标题”）是这个附录的标题，不是新的附录
            title_line = not label and pj is not None and blocks[pj].role == "appendix_heading"
            # “附录1表1 …”“附录1图2 …”是附录里的图表题（规范：附录图表编号前加“附录1”），不是附录标题
            look = f.level or f.heading_look or zone in ("refs", "appendix", "ack") or f.brk_before
            if rest and len(norm(rest)) <= 30 and rest[-1] not in END_PUNCT and (label or f.level or f.heading_look) \
                    and (look or re.match(r"^\s*附\s*录\s*[0-9A-Za-z%s]{1,3}[\s　:：、.．]" % CN_NUM, f.text)) \
                    and not (_APPX_SENTENCE.match(rest) and not f.level) and not (m.en and rest.endswith(".")) \
                    and not title_line and not re.match(r"^[-－]?\s*续?[图表]\s*\d", rest):
                return "appendix_heading", "SPLIT_APPX"
        if c in ("致谢", "谢辞", "致谢词", "鸣谢", "后记") and (zone not in ("cover", "decl", "toc") or zone == "decl" and h1_count):
            return "ack_heading", "“致谢”"
        # 英语专业的论文写成“Acknowledgements”：和“References”一样，正文之后居中或套标题样式的才算
        if re.fullmatch(r"acknowledge?ments?", c.lower().replace(" ", "")) and h1_count and (f.center or f.level or f.heading_look):
            return "ack_heading", "“致谢”（Acknowledgements）"

        # —— 前置部分 ——
        if zone == "cover" and has_front:
            if re.match(r"^(?:论文)?题目[:：]", n):
                return "cover_title", "封面题目行"
            if re.match(r"^(?:学生姓名|姓名|学号|专业|班级|专业班级|指导教师|指导老师|学院|院系)[:：]", n):
                return "cover_info", "封面信息行"
            return "cover", ""
        if zone == "decl":
            if len(re.sub(r"[_＿]", "", n)) <= 30 and re.search(r"签名|专业[:：]|学号[:：]|年.{0,6}月.{0,6}日|日期", n):
                return "decl_sign", "签名/日期行"
            return "decl_body", ""
        if zone == "zh_abs":
            if ZH_KW.match(f.text):
                return "zh_keywords", "以“关键词”开头"
            if EN_KW.match(f.text):
                return "en_keywords", "以“Key words”开头"
            h = last_heading("zh_abs_heading")
            # 题目一般比专业名长（“软件工程”这类短行是专业，不是题目）
            if h is not None and short_line(f, 60) and len(n) > 8 and not ZH_META.search(n):
                if h not in titled and not any(x.role == "zh_title" for x in blocks[max(0, h - 4):h]):
                    titled.add(h)
                    return "zh_title", "MOVE_UP"
            if h is not None and short_line(f, 40) and (ZH_META.search(n) or len(n) <= 12):
                return "other", "⚠META"
        if zone == "en_abs":
            if EN_KW.match(f.text):
                return "en_keywords", "以“Key words”开头"
            if EN_META.match(f.text):
                return "other", "⚠META"
            h = last_heading("en_abs_heading")
            if h is not None and short_line(f, 250) and _ASCII_LINE.match(f.text.strip()):
                if h not in titled and len(f.text.split()) >= 4 \
                        and not any(x.role == "en_title" for x in blocks[max(0, h - 6):h]):
                    titled.add(h)
                    return "en_title", "MOVE_UP"
                if len(n) <= 60:
                    return "other", "⚠META"
        if zone == "refs":
            numbered = any(x.role == "ref_item" and xf.REF_NUM.match(x.text) for x in blocks[:i])
            has_no = xf.REF_NUM.match(f.text) or b.el.find(W("pPr") + "/" + W("numPr")) is not None
            if REF_GROUP.match(n) and not REF_TYPE.search(f.text):
                return "other", "⚠REFHEAD"
            # 一条文献写成两段：网址另起一行，或上一段还没写完（没有句号，也没有类型标志）
            if not has_no and pj is not None and blocks[pj].role == "ref_item" and (
                    re.match(r"^(?:https?[:：]|www\.|doi[:：]?\s*10\.|10\.\d{4})", n, re.I) or numbered and not REF_TYPE.search(f.text)
                    and re.search(r"[,，:：(（/-]$|[A-Za-z\u4e00-\u9fff]$", feats[pj].n) and not re.match(r"^[（(｛{【]", n)
                    and re.match(r"^[\d(（,，:：A-Za-z\u4e00-\u9fff]", n) and not REF_TYPE.search(feats[pj].text)):
                return "ref_item", "MERGE_REF"
            # 单列在最后、没有编号的法律法规、判决书：也是参考文献，接着编号
            if not has_no and _LAW_ITEM.match(n):
                return "ref_item", "法律法规、判决书（原稿没有序号）"
            # 文献列表里夹着的说明文字（括号括起来的提示，或别的条目都有序号、它没有序号也没有 [J][M] 等类型标志）
            if not xf.REF_NUM.match(f.text) and not REF_TYPE.search(f.text) and (
                    re.match(r"^[（(｛{【]", n) or any(x.role == "ref_item" and xf.REF_NUM.match(x.text)
                                                     for x in blocks[:i])):
                return "other", "⚠REFNOTE"
            return "ref_item", ""

        # —— 正文、附录、致谢 ——
        if f.math and (b.el.find(".//" + qn("m:oMathPara")) is not None
                       or re.fullmatch(r"[（(]?[\d\.\-—]*[)）]?", n) or xf.EQ_ONLY_LABEL.match(f.text)):
            return "equation", "独立公式"
        if not f.img and xf.EQ_NUM.match(f.text.strip()):
            return "equation", "行末带编号的公式"
        # 单独居中的一行“应收账款周转率 = 营业收入 ÷ 应收账款平均余额”：没写编号的文字公式（规范：公式另起一行居中）。
        # 当正文排会改成首行缩进、两端对齐；按公式排，编号栏留空，报告提示补编号。
        # 等号右边只是一个数的（“K=3”“学习率=0.01”）是参数；紧挨着图、表的是子图题“（a）K=3”、表注“N=312”，都不算
        param = re.fullmatch(r"[^=＝]+[=＝][-−]?\d[\d.,]*(?:[%％‰]|[一-鿿]{1,2})?[)）]?", n)
        beside = any(blocks[j].kind == "tbl" and not xf.is_equation_table(blocks[j].el) or blocks[j].role in ("figure", "fig_caption", "tbl_caption")
                     for j in (pj, nj) if j is not None)
        if not f.img and not f.math and f.center and not f.level and zone in ("body", "appendix") and len(n) <= 80 and not param and not beside \
                and re.search(r"[^\s=＝]\s*[=＝]\s*[^\s=＝]", f.text) and n[-1] not in END_PUNCT + "：:，," \
                and not xf.CAPTION_RE.match(f.text) and not re.search(r"[。；;！？，：]", n):
            return "equation", "⚠ 单独居中、带等号的一行：按没写编号的文字公式排"
        if f.img and len(n) <= 6 and not (f.level and n):
            return "figure", "图片"
        if pj is not None and blocks[pj].role == "figure" and re.match(r"^[(（][a-zA-Z\d][)）]", n) and len(n) <= 40:
            return "fig_caption", "子图题"
        m = xf.CAPTION_RE.match(f.text)
        bare = m and len(n) == len(norm(m.group(0))) and (          # 只有“图2”、没有题名：挨着图表的也是图表题
            m.group(2) == "图" and pj is not None and blocks[pj].role == "figure"
            or m.group(2) == "表" and nj is not None and (blocks[nj].kind == "tbl" or len(feats[nj].n) <= 20
                                                         and (k := next_content(nj)) is not None and blocks[k].kind == "tbl"))
        if m and (len(n) > len(norm(m.group(0))) or m.group(1) or bare):   # “续表3”可以没有题名
            short_cap = len(n) <= 60 and n[-1] not in "。；;"
            if m.group(2) == "图":
                k = pj   # 往回越过子图题、图注，找到图
                while k is not None and (blocks[k].why == "子图题" or blocks[k].role == "tbl_note"):
                    k = prev_content(k)
                if k is not None and blocks[k].role == "figure" and len(n) <= 200:
                    return "fig_caption", "紧跟图片"
                if pj is not None and blocks[pj].kind == "tbl" and short_cap:
                    return "fig_caption", "紧跟（代码）表格"
                if short_cap and nj is not None and feats[nj].img and len(feats[nj].n) <= 6:
                    return "fig_caption", "⚠ 图题在图上方（规范要求在图下方）"
                if short_cap and (f.capstyle or f.center):
                    return "fig_caption", "题注样式/居中"
            elif short_cap:
                nk = nj
                if nk is not None and blocks[nk].kind == "p" and len(feats[nk].n) <= 20:
                    nk = next_content(nk)
                if nk is not None and blocks[nk].kind == "tbl":
                    return "tbl_caption", "下方是表格"
                k = pj                             # 往回越过表注，找到表格
                while k is not None and blocks[k].role == "tbl_note":
                    k = prev_content(k)
                if k is not None and blocks[k].role == "tbl":
                    return "tbl_caption", "⚠ 表题在表下方（规范要求在表上方）"
                if f.capstyle or f.center:
                    return "tbl_caption", "题注样式/居中"
        if pj is not None and (blocks[pj].role == "tbl_caption" or blocks[pj].why.startswith("⚠ 表注在表上方")) and nj is not None \
                and blocks[nj].kind == "tbl" and len(n) <= 20 and not NOTE_RE.match(n):
            return "tbl_unit", "表题与表格之间的短行"
        if pj is not None and blocks[pj].role in ("tbl_caption", "tbl_unit") and NOTE_RE.match(n) and nj is not None and (
                blocks[nj].kind == "tbl" or (k := next_content(nj)) is not None and blocks[k].kind == "tbl" and len(feats[nj].n) <= 20):
            return "tbl_note", "⚠ 表注在表上方（规范要求附注于表下）"
        # 表格下面紧跟着的“N=426”：样本量，是表注（规范：表中需要说明的事项以表注附注于表下）
        if pj is not None and blocks[pj].kind == "tbl" and blocks[pj].role == "tbl" and re.fullmatch(r"[(（]?[Nn]\s*[=＝]\s*\d[\d,，]*[)）]?[。.]?", n):
            return "tbl_note", "表格下方的样本量"
        # 表格下面紧跟着的小号字短段落，是没写“说明：”的表注
        if pj is not None and blocks[pj].kind == "tbl" and blocks[pj].role == "tbl" and f.size is not None and f.size <= 9 and len(n) <= 200 \
                and not f.img and not f.math:
            return "tbl_note", "表格下方的小号字"
        if pj is not None and (blocks[pj].kind == "tbl" and not xf.is_equation_table(blocks[pj].el)   # 公式下面的“注：”是正文
                               or blocks[pj].role in ("tbl_note", "figure", "fig_caption")
                               or blocks[pj].why.startswith("⚠ 表题")) and NOTE_RE.match(n):
            return "tbl_note", "图表下方的注/来源"
        if pj is not None and (blocks[pj].role in ("tbl", "tbl_note")) and len(n) <= 120 and NOTE_MORE.match(n) and (
                blocks[pj].role == "tbl_note" or n[0] in "*＊†‡" or (f.size or 12) < 12
                or len(n) <= 40 and not re.search(r"[图表]\d|下文|本文|采用|可见|可以看出|结果", n)):       # 表格下面的正文“标准误的计算采用……”不算
            return "tbl_note", "表注的续行"
        if zone == "appendix":
            # 标题里带年份的（“H公司2024年存货分类”）也是标题，整行只是日期的才不算
            if pj is not None and blocks[pj].role == "appendix_heading" and blocks[pj].why != "SPLIT_APPX" and (f.style == "附录题目" or short_line(f, 30) or (
                    len(n) <= 30 and n[-1] not in END_PUNCT and re.search(r"[一-鿿]{2}", n) and nj is not None
                    and not date_line(n) and not re.match(r"^(?:[（(]?[%s\d]+[)）、\.．]|[①-⑳])" % CN_NUM, n))):
                return "appendix_title", "“附录”下一行的短标题"
            if f.style == "附录小标题" or short_line(f, 40) and (f.level or (f.heading_look and re.match(r"^[A-Z\d一二三四五六七八九十]+[\.．、]", n))):
                return "app_sub", "附录内的小标题"
            return "body", ""
        if zone == "ack":
            return "body", ""
        lv, why = f.level, "标题样式/大纲级别"
        if lv is None or lv > 3:
            lv, why = (None, "") if lv else (_pattern_level(f, scheme, h1_count), "编号形式像标题")
        # “1．1 研究背景。”：标题末尾多打了句号。不认作标题的话，后面的“1.2”会被重新编成“1.1”，编号就错了
        m = re.match(r"^((\d{1,2})[\.．]\d{1,2}(?:[\.．]\d{1,2})?)(?![\d%％倍亿]|万元)", n) if not lv and zone == "body" else None
        if m and n[-1] in "。.．" and len(n) <= 31 and not re.search(r"[。；;，,：:！？!?]", n[:-1]) and int(m.group(2)) == h1_count \
                and number_fits(i, tuple(int(x) for x in re.split(r"[\.．]", m.group(1))), f.heading_look):
            g = copy.copy(f)
            g.n, g.text = n[:-1], f.text.rstrip()[:-1]
            lv = _pattern_level(g, scheme, h1_count)
            if lv in (2, 3):
                return "h%d" % lv, "⚠ 标题末尾有句号：按标题排，句号原样保留，请确认要不要删掉"
            lv = None
        if not lv and zone == "body" and scheme == "cn_sec" and len(n) <= 40 and n[-1] not in END_PUNCT \
                and re.match(r"^[（(][%s]+[)）]" % CN_NUM, n):
            return "body", "第四级标题：规范用常规小四号宋体，按正文排"
        if lv and (zone != "cover" or lv == 1):
            if lv == 1:
                h1_count += 1
            return "h%d" % lv, why
        return ("cover", "") if zone == "cover" else ("body", "")

    def short_line(f, limit):
        return bool(f.n) and len(f.n) <= limit and f.n[-1] not in END_PUNCT and (f.center or f.level is not None) \
            and not DATE_LIKE.search(f.n)

    i_cur = 0
    for i, b in enumerate(blocks):
        i_cur = i
        f = feats[i]
        if i in forced:
            role, why = forced[i], "人工指定"
            if role == "h1":
                h1_count += 1
        elif b.role == "toc" or i in toc_span:
            role, why = "toc", b.why or "目录域"
        elif b.kind == "tbl":
            role, why = "fig_tbl" if b.role == "fig_tbl" else "tbl", ""
        elif b.kind == "other":
            role, why = "other", ""
        elif f.blank:
            role, why = "blank", ""
        elif not f.n and not f.img and not f.math:
            role, why = "other", "无文字（含域、文本框或对象）"
        else:
            role, why = classify(i, b, f)
        b.role, b.why = role, why
        zone = zt.feed(role)
    for i, b in enumerate(blocks):         # 代码中间的空行跟着代码走
        if b.role == "blank" and i and blocks[i - 1].role == "code" and not feats[i].brk_before and not feats[i].brk_after:
            nj = next_content(i)
            if nj is not None and blocks[nj].role == "code":
                b.role = "code"
    xf.compute_zones(blocks)
    cover_title_without_label(blocks, forced)
    return blocks


_PRE_BODY_ZONES = ("cover", "decl", "zh_abs", "en_abs", "toc")
_COLLAPSE = {"body", "ref_item", "toc", "cover", "decl_body", "other", "code"}
_WHY_TEXT = {"STRIP_ZH": "去掉段首“摘要”标签", "STRIP_EN": "去掉段首“Abstract”标签",
             "SPLIT_ZH": "段首“摘要”标签拆成单独的标题", "SPLIT_EN": "段首“Abstract”标签拆成单独的标题",
             "SPLIT_APPX": "“附录X 标题”拆成两行", "MOVE_UP": "题目移到摘要标题上方",
             "⚠META": "⚠ 规范中没有这一行，原样保留",
             "⚠REFNOTE": "⚠ 不像参考文献条目（无序号、无文献类型标志），原样保留",
             "⚠REFHEAD": "⚠ 参考文献里的分组小标题，不编号（重排条目时去掉）", "MERGE_REF": "上一条文献的后半段，并回去"}


_HEADINGISH = re.compile(r"^(?:第[%s\d]+[章节]|[%s]+、|[（(][%s]+[)）]|\d{1,2}(?:[\.．]\d{1,2}){0,2}[\.．、]?(?![\d)）])|\d{1,2}[\.．、](?=(?:1[89]|20)\d\d年|\d{1,2}世纪))\s*\S"
                        % (CN_NUM, CN_NUM, CN_NUM))


def _headingish(b):
    """被判成正文/封面、但长得像标题（短、无句末标点、带章节编号）的段落：outline 里单独列出并提示。"""
    if b.kind != "p" or b.role not in ("body", "cover"):
        return False
    n = norm(b.text)
    return 0 < len(n) <= 30 and n[-1] not in END_PUNCT and bool(_HEADINGISH.match(n)) and not DATE_LIKE.search(n)


def outline(blocks):
    """打印识别结果：标题、图表题等逐条列出，连续的正文段落折叠成一行（长得像标题的行不折叠）。"""
    lines = ["编号    分区      角色              内容（依据）"]
    i = 0
    while i < len(blocks):
        b = blocks[i]
        if b.role == "blank":
            i += 1
            continue
        j = i
        suspicious = b.zone == "body" and _headingish(b)
        if b.role in _COLLAPSE and not b.why.startswith(("STRIP", "⚠")) and not suspicious:
            while j + 1 < len(blocks) and blocks[j + 1].role in (b.role, "blank") and blocks[j + 1].zone == b.zone \
                    and not blocks[j + 1].why.startswith(("STRIP", "⚠")) \
                    and not (blocks[j + 1].zone == "body" and _headingish(blocks[j + 1])):
                j += 1
            while blocks[j].role == "blank":
                j -= 1
        cnt = sum(1 for x in blocks[i:j + 1] if x.role == b.role)
        idx = f"{i}" if j == i else f"{i}-{j}"
        text = norm(b.text)[:34] if b.kind != "tbl" else "[表格] " + norm(b.text)[:24]
        extra = f" ×{cnt}" if cnt > 1 else ""
        why = _WHY_TEXT.get(b.why, b.why)
        if suspicious and not why:
            why = "⚠ 像标题（短、带编号）却判成了正文：是标题就用 --set 改成 h1/h2/h3"
        why = f"  ← {why}" if why else ""
        lines.append(f"{idx:<8}{b.zone:<10}{b.role + extra:<18}{text}{why}")
        i = j + 1
    return "\n".join(lines)


# ───────────────────────── 结构调整（识别之后、套格式之前） ─────────────────────────

def _new_para_before(blocks, idx, text, role, zone):
    p = OxmlElement("w:p")
    p.append(xf.make_run(text))
    blocks[idx].el.addprevious(p)
    nb = xf.Block(p, "p", role)
    nb.zone = zone
    blocks.insert(idx, nb)
    return nb


def restructure(doc, blocks, rep):
    # 1) 段首的“摘要：”“【Abstract】”标签：有单独标题的去掉标签，没有的拆出标题
    for b in list(blocks):
        if b.why in ("STRIP_ZH", "STRIP_EN", "SPLIT_ZH", "SPLIT_EN"):
            rx = INLINE_ZH if b.why.endswith("ZH") else INLINE_EN
            m = rx.match(xf.para_text(b.el))
            if m:
                xf.strip_leading(b.el, m.end())
            if b.why.startswith("SPLIT"):
                zh = b.why.endswith("ZH")
                _new_para_before(blocks, blocks.index(b), "摘要" if zh else "Abstract",
                                 "zh_abs_heading" if zh else "en_abs_heading", b.zone)
                rep.count("段首的“摘要：/Abstract:”标签拆成单独的标题行")
            else:
                rep.count("去掉摘要正文段首重复的“摘要/Abstract”标签")
            b.role, b.why = "body", ""
        elif b.why == "SPLIT_APPX":
            m = APPX.match(xf.para_text(b.el))
            head = "附录" + m.group(1)
            xf.strip_leading(b.el, m.start(2))
            _new_para_before(blocks, blocks.index(b), head, "appendix_heading", b.zone)
            b.role, b.why = "appendix_title", "从“附录”行拆出的标题"
            rep.count("“附录X 标题”拆成“附录X”和下一行的附录标题")
    for b in [x for x in blocks if x.why == "MERGE_REF"]:
        prev = next((x for x in reversed(blocks[:blocks.index(b)]) if x.role == "ref_item"), None)
        if prev is None:
            continue
        a, z = xf.para_text(prev.el), xf.para_text(b.el)
        xf.strip_leading(b.el, len(z) - len(z.lstrip()))
        if re.search(r"[A-Za-z0-9.,:]$", a) and re.match(r"[A-Za-z0-9]", z.lstrip()) and not re.search(r"[\u4e00-\u9fff]", a):
            prev.el.append(xf.make_run(" "))
        for c in [c for c in b.el if c.tag != W("pPr")]:
            prev.el.append(c)
        b.el.getparent().remove(b.el)
        blocks.remove(b)
        rep.count("分成两段写的参考文献并回一条")
    # 2) 写在“摘要/Abstract”下方的题目移到上方
    for b in [x for x in blocks if x.why == "MOVE_UP"]:
        i = blocks.index(b)
        kind = "zh_abs_heading" if b.role == "zh_title" else "en_abs_heading"
        h = next((k for k in range(i - 1, -1, -1) if blocks[k].role == kind), None)
        if h is None:
            continue
        blocks[h].el.addprevious(b.el)
        blocks.insert(h, blocks.pop(i))
        b.why = "从摘要标题下方移上来"
        rep.count("论文题目移到“摘要/Abstract”标题上方")
    for b in [x for x in blocks if x.role == "zh_title" and x.kind == "p" and not xf.has_field(x.el)]:
        m = cover.INLINE_SUB.match(xf.para_text(b.el).strip())
        if m:
            xf.set_para_text(b.el, m.group(1))
            i = blocks.index(b) + 1
            p = OxmlElement("w:p")
            p.append(xf.make_run(m.group(2)))
            b.el.addnext(p)
            nb = xf.Block(p, "p", "zh_subtitle")
            nb.zone = b.zone
            blocks.insert(i, nb)
            rep.count("和论文题目写在同一行的副标题（“——以……为例”）另起一行")
    # 3) 中文摘要页没有题目：从封面取
    xf.compute_zones(blocks)
    for i, b in enumerate(blocks):
        if b.role != "zh_abs_heading":
            continue
        if any(x.role in ("zh_title", "zh_subtitle") and x.zone == "zh_abs" for x in blocks[max(0, i - 5):i]):
            continue
        cov = "".join(xf.para_text(x.el).strip() for x in blocks if x.role == "cover_title" and x.kind == "p")
        t = re.sub(r"^\s*(?:论文)?题\s*目\s*[:：]\s*", "", cov).strip()
        sub = next((xf.SUBTITLE.sub("——", x.text, 1) for x in blocks
                    if x.zone == "cover" and x.role == "cover" and xf.SUBTITLE.match(x.text)), None)
        if len(norm(t)) < 4:               # 封面是表格：按封面的读法取题目、副标题
            meta = cover.parse([x for x in blocks if x.zone == "cover"])[0] or {}
            t, sub = meta.get("title") or "", "——" + meta["subtitle"] if meta.get("subtitle") else sub
        if not sub and (m := cover.INLINE_SUB.match(t)):   # 封面上题目和“——以……为例”写在一行：摘要页上分两行
            t, sub = m.group(1), m.group(2)
        if len(norm(t)) >= 4:
            if sub:
                _new_para_before(blocks, i, sub, "zh_subtitle", "zh_abs")
            _new_para_before(blocks, i, t, "zh_title", "zh_abs")
            rep.count("中文摘要页补上论文题目（取自封面）")
        else:
            rep.warn("中文摘要页上方缺少论文题目（规范：三号黑体加粗居中），请补上")
        break
    for i, b in enumerate(blocks):
        if b.role == "en_abs_heading" and not any(x.role == "en_title" for x in blocks[max(0, i - 6):i]):
            rep.warn("英文摘要页上方缺少英文题目（规范：三号 Times New Roman 加粗居中），请补上")
            break
    metas = [norm(b.text)[:16] for b in blocks if b.why == "⚠META"]
    if metas:
        rep.warn(f"摘要页上有规范里没有的行（如“{metas[0]}”，共 {len(metas)} 行，可能是作者/导师/专业信息），"
                 "已原样保留，西财格式不需要的话请删除")
    notes = [norm(b.text)[:16] for b in blocks if b.why == "⚠REFNOTE"]
    if notes:
        rep.warn(f"参考文献列表里有 {len(notes)} 段不像文献条目（如“{notes[0]}”），没有编号、保持原样；"
                 "如果其实是文献，请补上序号或用 --set 编号=ref_item 指定")
    groups = [norm(b.text)[:12] for b in blocks if b.why == "⚠REFHEAD"]
    if groups:
        rep.warn(f"参考文献里有分组小标题（{'、'.join(groups[:4])}），没有编号。规范要求文献按正文引用的先后连续编号，不分组")
    return reorder_parts(doc, blocks, rep)


_RANK = {"cover": 0, "decl": 1, "zh_abs": 2, "en_abs": 3, "toc": 4, "body": 5, "refs": 6, "appendix": 7, "ack": 8}
_ZNAME = {"cover": "封面", "decl": "声明", "zh_abs": "中文摘要", "en_abs": "英文摘要", "toc": "目录", "body": "正文",
          "refs": "参考文献", "appendix": "附录", "ack": "致谢"}


def reorder_parts(doc, blocks, rep):
    """按装订顺序排列各部分：封面、声明、中文摘要、英文摘要、目录、正文、参考文献、附录、致谢。"""
    xf.compute_zones(blocks)
    runs = []
    for b in blocks:
        if runs and runs[-1][0] == b.zone:
            runs[-1][1].append(b)
        else:
            runs.append((b.zone, [b]))
    zones = [z for z, _ in runs]
    order = sorted(range(len(runs)), key=lambda k: (_RANK[runs[k][0]], k))
    if order == list(range(len(runs))):
        return blocks
    if len(set(zones)) != len(zones):   # 某个部分被拆成了几段：多半是识别有误，不敢乱动
        rep.warn("各部分的先后顺序不符合装订顺序（封面→声明→中文摘要→英文摘要→目录→正文→参考文献→附录→致谢），"
                 "且结构较乱，未自动调整，请人工检查")
        return blocks
    anchor = doc.element.body.find(W("sectPr"))
    new = []
    for k in order:
        for b in runs[k][1]:
            if anchor is not None:
                anchor.addprevious(b.el)
            else:
                doc.element.body.append(b.el)
            new.append(b)
    before = " → ".join(_ZNAME[z] for z in zones if z != "cover")
    after = " → ".join(_ZNAME[runs[k][0]] for k in order if runs[k][0] != "cover")
    rep.count(f"按装订顺序调整了各部分的位置（原：{before}；现：{after}）")
    return new


def add_declaration(blocks, rep):
    """原稿没有独创性声明页时，按学校模板补在封面之后（签名、专业、学号、日期留给本人）。
    原稿放的是别处的“诚信承诺书”“原创性声明”时，换成学校规定的声明（规范：声明页“具体样式见模版”），已填的签名信息照搬。"""
    xf.compute_zones(blocks)
    keep = {}
    if any(b.role == "decl_title" for b in blocks):
        old = [b for b in blocks if b.zone == "decl"]
        text = norm("".join(b.text for b in old))
        if "独创性" in norm("".join(b.text for b in old if b.role == "decl_title")) or len(text) > 1500 \
                or any(b.kind == "other" or b.kind == "p" and (xf.has_picture(b.el) or b.el.find(".//" + W("sectPr")) is not None
                                                             and norm(b.text)) for b in old):
            return blocks
        title = norm(next(b.text for b in old if b.role == "decl_title"))
        for b in old:
            for ln in xf.para_lines(b.el) if b.kind == "p" else [b.text]:
                m = _SIGN_LABEL.match(ln)
                if m and not _SIGN_SPLIT.search(ln[m.end():]):
                    keep.setdefault(_sign_key(m.group(1)), _sign_value(_sign_key(m.group(1)), ln[m.end():]))
        for b in old:                      # 分节符留给后面的空段，其余整块去掉
            if b.kind == "p" and b.el.find(".//" + W("sectPr")) is not None:
                xf.set_para_text(b.el, "")
                b.role = "blank"
            else:
                b.el.getparent().remove(b.el)
        blocks = [b for b in blocks if b.zone != "decl" or b.el.getparent() is not None]
        xf.compute_zones(blocks)
        rep.warn(f"原稿的声明页是“{title[:20]}”，不是学校规定的声明：已换成《独创性及知识产权声明》（按学校模板），"
                 "需本人亲笔签名、填写日期")
    lines = [("decl_title", "西安财经大学"), ("decl_title", "本科毕业论文（设计）独创性及知识产权声明")]
    lines += [("decl_body", t) for t in xf.DECLARATION] + [("blank", "")] * 5
    lines += [("decl_sign", t) for t in xf.decl_sign_lines(keep.get("major", ""), keep.get("sid", ""),
                                                           keep.get("sign", ""), keep.get("date", ""))]   # 没填的留给本人
    had = any("声明页是" in w for w in rep.warnings)
    k = next((i for i, b in enumerate(blocks) if b.zone != "cover"), len(blocks))
    anchor = blocks[k].el if k < len(blocks) else blocks[-1].el.getparent().find(W("sectPr"))
    new = []
    for role, t in lines:
        p = xf.new_para(xf.make_run(t)) if t else xf.new_para()
        anchor.addprevious(p)
        if role == "decl_sign":
            xf.decl_sign_layout(p)
        new.append(xf.Block(p, "p", role))
    if not had:
        rep.warn("原稿没有独创性及知识产权声明页，已按学校模板补在封面之后：需本人亲笔签名、填写日期")
    return blocks[:k] + new + blocks[k:]


_SIGN_LABEL = re.compile(r"^[\s　]*(毕业论文签名|论文作者签名|作者签名|学生签名|本人签名|签[\s　]*名|专[\s　]*业|学[\s　]*号|"
                         r"日[\s　]*期)[\s　]*[:：]")
_SIGN_SPLIT = re.compile(r"(?:毕业论文|论文作者|作者|学生|本人)?签[\s　]*名[\s　]*[:：]|(?<![\u4e00-\u9fff])(?:专[\s　]*业|学[\s　]*号|日[\s　]*期)[\s　]*[:：]")
_SIGN_DATE = re.compile(r"[\s　Xx\d]*年[\s　Xx\d]*月[\s　Xx\d]*日[\s　]*")
# 学校模板里的占位文字（“专业：专业”“X年X月X日”）：当作没填
_SIGN_PLACEHOLDER = re.compile(r"^(?:姓名|签名|专业|学号|姓名内容|专业内容|学号内容|[Xx×_＿\-—]*)$")


def _sign_key(label):
    label = norm(label)
    return "sign" if "签" in label else "major" if label == "专业" else "sid" if label == "学号" else "date"


def _sign_value(key, v):
    n = norm(v)
    if key == "date":
        n = cover.arabic_date(n)
        if not re.search(r"\d", n):
            return ""
        m = re.fullmatch(r"(\d{4})年(\d{0,2})月(\d{0,2})日?", n)
        return f"{m.group(1)}年{m.group(2) or '　　'}月{m.group(3) or '　　'}日" if m else n
    return "" if _SIGN_PLACEHOLDER.match(n) else v.strip(" \t　")


def normalize_decl_sign(blocks, rep):
    """声明页签名区统一成 2027 届封皮模板的文字（签名、专业、学号、日期四行，在页面右侧、左端对齐）。
    按项读：每项都认得出时才改（一行里写了几项的拆开，如“作者签名：　日期：”）；本人已经填的签名、专业、学号、日期照搬，
    模板占位字当空。有认不出的行时保持原样，并提示。"""
    heads = [b for b in blocks if b.role == "decl_title" and b.kind == "p" and norm(b.text)]
    if len(heads) == 2 and norm(heads[0].text + heads[1].text).replace("(", "（").replace(")", "）") \
            == "西安财经大学本科毕业论文（设计）独创性及知识产权声明" and norm(heads[0].text) != "西安财经大学":
        xf.set_para_text(heads[0].el, "西安财经大学")          # 标题折成两行的，按学校模板的折法
        xf.set_para_text(heads[1].el, "本科毕业论文（设计）独创性及知识产权声明")
    elif len(heads) == 1 and norm(heads[0].text).replace("(", "（").replace(")", "）") == "西安财经大学本科毕业论文（设计）独创性及知识产权声明":
        p = copy.deepcopy(heads[0].el)                        # 写成一行的，二号字放不下，折行的地方不对
        for x in (p, heads[0].el):                            # 用软回车折成两行的：拆成两段后软回车不留
            for br in [br for br in x.iter(W("br")) if br.get(W("type")) in (None, "textWrapping")]:
                br.getparent().remove(br)
        xf.set_para_text(heads[0].el, "本科毕业论文（设计）独创性及知识产权声明")
        xf.set_para_text(p, "西安财经大学")
        heads[0].el.addprevious(p)
        if heads[0].el.find(W("pPr")) is not None:
            xf._drop(heads[0].el.find(W("pPr")), "pageBreakBefore", "sectPr")
        for br in [br for br in heads[0].el.iter(W("br")) if br.get(W("type")) == "page"]:
            br.getparent().remove(br)
        nb = xf.Block(p, "p", "decl_title")
        nb.zone, nb.brk = heads[0].zone, heads[0].brk
        heads[0].brk = False
        blocks.insert(blocks.index(heads[0]), nb)
    signs = [b for b in blocks if b.role == "decl_sign"]
    if not signs:
        return
    got = {}
    def odd(t):
        rep.warn(f"声明页签名区有没认出来的内容“{norm(t)[:20]}”，没有改成学校模板的“签名、专业、学号、日期”四行，请人工核对")
    for b in signs:
        t = xf.para_text(b.el)
        if not norm(t):
            continue
        cuts = [m.start() for m in _SIGN_SPLIT.finditer(t)]
        if not cuts or norm(t[:cuts[0]]):
            cuts.insert(0, 0)
        for seg in [t[a:z] for a, z in zip(cuts, cuts[1:] + [len(t)])]:
            m = _SIGN_LABEL.match(seg)
            if m:
                key, v = _sign_key(m.group(1)), seg[m.end():]
            elif _SIGN_DATE.fullmatch(seg):
                key, v = "date", seg
            else:
                return odd(t)
            if key in got:
                return odd(t)
            got[key] = _sign_value(key, v)
    lines = xf.decl_sign_lines(got.get("major", ""), got.get("sid", ""), got.get("sign", ""), got.get("date", ""))
    same = [xf.para_text(b.el) for b in signs] == list(lines)
    for _ in range(len(lines) - len(signs)):      # 缺的行加在最前面：最后一行可能带着分节符、分页符，加在它后面就跑到下一页了
        p = xf.new_para(xf.make_run(""))
        signs[0].el.addprevious(p)
        nb = xf.Block(p, "p", "decl_sign")
        nb.brk, signs[0].brk = signs[0].brk, False
        blocks.insert(blocks.index(signs[0]), nb)
        signs.insert(0, nb)
    for b, t in zip(signs, lines):
        if not same:
            xf.set_para_text(b.el, t)
        xf.decl_sign_layout(b.el)
    if same:
        return
    for b in signs[len(lines):]:
        xf.set_para_text(b.el, "")
    rep.count("声明页签名区统一成学校封皮模板的写法（签名、专业、学号、日期四行，在页面右侧、左端对齐，已填的内容照搬）")


_EN_CAPTION = re.compile(r"^[\s　]*(Figure|Fig\.?|Table|Tab\.?)[\s　]*(\d+(?:[.\-－—–]\d+)?)(?!\d)[\s　.．:：、]*", re.I)
_CN_LABEL = re.compile(r"^[\s　]*(图表|表格)[\s　]*(\d+(?:[.\-－—–]\d+)?)(?!\d)")
_CN_CHAPTER = re.compile(r"([图表])([\s　]*)([一二三四五六七八九十]{1,3})([\s　]*[\-－—–.．][\s　]*\d+)")
_SEQ_NAME = re.compile(r"(\bSEQ\s+)\"?(?:Figure|Fig\.?|图表|图|Table|Tab\.?|表格|表)\"?(?=\s|$)", re.I)


def word_labels(doc, rep):
    """Word“插入题注”的默认标签：“图表 1”“表格 1”改成“图1”“表1”；标题编号是“第一章”时题注里的“图 一-1”改成“图 1-1”。
    正文里的引用一起改。"""
    ps = [p for p in doc.element.body.iter(xf.W("p")) if not any(a.tag == xf.W("txbxContent") for a in p.iterancestors())]
    known, n, chap = {}, 0, False

    def beside(el, step):
        while el is not None and el.tag == xf.W("p") and not norm(xf.para_text(el)) and not xf.has_picture(el):
            el = step(el)
        return el
    for p in ps:
        t = xf.para_text(p)
        if len(norm(t)) > 80 or not norm(t) or t.strip()[-1] in "。；;":
            continue
        m = _CN_CHAPTER.match(t.lstrip(" \t　"))
        if m:
            off = len(t) - len(t.lstrip(" \t　"))
            xf.replace_span(p, off + m.start(3), off + m.end(3), str(xf.cn_int(m.group(3))))
            chap = True
            n += 1
            continue
        m = _CN_LABEL.match(t)
        if not m:
            continue
        before, after = beside(p.getprevious(), lambda x: x.getprevious()), beside(p.getnext(), lambda x: x.getnext())
        table = after is not None and after.tag == xf.W("tbl")
        figure = before is not None and before.tag == xf.W("p") and xf.has_picture(before)
        if not (table or figure or xf.has_field(p)):
            continue
        kind = "表" if m.group(1) == "表格" or table and not figure else "图"
        xf.replace_span(p, 0, m.start(2), kind)
        _seq_name(p, kind)
        known[m.group(1), m.group(2)] = kind
        n += 1
    if not n:
        return
    for p in ps:
        t = xf.para_text(p)
        for m in reversed(list(re.finditer(r"(图表|表格)[\s　]*(\d+(?:[.\-－—–]\d+)?)(?![\d])", t))) if known else ():
            if (m.group(1), m.group(2)) in known:
                xf.replace_span(p, m.start(), m.start(2), known[m.group(1), m.group(2)])
        t = xf.para_text(p)
        for m in reversed(list(_CN_CHAPTER.finditer(t))) if chap else ():
            xf.replace_span(p, m.start(3), m.end(3), str(xf.cn_int(m.group(3))))
    rep.count("图表题的标签“图表 1”“表格 1”“图 一-1”改成“图1”“表1”的写法，正文里的引用同步改了", n)


def _seq_name(p, kind):
    """题注编号的域换成同一个序列名（SEQ 图 / SEQ 表），免得在 Word 里更新域时各编各的。"""
    for x in p.iter(xf.W("instrText")):
        x.text = _SEQ_NAME.sub(lambda m: m.group(1) + kind, x.text or "")
    for x in p.iter(xf.W("fldSimple")):
        x.set(xf.W("instr"), _SEQ_NAME.sub(lambda m: m.group(1) + kind, x.get(xf.W("instr"), "")))


_EN_LABEL = re.compile(r"(?<![A-Za-z])(Figure|Fig\.?|Table|Tab\.?)[\s　]*(\d+(?:[.\-－—–]\d+)?)(?![\d])", re.I)


def chinese_labels(doc, rep):
    """中文图表题写成“Figure 1 研究流程”“Table 1 变量定义”的，图序、表序改成“图1”“表1”（规范的写法），中文段落里的引用一起改。
    中英文对照的英文题注（没有汉字）不动。"""
    ps = [p for p in doc.element.body.iter(xf.W("p")) if not any(a.tag == xf.W("txbxContent") for a in p.iterancestors())]
    zh = lambda s: "图" if s.lower().startswith("f") else "表"
    n, known = 0, set()
    for p in ps:
        t = xf.para_text(p)
        m = _EN_CAPTION.match(t)
        # 题名是英文、旁边也没有中文题注的，同样改（“Fig. 2 Churn rate”→“图2 Churn rate”），题名请作者译
        zh_near = [q for q in (p.getprevious(), p.getnext()) if q is not None and q.tag == xf.W("p") and xf.CAPTION_RE.match(xf.para_text(q))]
        by_obj = any(q is not None and (q.tag == xf.W("tbl") or q.tag == xf.W("p") and xf.has_picture(q)) for q in (p.getprevious(), p.getnext()))
        if m and not re.search(r"[一-鿿]{2}", t[m.end():]):
            if zh_near or not by_obj or p.getparent() is not doc.element.body or not norm(t[m.end():]):
                continue
            rep.warn(f"图表题“{t.strip()[:30]}”是英文的：图序、表序已改成中文写法，题名请译成中文")
        if m and len(norm(t)) <= 120 and t.strip()[-1] not in "。；;":
            if xf.has_field(p):                 # 编号是域（Word 的“插入题注”）：只换前面的“Figure ”，编号留着
                xf.replace_span(p, 0, m.start(2), zh(m.group(1)))
                _seq_name(p, zh(m.group(1)))
            else:
                xf.replace_span(p, 0, m.end(), f"{zh(m.group(1))}{m.group(2)}　")
            known.add((zh(m.group(1)), m.group(2)))
            n += 1
    if not n:
        return
    for p in ps:
        t = xf.para_text(p)
        if re.search(r"[一-鿿]", t):
            for m in reversed(list(_EN_LABEL.finditer(t))):
                if (zh(m.group(1)), m.group(2)) not in known or re.match(r"\s*(?:of|in|from)\b", t[m.end():], re.I) \
                        or xf.others_label(t, m.start(), m.end(), rep):
                    continue                        # 本文没有这个图表，或说的是别人的论文（“Table 1 of Chen”）
                a, z = m.span()
                while a > 1 and t[a - 1] == " " and re.match(r"[一-鿿，。；：、（]", t[a - 2]):
                    a -= 1                          # “见 Figure 1 可知”→“见图1可知”
                while z + 1 < len(t) and t[z] == " " and re.match(r"[一-鿿，。；：、）]", t[z + 1]):
                    z += 1
                xf.replace_span(p, a, z, zh(m.group(1)) + m.group(2))
    rep.count("图表题的“Figure 1”“Table 1”改成“图1”“表1”，正文里的引用同步改了", n)


def relocate_captions(blocks, rep):
    """图题挪到图下方、表题挪到表上方（识别阶段用 ⚠ 标出了位置不对的题注）。"""
    for b in [x for x in blocks if x.why.startswith("⚠ 图题") or x.why.startswith("⚠ 表题")]:
        i = blocks.index(b)
        if b.role == "fig_caption":
            j = next((k for k in range(i + 1, len(blocks)) if blocks[k].role != "blank"), None)
            if j is None or blocks[j].role != "figure":
                continue
            blocks[j].el.addnext(b.el)
            blocks.insert(j, blocks.pop(i))
            rep.count("图题移到图的下方")
        elif b.role == "tbl_caption":
            j = next((k for k in range(i - 1, -1, -1) if blocks[k].role not in ("blank", "tbl_note")), None)
            if j is None or blocks[j].kind != "tbl":
                continue
            blocks[j].el.addprevious(b.el)
            blocks.insert(j, blocks.pop(i))
            rep.count("表题移到表的上方")
    for b in [x for x in blocks if x.why.startswith("⚠ 表注")]:
        i = blocks.index(b)
        j = next((k for k in range(i + 1, min(i + 8, len(blocks))) if blocks[k].kind == "tbl"), None)
        if j is not None:
            blocks[j].el.addnext(b.el)
            blocks.insert(j, blocks.pop(i))
            rep.count("表注移到表的下方")


def main():
    for s in (sys.stdout, sys.stderr):
        if hasattr(s, "reconfigure"):
            s.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("input", nargs="?", help="待修正的论文 .docx")
    ap.add_argument("-o", "--output", help="输出文件（不能与输入相同）")
    ap.add_argument("--outline", action="store_true", help="只打印结构识别结果")
    ap.add_argument("--set", action="append", default=[], metavar="编号=role", help="指定某段的角色，可重复")
    ap.add_argument("--roles", help="JSON 文件 {\"编号\": \"role\"}，批量指定角色")
    ap.add_argument("--report", help="报告输出路径（默认 输出文件名_格式报告.md）")
    ap.add_argument("--keep-heading-numbers", action="store_true", help="不重排标题编号")
    ap.add_argument("--keep-ref-order", action="store_true", help="不按首次引用的先后重排参考文献（默认重排并同步改引用）")
    ap.add_argument("--keep-revisions", action="store_true", help="不接受修订痕迹（默认全部接受，等同 Word“接受所有修订”）")
    ap.add_argument("--keep-cover", action="store_true", help="封面保持原版式（默认换成学校 2027 届封皮模板的版式，内容照搬）")
    ap.add_argument("--list-roles", action="store_true", help="列出可用的 role")
    a = ap.parse_args()

    if a.list_roles:
        print(xf.ROLES_HELP)
        return 0
    if not a.input:
        ap.error("缺少输入文件")
    if not a.input.lower().endswith(".docx"):
        sys.exit("只支持 .docx。旧版 .doc / .wps 请先转换：python word_tools.py to-docx 文件.doc")

    forced = {}
    if a.roles:
        with open(a.roles, encoding="utf-8") as fh:
            forced.update({int(k): v for k, v in json.load(fh).items()})
    for item in a.set:
        k, _, v = item.partition("=")
        forced[int(k)] = v.strip()
    bad = [v for v in forced.values() if v not in xf.ROLES]
    if bad:
        sys.exit(f"未知的 role: {bad}（用 --list-roles 查看）")

    doc = Document(a.input)
    rep = xf.Report()
    # 先接受修订、把尾注换成脚注：识别结构要看定稿后的文字
    if not a.keep_revisions and prepare.has_revisions(doc):
        prepare.accept_revisions(doc, rep)
    prepare.warn_comments(doc, rep)
    prepare.endnotes_to_footnotes(doc, rep)
    prepare.merge_continued_tables(doc, rep)
    prepare.unwrap_picture_tables(doc, rep)
    prepare.split_picture_captions(doc, rep)
    xf.write_label_numbers(doc, rep)
    chinese_labels(doc, rep)
    word_labels(doc, rep)
    blocks = detect(doc, extract_blocks(doc), forced)
    if a.outline or not a.output:
        print(outline(blocks))
        if not a.output:
            print("\n（仅查看识别结果。确认无误后加 -o 输出文件 进行修正；识别有误的段落用 --set 编号=role 纠正）")
            return 0
    if os.path.abspath(a.output) == os.path.abspath(a.input):
        sys.exit("输出文件不能与输入相同，原文件需要保留")

    dots = [norm(b.text)[:16] for b in blocks if b.why.startswith("⚠ 标题末尾有句号")]
    if dots:
        rep.warn(f"有 {len(dots)} 个标题末尾打了句号（如“{dots[0]}”），已按标题排、句号原样保留：标题末尾一般不加标点，请确认后在 Word 里删掉")
    xf.compute_zones(blocks)
    # 从 PDF、知网复制的正文：每行一个回车，句子从中间断开，排版后每一行都首行缩进。接成一段会动原文的分段，只提示。
    # 停在逗号上，或者前面有句号、后一句没写完的才算：条目、访谈这类没写句号的短段不是断开的
    cut = [b for b, nb in zip(blocks, blocks[1:]) if b.kind == nb.kind == "p" and b.role == nb.role == "body" and b.zone == "body"
           and len(norm(b.text)) >= 15 and re.search(r"[，、]$|[。！？；].*[一-鿿A-Za-z0-9]$", norm(b.text))
           and not re.match(r"^(?:[（(]?[\d一二三四五六七八九十]+[)）.、．]|[①-⑳]|[-•·])", norm(nb.text))]
    if cut:
        rep.warn(f"有 {len(cut)} 段正文在句子中间断开、下一段接着写（如“…{norm(cut[0].text)[-12:]}”），"
                 "像是从 PDF 复制时每行带了一个回车：排版后每行都会首行缩进，请在 Word 里把它们接成一段")
    comments = prepare.comment_places(doc, blocks)
    blocks = add_declaration(restructure(doc, blocks, rep), rep)
    blocks = prepare.unwrap_textboxes(doc, blocks, rep)
    normalize_decl_sign(blocks, rep)
    if not a.keep_cover:
        xf.compute_zones(blocks)
        blocks = cover.replace(doc, blocks, rep)
    relocate_captions(blocks, rep)
    blocks = xf.format_document(doc, blocks, rep, renumber=not a.keep_heading_numbers,
                                reorder_refs=not a.keep_ref_order)
    xf.italic_variables(blocks, rep)
    prepare.restore_comments(doc, comments)
    if _deps.busy(a.output):
        sys.exit(_deps.busy(a.output))
    os.makedirs(os.path.dirname(os.path.abspath(a.output)), exist_ok=True)
    doc.save(a.output)
    report_path = a.report or os.path.splitext(a.output)[0] + "_格式报告.md"
    with open(report_path, "w", encoding="utf-8") as fh:
        fh.write(rep.to_markdown("论文格式修正报告"))
    print(rep.to_markdown("论文格式修正报告"))
    print(f"已输出：{a.output}\n报告：{report_path}")
    print("下一步：python word_tools.py refresh <输出文件> --pdf <x.pdf> --preview <目录>  （更新目录页码并生成预览）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
