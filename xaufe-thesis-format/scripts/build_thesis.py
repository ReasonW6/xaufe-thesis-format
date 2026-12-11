#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""从 Markdown 内容生成符合《西安财经大学本科毕业论文（设计）撰写规范》的整篇论文 .docx。

用法：
  python build_thesis.py 论文内容.md -o 论文.docx

会自动生成：封面、独创性及知识产权声明、中英文摘要页、自动目录、正文、参考文献、附录、致谢，
以及分节页码。Markdown 写法见 references/content-format.md。
"""
import argparse
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from docx import Document  # noqa: E402
from docx.oxml import OxmlElement  # noqa: E402
from docx.shared import Cm  # noqa: E402
from docx.text.paragraph import Paragraph  # noqa: E402

import xufe_format as xf  # noqa: E402
from xufe_format import HEI, SONG, TNR, W, norm  # noqa: E402

ASSETS = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "assets")
LOGO = os.path.join(ASSETS, "xufe-logo.png")

KEYMAP = {"title": "title", "题目": "title", "论文题目": "title", "subtitle": "subtitle", "副标题": "subtitle",
          "title_en": "title_en", "英文题目": "title_en", "author": "author", "姓名": "author",
          "学生姓名": "author", "student_id": "student_id", "学号": "student_id", "major": "major",
          "专业": "major", "class": "class", "班级": "class", "advisor": "advisor", "指导教师": "advisor",
          "date": "date", "完成日期": "date", "keywords": "keywords", "关键词": "keywords",
          "keywords_en": "keywords_en", "英文关键词": "keywords_en"}

TOKEN = re.compile(r"(\*\*.+?\*\*|(?<![\*\w])\*[^*\s](?:[^*]*[^*\s])?\*(?!\*)|<sup>.+?</sup>|<sub>.+?</sub>"
                   r"|\[\^[^\]]+\])")


COVER_LINE = 17   # 封面题目栏一行能放下的三号字数
# 题目里常见的“收尾词”，可以在它们前面断行
_BREAK_BEFORE = ("研究", "设计", "分析", "探讨", "探析", "路径", "方法", "系统", "策略", "对策", "影响", "机制",
                 "模型", "平台", "实现", "应用", "评价", "预测", "优化", "现状", "问题")
_BREAK_AFTER = ("背景下", "视角下", "视域下", "环境下", "条件下", "框架下", "时代", "为例")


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


class Builder:
    def __init__(self, md_path):
        self.doc = Document()
        self.body = self.doc.element.body
        for el in list(self.body):
            if el.tag != W("sectPr"):
                self.body.remove(el)
        self.blocks = []
        self.rep = xf.Report()
        self.base = os.path.dirname(os.path.abspath(md_path))
        with open(md_path, encoding="utf-8-sig") as fh:
            self.lines = fh.read().splitlines()
        self.meta, self.footnotes = {}, {}
        self.fig = self.tbl = self.eq = 0
        self.appendix_no = 0

    # ── 基础 ──
    def add(self, el, kind="p", role="body"):
        self.body.find(W("sectPr")).addprevious(el)
        b = xf.Block(el, kind, role)
        self.blocks.append(b)
        return el

    def para(self, role, text="", inline=True):
        p = OxmlElement("w:p")
        self.add(p, "p", role)
        if text:
            if inline:
                self.inline(p, text)
            else:
                p.append(xf.make_run(text))
        return p

    def inline(self, p, text):
        pos = 0
        for m in TOKEN.finditer(text):
            if m.start() > pos:
                p.append(xf.make_run(text[pos:m.start()]))
            tok = m.group(0)
            if tok.startswith("**"):
                p.append(xf.make_run(tok[2:-2], bold=True))
            elif tok.startswith("[^"):
                note = self.footnotes.get(tok[2:-1])
                if note:
                    xf.add_footnote(self.doc, p, note)
                else:
                    p.append(xf.make_run(tok))
            elif tok.startswith("<sup>"):
                p.append(xf.make_run(tok[5:-6], vert="superscript"))
            elif tok.startswith("<sub>"):
                p.append(xf.make_run(tok[5:-6], vert="subscript"))
            else:
                p.append(xf.make_run(tok[1:-1], italic=True))
            pos = m.end()
        if pos < len(text):
            p.append(xf.make_run(text[pos:]))

    # ── 封面与声明（规范只规定字体字号，版式参照学校模板）──
    def _cover_para(self, text="", east=SONG, size=12, bold=False, jc="center", line=240):
        p = OxmlElement("w:p")
        self.add(p, "p", "cover")
        xf.set_ppr(p, "spacing", before=0, after=0, line=line, lineRule="auto")
        xf.set_ppr(p, "ind", firstLine=0, firstLineChars=0)
        xf.set_ppr(p, "jc", val=jc)
        if text:
            p.append(xf.make_run(text))
            xf.force_font(p, east, east if east == HEI else TNR, size, bold=bold)
        return p

    def _cover_table(self, rows, widths, east, bold):
        """两列表格：左列标签，右列内容（只画下边框，当作下划线）。"""
        tbl = self.doc.add_table(rows=len(rows), cols=2)
        self.body.find(W("sectPr")).addprevious(tbl._tbl)
        self.blocks.append(xf.Block(tbl._tbl, "tbl", "tbl"))
        tblPr = tbl._tbl.tblPr
        xf._drop(tblPr, "tblStyle", "tblLook", "tblW")
        xf._set_child(tblPr, "tblW", xf.TBLPR_ORDER, w=sum(widths), type="dxa")
        xf._set_child(tblPr, "jc", xf.TBLPR_ORDER, val="center")
        xf._set_child(tblPr, "tblLayout", xf.TBLPR_ORDER, type="fixed")
        grid = tbl._tbl.find(W("tblGrid"))
        for gc, w in zip(grid.findall(W("gridCol")), widths):
            gc.set(W("w"), str(w))
        for tr, row in zip(tbl._tbl.findall(W("tr")), rows):
            label, value = row[0], row[1]
            r_size, r_bold = (row[2], row[3]) if len(row) > 2 else (16, bold)
            trPr = OxmlElement("w:trPr")
            h = OxmlElement("w:trHeight")
            h.set(W("val"), "720")
            h.set(W("hRule"), "exact")
            trPr.append(h)
            tr.insert(0, trPr)
            for ci, (tc, text) in enumerate(zip(tr.findall(W("tc")), (label, value))):
                tcPr = tc.find(W("tcPr"))
                xf._set_child(tcPr, "tcW", xf.TCPR_ORDER, w=widths[ci], type="dxa")
                xf._set_child(tcPr, "vAlign", xf.TCPR_ORDER, val="bottom")
                if ci == 1:
                    tb = OxmlElement("w:tcBorders")
                    tb.append(xf._border("bottom", "single", 6))
                    xf._insert_ordered(tcPr, tb, xf.TCPR_ORDER)
                p = tc.find(W("p"))
                xf.set_ppr(p, "spacing", before=0, after=0, line=240, lineRule="auto")
                xf.set_ppr(p, "ind", firstLine=0, firstLineChars=0)
                xf.set_ppr(p, "jc", val="right" if ci == 0 else "center")
                if text:
                    p.append(xf.make_run(text))
                    size, b = (16, bold) if ci == 0 else (r_size, r_bold)
                    xf.force_font(p, east, east if east == HEI else TNR, size, bold=b)

    def cover(self):
        m = self.meta
        for key, name in (("title", "论文题目"), ("author", "学生姓名"), ("student_id", "学号"), ("major", "专业"),
                          ("class", "班级"), ("advisor", "指导教师")):
            if not m.get(key):
                self.rep.warn(f"封面缺少“{name}”，已留空，请补充")
        self._cover_para()
        self._cover_para()
        logo = self._cover_para()
        if os.path.exists(LOGO):
            Paragraph(logo, self.doc._body).add_run().add_picture(LOGO, width=Cm(9.6))
        self._cover_para()
        self._cover_para()
        self._cover_para("本科毕业论文（设计）", east=HEI, size=36)
        self._cover_para()
        self._cover_para()
        title = m.get("title", "")
        rows = [("论文题目：", line) if k == 0 else ("", line) for k, line in enumerate(split_title(title))]
        if m.get("subtitle"):   # 规范：副标题四号黑体（不加粗），正标题下居中，前加破折号
            rows.append(("", "——" + m["subtitle"].lstrip("—"), 14, False))
        self._cover_table(rows, [1900, 5900], HEI, True)   # 论文题目：三号黑体加粗
        self._cover_para()
        self._cover_para()
        info = [("学生姓名：", m.get("author", "")), ("学　　号：", m.get("student_id", "")),
                ("专　　业：", m.get("major", "")), ("班　　级：", m.get("class", "")),
                ("指导教师：", m.get("advisor", ""))]
        self._cover_table(info, [1900, 3600], SONG, False)  # 其余项目：三号宋体
        for _ in range(4):
            self._cover_para()
        self._cover_para("完成日期：" + m.get("date", "　　年　月　日"), east=HEI, size=18)

    def declaration(self):
        self.para("decl_title", "西安财经大学", inline=False)
        self.para("decl_title", "本科毕业论文（设计）独创性及知识产权声明", inline=False)
        for t in xf.DECLARATION:
            self.para("decl_body", t, inline=False)
        for _ in range(4):
            self.para("blank")
        for t in xf.decl_sign_lines(self.meta.get("major", ""), self.meta.get("student_id", "")):
            xf.decl_sign_layout(self.para("decl_sign", t, inline=False))

    # ── 正文各类块 ──
    def figure(self, caption, path, width):
        full = path if os.path.isabs(path) else os.path.join(self.base, path)
        if not os.path.exists(full):
            self.rep.warn(f"找不到图片文件：{path}，已用文字占位")
            self.para("body", f"【此处缺少图片：{path}】", inline=False)
        else:
            p = self.para("figure")
            run = Paragraph(p, self.doc._body).add_run()
            shape = run.add_picture(full, width=Cm(width)) if width else run.add_picture(full)
            limit = Cm(14)
            if shape.width > limit:
                shape.height = int(shape.height * limit / shape.width)
                shape.width = limit
        self.fig += 1
        prefix = f"附录{self.appendix_no}" if self.appendix_no else ""
        self.para("fig_caption", f"{prefix}图{self.fig} {caption}".rstrip(), inline=False)

    def table(self, caption, rows):
        self.tbl += 1
        prefix = f"附录{self.appendix_no}" if self.appendix_no else ""
        self.para("tbl_caption", f"{prefix}表{self.tbl} {caption or ''}".rstrip(), inline=False)
        if not caption:
            self.rep.warn(f"表{self.tbl} 没有表题（在表格上一行写“表：表题”）")
        ncols = max(len(r) for r in rows)
        tbl = self.doc.add_table(rows=len(rows), cols=ncols)
        self.body.find(W("sectPr")).addprevious(tbl._tbl)
        self.blocks.append(xf.Block(tbl._tbl, "tbl", "tbl"))
        for tr, row in zip(tbl._tbl.findall(W("tr")), rows):
            for tc, text in zip(tr.findall(W("tc")), row):
                self.inline(tc.find(W("p")), text)

    def equation(self, text):
        self.eq += 1
        p = self.para("equation")
        label = f"附录{self.appendix_no}-{self.eq}" if self.appendix_no else str(self.eq)   # 附录公式另行编号
        for piece in (None, text, None, f"（{label}）"):
            if piece is None:
                r = OxmlElement("w:r")
                r.append(OxmlElement("w:tab"))
                p.append(r)
            else:
                p.append(xf.make_run(piece))
        self.rep.warn(f"公式（{label}）以纯文字写入，请在 Word 中用公式编辑器重新录入：{text[:30]}")

    # ── 解析 ──
    def parse_meta(self):
        lines = self.lines
        if lines and lines[0].strip() == "---":
            end = next((i for i in range(1, len(lines)) if lines[i].strip() == "---"), None)
            if end:
                for ln in lines[1:end]:
                    kv = re.match(r"^\s*([^:：]+?)\s*[:：]\s*(.*)$", ln)
                    key = KEYMAP.get(kv.group(1).lower()) if kv else None
                    if key and kv.group(2).strip():
                        self.meta[key] = kv.group(2).strip().strip("\"'")
                lines = lines[end + 1:]
        rest = []
        for ln in lines:
            m = re.match(r"^\[\^([^\]]+)\][:：]\s*(.+)$", ln.strip())
            if m:
                self.footnotes[m.group(1)] = m.group(2)
            else:
                rest.append(ln)
        self.lines = rest

    def build(self):
        self.parse_meta()
        self.cover()
        self.declaration()
        m = self.meta
        sec, kw_done, pending_caption = "pre", False, None
        i, lines = 0, self.lines

        def close():
            nonlocal kw_done
            if sec == "zh" and not kw_done and m.get("keywords"):
                self.para("zh_keywords", "关键词：" + m["keywords"], inline=False)
            if sec == "en" and not kw_done and m.get("keywords_en"):
                self.para("en_keywords", "Key Words: " + m["keywords_en"], inline=False)
            kw_done = False

        while i < len(lines):
            ln = lines[i].strip()
            i += 1
            if not ln:
                continue
            h = re.match(r"^(#{1,6})\s+(.*?)\s*#*$", ln)
            if h:
                lv, title = len(h.group(1)), h.group(2).strip()
                key = norm(title).lower()
                if lv == 1:
                    close()
                    if key in ("摘要", "中文摘要", "内容摘要"):
                        sec = "zh"
                        self.para("zh_title", m.get("title", ""), inline=False)
                        if m.get("subtitle"):
                            self.para("zh_subtitle", "——" + m["subtitle"].lstrip("—"), inline=False)
                        self.para("zh_abs_heading", "摘　要", inline=False)
                    elif key in ("abstract", "英文摘要"):
                        sec = "en"
                        if not m.get("title_en"):
                            self.rep.warn("缺少英文题目（title_en），英文摘要页题目留空")
                        self.para("en_title", m.get("title_en", "Title"), inline=False)
                        self.para("en_abs_heading", "Abstract", inline=False)
                    elif key == "参考文献":
                        sec = "refs"
                        self.para("ref_heading", "参考文献", inline=False)
                    elif key.startswith("附录"):
                        sec = "appendix"
                        self.appendix_no += 1
                        self.fig = self.tbl = self.eq = 0
                        self.para("appendix_heading", title, inline=False)
                    elif key in ("致谢", "谢辞"):
                        sec = "ack"
                        self.appendix_no = 0
                        self.para("ack_heading", "致　谢", inline=False)
                    else:
                        sec = "body"
                        self.para("h1", title, inline=False)
                elif sec == "body" and lv in (2, 3):
                    self.para("h%d" % lv, title, inline=False)
                elif sec == "appendix" and lv == 2:
                    self.para("appendix_title", title, inline=False)
                else:
                    self.para("body", title)   # 四级及以下标题：按规范用常规小四宋体
                continue
            if sec == "pre":
                self.rep.warn(f"第一个“# 标题”之前的内容被忽略：{ln[:20]}")
                continue
            if sec == "zh" and re.match(r"^关键[词字]", ln):
                self.para("zh_keywords", ln, inline=False)
                kw_done = True
                continue
            if sec == "en" and re.match(r"^key\s*words?", ln, re.I):
                self.para("en_keywords", ln, inline=False)
                kw_done = True
                continue
            if sec == "refs":
                self.para("ref_item", re.sub(r"^[-*+]\s+", "", ln), inline=False)
                continue
            img = re.match(r"^!\[(.*?)\]\((.+?)\)(?:\{\s*width\s*=\s*([\d.]+)\s*cm\s*\})?$", ln)
            if img:
                self.figure(img.group(1), img.group(2).strip(), float(img.group(3)) if img.group(3) else None)
                continue
            cap = re.match(r"^(?:表|Table)\s*[:：]\s*(.*)$", ln, re.I)
            if cap and i < len(lines) and lines[i].strip().startswith("|"):
                pending_caption = cap.group(1).strip()
                continue
            if ln.startswith("|"):
                rows = []
                i -= 1
                while i < len(lines) and lines[i].strip().startswith("|"):
                    cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                    if not all(re.fullmatch(r":?-{2,}:?", c) for c in cells):
                        rows.append(cells)
                    i += 1
                self.table(pending_caption, rows)
                pending_caption = None
                nxt = lines[i].strip() if i < len(lines) else ""
                if re.match(r"^(?:注[:：\d]|说明[:：]|资料来源|数据来源|来源[:：])", nxt):
                    self.para("tbl_note", nxt)
                    i += 1
                continue
            if ln.startswith("$$"):
                buf = ln[2:]
                while not buf.rstrip().endswith("$$") and i < len(lines):
                    buf += " " + lines[i].strip()
                    i += 1
                self.equation(buf.rstrip().removesuffix("$$").strip())
                continue
            self.para("body", re.sub(r"^[-*+]\s+", "", ln))
        close()
        return xf.format_document(self.doc, self.blocks, self.rep)


def main():
    for s in (sys.stdout, sys.stderr):
        if hasattr(s, "reconfigure"):
            s.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("input", help="论文内容 Markdown 文件")
    ap.add_argument("-o", "--output", required=True, help="输出 .docx")
    ap.add_argument("--report", help="报告输出路径（默认 输出文件名_格式报告.md）")
    a = ap.parse_args()
    b = Builder(a.input)
    b.build()
    os.makedirs(os.path.dirname(os.path.abspath(a.output)), exist_ok=True)
    b.doc.save(a.output)
    report = b.rep.to_markdown("论文生成报告")
    with open(a.report or os.path.splitext(a.output)[0] + "_格式报告.md", "w", encoding="utf-8") as fh:
        fh.write(report)
    print(report)
    print(f"已输出：{a.output}")
    print("下一步：python word_tools.py refresh <输出文件> --pad-odd --pdf <x.pdf> --preview <目录>  （生成目录页码并预览）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
