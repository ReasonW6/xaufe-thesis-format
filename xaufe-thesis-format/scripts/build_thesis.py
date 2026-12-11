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

import cover  # noqa: E402
import omml  # noqa: E402
import xufe_format as xf  # noqa: E402
from xufe_format import W, norm  # noqa: E402


KEYMAP = {"title": "title", "题目": "title", "论文题目": "title", "subtitle": "subtitle", "副标题": "subtitle",
          "title_en": "title_en", "英文题目": "title_en", "author": "author", "姓名": "author",
          "学生姓名": "author", "student_id": "student_id", "学号": "student_id", "major": "major",
          "专业": "major", "class": "class", "班级": "class", "advisor": "advisor", "指导教师": "advisor",
          "date": "date", "完成日期": "date", "keywords": "keywords", "关键词": "keywords",
          "keywords_en": "keywords_en", "英文关键词": "keywords_en"}

# 行内公式 $…$ 前后只排除英文字母数字（中文习惯不留空格：“其中$x$为…”）
TOKEN = re.compile(r"(\*\*.+?\*\*|(?<![\*\w])\*[^*\s](?:[^*]*[^*\s])?\*(?!\*)|<sup>.+?</sup>|<sub>.+?</sub>"
                   r"|\[\^[^\]]+\]|(?<![\\$A-Za-z0-9])\$(?=\S)(?:\\\$|[^$\n])+?(?<=\S)\$(?![A-Za-z0-9$]))")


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
            elif tok.startswith("$"):
                self.inline_math(p, tok[1:-1])
            elif tok.startswith("<sup>"):
                p.append(xf.make_run(tok[5:-6], vert="superscript"))
            elif tok.startswith("<sub>"):
                p.append(xf.make_run(tok[5:-6], vert="subscript"))
            else:
                p.append(xf.make_run(tok[1:-1], italic=True))
            pos = m.end()
        if pos < len(text):
            p.append(xf.make_run(text[pos:]))

    def inline_math(self, p, src):
        """正文里的行内公式 $…$ → Word 公式。"""
        if re.fullmatch(r"[\d.,\s]+", src):   # “$5$”这种更可能是金额，按原文写
            p.append(xf.make_run("$" + src + "$"))
            return
        try:
            p.append(omml.latex_to_omath(src))
        except omml.LatexError as e:
            p.append(omml.fallback_omath(src))
            self.rep.warn(f"行内公式 ${src[:30]}$ 有 LaTeX 写法没认出（{e}），已原样放进 Word 公式，请在 Word 里核对")

    # ── 封面（学校 2027 届封皮模板的版式，见 cover.py）与声明 ──
    def cover(self):
        for name in cover.missing_fields(self.meta):
            self.rep.warn(f"封面缺少“{name}”，已留空，请补充")
        for el, kind, role in cover.build(self.doc, self.meta):
            self.add(el, kind, role)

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
        label = f"附录{self.appendix_no}-{self.eq}" if self.appendix_no else str(self.eq)   # 附录公式另行编号
        try:
            math = omml.latex_to_omath_para(text)
        except omml.LatexError as e:
            math = omml._el("oMathPara")
            math.append(omml.fallback_omath(text))
            self.rep.warn(f"公式（{label}）有 LaTeX 写法没认出（{e}），已原样放进 Word 公式，请在 Word 里核对：{text[:30]}")
        tbl = xf.equation_table(math, xf.equation_label(label), "XufeEquation")
        self.add(tbl, "tbl", "eq_tbl")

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
