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
import _deps  # noqa: E402,F401  工作区里 .xaufe-deps 的依赖

from docx import Document  # noqa: E402
from docx.oxml import OxmlElement  # noqa: E402
from docx.shared import Cm, Twips  # noqa: E402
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

# 全角数字、字母（０-９ Ａ-Ｚ ａ-ｚ）改成半角：全角字符排出来是宋体字形，规范要求数字和西文用 Times New Roman
HALF_ALNUM = str.maketrans({chr(c): chr(c - 0xFEE0) for c in
                           [*range(0xFF10, 0xFF1A), *range(0xFF21, 0xFF3B), *range(0xFF41, 0xFF5B)]})
# 行内 HTML：只支持 <sup> <sub>；<br> 去掉，其他标记原样输出并提示
HTML_BR = re.compile(r"<br\s*/?>", re.I)
IMAGE = re.compile(r"!\[(.*?)\]\((.+?)\)(?:\{([^{}]*)\})?")
WIDTH = re.compile(r"width\s*[=:：]\s*[\"']?([\d.]+)\s*(cm|mm|in|pt|px|%|厘米|毫米)?", re.I)
HTML_TAG = re.compile(r"</?([A-Za-z][A-Za-z0-9]*)\b[^<>]*>")

# 行内公式 $…$、斜体 *K* 前面只排除英文字母数字（中文习惯不留空格：“其中$x$为…”“前*K*个”；
# 用 \w 会把汉字也排除掉，“前*K*个”就不认了）
_MATH = r"(?<![\\$A-Za-z0-9])\$(?=\S)(?:\\\$|[^$\n])+?(?<=[^\s\\])\$(?![A-Za-z0-9$])"
# 星号：开头的后面、结尾的前面不能是空格、逗号、顿号，里面不能是“p<0.01”——“***p<0.01，**p<0.05”“***、**、*”是显著性标记
_OPEN, _CLOSE = r"(?![\s、，,；;。*]|\s*[pP]\s*[<＜≤=])", r"(?<![\s、，,；;\\])"
TOKEN = re.compile(r"(`[^`\n]+`|(?<![\\*])\*\*\*" + _OPEN + r".+?" + _CLOSE + r"\*\*\*(?!\*)|(?<![\\*])\*\*" + _OPEN + r".+?" + _CLOSE
                   + r"\*\*(?!\*)|(?<![\\*A-Za-z0-9_])\*" + _OPEN + r"(?:[^*]*" + _CLOSE + r")\*(?!\*)"
                   r"|<sup>.+?</sup>|<sub>.+?</sub>|\[\^[^\]]+\]|" + _MATH + ")")
MATH = re.compile(_MATH)
CELL = re.compile(r"`[^`\n]+`|" + _MATH + r"|\\\||\|")        # 表格行里：代码、公式里的竖线和 \| 不是分隔符
# 转义的方括号 \[ \]：输出普通方括号，不当文献引用（如数值区间 \[1,2\]）；\* \$ \` \# \_ \| \< 输出符号本身
ESCAPED_BRACKET = re.compile(r"\\([\[\]])")
ESCAPED = re.compile(r"\\([*$`#_|<>~\\])")
NEG_NUMBER, NO_BREAK = xf.NEG_NUMBER, xf.NO_BREAK       # 负数的负号
# 围栏代码块：``` 或 ~~~ 开头（可带语言名），到同样的围栏结束
FENCE = re.compile(r"^( {0,3})(`{3,}|~{3,})(.*)$")
FIG_TOLERANCE = 0.10                       # 插入宽度与图片原生宽度相差超过 10% 时提醒


# 单元格里不占宽度的 Markdown 标记：估列宽时去掉
_MARKUP = re.compile(r"\*\*|(?<![A-Za-z0-9_])\*|\$|`|\\(?=[\[\]])|</?su[pb]>|\[\^[^\]]+\]")


def cell_text(piece):
    """单元格文字排出来的样子（估列宽用）：公式按转换后的样子算，不按 LaTeX 源码的字数。"""
    def flat(m):
        try:
            return omml.flat_text(omml.latex_to_omath(m.group(0)[1:-1], []))
        except omml.LatexError:
            return m.group(0)
    return _MARKUP.sub("", MATH.sub(flat, piece))


def split_row(ln):
    """表格的一行切成单元格。竖线写成 \\|，或写在 $公式$、`代码` 里的，不当分隔符。"""
    s, cells, cur, pos = ln.strip(), [], "", 0
    if s.startswith("|"):
        s = s[1:]
    for m in CELL.finditer(s):
        cur += s[pos:m.start()]
        pos = m.end()
        if m.group(0) == "|":
            cells.append(cur.strip())
            cur = ""
        else:
            cur += "|" if m.group(0) == "\\|" else m.group(0)
    cur += s[pos:]
    return cells + [cur.strip()] if cur.strip() else cells


def column_widths(rows, ncols):
    """按内容估各列宽度（算法见 xufe_format.column_widths）。单元格里用 <br> 换行的，每一行分开算。"""
    cols = [[[cell_text(piece) for piece in HTML_BR.split(row[k] if k < len(row) else "")] for row in rows]
            for k in range(ncols)]
    return xf.column_widths([sum(c, []) for c in cols], [c[0] for c in cols] if len(rows) > 1 else None)


# 表题与表格之间的单位行：“单位：万元”“（单位：%）”
UNIT_LINE = re.compile(r"^[（(]?\s*单\s*位\s*[:：]\s*\S.{0,18}$")


def skip_blank(lines, i):
    """从第 i 行起跳过空行，返回第一个非空行的下标。"""
    while i < len(lines) and not lines[i].strip():
        i += 1
    return i


def open_fence(ln):
    """代码块的开头围栏，返回围栏本身（如 ```）；不是围栏返回 None。"""
    f = FENCE.match(ln)
    if not f or f.group(2)[0] == "`" and "`" in f.group(3):   # ``` 后的语言名里不能有反引号
        return None
    return f.group(2)


def closes_fence(ln, fence):
    """结束围栏：同一种字符，不短于开头的围栏，后面只有空白。"""
    return re.fullmatch(r" {0,3}%s{%d,}\s*" % (re.escape(fence[0]), len(fence)), ln) is not None


def image_dpi(path):
    """(像素宽, 水平 DPI)。图片里没记录 DPI（PNG 没有 pHYs、JPEG 的 JFIF 只给宽高比等）时 DPI 为 None。
    有 pillow 用 pillow（还认 JPEG 的 EXIF 分辨率），没有时自己读 PNG / JPEG 文件头。"""
    try:
        from PIL import Image
        with Image.open(path) as im:
            dpi = im.info.get("dpi")
            return im.size[0], (float(dpi[0]) if dpi and dpi[0] else None)
    except ImportError:
        pass
    except Exception:
        return None, None
    import struct
    with open(path, "rb") as fh:
        data = fh.read(256 * 1024)
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        width, dpi, pos = struct.unpack(">I", data[16:20])[0], None, 8
        while pos + 8 <= len(data):
            n, kind = struct.unpack(">I4s", data[pos:pos + 8])
            if kind == b"pHYs" and data[pos + 16] == 1:      # 单位：像素 / 米
                dpi = struct.unpack(">I", data[pos + 8:pos + 12])[0] * 0.0254
            if kind in (b"IDAT", b"IEND"):
                break
            pos += 12 + n
        return width, dpi or None
    if data[:2] == b"\xff\xd8":
        width = dpi = None
        pos = 2
        while pos + 4 <= len(data) and data[pos] == 0xFF:
            marker, n = data[pos + 1], struct.unpack(">H", data[pos + 2:pos + 4])[0]
            seg = data[pos + 4:pos + 2 + n]
            if marker == 0xE0 and seg[:5] == b"JFIF\x00" and len(seg) >= 12:
                unit, xd = seg[7], struct.unpack(">H", seg[8:10])[0]
                dpi = xd if unit == 1 else xd * 2.54 if unit == 2 else None
            if marker in (0xC0, 0xC1, 0xC2) and len(seg) >= 5:
                width = struct.unpack(">H", seg[3:5])[0]
                break
            pos += 2 + n
        return width, dpi or None
    return None, None


def image_native_width(path):
    """图片按自身 DPI 算出的宽度：(厘米, 像素, DPI)；算不出返回 None。"""
    px, dpi = image_dpi(path)
    if not px or not dpi:
        return None
    return px / dpi * 2.54, px, dpi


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
        self.used_notes = set()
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

    def plain(self, p, text, **fmt):
        """普通文字。转义的方括号单独成一个 run，标上 vertAlign=baseline（显示不变）：
        格式引擎改引用上角标时跳过带 vertAlign 的 run，方括号又和数字分在两个 run 里，就不会被当成引用。
        负数的负号改成“−”并和数字连排（见 NEG_NUMBER）。"""
        half = text.translate(HALF_ALNUM)
        if half != text:
            self.rep.count("全角数字、字母改为半角（规范：数字和西文用 Times New Roman）",
                           sum(a != b for a, b in zip(text, half)))
            text = half
        text = ESCAPED.sub(r"\1", text)
        text, n = NEG_NUMBER.subn("\u2212" + NO_BREAK, text)
        if n:
            self.rep.count("负数的负号改为减号“−”并与数字连排（避免在负号后断行）", n)
        pos = 0
        for m in ESCAPED_BRACKET.finditer(text):
            if m.start() > pos:
                p.append(xf.make_run(text[pos:m.start()], **fmt))
            p.append(xf.make_run(m.group(1), **{"vert": "baseline", **fmt}))
            pos = m.end()
        if pos < len(text):
            p.append(xf.make_run(text[pos:], **fmt))

    def inline(self, p, text):
        text, n = HTML_BR.subn("", text)
        if n:
            self.rep.warn("正文里的 <br> 换行已去掉（论文段落内不手动换行；要分段就另起一行写）")
        for tag in HTML_TAG.findall(re.sub(r"\$[^$]*\$", "", text)):
            if tag.lower() not in ("sup", "sub"):
                self.rep.warn(f"正文里有不支持的 HTML 标记 <{tag}>，原样输出了（行内只支持 <sup> <sub>，"
                              "加粗、斜体用 **…** 和 *…*）")
        self.marks(p, text)

    def marks(self, p, text, **fmt):
        """行内标记，可以嵌套（***粗斜***、**含 *斜体* 的粗体**、x<sub>*i*</sub>）。"""
        pos = 0
        for m in TOKEN.finditer(text):
            tok = m.group(0)
            # 两个美元符号之间夹着没放进 \\text{} 的汉字：是金额（“涨到$200，另有 US$”），不是公式
            if tok.startswith("$") and re.search(r"[\u4e00-\u9fff，。；、]", re.sub(r"\\(?:text|mathrm|textrm|mbox)\s*\{[^{}]*\}", "", tok)):
                continue
            if m.start() > pos:
                self.plain(p, text[pos:m.start()], **fmt)
            if tok.startswith("`"):            # 行内代码：规范没有另定字体，去掉反引号、按正文字体排
                p.append(xf.make_run(tok[1:-1], **fmt))
            elif tok.startswith("***"):
                self.marks(p, tok[3:-3], **{**fmt, "bold": True, "italic": True})
            elif tok.startswith("**"):
                self.marks(p, tok[2:-2], **{**fmt, "bold": True})
            elif tok.startswith("[^"):
                note = self.footnotes.get(tok[2:-1])
                if note:
                    box = OxmlElement("w:p")
                    self.marks(box, re.sub(r"\[\^[^\]]+\]", "", note))
                    xf.add_footnote(self.doc, p, list(box))
                    self.used_notes.add(tok[2:-1])
                else:
                    p.append(xf.make_run(tok))
                    self.rep.warn(f"脚注 {tok} 没有定义，原样留在了正文里：在任意位置单独一行写“{tok}: 脚注文字”")
            elif tok.startswith("$"):
                self.inline_math(p, tok[1:-1])
                if fmt.get("bold") and p[-1].tag == omml.M("oMath"):
                    xf.bold_math(p[-1])
            elif tok.startswith("<sup>"):
                self.marks(p, tok[5:-6], **{**fmt, "vert": "superscript"})
            elif tok.startswith("<sub>"):
                self.marks(p, tok[5:-6], **{**fmt, "vert": "subscript"})
            else:
                self.marks(p, tok[1:-1], **{**fmt, "italic": True})
            pos = m.end()
        if pos < len(text):
            self.plain(p, text[pos:], **fmt)

    def inline_math(self, p, src):
        """正文里的行内公式 $…$ → Word 公式。"""
        if re.fullmatch(r"[\d.,\s]+", src):   # “$5$”这种更可能是金额，按原文写
            p.append(xf.make_run("$" + src + "$"))
            return
        unknown = []
        try:
            p.append(omml.latex_to_omath(src, unknown))
        except omml.LatexError as e:
            p.append(omml.fallback_omath(src))
            self.rep.warn(f"行内公式 ${src[:30]}$ 有 LaTeX 写法没认出（{e}），已原样放进 Word 公式，请在 Word 里核对")
            return
        if unknown:
            self.rep.warn(f"行内公式 ${src[:30]}$ 里不认识的命令 {'、'.join(dict.fromkeys(unknown))} 按原文放进了公式，"
                          "其余照常转换，请在 Word 里核对")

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
        for _ in range(5):
            self.para("blank")
        for t in xf.decl_sign_lines():
            xf.decl_sign_layout(self.para("decl_sign", t, inline=False))

    # ── 正文各类块 ──
    def figure(self, caption, images):
        """images：[(路径, 宽度cm 或 None)]。多张图排在同一段里左右并排，共用下面一个图题。"""
        self.fig += 1
        prefix = f"附录{self.appendix_no}" if self.appendix_no else ""
        label = f"{prefix}图{self.fig}"
        if not caption:
            self.rep.warn(f"{label} 没有图题（写在 ![图题](图片) 的方括号里；规范要求图有图序和图题）")
        missing = [path for path, _ in images
                   if not os.path.exists(path if os.path.isabs(path) else os.path.join(self.base, path))]
        for path in missing:
            self.rep.warn(f"找不到图片文件：{path}，已用文字占位")
        if missing:
            self.para("body", f"【此处缺少图片：{'、'.join(missing)}】", inline=False)
        else:
            p = self.para("figure")
            para = Paragraph(p, self.doc._body)
            shapes = []
            for k, (path, width) in enumerate(images):
                full = path if os.path.isabs(path) else os.path.join(self.base, path)
                if k:
                    para.add_run("\u3000\u3000")   # 并排的图之间空两个字（= xf.SIDE_GAP）
                run = para.add_run()
                shape = run.add_picture(full, width=Cm(width)) if width else run.add_picture(full)
                shapes.append((full, shape, width))
            total = sum(sh.width for _, sh, _ in shapes)
            room = Twips(xf.TEXT_WIDTH - xf.SIDE_GAP * (len(images) - 1))
            if total > room:                # 不写宽度的图最宽到版心；并排的几张合起来不超过版心
                f = room / total
                for _, sh, _ in shapes:
                    sh.height, sh.width = int(sh.height * f), int(sh.width * f)
            for full, sh, _ in shapes:
                self.check_figure_size(label, full, sh.width / 360000)
        self.para("fig_caption", f"{label} {caption}".rstrip())

    def figure_row(self, spec):
        """spec：[(图题, 路径, 宽度cm 或 None)]。几张图左右并排、各自有图题：放进无框线表格（xf.figure_table），
        图在上一行、图题在下一行，各自编号。"""
        missing = [path for _, path, _ in spec
                   if not os.path.exists(path if os.path.isabs(path) else os.path.join(self.base, path))]
        if missing:   # 缺图时退回逐张排
            for caption, path, width in spec:
                self.figure(caption, [(path, width)])
            return
        tbl, pics, caps = xf.figure_table(len(spec))
        self.add(tbl, "tbl", "fig_tbl")
        room = Twips(xf.TEXT_WIDTH // len(spec) - xf.CELL_MARGIN)
        prefix = f"附录{self.appendix_no}" if self.appendix_no else ""
        for (caption, path, width), pic, cap in zip(spec, pics, caps):
            self.fig += 1
            label = f"{prefix}图{self.fig}"
            full = path if os.path.isabs(path) else os.path.join(self.base, path)
            run = Paragraph(pic, self.doc._body).add_run()
            shape = run.add_picture(full, width=Cm(width)) if width else run.add_picture(full)
            if shape.width > room:
                shape.height, shape.width = int(shape.height * room / shape.width), room
            self.check_figure_size(label, full, shape.width / 360000)
            self.inline(cap, f"{label} {caption}".rstrip())

    def check_figure_size(self, label, path, inserted_cm):
        """规范要求图中文字五号：图要按原尺寸插入，纸面字号才等于出图时设的字号。
        插入宽度和图片原生宽度（像素 ÷ 图片记录的 DPI）差得多时提醒；图片没记录 DPI 时没法算，跳过。"""
        native = image_native_width(path)
        if native is None:
            return
        cm, px, dpi = native
        if abs(inserted_cm - cm) <= cm * FIG_TOLERANCE:
            return
        self.rep.warn(f"{label} 按 {inserted_cm:.1f}cm 宽插入，图片原生宽 {cm:.1f}cm（{px}px，{dpi:.0f} DPI），"
                      f"缩放到了 {inserted_cm / cm:.0%}，图里的字也跟着缩放，纸面上就不是出图时的字号了"
                      "（规范：图中文字五号）。请按插入宽度重新出图（做法见 SKILL.md“插图”），"
                      "或把 {width=} 改成原生宽度；截图之类没法重画的可以忽略")

    def code_block(self, code):
        """围栏代码块：每行一段，原样输出（缩进、空格照留），不解析标题、公式、引用和行内标记。
        role 为 code，字体行距由格式引擎统一设。"""
        if not code:
            return
        for text in code:
            p = OxmlElement("w:p")
            if text:
                p.append(xf.make_run(text, cjk_hint=False))
            self.add(p, "p", "code")

    def table(self, caption, rows, unit=None):
        self.tbl += 1
        prefix = f"附录{self.appendix_no}" if self.appendix_no else ""
        self.para("tbl_caption", f"{prefix}表{self.tbl} {caption or ''}".rstrip())
        if unit:
            self.para("tbl_unit", unit)   # 排版时去掉“单位”二字、靠右
        if not caption:
            self.rep.warn(f"表{self.tbl} 没有表题（在表格上一行写“表：表题”）")
        ncols = max(len(r) for r in rows)
        odd = [k for k, r in enumerate(rows[1:], 1) if len(r) != len(rows[0])]
        if odd:
            self.rep.warn(f"表{self.tbl} 第 {'、'.join(map(str, odd[:6]))} 行的格数和表头（{len(rows[0])} 格）不一样，缺的按空格子补上了，请核对"
                          "（单元格里的竖线要写成 \\|）")
        tbl = self.doc.add_table(rows=len(rows), cols=ncols)
        self.body.find(W("sectPr")).addprevious(tbl._tbl)
        self.blocks.append(xf.Block(tbl._tbl, "tbl", "tbl"))
        for tr, row in zip(tbl._tbl.findall(W("tr")), rows):
            for tc, text in zip(tr.findall(W("tc")), row):
                p = tc.find(W("p"))
                for k, piece in enumerate(HTML_BR.split(text)):   # 单元格里的 <br>：格内换行
                    if k:
                        r = OxmlElement("w:r")
                        r.append(OxmlElement("w:br"))
                        p.append(r)
                    self.inline(p, piece.strip())
        for col, w in zip(tbl.columns, column_widths(rows, ncols)):
            col.width = Twips(w)
            for cell in col.cells:
                cell.width = Twips(w)

    def equation(self, text):
        self.eq += 1
        label = f"附录{self.appendix_no}-{self.eq}" if self.appendix_no else str(self.eq)   # 附录公式另行编号
        unknown = []
        try:
            math = omml.latex_to_omath_para(text, unknown=unknown)
            if unknown:
                self.rep.warn(f"公式（{label}）里不认识的命令 {'、'.join(dict.fromkeys(unknown))} 按原文放进了公式，"
                              "其余照常转换，请在 Word 里核对")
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
        rest, fence = [], None
        for ln in lines:
            if fence:                      # 代码块里的“[^x]: …”是代码，不是脚注定义
                if closes_fence(ln, fence):
                    fence = None
                rest.append(ln)
                continue
            fence = open_fence(ln)
            m = None if fence else re.match(r"^\[\^([^\]]+)\][:：]\s*(.+)$", ln.strip())
            if m:
                self.footnotes[m.group(1)] = m.group(2)
            else:
                rest.append(ln)
        self.lines = rest

    def image_width(self, g):
        """![…](…){width=…} 里的宽度，厘米；没写或认不出时返回 None（按原生宽度插入）。"""
        if not g.group(3):
            return None
        m = WIDTH.search(g.group(3))
        n = float(m.group(1)) if m and re.fullmatch(r"\d*\.?\d+|\d+\.", m.group(1)) else 0
        unit = (m.group(2) or "cm").lower() if m else ""
        cm = n * {"cm": 1, "厘米": 1, "mm": 0.1, "毫米": 0.1, "in": 2.54, "pt": 2.54 / 72, "px": 2.54 / 96, "%": xf.TEXT_WIDTH / 567 / 100}.get(unit, 0)
        if not 0.5 <= cm <= 60:
            self.rep.warn(f"图片“{g.group(1)[:16] or g.group(2)}”的宽度 {{{g.group(3)}}} 没认出来，按图片的原生宽度插入；写法是 {{width=12cm}}")
            return None
        return cm

    def clean_markdown(self):
        """正文用不到的 Markdown 写法：注释、分隔线去掉，引用块的 >、链接的网址标记去掉，标题漏写的空格补上；代码块里的不动。"""
        out, fence, notes = [], None, {}
        text = "\n".join(self.lines)
        if "<!--" in text and not FENCE.search(text):
            text, n = re.subn(r"<!--.*?-->", "", text, flags=re.S)
            if n:
                notes["HTML 注释去掉了"] = n
        for ln in text.split("\n"):
            if fence:
                fence = None if closes_fence(ln, fence) else fence
                out.append(ln)
                continue
            fence = open_fence(ln)
            if fence:
                out.append(ln)
                continue
            if re.fullmatch(r"\s*(?:-{3,}|\*{3,}|_{3,})\s*", ln):
                notes["分隔线（---）去掉了"] = notes.get("分隔线（---）去掉了", 0) + 1
                continue
            m = re.match(r"^\s*(#{1,6})(?=[\u4e00-\u9fff\dA-Z])", ln)
            if m:
                ln = m.group(1) + " " + ln.strip()[len(m.group(1)):]
                notes["标题的 # 后面漏了空格，补上了"] = notes.get("标题的 # 后面漏了空格，补上了", 0) + 1
            if re.match(r"^\s*>\s?", ln):
                ln = re.sub(r"^\s*(?:>\s?)+", "", ln)
                notes["引用块的 > 去掉了，按普通段落排"] = notes.get("引用块的 > 去掉了，按普通段落排", 0) + 1
            new = re.sub(r"(?<![!\\])\[([^\[\]^][^\[\]]*)\]\((?:https?://|www\.|mailto:)[^()\s]*\)", r"\1", ln)
            if new != ln:
                ln = new
                notes["[文字](网址) 链接只留了文字"] = notes.get("[文字](网址) 链接只留了文字", 0) + 1
            bare = re.sub(r"`[^`]*`|\\\*|\$[^$]*\$", "", ln)
            if TOKEN.sub("", bare).count("**") == 1 and not re.search(r"\*\*\s*(?:[pP]\s*[<＜]|[、，,表])|[\d)）]\*\*", bare):
                self.rep.warn(f"“{ln.strip()[:20]}…”里的 ** 不成对，星号原样留在了正文里")
            out.append(ln)
        for k, n in notes.items():
            self.rep.count("Markdown 写法：" + k, n)
        self.lines = out

    def order_parts(self):
        """各部分没按装订顺序写的（如致谢写在最前面），按规范的顺序排好再生成。"""
        def rank(title):
            key = norm(title).lower()
            return 0 if key in ("摘要", "中文摘要", "内容摘要") else 1 if key in ("abstract", "英文摘要") else 3 if key == "参考文献" \
                else 4 if key.startswith("附录") else 5 if key in ("致谢", "谢辞") else 2
        parts, fence = [[-1, "", []]], None
        for ln in self.lines:
            if fence:
                fence = None if closes_fence(ln, fence) else fence
            else:
                fence = open_fence(ln)
                m = None if fence else re.match(r"^\s*#\s+(.*?)(?:\s+#+)?\s*$", ln)
                if m:
                    parts.append([rank(m.group(1)), m.group(1), []])
            parts[-1][2].append(ln)
        for k, name in ((0, "摘要"), (1, "Abstract"), (3, "参考文献"), (5, "致谢")):
            if sum(1 for p in parts if p[0] == k) > 1:
                self.rep.warn(f"“# {name}”写了不止一次，请合并成一处")
        want = sorted(parts, key=lambda p: p[0])
        if want != parts:
            self.rep.count("各部分按装订顺序排列（摘要、Abstract、正文、参考文献、附录、致谢；原稿是："
                           + "、".join(p[1][:10] for p in parts[1:]) + "）")
            self.lines = [ln for p in want for ln in p[2]]

    def build(self):
        self.parse_meta()
        self.cover()
        self.declaration()
        m = self.meta
        sec, kw_done, pending_caption, pending_unit = "pre", False, None, None
        self.clean_markdown()
        self.order_parts()
        i, lines = 0, self.lines

        def close():
            nonlocal kw_done
            if sec == "zh" and not kw_done and m.get("keywords"):
                self.para("zh_keywords", "关键词：" + m["keywords"], inline=False)
            if sec == "en" and not kw_done and m.get("keywords_en"):
                self.para("en_keywords", "Key Words: " + m["keywords_en"], inline=False)
            kw_done = False

        while i < len(lines):
            raw = lines[i]
            ln = raw.strip()
            i += 1
            fence = open_fence(raw)
            if fence:                      # 代码块：先于标题判断，代码里以 # 开头的行不是标题
                indent = len(raw) - len(raw.lstrip(" "))
                code = []
                while i < len(lines) and not closes_fence(lines[i], fence):
                    t = lines[i].expandtabs(4).rstrip()
                    code.append(t[min(indent, len(t) - len(t.lstrip(" "))):])
                    i += 1
                if i >= len(lines):
                    self.rep.warn(f"代码块（{fence}）没有结束的 {fence}，一直算到了文件末尾，请检查")
                i += 1
                while code and not code[-1].strip():
                    code.pop()
                while code and not code[0].strip():
                    code.pop(0)
                if sec == "pre":
                    self.rep.warn("第一个“# 标题”之前的代码块被忽略")
                else:
                    self.code_block(code)
                continue
            if not ln:
                continue
            h = re.match(r"^(#{1,6})\s+(.*?)(?:\s+#+)?$", ln)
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
                        self.para("en_title", m.get("title_en", ""), inline=False)
                        self.para("en_abs_heading", "Abstract", inline=False)
                    elif key == "参考文献":
                        sec = "refs"
                        self.para("ref_heading", "参考文献", inline=False)
                    elif key.startswith("附录"):
                        sec = "appendix"
                        self.appendix_no += 1
                        self.fig = self.tbl = self.eq = 0
                        a = re.match(r"^附\s*录\s*([0-9A-Za-z一二三四五六七八九十]{0,3})\s*[:：、.．]?\s*(.*)$", title)
                        self.para("appendix_heading", "附录" + a.group(1), inline=False)
                        if a.group(2):         # “# 附录1 调查问卷”：附录标题另起一行（规范）
                            self.para("appendix_title", a.group(2))
                    elif key in ("致谢", "谢辞"):
                        sec = "ack"
                        self.appendix_no = 0
                        self.para("ack_heading", "致　谢", inline=False)
                    else:
                        sec = "body"
                        self.para("h1", title)
                elif sec == "body" and lv in (2, 3):
                    self.para("h%d" % lv, title)
                elif sec == "appendix" and lv == 2 and self.blocks[-1].role == "appendix_heading":
                    self.para("appendix_title", title)
                elif sec == "appendix" and lv == 2:
                    self.para("app_sub", title)
                else:
                    if lv in (2, 3):
                        self.rep.warn(f"“{ln[:20]}”写在第一个“# 章”之前或摘要、参考文献、致谢里，按普通段落排了；是正文标题就先写它所属的“# 章”")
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
            imgs = list(IMAGE.finditer(ln))
            if imgs and not IMAGE.sub("", ln).strip():
                # 一行写几张图就左右并排：每张都写了图题 → 各自编号、图题在各自下方；
                # 只有第一张写了图题 → 共用这一个图题
                spec = [(g.group(1).strip(), g.group(2).strip(), self.image_width(g)) for g in imgs]
                if len(spec) > 1 and all(c for c, _, _ in spec):
                    self.figure_row(spec)
                else:
                    if sum(1 for c, _, _ in spec if c) > 1:
                        self.rep.warn(f"一行里的 {len(spec)} 张图只有部分写了图题，按共用一个图题“{spec[0][0]}”排"
                                      "（要各自有图题，就每张都写上）")
                    self.figure(next((c for c, _, _ in spec if c), ""), [(p_, w_) for _, p_, w_ in spec])
                continue
            cap = re.match(r"^(?:表|Table)\s*[:：]\s*(.*)$", ln, re.I)
            j = skip_blank(lines, i)
            unit = UNIT_LINE.match(lines[j].strip()) if cap and j < len(lines) else None
            if unit:                       # 表题下一行的“单位：万元”：放到表的右上方
                j = skip_blank(lines, j + 1)
            if cap and j < len(lines) and lines[j].strip().startswith("|"):   # 表题和表格之间空了行也认
                pending_caption, pending_unit, i = cap.group(1).strip(), unit and unit.group(0), j
                continue
            if ln.startswith("|"):
                rows = []
                i -= 1
                while i < len(lines) and lines[i].strip().startswith("|"):
                    cells = split_row(lines[i])
                    if not all(re.fullmatch(r":?-{2,}:?", c) for c in cells):
                        rows.append(cells)
                    i += 1
                self.table(pending_caption, rows, pending_unit)
                pending_caption = pending_unit = None
                while True:                # 表注（可以有几条，和表格之间空了行也认）
                    j = skip_blank(lines, i)
                    nxt = lines[j].strip() if j < len(lines) else ""
                    if not re.match(r"^(?:附注[:：]|注[:：\d]|说明[:：]|资料来源|数据来源|来源[:：])", nxt) \
                            and not SIG_NOTE.match(nxt):    # “***p<0.001，**p<0.01”“***、**、*分别表示……”
                        break
                    self.para("tbl_note", nxt)
                    i = j + 1
                continue
            if ln.startswith("$$"):
                buf, at = ln[2:], i
                while not buf.rstrip().endswith("$$") and i < len(lines) and not re.match(r"^\s*(?:#{1,6}\s|```|~~~|\$\$.+|!\[)", lines[i]):
                    buf += " " + lines[i].strip()
                    i += 1
                if not buf.rstrip().endswith("$$"):      # 没有结束的 $$：只把这一行当公式，后面的照常排
                    buf, i = ln[2:], at
                    self.rep.warn(f"公式“{ln[:24]}”没有结束的 $$，只把这一行当成公式，请检查")
                self.equation(buf.rstrip().removesuffix("$$").strip())
                continue
            self.para("body", re.sub(r"^[-*+]\s+", "", ln))
        close()
        unused = [k for k in self.footnotes if k not in self.used_notes]
        if unused:
            self.rep.warn(f"脚注 {'、'.join(f'[^{k}]' for k in unused)} 定义了但正文里没有用到，没有输出")
        blocks = xf.format_document(self.doc, self.blocks, self.rep)
        for om in xf.slant_variables(blocks):
            omml.conform(om)
        xf.italic_variables(blocks, self.rep)
        return blocks


SIG_NOTE = re.compile(r"^[*＊]{1,3}\s*(?:[pP]\s*[<＜≤]|[、,，]\s*[*＊]|(?:分别)?表示(?=\s|[pP\d]|在|通过|达到|显著|系数|结果))")   # 表格下面解释显著性星号的表注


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
    if _deps.busy(a.output):
        sys.exit(_deps.busy(a.output))
    os.makedirs(os.path.dirname(os.path.abspath(a.output)), exist_ok=True)
    b.doc.save(a.output)
    report = b.rep.to_markdown("论文生成报告")
    with open(a.report or os.path.splitext(a.output)[0] + "_格式报告.md", "w", encoding="utf-8") as fh:
        fh.write(report)
    print(report)
    print(f"已输出：{a.output}")
    print("下一步：python word_tools.py refresh <输出文件> --pdf <x.pdf> --preview <目录>  （生成目录页码并预览）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
