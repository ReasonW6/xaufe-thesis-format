# -*- coding: utf-8 -*-
"""LaTeX 公式 → Word 原生公式（OMML）。

只用标准库和 lxml，不依赖 Office。覆盖毕业论文里常见的写法：
上下标、分式、根式、求和/连乘/积分（带上下限）、极限、函数名、括号（\\left \\right 与自动配对）、
重音（\\hat \\bar \\vec …）、矩阵和分段函数（matrix / pmatrix / bmatrix / vmatrix / cases / aligned）、
希腊字母和常用运算符、\\mathrm \\mathbf \\mathbb \\text 等字体命令。

按《撰写规范》：代表变量的字母用斜体（OMML 默认），微分号 d、圆周率 π、自然底数 e、矩阵转置 T 用正体
——这几个按位置自动识别（积分里的 dx、分式里的 dy/dx、e 的上标、上标单独的 T），也可以用 \\mathrm{} 明确写。
规范还要求“公式中的字体字号要与正文中的一致”：字母、数字用 Times New Roman（conform 处理，生成的公式和原稿里的
Word 公式都适用），运算符、括号、求和号这些正文字体里没有或不配套的符号仍用 Word 的公式字体。

  latex_to_omath(src)            -> <m:oMath>（行内公式）
  latex_to_omath_para(src)       -> <m:oMathPara>（独立成行的公式，显示模式）
  text_to_latex(segments)        -> 把 Word 里的文字公式（带上下标格式的 run）转成 LaTeX，再交给上面两个函数
"""
import copy
import re

from lxml import etree

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def M(tag):
    return "{%s}%s" % (M_NS, tag)


def Wq(tag):
    return "{%s}%s" % (W_NS, tag)


class LatexError(ValueError):
    pass


# ───────────────────────── 符号表 ─────────────────────────

GREEK = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ϵ", "varepsilon": "ε", "zeta": "ζ",
    "eta": "η", "theta": "θ", "vartheta": "ϑ", "iota": "ι", "kappa": "κ", "lambda": "λ", "mu": "μ", "nu": "ν",
    "xi": "ξ", "pi": "π", "varpi": "ϖ", "rho": "ρ", "varrho": "ϱ", "sigma": "σ", "varsigma": "ς", "tau": "τ",
    "upsilon": "υ", "phi": "ϕ", "varphi": "φ", "chi": "χ", "psi": "ψ", "omega": "ω",
    "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ", "Xi": "Ξ", "Pi": "Π", "Sigma": "Σ",
    "Upsilon": "Υ", "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω",
}

SYMBOLS = {
    # 运算符与关系
    "cdot": "⋅", "times": "×", "div": "÷", "pm": "±", "mp": "∓", "ast": "∗", "star": "⋆", "circ": "∘",
    "bullet": "∙", "oplus": "⊕", "otimes": "⊗", "odot": "⊙",
    "leq": "≤", "le": "≤", "geq": "≥", "ge": "≥", "neq": "≠", "ne": "≠", "approx": "≈", "equiv": "≡",
    "sim": "∼", "simeq": "≃", "cong": "≅", "propto": "∝", "ll": "≪", "gg": "≫", "doteq": "≐",
    "leqslant": "⩽", "geqslant": "⩾",
    "in": "∈", "notin": "∉", "ni": "∋", "subset": "⊂", "supset": "⊃", "subseteq": "⊆", "supseteq": "⊇",
    "cup": "∪", "cap": "∩", "setminus": "∖", "emptyset": "∅", "varnothing": "∅",
    "forall": "∀", "exists": "∃", "neg": "¬", "lnot": "¬", "land": "∧", "wedge": "∧", "lor": "∨", "vee": "∨",
    "to": "→", "rightarrow": "→", "leftarrow": "←", "gets": "←", "leftrightarrow": "↔", "Rightarrow": "⇒",
    "Leftarrow": "⇐", "Leftrightarrow": "⇔", "implies": "⇒", "iff": "⇔", "mapsto": "↦", "uparrow": "↑",
    "downarrow": "↓", "longrightarrow": "⟶", "Longrightarrow": "⟹",
    "infty": "∞", "partial": "∂", "nabla": "∇", "prime": "′", "angle": "∠", "perp": "⊥", "parallel": "∥",
    "mid": "∣", "triangle": "△", "therefore": "∴", "because": "∵", "degree": "°",
    "ldots": "…", "dots": "…", "cdots": "⋯", "vdots": "⋮", "ddots": "⋱",
    "hbar": "ℏ", "ell": "ℓ", "Re": "ℜ", "Im": "ℑ", "aleph": "ℵ",
    "langle": "⟨", "rangle": "⟩", "lceil": "⌈", "rceil": "⌉", "lfloor": "⌊", "rfloor": "⌋",
    "vert": "|", "Vert": "‖", "lbrace": "{", "rbrace": "}",
}

# \not 后面的关系符：用现成的否定符号（组合用的 U+0338 在 Cambria Math 里显示成“=/”）
NEGATED = {"=": "≠", "∈": "∉", "<": "≮", ">": "≯", "≡": "≢", "⊂": "⊄", "⊃": "⊅", "⊆": "⊈", "⊇": "⊉",
           "≤": "≰", "≥": "≱", "∼": "≁", "≈": "≉", "∣": "∤", "∥": "∦", "∃": "∄"}

NARY = {"sum": "∑", "prod": "∏", "coprod": "∐", "int": "∫", "iint": "∬", "iiint": "∭", "oint": "∮",
        "bigcup": "⋃", "bigcap": "⋂", "bigoplus": "⨁", "bigotimes": "⨂"}
INTEGRALS = {"∫", "∬", "∭", "∮"}

# 带下方极限的函数名（lim x→0）
LIMFUNC = {"lim", "max", "min", "sup", "inf", "limsup", "liminf", "argmax", "argmin"}
FUNCS = {"sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh",
         "coth", "log", "ln", "lg", "exp", "det", "dim", "ker", "deg", "arg", "gcd", "Pr", "hom", "rank",
         "tr", "var", "cov", "Var", "Cov", "sgn", "mod"}

ACCENTS = {"hat": "\u0302", "widehat": "\u0302", "tilde": "\u0303", "widetilde": "\u0303", "bar": "\u0305",
           "vec": "\u20D7", "dot": "\u0307", "ddot": "\u0308", "check": "\u030C", "breve": "\u0306",
           "acute": "\u0301", "grave": "\u0300", "overrightarrow": "\u20D7"}

SPACES = {",": "\u2009", ":": "\u2005", ";": "\u2005", " ": " ", "quad": "\u2003", "qquad": "\u2003\u2003",
          "enspace": "\u2002", "thinspace": "\u2009", "!": ""}

ESCAPED = {"{": "{", "}": "}", "%": "%", "$": "$", "&": "&", "#": "#", "_": "_", "|": "‖"}

# 括号命令（\left\langle 之类）
DELIM_CMD = {"langle": "⟨", "rangle": "⟩", "lceil": "⌈", "rceil": "⌉", "lfloor": "⌊", "rfloor": "⌋",
             "vert": "|", "Vert": "‖", "lbrace": "{", "rbrace": "}", "{": "{", "}": "}", "|": "‖"}

FONT_CMDS = {"mathrm": "p", "rm": "p", "operatorname": "p", "mathbf": "b", "bf": "b", "boldsymbol": "bi",
             "bm": "bi", "mathit": "i", "mathsf": "p", "mathtt": "p", "mathbb": "double-struck",
             "mathcal": "script", "mathscr": "script", "mathfrak": "fraktur"}
TEXT_CMDS = {"text", "textrm", "mbox", "textnormal", "textit", "textbf", "hbox"}

# 公式里遇到这些就算一个“项”结束了（求和号、函数作用范围到这里为止）
TERM_BREAK = set("+-=<>,;") | {"−", "±", "∓", "≤", "≥", "≠", "≈", "≡", "∼", "≃", "≅", "∝", "→", "←", "↔",
                                "⇒", "⇐", "⇔", "⩽", "⩾", "∈", "∉", "⊂", "⊃", "⊆", "⊇", "≪", "≫", "↦", "⟶",
                                "⟹", "\u2003"}

STOP_TOKENS = ("}", "&", "\\\\", "\\right", "\\end", "\\middle")   # 结束当前一串项的记号（不消耗）

CJK = re.compile(r"[\u2E80-\u9FFF\uF900-\uFAFF\uFF00-\uFFEF\u3000-\u303F“”‘’]")


# ───────────────────────── 词法 ─────────────────────────

_TOKEN = re.compile(r"\\[A-Za-z]+\*?|\\.|\d+(?:\.\d+)?|\s+|.", re.S)


def tokenize(src):
    """返回 [(记号, 起点, 终点)]，空白不算记号（\\text{} 里的空格回原串里取）。"""
    return [(m.group(0), m.start(), m.end()) for m in _TOKEN.finditer(src) if not m.group(0).isspace()]


# ───────────────────────── 节点（先建树，最后转 XML）─────────────────────────

class Run:
    __slots__ = ("text", "sty", "scr", "nor", "aln")

    def __init__(self, text, sty=None, scr=None, nor=False, aln=False):
        self.text, self.sty, self.scr, self.nor, self.aln = text, sty, scr, nor, aln


class Node:
    """kind: f / rad / sub / sup / subsup / nary / func / limlow / d / acc / bar / m / eqarr / group / groupchr"""
    __slots__ = ("kind", "a")

    def __init__(self, kind, **a):
        self.kind, self.a = kind, a


def _letter(item):
    return isinstance(item, Run) and item.sty is None and not item.nor and len(item.text) == 1 and item.text.isalpha()


def _breaks_term(t):
    if t in TERM_BREAK or t in ("\\pm", "\\mp", "\\quad", "\\qquad"):
        return True
    return t.startswith("\\") and SYMBOLS.get(t[1:]) in TERM_BREAK


# ───────────────────────── 语法 ─────────────────────────

class Parser:
    def __init__(self, src, unknown=None):
        self.src = src
        # unknown 是列表时：不认识的命令按原样当正体文字放进公式、记下命令名，其余部分照常转换；
        # 是 None 时遇到就报错（调用方整串退回原文）
        self.unknown = unknown
        self.spans = tokenize(src)
        self.toks = [t for t, _, _ in self.spans]
        self.i = 0

    def peek(self, k=0):
        j = self.i + k
        return self.toks[j] if j < len(self.toks) else None

    def next(self):
        t = self.peek()
        self.i += 1
        return t

    def expect(self, t):
        if self.peek() != t:
            raise LatexError(f"缺少 “{t}”（在第 {self.i + 1} 个记号附近）")
        self.i += 1

    # 读一个参数：{…} 或单个记号
    def arg(self, font=None):
        t = self.peek()
        if t is None:
            raise LatexError("命令缺少参数")
        if t == "{":
            self.next()
            items = self.expr(stop={"}"}, font=font)
            self.expect("}")
            return items
        return self.atom_with_scripts(font=font)

    def raw_arg(self):
        """读 {…} 原样文本（\\text、\\begin 的环境名用）。"""
        self.expect("{")
        depth, out = 1, []
        while True:
            t = self.next()
            if t is None:
                raise LatexError("花括号没有闭合")
            if t == "{":
                depth += 1
            elif t == "}":
                depth -= 1
                if depth == 0:
                    break
            out.append(t)
        return out

    def optional(self):
        if self.peek() != "[":
            return None
        self.next()
        items = self.expr(stop={"]"})
        self.expect("]")
        return items

    def expr(self, stop=(), font=None, term=False):
        """读一串项，直到 stop 里的记号（不消耗）。term=True 时遇到 + - = 等也停（求和号的作用范围）。"""
        items = []
        while True:
            t = self.peek()
            if t is None or t in stop or t in STOP_TOKENS:
                break
            if term and items and _breaks_term(t):
                break
            got = self.atom_with_scripts(font=font)
            if got is None:
                continue
            items.extend(got if isinstance(got, list) else [got])
        return items

    def atom_with_scripts(self, font=None):
        base = self.atom(font=font)
        if base is None:
            return None
        if isinstance(base, Node) and base.kind in ("naryop", "limop", "funcop"):
            return self.finish_operator(base, font)
        sub = sup = None
        while self.peek() in ("^", "_", "'"):
            t = self.next()
            if t == "'":
                prime = [Run("′")]
                while self.peek() == "'":
                    self.next()
                    prime[0].text += "′"
                sup = (sup or []) + prime
            elif t == "^":
                sup = (sup or []) + self.script_arg()
            else:
                sub = (sub or []) + self.script_arg()
        if sub is None and sup is None:
            return base
        base_items = base if isinstance(base, list) else [base]
        if isinstance(base, Node) and base.kind == "groupchr":
            # \underbrace{…}_{说明}：说明写在括号正下方 / 正上方，不是右下角的下标
            node = base
            if sub is not None:
                node = Node("limlow", e=[node], lim=sub)
            if sup is not None:
                node = Node("limupp", e=[node], lim=sup)
            return node
        if sup is not None:
            # 规范：自然底数 e、转置 T 用正体
            if len(base_items) == 1 and isinstance(base_items[0], Run) and base_items[0].text == "e" \
                    and base_items[0].sty is None and not base_items[0].nor:
                base_items[0].sty = "p"
            if len(sup) == 1 and isinstance(sup[0], Run) and sup[0].text == "T" and sup[0].sty is None:
                sup[0].sty = "p"
        if sub is not None and sup is not None:
            return Node("subsup", e=base_items, sub=sub, sup=sup)
        if sub is not None:
            return Node("sub", e=base_items, sub=sub)
        return Node("sup", e=base_items, sup=sup)

    def script_arg(self):
        t = self.peek()
        if t == "{":
            self.next()
            items = self.expr(stop={"}"})
            self.expect("}")
            return items
        if t is None:
            raise LatexError("^ 或 _ 后面缺少内容")
        a = self.atom()
        return a if isinstance(a, list) else [a]

    def finish_operator(self, node, font):
        """求和/积分/极限/函数名：先读上下限，再读作用范围。"""
        sub = sup = None
        while self.peek() in ("^", "_", "\\limits", "\\nolimits"):
            t = self.next()
            if t in ("\\limits", "\\nolimits"):
                node.a["loc"] = "undOvr" if t == "\\limits" else "subSup"
                continue
            if t == "^":
                sup = self.script_arg()
            else:
                sub = self.script_arg()
        if node.kind == "naryop":
            e = self.expr(font=font, term=True)
            if node.a["chr"] in INTEGRALS:
                _upright_differentials(e)
            return Node("nary", chr=node.a["chr"], loc=node.a.get("loc"), sub=sub, sup=sup, e=e)
        name = node.a["name"]
        if node.kind == "limop":
            fname = [Node("limlow", e=[Run(name, sty="p")], lim=sub)] if sub else [Run(name, sty="p")]
            if sup:
                fname = [Node("sup", e=fname, sup=sup)]
            return Node("func", fname=fname, e=self.expr(font=font, term=True))
        fname = [Run(name, sty="p")]
        if sub and sup:
            fname = [Node("subsup", e=fname, sub=sub, sup=sup)]
        elif sub:
            fname = [Node("sub", e=fname, sub=sub)]
        elif sup:
            fname = [Node("sup", e=fname, sup=sup)]
        arg = self.atom_with_scripts(font=font) if self.peek() not in (None, "}", "&", "\\\\", "\\right") else None
        e = [] if arg is None else (arg if isinstance(arg, list) else [arg])
        return Node("func", fname=fname, e=e)

    def paren(self, open_, close, font):
        """自动配对的 ( ) [ ]：配上了做成可伸缩括号，配不上就当普通字符。"""
        start = self.i
        try:
            items = self.expr(stop={close}, font=font)
        except LatexError:
            items = None
        if items is not None and self.peek() == close:
            self.next()
            return Node("d", beg=open_, end=close, items=[items])
        self.i = start
        return Run(open_, sty=_sty(font, open_))

    def atom(self, font=None):
        t = self.next()
        if t is None:
            return None
        if t == "{":
            items = self.expr(stop={"}"}, font=font)
            self.expect("}")
            return Node("group", items=items) if len(items) != 1 else items[0]
        if t in ("(", "["):
            return self.paren(t, ")" if t == "(" else "]", font)
        if t == "~":
            return Run("\u00A0")
        if t == "-":
            return Run("−")
        if t == "*":
            return Run("∗")
        if t.startswith("\\"):
            return self.command(t[1:], font)
        if CJK.search(t):
            return Run(t, nor=True)
        return Run(t, sty=_sty(font, t), scr=_scr(font))

    def command(self, name, font):
        if name in GREEK:
            ch = GREEK[name]
            sty = _sty(font, ch)
            if name == "pi" and sty is None:
                sty = "p"   # 规范：圆周率 π 用正体
            return Run(ch, sty=sty)
        if name in SYMBOLS:
            return Run(SYMBOLS[name])
        if name in SPACES:
            return Run(SPACES[name]) if SPACES[name] else None
        if name in ESCAPED:
            return Run(ESCAPED[name])
        if name in NARY:
            return Node("naryop", chr=NARY[name], loc=None)
        if name in LIMFUNC:
            return Node("limop", name=name)
        if name in FUNCS:
            return Node("funcop", name=name)
        if name in ("frac", "dfrac", "tfrac", "cfrac"):
            num, den = self.arg(font), self.arg(font)
            _upright_d_fraction(num, den)
            return Node("f", num=num, den=den, typ=None)
        if name == "binom":
            num, den = self.arg(font), self.arg(font)
            return Node("d", beg="(", end=")", items=[[Node("f", num=num, den=den, typ="noBar")]])
        if name == "sqrt":
            deg = self.optional()
            return Node("rad", deg=deg, e=self.arg(font))
        if name in ACCENTS:
            return Node("acc", chr=ACCENTS[name], e=self.arg(font))
        if name in ("overline", "underline"):
            return Node("bar", pos="top" if name == "overline" else "bot", e=self.arg(font))
        if name in ("overbrace", "underbrace"):
            node = Node("groupchr", chr="⏞" if name == "overbrace" else "⏟",
                        pos="top" if name == "overbrace" else "bot", e=self.arg(font))
            return node
        if name in FONT_CMDS:
            return self.arg(font=FONT_CMDS[name])
        if name in TEXT_CMDS:
            text = re.sub(r"\\([{}%$&#_ ])", r"\1", self.raw_text()).replace("~", "\u00A0")
            return Run(text, nor=True, sty="b" if name == "textbf" else "i" if name == "textit" else None)
        if name == "left":
            return self.left(font)
        if name == "begin":
            return self.environment(font)
        if name in ("displaystyle", "textstyle", "limits", "nolimits", "nonumber", "notag", "label", "tag"):
            if name in ("label", "tag"):
                self.raw_arg()
            return None
        if name in ("big", "Big", "bigg", "Bigg", "bigl", "bigr", "Bigl", "Bigr", "biggl", "biggr"):
            return None   # 尺寸提示，交给 Word
        if name == "not":
            nxt = self.atom(font)
            if isinstance(nxt, Run):
                nxt.text = NEGATED.get(nxt.text, nxt.text + "\u0338")
            return nxt
        if name in ("mathop",):
            return self.arg(font="p")
        if self.unknown is not None:
            self.unknown.append("\\" + name)
            return Run("\\" + name, sty="p")
        raise LatexError(f"不认识的命令 \\{name}")

    def raw_text(self):
        """{…} 里的原文（保留空格），\\text{} 用。"""
        if self.peek() != "{":
            raise LatexError("\\text 后缺少 {")
        start = self.spans[self.i][2]
        self.raw_arg()
        end = self.spans[self.i - 1][1]
        return self.src[start:end]

    def delim(self):
        t = self.next()
        if t is None:
            raise LatexError("\\left / \\right 后缺少括号")
        if t == ".":
            return ""
        if t.startswith("\\"):
            n = t[1:]
            if n in DELIM_CMD:
                return DELIM_CMD[n]
            raise LatexError(f"不认识的括号 {t}")
        return {"<": "⟨", ">": "⟩"}.get(t, t)

    def left(self, font):
        beg = self.delim()
        parts = [self.expr(font=font)]
        while self.peek() == "\\middle":
            self.next()
            self.delim()
            parts.append(self.expr(font=font))
        self.expect("\\right")
        end = self.delim()
        return Node("d", beg=beg, end=end, items=parts)

    def environment(self, font):
        env = "".join(self.raw_arg()).rstrip("*")
        if env in ("array", "alignat", "alignedat"):
            self.raw_arg()   # 列格式 / 对齐组数
        rows, row = [], []
        while True:
            t = self.peek()
            if t is None:
                raise LatexError(f"\\begin{{{env}}} 没有 \\end")
            if t == "\\end":
                self.next()
                self.raw_arg()
                break
            cell = self.expr(font=font)
            row.append(cell)
            t = self.peek()
            if t == "&":
                self.next()
            elif t == "\\\\":
                self.next()
                rows.append(row)
                row = []
        if row and any(row):
            rows.append(row)
        if env in ("aligned", "align", "split", "eqnarray", "alignat", "alignedat") and any(len(r) > 1 for r in rows):
            # 按 & 对齐：排成无边框的矩阵，列交替右对齐、左对齐，列间距 0，两列的分界就是对齐点。
            # 不用 eqArr + m:aln：Word 另存时只保留第一行的对齐点，后面各行就对不齐了。
            ncol = max(len(r) for r in rows)
            jc = ["right", "center", "left"] if env == "eqnarray" and ncol == 3 else \
                ["right" if j % 2 == 0 else "left" for j in range(ncol)]
            for r in rows:
                for j in range(1, len(r)):
                    if not r[j]:
                        continue
                    if jc[j] == "left":
                        # 列间距是 0，单元格开头的“=”会丢掉左边的间距：补一个四分之一字宽的空格（≈单行公式里的间距）
                        r[j] = [Run("\u2005")] + r[j]
                    elif env != "eqnarray" and j % 2 == 0:
                        r[j] = [Run("\u2003\u2003")] + r[j]   # alignat 的多组对齐：组与组之间空两个字宽
            return Node("m", rows=rows, jc=jc, gap=0)
        if env in ("aligned", "align", "split", "gathered", "gather", "eqnarray", "alignat"):
            return Node("eqarr", rows=[_join_aligned(r) for r in rows])
        if env in ("cases", "dcases"):
            return Node("d", beg="{", end="", items=[[Node("eqarr", rows=[_join_cases(r) for r in rows])]])
        mat = Node("m", rows=rows)
        wrap = {"pmatrix": ("(", ")"), "bmatrix": ("[", "]"), "Bmatrix": ("{", "}"), "vmatrix": ("|", "|"),
                "Vmatrix": ("‖", "‖")}.get(env)
        return Node("d", beg=wrap[0], end=wrap[1], items=[[mat]]) if wrap else mat


def _sty(font, ch):
    if font in ("p", "b", "bi", "i"):
        return font
    if font in ("double-struck", "script", "fraktur"):
        return "p"
    return None


def _scr(font):
    return font if font in ("double-struck", "script", "fraktur") else None


def _upright_differentials(items):
    """积分里的 dx、dt：d 后面紧跟变量、前面不是字母时，d 用正体。"""
    for k, it in enumerate(items):
        if _letter(it) and it.text == "d" and k + 1 < len(items) and _letter(items[k + 1]) \
                and (k == 0 or not _letter(items[k - 1])):
            it.sty = "p"


def _upright_d_fraction(num, den):
    """dy/dx、d²y/dx² 里的 d。"""
    for part in (num, den):
        if not part:
            continue
        first = part[0]
        if isinstance(first, Node) and first.kind == "sup" and len(first.a["e"]) == 1:
            first = first.a["e"][0]
        if _letter(first) and first.text == "d" and len(part) > 1:
            first.sty = "p"


def _join_aligned(cells):
    out = []
    for k, c in enumerate(cells):
        if k and c and isinstance(c[0], Run):
            c[0].aln = True
        elif k and c:
            out.append(Run("", aln=True))
        out.extend(c)
    return out


def _join_cases(cells):
    out = []
    for k, c in enumerate(cells):
        if k:
            out.append(Run("\u2003"))
        out.extend(c)
    return out


# ───────────────────────── 生成 XML ─────────────────────────

MATH_FONT = "Cambria Math"


def _el(tag, parent=None, **attrs):
    el = etree.SubElement(parent, M(tag)) if parent is not None else etree.Element(M(tag), nsmap={"m": M_NS, "w": W_NS})
    for k, v in attrs.items():
        el.set(M(k), str(v))
    return el


def _run_xml(r, parent):
    mr = _el("r", parent)
    text = r.text
    nor = r.nor or bool(CJK.search(text))
    if nor or r.scr or r.sty or r.aln:
        rpr = _el("rPr", mr)
        if nor:
            _el("nor", rpr)
        if r.scr:
            _el("scr", rpr, val=r.scr)
        if r.sty:
            _el("sty", rpr, val=r.sty)
        if r.aln:
            _el("aln", rpr)
    wrpr = etree.SubElement(mr, Wq("rPr"))
    rf = etree.SubElement(wrpr, Wq("rFonts"))
    if nor:   # 公式里的中文、\text{} 文字：宋体 / Times New Roman
        rf.set(Wq("ascii"), "Times New Roman")
        rf.set(Wq("hAnsi"), "Times New Roman")
        rf.set(Wq("eastAsia"), "宋体")
        rf.set(Wq("hint"), "eastAsia")
    else:
        rf.set(Wq("ascii"), MATH_FONT)
        rf.set(Wq("hAnsi"), MATH_FONT)
    t = _el("t", mr)
    t.text = text
    t.set(XML_SPACE, "preserve")


def _items_xml(items, parent):
    for it in items or ():
        if isinstance(it, Run):
            _run_xml(it, parent)
        else:
            _node_xml(it, parent)


def _box(parent, tag, items):
    el = _el(tag, parent)
    _items_xml(items, el)
    return el


def _node_xml(n, parent):
    k, a = n.kind, n.a
    if k == "group":
        _items_xml(a["items"], parent)
    elif k == "f":
        f = _el("f", parent)
        if a.get("typ"):
            _el("type", _el("fPr", f), val=a["typ"])
        _box(f, "num", a["num"])
        _box(f, "den", a["den"])
    elif k == "rad":
        r = _el("rad", parent)
        if not a["deg"]:
            _el("degHide", _el("radPr", r), val="1")
        _box(r, "deg", a["deg"])
        _box(r, "e", a["e"])
    elif k in ("sub", "sup", "subsup"):
        tag = {"sub": "sSub", "sup": "sSup", "subsup": "sSubSup"}[k]
        s = _el(tag, parent)
        _box(s, "e", a["e"])
        if k in ("sub", "subsup"):
            _box(s, "sub", a["sub"])
        if k in ("sup", "subsup"):
            _box(s, "sup", a["sup"])
    elif k == "nary":
        nr = _el("nary", parent)
        pr = _el("naryPr", nr)
        _el("chr", pr, val=a["chr"])
        loc = a.get("loc") or ("subSup" if a["chr"] in INTEGRALS else "undOvr")
        _el("limLoc", pr, val=loc)
        if not a.get("sub"):
            _el("subHide", pr, val="1")
        if not a.get("sup"):
            _el("supHide", pr, val="1")
        _box(nr, "sub", a.get("sub"))
        _box(nr, "sup", a.get("sup"))
        _box(nr, "e", a.get("e"))
    elif k == "func":
        fn = _el("func", parent)
        _box(fn, "fName", a["fname"])
        _box(fn, "e", a["e"])
    elif k in ("limlow", "limupp"):
        ll = _el("limLow" if k == "limlow" else "limUpp", parent)
        _box(ll, "e", a["e"])
        _box(ll, "lim", a["lim"])
    elif k == "d":
        d = _el("d", parent)
        pr = _el("dPr", d)
        if a["beg"] != "(":
            _el("begChr", pr, val=a["beg"])
        if a["end"] != ")":
            _el("endChr", pr, val=a["end"])
        if len(a["items"]) > 1:
            _el("sepChr", pr, val="|")
        for part in a["items"]:
            _box(d, "e", part)
    elif k == "acc":
        ac = _el("acc", parent)
        _el("chr", _el("accPr", ac), val=a["chr"])
        _box(ac, "e", a["e"])
    elif k == "bar":
        b = _el("bar", parent)
        _el("pos", _el("barPr", b), val=a["pos"])
        _box(b, "e", a["e"])
    elif k == "groupchr":
        g = _el("groupChr", parent)
        pr = _el("groupChrPr", g)
        _el("chr", pr, val=a["chr"])
        _el("pos", pr, val=a["pos"])
        _el("vertJc", pr, val="bot" if a["pos"] == "top" else "top")
        _box(g, "e", a["e"])
    elif k == "m":
        rows = a["rows"]
        ncol = max(len(r) for r in rows) if rows else 1
        m = _el("m", parent)
        mpr = _el("mPr", m)
        if a.get("gap") is not None:
            _el("cGpRule", mpr, val=3)       # 3 = 列间距取 cGp 的固定值（默认的单倍间距太宽）
            _el("cGp", mpr, val=a["gap"])   # mPr 里 cGpRule、cGp 要在 mcs 前面
        mcs = _el("mcs", mpr)
        jcs = a.get("jc")          # 每列各自的对齐；没给就所有列居中
        for jc in jcs or ["center"]:
            mcpr = _el("mcPr", _el("mc", mcs))
            _el("count", mcpr, val=1 if jcs else ncol)
            _el("mcJc", mcpr, val=jc)
        for r in rows:
            mr = _el("mr", m)
            for j in range(ncol):
                _box(mr, "e", r[j] if j < len(r) else [])
    elif k == "eqarr":
        ea = _el("eqArr", parent)
        for r in a["rows"]:
            _box(ea, "e", r)
    else:
        raise LatexError(f"内部错误：未知节点 {k}")


# —— 字体与正文一致 ——
TEXT_FONT = "Times New Roman"
FUNCTIONS = {"sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh", "log", "ln",
             "lg", "exp", "lim", "max", "min", "sup", "inf", "arg", "argmax", "argmin", "det", "dim", "ker", "gcd", "mod",
             "sgn", "sign", "tr", "rank", "diag", "Re", "Im", "Pr", "Var", "Cov", "softmax", "sigmoid"}
_LETTER = re.compile(r"[A-Za-z\u0370-\u03ff]")
_PIECES = re.compile(r"[A-Za-z]+|[\u0370-\u03ff]+|\d+(?:\.\d+)?|[^A-Za-z\u0370-\u03ff\d]+")


def _sty_of(r):
    e = r.find(M("rPr") + "/" + M("sty"))
    return e.get(M("val")) if e is not None else "i"


def _run_text(r):
    return "".join(t.text or "" for t in r.findall(M("t")))


def merge_runs(om):
    """相邻、格式相同的公式文字并成一个 run：Word 会把“TP”拆成几个 run，不并起来认不出是一个缩写。"""
    def sig(r):
        rp, wr = r.find(M("rPr")), r.find(Wq("rPr"))
        s = b"" if rp is None else etree.tostring(rp, with_tail=False)
        if rp is not None and rp.find(M("nor")) is not None and wr is not None:
            s += etree.tostring(wr, with_tail=False)      # “普通文本”的斜体写在 w:rPr 里，不同的不能并
        return s
    for r in list(om.iter(M("r"))):
        n = r.getnext()
        while n is not None and n.tag == M("r") and sig(n) == sig(r) and r.getparent() is not None \
                and not any(x.tag not in (M("rPr"), Wq("rPr"), M("t")) for y in (r, n) for x in y) \
                and n.find(M("rPr") + "/" + M("aln")) is None and r.find(M("t")) is not None:
            t = r.find(M("t"))
            t.text = _run_text(r) + _run_text(n)
            t.set(XML_SPACE, "preserve")
            for x in r.findall(M("t"))[1:]:
                r.remove(x)
            n.getparent().remove(n)
            n = r.getnext()


def _in_integral(r):
    for a in r.iterancestors():
        if a.tag == M("e") and a.getparent().tag == M("nary"):
            ch = a.getparent().find(M("naryPr") + "/" + M("chr"))
            if ch is None or ch.get(M("val")) in INTEGRALS:
                return True
        if a.tag == M("oMath"):
            break
    x = r.getprevious()                     # Word 里被积式常写在积分号后面，不在它的“作用范围”里
    while x is not None:
        if x.tag == M("nary"):
            ch = x.find(M("naryPr") + "/" + M("chr"))
            if ch is None or ch.get(M("val")) in INTEGRALS:
                return True
        x = x.getprevious()
    return False


def _upright_at(r, text, names):
    """这个 run 里哪些位置的字母要用正体：π、转置 T、自然底数 e、微分号 d、函数名、缩写（names）。"""
    up = {k for k, c in enumerate(text) if c == "π"}
    parent = r.getparent()
    alone = len(parent.findall(M("r"))) == 1 and all(c.tag in (M("r"), M("ctrlPr"), M("argPr")) for c in parent)
    if text == "T" and parent.tag == M("sup") and alone and parent.getparent().tag in (M("sSup"), M("sSubSup")):
        up.add(0)                          # 求和号上限的 T（parent 是 nary）是变量，不算转置
    if text == "e" and parent.tag == M("e") and alone and parent.getparent().tag in (M("sSup"), M("sSubSup")):
        up.add(0)
    if "d" in text:
        if _in_integral(r):
            up |= {m.start() for m in re.finditer(r"d(?=[A-Za-z\u03b1-\u03c9](?![A-Za-z])|(?:[a-z]d)+[a-z])", text)}
        if parent.tag in (M("num"), M("den")) and text[0] == "d":
            f = parent.getparent()
            first = ["".join(t.text or "" for t in f.find(M(x)).iter(M("t")))[:1] for x in ("num", "den")]
            if first == ["d", "d"] and r is parent.find(M("r")):
                up.add(0)
    for m in re.finditer(r"[A-Za-z]{2,}", text):
        if m.group(0) in names or m.group(0) in FUNCTIONS:
            up |= set(range(*m.span()))
    return up


def conform(om, names=()):
    """公式字体与正文一致：字母、数字改用 Times New Roman（变量斜体，规范点名的 d、π、e、T 和函数名、缩写正体），
    去掉手工设的字号、颜色。做法是把它们设成公式里的“普通文本”——Word 的公式区只认数学字体，不这样设换不了。
    names：这个公式里当缩写用的多字母（如 TP、Gini）。返回有没有改动。"""
    before = etree.tostring(om)
    merge_runs(om)
    for rPr in om.iter(Wq("rPr")):
        for tag in ("sz", "szCs", "color", "highlight", "shd"):
            for x in rPr.findall(Wq(tag)):
                rPr.remove(x)
    for d in om.iter(M("d")):              # 括号的字体单独写明，否则跟着里面的文字变成斜体
        pr = d.find(M("dPr"))
        if pr is None:
            pr = _el("dPr")
            d.insert(0, pr)
        ctrl = pr.find(M("ctrlPr"))
        if ctrl is None:
            rf = etree.SubElement(etree.SubElement(_el("ctrlPr", pr), Wq("rPr")), Wq("rFonts"))
            rf.set(Wq("ascii"), MATH_FONT)
            rf.set(Wq("hAnsi"), MATH_FONT)
    for r in list(om.iter(M("r"))):
        rp, text = r.find(M("rPr")), _run_text(r)
        if rp is not None and rp.find(M("nor")) is not None:
            rf = r.find(Wq("rPr") + "/" + Wq("rFonts"))
            if rf is not None and rf.get(Wq("ascii")) not in (None, TEXT_FONT):
                rf.set(Wq("ascii"), TEXT_FONT)
                rf.set(Wq("hAnsi"), TEXT_FONT)
            continue
        if not re.search(r"[A-Za-z\u0370-\u03ff\d]", text) or rp is not None and rp.find(M("scr")) is not None:
            continue
        sty, up = _sty_of(r), _upright_at(r, text, names)
        out, at = [], 0
        for seg in _PIECES.findall(text):
            parts = []                     # 同一串字母里，正体和斜体分开
            if _LETTER.match(seg):
                for k, ch in enumerate(seg):
                    ital = "i" in sty and at + k not in up
                    if parts and parts[-1][1] == ital:
                        parts[-1][0] += ch
                    else:
                        parts.append([ch, ital])
            else:
                parts.append([seg, False])
            at += len(seg)
            for piece, ital in parts:
                nr = _el("r")
                if _LETTER.match(piece) or piece[0].isdigit():
                    _el("nor", _el("rPr", nr))
                    wr = etree.SubElement(nr, Wq("rPr"))
                    rf = etree.SubElement(wr, Wq("rFonts"))
                    for a in ("ascii", "hAnsi", "cs"):
                        rf.set(Wq(a), TEXT_FONT)
                    if "b" in sty:
                        etree.SubElement(wr, Wq("b"))
                    if ital:
                        etree.SubElement(wr, Wq("i"))
                else:
                    for x in (rp, r.find(Wq("rPr"))):
                        if x is not None:
                            nr.append(copy.deepcopy(x))
                t = _el("t", nr)
                t.text = piece
                t.set(XML_SPACE, "preserve")
                out.append(nr)
        for tag in ("brk", "aln"):         # 换行、对齐标记只留在第一段上
            mark = rp.find(M(tag)) if rp is not None else None
            if mark is not None:
                for nr in out:
                    for x in nr.findall(M("rPr") + "/" + M(tag)):
                        x.getparent().remove(x)
                out[0].find(M("rPr")).append(copy.deepcopy(mark))      # rp 在，每一段就都有 m:rPr
        for nr in out:
            r.addprevious(nr)
        r.getparent().remove(r)
    # 公式以斜体字母开头时，Word 会把后面的括号、求和号、根号也画斜：用公式自带的“框”（m:box，不显示）包住开头的字母
    first = om[0] if len(om) else None
    if first is not None and first.tag == M("r") and first.find(Wq("rPr") + "/" + Wq("i")) is not None \
            and any(True for _ in om.iter(M("d"), M("nary"), M("rad"))):
        box = _el("box")
        om.insert(0, box)
        _el("e", box).append(first)
    return etree.tostring(om) != before


def parse(src, unknown=None):
    p = Parser(src, unknown)
    items = p.expr()
    if p.peek() is not None:
        raise LatexError(f"多余的 “{p.peek()}”")
    return items


def latex_to_omath(src, unknown=None):
    """unknown：传一个列表，就容忍不认识的命令（原样放进公式，命令名记进列表，由调用方提示）。"""
    om = _el("oMath")
    mark = len(unknown) if unknown is not None else 0
    try:
        items = parse(src, unknown)
    except LatexError:
        # 多行公式直接用 \\ 换行、& 对齐，没写 aligned 环境：补上再试一次
        if ("\\\\" in src or "&" in src) and "\\begin" not in src:
            if unknown is not None:
                del unknown[mark:]
            items = parse("\\begin{aligned}" + src + "\\end{aligned}", unknown)
        else:
            raise
    _items_xml(items, om)
    return om


def latex_to_omath_para(src, jc="center", unknown=None):
    para = _el("oMathPara")
    _el("jc", _el("oMathParaPr", para), val=jc)
    para.append(latex_to_omath(src, unknown))
    return para


def fallback_omath(text):
    """解析失败时：整串当作一个公式文字 run（仍是 Word 公式，可在 Word 里继续编辑）。"""
    om = _el("oMath")
    _run_xml(Run(text), om)
    return om


# ───────────────────────── Word 文字公式 → LaTeX ─────────────────────────

def _esc(s):
    """Word 里手打的公式文字：^ _ { } \\ 按 LaTeX / Word 线性格式的意思理解（x^2、h_{t-1}、\\alpha 都常见），
    中文包进 \\text{}。解析不了时调用方会退回“整串放进一个公式 run”，不会丢字。"""
    out = []
    for ch in s:
        if CJK.search(ch):
            out.append("\\text{%s}" % ch)
        elif ch in "&#":
            out.append("\\" + ch)
        else:
            out.append(ch)
    return "".join(out)


def text_to_latex(segments):
    """segments: [(文字, 'super'|'sub'|None)]，来自 Word 段落的 run。上下标 run 挂到前一个字符上。"""
    out = []
    for text, va in segments:
        if not text:
            continue
        if va in ("superscript", "subscript"):
            out.append(("^" if va == "superscript" else "_") + "{" + _esc(text) + "}")
        else:
            out.append(_esc(text))
    s = "".join(out)
    s = re.sub(r"\\text\{(.)\}(?:\\text\{(.)\})+", lambda m: "\\text{" + "".join(
        re.findall(r"\\text\{(.)\}", m.group(0))) + "}", s)
    return s.strip()
