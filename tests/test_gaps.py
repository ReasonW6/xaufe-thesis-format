# -*- coding: utf-8 -*-
"""封面无标签题目、公式手打编号、正文字体代码、表格列宽、变量斜体、公式字体、符号字体、图表空行、大片空白、最后修改者：逐项造稿子 → fix_thesis → 断言结果和自检。
用法：python test_gaps.py [脚本目录]（默认用仓库里的 scripts）"""
import copy, os, re, subprocess, sys, tempfile
HERE = os.path.dirname(os.path.abspath(__file__))
S = os.path.abspath(sys.argv[1]) if len(sys.argv) > 1 else \
    os.path.join(HERE, "../xaufe-thesis-format/scripts")
sys.path.insert(0, S)
sys.stdout.reconfigure(encoding="utf-8")
from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from docx.shared import Twips
import omml, xufe_format as xf
W, M = xf.W, (lambda t: qn("m:" + t))
TMP = tempfile.mkdtemp()
TITLE = "客户流失预警与留存决策支持系统"
fails = []


def ok(name, cond, extra=""):
    print(("  通过 " if cond else "  ✗失败 ") + name + (f"  → {extra}" if not cond else ""))
    if not cond:
        fails.append(name)


def omath(latex):
    return omml.latex_to_omath_para(latex).find(M("oMath"))


def draft(cover=(TITLE,), abs_title=TITLE, body=lambda d: None):
    d = Document()
    for t in cover:
        d.add_paragraph(t)
    for t in ("学生姓名：张三", "学号：2301", "专业：软件工程", "班级：软件2301", "指导教师：李四", "完成日期：2027年5月8日"):
        d.add_paragraph(t)
    if abs_title:
        d.add_paragraph(abs_title)
    for t in ("摘要", "本文研究客户流失预警。" * 20, "关键词：客户流失；预警；决策", "Customer Churn Early Warning and Retention System",
              "Abstract", "This paper studies customer churn. It returns a list of customers; the model is simple; results are good.",
              "Key Words: churn, warning, decision"):
        d.add_paragraph(t)
    d.add_heading("1 绪论", 1)
    d.add_paragraph("本章介绍背景[1]。")
    body(d)
    d.add_paragraph("参考文献")
    d.add_paragraph("[1] Chen T, Guestrin C. XGBoost: a scalable tree boosting system[C]//Proceedings of KDD. 2016: 785-794.")
    d.add_paragraph("致谢")
    d.add_paragraph("感谢老师。")
    return d


def fix(d, *args):
    a, b = os.path.join(TMP, "a.docx"), os.path.join(TMP, "b.docx")
    d.save(a)
    r = subprocess.run([sys.executable, os.path.join(S, "fix_thesis.py"), a, "-o", b, *args], capture_output=True,
                       text=True, encoding="utf-8", env={**os.environ, "PYTHONIOENCODING": "utf-8"})
    if r.returncode:
        print(r.stderr[-1500:])
        raise SystemExit("修正失败")
    c = subprocess.run([sys.executable, os.path.join(S, "check_format.py"), b, "--orig", a], capture_output=True,
                       text=True, encoding="utf-8", env={**os.environ, "PYTHONIOENCODING": "utf-8"})
    return Document(b), r.stdout, c.stdout


def texts(d):
    return [xf.para_text(p) for p in d.element.body.iter(W("p"))]


def cover_of(d):
    out = []
    for t in texts(d):
        if "独创性" in t:
            break
        out.append(t.strip())
    return "|".join(x for x in out if x)


def check_raw(d):
    """不修正，直接自检（看自检能不能报出来）。"""
    p = os.path.join(TMP, "raw.docx")
    d.save(p)
    return subprocess.run([sys.executable, os.path.join(S, "check_format.py"), p], capture_output=True, text=True,
                          encoding="utf-8", env={**os.environ, "PYTHONIOENCODING": "utf-8"}).stdout


print("一、封面题目没有标签")
d, rep, chk = fix(draft())
ok("一行题目", f"论文题目：|{TITLE}|学生姓名：" in cover_of(d), cover_of(d))
d, rep, chk = fix(draft(cover=("西安财经大学", "本科毕业论文（设计）", "客户流失预警与", "留存决策支持系统")))
ok("两行题目，上面有校名", f"论文题目：|{TITLE}|学生姓名：" in cover_of(d), cover_of(d))
d, rep, chk = fix(draft(abs_title=None))
ok("摘要页没有题目时按位置认，并补到摘要页", f"论文题目：|{TITLE}" in cover_of(d) and texts(d).count(TITLE) == 2, cover_of(d))
d, rep, chk = fix(draft(cover=("信息学院", TITLE), abs_title=None))
ok("认不准的不硬认，提示 --set", "论文题目：|" not in cover_of(d) and "cover_title" in rep, cover_of(d))
ok("自检报出封面没有论文题目", "没有“论文题目：”一行" in chk)
other = draft(abs_title="客户流失预警系统研究")
d, rep, chk = fix(other)
ok("和摘要页题目对不上的不硬认", "论文题目：|" not in cover_of(d) and "cover_title" in rep, cover_of(d))
d, rep, chk = fix(other, "--set", "0=cover_title")
ok("--set cover_title 能补救", f"论文题目：|{TITLE}" in cover_of(d), cover_of(d))
d, rep, chk = fix(draft(cover=("论文题目：" + TITLE,)))
ok("有标签的照旧", f"论文题目：|{TITLE}|学生姓名：" in cover_of(d), cover_of(d))

print("二、公式后面手打编号")


def eqs(d):
    def para(*els):
        p = d.add_paragraph()._p
        for e in els:
            p.append(e if not isinstance(e, str) else xf.make_run(e))
        return p
    para(omath(r"a=\frac{x}{y}"), "        （1）")
    para(omath("b=1"), "\t(2)")
    para("\t", omath("c=1"), "\t（3）")
    mp = omml.latex_to_omath_para("d=1")
    para(mp, " （4）")
    p = para(omath("f=1"), "  （")
    for x in ('<w:bookmarkStart %s w:id="9" w:name="_Ref1"/>', '<w:fldSimple %s w:instr=" SEQ 公式 "><w:r><w:t>5</w:t></w:r></w:fldSimple>',
              '<w:bookmarkEnd %s w:id="9"/>'):
        p.append(parse_xml(x % nsdecls("w")))
    p.append(xf.make_run("）"))
    para(omath("g=1"))
    para("由式", omath("h=1"), "可知（6）")


raw = draft(body=eqs)
ok("自检报出编号没靠右", "没有靠右" in check_raw(raw))
d, rep, chk = fix(raw)
tb = [t for t in d.element.body.iter(W("tbl")) if xf.is_equation_table(t)]
labels = ["".join(x.text or "" for x in t.iter(W("t"))) for t in tb]
ok("五个公式都排成“公式居中 + 编号靠右”", labels == ["（1）", "（2）", "（3）", "（4）", "（5）"], labels)
ok("都按显示模式排", all(t.find(".//" + M("oMathPara")) is not None for t in tb))
ok("编号的书签还在；和手打编号混用的域转成固定文字", tb and tb[-1].find(".//" + W("bookmarkStart")) is not None
   and tb[-1].find(".//" + W("fldSimple")) is None)
ok("没编号的、夹在句子里的公式不动", len(list(d.element.body.iter(M("oMath")))) == 7 and "没有靠右" not in chk, chk[-600:])

print("三、正文字体的代码")
PY = ["import numpy as np", "def score(rows, top_k=3):", "    # 计算流失概率", "    prob = model.predict_proba(rows)[:, 1]", "",
      "    best = prob[1]", "    return prob"]
JAVA = ["public class User {", "    private String name;  // 姓名", "    public String getName() {", "        return name;", "    }", "}"]
SQL = ["CREATE TABLE task (", "  id INTEGER PRIMARY KEY,", "  name TEXT NOT NULL", ");"]
VUE = ['<el-form :model="form">', "  <el-input v-model=\"form.name\" />", "</el-form>"]
MIXED = ["def load(path):", "    data = read(path)", "    return clean(data)"]
PROSE = ["E = mc2", "y = ax + b", "z = wx + b", "The model returns a list of customers; it is simple and easy to use in practice.",
         "该函数调用 model.fit(X, y) 完成训练；", "若 p > 0.5，则判为流失；", "import 语句用于导入模块。"]


def code(d):
    for part in (PY, JAVA, SQL, VUE):
        d.add_paragraph("核心代码如下：")
        for ln in part:
            d.add_paragraph(ln)
    d.add_paragraph("段内换行的代码如下：")
    p = d.add_paragraph()
    for k, ln in enumerate(JAVA):
        r = p.add_run(ln)
        if k < len(JAVA) - 1:
            r.add_break()
    d.add_paragraph("用段落缩进的代码如下：")
    for ln, ind in (("for x in items:", 480), ("if x.ok():", 960), ("total += x.value()", 1440)):
        d.add_paragraph(ln).paragraph_format.left_indent = Twips(ind)
    d.add_paragraph("夹着一行等宽字体的代码如下：")
    for k, ln in enumerate(MIXED):
        d.add_paragraph().add_run(ln).font.name = "Consolas" if k == 1 else None
    d.add_paragraph("下面都是普通文字：")
    for t in PROSE:
        d.add_paragraph(t)
    t = d.add_table(rows=1, cols=1)
    t.cell(0, 0).text = "\n".join(JAVA)


raw = draft(body=code)
ok("自检报出代码按正文排", "像程序代码" in check_raw(raw))
d, rep, chk = fix(raw)
style = lambda p: (p.find(W("pPr") + "/" + W("pStyle")).get(W("val")) if p.find(W("pPr") + "/" + W("pStyle")) is not None else "")
mono = {xf.para_text(p).strip() for p in d.element.body.iter(W("p")) if style(p) == "XufeCode"}
want = {x.strip() for part in (PY, JAVA, SQL, VUE, MIXED) for x in part if x.strip()}
ok("Python / Java / SQL / Vue 都认出来", want <= mono, want - mono)
st = next(s for s in d.styles if s.style_id == "XufeCode")
ok("代码是小四宋体、固定值 20 磅", st.font.size.pt == 12 and st.paragraph_format.line_spacing.pt == 20
   and st.element.find(W("rPr") + "/" + W("rFonts")).get(W("ascii")) == "宋体")
ok("没留下等宽字体", not any(xf.MONO_FONTS.search(xf.latin_fonts(x)) for x in d.element.body.iter(W("rFonts"))))
ok("行首缩进还在", "    prob = model.predict_proba(rows)[:, 1]" in texts(d))
ok("代码里的 [1] 没被改成引用上角标", "    best = prob[1]" in texts(d))
i = texts(d).index("    best = prob[1]")
ok("代码中间的空行保留", texts(d)[i - 1] == "")
ok("段内换行的一整段代码", "".join(JAVA) in mono)
ind = [int(p.find(W("pPr") + "/" + W("ind")).get(W("left"))) if p.find(W("pPr") + "/" + W("ind")) is not None else 0 for p in d.element.body.iter(W("p"))
       if xf.para_text(p) in ("for x in items:", "if x.ok():", "total += x.value()")]
ok("段落缩进表示的层级保留", ind == [0, 480, 960], ind)
ok("普通文字没被当成代码", not any(x in mono for x in PROSE), [x for x in PROSE if x in mono])
last = list(d.element.body.iter(W("tbl")))[-1]
ok("单格表格里的代码", all(style(p) == "XufeCode" for p in last.iter(W("p"))))
ok("修正后自检不再报代码", "像程序代码" not in chk, chk[-500:])
ok("原文没有丢", "原文段落缺失 0" in chk, chk[:300])

print("四、表格列宽和对齐")


def tables(d):
    def add(rows, widths=None, cap="表"):
        tables.n += 1
        d.add_paragraph(f"数据见表{tables.n}。")
        d.add_paragraph(f"表{tables.n} 测试")
        t = d.add_table(rows=len(rows), cols=len(rows[0]))
        for tr, row in zip(t.rows, rows):
            for c, x in zip(tr.cells, row):
                c.text = x
        for k, w in enumerate(widths or []):
            for c in t.columns[k].cells:
                c.width = Twips(w)
        d.add_paragraph(f"由表{tables.n} 可见，结果合理。")
        return t
    tables.n = 0
    add([["等级", "覆盖流失客户占比/%", "人数", "客户数/人", "实际流失率/%", "平均响应时间/ms"], *[["高", "42.51", "1", "2", "71.3", "5"]] * 3])
    add([["模型", "参数"], ["GBDT", "n_estimators=286，learning_rate=0.0246，max_depth=2，" * 3], ["树", "depth=3"]])
    t = add([["类别", "子类甲", "子类乙", "说明"], ["合计", "", "", "数量很多很多很多很多很多很多的说明"], ["甲", "1", "2", "短"]])
    t.cell(1, 0).merge(t.cell(1, 2))
    add([["列一", "列二"], ["内容", "内容"]], widths=[3000, 3000])
    t = add([["列一", "列二"], ["内容", "内容内容内容内容内容内容内容内容内容内容内容内容内容内容"]])
    for x in t._tbl.iter(W("tcW")):
        x.set(W("type"), "auto"); x.set(W("w"), "0")


raw = draft(body=tables)
ok("自检报出列宽不合适", "列宽分得不合适" in check_raw(raw))
d, rep, chk = fix(raw)
ts = [t for t in d.element.body.iter(W("tbl")) if "".join(x.text or "" for x in t.iter(W("t")))[:2] in ("等级", "模型", "类别", "列一")]
grid = lambda t: [int(g.get(W("w"))) for g in t.find(W("tblGrid"))]
one = lambda t: all(xf.text_width(ln) <= w - xf.CELL_MARGIN for tr in t.findall(W("tr")) for tc, w in zip(tr.findall(W("tc")), grid(t))
                    for ln in xf._cell_lines(tc))
ok("能排成一行的都排成一行", one(ts[0]) and abs(sum(grid(ts[0])) - xf.TEXT_WIDTH) < 12, grid(ts[0]))
jc = [p.find(W("pPr") + "/" + W("jc")) is not None for tr in ts[1].findall(W("tr"))[1:] for p in tr.findall(W("tc"))[1].findall(W("p"))]
ok("有放不下的单元格时整列靠左", jc == [True, True], jc)
row = ts[2].findall(W("tr"))[1].findall(W("tc"))
ok("合并单元格的表宽度对得上", len(row) == 2 and int(row[0].find(W("tcPr") + "/" + W("tcW")).get(W("w"))) == sum(grid(ts[2])[:3]), grid(ts[2]))
ok("本来合适的窄表不动", sum(grid(ts[3])) == 6000 or [int(x.get(W("w"))) for x in ts[3].iter(W("tcW"))][:2] == [3000, 3000], grid(ts[3]))
ok("由 Word 自动定宽的表不动", all(x.get(W("type")) == "auto" for x in ts[4].iter(W("tcW"))))
ok("修正后自检不再报列宽", "列宽分得不合适" not in chk, chk[-500:])

RULES = ["按月签约，使用光纤，在网不超过13个月", "按月签约，不使用光纤，在网不超过3个月", "按月签约，使用光纤，在网超过13个月",
         "按月签约，不使用光纤，在网超过3个月", "长期合约，月消费额高于93.67美元，在网不超过70个月", "长期合约，月消费额不高于93.67美元，未开通在线安全服务",
         "长期合约，月消费额高于93.67美元，在网超过70个月", "长期合约，月消费额不高于93.67美元，已开通或不适用在线安全服务"]


def word_table(d, name, rows):
    d.add_paragraph(f"结果见{name[:2]}。")
    d.add_paragraph(name)
    t = d.add_table(len(rows), len(rows[0]))
    for r, row in zip(t.rows, rows):
        for c, x in zip(r.cells, row):
            c.text = x
    d.add_paragraph(f"从{name[:2]}可见结果。")


def long_text(d):
    word_table(d, "表1 规则", [["序号", "规则", "训练集人数/人", "训练集流失率/%", "测试集人数/人", "测试集流失率/%"]]
               + [[f"R{i}", x, "762", "71.00", "197", "67.01"] for i, x in enumerate(RULES, 1)])
    word_table(d, "表2 功能", [["编号", "功能说明", "结果"]] + [[str(i), "系统按照客户的流失概率和消费额计算风险价值，再把任务派给还有名额的客户经理。" * 3, "通过"] for i in range(1, 10)])
    word_table(d, "表3 指标", [["模型", "准确率/%"]] + [[f"M{i}", "80.1"] for i in range(1, 10)])


def whole(t):
    """整表不跨页：除最后一行外，每行都和下一行同页。"""
    return all(p.find(W("pPr") + "/" + W("keepNext")) is not None for tr in t.findall(W("tr"))[:-1] for p in tr.iter(W("p")))


d, rep, chk = fix(draft(body=long_text))
t1, t2, t3 = [t for t in d.element.body.iter(W("tbl")) if "规则" in "".join(x.text or "" for x in t.iter(W("t")))
              or "功能说明" in "".join(x.text or "" for x in t.iter(W("t"))) or "准确率" in "".join(x.text or "" for x in t.iter(W("t")))][:3]
rows, ws = xf.table_grid(t1)
tall = [max(sum(xf.wrapped_lines(x, ws[at] - xf.CELL_MARGIN) for x in xf._cell_lines(tc)) for at, _, tc in r) for r in rows]
ok("表头一行放得下会把长文字列挤窄时，表头改成折行，每行不超过两行字", max(tall) <= 2 and sum(ws) <= xf.TEXT_WIDTH + 5, (ws, tall))
ok("短表整表不跨页；行数不多但折行多、快占满一页的表允许跨页", whole(t1) and whole(t3) and not whole(t2), [whole(t) for t in (t1, t2, t3)])

print("五、变量斜体")
YES = ["共有【K】个类别，第【k】类占比", "前【K】个特征", "样本【x】的输出", "取【n】=300 时", "【C】＝10", "给出【p】值和【t】检验的结果", "【F】统计量显著",
       "设【N】、【K】均为整数"]
NO = ["A 股市场", "使用 C 语言和 R 语言", "K 类客户和 N 型客户", "方案K 更好", "K、N 两类客户", "用时 5 s", "Top-K 推荐", "K-means 聚类", "自然底数 e 约为",
      "见附录K", "Model K of Tesla", "（K）", "图中 Z 区域", "响应时间/s"]


def var(d):
    p = d.add_paragraph()._p
    p.append(omath(r"y=\sum_{k=1}^{K} x_k + N + e"))
    p.append(xf.make_run("  （1）"))
    for t in YES + NO:
        d.add_paragraph(re.sub("[【】]", "", t) + "。")
    d.add_paragraph("数据见表1。")
    d.add_paragraph("表1 参数")
    t = d.add_table(rows=2, cols=2)
    for c, x in zip([c for r in t.rows for c in r.cells], ("参数", "取值", "惩罚系数", "C=6.2451")):
        c.text = x
    d.add_paragraph("由表1可见，取值合理。")


d, rep, chk = fix(draft(body=var))


def marked(p):
    return "".join(f"【{''.join(x.text or '' for x in r.findall(W('t')))}】"
                   if r.find(W("rPr") + "/" + W("i")) is not None else "".join(x.text or "" for x in r.findall(W("t")))
                   for r in xf.iter_runs(p))


got = [marked(p) for p in d.element.body.iter(W("p"))]
for t in YES:
    ok("改成斜体：" + t, t + "。" in got, next((g for g in got if re.sub("[【】]", "", g) == re.sub("[【】]", "", t) + "。"), "没找到"))
for t in NO:
    ok("保持正体：" + t, t + "。" in got, next((g for g in got if re.sub("[【】]", "", g) == t + "。"), "没找到"))
ok("表格里的也改", "【C】=6.2451" in got)
ok("报告列出改了哪些字母", "写成正体的变量改成斜体：" in rep)

print("六、公式字体、符号字体、图表空行")
FORMULAS = [   # (LaTeX, 该用斜体的, 该用正体的)
    (r"\bar{p}=\frac{1}{T}\sum_{t=1}^{T} p_t(x)", "pTtx", ""),          # 求和上限 T 是变量
    (r"P=\frac{TP}{TP+FP}", "P", "TP FP"),                              # 缩写
    (r"F=\frac{2PR}{P+R}", "FPR", ""),                                  # P 乘 R，不是缩写
    (r"S=\pi r^2+A^{T}B+e^{x}", "SrABx", "π T e"),                      # 圆周率、转置、自然底数
    (r"\int_0^1 f(x)dx", "fx", "d"),                                    # 微分号
    (r"Gini(D)=1-\sum_k p_k^2", "Dpk", "Gini"),
    (r"\max(a,b)+\ln c", "abc", "max ln"),
]


def fonts(d):
    for k, (src, _, _) in enumerate(FORMULAS, 1):
        p = d.add_paragraph()._p
        p.append(omath(src))
        p.append(xf.make_run(f"  （{k}）"))
        d.add_paragraph("式中，P 为精确率，R 为召回率，TP 为真正例的数量，FP 为假正例的数量，A 为矩阵，F 为二者的调和平均。")
    d.add_paragraph("按 8∶2 的比例划分，∵ 样本充足。")
    d.add_paragraph("数据见表1。")
    d.add_paragraph("表1 结果")
    t = d.add_table(rows=2, cols=2)
    for c, x in zip([c for r in t.rows for c in r.cells], ("项目", "取值", "甲", "1")):
        c.text = x
    d.add_paragraph("由表1可见，结果合理。")


raw = draft(body=fonts)
raw.save(os.path.join(TMP, "raw.docx"))
import check_format
got = "\n".join(check_format.check(os.path.join(TMP, "raw.docx")).issues)
ok("自检报出公式字体、表格行距、图表空行", all(x in got for x in ("公式字体", "表格行距", "图表空行")), got[-900:])
d, rep, chk = fix(raw)
oms = list(d.element.body.iter(M("oMath")))
for om, (src, ital, up) in zip(oms, FORMULAS):
    slant, plain, font = "", [], True
    for r in om.iter(M("r")):
        t = "".join(x.text or "" for x in r.findall(M("t")))
        if not re.search(r"[A-Za-zπ0-9]", t):
            continue
        rf = r.find(W("rPr") + "/" + W("rFonts"))
        font &= r.find(M("rPr") + "/" + M("nor")) is not None and rf is not None and rf.get(W("ascii")) == xf.TNR
        if r.find(W("rPr") + "/" + W("i")) is not None:
            slant += t
        elif not t[0].isdigit():
            plain.append(t)
    ok("公式 " + src, font and set(slant) == set(ital) and set(plain) == set(up.split()), (font, slant, plain))
ok("开头是斜体字母、后面有括号的公式包了一层框", oms[0][0].tag != M("r") and oms[2][0].tag == M("r"))
ok("“∶”“∵”用宋体", all(r.find(W("rPr") + "/" + W("rFonts")) is not None and r.find(W("rPr") + "/" + W("rFonts")).get(W("hint")) == "eastAsia"
                       for r in d.element.body.iter(W("r")) if re.search("[∶∵]", "".join(x.text or "" for x in r.findall(W("t"))))))
ok("修正后自检不再报", "问题 0 条" in chk or not any(x in chk for x in ("公式字体", "表格行距", "图表空行", "公式: ")), chk[-900:])

print("七、再修一遍，结果不变")
for name, body in (("公式", eqs), ("代码", code), ("表格", tables), ("变量", var), ("公式字体", fonts)):
    d1, _, _ = fix(draft(body=body))
    p1 = os.path.join(TMP, "once.docx")
    d1.save(p1)
    d2, rep2, _ = fix(Document(p1))
    a, b = texts(d1), texts(d2)
    slanted = lambda d: [("".join(x.text or "" for x in r.findall(M("t"))), r.find(W("rPr") + "/" + W("i")) is not None)
                         for r in d.element.body.iter(M("r"))]
    ok(name + "：公式的正斜体不变", slanted(d1) == slanted(d2), [x for x in zip(slanted(d1), slanted(d2)) if x[0] != x[1]][:5])
    ok(name, [x for x in a if x.strip()] == [x for x in b if x.strip()] and "斜体" not in rep2 and "列宽按内容" not in rep2
       and "挤" not in rep2 and "公式的字母" not in rep2, rep2[-900:])

print("八、PDF 里的大片空白、文档属性里的最后修改者")
import check_format as cf, word_tools as wt
try:
    import pymupdf as fitz
except ImportError:
    try:
        import fitz
    except ImportError:
        fitz = None
if fitz:
    doc = fitz.open()
    for ys, pic, foot in (((90, 200, 350, 500, 740), None, False), ((90, 120), None, False), ((90, 120), None, True), ((90,), (110, 700), False)):
        pg = doc.new_page(width=595, height=842)
        for y in ys:
            pg.insert_text((90, y), "text")
        if pic:
            pg.draw_rect(fitz.Rect(90, pic[0], 500, pic[1]))
        if foot:
            pg.insert_text((90, 755), "note")
        pg.insert_text((290, 785), "1")
    pdf = os.path.join(TMP, "gap.pdf")
    doc.save(pdf)
    doc.close()

    def judged():
        return [g >= 0.45 for g in cf.page_gaps(pdf)]
    ok("大片空白：排满的页、有大图的页不报，空了大半的报，页底有脚注也报", judged() == [False, True, True, False], cf.page_gaps(pdf))
    try:
        import pypdfium2  # noqa: F401
        kept = {k: sys.modules.get(k) for k in ("pymupdf", "fitz")}
        sys.modules["pymupdf"] = sys.modules["fitz"] = None       # 装作没有 PyMuPDF
        ok("只有 pypdfium2 时结果一样", judged() == [False, True, True, False], cf.page_gaps(pdf))
        for k, v in kept.items():
            sys.modules.pop(k) if v is None else sys.modules.__setitem__(k, v)
    except ImportError:
        pass
one = os.path.join(TMP, "who.docx")
for name in ("", "张三 & 李四"):
    d = Document()
    d.add_paragraph("正文")
    d.core_properties.author, d.core_properties.last_modified_by = "原作者", name
    d.save(one)
    before = wt._last_editor(one)
    d = Document(one)
    d.core_properties.last_modified_by = "本机账户"
    d.save(one)
    wt._last_editor(one, before)
    d = Document(one)
    ok(f"最后修改者还原成存盘前的“{name}”，作者和正文不动", (d.core_properties.last_modified_by, d.core_properties.author, d.paragraphs[0].text) == (name, "原作者", "正文"),
       d.core_properties.last_modified_by)

import shutil
shutil.rmtree(TMP, ignore_errors=True)
print(f"\n[缺口测试] 失败 {len(fails)} 项" + ("：" + "、".join(fails) if fails else ""))
sys.exit(bool(fails))
