# -*- coding: utf-8 -*-
"""迭代测试里找出来的问题，逐项造稿子 → fix_thesis / build_thesis / check_format → 断言。
用法：python test_iter.py [脚本目录]（默认用仓库里的 scripts）"""
import os, re, shutil, struct, subprocess, sys, tempfile, zipfile, zlib
HERE = os.path.dirname(os.path.abspath(__file__))
S = os.path.abspath(sys.argv[1]) if len(sys.argv) > 1 else \
    os.path.join(HERE, "../xaufe-thesis-format/scripts")
sys.path.insert(0, S)
sys.stdout.reconfigure(encoding="utf-8")
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH as AL
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
import check_format as cf, omml, xufe_format as xf
W, M = xf.W, (lambda t: qn("m:" + t))
TMP = tempfile.mkdtemp()
ENV = {**os.environ, "PYTHONIOENCODING": "utf-8"}
fails = []


def ok(name, cond, extra=""):
    print(("  通过 " if cond else "  ✗失败 ") + name + (f"  → {str(extra)[:900]}" if not cond else ""))
    if not cond:
        fails.append(name)


def run(script, *args):
    r = subprocess.run([sys.executable, os.path.join(S, script), *args], capture_output=True, text=True, encoding="utf-8", env=ENV)
    if r.returncode and script != "check_format.py":
        print(r.stderr[-1500:])
        raise SystemExit(script + " 失败")
    return r.stdout + r.stderr


def fix(d, *args):
    a, b = os.path.join(TMP, "a.docx"), os.path.join(TMP, "b.docx")
    d.save(a) if not isinstance(d, str) else shutil.copy(d, a)
    out = run("fix_thesis.py", a, "-o", b, *args)
    return Document(b), out, run("check_format.py", b, "--orig", a)


def paras(d):
    return [(xf.para_text(p), p) for p in d.element.body.iter(W("p"))]


def texts(d):
    return [t.replace("‍", "") for t, _ in paras(d) if t.strip()]


def has_outline(d, p):
    """段落样式是标题 1～3。"""
    ps = p.find(W("pPr") + "/" + W("pStyle"))
    return ps is not None and any(x.style_id == ps.get(W("val")) and x.name.lower().startswith("heading") for x in d.styles)


def has(d, s):
    return any(s in t for t in texts(d))


def png(w=40, h=40):
    raw = b"".join(b"\0" + b"\x80\x80\x80" * w for _ in range(h))
    ch = lambda k, b: struct.pack(">I", len(b)) + k + b + struct.pack(">I", zlib.crc32(k + b))
    p = os.path.join(TMP, "p.png")
    open(p, "wb").write(b"\x89PNG\r\n\x1a\n" + ch(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0)) + ch(b"IDAT", zlib.compress(raw)) + ch(b"IEND", b""))
    return p


REFS = ["李航.统计学习方法[M].北京:清华大学出版社,2019.", "周志华.机器学习[M].北京:清华大学出版社,2016.",
        "Breiman L. Random forests[J]. Machine Learning, 2001, 45(1): 5-32.", "Chen T. XGBoost[C]. KDD, 2016: 785-794."]


def draft(body, refs=REFS, appendix=None, decl=(), heads=True, ack="致谢", refhead="参考文献"):
    d = Document()
    for t in ("论文题目：客户流失预警研究", "学生姓名：张三", "学号：2301", "专业：软件工程", "班级：软件2301", "指导教师：李四", "完成日期：2027年5月8日"):
        d.add_paragraph(t)
    for t in decl:
        d.add_paragraph(t)
    if decl:
        d.paragraphs[-1].add_run().add_break(__import__("docx").enum.text.WD_BREAK.PAGE)
    for t in ("客户流失预警研究", "摘要", "本文研究客户流失预警。" * 20, "关键词：客户流失；预警；决策", "Customer Churn Warning Research Based on Models", "Abstract",
              "This paper studies customer churn. " * 5, "Key Words: churn, warning, decision"):
        d.add_paragraph(t)
    if heads:
        d.add_heading("1 绪论", 1)
    body(d)
    center(d.add_paragraph(refhead)) if refhead != "参考文献" else d.add_paragraph(refhead)
    for k, t in enumerate(refs, 1):
        d.add_paragraph(t if re.match(r"\[\d+\]", t) else f"[{k}] {t}")
    if appendix:
        appendix(d)
    center(d.add_paragraph(ack))
    d.add_paragraph("感谢老师。")
    return d


def tbl(d, rows=(("模型", "准确率"), ("随机森林", "0.85"))):
    t = d.add_table(len(rows), len(rows[0]))
    for r, row in zip(t.rows, rows):
        for c, x in zip(r.cells, row):
            c.text = x
    return t


def center(p):
    p.alignment = AL.CENTER
    return p


print("一、标题编号的各种写法")


def b1(d):
    for lv, t in ((2, "1-1 研究背景"), (3, "1-1-1 行业背景"), (2, "1—2 研究意义")):
        d.add_heading(t, lv)
        d.add_paragraph("正文内容[1]。")


d, rep, chk = fix(draft(b1))
ok("1-1、1—2 改成 1.1、1.2，没有留下旧编号", {"1.1研究背景", "1.1.1行业背景", "1.2研究意义"} <= set(texts(d)), texts(d))


def b2(d):
    for t in ("第一章 绪论", "第一节 研究背景", "一、行业背景", "正文一[1]。", "（一）细分问题", "正文二。", "二、政策背景", "正文三。", "第二节 研究意义", "正文四。"):
        p = d.add_paragraph(t)
        if re.match("第.[章节]|[一二]、", t):
            p.runs[0].bold = True


d, rep, chk = fix(draft(b2, heads=False))
ok("第一章 / 第一节 / 一、 认成三级", {"1绪论", "1.1研究背景", "1.1.1行业背景", "1.1.2政策背景", "1.2研究意义"} <= set(texts(d)), texts(d))

print("二、图表公式编号、引用同步")


def b3(d):
    d.add_paragraph("流程见图1和图3，结果见表1[1]。")
    center(d.add_paragraph()).add_run().add_picture(png(), width=Cm(5))
    center(d.add_paragraph("图1 研究流程"))
    d.add_paragraph("从图1可见流程。")
    center(d.add_paragraph()).add_run().add_picture(png(), width=Cm(5))
    center(d.add_paragraph("图3 变化趋势"))
    d.add_paragraph("从图3可见趋势，如图1、3所示。")
    center(d.add_paragraph("Table 1 预测结果"))
    tbl(d)
    d.add_paragraph("附注：数据取自测试集。")
    d.add_paragraph("由表1可见结果。")


d, rep, chk = fix(draft(b3, refs=REFS[:1]))
ok("跳号的图重新连续编号，引用同步", has(d, "图2 变化趋势") and has(d, "见图1和图2") and has(d, "如图1、2所示"), texts(d))
ok("Table 1 改成 表1", has(d, "表1 预测结果"), texts(d))
ok("“附注：”改成“说明：”、按表注排", any(t.startswith("说明：数据") and xf.W("pStyle") and cf for t in texts(d)) and "附注" not in "".join(texts(d)))
ok("自检没有问题", "问题 1 条" in chk and "占位" in chk, chk[-600:])


def b4(d):
    d.add_paragraph("见图1、图2和图3[1]。")
    for n in (1, 3):
        center(d.add_paragraph()).add_run().add_picture(png(), width=Cm(5))
        center(d.add_paragraph(f"图{n} 题名{n}"))
        d.add_paragraph(f"从图{n}可见。")


d, rep, chk = fix(draft(b4))
ok("正文提到了找不到的图2：不贸然重排，只提示", has(d, "图3 题名3") and "没有找到的图 2" in rep, rep[-600:])

print("三、参考文献")


def b5(d):
    d.add_paragraph("前人做过研究[3]，也有综述[2,4]，区间[1,2]之间取值。")
    p = d.add_paragraph("随机森林效果好")
    for x in ("[", "1", "]"):
        p.add_run(x)
    p.add_run("，再次引用")
    r = p.add_run("[3]")
    r.font.superscript = True
    tbl(d, (("作者", "方法"), ("李航", "SVM")))


d, rep, chk = fix(draft(b5))
items = [t for t in texts(d) if re.match(r"^\[\d\]", t)]
ok("按首次引用先后重排", [re.sub(r"^\[\d\]\s*", "", t)[:4] for t in items] == ["Brei", "周志华.", "Chen", "李航.统"], items)
sup = ["".join(x.text or "" for x in r.findall(W("t"))) for _, p in paras(d) for r in xf.iter_runs(p)
       if (v := r.find(W("rPr") + "/" + W("vertAlign"))) is not None and v.get(W("val")) == "superscript"]
ok("引用同步、仍是上角标（切碎的 run 也认）", sup == ["[1]", "[2,3]", "[4]", "[1]"], sup)
ok("数值区间没动", has(d, "区间[1,2]之间"), texts(d))
d, rep, chk = fix(draft(b5), "--keep-ref-order")
ok("--keep-ref-order 不重排", [t for t in texts(d) if t.startswith("[1]")][0].endswith("2019.") and "先后编号" in rep)

print("四、附录")


def app(d):
    d.add_paragraph("附录A 补充材料")
    d.add_paragraph("数据见表A-1。")
    center(d.add_paragraph("表A-1 字段说明"))
    tbl(d)
    d.add_paragraph("由附录A表A-1可见。")
    d.add_paragraph("附录B")
    d.add_paragraph("核心代码说明")
    d.add_paragraph("正文内容，见附录1表1。")


d, rep, chk = fix(draft(lambda d: d.add_paragraph("详见附录A、附录B[1]。"), appendix=app))
ok("附录A、B 改成附录1、2，引用同步", {"附录1", "附录2", "补充材料", "核心代码说明"} <= set(texts(d)) and has(d, "详见附录1、附录2"), texts(d))
ok("表A-1 改成附录1表1，不重复加前缀", has(d, "附录1表1 字段说明") and has(d, "由附录1表1可见") and not has(d, "附录1附录1"), texts(d))

print("五、声明签名区")
sign = ("西安财经大学", "本科毕业论文（设计）独创性及知识产权声明", "本人郑重声明：所呈交的论文是本人独立完成的。", "作者签名：", "日期：    年  月  日")
d, rep, chk = fix(draft(lambda d: d.add_paragraph("正文[1]。"), decl=sign))
ps = [p for t, p in paras(d)]
k = next(i for i, p in enumerate(ps) if "毕业论文签名" in xf.para_text(p))
ok("只有两行的签名区补成四行，中间不分页", [xf.para_text(p).strip() for p in ps[k:k + 3]] == ["毕业论文签名：", "专业：", "学号："] and not any(
    p.find(W("pPr") + "/" + W("pageBreakBefore")) is not None or p.find(W("pPr") + "/" + W("sectPr")) is not None for p in ps[k:k + 3]))

print("六、表注、宽表、图片")


def b6(d):
    d.add_paragraph("结果见表1、表2[1]。")
    center(d.add_paragraph("表1 系数"))
    d.add_paragraph("说明：括号内为标准误。")
    tbl(d)
    d.add_paragraph("由表1可见。")
    tbl(d, [[""] + [f"Var{k}x" for k in range(12)]] + [[f"Var{i}x"] + ["-0.319***"] * 12 for i in range(4)])
    center(d.add_paragraph("表2 相关系数"))
    d.add_paragraph("资料来源：作者计算。")
    d.add_paragraph("由表2可见。流程见图1。")
    center(d.add_paragraph()).add_run().add_picture(png(), width=Cm(15), height=Cm(27))
    center(d.add_paragraph("图1 长图"))
    d.add_paragraph("从图1可见。")


d, rep, chk = fix(draft(b6))
body = [c for c in d.element.body]
k = next(i for i, c in enumerate(body) if c.tag == W("p") and xf.para_text(c).startswith("表1"))
ok("写在表上方的表注移到表下", body[k + 1].tag == W("tbl") and xf.para_text(body[k + 2]).startswith("说明："), [xf.para_text(c) for c in body[k:k + 4]])
k = next(i for i, c in enumerate(body) if c.tag == W("p") and xf.para_text(c).startswith("表2"))
ok("写在表下方的表题移到表上方，表注还是表注", body[k + 1].tag == W("tbl") and xf.para_text(body[k + 2]).startswith("资料来源") and cf.Doc(
    os.path.join(TMP, "b.docx")).style_name(body[k + 2].find(W("pPr") + "/" + W("pStyle")).get(W("val"))) == "表注")
szs = {x.get(W("val")) for x in body[k + 1].iter(W("sz"))}
ok("13 列的表缩小字号，并提示", szs and szs <= {"18", "15"} and "列太多" in rep, szs)
ok("负号改成减号", "−‍0.319" in "".join(xf.para_text(p) for p in body[k + 1].iter(W("p"))))
cy = max(int(e.get("cy")) for e in d.element.body.iter("{%s}extent" % xf.WP_NS)) / 360000
ok("比一页高的图缩到一页以内", cy < 23.5, cy)

print("七、段首空格、软回车、四级标题")


def b7(d):
    d.add_paragraph("　　这一段手打了两个全角空格当缩进，长度要超过十五个字[1]。")
    p = d.add_paragraph("第一句话说完了。")
    p.add_run().add_break()
    p.add_run("第二句话另起一段。")
    d.add_paragraph("1）学习率").runs[0].bold = True
    d.add_paragraph("学习率取0.1。")
    d.add_paragraph("[2] 这是用方括号当序号的一段内容，不是引用。")


d, rep, chk = fix(draft(b7))
ok("去掉手打的缩进空格", any(t.startswith("这一段手打") for t, _ in paras(d)))
ok("软回车拆成两段", {"第一句话说完了。", "第二句话另起一段。"} <= set(texts(d)))
p = next(p for t, p in paras(d) if t == "1）学习率")
ok("四级标题去掉加粗", p.find(".//" + W("b")) is None)
ok("段首的 [2] 当序号，不改成上角标，只提示", next(p for t, p in paras(d) if t.startswith("[2]") and "方括号" in t).find(".//" + W("vertAlign")) is None and "当序号" in rep)

print("七之二、不误改作者的内容")


def refs_of(d):
    return [re.sub(r"^\[(\d+)\]\s*(.{2}).*", r"\1\2", t) for t in texts(d) if re.match(r"^\[\d+\]\s*\S{3}", t)]


def c1(d):
    for lv, t in ((2, "5G 通信技术"), (2, "90后消费者"), (2, "2型糖尿病"), (2, "3D打印"), (2, "1+X证书")):
        d.add_heading(t, lv)
        d.add_paragraph("正文内容[1]。")


d, rep, chk = fix(draft(c1))
ok("标题开头的数字是题名，不删", {"1.1 5G 通信技术", "1.2 90后消费者", "1.3 2型糖尿病", "1.4 3D打印", "1.5 1+X证书"} <= set(texts(d)), texts(d))


def c2(d):
    d.add_paragraph("先看文献[3]，再看[1]，然后[4]、[2]。附录A给出了完整的问卷（共20题）")
    d.add_paragraph("附录A给出了完整的问卷（共20题）")
    d.add_paragraph("量表评分为[1,4]，数组a[2]，矩阵A[3,4]，贡献：[1]提出方法；[2]设计系统。文献[2]-[4]、[3, p.12]都讨论过。")
    d.add_paragraph("方法见表1。")
    center(d.add_paragraph("表1 方法对比[4]"))
    tbl(d, (("方法", "来源"), ("随机森林", "[3]"), ("李航[1]", "[2]")))
    d.add_paragraph("由表1可见。")


g = [REFS[0], REFS[1], REFS[2], REFS[3]]
dd = draft(c2, refs=g)
at = next(p for p in dd.paragraphs if p.text.startswith("[1] 李航"))
at.insert_paragraph_before("中文文献")
next(p for p in dd.paragraphs if p.text.startswith("[3] Breiman")).insert_paragraph_before("英文文献")
last = next(p for p in dd.paragraphs if p.text.startswith("[4] Chen"))
last.runs[0].text = "[4] 萧钰.出版业信息化[EB/OL].(2001-12-19)[2002-04-15]."
last._p.addnext(dd.add_paragraph("http://www.creader.com/news/1.html.")._p)
d, rep, chk = fix(dd)
ok("分组小标题不当文献，网址续行并回上一条", refs_of(d) == ["1Br", "2李航", "3萧钰", "4周志"], refs_of(d))
ok("网址跟着原来的条目", any(t.startswith("[3]") and "creader" in t for t in texts(d)) and not has(d, "中文文献"), texts(d))
ok("区间、下标、内容序号不当引用；[2]-[4]、带页码的同步", has(d, "评分为[1,4]，数组a[2]，矩阵A[3,4]，贡献：[1]提出方法；[2]设计系统。文献[1,3,4]、[1, p.12]都"), [t for t in texts(d) if "评分" in t])
cells = [xf.para_text(p).replace("\u200d", "") for t in d.element.body.iter(W("tbl")) for p in t.iter(W("p"))]
ok("表格、表题里的引用一起改", {"[1]", "李航[2]", "[4]"} <= set(cells) and has(d, "表1 方法对比[3]"), cells)
ok("“附录A给出了……”是正文", has(d, "附录A给出了完整的问卷（共20题）") and "附录1" not in texts(d))
ok("自检核对引用指向的文献", "引用错位" not in chk and "缺失 0" in chk, chk[-700:])


def c3(d):
    d.add_paragraph("本文结构：第3章介绍方法，详见3.2节；《统计学》第3章也讲过[1]。")
    d.add_heading("3 研究方法", 1)
    d.add_paragraph("方法正文。")
    d.add_heading("3.2 数据", 2)
    d.add_paragraph("样本为3台-5台设备，方案-2，弹性为-0.5，系数-0.35。流程见 Figure 1 可知。Chen 的 Table 1 有效。")
    center(d.add_paragraph()).add_run().add_picture(png(), width=Cm(5))
    center(d.add_paragraph("Figure 1 研究流程"))
    d.add_paragraph("A = {1,2,3}    (1)")
    d.add_paragraph("x ~ N(0,1)    (2)")


d, rep, chk = fix(draft(c3))
ok("标题改编号后，正文的“第3章”“3.2节”同步，别人的书不动", has(d, "第2章介绍方法，详见2.1节；《统计学》第3章"), texts(d))
ok("范围、标签的连字符不改成减号", has(d, "3台-5台设备，方案-2，弹性为−0.5，系数−0.35"), texts(d))
ok("只改本文有的图表编号", has(d, "流程见图1可知。Chen 的 Table 1 有效"), texts(d))
eq = ["".join(omml.flat_text(o) for o in t.iter(M("oMath"))) for t in d.element.body.iter(W("tbl")) if xf.is_equation_table(t)]
ok("文字公式的花括号、波浪号保留", eq == ["A={1,2,3}", "x∼N(0,1)"], eq)

dd = draft(lambda d: d.add_paragraph("正文[1]。"))
for p in dd.paragraphs:
    if p.text.startswith("完成日期"):
        p.runs[0].text = "完成日期：二〇二七年五月八日"
    elif p.text.startswith("Key Words"):
        p.runs[0].text = "Key Words: iPhone, mRNA vaccine, pH"
    elif p.text.startswith("关键词"):
        p.runs[0].text = "关键词：CO"
        p.add_run("2").font.subscript = True
        p.add_run("排放；Random Forest；预警")
d, rep, chk = fix(dd)
ok("封面汉字日期改成阿拉伯数字，不清空", has(d, "2027年5月8日"), texts(d)[:12])
ok("英文关键词只把第一个字母改成大写，iPhone、mRNA、pH 不动", has(d, "iPhone, mRNA vaccine, pH"), texts(d))
k = next(p for t, p in paras(d) if t.startswith("关键词"))
ok("关键词的下标保留", [r.find(W("t")).text for r in xf.iter_runs(k) if r.find(W("rPr") + "/" + W("vertAlign")) is not None] == ["2"]
   and "Random Forest；" in xf.para_text(k), xf.para_text(k))

dd = draft(lambda d: d.add_paragraph("正文[1]。"))
h = next(p for p in dd.paragraphs if p.text == "1 绪论")
for t in ("目录", "1 绪论 1", "1.1 研究背景 1", "参考文献 2", "致谢 3"):
    h.insert_paragraph_before(t)
h._p.addnext(dd.add_heading("1.1 研究背景", 2)._p)
d, rep, chk = fix(dd)
ok("页码前只有空格的手打目录认得出", texts(d).count("1绪论") == 1 and texts(d).count("1.1研究背景") == 1 and not has(d, "致谢 3"), texts(d))

print("七之三、理工科写法")


def subs(p, *parts):
    """写一段，(文字, 'sub'/'sup'/None)。"""
    for t, va in parts:
        r = p.add_run(t)
        if va:
            setattr(r.font, "subscript" if va == "sub" else "superscript", True)


def hash_eq(p, body, no):
    """Word 365 的“公式#(1)”。"""
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls
    p._p.append(parse_xml(f'<m:oMathPara {nsdecls("m")}><m:oMath><m:eqArr><m:eqArrPr><m:maxDist m:val="1"/></m:eqArrPr><m:e><m:r><m:t>{body}#</m:t></m:r>'
                          f'<m:d><m:e><m:r><m:t>{no}</m:t></m:r></m:e></m:d></m:e></m:eqArr></m:oMath></m:oMathPara>'))


def b8(d):
    d.add_heading("1 绪论", 1)
    d.add_paragraph("如式(1)、式（3-1）和式（3-2）所示[1][2][3][4]。风电场 A 和风电场 B 各有 48 台，年发电量 5.2 kW·h。")
    hash_eq(d.add_paragraph(), "R=1−a", 1)
    p = d.add_paragraph()
    subs(p, ("h", None), ("t", "sub"), (" = o", None), ("t", "sub"), (" tanh(C", None), ("t", "sub"), (")    （3-1）", None))
    p = d.add_paragraph("m_t = β1 m_{t-1} + (1 − β1) g_t")
    p.add_run().add_break()
    p.add_run("v_t = β2 v_{t-1} + (1 − β2) g_t    （3-2）")
    d.add_paragraph("c_j = Σ_{i=1}^{T} α_ij h_i    （3-3）")
    d.add_paragraph("N_param = 4(d + h)    （3-4）")
    p = d.add_paragraph("其中，额定功率为")
    subs(p, ("P", None), ("r", "sub"), ("，最小值为", None), ("x", None), ("min", "sub"), ("，A 为扫风面积，x_t 为输入，h_{t-1} 为上一状态，惩罚系数 C = 10。风电场 C 较小。", None))
    for x in ("算法1 样本构造", "Input：序列 X，窗口 L", "1:  D ← ∅", "2:  for i = 1 to n do", "3:      x ← X[i]", "4:  end for", "5:  return D", "配置如下："):
        d.add_paragraph(x)
    for x in ("model:", "    hidden: 64", "    layers: 2"):
        d.add_paragraph(x)
    d.add_paragraph("结果见表1、图1。")
    d.add_paragraph("表1 消融实验")
    t = d.add_table(rows=3, cols=4)
    for r, row in enumerate((("变体", "风电场", "曲线", "RMSE/MW"), ("甲", "A", "", "0.214"), ("乙", "B", "", "0.186"))):
        for c, x in enumerate(row):
            t.cell(r, c).text = x
    for r in (1, 2):
        t.cell(r, 2).paragraphs[0].add_run().add_picture(png(), width=Cm(2))
    d.add_paragraph("由表1可见，后者更好。")
    p = d.add_paragraph()
    p.add_run().add_picture(png(), width=Cm(7))
    p.add_run("\t").add_picture(png(), width=Cm(7))
    d.add_paragraph("\t(a) 本文模型\t(b) 对照")
    d.add_paragraph("图1 预测结果对比")
    d.add_paragraph("由图1可见，本文模型更好。")


d, rep, chk = fix(draft(b8, appendix=lambda d: [d.add_paragraph(x) for x in ("附录A 数据预处理代码", "A.1 预处理函数", "说明文字。", "A.2 评价函数", "说明文字。")]))
eqs = [t for t in d.element.body.iter(W("tbl")) if xf.is_equation_table(t)]
nos = ["".join(x.text or "" for x in t.iter(W("t")))[-3:] for t in eqs]
ok("#(1) 的公式参加编号", nos == [f"（{k}）" for k in range(1, 6)] and has(d, "式(1)、式（2）和式（3）"), nos)
ok("软回车分成两行的公式不粘在一起", len(eqs[2].findall(".//" + M("mr"))) == 2 or len(eqs[2].findall(".//" + M("eqArr") + "/" + M("e"))) == 2)
nary = eqs[3].find(".//" + M("nary"))
ok("文字公式里的 Σ_{i=1}^{T} 是求和号，上限 T 斜体", nary is not None and nary.find(M("sup") + "//" + W("i")) is not None)
ok("N_param 整个是下标", "".join(x.text or "" for x in eqs[4].find(".//" + M("sSub") + "/" + M("sub")).iter(M("t"))) == "param")


def ital(d, key):
    """含 key 的段落里斜体的文字。"""
    p = next(p for t, p in paras(d) if key in t)
    return ["".join(t.text or "" for t in r.findall(W("t"))) for r in p.iter(W("r")) if r.find(W("rPr") + "/" + W("i")) is not None]


got = ital(d, "额定功率为")
ok("带下标的变量、“其中”里说明的变量改斜体，类别名不改", {"P", "x", "A", "h", "C"} <= set(got) and got.count("C") == 1, got)
ok("x_t、h_{t-1} 换成真正的下标", has(d, "xt 为输入，ht−1 为上一状态"), [t for t in texts(d) if "额定" in t])
ok("单位 kW·h、风电场 A 不改斜体", ital(d, "年发电量") == [], ital(d, "年发电量"))
st = {t: p.find(W("pPr") + "/" + W("pStyle")).get(W("val")) for t, p in paras(d) if t.strip() and p.find(W("pPr") + "/" + W("pStyle")) is not None}
ok("伪代码、YAML 配置按代码排，缩进保留", all(st.get(x) == "XufeCode" for x in ("3:      x ← X[i]", "    hidden: 64", "model:")), st)
ok("算法标题和代码不分页", next(p for t, p in paras(d) if t == "算法1 样本构造").find(W("pPr") + "/" + W("keepNext")) is not None)
tb = next(t for t in d.element.body.iter(W("tbl")) if "变体" in "".join(x.text or "" for x in t.iter(W("t"))))
ok("格子里放了图的数据表也是三线表", tb.find(W("tblPr") + "/" + W("tblBorders") + "/" + W("top")).get(W("sz")) == "12")
ok("表格里的类别名 A、B 不改斜体", not any(r.find(W("rPr") + "/" + W("i")) is not None for r in tb.iter(W("r"))))
sub = next((t for t in d.element.body.iter(W("tbl")) if xf.is_figure_table(t)), None)
ok("制表位并排的图：子图题在各自的图下方", sub is not None and [xf.para_text(p) for p in xf.figure_table_paras(sub)[1]] == ["(a) 本文模型", "(b) 对照"])
T = texts(d)
ok("“附录A 标题”后面的 A.1 是小标题", st["A.1 预处理函数"] == st["A.2 评价函数"], (st["A.1 预处理函数"], st["A.2 评价函数"]))
ok("理工科稿自检不误报", "内容缺失" not in chk and "引用错位" not in chk and "像是写成正体的变量" not in chk, chk[-900:])
ok("空文字的段落（只有分页符）不让手打目录的识别出错", fix(draft(lambda d: (d.add_heading("1 绪论", 1), d.add_paragraph("内容。"))), "--outline")[1] is not None)
wide = [["模型"] + ["RMSE/MW", "MAE/MW", "MAPE/%", "R²"] * 3 + ["RMSE/MW", "MAE/MW", "p值"]] + [["Transformer"] + ["0.412", "0.268", "10.31", "0.793"] * 3 + ["0.412", "0.268", "4.1×10-6"]] * 3


def b9(d):
    d.add_heading("1 绪论", 1)
    d.add_paragraph("见表1。")
    d.add_paragraph("表1 误差")
    t = d.add_table(rows=len(wide), cols=16)
    for r, row in enumerate(wide):
        for c, x in enumerate(row):
            t.cell(r, c).text = x
    d.add_paragraph("由表1可见，误差小。")


d, rep, _ = fix(draft(b9))
t = next(t for t in d.element.body.iter(W("tbl")) if "RMSE" in "".join(x.text or "" for x in t.iter(W("t"))))
ws = [int(g.get(W("w"))) for g in t.find(W("tblGrid"))]
ok("16 列的表：数字不折断，表头在斜杠后折行", "仍有数字" not in rep and all(xf.text_width(x, 7.5) + 30 <= w for x, w in zip(wide[1], ws)) and "RMSE/​MW" in "".join(
    x.text or "" for x in t.iter(W("t"))), ws)

print("七之四、Word 自带的编号、题注")
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls


def add_list(d, aid, *levels, style=None):
    """加一个自动编号列表，levels：[(格式, 文字)]。"""
    root = d.part.numbering_part.element
    lv = "".join(f'<w:lvl w:ilvl="{k}"><w:start w:val="1"/><w:numFmt w:val="{f}"/><w:lvlText w:val="{t}"/><w:lvlJc w:val="left"/>'
                 f'<w:pPr><w:ind w:left="840" w:hanging="420"/></w:pPr></w:lvl>' for k, (f, t) in enumerate(levels))
    root.insert(0, parse_xml(f'<w:abstractNum {nsdecls("w")} w:abstractNumId="{aid}"><w:multiLevelType w:val="multilevel"/>{lv}</w:abstractNum>'))
    root.append(parse_xml(f'<w:num {nsdecls("w")} w:numId="{aid}"><w:abstractNumId w:val="{aid}"/></w:num>'))


def numbered(target, aid, lvl=0):
    target.append(parse_xml(f'<w:numPr {nsdecls("w")}><w:ilvl w:val="{lvl}"/><w:numId w:val="{aid}"/></w:numPr>'))


def caption(d, label, no, title, seq):
    p = d.add_paragraph(style="Caption")
    p.add_run(label)
    p.add_run(" ")
    f = parse_xml(f'<w:fldSimple {nsdecls("w")} w:instr=" SEQ {seq} \\* ARABIC "><w:r><w:t>{no}</w:t></w:r></w:fldSimple>')
    p._p.append(f)
    p.add_run(" " + title)
    return p


def b10(d):
    add_list(d, 80, ("chineseCounting", "第%1章"), ("decimal", "%1.%2"), ("decimal", "%1.%2.%3"), ("decimal", "（%4）"), ("decimalEnclosedCircle", "%5"))
    add_list(d, 81, ("decimal", "%1."))
    for k in range(1, 6):
        numbered(d.styles[f"Heading {k}"].element.get_or_add_pPr(), 80, k - 1)
    d.add_heading("绪论", 1)
    d.add_heading("背景", 2)
    d.add_heading("现状", 3)
    d.add_heading("标准不统一", 4)
    d.add_paragraph("说明[1][2][3][4]。如图表1所示，见 Figure 2，数据见表格1和表 一-2。")
    d.add_heading("材料不全", 5)
    d.add_paragraph("说明。")
    d.add_heading("跑动突出", 4)
    for x in ("列表第一项", "列表第二项"):
        numbered(d.add_paragraph(x)._p.get_or_add_pPr(), 81)
    d.add_picture(png(), width=Cm(5))
    caption(d, "图表", 1, "渠道分布", "图表")
    d.add_paragraph("由图表1可见，窗口最多。")
    d.add_picture(png(), width=Cm(5))
    caption(d, "Figure", 2, "办理流程", "Figure")
    d.add_paragraph("由 Figure 2 可见，流程清楚。")
    for lab, no in (("表格 1", "占比"), ("表 一-2", "时长")):
        d.add_paragraph(f"{lab} {no}", style="Caption")
        t = d.add_table(rows=3, cols=2)
        t.cell(0, 0).text, t.cell(0, 1).text = "序号", "名称"
        for r in (1, 2):
            numbered(t.cell(r, 0).paragraphs[0]._p.get_or_add_pPr(), 81)
            t.cell(r, 1).text = f"{no}{r}"
        d.add_paragraph("由表格1和表 一-2可见，结果合理。")
    p = d.add_paragraph("衙斋卧听萧萧竹，")
    for x in ("疑是民间疾苦声。", "些小吾曹州县吏，", "一枝一叶总关情。"):
        p.add_run().add_break()
        p.add_run(x)
    r = d.add_paragraph("这里有").add_run("着重号")
    r._r.get_or_add_rPr().append(parse_xml(f'<w:em {nsdecls("w")} w:val="dot"/>'))
    d.add_paragraph("学者 Müller 和 Lægreid 认为如此。")


d, rep, chk = fix(draft(b10, decl=("西安财经大学本科毕业论文（设计）", "独创性及知识产权声明", "本人郑重声明：所呈交的毕业论文是本人独立完成的成果。")))
T = texts(d)
ok("四、五级标题的自动编号写成文字，① 改成 1）", {"（1）标准不统一", "1）材料不全", "（2）跑动突出"} <= set(T), T)
ok("图表 1、Figure 2、表格 1、表 一-2 都改成图1、表1 的写法", has(d, "如图1所示，见图2，数据见表1和表 2") or has(d, "如图1所示，见图2，数据见表1和表2"), T)
ok("题注标签和编号之间没有空格", {"图1 渠道分布", "图2 办理流程", "表1 占比", "表2 时长"} <= set(T), [t for t in T if t[:1] in "图表"])
cells = [[xf.para_text(p) for p in t.iter(W("p"))] for t in d.element.body.iter(W("tbl")) if "序号" in "".join(x.text or "" for x in t.iter(W("t")))]
ok("表格里自动编号的序号还在", cells and all(c[2] and c[4] for c in cells), cells)
li = next(p for t, p in paras(d) if t == "列表第一项")
ok("列表保留编号，首行缩进两字、回行顶格", li.find(W("pPr") + "/" + W("numPr")) is not None and li.find(W("pPr") + "/" + W("ind")).get(W("left")) == "0")
ok("软回车排的诗句一行一段", {"衙斋卧听萧萧竹，", "疑是民间疾苦声。", "些小吾曹州县吏，", "一枝一叶总关情。"} <= set(T), T)
ok("着重号保留", any(True for _ in d.element.body.iter(W("em"))))
ok("声明标题折成两行：封面照换，标题按模板的折法", "封面换成学校" in rep and T[T.index("西安财经大学") + 1] == "本科毕业论文（设计）独创性及知识产权声明", (T[:14], rep[:600]))
ok("Word 题注稿自检不误报", "内容缺失" not in chk and "上方不是" not in chk and "像是写成正体的变量" not in chk, chk[-900:])

print("七之五、回归表、变量名、代码、并排图")


def sub_run(p, t):
    p.add_run(t).font.subscript = True


def b11(d):
    d.add_heading("1 绪论", 1)
    d.add_paragraph("说明[1][2][3][4]。模型见式（1）。")
    d.add_paragraph()._p.append(parse_xml(f'<m:oMath {nsdecls("m")}><m:sSub><m:e><m:r><m:t>FC</m:t></m:r></m:e><m:sub><m:r><m:t>it</m:t></m:r></m:sub></m:sSub>'
                                          f'<m:r><m:t>=</m:t></m:r><m:sSub><m:e><m:r><m:t>DIF</m:t></m:r></m:e><m:sub><m:r><m:t>it</m:t></m:r></m:sub></m:sSub></m:oMath>'))
    d.paragraphs[-1].add_run(" (1)")
    p = d.add_paragraph("其中，FC 为融资约束，DIF 为数字化转型，DIF2 为替换变量，GDP 不变；μ")
    sub_run(p, "i")
    p.add_run(" 为个体效应，样本 i=1,2,…,n。回归结果见表1和表2。")
    head = [("", "(1)", "(2)", "(3)"), ("被解释变量", "FC", "KZ", "2SLS")]
    d.add_paragraph("表1 基准回归")
    tbl(d, head + [("DIF", "−0.01***", "−0.02**", "0.03"), ("", "(−3.8)", "(−2.5)", "(1.1)"), ("N", "25874", "22448", "100"), ("R²", "0.5", "0.6", "0.7")])
    d.add_paragraph("注：括号内为 t 值。")
    d.add_paragraph("***、**、* 分别表示在 1%、5%、10% 的水平上显著。")
    d.add_paragraph("由表1可见，系数为负。")
    d.add_paragraph("表2 稳健性检验")
    rows = []
    for k in range(9):
        rows += [(f"变量{'甲乙丙丁戊己庚辛壬'[k]}", "0.1", "0.2", "0.3"), ("", "(1.1)", "(1.2)", "(1.3)")]
    tbl(d, [("", "(1)", "(2)", "(3)"), ("", "替换变量", "滞后1期", "剔除2020年")] + rows)
    d.add_paragraph("Notes: t statistics in parentheses.")
    d.add_paragraph("由表2可见，结果稳健。说明：这一段不是表注。")
    d.add_paragraph("说明：本文数据来自公开渠道，这是正文。")


d, rep, chk = fix(draft(b11, heads=False, decl=("西安财经大学本科毕业论文（设计）独创性及知识产权声明", "本人郑重声明：所呈交的毕业论文是本人独立完成的成果。")))
T = texts(d)
ts = [t for t in d.element.body.iter(W("tbl")) if "(1)" in "".join(x.text or "" for x in t.iter(W("t"))) and xf.equation_cells(t) is None]
ts = [t for t in ts if len(t.findall(W("tr"))) > 3]
ok("两层表头：带数字的列说明、“被解释变量”都算表头", [xf.header_rows(t) for t in ts] == [2, 2], [xf.header_rows(t) for t in ts])
hd = Document()
for row in (["甲", "3.5±0.2", "12/30"], ["", "训练集1", "2021年"]):       # 数据行不算表头，名称行算
    t = tbl(hd, (("组别", "结果", ""), row, ("乙", "3.1±0.4", "10/30")))
    t.cell(0, 1).merge(t.cell(0, 2))
ok("合并单元格的表头下面：3.5±0.2 是数据，训练集1、2021年 是名称", [xf.header_rows(t._tbl) for t in hd.tables] == [1, 2], [xf.header_rows(t._tbl) for t in hd.tables])
keep = [any(True for _ in tr.iter(W("keepNext"))) for tr in ts[1].findall(W("tr"))]
ok("长表里系数行和 t 值行不分开，表注前留三行", all(keep[2::2]) and not keep[3] and all(keep[-3:]), keep)
st = {t: next(x.name for x in d.styles if x.style_id == p.find(W("pPr") + "/" + W("pStyle")).get(W("val"))) for t, p in paras(d) if p.find(W("pPr") + "/" + W("pStyle")) is not None}
ok("表注的续行、英文表注都按表注排", sum(v == "表注" for v in st.values()) == 3, st)
ital = lambda p, s: "".join(t.text or "" for r in p.iter(W("r")) if r.find(W("rPr") + "/" + W("i")) is not None for t in r.iter(W("t")))
p = next(p for t, p in paras(d) if t.startswith("其中，FC"))
ok("公式里的变量名正文里也用斜体，数字和 GDP 用正体，μ_i 的 i 斜体", ital(p, 0) == "FCDIFDIFiin", ital(p, 0))
ok("回归表里 N、KZ 也用斜体", {"N", "KZ", "FC", "DIF", "R"} <= {ital(q, 0) for q in ts[0].iter(W("p"))}, {ital(q, 0) for q in ts[0].iter(W("p"))})
ok("写成一行的声明标题折成模板的两行", T[T.index("西安财经大学") + 1] == "本科毕业论文（设计）独创性及知识产权声明", T[:14])
ok("正文里以“说明：”开头的段落不报字号", "应为 9" not in chk, chk[-800:])

PSEUDO = ["输入：用户 u", "输出：列表 L", "1 for each 商品 i do", "2     计算 sim(i, j)", "3 end for", "4 按 score 排序", "5 return L"]
SQL = ["SELECT g.id, g.name", "FROM goods g", "WHERE g.status = 1   -- 只查在售商品", "  AND g.price > 10", "LIMIT 0, 10;"]
JSON_ = ["{", '  "code": 200,', '  "data": {', '    "msg": "成功"', "  }", "}"]
SHELL = ["$ mvn clean package", "$ scp -r dist root@host:/data", "$ systemctl restart nginx"]
TREE = ["campus/", "├─ src  源码", "│  ├─ controller  控制器", "└─ pom.xml"]
NGINX = ["server {", "    listen 80;", "}"]


def b12(d):
    for t in ("第一章 绪论", "第二章 技术", "第三章 设计"):
        d.add_heading(t, 1)
        d.add_paragraph("正文内容。")
    d.add_paragraph("算法如下：")
    for block in (PSEUDO, SQL, JSON_, SHELL, TREE):
        for x in block:
            d.add_paragraph(x)
        d.add_paragraph("以上是说明，这一句是正文。")
    d.add_paragraph("令牌在 parts[1] 中，编号在 args[0]，取 matrix[2][3]，页码 page=[1]，方法见文献[1]，随机森林[2][3][4]效果好。")
    d.add_paragraph("如图3-1和图3-2所示，单独的见图3-3。")
    p = d.add_paragraph()
    for _ in range(2):
        p.add_run().add_picture(png(), width=Cm(5))
    d.add_paragraph("图3-1 登录页面　　　　图3-2 注册页面")
    d.add_paragraph("由图3-1和图3-2可见，界面简洁。")
    d.add_picture(png(), width=Cm(5))
    d.add_paragraph("图3-3 列表页面")
    d.add_paragraph("由图3-3可见，列表清楚。配置如下。")
    box = "".join(f'<w:p><w:r><w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/></w:rPr><w:t xml:space="preserve">{x}</w:t></w:r></w:p>' for x in NGINX)
    d.add_paragraph()._p.append(parse_xml(f'<w:r {nsdecls("w")} xmlns:v="urn:schemas-microsoft-com:vml"><w:pict><v:shape style="position:absolute;width:300pt;height:60pt">'
                                          f'<v:textbox><w:txbxContent>{box}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>'))
    for _ in range(4):
        d.add_paragraph()
    d.add_paragraph("\tpublic boolean preHandle(HttpServletRequest request, HttpServletResponse response, Object handler) {")
    d.add_paragraph("\t\treturn true;")
    d.add_paragraph("\t}")
    d.add_paragraph("以上就是配置。")
    t = d.add_table(rows=1, cols=1)
    t.cell(0, 0).text = SQL[0]
    for x in SQL[1:]:
        t.cell(0, 0).add_paragraph(x)


d, rep, chk = fix(draft(b12, heads=False))
T = texts(d)
code = [t.replace("‍", "") for t, p in paras(d) if p.find(W("pPr") + "/" + W("pStyle")) is not None and p.find(W("pPr") + "/" + W("pStyle")).get(W("val")) == "XufeCode"]
ok("伪代码、SQL、JSON、命令、目录树、文本框里的代码都按代码排，缩进不变", all(x in code for b in (PSEUDO, SQL, JSON_, SHELL, TREE, NGINX) for x in b),
   [x for b in (PSEUDO, SQL, JSON_, SHELL, TREE, NGINX) for x in b if x not in code])
h1 = [p.text for p in d.paragraphs if p.style.name == "Heading 1"]
ok("伪代码的行号不当成章标题", len(h1) == 3, h1)
ok("一行两个图题：两个编号都改，后面的图号不错位", {"图1 登录页面", "图2 注册页面", "图3 列表页面"} <= set(T) and has(d, "如图1和图2所示，单独的见图3"), [t for t in T if "图" in t])
p = next(p for t, p in paras(d) if t.startswith("令牌在"))
up = [t.text for r in p.iter(W("r")) if r.find(W("rPr") + "/" + W("vertAlign")) is not None for t in r.iter(W("t"))]
ok("数组下标不当引用，真引用照样上角标", "parts[1] 中" in xf.para_text(p) and "matrix[2][3]，" in xf.para_text(p) and "page=[1]" in xf.para_text(p)
   and re.findall(r"\d", "".join(up)) == ["1", "2", "3", "4"], (xf.para_text(p), up))
p = next(p for t, p in paras(d) if "preHandle" in t)
ok("制表符缩进的长代码：折行往里缩，制表位照旧", p.find(W("pPr") + "/" + W("ind")).get(W("hanging")) == "960" and p.find(W("pPr") + "/" + W("tabs")) is not None)
k = [t for t, _ in paras(d)].index("}")
ok("文本框下面垫位置的空行去掉", sum(not t.strip() for t, _ in paras(d)[-30:]) < 12)

print("七之六、法学、问卷、财务稿")


def b13(d):
    for t in ("一、引言", "（一）立法演进", "1.1994年《劳动法》的出台", "2.20世纪90年代以后"):
        r = d.add_paragraph().add_run(t)
        r.bold = True
        if not t.startswith(("1.", "2.")):
            d.add_paragraph("这一部分的正文内容，写得稍微长一些，用来和标题区分开。")
    d.add_paragraph("判断时主要考虑以下三个因素：")
    for t in ("（一）平台对劳动过程的控制程度", "（二）劳动者对平台的经济依赖", "（三）算法在其中的作用"):
        d.add_paragraph(t)
    d.add_paragraph("学界对此已有讨论[1][2][3][4]。具体案情见同前注[3]，另见前引[2]，前引文献[2]也持此说。规范依据：①劳动法；②劳动合同法；③民法典。")
    p = d.add_paragraph("这是一段独立成段的引文，左右都缩进了两个字，原稿里还用了楷体，修正时按规范统一成正文格式。")
    p.paragraph_format.left_indent = p.paragraph_format.right_indent = Pt(24)
    r = d.add_paragraph().add_run("二、裁判实践")
    r.bold = True
    d.add_paragraph("本部分的讨论承接本文一（一）的结论。")


d, rep, chk = fix(draft(b13, refs=REFS + ["《中华人民共和国劳动合同法》（2012年修正）"], heads=False))
T = texts(d)
H = [t for t, p in paras(d) if p.find(W("pPr") + "/" + W("pStyle")) is not None and has_outline(d, p)]
ok("“1.1994年……”“2.20世纪……”是三级标题，年份不动", {"1.1.1 1994年《劳动法》的出台", "1.1.2 20世纪90年代以后"} <= set(H), H)
ok("冒号后面的（一）（二）（三）短列项不当标题", not any("控制程度" in t or "经济依赖" in t for t in H), H)
t = next(t for t in T if "具体案情" in t)
ok("“同前注[3]”“前引[2]”指脚注，不改号", "同前注[3]" in t and "前引[2]" in t, t)
ok("句子里的①②③有提示", "当序号（如“①劳动法" in rep, rep[-1500:])
ok("参考文献末尾没编号的法律法规接着编号", any(re.match(r"^\[5\]\s*《中华人民共和国劳动合同法》", t) for t in T), T[-6:])
ok("独立引文统一成正文有说明", "独立成段的引文" in rep)
ok("“本文一（一）”按旧编号的提法有提示", "本文一（一）" in rep)


def b14(d):
    d.add_heading("1 绪论", 1)
    d.add_paragraph("说明[1][2][3][4]。样本数据见表1，*p<0.05，F(2,309)=3.12，t(311)=2.31。各题项详见附表1。")
    p = d.add_paragraph()
    caption(d, "表", 1, "收入构成", "表")
    t = tbl(d, (("单位：万元", "", ""), ("项目", "2024年", "2025年"), ("营业收入", "6,134.78", "7,201.54"), ("净利润", "412.57", "331.03")))
    t.cell(0, 0).merge(t.cell(0, 2))
    d.add_paragraph("资料来源：公司年报。注：金额为合并报表口径。")
    d.add_paragraph("由表1可见，收入增长。测量题项见表2。")
    d.add_paragraph("表2 测量题项（N=312）")
    rows = [("变量", "题项编号", "题项内容", "来源")]
    for k, (a, src) in enumerate((("主播魅力（AT）", "Xu 等（2020）"), ("互动性（IA）", "Wongkitrungrueng 和 Assarut（2020）"))):
        rows += [(a, f"A{k}{i}", "观看直播时，我能感受到与主播和其他观众之间的互动氛围", src) for i in range(3)]
    t = tbl(d, rows)
    for k in (1, 4):
        for c in (0, 3):
            text = t.cell(k, c).text
            t.cell(k, c).merge(t.cell(k + 2, c)).text = text
    d.add_paragraph("由表2可见，题项完整。回归模型如下：")
    d.add_paragraph("PI=α0+α1AT+α2IA+α3PM+α4PV+α5Gender+α6Grade+α7Income+ε    （1）")
    d.add_paragraph("标准误的计算采用企业层面聚类的方法，详见下文的稳健性检验部分。")


d, rep, chk = fix(draft(b14, appendix=lambda d: [d.add_paragraph(t) for t in ("附录A 问卷", "问卷正文。", "附录B 统计表", "表1 各题项的描述性统计结果")] and tbl(d), heads=False))
T = texts(d)
ok("表题有的是域、有的手打：转成固定文字", not any("SEQ" in (x.text or "") for x in d.element.body.iter(W("instrText"))) and any(t.startswith("表2 测量题项") for t in T), [t for t in T if t.startswith("表")])
t1 = next(t for t in d.tables if any("营业收入" in c.text for c in t._cells))
ok("表格第一行的“单位：万元”挪到表的右上方", t1.cell(0, 0).text.strip() == "项目" and "万元" in T, [c.text for c in t1._cells][:4])
ok("表注中间的“注：”换成“说明：”", any("公司年报。说明：金额" in t for t in T))
ok("“附表1”跟着改成附录里的编号", any("详见附录2表1" in t for t in T), [t for t in T if "详见" in t])
ital = lambda p: "".join(t.text or "" for r in p.iter(W("r")) if r.find(W("rPr") + "/" + W("i")) is not None for t in r.iter(W("t")))
p = next(p for t, p in paras(d) if "F(2,309)" in t)
ok("*p<0.05、F(2,309)=、t(311)= 用斜体", ital(p) == "pFt", ital(p))
ok("表题里的 N=312 用斜体", ital(next(p for t, p in paras(d) if t.startswith("表2 测量题项"))) == "N")
t2 = next(t for t in d.tables if any("题项编号" in c.text for c in t._cells))
w = [int(g.get(W("w"))) for g in t2._tbl.iter(W("gridCol"))]
ok("纵向合并的长单元格不挤占别的列：“题项编号”排得下一行", w[1] >= 4 * 210 + 216, w)
st = {t: next(x.name for x in d.styles if x.style_id == p.find(W("pPr") + "/" + W("pStyle")).get(W("val"))) for t, p in paras(d) if p.find(W("pPr") + "/" + W("pStyle")) is not None}
ok("以“标准误”开头的正文不当表注", next(v for k, v in st.items() if k.startswith("标准误")) == "论文正文")

md = Document()                # 纵向合并的一组太长，从中间拆开，再并回去
t = tbl(md, [("变量", "题项")] + [("变量甲", f"题{i}") for i in range(8)])
t.cell(1, 0).merge(t.cell(8, 0)).text = "变量甲"
rows = t._tbl.findall(W("tr"))
before = [xf._row_text(tr) for tr in rows]
xf.split_merged_cells(rows, 5)
ok("从合并单元格中间拆开：续表里的文字再写一遍", xf._row_text(rows[5]) == "变量甲题4" and xf._row_text(rows[6]) == "题5")
for tr in rows[5:]:
    t._tbl.remove(tr)
xf._rejoin_merge(t._tbl, rows[5])
ok("续表并回原表时合并单元格接上", xf._row_text(rows[5]) == "题4", xf._row_text(rows[5]))


def b15(d):                    # 伪代码的行号恰好接着下一章的章号，标题没用样式
    for t in ("1 绪论", "2 相关技术", "3 算法设计"):
        d.add_paragraph().add_run(t).bold = True
        d.add_paragraph("正文内容[1][2][3][4]，写得稍微长一些，用来和标题区分开。")
    for t in ("输入：用户 u", "输出：列表 L", "1 for each 商品 i do", "2     计算 sim(i, j)", "3 end for"):
        d.add_paragraph(t)
    d.add_paragraph("4 实验与分析")
    d.add_paragraph("实验部分的正文内容，写得稍微长一些，用来和标题区分开。")


d, rep, chk = fix(draft(b15, heads=False))
H = [t for t, p in paras(d) if has_outline(d, p)]
ok("伪代码后面的“4 实验与分析”是章标题", "4实验与分析" in H, H)


def b16(d):                    # 反过来：第 3 章里的算法最后一步是“4 按……排序”，不是下一章
    for t in ("1 绪论", "2 相关技术", "3 算法设计"):
        d.add_heading(t, 1)
        d.add_paragraph("正文内容[1][2][3][4]。")
    for t in ("输入：用户 u", "输出：列表 L", "1 for each 商品 i do", "2     计算 sim(i, j)", "3 end for", "4 按 score 降序排序，取前 N 个", "5 return L"):
        d.add_paragraph(t)
    d.add_heading("4 实验与分析", 1)
    d.add_heading("4.1 数据集", 2)
    d.add_paragraph("实验部分的正文内容。")


d, rep, chk = fix(draft(b16, heads=False))
st = {t.replace("\u200d", ""): next(x.name for x in d.styles if x.style_id == p.find(W("pPr") + "/" + W("pStyle")).get(W("val"))) for t, p in paras(d) if p.find(W("pPr") + "/" + W("pStyle")) is not None}
ok("伪代码最后的文字步骤还是代码", all(v == "程序代码" for k, v in st.items() if k.startswith(("4 按", "5 return"))) and any(k.startswith("4 按") for k in st), st)

def skipped(nums, cites):
    """参考文献列表的序号是 nums，正文依次引用 cites：返回 ({原引用号: 现在指到的条目原来的号}, 输出, 自检)。"""
    def body(d):
        d.add_heading("1 绪论", 1)
        for c in cites:
            d.add_paragraph(f"这是引用第{c}号文献的一段正文，内容写得稍微长一点[{c}]。")
        tbl(d, (("文献", "结论"), (f"[{cites[-1]}]", "第末号")))
    d, rep, chk = fix(draft(body, refs=[f"[{n}] 作者{'甲乙丙丁戊己庚'[k]}. 题名原号{n}第{k}条[J]. 经济研究, 2021(3): 1-9." for k, n in enumerate(nums)], heads=False))
    T, refs, got = texts(d), {}, {}
    for t in T:
        m = re.match(r"\[(\d+)\].*原号(\d+)第(\d)条", t)
        if m:
            refs[int(m.group(1))] = (int(m.group(2)), int(m.group(3)))
    for t in T:
        m = re.search(r"引用第(\d+)号.*\[(\d+)\]", t)
        if m:
            got[int(m.group(1))] = refs.get(int(m.group(2)))
    cell = next((t for t in T if re.fullmatch(r"\[\d+\]", t)), "[0]")
    return got, refs.get(int(cell[1:-1])), rep, chk


g, cell, rep, chk = skipped([1, 2, 4, 5, 6], [1, 2, 4, 5, 6])
ok("文献列表跳号：正文、表格里的引用跟着条目走", {k: v[0] for k, v in g.items()} == {1: 1, 2: 2, 4: 4, 5: 5, 6: 6} and cell[0] == 6 and "引用错位" not in chk, (g, cell))
g, cell, rep, chk = skipped([1, 2, 3, 3, 4, 5], [1, 2, 3, 4, 5])
ok("文献列表重号：后面的引用不错位，重的那个提示", {k: v[0] for k, v in g.items()} == {1: 1, 2: 2, 3: 3, 4: 4, 5: 5} and "[3] 出现了不止一次" in rep and "引用错位" not in chk, (g, chk[-400:]))
g, cell, rep, chk = skipped([2, 1, 3], [1, 2, 3])
ok("文献列表次序颠倒：引用跟着条目走", {k: v[0] for k, v in g.items()} == {1: 1, 2: 2, 3: 3}, g)
g, cell, rep, chk = skipped([1, 2, 4, 5], [1, 2, 3, 4, 5])
ok("引用了列表里没有的 [3]：不重新编号，只提示", {k: v and v[0] for k, v in g.items()} == {1: 1, 2: 2, 3: None, 4: 4, 5: 5} and "正文引用了 [3]" in rep, g)
g, cell, rep, chk = skipped([1, 2, 3, 1, 2], [1, 2, 3, 4, 5])
ok("文献分组各自编号、正文按总次序引用", [v[1] for v in g.values()] == [0, 1, 2, 3, 4] and "按整个列表从上到下数" in rep and "引用错位" not in chk, (g, chk[-400:]))

print("七之七、按参考论文核对过的版式")


def b17(d):
    d.add_heading("1 绪　论", 1)
    d.add_paragraph("正文一[1]。")
    d.add_heading("1.1 项目概况", 2)
    d.add_paragraph("正文二[2]。")
    d.add_heading("1.2Spark 简介", 2)
    d.add_paragraph("正文三[3]。")
    d.add_heading("2 理论基础", 1)
    d.add_heading("3.1项目需求", 2)              # 章号写错的，编号后又没有空格
    d.add_paragraph("正文四[4]。")
    d.add_heading("3 个案研究", 1)
    d.add_heading("3.1 “双十一”案例", 2)
    d.add_paragraph("正文五，见表1。")
    d.add_paragraph("表1 样本")
    t = d.add_table(rows=3, cols=2)
    for r, row in enumerate((("名称", "数量"), ("甲", "12"), ("乙", "30"))):
        for c, x in enumerate(row):
            t.cell(r, c).paragraphs[0].add_run(x).bold = r == 0
    d.add_heading("4 实现", 1)
    d.styles.add_style("HTML Preformatted", 1)
    d.add_paragraph("针对新增排片这一用例，管理员在操作时，系统要核查时间是否和同影厅的其他场次冲突，测试步骤见图1。", style="HTML Preformatted")
    d.add_picture(png(200, 100))
    d.add_paragraph("图1 流程")
    d.add_paragraph("部署见图2。")
    p = d.add_paragraph()
    p.add_run().add_picture(png(200, 100))
    p.add_run("图2 部署")
    d.add_heading("5 总结", 1)
    d.styles.add_style("MTEquationSection", 2).font.hidden = True
    p = d.add_paragraph("全文总结。")
    p.add_run("公式章 2 节 1", style="MTEquationSection")


dd = draft(b17, heads=False)
for p in dd.paragraphs:
    if p.text.startswith("关键词"):
        p.add_run("；LSTM 模型")
    elif p.text.startswith("本文研究客户流失预警。"):
        p.add_run("AUC 为 0.87。")
d, rep, chk = fix(dd)
T = texts(d)
ok("编号后面不打空格，字母开头的打一个；两个字的章标题字间不空格", {"1绪论", "1.1项目概况", "1.2 Spark 简介", "2理论基础", "2.1项目需求", "3个案研究", "3.1“双十一”案例"} <= set(T), T)
d.save(os.path.join(TMP, "h.docx"))
ok("编号紧挨着“项、个”的标题，再修一遍不会多编一次号", texts(fix(os.path.join(TMP, "h.docx"))[0]) == T)
ok("自检没有字体、行距、缩进的问题", not re.search(r"应为|缩进", chk[chk.find("问题"):]), chk[-900:])


def look(d, start):
    """段落样式里的（西文字体, 字号, 对齐, 首行缩进, 行距）。"""
    p = next(p for p in d.paragraphs if p.text.startswith(start))
    f, r = p.paragraph_format, p.style.element.find(W("rPr") + "/" + W("rFonts"))
    s = p.style.paragraph_format
    return (r.get(W("ascii")) if r is not None else None, s.first_line_indent.pt if s.first_line_indent else 0, f.left_indent.pt if f.left_indent else 0)


ok("中文摘要、关键词、论文题目里的字母数字用规范写的字体", [look(d, x)[0] for x in ("本文研究", "关键词", "客户流失预警研究")] == ["宋体", "宋体", "黑体"],
   [look(d, x) for x in ("本文研究", "关键词", "客户流失预警研究")])
ok("英文摘要各段顶格", next(p for i, p in enumerate(d.paragraphs) if d.paragraphs[i - 1].text == "" and d.paragraphs[i - 2].text == "Abstract")
   .style.paragraph_format.first_line_indent.pt == 0)
ok("目录的编号、页码用宋体", all(d.styles[f"toc {k}"].element.find(W("rPr") + "/" + W("rFonts")).get(W("ascii")) == "宋体" for k in (1, 2, 3)))
ok("签名、专业、学号左端对齐", [look(d, x)[2] for x in ("毕业论文签名", "专业：", "学号：")] == [288] * 3, [look(d, x) for x in ("毕业论文签名", "专业：", "学号：")])
H = [p for p in d.paragraphs if p.style.name.lower() == "heading 1"]
ok("上一章以图、表结尾，下一章标题上方也不多空行", len(H) == 5 and all(p.paragraph_format.page_break_before for p in H[1:]),
   [(p.text, p.paragraph_format.page_break_before) for p in H])
ok("带“HTML 预设格式”样式的中文段落是正文", next(p for p in d.paragraphs if p.text.startswith("针对新增")).style.name == "论文正文")
ok("图片和图题写在同一段的拆成两段", [p.style.name for p in d.paragraphs if p.text.startswith("图2 部署")] == ["Caption"]
   and "图题上方不是图片" not in chk, [p.style.name for p in d.paragraphs if p.text.startswith("图2")])
ok("靠字符样式隐藏的标记还是隐藏的", [r.font.hidden for p in d.paragraphs for r in p.runs if "公式章" in r.text] == [True])
ok("表头不加粗", not any(r.bold for c in d.tables[-1].rows[0].cells for p in c.paragraphs for r in p.runs))
ok("页码是 Calibri 五号", d.styles["footer"].font.name == "Calibri" and d.styles["footer"].font.size.pt == 10.5)

H[2]._p.addprevious(d.add_paragraph()._p)            # 第 3 章标题上方多一个空行，另外几章没有
H[2]._p.getprevious().get_or_add_pPr().append(H[2]._p.pPr.find(W("pageBreakBefore")))
d.save(os.path.join(TMP, "h.docx"))
ok("自检报出各章标题离页顶的距离不一样", "各章标题离页顶的距离不一样" in run("check_format.py", os.path.join(TMP, "h.docx")))



def b18(d):
    d.add_heading("1 绪论", 1)
    d.add_paragraph("正文一[1][2][3][4]，见表1。")
    d.add_paragraph("表1 样本")
    tbl(d)
    d.add_paragraph("")
    d.add_comment(d.add_paragraph("").add_run(""), text="表1 的作用是什么？", author="老师")      # 批注落在空行上
    d.add_heading("2 结论", 1)
    d.add_paragraph("全文总结。")


dd = draft(b18, heads=False)
i = next(i for i, p in enumerate(dd.paragraphs) if p.text.startswith("1 绪论"))
for k, t in enumerate(("目录", "1 绪论\t1", "2 结论\t2")):
    q = dd.paragraphs[i + k].insert_paragraph_before(t)
    if k == 1:
        dd.add_comment(q.runs, text="目录太短", author="老师")
dd.add_comment(dd.paragraphs[0].runs, text="题目再斟酌", author="老师")
d, rep, _ = fix(dd)


def comment_at(d, cid):
    r = next((x for x in d.element.body.iter(W("commentReference")) if x.get(W("id")) == str(cid)), None)
    top = r
    while top is not None and top.getparent() is not d.element.body:
        top = top.getparent()
    return "没了" if top is None else "表" if top.tag == W("tbl") else xf.para_text(top)


at = {c.text: comment_at(d, c.comment_id) for c in d.comments}
ok("批注落在删掉的空行、旧目录、旧封面上时不丢", at.get("目录太短") == "目　　录" and at.get("表1 的作用是什么？") == "表" and at.get("题目再斟酌", "没了") != "没了", at)

print("七之九、目录、正文前不补空白页")
sys.path.insert(0, S)
import word_tools as wt  # noqa: E402

d, _, _ = fix(draft(lambda d: d.add_paragraph("正文[1][2][3][4]。")))
T, n_para = texts(d), len(list(d.element.body.iter(W("p"))))
holders = wt._sect_paras(d)
for p in holders[1:3]:               # 照 v1.0.2 的做法，在目录、正文前各补一个空白页
    sect = p.find(W("pPr") + "/" + W("sectPr"))
    a, b = d.add_paragraph()._p, d.add_paragraph()._p
    a.get_or_add_pPr().append(a.makeelement(W("pageBreakBefore"), {}))
    b.get_or_add_pPr().append(sect)
    p.addnext(a)
    a.addnext(b)
old = os.path.join(TMP, "pad.docx")
d.save(old)
chk = run("check_format.py", old)
ok("自检提醒旧版补的空白页，不再要求正文落在第奇数张", "有 2 个空白页" in chk and "奇数页[" not in chk, chk[-700:])
dd = Document(old)
ok("刷新时去掉旧版补的空白页，别的不变", wt._unpad(dd) == 2 and len(list(dd.element.body.iter(W("p")))) == n_para and texts(dd) == T
   and len(wt._sect_paras(dd)) == len(holders) and wt._unpad(dd) == 0)
d2, _, chk = fix(Document(old))
ok("把带空白页的旧成品重新修正，空白页也去掉", wt._unpad(d2) == 0 and "个空白页" not in chk and len(list(d2.element.body.iter(W("p")))) == n_para)

print("八、自检：写法不同但合规的不报，规范点名的错误要报")
fix(draft(b3))
good = os.path.join(TMP, "good.docx")
shutil.copy(os.path.join(TMP, "b.docx"), good)


def mutate(name, *pairs):
    out = os.path.join(TMP, "m.docx")
    with zipfile.ZipFile(good) as a, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as b:
        for n in a.namelist():
            s = a.read(n)
            if n == name:
                t = s.decode("utf8")
                for old, new in pairs:
                    t2 = re.sub(old, new, t)
                    assert t2 != t, old
                    t = t2
                s = t.encode("utf8")
            b.writestr(n, s)
    return "\n".join(cf.check(out).issues)


base = "\n".join(cf.check(good).issues)
X = "word/document.xml"
ok("行距写成 20pt、对齐写成 start 不报错", mutate("word/styles.xml", (r'w:line="400"', 'w:line="20pt"'), (r'<w:jc w:val="left"/>', '<w:jc w:val="start"/>')) == base)
ok("A4 差 1 缇不报", mutate(X, (r'w:w="11906"', 'w:w="11907"'), (r'w:h="16838"', 'w:h="16839"')) == base)
for name, pair, want in (
        ("声明正文改字号", (r"(所呈交的毕业论文)", r"\1"), None),
        ("图编号跳号", (r">图2 变化趋势<", ">图5 变化趋势<"), "图编号"),
        ("关键词用逗号", (r"客户流失；预警", "客户流失，预警"), "分号"),
        ("“摘要”不空格", (r"摘　要", "摘要"), "摘　要"),
        ("附录A", (r">致　谢<", ">致谢<"), "致　谢")):
    if want:
        got = mutate(X, pair)
        ok("自检报出：" + name, want in got, got)

ok("自检：字体名写成 SimSun、SimHei 不报", mutate("word/styles.xml", (r'="宋体"', '="SimSun"'), (r'="黑体"', '="SimHei"')) == base)
ok("自检：装订线要报", "装订线" in mutate(X, (r'w:gutter="0"', 'w:gutter="567"')))
ok("自检：图题行距改成单倍要报", "行距" in mutate("word/styles.xml", (r'(?s)(w:styleId="Caption".*?w:line=")400(" w:lineRule=")exact', r"\g<1>240\g<2>auto")))


def bare_pic(d):
    b3(d)
    d.add_paragraph("另有一张流程图。")
    d.add_picture(png(), width=Cm(5))
    d.add_paragraph("上面这张忘了写图题,很不应该。")


d, rep, chk = fix(draft(bare_pic))
ok("没有图题的图片、中文里的半角标点：修正时提示，自检也报", "没有图题" in rep and "没有图题" in chk and "半角标点" in rep and "半角标点" in chk, (rep[-700:], chk[-700:]))
d = draft(b3)
d.paragraphs[0].runs[0].text = "论文题目：客户留存决策研究"
_, rep, chk = fix(d)
ok("封面题目和摘要页题目不一样要提示", "不一样" in rep and "不一样" in chk, (rep[-500:], chk[-500:]))

print("九、Markdown 生成")
md = r"""---
题目: 测试
姓名: 张三
---
# 摘要
摘要内容。
关键词：甲；乙；丙
# Abstract
Content.
Key Words: A, B, C
# 绪论
## 基于 $R^2$ 的**比较**
显著性：***p<0.01，**p<0.05；***、**表示。涨到$200，另有 US$5，\*星\*。
正文***粗斜***与`code`，前人研究[2]，再看[1]，见表1、图1。脚注[^a]。
表：系数 $\beta$ 的估计
| 变量 | 值\|单位 |
| --- | --- |
| $|x|$ | `a|b` |
说明：$\hat y$ 为预测值。
由表1可见。
$$ P(A\mid B) = \frac12 \xrightarrow{p} \lvert x\rvert^\top $$
[^a]: 其中 $x_i$ 为样本。
# 参考文献
甲.书[M].北京:社,2020.
乙.文[J].刊,2021,1(1):1-2.
# 附录A 补充说明
附录内容。
"""
open(os.path.join(TMP, "t.md"), "w", encoding="utf-8").write(md)
out = run("build_thesis.py", os.path.join(TMP, "t.md"), "-o", os.path.join(TMP, "t.docx"))
d = Document(os.path.join(TMP, "t.docx"))
h = next(p for t, p in paras(d) if t.startswith("1.1"))
ok("标题里的公式、加粗", h.find(".//" + M("oMath")) is not None and "*" not in xf.para_text(h) and "$" not in xf.para_text(h), xf.para_text(h))
ok("***、反引号", has(d, "正文粗斜与code"), texts(d))
t0 = [t for t in d.element.body.iter(W("tbl")) if "变量" in "".join(x.text or "" for x in t.iter(W("t")))][-1]
cells = ["".join(x.text or "" for x in tc.iter(W("t"), M("t"))) for tc in t0.iter(W("tc"))]
ok("单元格里的竖线", cells == ["变量", "值|单位", "|x|", "a|b"], cells)
ok("生成时也按引用先后重排文献", [t for t in texts(d) if t.startswith("[1]")][0].startswith("[1]\t乙"), texts(d)[-8:])
ok("显著性星号、美元符号、转义的星号照原样输出", has(d, "显著性：***p<0.01，**p<0.05；***、**表示。涨到$200，另有 US$5，*星*。"), texts(d))
ok("附录A 标题拆成附录1和题名", "附录" in texts(d) or "附录1" in texts(d) and "补充说明" in texts(d), texts(d)[-5:])
fn = zipfile.ZipFile(os.path.join(TMP, "t.docx")).read("word/footnotes.xml").decode("utf8")
ok("脚注里的公式", "<m:oMath" in fn and "$" not in fn)

print("九之二、Markdown 写得不规范")
png(1200, 600)
md = r"""---
题目: 测试
---
# 致谢
感谢。
#绪论
##小节一
<!-- 作者注 -->
> 引用的话。
---
见[数据网站](http://a.com/x)。温度-5度，较上年-3%，2015年-2020年，3%-5%。见图1、图2、图3。
![半宽](p.png){width=50%}
![毫米](p.png){width=100mm}
![](p.png)
![甲](p.png){width=7.5cm} ![乙](p.png){width=7.5cm}
$$ y = \beta \ln GDP_{it} + \sum_k \gamma_k Control_{k,it} \tag{1} $$
表：甲
| a | b |
| --- | --- |
| 1 | 2 | 3 |
$$ x = 1
后面的正文。
### 紧跟图的小节
![丙](p.png){width=5cm}
# 参考文献
1) 甲.书[M].北京:社,2020.
2）乙.书[M].北京:社,2020.
5 丙.书[M].北京:社,2020.
① 丁.书[M].北京:社,2020.
# 附录1 材料
## 小标题一
内容。
## 小标题二
内容。
# Abstract
A.
# 摘要
甲。
关键词：甲
"""
open(os.path.join(TMP, "s.md"), "w", encoding="utf-8").write(md)
out = run("build_thesis.py", os.path.join(TMP, "s.md"), "-o", os.path.join(TMP, "s.docx"))
d = Document(os.path.join(TMP, "s.docx"))
T = texts(d)
order = [T.index(x) for x in ("摘　要", "Abstract", "1绪论", "参考文献", "附录1", "致　谢")]
ok("各部分写乱了按装订顺序排好", order == sorted(order) and "按装订顺序" in out, T)
ok("漏空格的标题、引用块、注释、链接", {"1.1小节一", "引用的话。"} <= set(T) and not has(d, "作者注") and has(d, "见数据网站。"), T)
ok("负号：温度、百分数算，年份和百分比范围不算", has(d, "温度−5度，较上年−3%，2015年-2020年，3%-5%"), T)
w = [round(x.width / 360000, 1) for x in d.inline_shapes][1:]
ok("图片宽度认 %、mm；并排图 7.5cm 不缩", w == [7.9, 10.0, 15.8, 7.5, 7.5, 5.0], w)
ok("没有图题、表格多一列、\\tag、没结束的 $$ 都提示", all(x in out for x in ("图3 没有图题", "格数和表头", "\\tag{1}", "没有结束的 $$")), out[-1500:])
ok("没结束的 $$ 不吞掉后文", has(d, "后面的正文。"), T)
oms = [o for o in d.element.body.iter(M("oMath"))]
bases = ["".join(t.text or "" for t in x.find(M("e")).iter(M("t"))) for x in oms[0].iter(M("sSub"))]
ok("多字母名称的下标属于整个词、整词斜体", {"GDP", "Control"} <= set(bases) and not any(
    r.find(W("rPr") + "/" + W("i")) is None for r in oms[0].iter(M("r")) if "".join(t.text or "" for t in r.iter(M("t"))) in ("Control", "GDP")), bases)
ok("参考文献自带的 1)、①、5 去掉", [t for t in T if re.match(r"^\[\d\]", t)] == [f"[{k}]\t{n}.书[M].北京:社,2020." for k, n in enumerate("甲乙丙丁", 1)], T)
ok("没写英文题目时留空", "Title" not in T)
h = next(p for t, p in paras(d) if t.endswith("紧跟图的小节"))
ok("标题和图之间的空行与下段同页", h.getnext().find(W("pPr") + "/" + W("keepNext")) is not None)
d2, _, _ = fix(os.path.join(TMP, "s.docx"))
sub = lambda d: [p.find(W("pPr") + "/" + W("pStyle")).get(W("val")) for t, p in paras(d) if t.startswith("小标题")]
nm = lambda d, s: next(x.name for x in d.styles if x.style_id == s)
ok("再修一遍，附录小标题还是附录小标题", [nm(d2, x) for x in sub(d2)] == ["附录小标题"] * 2, [nm(d2, x) for x in sub(d2)])

md = "---\n题目: 测试\n---\n# 摘要\n甲。\n关键词：甲\n# 绪论\n回归结果见表1。\n表：回归结果\n| 变量 | 系数 |\n| --- | --- |\n| 专业性 | 0.31*** |\n***p<0.001，**p<0.01\n由表1可见，系数显著。\n**结论**：系数为正。\n# 致谢\n感谢。\n"
open(os.path.join(TMP, "t.md"), "w", encoding="utf-8").write(md)
run("build_thesis.py", os.path.join(TMP, "t.md"), "-o", os.path.join(TMP, "t.docx"))
d = Document(os.path.join(TMP, "t.docx"))
st = {t: nm(d, p.find(W("pPr") + "/" + W("pStyle")).get(W("val"))) for t, p in paras(d) if p.find(W("pPr") + "/" + W("pStyle")) is not None}
d2, _, _ = fix(os.path.join(TMP, "t.docx"))
st2 = {t: nm(d2, p.find(W("pPr") + "/" + W("pStyle")).get(W("val"))) for t, p in paras(d2) if p.find(W("pPr") + "/" + W("pStyle")) is not None}
ok("Markdown 表格下面的“***p<0.001，**p<0.01”按表注排，再修一遍不变；“**结论**：”照旧是正文",
   st.get("***p<0.001，**p<0.01") == st2.get("***p<0.001，**p<0.01") == "表注" and st.get("结论：系数为正。") == "论文正文", (st, st2))

md = "---\n题目: 测试\n---\n# 摘要\n甲。\n关键词：甲\n# 绪论\n模型为：\n$$ \\mathbf{y} = \\mathbf{X} \\boldsymbol{\\beta} + \\boldsymbol{\\varepsilon} $$\n其中 $\\mathbf{X}$ 为设计矩阵。另有：\n$$ y = a x + b $$\n# 致谢\n感谢。\n"
open(os.path.join(TMP, "v.md"), "w", encoding="utf-8").write(md)
run("build_thesis.py", os.path.join(TMP, "v.md"), "-o", os.path.join(TMP, "v.docx"))
got = "\n".join(cf.check(os.path.join(TMP, "v.docx")).issues)
with zipfile.ZipFile(os.path.join(TMP, "v.docx")) as a, zipfile.ZipFile(os.path.join(TMP, "vb.docx"), "w") as b:
    for n in a.namelist():
        x = a.read(n)
        if n == "word/document.xml":       # 学生选中第二个公式按了加粗：运算符也加粗
            t = x.decode("utf8")
            k = t.rfind("<m:oMath>")
            t = t[:k] + t[k:t.index("</m:oMath>", k)].replace("<w:rPr>", "<w:rPr><w:b/>") + t[t.index("</m:oMath>", k):]
            x = t.encode("utf8")
        b.writestr(n, x)
got2 = "\n".join(cf.check(os.path.join(TMP, "vb.docx")).issues)
ok("向量、矩阵用 \\mathbf 写成粗体不算“公式加黑”；整个公式（运算符也）加粗的照报", "加粗" not in got and "整个加粗" in got2, (got[-400:], got2[-400:]))


print("七之八、文学、英语、统计、会计案例稿")


def b19(d):                    # 封面顶上一行写校名和论文类别，日期单独一行、没写“完成日期：”
    ps = d.paragraphs
    ps[0].insert_paragraph_before("西安财经大学本科毕业论文（设计）")
    ps[6].text = "2027年5月"
    d.add_heading("1.1 背景", 2)
    d.add_paragraph("正文[1][2][3][4]。")


d, rep, chk = fix(draft(b19))
T = texts(d)
ok("校名一行、单独一行的日期也认得出，封面换成模板版式", "封面换成学校 2027 届" in rep and "完成日期：2027年5月　　日" in T and "认不出的一行" not in rep, rep[-800:])
d, rep, chk = fix(draft(lambda d: (d.paragraphs[0].insert_paragraph_before("西安财经大学本科毕业论文（设计）"),
                                   d.paragraphs[1].insert_paragraph_before("学院：信息学院"), d.add_paragraph("正文[1][2][3][4]。"))))
ok("真有模板没有的项时照旧保留原封面，提示里不误说没写“论文题目：”", "模板里没有的一项" in rep and "没写“论文题目：”" not in rep, rep[-600:])


def b20(d):                    # 英语专业：正文是英文，“Table 3-1”“Figures …”这样引用，致谢写成 Acknowledgements
    d.add_paragraph("Frost wrote about roads [1]. Table 3-1 lists the road images, and Table 3-2 lists the seasons [2].")
    center(d.add_paragraph("Table 3-1 Road Images"))
    tbl(d, (("Poem", "Year"), ("The Road Not Taken", "1916")))
    d.add_paragraph("As Table 3-1 shows, roads mean choice; see also Table 1 of Orr (2015) [3].")
    center(d.add_paragraph("Table 3-2 Seasons"))
    tbl(d, (("Season", "Poem"), ("Autumn", "After Apple-Picking")))
    d.add_paragraph("Tables 3-1 and 3-2 together show the pattern [4].")


d, rep, chk = fix(draft(b20, ack="Acknowledgements"))
T = texts(d)
ok("英文正文里的 Table 3-1 跟着图表题改成全文顺序编号，别人论文里的 Table 1 不动",
   has(d, "Table 1 lists the road images, and Table 2 lists") and has(d, "As Table 1 shows") and has(d, "Table 1 of Orr")
   and has(d, "Tables 1 and 2 together") and {"表1 Road Images", "表2 Seasons"} <= set(T), T)
ok("Acknowledgements 认作致谢，换成“致　谢”，排在最后", "致　谢" in T and "Acknowledgements" not in T and T.index("致　谢") > T.index("参考文献"), T)
ok("自检认英文的“Table 1”引用，不报先文后表、不报丢了 Acknowledgements", "先文后表" not in chk and "用表交待" not in chk and "内容缺失" not in chk, chk[-800:])


def b21(d):                    # 会计稿：单独居中的一行文字公式，没写编号
    d.add_paragraph("应收账款周转率的计算公式为：")
    center(d.add_paragraph("应收账款周转率 = 营业收入 ÷ 应收账款平均余额"))
    center(d.add_paragraph("注：以下均取平均值，结果=近似值"))
    d.add_paragraph("由此可见周转率在下降[1][2][3][4]。")


d, rep, chk = fix(draft(b21))
eqs = [p for t, p in paras(d) if p.find(".//" + M("oMath")) is not None]
ok("单独居中带等号的一行按公式排（居中），提示补编号；带逗号的说明句不当公式",
   len(eqs) == 1 and "营业收入" in "".join(x.text or "" for x in eqs[0].iter(M("t"))) and "没有编号" in rep
   and has(d, "注：以下均取平均值，结果=近似值"), rep[-600:])
ok("自检不把公式下面的“注：”当表注", "注：以下均取" not in chk, chk[-600:])


def b24(d):                    # 单独居中、带等号，但不是公式：子图题、表题下的样本量、表注、参数
    d.add_paragraph("不同取值的结果见图1，样本情况见表1[1][2][3][4]。")
    for t in ("（a）K=3", "(b) λ = α/2"):
        center(d.add_paragraph()).add_run().add_picture(png(200, 100))
        center(d.add_paragraph(t))
    center(d.add_paragraph("图1 聚类结果"))
    d.add_paragraph("由图1可见，K=3 时更好。")
    center(d.add_paragraph("表1 样本情况"))
    center(d.add_paragraph("（N=312）"))
    tbl(d)
    center(d.add_paragraph("总分=各项得分之和"))
    d.add_paragraph("由表1可见，样本充足，参数取值如下。")
    center(d.add_paragraph("学习率=0.01"))
    d.add_paragraph("毛利率按下式计算。")
    center(d.add_paragraph("毛利率 = 毛利 ÷ 营业收入"))
    d.add_paragraph("计算结果见下文。")


d, rep, chk = fix(draft(b24))
ok("子图题“（a）K=3”、表题下的“（N=312）”、表注、参数取值不当公式", sum(p.find(".//" + M("oMath")) is not None for _, p in paras(d)) == 1
   and {"（a）K=3", "（N=312）", "学习率=0.01"} <= set(texts(d)), texts(d))


def b22(d):                    # “一、/（一）/1.”编号，三级标题“1.”没加粗
    for t, bold in (("一、绪论", True), ("（一）研究背景", True), ("背景正文，说明研究的现实背景和意义所在，篇幅较长[1]。", False),
                    ("（二）国内外研究现状", True), ("1.国外研究现状", False), ("国外研究起步较早，学者们从多个角度做了研究[2]。", False),
                    ("2.国内研究现状", False), ("国内学者多结合具体企业进行研究，提出了不少建议[3]。", False),
                    ("（三）研究方法", True), ("本文采用以下方法：", False), ("1.文献研究法", False), ("2.案例分析法", False),
                    ("二、结论", True), ("结论正文，总结全文的主要发现和不足之处[4]。", False)):
        p = d.add_paragraph(t)
        p.runs[0].bold = bold


d, rep, chk = fix(draft(b22, heads=False))
T = texts(d)
ok("没加粗的“1.国外研究现状”认作三级标题；冒号后面的短列项照旧是正文",
   {"1.2.1国外研究现状", "1.2.2国内研究现状"} <= set(T) and "1.文献研究法" in T and "2.案例分析法" in T, T)



def b23(d):                    # 英语专业：章标题写成“Chapter One …”（没套样式、加粗），文献标题 Works Cited，附录 Appendix A
    for t, bold in (("Chapter One Introduction", True), ("1.1 Background", True), ("Austen is widely read [1]. Nida's theory is useful [2].", False),
                    ("Chapter Two Analysis", True), ("2.1 Lexical Level", True), ("Booth studies irony [3], and Chen compares versions [4].", False)):
        d.add_paragraph().add_run(t).bold = bold


def app_en(d):
    d.add_paragraph().add_run("Appendix A Translation Samples").bold = True
    d.add_paragraph("Sample 1: It is a truth universally acknowledged.")


d, rep, chk = fix(draft(b23, heads=False, refhead="Works Cited", appendix=app_en, ack="Acknowledgments"))
T = texts(d)
ok("“Chapter One Introduction”认作一级标题，旧编号换成“1”，不会变成“1 Chapter One …”",
   {"1 Introduction", "1.1 Background", "2 Analysis", "2.1 Lexical Level"} <= set(T) and not has(d, "Chapter"), T)
ok("Works Cited、Appendix A 认作参考文献、附录：标题换成“参考文献”“附录1”，附录标题另起一行",
   T.index("参考文献") < T.index("附录1") < T.index("Translation Samples") < T.index("致　谢") and not has(d, "Works Cited")
   and sum(1 for t in T if t.startswith("[")) == 4, T)
ok("自检不把换掉的 Chapter One、Works Cited、Appendix A 当成丢了字", "内容缺失" not in chk, chk[-600:])



def app_year(d):               # 附录标题里带年份；另一个附录写在一行“附录B 2024年存货分类”
    d.add_paragraph("附录1")
    d.add_paragraph("2024年客户满意度调查问卷")
    d.add_paragraph("问卷正文，请根据实际情况作答。")
    d.add_paragraph().add_run("附录B H公司2024年存货分类").bold = True
    d.add_paragraph("存货分类的说明文字。")


d, rep, chk = fix(draft(lambda d: d.add_paragraph("正文[1][2][3][4]。"), appendix=app_year))
sty = lambda d, s: [nm(d, p.find(W("pPr") + "/" + W("pStyle")).get(W("val"))) for t, p in paras(d) if t == s]
nm = lambda d, s: next(x.name for x in d.styles if x.style_id == s)
d2, _, _ = fix(os.path.join(TMP, "b.docx"))
ok("附录标题带年份也认作附录标题，再修一遍还是", sty(d, "2024年客户满意度调查问卷") == sty(d2, "2024年客户满意度调查问卷") == ["附录题目"]
   and sty(d, "H公司2024年存货分类") == sty(d2, "H公司2024年存货分类") == ["附录题目"], (sty(d, "2024年客户满意度调查问卷"), sty(d2, "H公司2024年存货分类")))

def b25(d):                    # 国贸、物流稿：正文里照抄公式的 EX_jt、x_ijk；“1．1 研究背景。”标题末尾打了句号
    for t, bold in (("1 绪论", True), ("1．1 研究背景。", True), ("背景正文，说明研究的现实背景[1][2]。", False), ("1．2研究意义", True),
                    ("意义正文，说明研究的价值所在[3][4]。", False), ("2 模型", True)):
        d.add_paragraph().add_run(t).bold = bold
    d.add_paragraph()._p.append(parse_xml(f'<m:oMath {nsdecls("m")}><m:sSub><m:e><m:r><m:t>EX</m:t></m:r></m:e><m:sub><m:r><m:t>jt</m:t></m:r></m:sub></m:sSub>'
                                          f'<m:r><m:t>=</m:t></m:r><m:sSub><m:e><m:r><m:t>GDP</m:t></m:r></m:e><m:sub><m:r><m:t>jt</m:t></m:r></m:sub></m:sSub>'
                                          f'<m:r><m:t>+</m:t></m:r><m:sSub><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sub><m:r><m:t>ijk</m:t></m:r></m:sub></m:sSub></m:oMath>'))
    d.paragraphs[-1].add_run("\t（2-1）")
    d.add_paragraph("其中，EX_jt 为出口额，GDP_jt 为经济规模，x_ijk 表示车辆 k 是否从 i 行驶到 j，log_file 不变。")


d, rep, chk = fix(draft(b25, heads=False))
T = texts(d)
p = next(p for t, p in paras(d) if t.startswith("其中，EX"))
its = lambda p: "".join(t.text or "" for r in p.iter(W("r")) if r.find(W("rPr") + "/" + W("i")) is not None for t in r.iter(W("t")))
subs_ = ["".join(t.text or "" for t in r.iter(W("t"))) for r in p.iter(W("r")) if r.find(W("rPr") + "/" + W("vertAlign")) is not None]
ok("正文里的 EX_jt、GDP_jt、x_ijk 跟公式一样排成下标、变量斜体；log_file 不动",
   subs_ == ["jt", "jt", "ijk"] and its(p).startswith("EXjt") and has(d, "log_file"), (subs_, its(p), xf.para_text(p)))
ok("“1．1 研究背景。”末尾有句号也认作二级标题，句号原样保留、提示；下一个标题的编号不会顺延",
   "1.1研究背景。" in T and "1.2研究意义" in T and "句号" in rep, (T, rep[-600:]))


def b26(d):                    # 金融稿：公式里 VaR_t 设成正体（缩写），正文照公式写 z_α
    d.add_paragraph("本文用VaR度量市场风险[1][2][3][4]，计算见式（1）。")
    d.add_paragraph()._p.append(parse_xml(f'<m:oMath {nsdecls("m")}><m:sSub><m:e><m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>VaR</m:t></m:r></m:e><m:sub><m:r><m:t>t</m:t></m:r></m:sub></m:sSub>'
                                          f'<m:r><m:t>=</m:t></m:r><m:sSub><m:e><m:r><m:t>z</m:t></m:r></m:e><m:sub><m:r><m:t>α</m:t></m:r></m:sub></m:sSub>'
                                          f'<m:sSub><m:e><m:r><m:t>σ</m:t></m:r></m:e><m:sub><m:r><m:t>t</m:t></m:r></m:sub></m:sSub></m:oMath>'))
    d.paragraphs[-1].add_run("\t（1）")
    d.add_paragraph("式中 z_α 为所设分布的分位数，VaR越大风险越高。")


d, rep, chk = fix(draft(b26))
p = next(p for t, p in paras(d) if t.startswith("式中"))
q = next(p for t, p in paras(d) if t.startswith("本文用VaR"))
subs_ = ["".join(t.text or "" for t in r.iter(W("t"))) for r in p.iter(W("r")) if r.find(W("rPr") + "/" + W("vertAlign")) is not None]
ok("公式里设成正体的 VaR_t 是缩写，正文里的 VaR 不改斜体；正文的 z_α 排成下标", subs_ == ["α"] and "VaR" not in its(p) + its(q) and "z" in its(p),
   (subs_, its(p), its(q)))


def b27(d):                    # 旅游问卷稿：表下居中的“N=426”、“***表示p<0.001。”；打成文字的公式和编号之间隔着全角空格
    d.add_paragraph("样本情况见表1，检验结果见表2[1][2][3][4]。")
    center(d.add_paragraph("表1 样本特征"))
    tbl(d, (("项目", "人数"), ("男", "189"), ("女", "237")))
    center(d.add_paragraph("N=426")).runs[0].font.size = Pt(10.5)
    d.add_paragraph("由表1可见，女性略多。")
    center(d.add_paragraph("表2 检验结果"))
    tbl(d, (("路径", "系数"), ("景观→满意度", "0.284***")))
    d.add_paragraph("***表示p<0.001。").runs[0].font.size = Pt(10.5)
    d.add_paragraph("由表2可见，路径显著。信度按下式计算：")
    center(d.add_paragraph("α = k/(k−1) × (1 − Σσi²/σT²)　　　　（1）"))
    d.add_paragraph("其中，k为题项数。")


d, rep, chk = fix(draft(b27))
st = {t: nm(d, p.find(W("pPr") + "/" + W("pStyle")).get(W("val"))) for t, p in paras(d) if p.find(W("pPr") + "/" + W("pStyle")) is not None}
mt = "".join(x.text or "" for x in d.element.body.iter(M("t")))
ok("表格下面的“N=426”是表注；“***表示…”这样解释符号的表注自检不要求加“说明：”；公式后面的全角空格不进公式",
   st.get("N=426") == st.get("***表示p<0.001。") == "表注" and "像是表注" not in chk and "　" not in mt and "σT" in mt, (st, chk[-500:], mt))


def b28(d):                    # 社工稿：学生在第二页手打了“续表1”和表头
    d.add_paragraph("访谈对象见表1[1][2][3][4]。")
    center(d.add_paragraph("表1 访谈对象"))
    tbl(d, [("编号", "需求")] + [(f"A{k:02d}", "想找人说说话") for k in range(1, 15)])
    center(d.add_paragraph("续表1"))
    tbl(d, [("编号", "需求")] + [(f"A{k:02d}", "想找人说说话") for k in range(15, 21)])
    d.add_paragraph("由表1可知，老人需要陪伴。")


d, rep, chk = fix(draft(b28))
ok("手打的“续表”并回原表，报告说清楚只有 LibreOffice 时不会重新加续表",
   not has(d, "续表1") and has(d, "A20") and "只有 LibreOffice 时不加" in rep and sum("A0" in "".join(x.text or "" for x in t._tbl.iter(W("t"))) for t in d.tables) == 1, rep[-800:])


def sub_on_cover(d):           # 审计稿：封面题目和“——以……为例”写在一行，摘要页上没写题目
    d.add_paragraph("正文[1][2][3][4]。")


sty2 = lambda d, s: [nm(d, p.find(W("pPr") + "/" + W("pStyle")).get(W("val"))) for t, p in paras(d) if t == s and p.find(W("pPr") + "/" + W("pStyle")) is not None]
d0 = draft(sub_on_cover)
d0.paragraphs[0].text = "论文题目：审计风险的识别与应对研究——以T会计师事务所为例"
t0 = next(p for p in d0.paragraphs if p.text == "客户流失预警研究")
t0._p.getparent().remove(t0._p)
d, rep, chk = fix(d0)
one = os.path.join(TMP, "one.docx")
d.save(one)
d2, _, _ = fix(one)
ok("摘要页从封面补题目时，写在一行的副标题另起一行，再修一遍不变",
   "论文题目" in sty2(d, "审计风险的识别与应对研究") and "论文副标题" in sty2(d, "——以T会计师事务所为例") and texts(d) == texts(d2), texts(d)[20:30])


for title, want in (("基于Spring Boot的高校实验室预约管理系统设计与实现", False), ("高校实验室开放共享背景下预约管理信息系统的分析设计与实现", True)):
    d0 = draft(sub_on_cover)
    d0.paragraphs[0].text = "论文题目：" + title
    next(p for p in d0.paragraphs if p.text == "客户流失预警研究").text = title
    d, rep, chk = fix(d0)
    ok(f"题目字数：英文词算一个字（{title[:8]}…）", ("论文题目" in chk and "个汉字" in chk) == want == ("规范建议不超过 24 个汉字" in rep), (chk[:400], rep[-600:]))


def b30(d):                    # 人资稿：从 PDF 复制的段落，每行一个回车
    for ln in ("新生代员工一般指1990年以后出生的员工，他们成长于互联网时代，", "追求个性和自我实现[1][2]。据统计，物流行业新生代员工的年离职率", "超过30%，给企业带来了较高的成本[3][4]。"):
        d.add_paragraph(ln)
    d.add_paragraph("本文主要采用以下方法：")
    d.add_paragraph("1.文献研究法")


d, rep, chk = fix(draft(b30))
ok("从 PDF 复制、句子中间断开的段落只提示，不接、不丢字", "有 2 段正文在句子中间断开" in rep and has(d, "他们成长于互联网时代，") and has(d, "超过30%"), rep[-700:])


def b31(d):                    # 图片和说明文字放在表格里排版
    d.add_paragraph("组织架构见图1[1][2][3][4]。")
    t = d.add_table(1, 2)
    t.cell(0, 0).paragraphs[0].add_run().add_picture(png(300, 150), width=Cm(6))
    t.cell(0, 1).text = "公司实行直线职能制，下设五个部门。"
    center(d.add_paragraph("图1 组织架构"))
    d.add_paragraph("由图1可知，公司实行直线职能制。")


def b37(d):                    # 人资稿：图片放在 1×1 表格里居中；图1 的图题在表格下面，图2 的在格子里
    d.add_paragraph("组织架构见图1，流程见图2[1][2][3][4]。")
    d.add_table(1, 1).cell(0, 0).paragraphs[0].add_run().add_picture(png(300, 150), width=Cm(12))
    center(d.add_paragraph("图1 组织架构"))
    d.add_paragraph("由图1可知，公司实行直线职能制。")
    c = d.add_table(1, 1).cell(0, 0)
    c.paragraphs[0].add_run().add_picture(png(300, 151), width=Cm(12))
    c.add_paragraph("图2 业务流程")
    d.add_paragraph("由图2可知，流程分三步。")


d, rep, chk = fix(draft(b37))
st = {t: nm(d, p.find(W("pPr") + "/" + W("pStyle")).get(W("val"))) for t, p in paras(d) if p.find(W("pPr") + "/" + W("pStyle")) is not None}
pp = [p for p in d.element.body.iterchildren(W("p")) if p.find(".//" + W("drawing")) is not None and (s := p.find(W("pPr") + "/" + W("pStyle"))) is not None and nm(d, s.get(W("val"))) == "图片"]
ok("单格表格里的图拿出来按普通插图排：图紧挨着图题，图题是题注", len(pp) == 2 and [xf.para_text(p.getnext()) for p in pp] == ["图1 组织架构", "图2 业务流程"]
   and not any(t._tbl.find(".//" + W("drawing")) is not None for t in d.tables) and st.get("图1 组织架构", "").lower() == "caption", (len(pp), st))


d, rep, chk = fix(draft(b31))
pp = [p for t in d.tables for p in t._tbl.iter(W("p")) if p.find(".//" + W("drawing")) is not None]
sp = [p.find(W("pPr") + "/" + W("spacing")) for p in pp]
ok("表格里的图片段落不用固定行距（否则图被裁成一条），自检也查这一点",
   len(pp) == 1 and sp[0] is not None and sp[0].get(W("lineRule")) == "auto" and "裁切" not in chk, (len(pp), chk[-400:]))


def b32(d):                    # 农经稿：只有“第一章 / 第一节”两级，没有“一、”；第三章写成“第3章”
    for t, bold in (("第一章 绪论", True), ("第一节 研究背景", True), ("背景正文，说明研究的现实背景[1][2]。", False),
                    ("第二章 文献综述", True), ("综述正文，梳理已有研究[3][4]。", False), ("第3章 模型设定", True), ("第一节 倾向得分匹配", True), ("模型正文。", False)):
        d.add_paragraph().add_run(t).bold = bold


d, rep, chk = fix(draft(b32, heads=False))
T = texts(d)
ok("只有“第一章 / 第一节”两级的稿子：“第一节”认作二级标题，编成 1.1、3.1", {"1绪论", "1.1研究背景", "2文献综述", "3模型设定", "3.1倾向得分匹配"} <= set(T), T)


def b33(d):                    # “第一章 / 第一节 /（一）”，中间没有“一、”：第三级是“（一）”
    for t, bold in (("第一章 绪论", True), ("第一节 研究背景", True), ("（一）现实背景", True), ("背景正文，说明研究的现实背景[1][2]。", False), ("（二）理论背景", True),
                    ("理论正文。", False), ("第二章 文献综述", True), ("第一节 国外研究", True), ("综述正文如下：", False), ("（一）提出了新的指标体系，拓展了已有研究[3][4]。", False)):
        d.add_paragraph().add_run(t).bold = bold


d, rep, chk = fix(draft(b33, heads=False))
T = texts(d)
ok("“第一章 / 第一节 /（一）”的稿子：“（一）”是三级标题；正文里带句号的“（一）……”不是",
   {"1.1研究背景", "1.1.1现实背景", "1.1.2理论背景", "2.1国外研究", "（一）提出了新的指标体系，拓展了已有研究[3][4]。"} <= set(T), T)


def b34(d):                    # 没加粗的标题末尾带句号；正文句子以“2.3倍”“1.1版本”开头
    for t in ("1 绪论", "1.1 研究背景。", "背景正文，说明研究的现实背景[1][2]。", "1.2 研究意义", "意义正文。", "1.1版本的系统上线后运行平稳。", "2 模型", "2.1 模型选择",
              "2.3倍的增长来自线上渠道。", "选择正文[3][4]。", "2.2 模型训练。", "训练正文。", "2.3 模型评价", "评价正文。"):
        d.add_paragraph(t)


d, rep, chk = fix(draft(b34, heads=False))
T = texts(d)
ok("末尾带句号的标题要编号接得上才算；“2.3倍的增长……。”“1.1版本……。”是正文，不加编号",
   {"1.1研究背景。", "1.2研究意义", "2.1模型选择", "2.3倍的增长来自线上渠道。", "1.1版本的系统上线后运行平稳。", "2.2模型训练。", "2.3模型评价"} <= set(T), T)


def b38(d):                    # 每个小标题都没加粗、都带句号
    for t in ("1 绪论", "1.1 研究背景。", "背景正文，说明研究的现实背景[1][2]。", "1.2 研究意义。", "意义正文[3][4]。", "1.3 研究方法。", "方法正文。"):
        d.add_paragraph(t)


d, rep, chk = fix(draft(b38, heads=False))
ok("小标题都带句号、都没加粗：编号接得上的照样认作标题", {"1.1研究背景。", "1.2研究意义。"} <= {t for t, p in paras(d) if has_outline(d, p)}, [(t, has_outline(d, p)) for t, p in paras(d)][-14:])


def b35(d):                    # 计量稿：整条公式都是正体（没顾上设斜体）；字段名 m_int 不是下标变量
    u = lambda t: f'<m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>{t}</m:t></m:r>'
    s = lambda a: f'<m:sSub><m:e>{u(a)}</m:e><m:sub>{u("it")}</m:sub></m:sSub>'
    d.add_paragraph("模型设定见式（1）[1][2][3][4]。")
    d.add_paragraph()._p.append(parse_xml(f'<m:oMath {nsdecls("m")}>{s("Entre")}{u("=")}{s("Digital")}{u("+")}{s("Size")}</m:oMath>'))
    d.paragraphs[-1].add_run("\t（1）")
    d.add_paragraph("其中，Entre为创业活跃度，Digital为数字经济指数，字段m_int不变。")


d, rep, chk = fix(draft(b35))
p = next(p for t, p in paras(d) if t.startswith("其中，Entre"))
up = ["".join(t.text or "" for t in r.iter(M("t"))) for r in d.element.body.iter(M("r")) if r.find(W("rPr") + "/" + W("i")) is None]
ok("整条公式都没设斜体的计量模型：公式和正文里的变量都改成斜体；字段名 m_int 不动", its(p) == "EntreDigital" and has(d, "m_int") and set(up) <= {"=", "+"}, (its(p), up))


def b36(d):                    # 访谈、条目：没写句号的短段，不是从 PDF 复制断开的
    for t in ("系统采用以下关键技术完成前端与后端的数据交互工作", "访谈者：您平时主要通过哪些渠道了解学校的实验室预约信息", "受访者：我一般看公众号，有时候也会在班级群里问一下同学",
              "甲方应当按照合同约定的时间向乙方支付全部的服务费用", "以上为访谈和条款摘录[1][2][3][4]。"):
        d.add_paragraph(t)


d, rep, chk = fix(draft(b36))
ok("没写句号的条目、访谈不提示“句子中间断开”", "句子中间断开" not in rep, rep[-600:])

md = ("---\n题目: 测试\n---\n# 摘要\n甲。\n关键词：甲\n# 绪论\n变量见表1，缩写VaR不变。\n表：变量定义\n| 变量名称 | 变量符号 |\n| --- | --- |\n| 业绩 | Roa |\n**表示学习**可以缓解稀疏问题。\n"
      "由表1可见，模型为：\n$$ \\mathrm{Roa}_{it} = \\alpha_0 + \\mathrm{VaR}_{it} $$\n其中 Roa 为业绩。\n# 致谢\n感谢。\n")
open(os.path.join(TMP, "r.md"), "w", encoding="utf-8").write(md)
run("build_thesis.py", os.path.join(TMP, "r.md"), "-o", os.path.join(TMP, "r.docx"))
d = Document(os.path.join(TMP, "r.docx"))
up = {"".join(t.text or "" for t in r.iter(M("t"))): r.find(W("rPr") + "/" + W("i")) is not None for r in d.element.body.iter(M("r"))}
P = {t[:4]: p for t, p in paras(d)}
ok("变量定义表里列了的变量，公式写成 \\mathrm 也排成斜体，和正文一致；没列的缩写（VaR）照旧正体",
   up.get("Roa") is True and up.get("VaR") is False and its(P["其中 R"]) == "Roa" and "VaR" not in its(P["变量见表"]), (up, list(P)))
ok("表格后面的“**表示学习**……”是正文，不是解释星号的表注", nm(d, P["表示学习"].find(W("pPr") + "/" + W("pStyle")).get(W("val"))) == "论文正文", list(P))


print("十、再修一遍，结果不变")


def canon(d):
    """各块的 XML，属性排序、去掉等于 0 的缩进和间距，只比实际含义。"""
    out = []
    for e in after_cover(d):
        if e.tag not in (W("p"), W("tbl")):
            continue
        line = []
        for x in e.iter():
            at = sorted((k.split("}")[-1], v) for k, v in x.attrib.items()
                        if "rsid" not in k and "w14" not in k and not (v == "0" and x.tag in (W("ind"), W("spacing"))))
            line.append(f"<{str(x.tag).split('}')[-1]} {at}>{x.text or ''}")
        out.append("".join(line))
    return out


def after_cover(d):
    """封面每次都照模板重新生成，属性的写法和先后会有出入，从声明页起比。"""
    els = list(d.element.body)
    return els[next(i for i, e in enumerate(els) if e.tag == W("p") and "独创性" in xf.para_text(e)):]


def first_diff(x, y):
    k = next((i for i, (p, q) in enumerate(zip(x, y)) if p != q), min(len(x), len(y)))
    return x[max(0, k - 150):k + 250], y[max(0, k - 150):k + 250]


for name, body, kw in (("编号和表注", b3, {}), ("文献", b5, {}), ("宽表和图", b6, {}), ("段落", b7, {}), ("附录", b1, {"appendix": app}), ("理工科", b8, {}), ("Word 编号", b10, {}),
                       ("回归表和变量", b11, {"heads": False}), ("代码和并排图", b12, {"heads": False}), ("法学稿", b13, {"heads": False}), ("问卷财务稿", b14, {"heads": False}),
                       ("伪代码后的标题", b15, {"heads": False}), ("标题间隔", b17, {"heads": False}), ("封面校名和日期", b19, {}),
                       ("英语专业稿", b20, {"ack": "Acknowledgements"}), ("居中的文字公式", b21, {}), ("带等号但不是公式", b24, {}), ("没加粗的三级标题", b22, {"heads": False}),
                       ("英语专业稿二", b23, {"heads": False, "refhead": "Works Cited", "appendix": app_en, "ack": "Acknowledgments"}),
                       ("下标变量和带句号的标题", b25, {"heads": False}), ("正体的缩写和希腊字母下标", b26, {}), ("表下的样本量和符号注", b27, {}), ("手打的续表", b28, {}), ("表格里的图", b31, {}), ("单格表格里的图", b37, {}), ("章、节、（一）", b33, {"heads": False}), ("没加粗、带句号的标题", b34, {"heads": False}), ("整条正体的公式", b35, {}), ("没写句号的条目", b36, {}), ("章节两级", b32, {"heads": False})):
    d1, _, _ = fix(draft(body, **kw))
    one = os.path.join(TMP, "one.docx")
    d1.save(one)
    d2, _, _ = fix(one)
    a, b = canon(d1), canon(d2)
    ok(name, texts(d1) == texts(d2) and a == b, next((first_diff(x, y) for x, y in zip(a, b) if x != y), (len(a), len(b))))

shutil.rmtree(TMP, ignore_errors=True)
print(f"\n[迭代用例] 失败 {len(fails)} 项" + ("：" + "、".join(fails) if fails else ""))
sys.exit(bool(fails))
