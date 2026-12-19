# -*- coding: utf-8 -*-
"""修正已有论文前的预处理：把规范不允许、但又不能只“提示一下”的东西真正处理掉。

  accept_revisions(doc)          接受全部修订（插入保留、删除去掉、格式修订定稿），正文、脚注、尾注都处理
  warn_comments(doc)             原稿里的批注：保留，提醒用户提交前删掉
  comment_places / restore_comments  排版前记下批注的位置，排版后把丢了的挂回去
  endnotes_to_footnotes(doc)     尾注改成脚注（规范：注释采用脚注）
  unwrap_textboxes(doc, blocks)  正文里的浮动文本框：模板说明框删掉；有内容的文本框把内容放回正文
  standalone_textbox_runs(p)     段落里“单独的”文本框（不属于组合图形 / 绘图画布）
  split_picture_captions(doc)    图片和图题写在同一段的拆成两段
  merge_continued_tables(doc)    “续表N”并回原表（版面会变，refresh 时按新版面重新加）

都在 fix_thesis.py 里、套格式之前调用。
"""
import copy
import re

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from lxml import etree

import xufe_format as xf
from xufe_format import W, norm, para_text

MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"


def _local(el):
    return etree.QName(el).localname if isinstance(el.tag, str) else ""


_W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _wlocal(el):
    """w 命名空间里的元素名；其他命名空间返回空串（DrawingML 里也有 a:moveTo，那是画图路径，不能动）。"""
    return el.tag[len(_W_NS):] if isinstance(el.tag, str) and el.tag.startswith(_W_NS) else ""


def _blob_parts(doc):
    """脚注、尾注这类 python-docx 不解析的部件：[(part, root)]。"""
    out = []
    for rel in doc.part.rels.values():
        if rel.is_external:
            continue
        if rel.reltype in (RT.FOOTNOTES, RT.ENDNOTES, RT.COMMENTS):
            out.append((rel.target_part, etree.fromstring(rel.target_part.blob)))
    return out


def _save_blob(part, root):
    part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


# ───────────────────────── 修订 ─────────────────────────

_REMOVE = {"del", "moveFrom", "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd",
           "customXmlDelRangeStart", "customXmlDelRangeEnd", "customXmlInsRangeStart", "customXmlInsRangeEnd",
           "customXmlMoveFromRangeStart", "customXmlMoveFromRangeEnd", "customXmlMoveToRangeStart",
           "customXmlMoveToRangeEnd"}
_UNWRAP = {"ins", "moveTo"}
_PROP_CHANGES = {"rPrChange", "pPrChange", "sectPrChange", "tblPrChange", "trPrChange", "tcPrChange",
                 "tblGridChange", "tblPrExChange", "numberingChange"}


def _accept(root):
    """在一棵 XML 树上接受全部修订。返回 (插入, 删除, 格式) 处数。"""
    ins = dele = fmt = 0
    # 1) 表格里删除/插入的行、单元格
    for trPr in list(root.iter(W("trPr"))):
        for mark in trPr.findall(W("del")):
            tr = trPr.getparent()
            if tr is not None and tr.getparent() is not None:
                tr.getparent().remove(tr)
                dele += 1
            break
        for mark in trPr.findall(W("ins")):
            trPr.remove(mark)
            ins += 1
    for tcPr in list(root.iter(W("tcPr"))):
        if tcPr.find(W("cellDel")) is not None:
            tc = tcPr.getparent()
            if tc is not None and tc.getparent() is not None:
                tc.getparent().remove(tc)
                dele += 1
            continue
        for tag in ("cellIns", "cellMerge"):
            for mark in tcPr.findall(W(tag)):
                tcPr.remove(mark)
                ins += 1
    # 2) 删除了的段落标记：这一段并入下一段
    for p in list(root.iter(W("p"))):
        rpr = p.find(W("pPr") + "/" + W("rPr"))
        if rpr is None:
            continue
        for mark in rpr.findall(W("ins")) + rpr.findall(W("moveTo")):
            rpr.remove(mark)
        marks = rpr.findall(W("del")) + rpr.findall(W("moveFrom"))
        if not marks:
            continue
        for mark in marks:
            rpr.remove(mark)
        nxt = p.getnext()
        if nxt is not None and nxt.tag == W("p") and p.getparent() is not None:
            npr = nxt.find(W("pPr"))
            anchor = npr
            for child in [c for c in p if c.tag != W("pPr")]:
                if anchor is None:
                    nxt.insert(0, child)
                else:
                    anchor.addnext(child)
                anchor = child
            p.getparent().remove(p)
            dele += 1
    # 3) 文字层面的插入 / 删除 / 移动
    for el in list(root.iter()):
        name = _wlocal(el)
        if name in _REMOVE and el.getparent() is not None:
            if name in ("del", "moveFrom") and el.getparent().tag != W("rPr"):
                dele += 1
            el.getparent().remove(el)
    for el in list(root.iter()):
        name = _wlocal(el)
        if name in _UNWRAP and el.getparent() is not None and el.getparent().tag != W("rPr") \
                and el.getparent().tag != W("trPr"):
            parent = el.getparent()
            idx = parent.index(el)
            for k, child in enumerate(list(el)):
                parent.insert(idx + k, child)
            parent.remove(el)
            ins += 1
        elif name in _UNWRAP and el.getparent() is not None and el.getparent().tag == W("rPr"):
            el.getparent().remove(el)   # 段落标记的“已插入”记号
    # 4) 格式修订：保留现在的格式，只去掉修订记录
    for el in list(root.iter()):
        if _wlocal(el) in _PROP_CHANGES and el.getparent() is not None:
            el.getparent().remove(el)
            fmt += 1
    # 删除后留下的 delText / delInstrText（理论上都在 w:del 里，保险起见）
    for el in list(root.iter(W("delText"), W("delInstrText"))):
        el.getparent().remove(el)
    return ins, dele, fmt


def warn_comments(doc, rep):
    """批注多是老师的修改意见，不替用户删；提醒提交、打印前删掉（带批注导出 PDF、打印会多出批注栏）。"""
    n = sum(1 for _ in doc.element.body.iter(W("commentReference")))
    if n:
        rep.warn(f"原稿里有 {n} 条批注（如老师的修改意见），已原样保留。处理完、提交或打印前，"
                 "在 Word 里“审阅 → 删除 → 删除文档中的所有批注”")
    return n


def comment_places(doc, blocks):
    """记下每条批注在哪个顶层段落 / 表格里，排版后用 restore_comments 找回丢了的。"""
    tops = list(doc.element.body)
    kind = {b.el: "toc" if b.role in ("toc", "toc_heading", "toc_field") else b.zone for b in blocks}
    out = []
    for ref in doc.element.body.iter(W("commentReference")):
        top = ref
        while top.getparent() is not doc.element.body:
            top = top.getparent()
        out.append((ref.get(W("id")), copy.deepcopy(ref.getparent()), tops.index(top), kind.get(top, "")))
    return tops, out


def restore_comments(doc, places):
    """批注的标记落在删掉的空行、重新生成的目录和封面里时会跟着没了：挂回原来的位置附近
    （目录的挂在“目录”二字上，封面的挂在封面第一行，其余挂在前面最近的段落末尾）。"""
    tops, saved = places
    body = doc.element.body
    here = {x.get(W("id")) for x in body.iter(W("commentReference"))}

    def last_para(el):
        ps = [el] if el.tag == W("p") else list(el.iter(W("p")))
        ok = ps and any(a is body for a in el.iterancestors()) and "".join(t.text or "" for t in el.iter(W("t"))).strip()
        return ps[-1] if ok else None

    for cid, run, k, kind in saved:
        if cid in here:
            continue
        ps = [p for p in body.iter(W("p")) if para_text(p).strip()]
        target = None
        if kind == "toc":
            target = next((p for p in ps if norm(para_text(p)) == "目录"), None)
        elif kind == "cover":
            target = ps[0] if ps else None
        for el in tops[:k][::-1] + tops[k + 1:] if target is None else ():
            target = last_para(el)
            if target is not None:
                break
        if target is None:
            continue
        for x in [x for x in body.iter(W("commentRangeEnd")) if x.get(W("id")) == cid]:
            x.getparent().remove(x)
        start = next((x for x in body.iter(W("commentRangeStart")) if x.get(W("id")) == cid), None)
        if start is not None:
            seq = list(body.iter(W("commentRangeStart"), W("p")))
            if target in start.iterancestors() or seq.index(start) < seq.index(target):
                end = OxmlElement("w:commentRangeEnd")        # 批注的起点还在：终点补在这一段末尾
                end.set(W("id"), cid)
                target.append(end)
            else:
                start.getparent().remove(start)
        target.append(run)


def has_revisions(doc):
    body = doc.element.body
    if any(True for _ in body.iter(W("ins"), W("del"), W("moveFrom"), W("moveTo"), W("rPrChange"),
                                   W("pPrChange"))):
        return True
    return any(any(True for _ in root.iter(W("ins"), W("del"))) for _, root in _blob_parts(doc))


def accept_revisions(doc, rep):
    total = [0, 0, 0]
    for k, v in enumerate(_accept(doc.element.body)):
        total[k] += v
    for part, root in _blob_parts(doc):
        got = _accept(root)
        if any(got):
            _save_blob(part, root)
            total = [a + b for a, b in zip(total, got)]
    # 页眉页脚
    for rel in doc.part.rels.values():
        if not rel.is_external and rel.reltype in (RT.HEADER, RT.FOOTER):
            got = _accept(rel.target_part.element)
            total = [a + b for a, b in zip(total, got)]
    for el in list(doc.settings.element.iter(W("trackRevisions"))):
        el.getparent().remove(el)
    if any(total):
        rep.count(f"接受了文档里的全部修订（插入 {total[0]} 处、删除 {total[1]} 处、格式修订 {total[2]} 处），"
                  "并关闭了“修订”模式")
        rep.warn("原稿带有修订痕迹，已全部接受（等同于 Word 里“审阅 → 接受所有修订”）。"
                 "如果其中有不想要的修改（比如老师的批改建议还没看），请在原稿里逐条处理后再修正一次，"
                 "或加 --keep-revisions 保留修订")
    return total


# ───────────────────────── 尾注 → 脚注 ─────────────────────────

_BIB = re.compile(r"\[(?:M|C|G|N|J|D|R|S|P|A|Z|DB|CP|EB)(?:/OL)?\]")


def endnotes_to_footnotes(doc, rep):
    end_part = next((r.target_part for r in doc.part.rels.values()
                     if not r.is_external and r.reltype == RT.ENDNOTES), None)
    if end_part is None:
        return 0
    end_root = etree.fromstring(end_part.blob)
    notes = {e.get(W("id")): e for e in end_root.findall(W("endnote"))
             if e.get(W("type")) not in ("separator", "continuationSeparator", "continuationNotice")}
    refs = [r for r in doc.element.body.iter(W("endnoteReference")) if r.get(W("id")) in notes]
    if not refs:
        return 0
    fpart = xf._footnotes_part(doc, create=True)
    froot = etree.fromstring(fpart.blob)
    next_id = max([int(f.get(W("id"))) for f in froot.findall(W("footnote"))] + [0]) + 1
    mapping, bib = {}, 0
    for ref in refs:
        old = ref.get(W("id"))
        if old not in mapping:
            src = notes[old]
            fn = etree.SubElement(froot, W("footnote"))
            fn.set(W("id"), str(next_id))
            for child in src:
                fn.append(copy.deepcopy(child))
            for e in fn.iter():                    # 超链接、图片引用的关系记在 endnotes 那边，跟着搬过来，不然 Word 打不开
                for k, v in e.attrib.items():
                    if isinstance(k, str) and k.startswith("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}") and v in end_part.rels:
                        rel = end_part.rels[v]
                        e.set(k, fpart.relate_to(rel.target_ref if rel.is_external else rel.target_part, rel.reltype, rel.is_external))
            for er in list(fn.iter(W("endnoteRef"))):
                fr = etree.Element(W("footnoteRef"))
                er.getparent().replace(er, fr)
            for rs in list(fn.iter(W("rStyle"))):   # 尾注引用样式；脚注区注号的格式由 format_footnotes 统一
                rs.getparent().remove(rs)
            if _BIB.search("".join(t.text or "" for t in fn.iter(W("t")))):
                bib += 1
            mapping[old] = str(next_id)
            next_id += 1
        new = etree.Element(W("footnoteReference"))
        new.set(W("id"), mapping[old])
        run = ref.getparent()
        run.replace(ref, new)
        rpr = run.find(W("rPr"))
        if rpr is None:
            rpr = OxmlElement("w:rPr")
            run.insert(0, rpr)
        xf._drop(rpr, "rStyle")
        xf._set_child(rpr, "vertAlign", xf.RPR_ORDER, val="superscript")
    for old in mapping:
        end_root.remove(notes[old])
    _save_blob(end_part, end_root)
    _save_blob(fpart, froot)
    n = len(mapping)
    rep.count(f"尾注改为脚注（规范：注释采用脚注，注号 ①②③），共 {n} 条", 1)
    if bib and bib * 2 >= n:
        rep.warn(f"原来的 {n} 条尾注里有 {bib} 条像参考文献条目（带 [J] [M] 等标志）。已按规范改成脚注；"
                 "如果它们其实是参考文献，应改为文末“参考文献”列表 + 正文上角标 [n] 引用")
    return n


# ───────────────────────── 文本框 ─────────────────────────

# 模板里讲格式的说明框：写着字体字号的规格，或“请在此处……”“删除本框”这类话。只碰巧有“黑体”“格式”两个字的是作者的内容
_TEMPLATE_SPEC = re.compile(r"[初小一二三四五六七]号|\d+(?:\.\d+)?\s*(?:磅|倍行距)|黑体|宋体|楷体|仿宋|Times\s*New\s*Roman|行距|居中|顶格|首行缩进|页边距|"
                            r"段前|段后|加粗|字体|字号", re.I)
_TEMPLATE_ASK = re.compile(r"(?:请|可)?在?此处(?:填写|输入|插入|键入|写)|请(?:删除|替换|在此|填写)|删除(?:本|此|该)(?:文本)?框|(?:本|此)(?:文本框|批注框|说明).{0,12}(?:删除|删掉)")


def _is_template_note(text):
    return len(text) < 300 and (bool(_TEMPLATE_ASK.search(text)) or len({m.group(0) for m in _TEMPLATE_SPEC.finditer(text)}) >= 2)


def _textbox_kind(container):
    """container: run 里的 drawing / pict / AlternateContent。
    返回 None（不是单独的文本框）或 txbxContent 元素。组合图形、绘图画布、图片里的文本框算“图”，不动。"""
    names = {_local(e) for e in container.iter() if isinstance(e.tag, str)}
    if "txbxContent" not in names:
        return None
    if names & {"pic", "chart", "wpc", "wgp", "group", "imagedata", "relIds", "graphicFrame"}:
        return None
    return next(e for e in container.iter() if _local(e) == "txbxContent")


def standalone_textbox_runs(p):
    """[(run, 容器, txbxContent)]：段落里单独的文本框（不进文本框内部去找嵌套的）。"""
    out = []
    for r in xf.iter_runs(p):
        for c in r:
            if _local(c) in ("drawing", "pict", "AlternateContent"):
                tx = _textbox_kind(c)
                if tx is not None:
                    out.append((r, c, tx))
    return out


def _code_in_box(tx):
    """文本框里贴的是不是程序代码：多半是等宽字体，或各行像代码（见 xufe_format.looks_code）。"""
    ps = [p for p in tx.iter(W("p")) if norm(para_text(p))]
    total = mono = 0
    for p in ps:
        for r in xf.iter_runs(p):
            n = len(norm("".join(t.text or "" for t in r.findall(W("t")))))
            total += n
            if xf.MONO_FONTS.search(xf.latin_fonts(r.find(W("rPr") + "/" + W("rFonts")))):
                mono += n
    lines = [ln for p in ps for ln in xf.para_lines(p) if ln.strip()]
    return total > 0 and (mono >= 0.6 * total or xf.looks_code([xf.code_score(ln) for ln in lines]))


def unwrap_textboxes(doc, blocks, rep):
    """正文部分（封面、声明之外）的单独文本框：像模板说明的删掉；其余把内容放回正文、紧跟在锚定段落之后。
    返回新的 blocks。"""
    xf.compute_zones(blocks)
    out, deleted, moved, dropped, spare = [], 0, 0, [], False
    for i, b in enumerate(blocks):
        if spare and b.kind == "p" and b.role == "blank" and not b.brk and b.el.find(".//" + W("br")) is None \
                and b.el.find(W("pPr") + "/" + W("sectPr")) is None and not standalone_textbox_runs(b.el):
            b.el.getparent().remove(b.el)        # 原来给浮动文本框垫位置的空行
            continue
        spare = False
        out.append(b)
        if b.kind != "p" or b.zone in ("cover", "decl"):
            continue
        boxes = standalone_textbox_runs(b.el)
        if not boxes:
            continue
        below = next((x for x in blocks[i + 1:] if x.role != "blank"), None)
        if len(boxes) == 1 and not norm(para_text(b.el)) and below is not None and below.role == "fig_caption" \
                and not _is_template_note(norm("".join(t.text or "" for t in boxes[0][2].iter(W("t"))))):
            b.role = "figure"                    # 下面就是图题：文本框本身是一张图（案例框、流程框），留着，改成嵌入型
            for tx in b.el.iter(W("txbxContent")):
                for r in tx.iter(W("r")):
                    xf.set_run_font(r, 10.5)
            rep.count("作图用的文本框（下面有图题）：改成嵌入型，框里文字五号")
            continue
        anchor = b.el
        for run, cont, tx in boxes:
            text = norm("".join(t.text or "" for t in tx.iter(W("t"))))
            parent = cont.getparent()
            if parent is not None:
                parent.remove(cont)
            if not text:
                deleted += 1
                continue
            if _is_template_note(text):
                deleted += 1
                dropped.append(text[:24])
                continue
            code = _code_in_box(tx)
            for child in tx:
                if child.tag not in (W("p"), W("tbl")):
                    continue
                new = copy.deepcopy(child)
                anchor.addnext(new)
                anchor = new
                kind = "p" if new.tag == W("p") else "tbl"
                t = para_text(new) if kind == "p" else ""
                role = "blank" if kind == "p" and not norm(t) else "body" if kind == "p" else "tbl"
                m = xf.CAPTION_RE.match(t) if kind == "p" else None
                if code and kind == "p":
                    role = "code"
                elif m and len(norm(t)) <= 60:
                    role = "fig_caption" if m.group(2) == "图" else "tbl_caption"
                nb = xf.Block(new, kind, role, "文本框内容")
                nb.zone = b.zone
                out.append(nb)
            moved += 1
            spare = True
        # 只剩文本框的空 run 去掉
        for r in list(xf.iter_runs(b.el)):
            if not len([c for c in r if c.tag != W("rPr")]):
                r.getparent().remove(r)
        if b.role not in ("figure",) and not norm(para_text(b.el)) and not xf.has_image(b.el):
            b.role = "blank"
    if deleted:
        rep.count(f"删除了正文里 {deleted} 个模板说明 / 空白文本框" + (f"（{'、'.join(f'“{x}…”' for x in dropped[:6])}）" if dropped else ""))
        if dropped:
            rep.warn(f"删掉了 {len(dropped)} 个像模板格式说明的文本框（如“{dropped[0]}…”）；如果是自己写的内容，请从原稿复制回来")
    if moved:
        rep.count(f"正文里 {moved} 个浮动文本框的内容放回正文（紧跟原位置），按正文格式排版")
        rep.warn(f"有 {moved} 个浮动文本框的内容已经放回正文段落里，请看一眼位置是否合适（原来是浮在页面上的）")
    return out


def unwrap_picture_tables(doc, rep):
    """用单格表格居中或加框的图（格子里只有图，图题在格子里或紧跟在表后）：把图拿出来，按普通插图排。
    留在表格里的话，图和上文之间不空行、图题和图之间反而空一行。"""
    n = 0
    is_cap = lambda p: (m := xf.CAPTION_RE.match(xf.para_text(p).strip())) is not None and m.group(2) == "图" and len(xf.para_text(p).strip()) <= 60
    for tbl in list(doc.element.body.iterchildren(W("tbl"))):
        cells = list(tbl.iter(W("tc")))
        if len(cells) != 1 or tbl.find(".//" + W("tc") + "/" + W("tbl")) is not None:
            continue
        ps = cells[0].findall(W("p"))
        pics = [p for p in ps if xf.has_picture(p) and not xf.para_text(p).strip()]
        words = [p for p in ps if xf.para_text(p).strip() or xf.has_math(p)]
        after = tbl.getnext()
        while after is not None and after.tag == W("p") and not xf.para_text(after).strip() and not xf.has_picture(after) \
                and after.find(W("pPr") + "/" + W("sectPr")) is None:
            after = after.getnext()
        if not pics or len(words) > 1 or words and not is_cap(words[0]) or not words and not (after is not None and after.tag == W("p") and is_cap(after)):
            continue
        for p in pics + words:                   # 图在上、图题在下
            tbl.addprevious(p)
        tbl.getparent().remove(tbl)
        n += 1
    if n:
        rep.count("放在单格表格里的图拿出来，按普通插图排（去掉外面的表格框）", n)


def split_picture_captions(doc, rep):
    """图片和图题写在同一段里的（图片后面直接打“图6 ×××”，没有回车），拆成图片一段、图题一段。"""
    n = 0
    for p in list(doc.element.body.iterchildren(W("p"))):
        t = xf.para_text(p).strip()
        m = xf.CAPTION_RE.match(t)
        if not m or m.group(2) != "图" or len(t) > 60 or t[-1] in "。；，" or not xf.has_picture(p) or xf.has_math(p):
            continue
        runs = [r for r in p if r.tag == W("r")]
        pics = [i for i, r in enumerate(runs) if any(_local(c) in ("drawing", "pict", "object", "AlternateContent") for c in r)]
        words = [i for i, r in enumerate(runs) if any((c.text or "").strip() for c in r.findall(W("t")))]
        if not pics or pics[-1] >= words[0]:
            continue
        cap = OxmlElement("w:p")
        if p.find(W("pPr")) is not None:
            cap.append(copy.deepcopy(p.find(W("pPr"))))
            for tag in ("numPr", "sectPr", "pageBreakBefore"):
                for x in cap[0].findall(W(tag)):
                    cap[0].remove(x)
        for x in [runs[pics[-1]]] + list(runs[pics[-1]].itersiblings()):
            if x is not runs[pics[-1]]:
                cap.append(x)
        for br in [b for r in runs[pics[-1]:words[0] + 1] for b in r.findall(W("br")) if b.get(W("type")) in (None, "textWrapping")]:
            br.getparent().remove(br)            # 图片和图题之间的软回车
        st = p.find(W("pPr") + "/" + W("sectPr"))
        if st is not None:                       # 分节符留在后面那一段
            if cap.find(W("pPr")) is None:
                cap.insert(0, OxmlElement("w:pPr"))
            cap.find(W("pPr")).append(st)
        p.addnext(cap)
        n += 1
    if n:
        rep.count("图片和图题写在同一段的拆成两段（图在上、图题在下）", n)


def merge_continued_tables(doc, rep):
    n = xf.merge_continued_tables(doc.element.body)
    if n:
        rep.count(f"原稿里的 {n} 处“续表”并回原表（排版后版面会变，用 Word 运行 word_tools.py refresh 会按新版面重新加续表；只有 LibreOffice 时不加，要告诉用户）")
    return n
