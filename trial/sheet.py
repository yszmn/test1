# -*- coding: utf-8 -*-
"""文件承办单(机要文件流转单)生成:以 templates/承办单.docx 为模板填充,并自适应排版为一张 A4。"""
import copy, io, math, os
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

A4_H = 29.7
SAFETY = 1.2          # 预留余量(cm),避免不同渲染引擎下溢出到第二页
LINE = 1.7            # 行高系数(相对字号)
PAD = 0.28            # 单元格上下内边距合计(cm)
CHECK, UNCHECK = "☑", "□"
ALL_DEPTS = "各部门"

# 模板中各行的最小高度(cm)与可压缩行范围 (min, max)
ROW_MIN = {0: 1.2, 1: 1.1, 2: 1.1, 3: 1.2, 4: 1.2}
FLEX = {5: (2.0, 4.2), 6: (1.2, 2.2), 7: (0.85, 0.9), 8: (0.85, 0.95), 9: (0.85, 0.95),
        10: (0.85, 0.95), 11: (0.85, 0.95)}


def cw(s, f):
    """字符串宽度(cm):汉字按 1 em,半角按 0.55 em。"""
    em = f * 0.03528
    return sum(em if ord(c) > 255 else em * 0.55 for c in str(s))


def text_lines(text, width_cm, f):
    n = 0
    for part in str(text or "").split("\n"):
        n += max(1, math.ceil(cw(part, f) / max(width_cm - 0.4, 1)))
    return n


def pack(items, width_cm, f, gap=2, pad_to=None):
    """把 '□ 名称' 按宽度贪心排成多行,返回 [[(checked,name),...],...]。"""
    em = f * 0.03528
    cap = (width_cm - 0.8) / em * 0.92
    lines, cur, used = [], [], 0.0
    for it in items:
        w = (pad_to if pad_to else len(it[1]) + 1.6)
        w_ = w + 1.6 if pad_to else w
        need = w_ + (gap if cur else 0)
        if cur and used + need > cap:
            lines.append(cur)
            cur, used = [], 0.0
            need = w_
        cur.append(it)
        used += need
    if cur:
        lines.append(cur)
    return lines


def uniq_cells(row):
    seen, out = [], []
    for c in row.cells:
        if c._tc not in seen:
            seen.append(c._tc)
            out.append(c)
    return out


def set_text(cell, text, size=12):
    ps = cell.paragraphs
    for p in ps[1:]:
        p._p.getparent().remove(p._p)
    p = ps[0]
    for r in p.runs[1:]:
        r._r.getparent().remove(r._r)
    if p.runs:
        p.runs[0].text = str(text)
        p.runs[0].font.size = Pt(size)
    else:
        r = p.add_run(str(text))
        r.font.size = Pt(size)


def fill_checks(cell, lines, size, pad_names=False):
    ps = cell.paragraphs
    for p in ps[1:]:
        p._p.getparent().remove(p._p)
    p0 = ps[0]
    for r in list(p0.runs):
        r._r.getparent().remove(r._r)
    first = True
    for line in lines:
        p = p0 if first else copy.deepcopy(p0._p)
        if not first:
            for r in p.findall(qn("w:r")):
                p.remove(r)
            cell._tc.append(p)
            from docx.text.paragraph import Paragraph
            p = Paragraph(p, cell)
        first = False
        txt = ""
        for k, (chk, name) in enumerate(line):
            txt += ("　　" if k else "") + (CHECK if chk else UNCHECK) + " " + name
        r = p.add_run(txt)
        r.font.size = Pt(size)


def spaced(name, uniform=None):
    if uniform and len(name) < uniform:  # 两字姓名中间加全角空格对齐,如 马　楠
        return "　".join(name) if len(name) == 2 else name + "　" * (uniform - len(name))
    return name


def build_one(data, orgs, template):
    d = Document(template)
    t = d.tables[0]
    rows = t.rows
    leaders = [x for x in orgs["leaders"]]
    depts = [x for x in orgs["depts"]]
    sel_l = set(data.get("leaders") or [])
    all_d = bool(data.get("all_depts"))
    sel_d = set(data.get("depts") or [])
    litems = [(n in sel_l, spaced(n, max((len(x) for x in leaders), default=0))) for n in leaders]
    ditems = [(all_d or n in sel_d, n) for n in depts] + [(all_d, ALL_DEPTS)]

    secret = data.get("secret_level") or "公开"
    vals = {
        (0, 1): data.get("unit", ""), (0, 3): data.get("doc_date", ""),
        (1, 1): data.get("doc_no", ""), (1, 3): secret, (1, 5): data.get("pages", ""),
        (2, 1): data.get("title", ""),
    }
    widths = {(0, 1): 9.5, (0, 3): 2.2, (1, 1): 5.0, (1, 3): 3.6, (1, 5): 2.2, (2, 1): 14.0}
    CW = 14.0  # 公司领导/部门内容列宽(cm)
    title_p, spacer_p = d.paragraphs[0], d.paragraphs[1]

    plan = None
    for margin in (2.0, 1.5, 1.2):
        avail = A4_H - 2 * margin - SAFETY
        for f in [12, 11.5, 11, 10.5, 10, 9.5, 9, 8.5, 8, 7.5, 7]:
            lh = f * LINE / 28.35
            heights = {}
            for r_i in (0, 1, 2):
                n = max(text_lines(v, widths[k], f) for k, v in vals.items() if k[0] == r_i)
                heights[r_i] = max(ROW_MIN[r_i], n * lh + PAD)
            ll = pack(litems, CW, f, pad_to=max((len(x[1]) for x in litems), default=3))
            dl = pack(ditems, CW, f)
            heights[3] = max(ROW_MIN[3], len(ll) * lh + PAD)
            heights[4] = max(ROW_MIN[4], len(dl) * lh + PAD)
            tsize = min(20, f + 8)
            head = tsize * 1.5 / 28.35 + 6 * 1.5 / 28.35
            # 可压缩行的真实最小高度随字号变化(左侧标签文字会换行)
            flex = {5: (5.4 * lh, max(4.2, 5.4 * lh)), 6: (3.0 * lh + 0.1, max(2.2, 3.0 * lh + 0.1))}
            for k in (7, 8, 9, 10, 11):
                lo = max(0.85, lh + 0.3)
                flex[k] = (lo, max(FLEX[k][1], lo))
            fmin = sum(v[0] for v in flex.values())
            fmax = sum(v[1] for v in flex.values())
            used = head + sum(heights.values())
            if used + fmin <= avail:
                extra = min(avail - used - fmin, fmax - fmin)
                ratio = extra / (fmax - fmin) if fmax > fmin else 0
                for k, (lo, hi) in flex.items():
                    heights[k] = lo + (hi - lo) * ratio
                plan = (margin, f, tsize, heights, ll, dl)
                break
        if plan:
            break
    if not plan:  # 兜底:极端内容,用最小字号与边距
        plan = (1.2, 7, 15, {**{k: ROW_MIN[k] for k in ROW_MIN}, **{k: v[0] for k, v in FLEX.items()}, 5: 3.3, 6: 1.6},
                pack(litems, CW, 7), pack(ditems, CW, 7))
    margin, f, tsize, heights, ll, dl = plan

    sec = d.sections[0]
    sec.top_margin = sec.bottom_margin = Cm(margin)
    # 标题与空行
    for r in title_p.runs:
        r.font.size = Pt(tsize)
    for r in spacer_p.runs:
        r.font.size = Pt(6)
    spacer_p.paragraph_format.space_after = Pt(0)
    spacer_p.paragraph_format.line_spacing = Pt(6)
    if not spacer_p.runs:
        spacer_p.add_run("").font.size = Pt(6)

    # 统一缩小全表字号
    if f < 12:
        for tc in t._tbl.iter(qn("w:r")):
            rpr = tc.find(qn("w:rPr"))
            if rpr is not None and rpr.find(qn("w:sz")) is not None:
                rpr.find(qn("w:sz")).set(qn("w:val"), str(int(f * 2)))
                szc = rpr.find(qn("w:szCs"))
                if szc is not None:
                    szc.set(qn("w:val"), str(int(f * 2)))
    for (ri, ci), v in vals.items():
        set_text(uniq_cells(rows[ri])[ci], v, f)
    fill_checks(uniq_cells(rows[3])[2], ll, f)
    fill_checks(uniq_cells(rows[4])[2], dl, f)
    for ri, h in heights.items():
        rows[ri].height = Cm(h)
        rows[ri].height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
    # 表格后必须有段落:放一个 1pt 的占位段,避免它被挤到下一页形成空白页
    tail = OxmlElement("w:p")
    ppr = OxmlElement("w:pPr")
    sp = OxmlElement("w:spacing")
    for k, v in (("w:before", "0"), ("w:after", "0"), ("w:line", "20"), ("w:lineRule", "exact")):
        sp.set(qn(k), v)
    ppr.append(sp)
    rpr = OxmlElement("w:rPr")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "2")
    rpr.append(sz)
    ppr.append(rpr)
    tail.append(ppr)
    t._tbl.addnext(tail)
    return d


def build_sheets(items, orgs, template):
    """items: 每份承办单的数据 dict 列表;返回 docx 字节(每份一页 A4)。"""
    docs = [build_one(it, orgs, template) for it in items]
    base = docs[0]
    body = base.element.body
    sect = body.find(qn("w:sectPr"))
    for d in docs[1:]:
        els = [e for e in d.element.body if e.tag != qn("w:sectPr")]
        # 第二份起标题段前分页,避免多余空白页
        first_p = els[0]
        ppr = first_p.find(qn("w:pPr"))
        if ppr is None:
            ppr = OxmlElement("w:pPr")
            first_p.insert(0, ppr)
        ppr.append(OxmlElement("w:pageBreakBefore"))
        for e in els:
            sect.addprevious(copy.deepcopy(e))
    b = io.BytesIO()
    base.save(b)
    return b.getvalue()
