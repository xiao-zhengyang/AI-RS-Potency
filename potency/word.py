"""Bilingual report typography, native math, tables, charts and Word fields."""

import re
from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor
from . import wordcharts

LATIN = "Times New Roman"
EAST = "宋体"
NORMAL = 10.5


def el(key, **attrs):
    element = OxmlElement("w:" + key)
    for k, v in attrs.items():
        element.set(qn("w:" + k), str(v))
    return element


def font(obj, size=NORMAL, bold=False, face=LATIN, color="000000"):
    obj.font.name = face
    obj.font.size = Pt(size)
    obj.font.bold = bold
    obj.font.color.rgb = RGBColor.from_string(color)
    ff = obj._element.get_or_add_rPr().rFonts
    for a in list(ff.attrib):
        if "theme" in a.lower():
            del ff.attrib[a]
    ff.set(qn("w:eastAsia"), EAST)
    ff.set(qn("w:cs"), face)
    return obj


def rich(p, s, sz=NORMAL, bold=False, face=LATIN, color="000000"):
    for t in re.split(r"(EC50|EC₅₀|(?<![A-Za-z])[pP](?=\s*[=<>]))", str(s)):
        if t in ("EC50", "EC₅₀"):
            font(p.add_run("EC"), sz, bold, face, color)
            font(p.add_run("50"), sz, bold, face, color).font.subscript = True
        elif t:
            run = font(p.add_run(t), sz, bold, face, color)
            if t in ("p", "P") and face == LATIN:
                run.italic = True
    return p


def fmt(p, align=3, leading=16, before=0, after=0, keep=False, indent=0):
    p.alignment = align
    f = p.paragraph_format
    f.left_indent = Mm(indent)
    f.first_line_indent = Pt(0)
    f.space_before = Pt(before)
    f.space_after = Pt(after)
    f.keep_with_next = keep
    f.widow_control = True
    if leading:
        f.line_spacing = Pt(leading)
    return p


def paragraph(d, s, **opts):
    size = opts.pop("size", NORMAL)
    bold = opts.pop("bold", False)
    return rich(fmt(d.add_paragraph(), **opts), s, size, bold)


def border_table(t, grid=True):
    pr = t._tbl.tblPr
    b = el("tblBorders")
    for key in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b.append(el(key, val="single" if grid else "nil", sz="5", color="000000"))
    pr.append(b)
    m = el("tblCellMar")
    for k in ("left", "right", "top", "bottom"):
        m.append(el(k, w=42 if k in ("left", "right") else 0, type="dxa"))
    pr.append(m)


def regular_table(d, width, weights, grid=True):
    t = d.add_table(rows=0, cols=len(weights))
    t.autofit = False
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    border_table(t, grid)
    for c, w in zip(t.columns, weights):
        c.width = Mm(width * w / sum(weights))
    return t


def heading(d, s, level=1, indent=0, space=9, leading=16):
    p = fmt(
        d.add_paragraph(style="Heading " + str(min(3, level))), 0, leading, space, 1, True, indent
    )
    p.paragraph_format.keep_together = True
    return rich(p, s, 11 if level == 1 else NORMAL, level == 1)


def page_field(p, kind):
    p._p.append(el("fldSimple", instr=kind))


def stationery(d, meta):
    sec = d.sections[0]
    name, lot = meta["project"], meta["lot"]
    h = sec.header
    fmt(h.paragraphs[0], 0, 1)
    t = h.add_table(rows=1, cols=1, width=Mm(169))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    border_table(t)
    p = fmt(t.cell(0, 0).paragraphs[0], 1, 13)
    rich(p, f"题目  Title    {name} 标准品（批号：{lot}）再标定/再评估报告\n", 10.5, True)
    rich(
        p,
        f"REFERENCE STANDARD REQUALIFICATION/ RE-EVALUATION REPORT FOR {name} RS (LOT NO.: {lot})",
        10,
        True,
    )
    p = fmt(sec.footer.paragraphs[0], 0, 13)
    p.paragraph_format.tab_stops.add_tab_stop(Mm(84.5), WD_TAB_ALIGNMENT.CENTER)
    p.paragraph_format.tab_stops.add_tab_stop(Mm(160), WD_TAB_ALIGNMENT.RIGHT)
    rich(p, "\t秘密级\tPage  ", 10)
    page_field(p, "PAGE")
    rich(p, "  of  ", 10)
    page_field(p, "NUMPAGES")
    rich(p, "\n\tConfidential", 10, True, "Arial")


def setup(meta):
    d = Document()
    s = d.sections[0]
    s.page_width = Mm(210)
    s.page_height = Mm(297)
    s.left_margin = s.right_margin = Mm(20.5)
    s.top_margin = Mm(27 if meta.get("letterhead", True) else 21)
    s.bottom_margin = Mm(21)
    s.header_distance = Mm(8)
    s.footer_distance = Mm(8)
    d.core_properties.author = "AI-RS-Potency"
    d.core_properties.title = meta.get("project", "") + " " + meta.get("lot", "") + " 活性再评估"
    for name in ("Normal", "Heading 1", "Heading 2", "Heading 3", "Caption", "Header", "Footer"):
        st = font(d.styles[name])
        st.font.italic = False
        st.paragraph_format.space_after = Pt(0)
        st.paragraph_format.space_before = Pt(0)
        st.paragraph_format.line_spacing = 1
        for key in ("tabs", "pBdr"):
            for old in st.element.xpath("./w:pPr/w:" + key):
                old.getparent().remove(old)
    if meta.get("letterhead", True):
        stationery(d, meta)
    return d


def equation(p):
    def run(s):
        return f"<m:r><m:t>{s}</m:t></m:r>"

    def frac(a, b):
        return f"<m:f><m:num>{a}</m:num><m:den>{b}</m:den></m:f>"

    bracket = (
        '<m:d><m:dPr><m:begChr m:val="("/><m:endChr m:val=")"/><m:grow m:val="1"/></m:dPr><m:e>'
        + frac(run("x"), run("C"))
        + "</m:e></m:d>"
    )
    exp = "<m:sSup><m:e>" + bracket + "</m:e><m:sup>" + run("B") + "</m:sup></m:sSup>"
    body = run("y = D + ") + frac(run("A − D"), run("1 + ") + exp)
    p._p.append(
        parse_xml(
            '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
            + body
            + "</m:oMath>"
        )
    )


def cells(t, values, head=False):
    tr = t.add_row()
    pr = tr._tr.get_or_add_trPr()
    pr.append(el("cantSplit"))
    if head:
        pr.append(el("tblHeader"))
    rowcells = tr.cells
    for c in rowcells:
        c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    return rowcells


def table(
    d,
    cols,
    rows,
    bold,
    weights=None,
    sz=None,
    leading=None,
    ac=None,
    repeat=True,
    groupcol=None,
    width=169,
):
    summary = cols[0] == "Factor"
    if weights is None:
        weights = [
            (
                1.26
                if ("Date" in k or "日期" in k)
                else 0.90
                if "Analyst" in k
                else 0.85
                if "Site" in k
                else 1.9
                if "Purpose" in k
                else 1.60
                if "Lot" in k
                else 1.33
            )
            for k in cols
        ]
        if summary:
            weights = [1.85, 2.0, 0.76, 1.48, 2.58, 1.06]
    t = regular_table(d, width, weights)
    if sz is None:
        sz = 10.5 if len(cols) <= 6 else 9.5 if len(cols) == 7 else 8
    if leading is None:
        leading = round(sz * 1.53, 1)

    def put(row, head, heavy, merge_cols=(), pos=0, hold=False):
        cs = cells(t, row, head and repeat)
        for j, (cell, value) in enumerate(zip(cs, row)):
            if j in merge_cols:
                cell._tc.get_or_add_tcPr().append(
                    el("vMerge", val="restart" if pos == 0 else "continue")
                )
                if pos:
                    value = ""
            p = fmt(cell.paragraphs[0], 1, leading, 0, 0, head or hold)
            rich(p, value, sz, heavy)
        return cs

    cc = put(cols, True, False)
    if summary:
        cc[0].merge(cc[1])
        p = cc[0].paragraphs[0]
        p.clear()
        for old in cc[0].paragraphs[1:]:
            old._p.getparent().remove(old._p)
        rich(p, "Variables", sz)
    for i, row in enumerate(rows):
        if summary:
            continuation = not row[0]
            more = i + 1 < len(rows) and not rows[i + 1][0]
            put(
                row,
                False,
                False,
                (0, 5) if continuation or more else (),
                int(continuation),
                i + 1 < len(rows) and len(rows) <= 15,
            )
        elif ac is not None:
            parts = str(row[ac]).split("\n")
            for j, val in enumerate(parts):
                rr = list(row)
                rr[ac] = val
                put(
                    rr,
                    False,
                    i in bold,
                    [v for v in range(len(cols)) if v != ac] if len(parts) > 1 else (),
                    j,
                    len(parts) <= 10 and j < len(parts) - 1,
                )
        elif groupcol is not None:
            cont = i > 0 and rows[i - 1][groupcol] == row[groupcol]
            more = i + 1 < len(rows) and rows[i + 1][groupcol] == row[groupcol]
            put(row, False, i in bold, (groupcol,) if cont or more else (), int(cont))
        else:
            put(row, False, i in bold)
    return t


def statistical(d, title, headers, rows, width=None, size=9, hold=False):
    n = len(headers)
    width = width or (85 if n == 4 else 93 if headers[2] == "SS" else 120)
    weights = (
        [4.2, 0.85, 1.6, 1.6]
        if n == 4
        else [2.25, 0.7, 1.45, 1.45, 1.1, 1.05]
        if headers[2] == "SS"
        else [3.95, 0.65, 1.43, 1.57, 1.2, 1.27]
    )
    p = fmt(d.add_paragraph(), 0, 16, 6, 4, True, (169 - width) / 2)
    rich(p, title, 11.5, True, "Calibri", "12618A")
    t = regular_table(d, width, weights, False)
    for i, row in enumerate([headers] + rows):
        for j, (cell, val) in enumerate(zip(cells(t, row, i == 0), row)):
            p = fmt(
                cell.paragraphs[0],
                0 if j == 0 else 2,
                size * 1.3,
                0,
                0,
                (len(rows) < 13 and i < len(rows)) or i == 0 or hold,
            )
            rich(p, val, size, not i, "Calibri")
            if i == 0:
                b = el("tcBorders")
                b.append(el("bottom", val="single", sz="7", color="000000"))
                cell._tc.get_or_add_tcPr().append(b)
    return t


def chart(d, a, k, wide=None, tall=None):
    p = fmt(d.add_paragraph(), 1, None, 6, 1, True)
    p.paragraph_format.line_spacing = 1.0
    w = wide or (150 if k in ("scatter", "ti") else 126)
    wordcharts.inline(p, a, k, w, tall or w * 0.625)
    if k == "fit":
        r = a.reg
        q = fmt(d.add_paragraph(), 1, 12, 0, 0, True)
        rich(
            q,
            f"S = {r['s']:.6g}        R-Sq = {r['r2']:.1%}        R-Sq(adj) = {max(0, r['adj']):.1%}",
            8,
            False,
            "Arial",
        )
    return p


def caption(d, s, before=True):
    p = fmt(d.add_paragraph(style="Caption"), 1, 15, 4 if before else 2, 2 if before else 7, before)
    p.paragraph_format.keep_together = True
    return rich(p, s)


def document(blocks):
    items = iter(blocks)
    tag, m = next(items)
    if tag != "format":
        raise ValueError("缺少 Word 版式设置")
    d = setup(m)
    for k, v in items:
        if k == "table":
            table(d, **v)
        elif k == "stat":
            statistical(d, *v, hold=v[0] == "Analysis of Variance")
        elif k == "chart":
            chart(d, v[0], v[1])
        elif k == "eq":
            equation(fmt(d.add_paragraph(), 1, None, 9, 8, True))
        elif k in ("head", "sub", "title"):
            heading(d, v, *{"head": (2, 5), "sub": (3, 10), "title": (1, 0)}[k])
        elif k.startswith("caption"):
            caption(d, v, k == "caption")
        elif k == "pair":
            for j, t in enumerate(v):
                paragraph(d, t, indent=10, after=0 if j == 0 else 6)
        elif k == "note":
            paragraph(d, v, indent=7, size=10, leading=14, after=5, align=0)
        elif k == "text":
            for t in v.splitlines():
                paragraph(d, t, indent=10)
        else:
            raise ValueError("未识别的报告内容 " + k)
    return d
