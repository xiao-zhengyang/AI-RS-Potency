"""Native Word charts with cached values and a private embedded Excel workbook per chart."""

from io import BytesIO
from math import ceil, floor, log10
from xml.sax.saxutils import escape

import numpy as np
from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from docx.opc.part import Part
from docx.oxml import parse_xml
from docx.shared import Mm
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
BLUE, RED, GREEN = "163C81", "AF4141", "2E804B"
COLORS = [BLUE, "201E1F", "C28517", "2459AB", "94212E", "23743B", "85357A", "399293", "6951A9"]
MARKS = ["circle", "diamond", "triangle", "square", "star", "x", "plus"]


def title(s, size=880, vertical=False):
    paras = []
    for i, line in enumerate(s.splitlines()):
        paras.append(
            f'<a:p><a:pPr><a:defRPr sz="{size if not i else 740}" b="{int(not i)}"><a:latin typeface="Arial"/></a:defRPr></a:pPr><a:r><a:t>{escape(line)}</a:t></a:r></a:p>'
        )
    rot = ' rot="-5400000"' if vertical else ""
    return f'<c:title><c:tx><c:rich><a:bodyPr{rot}/><a:lstStyle/>{"".join(paras)}</c:rich></c:tx><c:overlay val="0"/></c:title>'


def text_style(size):
    return f'<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="{size}"><a:latin typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>'


def stroke(color, width=11000, dash="solid"):
    if not color:
        return "<a:ln><a:noFill/></a:ln>"
    return f'<a:ln w="{width}"><a:solidFill><a:srgbClr val="{color}"/></a:solidFill><a:prstDash val="{dash}"/></a:ln>'


def axis(index, name, categories, n, lo=None, hi=None):
    vertical = index == 2
    kind = "catAx" if categories else "valAx"
    pos = "l" if vertical else "b"
    cross = "min" if not vertical or categories else "autoZero"
    extra = (
        ""
        if not categories
        else f'<c:auto val="0"/><c:lblAlgn val="ctr"/><c:lblOffset val="90"/><c:tickLblSkip val="{max(1, ceil(n / 9))}"/><c:tickMarkSkip val="1"/>'
    )
    rng = "" if lo is None else f'<c:max val="{hi}"/><c:min val="{lo}"/>'
    return (
        f'<c:{kind}><c:axId val="{index}"/><c:scaling><c:orientation val="minMax"/>{rng}</c:scaling>'
        f'<c:delete val="0"/><c:axPos val="{pos}"/>{title(name, 790, vertical)}'
        '<c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/>'
        f'<c:tickLblPos val="low"/><c:spPr>{stroke("6B6B6B", 7000)}</c:spPr>{text_style(710)}'
        f'<c:crossAx val="{3 - index}"/><c:crosses val="{cross}"/>{extra}</c:{kind}>'
    )


def series_data(a, kind):
    xl = a.opt.get("xlabel", "Days from Aliquot Date")
    yl = "EC50 (" + a.opt.get("unit", "ng/mL") + ")"
    lines = []

    def put(name, x, y, color=BLUE, mark="none", connect=True, dash="solid", show=True):
        lines.append((name, x, y, color, mark, connect, dash, show))

    control = kind in ("chart", "newchart")
    if kind == "fit":
        r = a.reg
        name = f"Fitted Line Plot\n{yl} = {r['a']:.5g} {r['b']:+.5g} {xl}"
        x, y, ci, pi = r["line"]
        put("Regression", x, y, RED)
        for label, delta, color, dash in [
            ("95% CI", ci, GREEN, "dash"),
            ("95% PI", pi, "885490", "sysDot"),
        ]:
            put(label, x, y + delta, color, dash=dash)
            put(label + " lower", x, y - delta, color, dash=dash, show=False)
        put("Observed", a.x, a.y, BLUE, "circle", False, show=False)
    elif control:
        c = a.charts[kind]
        name = "I Chart of " + ("Average " if c["mode"] != 2 else "") + yl
        yl = "Individual Value"
        if a.opt.get("date_axis"):
            xl = "Test Date"
        x = c["labels"]
        put("Observed", x, c["y"], BLUE, "circle", show=False)
        for key, label in [("hi", "UCL"), ("mean", "X̄"), ("lo", "LCL")]:
            if not c["sd"] and key != "mean":
                continue
            if not c["sd"]:
                label = "UCL = LCL = X̄"
            put(f"{label} = {c[key]:.3f}", x, [c[key]] * len(x), GREEN if key == "mean" else RED)
        for label, indices in [
            ("Outside limits", c["outside"]),
            ("Trend", c["rising"] + c["falling"]),
        ]:
            if indices:
                put(
                    label,
                    x,
                    [y if i in indices else None for i, y in enumerate(c["y"])],
                    RED,
                    "square",
                    False,
                )
    else:
        name = "Scatterplot of " + yl + " vs " + xl
        combos = list(zip(*a.groups.values())) or [("All",)] * len(a.x)
        for i, key in enumerate(sorted(set(combos))):
            mask = np.array([v == key for v in combos])
            x, y = a.x[mask], a.y[mask]
            col = COLORS[i % len(COLORS)]
            label = "  /  ".join(key)
            put(label, x, y, col, MARKS[i % len(MARKS)], False)
            if np.ptp(x):
                xp = [min(x), max(x)]
                put(
                    label + " fit",
                    xp,
                    np.polyval(np.polyfit(x, y, 1), xp),
                    col,
                    dash="dash",
                    show=False,
                )
        if kind == "ti":
            t = a.ti
            text = f"{100 * a.opt.get('confidence', 0.95):g}/{100 * a.opt.get('coverage', 0.99):g} "
            text += ("Lognormal " if a.opt.get("log") else "") + "TI"
            for key, label in [("hi", "Upper"), ("lo", "Lower")]:
                put(
                    f"{text} {label} = {t[key]:.2f}",
                    [min(a.x), max(a.x)],
                    [t[key]] * 2,
                    RED,
                    dash="dash",
                )
            put(
                "New Data",
                [t["boundary"]] * 2,
                [min(min(a.y), t["lo"]), max(max(a.y), t["hi"])],
                "979797",
            )
    return name, xl, yl, control, lines


def column(ws, col, label, values, string=False):
    key = get_column_letter(col)
    ws.column_dimensions[key].width = max(17, min(50, len(label) + 4))
    head = ws.cell(1, col, str(label))
    head.data_type = "s"
    points = []
    for ix, val in enumerate(values):
        if val is None:
            continue
        v = str(val) if string else float(val)
        cell = ws.cell(ix + 2, col, v)
        if string:
            cell.data_type = "s"
        points.append(f'<c:pt idx="{ix}"><c:v>{escape(str(v))}</c:v></c:pt>')
    kind = "str" if string else "num"
    fmt = "" if string else "<c:formatCode>General</c:formatCode>"
    return (
        f"<c:{kind}Ref><c:f>Data!${key}$2:${key}${len(values) + 1}</c:f>"
        f'<c:{kind}Cache>{fmt}<c:ptCount val="{len(values)}"/>{"".join(points)}</c:{kind}Cache></c:{kind}Ref>'
    )


def parts(a, kind):
    name, xl, yl, ctrl, lines = series_data(a, kind)
    if len(lines) > 255 or any(len(row[1]) > 1048575 for row in lines):
        raise ValueError("超出 Word 单图的系列或行数上限，请减少分组或拆分数据。")
    wb = Workbook()
    sheet = wb.active
    sheet.title = "Data"
    sheet.freeze_panes = "A2"
    hidden = []
    series = []
    x_tag, y_tag = ("cat", "val") if ctrl else ("xVal", "yVal")
    for i, (label, x, y, color, mark, connect, dash, show) in enumerate(lines):
        if not show:
            hidden.append(f'<c:legendEntry><c:idx val="{i}"/><c:delete val="1"/></c:legendEntry>')
        if ctrl:
            if i == 0:
                xs = column(sheet, 1, xl, x, True)
            col = i + 2
        else:
            col = i * 2 + 2
            xs = column(sheet, col - 1, xl, x)
        ys = column(sheet, col, label, y)
        marker = f'<c:symbol val="{mark}"/>'
        if mark != "none":
            marker += f'<c:size val="{5 if color == RED else 4}"/><c:spPr><a:solidFill><a:srgbClr val="{color}"/></a:solidFill>{stroke(color, 4000)}</c:spPr>'
        ref = get_column_letter(col)
        series.append(
            f'<c:ser><c:idx val="{i}"/><c:order val="{i}"/>'
            f'<c:tx><c:strRef><c:f>Data!${ref}$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>{escape(label)}</c:v></c:pt></c:strCache></c:strRef></c:tx>'
            f"<c:spPr>{stroke(color if connect else None, 10300, dash)}</c:spPr><c:marker>{marker}</c:marker>"
            f'<c:{x_tag}>{xs}</c:{x_tag}><c:{y_tag}>{ys}</c:{y_tag}><c:smooth val="0"/></c:ser>'
        )
    stacked = (
        '<c:lineChart><c:grouping val="standard"/>'
        if ctrl
        else '<c:scatterChart><c:scatterStyle val="lineMarker"/>'
    )
    tag = "lineChart" if ctrl else "scatterChart"
    vals = [float(v) for row in lines for v in row[2] if v is not None]
    lo, hi = min(vals), max(vals)
    pad = (hi - lo) * 0.10 or abs(lo) * 0.05 or 1
    step = 10 ** floor(log10(pad))
    axes = axis(1, xl, ctrl, len(lines[0][1])) + axis(
        2,
        yl,
        False,
        0,
        float(format(floor((lo - pad) / step) * step, ".9g")),
        float(format(ceil((hi + pad) / step) * step, ".9g")),
    )
    xml = (
        f'<c:chartSpace xmlns:c="{C}" xmlns:a="{A}" xmlns:r="{R}"><c:lang val="en-US"/><c:chart>{title(name, 990)}'
        f'<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>{stacked}<c:varyColors val="0"/>{"".join(series)}'
        f'<c:axId val="1"/><c:axId val="2"/></c:{tag}>{axes}<c:spPr>{stroke("828282", 6200)}</c:spPr></c:plotArea>'
        f'<c:legend><c:legendPos val="r"/>{"".join(hidden)}<c:overlay val="0"/>{text_style(680)}</c:legend>'
        '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>'
        f'<c:spPr>{stroke("AAAAAA", 5900)}</c:spPr><c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>'
    )
    buf = BytesIO()
    wb.save(buf)
    return name, xml.encode("utf-8"), buf.getvalue()


def inline(p, a, kind, width=133, height=82):
    name, xml, book = parts(a, kind)
    parent = p.part
    package = parent.package
    chart = Part(package.next_partname("/word/charts/chart%d.xml"), CT.DML_CHART, xml, package)
    workbook = Part(
        package.next_partname("/word/embeddings/Data%d.xlsx"), CT.SML_SHEET, book, package
    )
    assert_id = chart.relate_to(workbook, RT.PACKAGE)
    if assert_id != "rId1":
        raise RuntimeError("Unexpected chart relationship")
    rid = parent.relate_to(chart, RT.CHART)
    i = parent.next_id
    node = parse_xml(
        f'<w:drawing xmlns:w="{W}" xmlns:wp="{WP}" xmlns:a="{A}" xmlns:c="{C}" xmlns:r="{R}">'
        f'<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{int(Mm(width))}" cy="{int(Mm(height))}"/>'
        f'<wp:docPr id="{i}" name="Chart {i}" descr="{escape(name.splitlines()[0], {chr(34): "&quot;"})}"/>'
        f'<wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="{C}"><c:chart r:id="{rid}"/></a:graphicData></a:graphic></wp:inline></w:drawing>'
    )
    p.add_run()._r.append(node)
