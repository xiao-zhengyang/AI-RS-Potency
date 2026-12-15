"""Build the review and the editable standalone .docx from the same content."""

from html import escape
from io import BytesIO

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.image.image import Image
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

from . import VERSION, analysis, data, plots
from .stats import ptext

CAPTIONS = {
    "fit": ("C 值随时间的线性回归", "Fitted line plot of EC50 over time"),
    "reg": ("线性回归方差分析", "Analysis of variance for linear regression"),
    "one": ("单因素方差分析", "One-way analysis of variance"),
    "scatter": ("按因子组合分组的散点图", "EC50 by factor combination"),
    "glm": ("一般线性模型校正结果", "Adjusted general linear model"),
    "ti": ("历史容忍区间与新增数据", "Historical tolerance interval and new data"),
    "chart": ("全期 EC50 控制图", "EC50 control chart for all data"),
    "newchart": ("新增 EC50 数据控制图", "Control chart for new EC50 data"),
    "stats": ("全期描述统计", "Summary statistics"),
    "newstats": ("新增数据描述统计", "Summary of new data"),
}
BASE = ["背景说明", "方案与数据要求", "四参数拟合公式", "系统适用性", "检测结果表", "结论"]
TEMPLATES = [
    (
        "线性回归",
        "线性回归未发现 EC50 与天数存在显著线性关联。",
        "Linear regression did not detect a significant linear association between EC50 and time.",
    ),
    (
        "模型校正",
        "纳入所选因子后，未发现 EC50 与天数存在显著关联。",
        "After adjustment for the selected factors, no significant association between EC50 and time was detected.",
    ),
    (
        "历史区间",
        "本周期新增 EC50 均落在历史容忍区间内。",
        "All new EC50 results fell within the historical tolerance interval.",
    ),
    (
        "控制图",
        "所选控制图未出现连续六点严格上升或下降。",
        "The selected control chart showed no run of six strictly increasing or decreasing points.",
    ),
    (
        "进一步复核",
        "需进一步核查批次、人员和时间变化对结果的影响。",
        "The effects of lot, analyst and time require further review.",
    ),
]
MODES_EN = [
    "mean of all values per plate",
    "mean of RS and the plate AC mean",
    "individual RS and AC measurements",
]


def prob(v):
    t = ptext(v)
    return "P " + (t if t[0] in "<>" else "= " + t)


def describe(a, kind, model):
    o = a.opt
    u = o.get("unit", "ng/mL")
    if kind == "reg":
        r = a.reg
        return (
            f"以分装后天数为横轴，将 RS 和 AC 的 EC50 分别作为观测值。线性回归共纳入 {len(a.y)} 个值，斜率为 {r['b']:.6g} {u}/天，{prob(r['p'])}。",
            f"Linear regression used {len(a.y)} individual RS and AC EC50 measurements against days from aliquoting. The slope was {r['b']:.6g} {u}/day ({prob(r['p'])}).",
        )
    if kind == "one":
        text = ", ".join(f"{k} ({prob(v['p'])})" for k, v in a.single.items())
        return (
            "分别以各分类因子进行单因素方差分析，结果为 " + text + "。",
            "Separate one-way ANOVAs yielded " + text + ".",
        )
    if kind == "glm":
        m = a.models[model]
        terms = ", ".join(
            r[0]
            for r in m["table"][1:]
            if r[0] not in ["Total", "Error", "Pure Error", "Lack-of-Fit"]
        )
        lack = any(r[0] == "Lack-of-Fit" and r[-1] is not None and r[-1] < 0.05 for r in m["table"])
        warn_zh = "失拟检验显著，需复核模型适用性。" if lack else ""
        warn_en = " Significant lack of fit warrants further review." if lack else ""
        return (
            f"一般线性模型（{model}）纳入天数和 {terms}。校正后天数的 {prob(m['p'])}，调整 R² 为 {m['adj']:.2%}。{warn_zh}",
            f"The general linear model ({analysis.MODELS.get(model, 'backward selection')}) included Days and {terms}. For Days, {prob(m['p'])}. Adjusted R² was {m['adj']:.2%}.{warn_en}",
        )
    if kind == "ti":
        t = a.ti
        v = f"{o.get('confidence', 0.95):.1%} / {o.get('coverage', 0.99):.1%}"
        limits = f"{t['lo']:.2f}–{t['hi']:.2f} {u}"
        return (
            f"根据截至 {o['prev']} 的 {t['n']} 个历史值计算双侧{'对数正态' if o.get('log') else '正态'}容忍区间（置信度 / 覆盖率为 {v}），区间为 {limits}。新增 {t['new']} 个值中，{t['below']} 个低于下限，{t['above']} 个高于上限。",
            f"The two-sided {'lognormal' if o.get('log') else 'normal'} tolerance interval (confidence / coverage {v}) from {t['n']} values through {o['prev']} was {limits}. Of {t['new']} new results, {t['below']} were below and {t['above']} above the limits.",
        )
    c = a.charts[kind]
    when = a.rows[c["idx"][0]]["Date"] + " – " + a.rows[-1]["Date"]
    desc = f"N = {c['n']}, Mean = {c['mean']:.3f} {u}, SD = {c['sd']:.3f} {u}, LCL = {c['lo']:.3f}, UCL = {c['hi']:.3f}"
    outside = len(c["outside"])
    up = len(c["rising"])
    down = len(c["falling"])
    return (
        f"{when}，按“{data.MODES[c['mode']]}”作图，以均值 ± 3 倍样本标准差计算控制限。{desc}。超限 {outside} 点，连续六点严格上升和下降的窗口分别为 {up} 和 {down} 个。",
        f"{when}. The chart used the {MODES_EN[c['mode']]} with limits at the mean ± 3 sample standard deviations. {desc}. Points outside the limits, {outside}. Six-point windows with strictly increasing or decreasing values, {up} and {down}, respectively.",
    )


def blocks(meta, items, base, conclusion):
    project, lot = meta["project"], meta["lot"]
    yield "title", project + "   " + meta["assay"] + " 活性再评估\nRS Potency Re-evaluation   " + lot
    if any(i in base for i in range(4)):
        yield "head", "1    背景    Background"
    if 0 in base:
        yield (
            "pair",
            (
                f"本次评估汇总 {project} 标准品（批号 {lot}）在各方法下的参考品（RS）和质控品（AC）数据。",
                f"This review covers reference standard (RS) and assay control (AC) results for {project}, lot {lot}.",
            ),
        )
    if 1 in base:
        extra = "年度再评估日前 6 个月内至少有 1 组数据。" if meta["platform"] else ""
        eng = (
            " At least one set is required within the six months preceding annual review."
            if meta["platform"]
            else ""
        )
        protocol = meta.get("protocol", "")
        yield (
            "pair",
            (
                f"依据 {protocol} {meta.get('zh', '')}，自上次标定或评估后，至少收集来自 3 次独立检测的 6 组关键参数数据，评估范围为初次标定以来的有效历史数据。"
                + extra,
                f"Under {protocol} {meta.get('en', '')}, at least six sets from three independent tests are required since the previous qualification or review. The assessment covers valid data since initial qualification."
                + eng,
            ),
        )
    if 2 in base:
        yield (
            "pair",
            (
                "四参数拟合模型中，x 为浓度，y 为响应，A 和 D 为两端平台，B 为斜率参数，C 为半数有效浓度 EC50。",
                "In the four-parameter logistic model, x denotes concentration and y denotes response. A and D are the asymptotes, B is the slope parameter and C is EC50.",
            ),
        )
        yield "eq", "y = D + (A − D) / [1 + (x/C)ᴮ]"
    if 3 in base:
        methods = ", ".join(dict.fromkeys(it["a"].rows[0]["AMP"] for it in items))
        yield (
            "pair",
            (
                f"仅当 RS 和 AC 满足相应方法（{methods}）规定的系统适用性标准时，该板结果方可纳入评估。",
                f"Include a plate only if RS and AC meet the system suitability criteria of the applicable method ({methods}).",
            ),
        )
    nt = nf = 0
    first_section = 2 if any(i in base for i in range(4)) else 1
    for i, it in enumerate(items, first_section):
        a = it["a"]
        o = a.opt
        sel = it["selected"]
        model = it["model"]
        rows = a.rows
        first = rows[0]
        target = first["Target"] + "   " + first["AMP"]
        yield "head", f"{i}    {target}"
        c = a.count
        time = first["Date"] + " – " + rows[-1]["Date"]
        sources = ", ".join(dict.fromkeys(r["Test Purpose"] for r in rows if r["Test Purpose"]))
        n = o.get("runs") or c["runs"]
        by = "人工确认" if o.get("runs") else c["by"]
        src_en = (
            "manual review"
            if o.get("runs")
            else {
                "Run ID": "Run ID",
                "Plate ID 估算": "estimated by plate ID",
                "行数估算": "estimated by row",
            }[by]
        )
        yield "sub", f"{i}.1    数据汇总    Data Summary"
        yield (
            "pair",
            (
                f"{time}，共 {c['n']} 个 EC50 值，{c['plates']} 块分析板，{n} 次检测（{by}），覆盖 {c['days']} 个不同检测日期。检测目的包括 {sources or '未填写'}。",
                f"{time}. The dataset includes {c['n']} EC50 values on {c['plates']} plates from {n} tests ({src_en}) across {c['days']} test dates. Test purposes include {sources or 'unspecified'}.",
            ),
        )
        if meta["platform"] or o.get("prev"):
            yield (
                "pair",
                (
                    f"本周期共 {a.fresh['n']} 组数据，按本周期统计口径计 {a.fresh['runs']} 次检测，近六个月共 {a.recent['n']} 组。",
                    f"The current period includes {a.fresh['n']} results from {a.fresh['runs']} tests. The last six months include {a.recent['n']} results.",
                ),
            )
        if o.get("runs") and o.get("reason"):
            yield "text", "检测次数修订依据    Basis for the revised test count    " + o["reason"]
        if 4 in base:
            nt += 1
            yield "caption", f"表 {nt}  检测结果汇总    Table {nt}  Summary of testing results"
            keys = (
                ["Date", "Analyst"]
                + (["Site"] if any(r.get("Site") for r in rows) else [])
                + ["Test Purpose", "RS EC50", "AC EC50"]
            )
            if set(sel) & {"one", "summary", "glm", "scatter", "ti"}:
                keys += [k for k in a.groups if k not in keys]
            labels = {
                "Date": "检测日期",
                "Analyst": "分析员",
                "Site": "基地",
                "Test Purpose": "检测目的",
            }
            cols = [
                labels[k] + "\n" + k
                if k in labels
                else k + "\n(" + o["unit"] + ")"
                if k.endswith("EC50")
                else k.removeprefix("Factor:")
                for k in keys
            ]
            bold = set()
            for name, c in a.charts.items():
                if name in sel:
                    bold.update(c["idx"][j] for j in c["outside"])
            vals = [[clean(r, col) for col in keys] for r in rows]
            yield "table", (cols, vals, bold)
            if bold:
                yield (
                    "pair",
                    (
                        "粗体标出含控制图超限点的板记录。",
                        "Bold rows identify plates with observations outside the control limits.",
                    ),
                )
        yield "sub", f"{i}.2    数据评估    Data Assessment"
        yield (
            "pair",
            (
                f"使用 AI-RS-Potency {VERSION} 分析数据，显著性水平为 0.05。分装日期为 {a.origin}。",
                f"Analyses used AI-RS-Potency {VERSION} at a significance level of 0.05. Aliquot date was {a.origin}.",
            ),
        )
        seen = set()
        for k in analysis.CHARTS:
            if k not in sel:
                continue
            parent = {
                "fit": "reg",
                "summary": "one",
                "scatter": "glm",
                "stats": "chart",
                "newstats": "newchart",
            }.get(k, k)
            if k in ("stats", "newstats") and parent not in sel:
                c = a.charts[parent]
                yield (
                    "pair",
                    (
                        f"按“{data.MODES[c['mode']]}”汇总，N = {c['n']}，均值 {c['mean']:.3f}，样本标准差 {c['sd']:.3f}。",
                        f"Using the {MODES_EN[c['mode']]}, N = {c['n']}, mean = {c['mean']:.3f}, sample SD = {c['sd']:.3f}.",
                    ),
                )
            elif parent not in seen:
                seen.add(parent)
                yield "pair", describe(a, parent, model)
            if k == "summary":
                nt += 1
                yield "caption", f"表 {nt}  单因素分析    Table {nt}  One-way analysis of variance"
                yield (
                    "table",
                    (
                        ["Factor", "Level", "N", "C value mean", "95% CI", "P"],
                        plots.groups_table(a),
                        set(),
                    ),
                )
                continue
            cn, en = CAPTIONS[k]
            for idx, b in enumerate(it["images"](k)):
                nf += 1
                extra = "   " + list(a.single)[idx] if k == "one" else ""
                yield "pic", (k, b)
                yield "caption2", f"图 {nf}  {cn}{extra}\nFigure {nf}  {en}{extra}"
        if it.get("discussion"):
            yield "text", it["discussion"]
    if 5 in base:
        yield "head", f"{len(items) + first_section}    结论    Conclusion"
        yield "text", conclusion


def clean(row, col):
    v = row.get(col, "")
    if col == "AC EC50":
        import re

        return "\n".join(t for t in re.split(r"[/;；,，、\s]+", v) if t)
    return v


def equation(p):
    def term(v):
        return "<m:r><m:t>" + v + "</m:t></m:r>"

    def frac(a, b):
        return f"<m:f><m:num>{a}</m:num><m:den>{b}</m:den></m:f>"

    power = (
        "<m:sSup><m:e>"
        + term("(")
        + frac(term("x"), term("C"))
        + term(")")
        + "</m:e><m:sup>"
        + term("B")
        + "</m:sup></m:sSup>"
    )
    eq = term("y = D + ") + frac(term("A − D"), term("1 + ") + power)
    p._p.append(
        parse_xml(
            '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
            + eq
            + "</m:oMath>"
        )
    )


def table(d, cols, rows, bold):
    t = d.add_table(rows=0, cols=len(cols))
    t.style = "Table Grid"
    t.autofit = False
    weights = [
        1.3
        if c.startswith("检测日期")
        else 1.7
        if c.startswith("检测目的") or "Lot" in c
        else 2
        if "95%" in c
        else 0.7
        if c in ["P", "N"]
        else 1
        for c in cols
    ]
    for c, w in zip(t.columns, weights):
        c.width = Mm(172 * w / sum(weights))
    merge = cols[0] == "Factor"
    for i, row in enumerate([cols] + rows):
        tr = t.add_row()
        props = tr._tr.get_or_add_trPr()
        props.append(OxmlElement("w:cantSplit"))
        if i == 0:
            props.append(OxmlElement("w:tblHeader"))
        for j, (cell, val) in enumerate(zip(tr.cells, row)):
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = cell.paragraphs[0]
            p.alignment = 1
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.space_before = Pt(2)
            r = p.add_run(str(val))
            r.font.size = Pt(9 if len(cols) < 8 else 8)
            r.bold = i == 0 or i - 1 in bold
            if i == 0:
                shade = OxmlElement("w:shd")
                shade.set(qn("w:fill"), "E8EFF6")
                cell._tc.get_or_add_tcPr().append(shade)
    if merge:
        boundaries = [i + 1 for i, v in enumerate(rows) if v[0]] + [len(rows) + 1]
        for start, end in zip(boundaries, boundaries[1:]):
            if end - start > 1:
                for col in [0, 5]:
                    t.cell(start, col).merge(t.cell(end - 1, col))
    d.add_paragraph().paragraph_format.line_spacing = Pt(3)


def document(blocks):
    d = Document()
    s = d.sections[0]
    s.page_width = Mm(210)
    s.page_height = Mm(297)
    s.left_margin = s.right_margin = Mm(19)
    s.top_margin = s.bottom_margin = Mm(20)
    d.core_properties.author = "AI-RS-Potency"
    for name, size in [("Normal", 11), ("Heading 1", 14), ("Heading 2", 12), ("Title", 16)]:
        st = d.styles[name]
        st.font.name = "Times New Roman"
        st.font.size = Pt(size)
        st.font.color.rgb = RGBColor.from_string("161E29")
        fonts = st.element.rPr.rFonts
        for attr in list(fonts.attrib):
            if "theme" in attr.lower():
                del fonts.attrib[attr]
        fonts.set(qn("w:eastAsia"), "宋体")
        st.paragraph_format.space_after = Pt(5)
        st.paragraph_format.line_spacing = 1.12
    for border in d.styles["Title"].element.xpath("./w:pPr/w:pBdr/w:bottom"):
        border.set(qn("w:val"), "nil")
    for kind, content in blocks:
        if kind == "table":
            table(d, *content)
        elif kind == "eq":
            p = d.add_paragraph()
            p.alignment = 1
            equation(p)
        elif kind == "pic":
            k, b = content
            p = d.add_paragraph()
            p.alignment = 1
            p.paragraph_format.keep_with_next = True
            im = Image.from_blob(b)
            w = 116 if k.endswith("stats") else 145 if k in ["one", "reg", "glm"] else 165
            p.add_run().add_picture(BytesIO(b), width=Mm(min(w, 190 * im.px_width / im.px_height)))
        elif kind == "pair":
            for line in content:
                d.add_paragraph(line).alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        elif kind in ("head", "sub", "title"):
            d.add_heading(content, {"head": 1, "sub": 2, "title": 0}[kind])
        elif kind.startswith("caption"):
            p = d.add_paragraph(content)
            p.alignment = 1
            p.paragraph_format.keep_together = True
            p.paragraph_format.keep_with_next = kind == "caption"
        else:
            d.add_paragraph(content)
    return d


def preview(blocks):
    import base64

    content = []
    for k, v in blocks:
        if k == "table":
            cols, rows, bold = v
            content.append(
                '<table width="100%" cellspacing="0" cellpadding="4" border="1" style="border-color:#bacada">'
            )
            for i, row in enumerate([cols] + rows):
                tag = "th" if i == 0 or i - 1 in bold else "td"
                content.append(
                    "<tr>"
                    + "".join(
                        f"<{tag}>" + escape(str(t)).replace("\n", "<br>") + f"</{tag}>" for t in row
                    )
                    + "</tr>"
                )
            content.append("</table>")
        elif k == "pic":
            content.append(
                '<p align="center"><img width="530" src="data:image/png;base64,'
                + base64.b64encode(v[1]).decode()
                + '"></p>'
            )
        else:
            tag = {
                "head": "h2",
                "sub": "h3",
                "title": "h1",
                "caption": "center",
                "caption2": "center",
                "eq": "center",
            }.get(k, "p")
            for line in v if k == "pair" else [v]:
                content.append(
                    "<" + tag + ">" + escape(line).replace("\n", "<br>") + "</" + tag + ">"
                )
    return "".join(content)
