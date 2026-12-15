"""Build the review and the editable standalone .docx from the same content."""

from html import escape
import re
from .word import document as document
from . import VERSION, analysis, data, plots
from .stats import ptext

BASE = ["背景说明", "方案与数据要求", "四参数拟合公式", "系统适用性", "检测结果表", "结论"]
TEMPLATES = ["按已选结果起草", "线性回归", "模型校正", "历史区间", "控制图", "进一步复核"]


def chart_signal(c):
    if c["sd"] == 0:
        return (
            "样本标准差为零，无法据此判断变异。",
            "The sample SD is zero. Variation cannot be assessed from these limits.",
        )
    out = len(c["outside"])
    zh = f"超出控制限 {out} 点。"
    en = f"{out} point(s) outside the control limits."
    if c["n"] < 6:
        return (
            zh + "不足六点，无法评价连续升降。",
            en + " Fewer than six observations preclude assessment of six-point trends.",
        )
    up, down = len(c["rising"]), len(c["falling"])
    return (
        zh + f"连续六点严格上升和下降的窗口分别为 {up} 和 {down} 个。",
        en
        + f" Strictly increasing and decreasing six-point windows numbered {up} and {down}, respectively.",
    )


def draft(a, review, kind=0):
    """Summarize only selected evidence. Never infer the disposition of the standard."""
    chosen = set(review["selected"])
    model = review["model"]
    cn = []
    en = []

    def add(c, e):
        cn.append(c)
        en.append(e)

    if kind in (0, 1) and chosen & {"fit", "reg"}:
        p = a.reg["p"]
        direction = "上升" if a.reg["b"] > 0 else "下降"
        eng = "positive" if a.reg["b"] > 0 else "negative"
        trend = f"存在显著{direction}趋势" if p < 0.05 else "未见显著线性趋势"
        trend_en = f"a significant {eng} slope" if p < 0.05 else "no significant linear trend"
        add(
            f"未校正的线性回归显示 EC50 随时间{trend}（{prob(p)}）。",
            f"Unadjusted regression showed {trend_en} in EC50 over time ({prob(p)}).",
        )
    if kind in (0, 2) and model and "glm" in chosen:
        p = a.models[model]["p"]
        add(
            f"{model}模型中天数项" + ("显著" if p < 0.05 else "未达显著水平") + f"（{prob(p)}）。",
            "The time term was "
            + ("significant" if p < 0.05 else "not significant")
            + f" in the adjusted model ({prob(p)}).",
        )
        if a.lack_of_fit(model):
            add(
                "失拟检验显著，需先复核模型适用性。",
                "Significant lack of fit warrants review of the model.",
            )
        if a.models[model]["warnings"]:
            add("部分交互项无法完全估计。", "Some interaction terms could not be fully estimated.")
    if kind in (0, 3) and "ti" in chosen:
        t = a.ti
        add(
            f"新增 {t['new']} 个值中，{t['below']} 个低于历史容忍下限，{t['above']} 个高于上限。",
            f"Of {t['new']} new measurements, {t['below']} fell below and {t['above']} above the historical tolerance limits.",
        )
    if kind in (0, 4):
        for code, caption in (("chart", "All data"), ("newchart", "New data")):
            if code in chosen:
                zh, eng = chart_signal(a.charts[code])
                add(
                    analysis.CHARTS[code] + f"（N = {a.charts[code]['n']}）" + zh,
                    caption + f" (N = {a.charts[code]['n']}). " + eng,
                )
    if kind == 0 and not cn and chosen:
        add(
            "所选汇总结果需结合方案进一步复核。",
            "The selected summaries require further review under the protocol.",
        )
    if not cn:
        return ""
    if a.small_period or a.no_recent:
        add(
            "本周期数据量或时效要求待复核。",
            "Review the number and timing of observations in the current period.",
        )
    r = a.rows[0]
    return (
        " / ".join(v for v in (r["AMP"], r["Target"]) if v) + "\n" + "".join(cn) + "\n" + " ".join(en)
    )


MODES_EN = [
    "mean of all values per plate",
    "mean of RS and the plate AC mean",
    "individual RS and AC measurements",
]


def prob(v):
    t = ptext(v)
    return "P " + (t[0] + " " + t[1:] if t[0] in "<>" else "= " + t)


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
    if kind == "scatter":
        return (
            "散点按所选分类因子的水平组合分组展示。",
            "Observations are grouped by the selected factor combinations.",
        )
    if kind == "glm":
        m = a.models[model]
        terms = ", ".join(
            r[0]
            for r in m["table"][1:]
            if r[0] not in ["Total", "Error", "Pure Error", "Lack-of-Fit"]
        )
        lack = a.lack_of_fit(model)
        warn_zh = "失拟检验显著，需复核模型适用性。" if lack else ""
        warn_en = " Significant lack of fit warrants further review." if lack else ""
        if m["warnings"]:
            warn_zh += "部分交互项无法完全估计，需复核可估性。"
            warn_en += " Some interactions could not be fully estimated."
        return (
            f"一般线性模型（{model}）纳入天数和 {terms}。校正后天数的 {prob(m['p'])}，调整 R² 为 {m['adj']:.2%}。{warn_zh}",
            f"The general linear model ({analysis.MODELS.get(model, 'backward selection')}) included Days and {terms}. For Days, {prob(m['p'])}. Adjusted R² was {m['adj']:.2%}.{warn_en}",
        )
    if kind == "ti":
        t = a.ti
        v = f"{o.get('confidence', 0.95):.2%} / {o.get('coverage', 0.99):.2%}"
        limits = f"{t['lo']:.2f}–{t['hi']:.2f} {u}"
        return (
            f"根据截至 {o['prev']} 的 {t['n']} 个历史值计算双侧{'对数正态' if o.get('log') else '正态'}容忍区间（置信度 / 覆盖率为 {v}），区间为 {limits}。新增 {t['new']} 个值中，{t['below']} 个低于下限，{t['above']} 个高于上限。",
            f"The two-sided {'lognormal' if o.get('log') else 'normal'} tolerance interval (confidence / coverage {v}) from {t['n']} values through {o['prev']} was {limits}. Of {t['new']} new results, {t['below']} were below and {t['above']} above the limits.",
        )
    c = a.charts[kind]
    when = a.rows[c["idx"][0]]["Date"] + " – " + a.rows[-1]["Date"]
    desc = f"N = {c['n']}, Mean = {c['mean']:.3f} {u}, SD = {c['sd']:.3f} {u}, LCL = {c['lo']:.3f}, UCL = {c['hi']:.3f}"
    zh, en = chart_signal(c)
    return (
        f"{when}，按“{data.MODES[c['mode']]}”作图，以均值 ± 3 倍样本标准差计算控制限。{desc}。{zh}",
        f"{when}. The chart used the {MODES_EN[c['mode']]} with limits at the mean ± 3 sample standard deviations. {desc}. {en}",
    )


def clean(row, col):
    v = row.get(col, "")
    if col == "AC EC50":
        import re

        return "\n".join(t for t in re.split(r"[/;；,，、\s]+", v) if t)
    return v


def output_table(a, k, model):
    if k in ("stats", "newstats"):
        c = a.charts["newchart" if k == "newstats" else "chart"]
        var = ("Average " if c["mode"] != 2 else "") + "EC50 (" + a.opt.get("unit", "ng/mL") + ")"
        yield (
            "Statistics",
            ["Variable", "N", "Mean", "StDev"],
            [[var, c["n"], f"{c['mean']:.3f}", f"{c['sd']:.3f}"]],
        )
        return
    if k == "one":
        sets = a.single.items()
    else:
        sets = [("", a.reg if k == "reg" else a.models[model])]
    for factor, res in sets:
        headers = (
            ["Source", "DF", "SS", "MS", "F", "P"]
            if k == "reg"
            else ["Source", "DF", "Adj SS", "Adj MS", "F-Value", "P-Value"]
        )
        rows = []
        for name, df, ss, ms, f, p in res["table"]:
            if name == "Days":
                name = a.opt.get("xlabel", "Days from Aliquot Date")
            if name == "Factor":
                name = factor
            if name in ("Lack-of-Fit", "Pure Error"):
                name = "    " + name
            rows.append(
                [
                    name,
                    df,
                    f"{ss:.4f}",
                    "" if ms is None else f"{ms:.4f}",
                    "" if f is None else f"{f:.2f}",
                    "" if p is None else ptext(p),
                ]
            )
        yield "Analysis of Variance", headers, rows


def raw_table(a, sel):
    keys = (
        ["Date", "Analyst"]
        + (["Site"] if any(r.get("Site") for r in a.rows) else [])
        + ["Test Purpose", "RS EC50", "AC EC50"]
    )
    if set(sel) & {"one", "summary", "glm", "scatter", "ti"}:
        keys += [k for k in a.groups if k not in keys]
    unit = a.opt.get("unit", "ng/mL")
    labels = {
        "Date": "日期\nDate",
        "Analyst": "分析员\nAnalyst",
        "Site": "基地\nSite",
        "Test Purpose": "检测目的\nTest Purpose",
        "Antigen Lot": "抗原批次\nAntigen Lot",
        "Detecting Ab Lot": "检测抗体批次\nDetecting Ab Lot",
        "Coating Plate Lot": "包被板批次\nCoating Plate Lot",
    }
    for label in ("RS", "AC"):
        labels[label + " EC50"] = f"{label} EC50值\n({unit})\nEC50 value of {label}\n({unit})"
    bold = set()
    for name, c in a.charts.items():
        if name in sel:
            bold.update(c["idx"][j] for j in c["outside"])
    return dict(
        cols=[labels.get(k, k.removeprefix("Factor:")) for k in keys],
        rows=[[clean(r, col) for col in keys] for r in a.rows],
        bold=bold,
        ac=keys.index("AC EC50"),
    )


def blocks(meta, items, base, conclusion):
    project, lot = meta["project"], meta["lot"]
    assay = meta["assay"]
    zh_assay = "ELISA 结合活性" if assay.lower() in ("elisa", "elisa binding") else assay
    section = meta.get("section", "1.1")
    if not re.fullmatch(r"[1-9][0-9]{0,2}(?:\.[0-9]{1,3}){0,3}", section):
        raise ValueError("章节号应为 1.1、3.6 或类似格式。")
    nt = meta.get("first_table", 1) - 1
    nf = meta.get("first_figure", 1) - 1
    yield "format", meta
    if section == "1.1":
        yield "title", "数据汇总/评估  DATA SUMMARY/ ASSESSMENT"
    yield "head", f"{section}  {zh_assay}再评估\n        {assay} Re-Evaluation"
    background = any(i in base for i in range(4))
    if background:
        yield "sub", f"{section}.1  背景\n          Background"
    rows_all = [r for it in items for r in it["a"].rows]
    if 0 in base:
        period = min(r["Date"] for r in rows_all) + "~" + max(r["Date"] for r in rows_all)
        sources = list(dict.fromkeys(r["Test Purpose"] for r in rows_all if r.get("Test Purpose")))
        terms = {
            "release": "放行检测",
            "stability": "稳定性检测",
            "stability testing": "稳定性检测",
            "critical reagent qualification": "关键试剂确认",
            "method qualification": "方法确认",
            "release and stability": "放行及稳定性检测",
        }
        src = "、".join(terms.get(x.lower(), x) for x in sources)
        extra = f"数据来源包括{src}。" if src else ""
        en = " Test purposes included " + ", ".join(sources) + "." if sources else ""
        yield (
            "pair",
            (
                f"本次 {lot} 再评估，收集从初次标定到本次再评估期间（{period}）产生的参考品（RS）和质控品（AC）数据。{extra}",
                f"For the re-evaluation of {lot}, reference standard (RS) and assay control (AC) data were collected from initial qualification to the current re-evaluation ({period}).{en}",
            ),
        )
    if 1 in base:
        extra = "年度再评估日前 6 个月内至少有 1 组数据，" if meta["platform"] else ""
        eng = (
            "at least one set is required within the six months preceding annual review, and "
            if meta["platform"]
            else ""
        )
        protocol = meta.get("protocol", "")
        title_zh = "《" + meta["zh"] + "》" if meta.get("zh") else ""
        title_en = " <" + meta["en"] + ">" if meta.get("en") else ""
        yield (
            "pair",
            (
                f"根据 {protocol} {title_zh}中规定的{zh_assay}再评估/再标定策略，{extra}自上次标定/再标定/再评估后，若产生的关键参数数据不少于 6 组（来自 3 次独立的检测），可直接进行标准品的再评估，评估自初次标定后的所有有效历史数据。",
                f"According to {protocol}{title_en}, {eng}at least six sets of key parameter data from three independent tests are required since the last qualification, requalification or re-evaluation. All valid data since initial qualification are included in the assessment.",
            ),
        )
    if 2 in base:
        yield (
            "pair",
            (
                f"用四参数拟合曲线模型来分析 {project} 标准品（批号：{lot}）的活性。公式中，x 为浓度，y 为响应值，A 和 D 分别为左、右平台，B 为曲率参数，C 为半数有效浓度（EC50）。",
                f"A four-parameter logistic curve-fitting model was used for potency analysis of {project} Reference Standard (Lot No. {lot}). The equation relates concentration (x) to response (y). A and D denote the left and right asymptotes, B is the slope parameter and C is the EC50.",
            ),
        )
        yield "eq", "y = D + (A − D) / [1 + (x/C)ᴮ]"
    if 3 in base:
        methods = ", ".join(dict.fromkeys(it["a"].rows[0]["AMP"] for it in items))
        yield (
            "pair",
            (
                f"四参数拟合曲线模型中 A、B、C、D 四个参数可用于评估实验的系统适用性。实验中只有参考品和质控品均满足相应方法（{methods}）规定的系统适用性可接受标准，该次实验才有效。",
                f"The four parameters A, B, C and D are used to evaluate system suitability. An assay plate is valid only if the reference standard and assay control meet the system suitability acceptance criteria specified in the applicable method ({methods}).",
            ),
        )
    for i, it in enumerate(items):
        a = it["a"]
        o = a.opt
        sel = it["selected"]
        model = it["model"]
        rows = a.rows
        first = rows[0]
        c = a.count
        sec = 1 + int(background) + i * 2
        target = first["Target"] or (first["AMP"] if len(items) > 1 else "")
        suffix = f" ({target})" if target else ""
        yield "sub", f"{section}.{sec}  数据汇总{suffix}\n          Data Summary{suffix}"
        time = first["Date"] + "~" + rows[-1]["Date"]
        n = o.get("runs") or c["runs"]
        by = "人工确认" if o.get("runs") else c["by"]
        src_en = {
            "人工确认": "manual review",
            "Run ID": "Run ID",
            "Plate ID 估算": "estimated by plate ID",
            "行数估算": "estimated by row",
        }[by]
        reference = f"结果见表 {nt + 1}。" if 4 in base else ""
        ref_en = f" Results are summarized in Table {nt + 1}." if 4 in base else ""
        yield (
            "pair",
            (
                f"从初次标定至本次再评估期间（{time}），{project} 标准品（批号：{lot}）按 {first['AMP']} 收集了 {c['n']} 组 EC50 数据，来自 {n} 次检测（{by}），共 {c['plates']} 块分析板，覆盖 {c['days']} 个检测日期。{reference}",
                f"From initial qualification to this re-evaluation ({time}), {c['n']} EC50 values for {project} RS (Lot No. {lot}) were obtained using {first['AMP']} from {n} tests ({src_en}) on {c['plates']} plates across {c['days']} dates.{ref_en}",
            ),
        )
        if meta["platform"] or o.get("prev"):
            count_source = {
                "Run ID": "Run ID",
                "Plate ID 估算": "plate ID estimate",
                "行数估算": "row count estimate",
                "人工确认": "manual review",
            }[a.fresh["by"]]
            yield (
                "pair",
                (
                    f"本周期共 {a.fresh['n']} 组数据，计 {a.fresh['runs']} 次检测（{a.fresh['by']}），近六个月共 {a.recent['n']} 组。",
                    f"The current period includes {a.fresh['n']} results from {a.fresh['runs']} tests ({count_source}). The last six months include {a.recent['n']} results.",
                ),
            )
        if a.small_period or a.no_recent:
            if a.small_period:
                yield (
                    "pair",
                    (
                        "本周期数据未达到 6 组或 3 次检测的要求，请核查方案适用性。",
                        "The current period falls short of six results or three tests. Review the protocol requirements.",
                    ),
                )
            if a.no_recent:
                yield (
                    "pair",
                    (
                        "本次评估日前六个月内无有效记录。",
                        "No valid observations occurred in the last six months before the review date.",
                    ),
                )
        if data.run_conflicts(rows):
            yield (
                "pair",
                (
                    "同一检测编号跨日期出现，需核对检测次数。",
                    "A run identifier spans multiple dates. Verify the test count.",
                ),
            )
        if any(not r.get("AC EC50") for r in rows):
            yield (
                "pair",
                (
                    "部分板未提供 AC，仅纳入其 RS 值，需核查系统适用性。",
                    "Some plates lack AC data. Only their RS values were included. Verify system suitability.",
                ),
            )
        if o.get("runs") and o.get("reason"):
            yield "text", "检测次数修订依据    Basis for the revised test count    " + o["reason"]

        if 4 in base:
            nt += 1
            yield (
                "caption",
                f"表 {nt} {assay} 检测结果汇总{suffix}\nTable {nt} Summary of Testing Results for {assay}{suffix}",
            )
            raw = raw_table(a, sel)
            yield "table", raw
            names = list(dict.fromkeys(r["Analyst"] for r in rows if r.get("Analyst")))
            if names:
                yield (
                    "note",
                    "注：不同实验人员分别由 "
                    + "、".join(names)
                    + " 表示。\nNote: Different analysts were labelled as "
                    + ", ".join(names)
                    + ".",
                )
            if raw["bold"]:
                yield (
                    "note",
                    "粗体标出含控制图超限点的板记录。\nBold rows identify plates with observations outside the control limits.",
                )
        yield "sub", f"{section}.{sec + 1}  数据评估{suffix}\n          Data Assessment{suffix}"
        if set(sel) & {"reg", "fit", "one", "summary", "glm"}:
            yield (
                "pair",
                (
                    f"使用 AI-RS-Potency {VERSION} 对数据进行分析，当 P 值小于 0.05 时认定为统计学显著。分装日期为 {a.origin}，数据截至 {o['end']}。",
                    f"Analyses were performed with AI-RS-Potency {VERSION}. Results were considered statistically significant at p < 0.05. The aliquot date was {a.origin} and the data cutoff was {o['end']}.",
                ),
            )
        groups = [
            (
                ["fit", "reg"],
                "reg",
                "C 值随时间的趋势分析（线性回归）",
                "Trend analysis of C value over Days (linear regression)",
            ),
            (["summary", "one"], "one", "", ""),
            (
                ["scatter", "glm"],
                "glm" if "glm" in sel else "scatter",
                "一般线性模型结果" if "glm" in sel else "分组散点图",
                "Results of adjusted General Linear Model (ANOVA)"
                if "glm" in sel
                else "Grouped scatterplot of EC50",
            ),
            (
                ["ti"],
                "ti",
                "历史容忍区间分析 EC50 散点图",
                "Scatterplot of EC50 with Historical Tolerance Interval",
            ),
            (
                ["stats", "chart"],
                "chart",
                "EC50 值与检测日期的控制图",
                "Control Chart of EC50 Values Over Testing Dates",
            ),
            (
                ["newstats", "newchart"],
                "newchart",
                "新增数据 C 值控制图",
                "Control Chart of New EC50 Values",
            ),
        ]
        for choices, parent, cn, en in groups:
            active = [k for k in choices if k in sel]
            if not active:
                continue
            if parent == "reg":
                yield (
                    "pair",
                    (
                        "参数 C（EC50）为反映标准品活性的关键参数，故使用线性回归分析 C 值与时间之间的关系。",
                        "As the C value (EC50) is a key parameter for the bioactivity of the reference standard, its relationship with time was assessed using linear regression.",
                    ),
                )
            if active[0].endswith("stats") and len(active) == 1:
                c = a.charts[parent]
                yield (
                    "pair",
                    (
                        f"按“{data.MODES[c['mode']]}”汇总。",
                        f"Results are summarized using the {MODES_EN[c['mode']]}.",
                    ),
                )
            else:
                yield "pair", describe(a, parent, model)
            for k in active:
                if k == "summary":
                    nt += 1
                    yield (
                        "caption",
                        f"表 {nt} 单因素分析表\nTable {nt} Univariate analysis for affecting variables",
                    )
                    yield (
                        "table",
                        dict(
                            cols=[
                                "Factor",
                                "Level",
                                "N",
                                "C value Mean",
                                "95% Confidence Interval",
                                "P-value",
                            ],
                            rows=plots.groups_table(a),
                            bold=set(),
                        ),
                    )
                elif k in ("fit", "scatter", "ti", "chart", "newchart"):
                    yield "chart", (a, k, it)
                else:
                    for v in output_table(a, k, model):
                        yield "stat", v
            if cn:
                nf += 1
                yield "caption2", f"图 {nf} {cn}\nFigure {nf} {en}"
        if it.get("discussion"):
            yield "text", it["discussion"]
    if 5 in base:
        yield "title", str(int(section.split(".")[0]) + 1) + ".     结论  CONCLUSION"
        yield "text", conclusion


def preview(blocks):
    """Content proof in the Qt viewer. Only Word determines final pagination."""
    import base64

    content = ['<div style="font-family:Times New Roman,SimSun;font-size:11pt;color:black;">']
    for k, v in blocks:
        if k == "format":
            if v.get("letterhead", True):
                name, lot = escape(v["project"]), escape(v["lot"])
                content.append(
                    f"<center><b>{name} 标准品（批号：{lot}）再标定/再评估报告<br>REFERENCE STANDARD REQUALIFICATION/ RE-EVALUATION REPORT FOR {name} RS (LOT NO. {lot})</b></center><hr>"
                )
        elif k in ("table", "stat"):
            if k == "stat":
                title, cols, rows = v
                content.append('<p style="color:#12618a"><b>' + escape(title) + "</b></p>")
                bold = set()
            else:
                cols, rows, bold = v["cols"], v["rows"], v["bold"]
            content.append(
                '<table width="100%" cellspacing="0" cellpadding="3" border="'
                + str(int(k == "table"))
                + '">'
            )
            for i, row in enumerate([cols] + rows):
                tag = "th" if not i or i - 1 in bold else "td"
                content.append(
                    "<tr>"
                    + "".join(
                        f'<{tag} align="center">' + escape(str(t)).replace("\n", "<br>") + f"</{tag}>"
                        for t in row
                    )
                    + "</tr>"
                )
            content.append("</table>")
        elif k == "chart":
            a, name, it = v
            for image in it["images"](name):
                content.append(
                    '<p align="center"><img width="530" src="data:image/png;base64,'
                    + base64.b64encode(image).decode()
                    + '"></p>'
                )
        else:
            tag = {
                "head": "h3",
                "sub": "h3",
                "title": "h2",
                "caption": "center",
                "caption2": "center",
                "eq": "center",
            }.get(k, "p")
            for line in v if k == "pair" else [v]:
                content.append(
                    "<"
                    + tag
                    + ">"
                    + escape(line).replace("\n", "<br>").replace("EC50", "EC<sub>50</sub>")
                    + "</"
                    + tag
                    + ">"
                )
    return "".join(content) + "</div>"
