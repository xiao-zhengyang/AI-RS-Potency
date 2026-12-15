"""Standalone PNGs for the preview and analysis bundle."""

import textwrap
from io import BytesIO

import numpy as np
from matplotlib import font_manager, rc_context
from matplotlib.backends.backend_agg import FigureCanvasAgg
from matplotlib.figure import Figure

from .stats import ptext

BLUE = "#1474d4"
RED = "#d94246"
GREEN = "#26a455"
PURPLE = "#b958db"
FONTS = ["DejaVu Sans"] + [
    n
    for n in ["Microsoft YaHei", "SimHei", "Noto Sans CJK JP", "Noto Sans CJK SC", "PingFang SC"]
    if n in {f.name for f in font_manager.fontManager.ttflist}
]


def figure(w=8, h=5):
    f = Figure((w, h), dpi=155, facecolor="white", edgecolor="#d9dfe6", linewidth=1)
    FigureCanvasAgg(f)
    return f


def png(f):
    out = BytesIO()
    f.savefig(out, format="png", bbox_inches="tight", pad_inches=0.2)
    f.clear()
    return out.getvalue()


def drawtable(title, headers, rows):
    wrapped = [[textwrap.fill(str(s), 26) for s in row] for row in rows]
    lines = [max(t.count("\n") + 1 for t in row) for row in wrapped]
    height = (sum(lines) + 1) * 0.32
    f = figure(8, height + 0.7)
    ax = f.add_axes([0, 0, 1, 1])
    ax.axis("off")
    ax.text(0.015, 0.97, title, ha="left", va="top", color="#1f78b3", weight="bold", fontsize=14)
    table = ax.table(
        cellText=wrapped, colLabels=headers, cellLoc="right", bbox=[0, 0, 1, height / (height + 0.7)]
    )
    table.auto_set_font_size(False)
    table.set_fontsize(10)
    table.auto_set_column_width(list(range(len(headers))))
    for (i, j), c in table.get_celld().items():
        c.set_height(([1] + lines)[i] / (sum(lines) + 1))
        c.visible_edges = "B" if not i or i == len(rows) else ""
        c.set_linewidth(0.9)
        c.set_edgecolor("#77818c")
        if not i:
            c.set_text_props(weight="bold")
        c.set_text_props(ha="left" if j == 0 else "right")
    return png(f)


def anova(table, title="Analysis of Variance", reg=False):
    headers = (
        ["Source", "DF", "SS", "MS", "F", "P"]
        if reg
        else ["Source", "DF", "Adj SS", "Adj MS", "F-Value", "P-Value"]
    )
    rows = []
    for name, df, ss, ms, f, p in table:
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
    return drawtable(title, headers, rows)


def groups_table(a):
    rows = []
    for k, v in a.single.items():
        for i, (level, n, m, lo, hi) in enumerate(v["groups"]):
            rows.append(
                [
                    k if not i else "",
                    level,
                    n,
                    f"{m:.3f}",
                    f"({lo:.3f}, {hi:.3f})",
                    ptext(v["p"]) if not i else "",
                ]
            )
    return rows


def axes(title, xlabel, ylabel):
    f = figure()
    ax = f.add_axes([0.10, 0.13, 0.75, 0.76])
    ax.set_title(title, fontsize=13, pad=12, fontweight="bold")
    ax.set_xlabel(xlabel, labelpad=9)
    ax.set_ylabel(ylabel, labelpad=9)
    ax.tick_params(labelsize=9, direction="out")
    ax.margins(x=0.035, y=0.12)
    return f, ax


def fit(a, xl, yl):
    r = a.reg
    f, ax = axes(f"Fitted Line Plot\n{yl} = {r['a']:.5g} {r['b']:+.5g} × Days", xl, yl)
    ax.scatter(a.x, a.y, s=24, c=BLUE, linewidths=0, zorder=4)
    x, line, ci, pi = r["line"]
    ax.plot(x, line, c="#ee4f47", lw=1.6, label="Regression")
    for delta, color, ls, label in [(ci, GREEN, "--", "95% CI"), (pi, PURPLE, ":", "95% PI")]:
        for sign in [1, -1]:
            ax.plot(
                x, line + sign * delta, c=color, lw=1.3, ls=ls, label=label if sign == 1 else None
            )
    ax.legend(loc="upper left", bbox_to_anchor=(1.01, 1), fontsize=9)
    ax.text(
        1.03,
        0.70,
        f"S         {r['s']:.5g}\nR-Sq      {r['r2']:.1%}\nR-Sq(adj) {r['adj']:.1%}",
        transform=ax.transAxes,
        va="top",
        fontsize=9,
        family="DejaVu Sans Mono",
        bbox=dict(fc="white", ec="#c8c8c8", lw=0.8, pad=6),
    )
    return png(f)


def control(c, xl, yl):
    f, ax = axes("I Chart of " + yl, xl, "Individual Value")
    t = np.arange(c["n"])
    ax.plot(t, c["y"], "o-", color=BLUE, markersize=4, lw=0.9)
    for k, label in [("hi", "UCL"), ("mean", "X̄"), ("lo", "LCL")]:
        if c["sd"] == 0:
            if k != "mean":
                continue
            label = "LCL = Mean = UCL"
        ax.axhline(c[k], color=GREEN if k == "mean" else RED, lw=1.05, zorder=1)
        ax.text(
            1.01,
            c[k],
            f"{label}={c[k]:.3f}",
            transform=ax.get_yaxis_transform(),
            va="center",
            fontsize=9,
        )
    ticks = np.unique(np.linspace(0, c["n"] - 1, min(10, c["n"]), dtype=int))
    ax.set_xticks(
        ticks,
        [c["labels"][i] for i in ticks],
        rotation=40 if xl == "Test Date" else 0,
        ha="right" if xl == "Test Date" else "center",
    )
    for i in sorted(set(c["outside"] + c["rising"] + c["falling"])):
        ax.plot(i, c["y"][i], "s", ms=5, color=RED)
        ax.annotate(
            ("1" if i in c["outside"] else "") + ("T" if i in c["rising"] + c["falling"] else ""),
            (i, c["y"][i]),
            xytext=(0, 6),
            textcoords="offset points",
            ha="center",
            color=RED,
            fontsize=8,
        )
    return png(f)


def scatter(a, xl, yl, ti):
    f, ax = axes("Scatterplot of " + yl + " vs Days", xl, yl)
    levels = list(zip(*a.groups.values())) or [("All",)] * len(a.y)
    ax.set_position([0.09, 0.13, 0.65, 0.74])
    colors = ["#134d9b", "#96253c", "#179675", "#ca851f", "#6637a0", "#008ba9", "#b9489e", "#58646a"]
    for i, level in enumerate(sorted(set(levels))):
        mask = np.array([l == level for l in levels])
        x, y = a.x[mask], a.y[mask]
        color = colors[i % 8]
        marker = "os^Dv<>pX"[i % 9]
        ax.scatter(x, y, color=color, s=24, marker=marker, label="   ".join(level), zorder=3)
        if np.ptp(x) > 0:
            xp = np.array([min(x), max(x)])
            ax.plot(
                xp,
                np.polyval(np.polyfit(x, y, 1), xp),
                lw=1.1,
                ls=["--", "-.", "-"][i % 3],
                color=color,
            )
    if a.groups:
        ax.legend(
            loc="upper left",
            bbox_to_anchor=(1.01, 1),
            title="   ".join(a.groups),
            title_fontsize=8,
            fontsize=8,
            ncol=max(1, (len(set(levels)) + 17) // 18),
        )
    if ti:
        ax.margins(y=0.22)
        t = a.ti
        ax.axvline(t["boundary"], color="#999999", lw=0.95)
        ax.text(0.98, 0.90, "New Data", transform=ax.transAxes, ha="right", va="top", color="#555555")
        label = (
            f"Historical {a.opt.get('confidence', 0.95) * 100:g}/{a.opt.get('coverage', 0.99) * 100:g} "
            + ("Lognormal" if a.opt.get("log") else "Normal")
        )
        for k, s in [("hi", "Upper"), ("lo", "Lower")]:
            ax.axhline(t[k], color=RED, ls="--", lw=1.1)
            ax.text(
                0.01,
                t[k],
                f"{label} TI {s} Limit = {t[k]:.2f}",
                transform=ax.get_yaxis_transform(),
                va="bottom" if k == "hi" else "top",
                color="#942e2e",
                fontsize=8,
            )
    return png(f)


def render(a, kind, model):
    xl = a.opt.get("xlabel", "Days from Aliquot Date")
    yl = "EC50 (" + a.opt.get("unit", "ng/mL") + ")"
    with rc_context(
        {
            "font.family": FONTS,
            "axes.edgecolor": "#5a5a5a",
            "axes.linewidth": 0.9,
            "legend.fancybox": False,
        }
    ):
        if kind == "fit":
            return [fit(a, xl, yl)]
        if kind == "reg":
            return [anova(a.reg["table"], reg=True)]
        if kind == "glm":
            return [anova(a.models[model]["table"])]
        if kind == "one":
            return [anova(v["table"], "Analysis of Variance — " + k) for k, v in a.single.items()]
        if kind == "summary":
            return [
                drawtable(
                    "One-way ANOVA", ["Factor", "Level", "N", "Mean", "95% CI", "P"], groups_table(a)
                )
            ]
        if kind in ("scatter", "ti"):
            return [scatter(a, xl, yl, kind == "ti")]
        c = a.charts["newchart" if kind.startswith("new") else "chart"]
        if c["mode"] != 2:
            yl = "Average " + yl
        if kind.endswith("stats"):
            return [
                drawtable(
                    "Statistics",
                    ["Variable", "N", "Mean", "StDev"],
                    [[yl, c["n"], f"{c['mean']:.3f}", f"{c['sd']:.3f}"]],
                )
            ]
        return [control(c, "Test Date" if a.opt.get("date_axis") else xl, yl)]
