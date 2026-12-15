import calendar
from dataclasses import dataclass, field

import numpy as np

from . import data, stats

CHARTS = {
    "fit": "拟合线图",
    "reg": "回归 ANOVA",
    "summary": "单因素汇总表",
    "one": "单因素 ANOVA",
    "scatter": "分组散点图",
    "glm": "一般线性模型 ANOVA",
    "ti": "历史容忍区间",
    "stats": "全期描述统计",
    "chart": "全期控制图",
    "newstats": "新增描述统计",
    "newchart": "新增控制图",
}
TYPES = ["拟合与回归", "单因素分析", "一般线性模型", "历史容忍区间", "全期控制图", "新增控制图"]
MODELS = {
    "主效应": "main effects",
    "两因子交互": "pairwise factor interactions",
    "嵌套": "nested effects",
}


def factors(rows):
    return {
        k: sorted({r.get(k, "") for r in rows if r.get(k)})
        for k in data.headers(rows)
        if k in data.FACTORS or k.startswith("Factor:")
    }


def halfyear(end):
    month = (end.month - 7) % 12 + 1
    year = end.year - int(end.month <= 6)
    return end.replace(year=year, month=month, day=min(end.day, calendar.monthrange(year, month)[1]))


def series(rows, mode):
    y = []
    index = []
    for i, r in enumerate(rows):
        a = data.values(r)
        if mode == 0:
            a = [np.mean(a)]
        elif mode == 1:
            a = [(a[0] + np.mean(a[1:])) / 2] if len(a) > 1 else a
        elif mode != 2:
            raise ValueError("控制图模式无效")
        y.extend(a)
        index.extend([i] * len(a))
    return np.asarray(y), np.asarray(index, dtype=int)


@dataclass
class Result:
    rows: list
    opt: dict
    notes: list = field(default_factory=list)
    reg: dict = field(default_factory=dict)
    models: dict = field(default_factory=dict)
    single: dict = field(default_factory=dict)
    charts: dict = field(default_factory=dict)
    ti: dict = field(default_factory=dict)
    groups: dict = field(default_factory=dict)

    def __post_init__(self):
        if not self.rows:
            raise ValueError("缺少有效数据")
        self.rows = sorted(self.rows, key=lambda r: data.iso(r["Date"]))
        o = self.opt.copy()
        self.opt = o
        end = data.iso(o["end"]) if o.get("end") else data.iso(self.rows[-1]["Date"])
        prev = data.iso(o["prev"]) if o.get("prev") else None
        o["end"] = end.isoformat()
        o["prev"] = prev.isoformat() if prev else ""
        if prev and prev >= end:
            raise ValueError("上次评估日须早于本次评估日")
        self.rows = [r for r in self.rows if data.iso(r["Date"]) <= end]
        rows = self.rows
        if not rows:
            raise ValueError("评估日期内无数据")
        dates = [data.iso(r["Date"]) for r in rows]
        origins = set(r["Aliquot Date"] for r in rows if r.get("Aliquot Date"))
        if o.get("origin"):
            origins.add(data.iso(o["origin"]).isoformat())
        if len(origins) != 1:
            raise ValueError("请填写分装日期，并确保与底表日期一致")
        self.origin = data.iso(origins.pop())
        o["origin"] = self.origin.isoformat()
        if min(dates) < self.origin:
            raise ValueError("检测日期早于分装日期")
        days = np.array([(v - self.origin).days for v in dates])
        self.count = data.counts(rows)
        self.recent = data.counts([r for r, v in zip(rows, dates) if v >= halfyear(end)])
        self.cut = sum(v <= prev for v in dates) if prev else 0
        self.fresh = data.counts(rows[self.cut :])
        conflicts = data.run_conflicts(rows)
        if conflicts:
            self.notes.append(
                "同一 Run ID 出现在多个日期，请核对独立检测次数和周期归属（"
                + "、".join(conflicts[:5])
                + "）。"
            )
        if self.count["by"] != "Run ID":
            self.notes.append("独立检测次数按" + self.count["by"] + "，请核实。")
        if any(not r.get("AC EC50") for r in rows):
            self.notes.append("存在无 AC 记录，对应板仅使用 RS。")
        if o.get("runs") and not 1 <= int(o["runs"]) <= self.count["plates"]:
            raise ValueError("修订次数应在 1 至评估范围内的板数之间")
        if o.get("runs") and not self.cut:
            self.fresh.update(runs=int(o["runs"]), by="人工确认")
        if o.get("runs") and self.cut:
            self.notes.append("次数修订只用于全期。新增检测次数仍按底表统计。")
        self.small_period = self.fresh["n"] < 6 or self.fresh["runs"] < 3
        self.no_recent = bool(o.get("platform") and not self.recent["n"])
        if self.small_period:
            self.notes.append("本周期未达到 6 组数据或 3 次检测，请核查方案。")
        if self.no_recent:
            self.notes.append("近六个月没有数据，请核查平台方案。")
        if not prev:
            self.notes.append("未指定上次评估日，按初次评估处理。")
        if any(len(data.values(r)) > 1 for r in rows):
            self.notes.append("回归、方差分析和历史区间按单值展开。请核查同板 RS 与 AC 的相关性。")
        self.y, self.index = series(rows, 2)
        self.x = days[self.index]
        if not np.isfinite(self.y).all() or (
            self.y.max() > np.sqrt(np.finfo(float).max / len(self.y)) / 10
            or self.y.min() < np.sqrt(np.finfo(float).tiny)
        ):
            raise ValueError("EC50 数据超出可用数值精度，请检查单位或科学计数法")
        try:
            self.reg = stats.regression(self.x, self.y)
        except ValueError as e:
            self.notes.append(str(e))
        choices = factors(rows)
        for k in o.get("factors", [k for k, v in choices.items() if len(v) > 1]):
            if len(choices.get(k, [])) < 2:
                self.notes.append(f"{k} 未变化，跳过")
                continue
            g = np.array([r.get(k, "") for r in rows])[self.index]
            if "" in g:
                self.notes.append(f"{k} 缺失，未入模，请核实")
                continue
            self.groups[k] = g
            try:
                self.single[k] = stats.oneway(self.y, g)
            except ValueError as e:
                self.notes.append(f"{k} · {e}")
        nest = o.get("nest")
        if nest and (len(set(nest)) != 2 or not set(nest) <= set(self.groups)):
            raise ValueError("嵌套因子须为两个已选、完整且有变化的因子")
        self.models, w = stats.models(self.x, self.y, self.groups, o.get("backward"), nest)
        self.notes.extend(w)
        if prev and 0 < self.cut < len(rows):
            hist = self.index < self.cut
            new = self.y[~hist]
            try:
                lo, hi = stats.tolerance(
                    self.y[hist], o.get("log"), o.get("confidence", 0.95), o.get("coverage", 0.99)
                )
                self.ti = dict(
                    lo=lo,
                    hi=hi,
                    n=int(hist.sum()),
                    new=len(new),
                    below=int(sum(new < lo)),
                    above=int(sum(new > hi)),
                    boundary=(days[self.cut - 1] + days[self.cut]) / 2,
                )
            except ValueError as e:
                self.notes.append(str(e))
        elif prev:
            self.notes.append("上次评估日未能分出历史和新增数据，无法计算 TI。")
        for name, start, mode in [
            ("chart", 0, o.get("mode", 0)),
            ("newchart", self.cut, o.get("newmode", 2)),
        ]:
            if name == "newchart" and not prev:
                continue
            y, idx = series(rows[start:], mode)
            if len(y) < 2:
                continue
            idx += start
            c = stats.control(y)
            labels = (
                [rows[i]["Date"] for i in idx] if o.get("date_axis") else [str(v) for v in days[idx]]
            )
            self.charts[name] = dict(c, y=y, idx=idx, labels=labels, mode=mode)
        self.model = "嵌套" if nest and "嵌套" in self.models else next(iter(self.models), "")
        if nest and not self.model == "嵌套":
            raise ValueError("指定的嵌套模型无法估计，请检查分组或取消嵌套。" + " ".join(w))
        if (
            self.model == "主效应"
            and self.models[self.model]["p"] < 0.05
            and "两因子交互" in self.models
            and not self.models["两因子交互"]["warnings"]
            and self.models["两因子交互"]["adj"] > self.models[self.model]["adj"]
        ):
            self.model = "两因子交互"
        if any(c["sd"] == 0 for c in self.charts.values()):
            self.notes.append("存在标准差为 0 的序列，无法以控制限评估变异。")
        self.available = []
        for yes, ids in [
            (self.reg, ["fit", "reg"]),
            (self.single, ["summary", "one"]),
            (self.models, ["scatter", "glm"]),
            (self.ti, ["ti"]),
            ("chart" in self.charts, ["stats", "chart"]),
            ("newchart" in self.charts, ["newstats", "newchart"]),
        ]:
            if yes:
                self.available.extend(ids)

    def lack_of_fit(self, model):
        return any(
            r[0] == "Lack-of-Fit" and r[-1] is not None and r[-1] < 0.05
            for r in self.models.get(model, {}).get("table", [])
        )

    def recommend(self, model):
        if self.count["days"] < 8 or not self.reg:
            return [
                "stats",
                "chart",
            ] if self.charts else [], "独立日期不足 8 天或无法回归，建议核对控制图。"
        reco = ["fit", "reg"]
        if self.reg["p"] >= 0.05:
            return reco, "回归 Days P ≥ 0.05，建议查看拟合线及方差表。"
        if self.single:
            reco += ["summary", "one"]
        if model:
            reco += ["scatter", "glm"]
            if self.lack_of_fit(model):
                if self.ti:
                    reco.append("ti")
                    if (self.ti["below"] or self.ti["above"]) and "newchart" in self.charts:
                        reco += ["newstats", "newchart"]
                return reco, "失拟检验显著，请先核查模型，再解读 Days 及批次效应。"
            if self.models[model]["p"] >= 0.05:
                return reco, "校正后 Days P ≥ 0.05，请审核模型和因子。"
        if self.ti:
            reco += ["ti"]
            if self.ti["below"] + self.ti["above"]:
                return reco + (
                    ["newstats", "newchart"] if "newchart" in self.charts else []
                ), "新增数据有历史区间外点，建议复核批次及新增数据。"
            return reco, "建议核查历史容忍区间及本周期数据。"
        return reco, "回归显著，需核实因子、模型及历史周期。"
