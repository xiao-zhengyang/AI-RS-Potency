"""Local deterministic calculations. No rounding prior to tests."""

from functools import lru_cache
from itertools import combinations

import numpy as np
from scipy import linalg, optimize, special, stats

DAYS = "Days"


def ptext(p):
    if not np.isfinite(p):
        return "—"
    if p < 0.0005:
        return "<0.001"
    if abs(p - 0.05) < 0.0005 and p != 0.05:
        return ("<" if p < 0.05 else ">") + "0.050"
    return f"{p:.3f}"


def regression(x, y):
    if len(y) < 3 or np.ptp(x) == 0 or np.ptp(y) == 0:
        raise ValueError("回归需要至少 3 个数据、2 个日期且数值有变化")
    x = np.asarray(x, float)
    y = np.asarray(y, float)
    dx = x - x.mean()
    xx = dx @ dx
    b = dx @ (y - y.mean()) / xx
    a = y.mean() - b * x.mean()
    err = y - a - b * x
    ss = b * b * xx
    sse = err @ err
    n = len(x)
    df = n - 2
    if sse < 1e-25 * (ss + sse):
        raise ValueError("完全拟合，无法可靠估计残差")
    s = np.sqrt(sse / df)
    f = ss / s**2
    p = stats.f.sf(f, 1, df)
    xxp = np.linspace(x.min(), x.max(), 201)
    h = 1 / n + (xxp - x.mean()) ** 2 / xx
    t = stats.t.ppf(0.975, df) * s
    return dict(
        a=a,
        b=b,
        p=p,
        s=s,
        r2=ss / (ss + sse),
        adj=1 - s * s * (n - 1) / (ss + sse),
        line=(xxp, a + b * xxp, t * np.sqrt(h), t * np.sqrt(1 + h)),
        table=[
            ("Regression", 1, ss, ss, f, p),
            ("Error", df, sse, s * s, None, None),
            ("Total", n - 1, ss + sse, None, None, None),
        ],
    )


def control(y):
    y = np.asarray(y, float)
    if len(y) < 2:
        raise ValueError("控制图至少需要 2 个点")
    mean = y.mean()
    sd = y.std(ddof=1)
    low, high = mean - 3 * sd, mean + 3 * sd
    windows = np.lib.stride_tricks.sliding_window_view(np.diff(y), 5) if len(y) >= 6 else []
    return dict(
        n=len(y),
        mean=mean,
        sd=sd,
        lo=low,
        hi=high,
        outside=np.flatnonzero((y < low) | (y > high)).tolist(),
        rising=[i + 5 for i, v in enumerate(windows) if np.all(v > 0)],
        falling=[i + 5 for i, v in enumerate(windows) if np.all(v < 0)],
    )


@lru_cache(maxsize=512)
def kfactor(n, confidence=0.95, coverage=0.99):
    # Integrate over the standardized sample mean, conditional on sample variance.
    if n < 2 or not (0 < confidence < 1 and 0 < coverage < 1):
        raise ValueError("容忍区间参数无效")
    z, w = np.polynomial.legendre.leggauss(64)
    z = (z + 1) * 5
    w = w * 10 * stats.norm.pdf(z)
    quant = stats.ncx2.ppf(coverage, 1, z * z / n) * (n - 1)

    def residual(k):
        return w @ special.gammaincc((n - 1) / 2, quant / (2 * k * k)) - confidence

    return optimize.brentq(residual, 1e-7, 1e7)


def tolerance(y, log=False, confidence=0.95, coverage=0.99):
    y = np.asarray(y, float)
    if len(y) < 2 or np.ptp(y) == 0:
        raise ValueError("历史容忍区间需要至少两个有差异的历史数值")
    if log and np.min(y) <= 0:
        raise ValueError("对数正态需要所有值大于零")
    a = np.log(y) if log else y
    k = kfactor(len(y), confidence, coverage)
    limits = a.mean() + np.array([-1, 1]) * k * a.std(ddof=1)
    if log:
        with np.errstate(over="ignore"):
            limits = np.exp(limits)
    if not np.isfinite(limits).all():
        raise ValueError("容忍区间溢出，请核对数据")
    return tuple(limits)


def testrow(label, df, ss, mse, error_df):
    ms = ss / df
    f = ms / mse if mse > 0 else None
    return (label, df, ss, ms, f, stats.f.sf(f, df, error_df) if f is not None else None)


def oneway(y, g):
    groups = [(v, y[g == v]) for v in sorted(set(g))]
    n = len(y)
    df = n - len(groups)
    if len(groups) < 2 or df < 1:
        raise ValueError("单因素分析缺少水平或误差自由度")
    sse = sum(np.sum((v - v.mean()) ** 2) for _, v in groups)
    total = np.sum((y - y.mean()) ** 2)
    mse = sse / df
    if not mse > 0:
        raise ValueError("组内无变异，无法估计 F")
    t = stats.t.ppf(0.975, df)
    table = [
        testrow("Factor", len(groups) - 1, max(0, total - sse), mse, df),
        ("Error", df, sse, mse, None, None),
        ("Total", n - 1, total, None, None, None),
    ]
    summary = []
    for label, v in groups:
        m = v.mean()
        ci = t * np.sqrt(mse / len(v))
        summary.append((label, len(v), m, m - ci, m + ci))
    return dict(table=table, groups=summary, p=table[0][-1])


def categorical(v):
    levels, idx = np.unique(v, return_inverse=True)
    if len(levels) > 100:
        raise ValueError("单个因子超过 100 个水平，请检查是否误选编号列")
    return np.vstack([np.eye(len(levels) - 1), -np.ones((1, len(levels) - 1))])[idx]


def sse(y, design):
    b = linalg.lstsq(design, y, cond=1e-10, lapack_driver="gelsy")[0]
    err = y - design @ b
    return err @ err


def glm(x, y, groups, interactions=False, nested=None):
    """Fixed effects. Test each full-rank term conditional on the remaining columns."""
    n = len(y)
    total = np.sum((y - y.mean()) ** 2)
    if np.ptp(x) == 0 or not total > 0:
        raise ValueError("天数或响应值没有变化")
    blocks = {"Intercept": np.ones((n, 1)), DAYS: ((x - x.mean()) / np.std(x))[:, None]}
    warnings = []
    names = list(groups)
    if len(names) > 16:
        raise ValueError("请将单个模型的因子数控制在 16 以内")
    if nested:
        child, parent = nested
        names.remove(child)
        names.append(child)
    mats = {k: categorical(groups[k]) for k in names}

    def design(skip=None):
        return np.column_stack([b for k, b in blocks.items() if k != skip])

    def extend(k, mat, partial=False):
        base = design()
        q = linalg.qr(base, mode="economic")[0]
        rem = mat - q @ (q.T @ mat)
        _, r, piv = linalg.qr(rem, pivoting=True, mode="economic")
        rank = int((np.abs(r.diagonal()) > 1e-8).sum())
        if rank < mat.shape[1]:
            if not partial:
                raise ValueError(f"{k} 与其他项混杂，需调整因子或指定嵌套关系")
            warnings.append(f"{k} 仅可估计 {rank}/{mat.shape[1]} 个自由度")
        if rank:
            blocks[k] = mat[:, piv[:rank]]

    for k in names:
        if nested and k == child:
            vectors = []
            for p in sorted(set(groups[parent])):
                mask = groups[parent] == p
                v = categorical(groups[k][mask])
                block = np.zeros((n, v.shape[1]))
                block[mask] = v
                vectors.append(block)
            mat = np.column_stack(vectors)
            if not mat.shape[1]:
                raise ValueError("嵌套项没有可估计的组内对比")
            extend(f"{child}({parent})", mat)
        else:
            extend(k, mats[k])
    if interactions:
        for a, b in combinations(names, 2):
            left, right = mats[a], mats[b]
            if left.shape[1] * right.shape[1] > 250:
                raise ValueError("交互项过多，请减少因子水平")
            extend(f"{a} × {b}", (left[:, :, None] * right[:, None, :]).reshape(n, -1), True)
        if not any(" × " in k for k in blocks):
            raise ValueError("没有可估计的两因子交互项")
    full = design()
    df = n - full.shape[1]
    if df < 1:
        raise ValueError("无剩余误差自由度")
    err = sse(y, full)
    if err < 1e-24 * total:
        raise ValueError("残差接近零，无法估计 F")
    mse = err / df
    table = [
        testrow(k, v.shape[1], max(0, sse(y, design(k)) - err), mse, df)
        for k, v in blocks.items()
        if k != "Intercept"
    ]
    table.append(("Error", df, err, mse, None, None))
    _, idx = np.unique(full, axis=0, return_inverse=True)
    pure = y - np.bincount(idx, y)[idx] / np.bincount(idx)[idx]
    pe = pure @ pure
    pd = n - idx.max() - 1
    if 0 < pd < df:
        table.extend(
            [
                testrow("Lack-of-Fit", df - pd, max(0, err - pe), pe / pd, pd),
                ("Pure Error", pd, pe, pe / pd, None, None),
            ]
        )
    table.append(("Total", n - 1, total, None, None, None))
    return dict(
        table=table,
        p=table[0][-1],
        r2=1 - err / total,
        adj=1 - mse * (n - 1) / total,
        warnings=warnings,
    )


def models(x, y, groups, backward=False, nest=None):
    results = {}
    notes = []

    def fit(label, g, **kw):
        try:
            m = glm(x, y, g, **kw)
            results[label] = m
            notes.extend(m["warnings"])
            return m
        except ValueError as e:
            notes.append(f"{label} · {e}")

    if groups:
        main = fit("主效应", groups)
        if len(groups) > 1:
            if main:
                fit("两因子交互", groups, interactions=True)
            if nest:
                fit("嵌套", groups, nested=nest)
            elif not main:
                for a, b in combinations(groups, 2):
                    pairs = len(set(zip(groups[a], groups[b])))
                    if pairs < len(set(groups[a])) + len(set(groups[b])) - 1:
                        notes.append(f"{a} / {b} 水平组合不完整或混杂，请确认嵌套方向")
        if main and backward:
            cand = main
            g = groups.copy()
            while len(g) > 1:
                p, k = max((r[-1], r[0]) for r in cand["table"][1 : 1 + len(g)])
                if p <= 0.05:
                    break
                del g[k]
                notes.append(f"反向筛选移除 {k}，P {ptext(p)}")
                cand = fit(f"反向筛选 {len(groups) - len(g)}", g)
                if not cand:
                    break
    return results, notes
