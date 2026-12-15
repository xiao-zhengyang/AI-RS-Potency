import unittest
from datetime import date

import numpy as np
from scipy import integrate
from scipy import stats as st

from potency import analysis, data, stats


class StatsTest(unittest.TestCase):
    def test_regression_against_scipy(self):
        x = np.array([1, 1, 2, 2, 4, 4, 9, 9])
        y = np.array([13, 12, 11, 14, 9, 10, 10, 8])
        m = stats.regression(x, y)
        ref = st.linregress(x, y)
        self.assertAlmostEqual(m["a"], ref.intercept)
        self.assertAlmostEqual(m["b"], ref.slope)
        self.assertAlmostEqual(m["p"], ref.pvalue)
        self.assertAlmostEqual(m["r2"], ref.rvalue**2)
        self.assertTrue(np.all(m["line"][3] > m["line"][2]))
        self.assertEqual(m["table"][1][1], 6)

    def test_anova_and_pooled_ci(self):
        y = np.array([1, 2, 4, 6, 7, 8, 11])
        g = np.array(list("aaabbcc"))
        m = stats.oneway(y, g)
        self.assertAlmostEqual(m["p"], st.f_oneway(y[:3], y[3:5], y[5:]).pvalue)
        self.assertAlmostEqual(
            m["groups"][0][4], np.mean(y[:3]) + st.t.ppf(0.975, 4) * np.sqrt(m["table"][1][3] / 3)
        )

    def test_glm_adjusted_days(self):
        x = np.arange(36) // 2
        g = x % 3
        y = 1.2 * x + 7 * g + np.random.default_rng(1).normal(size=len(x))
        res = stats.glm(x, y, {"Group": g})
        X = np.column_stack([np.ones(len(x)), x, g == 1, g == 2])
        b = np.linalg.inv(X.T @ X) @ X.T @ y
        var = np.sum((y - X @ b) ** 2) / 32
        self.assertAlmostEqual(res["table"][0][4], b[1] ** 2 / (var * np.linalg.inv(X.T @ X)[1, 1]))
        self.assertEqual(res["table"][-2][0:2], ("Pure Error", 18))
        self.assertEqual(res["table"][-3][1], 14)
        with self.assertRaises(ValueError):
            stats.glm(x, y, {"A": g, "B": g})

    def test_nesting_and_interactions(self):
        ids = np.arange(64)
        g = ids % 4
        x = ids // 4
        y = np.cos(ids) + x + 5 * (g == 2)
        models, _ = stats.models(x, y, {"A": g, "B": g // 2}, nest=["A", "B"])
        self.assertEqual(list(models), ["嵌套"])
        self.assertEqual(models["嵌套"]["table"][2][:2], ("A(B)", 2))
        models, _ = stats.models(x, y, {"A": g % 2, "B": g // 2})
        m = models["两因子交互"]
        self.assertEqual(m["table"][3][0], "A × B")
        self.assertAlmostEqual(models["主效应"]["p"], stats.regression(x, y)["p"], delta=0.0001)
        self.assertAlmostEqual(m["p"], stats.glm(x, y, {"L": g})["p"])

    def test_backward(self):
        i = np.arange(96)
        x = i // 4
        models, _ = stats.models(
            x, 5 * (i % 2) + x + np.cos(i), {"A": i % 2, "B": i // 2 % 2}, backward=True
        )
        self.assertEqual(models["反向筛选 1"]["table"][1][0], "A")

    def test_exact_tolerance(self):
        n = 10
        k = stats.kfactor(n, 0.95, 0.99)
        # Independent integral over sample SD using probability content in N(0,1).
        from scipy.optimize import brentq

        def confidence(s):
            width = k * s

            def content(m):
                return st.norm.cdf(m + width) - st.norm.cdf(m - width) - 0.99

            if content(0) <= 0:
                return 0
            offset = brentq(content, 0, width + 6)
            return (
                (2 * st.norm.cdf(offset * np.sqrt(n)) - 1)
                * st.chi.pdf(s * np.sqrt(n - 1), n - 1)
                * np.sqrt(n - 1)
            )

        self.assertAlmostEqual(
            integrate.quad(confidence, st.norm.ppf(0.995) / k, 4)[0], 0.95, places=6
        )
        v = np.arange(1.0, n + 1)
        self.assertTrue(np.allclose(stats.tolerance(v, True), np.exp(stats.tolerance(np.log(v)))))
        with self.assertRaises(ValueError):
            stats.tolerance([-1, 2], True)

    def test_control(self):
        m = stats.control([1, 2, 3, 4, 5, 6, 6, 5, 4, 3, 2, 1])
        self.assertEqual(m["rising"], [5])
        self.assertEqual(m["falling"], [11])
        self.assertEqual(stats.control([1] * 20 + [5])["outside"], [20])
        self.assertAlmostEqual(m["hi"], m["mean"] + 3 * np.std([1, 2, 3, 4, 5, 6] * 2, ddof=1))
        rows = [{"RS EC50": "8", "AC EC50": "4/4/4"}, {"RS EC50": "5"}]
        for mode, expected in enumerate([[5, 5], [6, 5], [8, 4, 4, 4, 5]]):
            self.assertEqual(analysis.series(rows, mode)[0].tolist(), expected)

    def test_limits_and_cut(self):
        rows = data.sample()[:32]
        a = analysis.Result(rows, dict(prev=rows[14]["Date"], end=rows[19]["Date"]))
        self.assertEqual(a.cut, 16)
        self.assertEqual(a.ti["n"], 32)
        self.assertEqual(a.ti["new"], 12)
        self.assertEqual(a.charts["chart"]["n"], 20)
        self.assertEqual(a.charts["newchart"]["n"], 12)
        self.assertEqual(analysis.halfyear(date(2024, 8, 31)), date(2024, 2, 29))
        for o in [dict(end="1999-10-10"), dict(prev="2030-10-10"), dict(origin="2001-01-01")]:
            with self.assertRaises(ValueError):
                analysis.Result(rows, o)

    def test_recommendations(self):
        groups = list(data.group(data.sample()).values())
        for rows, expected in [(groups[0][:14], "chart"), (groups[0], "glm"), (groups[1], "reg")]:
            a = analysis.Result(rows, {})
            self.assertEqual(a.recommend(a.model)[0][-1], expected)
        for i, r in enumerate(groups[0]):
            r.update({"RS EC50": str(3 + i), "AC EC50": str(2 + i)})
        a = analysis.Result(groups[0], dict(prev="2025-05-01", factors=[]))
        self.assertEqual(a.recommend(a.model)[0], ["fit", "reg", "ti", "newstats", "newchart"])
