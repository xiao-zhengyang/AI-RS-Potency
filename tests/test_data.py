import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

from potency import analysis, data


class WorksheetTest(unittest.TestCase):
    def setUp(self):
        ctx = tempfile.TemporaryDirectory()
        self.addCleanup(ctx.cleanup)
        self.path = Path(ctx.name)

    def test_alias_and_repeated_ac(self):
        t = data.read_text(
            "项目,RS批号,方法编号,Test Date,RS EC50 (ng/mL),AC1,AC EC50 2,生产日期\nD,003,M,2024/1/1,13,11/12,14,2023/12/1\n"
        )
        r = data.validate(data.parse(t, "demo"))[0]
        self.assertEqual(r["Date"], "2024-01-01")
        self.assertEqual(r["Aliquot Date"], "2023-12-01")
        self.assertEqual(data.values(r), [13, 11, 12, 14])
        self.assertEqual(r["Source"], "demo · 2")

    def test_xlsx(self):
        p = self.path / "test.xlsx"
        rows = data.sample()
        rows[0]["Test Purpose"] = "=demo"
        rows[0]["Factor:Custom"] = "Q01"
        data.workbook(p, rows)
        copy = data.validate(data.parse(next(iter(data.sheets(p).values())), "xls"))
        self.assertEqual(copy[0], rows[0])
        self.assertEqual(copy[-1]["Coating Plate Lot"], "00001")
        self.assertEqual(len(data.group(copy)), 2)

    def test_excel_zero_mask_and_formula_rejection(self):
        p = self.path / "sample.xlsx"
        book = Workbook()
        ws = book.active
        ws.append(["ID"])
        ws.append([18])
        ws["A2"].number_format = "00000"
        book.save(p)
        self.assertEqual(next(iter(data.sheets(p).values()))[1], ["00018"])
        ws["B2"] = "=1+1"
        book.save(p)
        with self.assertRaisesRegex(ValueError, "B2"):
            data.sheets(p)

    def test_invalid_duplicate_and_excluded(self):
        for val in ["0", "-1", "nan", "inf", "1/2", "a", ""]:
            r = data.sample()[0]
            r["RS EC50"] = val
            with self.assertRaises(ValueError):
                data.validate([r])
        rows = data.sample()[:3]
        bad = rows[0].copy()
        bad["Date"] = "2025-02-29"
        with self.assertRaises(ValueError):
            data.validate([bad])
        bad["Exclude"] = "wrong date"
        rows += [bad, rows[0].copy()]
        self.assertEqual(data.duplicate_indices(data.validate(rows)), [4])
        self.assertEqual(len(next(iter(data.group(rows).values()))), 4)

    def test_counts(self):
        r = data.sample()[:3]
        r[1]["Run ID"] = r[0]["Run ID"]
        self.assertEqual(data.counts(r), dict(n=6, plates=3, runs=2, days=2, by="Run ID"))
        for row in r:
            row["Run ID"] = ""
        self.assertEqual(data.counts(r)["by"], "Plate ID 估算")
        r[1]["Plate ID"] = ""
        self.assertEqual(data.counts(r)["by"], "行数估算")
        a = analysis.Result(r, dict(runs="2", reason="test"))
        self.assertEqual(a.fresh["runs"], 2)
        self.assertTrue(any("3 次" in note for note in a.notes))

    def test_history_roundtrip(self):
        state = {"project": "D", "lot": "001", "rows": data.sample()[:3]}
        db = self.path / "db/versions.sqlite3"
        self.assertEqual(data.history(db), [])
        data.save_history(db, state)
        data.save_history(db, state)
        self.assertEqual(len(data.history(db)), 2)
        self.assertEqual(data.history(db, 1), state)
