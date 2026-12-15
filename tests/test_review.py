"""Round 2 acceptance tests. All fixtures are simulated in memory."""

import json
import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
from PySide6.QtWidgets import QApplication, QFileDialog

from potency import analysis, data, project, report, stats
from potency.ui import Window


class EvidenceTests(unittest.TestCase):
    def test_identical_plate_identifier_with_changed_measurement(self):
        row = data.sample()[0]
        copy = dict(row, **{"RS EC50": "14.5"})
        with self.assertRaisesRegex(ValueError, "Plate ID"):
            data.validate([row, copy])
        copy["Exclude"] = "withdrawn"
        data.validate([row, copy])
        data.validate([row, dict(copy, Exclude="", Target="Beta")])

    def test_csv_blank_rows_and_blank_headers(self):
        rows = data.read_text("Project,RS Lot,AMP,Date,RS EC50,AC1\n\nD,02,M,2025-03-05,2,3")
        self.assertEqual(data.parse(rows, "test")[0]["Source"], "test · 3")
        rows[0][-1] = ""
        with self.assertRaisesRegex(ValueError, "表头"):
            data.parse(rows, "demo")
        with self.assertRaises(ValueError):
            data.numbers(" / ")

    def test_manual_count_and_reused_run(self):
        rows = data.sample()[:6]
        rows[2]["Run ID"] = rows[0]["Run ID"]
        a = analysis.Result(rows, dict(runs="2", reason="confirmed"))
        self.assertTrue(a.small_period)
        self.assertTrue(any("多个日期" in t for t in a.notes))
        self.assertEqual(a.fresh["runs"], 2)

    def test_model_and_control_draft(self):
        a = analysis.Result(data.sample()[:32], dict(prev="2025-06-30"))
        r = dict(model=a.model, selected=["fit", "glm", "ti", "newchart"])
        s = report.draft(a, r)
        self.assertIn("显著上升", s)
        self.assertIn("未达显著水平", s)
        self.assertIn(f"{a.ti['above']} 个高于上限", s)
        self.assertIn("严格上升和下降", s)
        self.assertEqual(report.draft(a, dict(model=a.model, selected=["fit"]), 3), "")
        a.models[a.model]["p"] = 0.02
        self.assertIn("天数项显著", report.draft(a, r, 2))

    def test_short_and_constant_control_chart(self):
        for y, phrase in (([4, 8, 6], "不足六点"), ([2.0] * 12, "标准差为零")):
            self.assertIn(phrase, report.chart_signal(stats.control(y))[0])

    def test_all_new_and_platform_time(self):
        rows = data.sample()[:10]
        a = analysis.Result(rows[::-1], dict(prev="2024-12-20", end="2026-02-01", platform=True))
        self.assertFalse(a.ti)
        self.assertEqual(a.charts["newchart"]["n"], 20)
        self.assertTrue(a.no_recent)
        # Date order is ascending while plate order within a day follows the input.
        self.assertEqual([r["Date"] for r in a.rows], [r["Date"] for r in rows])
        self.assertEqual(a.rows[:2], [rows[1], rows[0]])

    def test_nested_requested_when_both_fit(self):
        a = analysis.Result(data.sample()[:32], dict(nest=["Analyst", "Detecting Ab Lot"]))
        self.assertIn("主效应", a.models)
        self.assertEqual(a.model, "嵌套")
        self.assertTrue(any("Analyst(" in row[0] for row in a.models[a.model]["table"]))

    def test_non_estimable_nesting(self):
        rows = data.sample()[:32]
        for r in rows:
            r["Analyst"] = r["Detecting Ab Lot"]
        with self.assertRaisesRegex(ValueError, "嵌套"):
            analysis.Result(rows, dict(nest=["Analyst", "Detecting Ab Lot"]))

    def test_scatter_alone_does_not_claim_adjustment(self):
        a = analysis.Result(data.sample()[:32], dict(unit="ng/mL"))
        item = dict(a=a, model=a.model, selected=["scatter"], images=lambda s: [])
        blocks = list(
            report.blocks(dict(project="DEMO", lot="1", platform=False, assay="test"), [item], [], "")
        )
        self.assertIn("散点", str(blocks))
        self.assertNotIn("校正后", str(blocks))

    def test_failed_export_preserves_prior_file(self):
        with tempfile.TemporaryDirectory() as d:
            path = Path(d) / "test.docx"
            path.write_text("old")
            with self.assertRaises(OSError):
                with project.atomic_file(path) as temp:
                    temp.write_text("new")
                    raise OSError("cancel")
            self.assertEqual(path.read_text(), "old")
            self.assertEqual(list(path.parent.iterdir()), [path])


class WorkspaceTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def setUp(self):
        self.errors = []
        self.w = Window()
        self.w.warning = lambda e: self.errors.append(str(e))
        self.addCleanup(self.w.deleteLater)

    def test_bundle_isolates_selected_lot_and_period(self):
        w = self.w
        rows = data.sample()[:14]
        rows.extend([dict(rows[0], Project="FOREIGN"), dict(rows[0], **{"RS Lot": "HIDDEN"})])
        rows[0]["Exclude"] = "WITHDRAWN"
        rows[12]["Test Purpose"] = "FUTURE"
        w.rows = rows
        w.init_rows = [dict(r) for r in rows]
        w.init_rows[1]["Analyst"] = "SUPERSEDED"
        w.accept_data()
        w.end.setText(rows[9]["Date"])
        w.analyze()
        w.apply_rec()
        self.assertEqual(self.errors, [])
        self.assertEqual(len(w.export_state()["rows"]), 9)
        with tempfile.TemporaryDirectory() as p:
            with patch.object(QFileDialog, "getExistingDirectory", return_value=p):
                w.export_bundle()
            self.assertEqual(self.errors, [])
            bundle = next(Path(p).glob("RS-*"))
            logs = "".join(path.read_text("utf-8") for path in bundle.rglob("*.json"))
            sheet = next(iter(data.sheets(bundle / "Input.xlsx").values()))
            self.assertEqual(len(sheet), 10)
            for token in ("FOREIGN", "HIDDEN", "WITHDRAWN", "FUTURE", "SUPERSEDED"):
                self.assertNotIn(token, logs + str(sheet))
            state = json.loads((bundle / "Project.json").read_text("utf-8"))
            project.validate_snapshot(state)
        self.assertEqual(len(w.state()["rows"]), 16)

    def test_revalidation_and_dual_draft(self):
        w = self.w
        w.demo()
        w.analyze()
        for i in range(2):
            w.which.setCurrentIndex(i)
            w.apply_rec()
        w.add_phrase()
        text = w.conclusion.toPlainText()
        self.assertIn("M-Alpha", text)
        self.assertIn("M-Beta", text)
        self.assertIn("未见显著线性趋势", text)
        w.accept_data()
        self.assertEqual(w.conclusion.toPlainText(), text)
        self.assertEqual(w.protocol.text(), "DEMO-PRT")
        self.assertEqual(w.prev.text(), "2025-06-30")
        w.check_all(False)
        self.assertFalse(w.conclusion.toPlainText())
        w.conclusion.undo()
        self.assertEqual(w.conclusion.toPlainText(), text)
        w.prev.setText("2025-07-01")
        self.assertFalse(w.results)

    def test_mixed_target_origins(self):
        w = self.w
        w.demo()
        for row in w.rows[32:]:
            row["Aliquot Date"] = "2024-12-02"
        w.origin.clear()
        w.analyze()
        self.assertFalse(w.results)
        self.assertIn("分装日期不一致", self.errors[0])

    def test_legacy_project_and_validation(self):
        w = self.w
        w.demo()
        old = w.state()
        old["version"] = "0.1.0"
        copy = Window()
        self.addCleanup(copy.deleteLater)
        copy.restore(old)
        self.assertEqual(copy.prev.text(), w.prev.text())
        self.assertFalse(copy.approved.isChecked())
        old["config"][next(iter(old["config"]))]["mode"] = 9
        with self.assertRaises(ValueError):
            copy.restore(old)
        self.assertEqual(len(copy.rows), 64)

    def test_partial_nesting_is_not_silently_skipped(self):
        w = self.w
        w.demo()
        w.parent_factor.setCurrentIndex(1)
        w.analyze()
        self.assertFalse(w.results)
        self.assertIn("同时指定", self.errors[0])

    def test_preview_failure_forces_new_check(self):
        w = self.w
        w.demo()
        w.rows = w.rows[:8]
        w.init_rows = w.init_rows[:8]
        w.clear_groups()
        w.accept_data()
        w.analyze()
        w.apply_rec()
        w.preview()
        w.approved.setChecked(True)
        with patch.object(report, "preview", side_effect=ValueError("bad preview")):
            w.preview()
        self.assertFalse(w.approved.isChecked())
        self.assertFalse(w.approved.isEnabled())
        self.assertEqual(self.errors, ["bad preview"])

    def test_invalid_draft_can_be_reopened_for_correction(self):
        w = self.w
        w.rows = data.sample()[:1]
        w.init_rows = data.sample()[:1]
        w.rows[0]["RS EC50"] = ""
        copy = Window()
        self.addCleanup(copy.deleteLater)
        copy.restore(w.state())
        self.assertEqual(copy.rows[0]["RS EC50"], "")
        self.assertEqual(copy.tabs.currentIndex(), 0)
