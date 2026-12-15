import json
import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
from docx import Document
from PySide6.QtWidgets import QApplication, QFileDialog

from potency import data
from potency.ui import Window
from potency.widgets import Mapping


class GuiTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def setUp(self):
        ctx = tempfile.TemporaryDirectory()
        self.addCleanup(ctx.cleanup)
        self.path = Path(ctx.name)
        self.errors = []

    def make(self):
        win = Window()
        win.db = self.path / "demo.sqlite3"
        win.warning = lambda error: self.errors.append(str(error))
        self.addCleanup(win.deleteLater)
        return win

    def test_ai_mapping(self):
        headers = ["project", "Custom", "AC1", "AC2"]
        dialog = Mapping("demo", headers, None)
        dialog.prompt()
        self.assertIn("Custom", self.app.clipboard().text())
        self.app.clipboard().setText(json.dumps(["Project", "自定义因子", "AC EC50", "AC EC50"]))
        dialog.apply()
        self.assertEqual(dialog.columns(), ["Project", "Factor:Custom", "AC EC50", "AC EC50"])

    def test_review_restore_and_export(self):
        w = self.make()
        w.demo()
        w.mode.setCurrentIndex(1)
        w.target.setCurrentIndex(1)
        w.dist.setCurrentIndex(1)
        w.analyze()
        self.assertEqual(self.errors, [])
        w.apply_rec()
        w.discussion.setPlainText("Review Alpha")
        w.which.setCurrentIndex(1)
        w.apply_rec()
        w.tabs.setCurrentIndex(4)
        w.conclusion.setPlainText("演示文件\nFor demonstration only")
        self.assertFalse(w.approved.isEnabled())
        w.preview()
        w.approved.setChecked(True)
        self.assertIn("Review Alpha", w.html.toPlainText())
        p = self.path / "state.json"
        with patch.object(QFileDialog, "getSaveFileName", return_value=(str(p), "")):
            w.save()
        self.assertFalse(w.dirty)
        self.assertEqual(self.errors, [])
        state = data.history(w.db, 1)
        self.assertEqual(json.loads(p.read_text(encoding="utf-8")), state)
        new = self.make()
        new.restore(state)
        self.assertFalse(new.approved.isChecked())
        self.assertEqual(self.errors, [])
        self.assertEqual(new.state()["reviews"], state["reviews"])
        a, b = new.results.values()
        self.assertEqual(a.charts["chart"]["mode"], 1)
        self.assertTrue(b.opt["log"])
        new.tabs.setCurrentIndex(4)
        new.approved.setChecked(True)
        out = self.path / "out.docx"
        with patch.object(QFileDialog, "getSaveFileName", return_value=(str(out), "")):
            new.export_word()
        self.assertEqual(self.errors, [])
        d = Document(out)
        self.assertGreaterEqual(len(d.tables), 3)
        # ANOVA and statistics are native tables now. Every remaining drawing is an Office chart.
        expected = sum(
            k in ("fit", "chart", "newchart", "scatter", "ti")
            for r in new.reviews.values()
            for k in r["selected"]
        )
        self.assertGreaterEqual(expected, 2)
        self.assertEqual(len(d.inline_shapes), expected)
        self.assertTrue(all(shape.type.name == "CHART" for shape in d.inline_shapes))
        with ZipFile(out) as z:
            xml = z.read("word/document.xml").decode()
            for word in ["m:oMath", "Review Alpha", "M-Beta", "DEMO-PRT", "演示文件", "w:tblHeader"]:
                self.assertIn(word, xml)
        new.protocol.setText("edited")
        self.assertTrue(new.dirty)
        self.assertFalse(new.approved.isChecked())
        new.mode.setCurrentIndex(2)
        self.assertFalse(new.results)
        self.assertFalse(new.conclusion.toPlainText())

    def test_import_and_bundle(self):
        p = self.path / "test.xlsx"
        data.workbook(p, data.sample()[:12])
        w = self.make()
        w.import_files([p])
        w.accept_data()
        w.analyze()
        w.apply_rec()
        with patch.object(QFileDialog, "getExistingDirectory", return_value=str(self.path)):
            w.export_bundle()
        self.assertEqual(self.errors, [])
        file = next(self.path.glob("RS-*/*/Statistics.json"))
        self.assertEqual(json.loads(file.read_text(encoding="utf-8"))["count"]["days"], 6)
        self.assertTrue((file.parent / "chart-1.png").read_bytes().startswith(b"\x89PNG"))
