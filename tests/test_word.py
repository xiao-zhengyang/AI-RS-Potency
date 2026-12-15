"""Structural acceptance checks for native OOXML exports."""

import unittest
from io import BytesIO
from zipfile import ZipFile
from xml.etree import ElementTree as ET

from docx import Document
from openpyxl import load_workbook

from potency import data, analysis, report, wordcharts


class WordExport(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.a = analysis.Result(data.sample()[:32], dict(unit="ng/mL", prev="2025-06-30"))
        cls.meta = dict(
            project="DEMO", lot="Trial", assay="ELISA Binding", protocol="DEMO-A&B", platform=False
        )
        cls.item = dict(a=cls.a, selected=cls.a.available, model=cls.a.model)
        stream = BytesIO()
        report.document(report.blocks(cls.meta, [cls.item], list(range(6)), "审核完成")).save(stream)
        with ZipFile(stream) as z:
            cls.parts = {i: z.read(i) for i in z.namelist()}
        cls.xml = cls.parts["word/document.xml"].decode()
        cls.doc = Document(stream)

    def test_native_figures_without_bitmaps(self):
        self.assertFalse(any(k.startswith("word/media/") for k in self.parts))
        self.assertEqual(self.xml.count("<c:chart "), 5)
        self.assertNotIn("<pic:pic", self.xml)
        for i in range(1, 6):
            prefix = f"word/charts/chart{i}.xml"
            self.assertIn(b"chartSpace", self.parts[prefix])
            self.assertIn(
                f"../embeddings/Data{i}.xlsx".encode(),
                self.parts[f"word/charts/_rels/chart{i}.xml.rels"],
            )
            self.assertIn(f"word/embeddings/Data{i}.xlsx", self.parts)
            ET.fromstring(self.parts[prefix])

    def test_excel_cache_matches_values(self):
        wb = load_workbook(BytesIO(self.parts["word/embeddings/Data1.xlsx"]))
        col = list(wb.active.values)
        self.assertEqual(col[0][-1], "Observed")
        observed = [r[-1] for r in col[1:] if r[-1] is not None]
        self.assertEqual(len(observed), len(self.a.y))
        for y, v in zip(self.a.y, observed):
            self.assertAlmostEqual(y, v)
        wb.close()

    def test_formula_and_table_structure(self):
        for key in (
            "<m:oMath",
            "<m:sSup>",
            "<m:d>",
            'w:eastAsia="宋体"',
            'w:ascii="Times New Roman"',
            'w:val="subscript"',
            "w:vMerge",
            "Statistics",
            "Analysis of Variance",
            "Lack-of-Fit",
        ):
            self.assertIn(key, self.xml)
        self.assertEqual(self.xml.count("<m:f>"), 2)
        self.assertEqual(
            len(self.doc.tables[0].rows),
            1 + sum(max(1, len(data.values(r)) - 1) for r in self.a.rows),
        )
        self.assertGreaterEqual(len(self.doc.tables), 7)

    def test_section_and_fields(self):
        self.assertIn(b"NUMPAGES", self.parts["word/footer1.xml"])
        self.assertIn(b"REFERENCE STANDARD", self.parts["word/header1.xml"])
        meta = dict(self.meta, letterhead=False, section="3.7", first_table=15, first_figure=21)
        d = report.document(report.blocks(meta, [self.item], [4], ""))
        content = " ".join(p.text for p in d.paragraphs)
        for key in ("3.7", "Table 15", "Figure 21"):
            self.assertIn(key, content)
        self.assertFalse(any("header" in r.reltype for r in d.part.rels.values()))

    def test_stat_only_needs_no_chart_renderer(self):
        d = report.document(
            report.blocks(self.meta, [dict(self.item, selected=["reg", "stats"])], [], "")
        )
        self.assertEqual(len(d.inline_shapes), 0)
        self.assertEqual(len(d.tables), 2)

    def test_literal_cell_data(self):
        a = analysis.Result(data.sample()[:32], dict(factors=["Analyst"]))
        a.groups["Analyst"][:] = "="
        _, xml, b = wordcharts.parts(a, "scatter")
        book = load_workbook(BytesIO(b))
        self.assertEqual(book.active["B1"].data_type, "s")
        self.assertNotIn(b'<c:externalData r:id="http', xml)
        book.close()
