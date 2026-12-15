import unittest
from collections import Counter
from pathlib import Path
from tempfile import TemporaryDirectory

from app import ROOT, QApplication, Window
from cleaner import classify, export_book, export_csv, load_batch
from openpyxl import Workbook, load_workbook


class CleanTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.p = Path(tmp.name)

    def csv(self, text, name="a.csv"):
        p = self.p / name
        p.write_text(text, encoding="utf-8-sig")
        return p

    def test_mixed_sources(self):
        batch = load_batch(
            [ROOT / "examples/orders-01.csv", ROOT / "examples/orders-02.xlsx"]
        )
        rows = classify(batch, "Order ID")
        self.assertEqual(
            Counter(r.status for r in rows),
            {"Ready": 237, "Duplicate": 8, "Review": 10, "Blank": 2},
        )
        export_book(self.p / "report.xlsx", batch.columns, rows)
        wb = load_workbook(self.p / "report.xlsx")
        self.assertEqual(wb.sheetnames, ["Summary", "Clean", "Audit"])
        self.assertEqual(wb["Clean"].max_row, 238)
        self.assertEqual(wb["Audit"].max_row, len(rows) + 1)
        self.assertFalse(wb.properties.creator)
        wb.close()

    def test_conflicts(self):
        first = self.csv("id,Name\n002, 王 \n003,Ab\n,xx\n\n")
        other = self.csv("name,ID\n王,002\nCd,003\n", "b.csv")
        batch = load_batch([first, other])
        rows = classify(batch, "id")
        self.assertEqual(
            [r.status for r in rows],
            ["Ready", "Review", "Review", "Blank", "Duplicate", "Review"],
        )
        self.assertEqual(rows[0].row.fields, ("002", "王"))
        self.assertEqual(classify(batch, trim=False)[0].row.fields[-1], " 王 ")
        self.assertEqual(classify(batch, deduplicate=False)[4].status, "Ready")

    def test_safe_outputs(self):
        path = self.csv("x,y\n=SUM(A1),-2.5\n")
        b = load_batch([path])
        rows = classify(b)
        with self.assertRaises(FileExistsError):
            export_csv(path, b.columns, rows)
        self.assertIn("=SUM", path.read_text())
        export_csv(self.p / "new.csv", b.columns, rows)
        self.assertIn(
            "'=SUM(A1),-2.5", (self.p / "new.csv").read_text(encoding="utf-8-sig")
        )
        export_book(self.p / "new.xlsx", b.columns, rows)
        wb = load_workbook(self.p / "new.xlsx")
        self.assertEqual(wb["Clean"]["A2"].data_type, "s")
        wb.close()

    def test_bad_inputs(self):
        for s in ("x,X\n1,2", "a,b\nx,y,z", "a,\nfoo,bar", ""):
            with self.assertRaises(ValueError):
                load_batch([self.csv(s)])
        with self.assertRaises(ValueError):
            load_batch([self.csv("id\n7"), self.csv("no\n8", "b.csv")])
        wb = Workbook()
        wb.active.append(["qty"])
        wb.active.append(["=1+2"])
        wb.save(self.p / "f.xlsx")
        with self.assertRaisesRegex(ValueError, "formula"):
            load_batch([self.p / "f.xlsx"])

    def test_window(self):
        app = QApplication.instance() or QApplication([])
        w = Window()
        w.show()
        w.demo()
        self.assertTrue(w.job.wait(10000))
        app.processEvents()
        self.assertEqual(len(w.rows), 257)
        w.buttons["Review"].click()
        self.assertEqual(w.table.rowCount(), 10)
        w.search.setText("missing")
        self.assertEqual(w.table.rowCount(), 4)
        w.close()

