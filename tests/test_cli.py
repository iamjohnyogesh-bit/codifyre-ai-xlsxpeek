"""Tests for the command line interface."""

import contextlib
import io
import json
import os
import tempfile
import unittest

from xlsxpeek.cli import main

WORKBOOK = """<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets>
</workbook>"""

RELS = """<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"""

SHARED = """<?xml version="1.0" encoding="UTF-8"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<si><t>id</t></si><si><t>name</t></si><si><t>1</t></si><si><t>Ada</t></si>
</sst>"""

SHEET = """<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>
<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>
<row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2" t="s"><v>3</v></c></row>
</sheetData></worksheet>"""


class CliTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        import zipfile

        self.book = os.path.join(self.tmp.name, "book.xlsx")
        with zipfile.ZipFile(self.book, "w") as archive:
            archive.writestr("xl/workbook.xml", WORKBOOK)
            archive.writestr("xl/_rels/workbook.xml.rels", RELS)
            archive.writestr("xl/sharedStrings.xml", SHARED)
            archive.writestr("xl/worksheets/sheet1.xml", SHEET)

    def run_cli(self, *argv):
        out, err = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
            code = main(list(argv))
        return code, out.getvalue(), err.getvalue()

    def test_list(self):
        code, out, err = self.run_cli(self.book, "--list")
        self.assertEqual(code, 0)
        self.assertIn("sheets: 1", out)
        self.assertIn("Data  2 rows x 2 cols", out)
        self.assertEqual(err, "")

    def test_csv_default(self):
        code, out, _ = self.run_cli(self.book)
        self.assertEqual(code, 0)
        self.assertEqual(out, "id,name\n1,Ada\n")

    def test_json(self):
        code, out, _ = self.run_cli(self.book, "--format", "json")
        self.assertEqual(code, 0)
        self.assertEqual(json.loads(out), [{"id": "1", "name": "Ada"}])

    def test_tsv(self):
        code, out, _ = self.run_cli(self.book, "--format", "tsv")
        self.assertEqual(out, "id\tname\n1\tAda\n")

    def test_preview(self):
        code, out, _ = self.run_cli(self.book, "--format", "preview")
        self.assertEqual(code, 0)
        self.assertIn("sheet: Data", out)

    def test_out_file(self):
        target = os.path.join(self.tmp.name, "out.csv")
        code, out, err = self.run_cli(self.book, "--out", target)
        self.assertEqual(code, 0)
        self.assertEqual(out, "")
        self.assertIn("wrote", err)
        with open(target, encoding="utf-8") as handle:
            self.assertEqual(handle.read(), "id,name\n1,Ada\n")

    def test_limit(self):
        code, out, _ = self.run_cli(self.book, "--limit", "1")
        self.assertEqual(code, 0)
        self.assertEqual(out, "id,name\n")

    def test_no_header(self):
        code, out, _ = self.run_cli(self.book, "--no-header")
        self.assertEqual(out, "1,Ada\n")

    def test_quiet(self):
        code, out, _ = self.run_cli(self.book, "--quiet")
        self.assertEqual(code, 0)
        self.assertEqual(out, "")

    def test_unknown_sheet(self):
        code, _, err = self.run_cli(self.book, "--sheet", "Nope")
        self.assertEqual(code, 2)
        self.assertIn("no sheet named", err)

    def test_missing_file(self):
        code, _, err = self.run_cli(os.path.join(self.tmp.name, "nope.xlsx"))
        self.assertEqual(code, 2)
        self.assertIn("file not found", err)

    def test_negative_limit(self):
        code, _, err = self.run_cli(self.book, "--limit", "-1")
        self.assertEqual(code, 2)
        self.assertIn("cannot be negative", err)

    def test_unwritable_out(self):
        code, _, err = self.run_cli(self.book, "--out", "/nope/x.csv")
        self.assertEqual(code, 2)
        self.assertIn("cannot write", err)


if __name__ == "__main__":
    unittest.main()
