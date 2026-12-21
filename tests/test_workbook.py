"""Tests for reading the xlsx package."""

import os
import tempfile
import unittest
import zipfile

from xlsxpeek.workbook import WorkbookError, column_index, open_workbook

WORKBOOK = """<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets>
<sheet name="First" sheetId="1" r:id="rId1"/>
<sheet name="Second" sheetId="2" r:id="rId2"/>
<sheet name="Hidden one" sheetId="3" state="hidden" r:id="rId3"/>
</sheets>
</workbook>"""

RELS = """<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="worksheet" Target="worksheets/sheet2.xml"/>
<Relationship Id="rId3" Type="worksheet" Target="/xl/worksheets/sheet3.xml"/>
</Relationships>"""

SHARED = """<?xml version="1.0" encoding="UTF-8"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<si><t>name</t></si>
<si><t>count</t></si>
<si><t>Ada</t></si>
<si><r><t>Grace </t></r><r><t>Hopper</t></r></si>
</sst>"""

SHEET1 = """<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>
<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>
<row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2"><v>7</v></c></row>
<row r="3"><c r="A3" t="s"><v>3</v></c><c r="C3" t="b"><v>1</v></c></row>
</sheetData></worksheet>"""

SHEET2 = """<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>
<row r="1"><c r="A1" t="inlineStr"><is><t>only row</t></is></c></row>
</sheetData></worksheet>"""

SHEET3 = """<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>
<row r="1"><c r="A1"><v>1</v></c></row>
</sheetData></worksheet>"""


def build(path, sheets=(("xl/worksheets/sheet1.xml", SHEET1), ("xl/worksheets/sheet2.xml", SHEET2), ("xl/worksheets/sheet3.xml", SHEET3)), shared=SHARED, workbook=WORKBOOK, rels=RELS):
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("xl/workbook.xml", workbook)
        archive.writestr("xl/_rels/workbook.xml.rels", rels)
        if shared is not None:
            archive.writestr("xl/sharedStrings.xml", shared)
        for name, data in sheets:
            archive.writestr(name, data)
    return path


ONE_WORKBOOK = """<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="Only" sheetId="1" r:id="rId1"/></sheets>
</workbook>"""

ONE_RELS = """<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"""


def build_one(path, sheet):
    """A workbook with exactly one sheet, for the single-sheet cases."""

    return build(path, sheets=(("xl/worksheets/sheet1.xml", sheet),), workbook=ONE_WORKBOOK, rels=ONE_RELS)


class ColumnTests(unittest.TestCase):
    def test_column_index(self):
        self.assertEqual(column_index("A1"), 0)
        self.assertEqual(column_index("B7"), 1)
        self.assertEqual(column_index("Z9"), 25)
        self.assertEqual(column_index("AA3"), 26)
        self.assertEqual(column_index("ab12"), 27)

    def test_bad_reference(self):
        with self.assertRaises(WorkbookError):
            column_index("12")
        with self.assertRaises(WorkbookError):
            column_index("A")


class WorkbookTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.path = build(os.path.join(self.tmp.name, "book.xlsx"))
        self.book = open_workbook(self.path)

    def test_sheet_list(self):
        names = [sheet.name for sheet in self.book.sheets]
        self.assertEqual(names, ["First", "Second", "Hidden one"])
        self.assertEqual([sheet.hidden for sheet in self.book.sheets], [False, False, True])

    def test_shared_strings(self):
        first = self.book.sheets[0]
        self.assertEqual(first.rows[0], ["name", "count"])
        self.assertEqual(first.rows[1], ["Ada", "7"])

    def test_rich_text_shared_string(self):
        self.assertEqual(self.book.sheets[0].rows[2][0], "Grace Hopper")

    def test_gap_is_padded_and_boolean(self):
        row = self.book.sheets[0].rows[2]
        self.assertEqual(row, ["Grace Hopper", "", "TRUE"])

    def test_inline_string(self):
        self.assertEqual(self.book.sheets[1].rows[0], ["only row"])

    def test_sheet_lookup(self):
        self.assertEqual(self.book.sheet("Second").name, "Second")
        self.assertEqual(self.book.sheet("second").name, "Second")
        with self.assertRaises(WorkbookError) as caught:
            self.book.sheet("Nope")
        self.assertIn("the workbook has", str(caught.exception))

    def test_first_sheet(self):
        self.assertEqual(self.book.first().name, "First")

    def test_dimensions(self):
        first = self.book.sheets[0]
        self.assertEqual(first.height, 3)
        self.assertEqual(first.width, 3)

    def test_limit(self):
        book = open_workbook(self.path, limit=1)
        self.assertEqual(book.sheets[0].height, 1)

    def test_missing_file(self):
        with self.assertRaises(WorkbookError) as caught:
            open_workbook(os.path.join(self.tmp.name, "nope.xlsx"))
        self.assertIn("file not found", str(caught.exception))

    def test_not_a_zip(self):
        path = os.path.join(self.tmp.name, "fake.xlsx")
        with open(path, "w", encoding="utf-8") as handle:
            handle.write("this is not a workbook")
        with self.assertRaises(WorkbookError) as caught:
            open_workbook(path)
        self.assertIn("not a zip container", str(caught.exception))

    def test_missing_workbook_part(self):
        path = os.path.join(self.tmp.name, "nopart.xlsx")
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr("other.txt", "nothing")
        with self.assertRaises(WorkbookError) as caught:
            open_workbook(path)
        self.assertIn("xl/workbook.xml is missing", str(caught.exception))

    def test_missing_shared_strings_is_tolerated(self):
        path = build(os.path.join(self.tmp.name, "nosst.xlsx"), shared=None)
        book = open_workbook(path)
        self.assertEqual(book.shared_strings, [])
        self.assertEqual(book.sheets[0].rows[0], ["", ""])

    def test_error_cell_kept_as_text(self):
        sheet = """<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>
<row r="1"><c r="A1" t="e"><v>#N/A</v></c></row>
</sheetData></worksheet>"""
        path = build_one(os.path.join(self.tmp.name, "err.xlsx"), sheet)
        book = open_workbook(path)
        self.assertEqual(book.sheets[0].rows[0], ["#N/A"])

    def test_empty_row_kept(self):
        sheet = """<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>
<row r="1"><c r="A1"><v>1</v></c></row>
<row r="2"/>
<row r="3"><c r="A3"><v>3</v></c></row>
</sheetData></worksheet>"""
        path = build_one(os.path.join(self.tmp.name, "gap.xlsx"), sheet)
        book = open_workbook(path)
        self.assertEqual(book.sheets[0].rows, [["1"], [], ["3"]])


if __name__ == "__main__":
    unittest.main()
